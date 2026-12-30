param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string[]] $InputPath,

    [int] $MaxDimension = 2560,

    [switch] $ToPdf,

    [switch] $Quiet,

    [switch] $Json,

    [string] $ProgressFile,

    [string] $ResultFile
)

$ErrorActionPreference = "Stop"
if ($MaxDimension -lt 1) { throw "MaxDimension 必须大于 0" }

. (Join-Path $PSScriptRoot "lib-common.ps1")

try {
    Add-Type -AssemblyName System.Drawing
} catch {
    Add-Type -AssemblyName System.Drawing.Common
}

$JpegCodec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq "image/jpeg" } | Select-Object -First 1

function Get-ExifOrientation {
    param([System.Drawing.Image] $Image)

    try {
        if ($Image.PropertyIdList -contains 274) {
            return [BitConverter]::ToUInt16($Image.GetPropertyItem(274).Value, 0)
        }
    } catch {
        # 部分图片格式不包含可读 EXIF 信息
    }
    return 1
}

function Invoke-ApplyExifOrientation {
    param([System.Drawing.Image] $Image)

    switch (Get-ExifOrientation $Image) {
        2 { $Image.RotateFlip([System.Drawing.RotateFlipType]::RotateNoneFlipX) }
        3 { $Image.RotateFlip([System.Drawing.RotateFlipType]::Rotate180FlipNone) }
        4 { $Image.RotateFlip([System.Drawing.RotateFlipType]::RotateNoneFlipY) }
        5 { $Image.RotateFlip([System.Drawing.RotateFlipType]::Rotate90FlipX) }
        6 { $Image.RotateFlip([System.Drawing.RotateFlipType]::Rotate90FlipNone) }
        7 { $Image.RotateFlip([System.Drawing.RotateFlipType]::Rotate270FlipX) }
        8 { $Image.RotateFlip([System.Drawing.RotateFlipType]::Rotate270FlipNone) }
    }
}

function New-WorkingBitmap {
    param(
        [System.Drawing.Image] $Image,
        [int] $Limit
    )

    Invoke-ApplyExifOrientation $Image

    $scale = [math]::Min(1.0, [double] $Limit / [math]::Max($Image.Width, $Image.Height))
    $width = [math]::Max(1, [int] [math]::Round($Image.Width * $scale))
    $height = [math]::Max(1, [int] [math]::Round($Image.Height * $scale))
    $bitmap = [System.Drawing.Bitmap]::new($width, $height, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    try {
        $graphics.Clear([System.Drawing.Color]::Transparent)
        $graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $graphics.CompositingQuality = [System.Drawing.Drawing2D.CompositingQuality]::HighQuality
        $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
        $graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
        $graphics.DrawImage($Image, [System.Drawing.Rectangle]::new(0, 0, $width, $height))
    } finally {
        $graphics.Dispose()
    }
    return $bitmap
}

function Convert-BitmapToJpegBytes {
    param(
        [System.Drawing.Bitmap] $Bitmap,
        [int] $Quality
    )

    $canvas = [System.Drawing.Bitmap]::new($Bitmap.Width, $Bitmap.Height, [System.Drawing.Imaging.PixelFormat]::Format24bppRgb)
    $graphics = [System.Drawing.Graphics]::FromImage($canvas)
    $parameters = [System.Drawing.Imaging.EncoderParameters]::new(1)
    $parameter = [System.Drawing.Imaging.EncoderParameter]::new([System.Drawing.Imaging.Encoder]::Quality, [long] $Quality)
    $memoryStream = New-Object System.IO.MemoryStream
    try {
        $graphics.Clear([System.Drawing.Color]::White)
        $graphics.DrawImage($Bitmap, 0, 0, $Bitmap.Width, $Bitmap.Height)
        $parameters.Param[0] = $parameter
        $canvas.Save($memoryStream, [System.Drawing.Imaging.ImageCodecInfo] $JpegCodec, [System.Drawing.Imaging.EncoderParameters] $parameters)
        return $memoryStream.ToArray()
    } finally {
        $memoryStream.Dispose()
        $parameter.Dispose()
        $parameters.Dispose()
        $graphics.Dispose()
        $canvas.Dispose()
    }
}

function Save-JpegFile {
    param(
        [System.Drawing.Bitmap] $Bitmap,
        [string] $Path,
        [int] $Quality
    )

    $bytes = Convert-BitmapToJpegBytes -Bitmap $Bitmap -Quality $Quality
    [System.IO.File]::WriteAllBytes($Path, $bytes)
    return $bytes.Length
}

function Save-PngFile {
    param(
        [System.Drawing.Bitmap] $Bitmap,
        [string] $Path
    )

    $Bitmap.Save([string] $Path, [System.Drawing.Imaging.ImageFormat]::Png)
    return (Get-Item -LiteralPath $Path).Length
}

function Find-SmallerJpeg {
    param(
        [System.Drawing.Bitmap] $Bitmap,
        [string] $Path,
        [long] $InputBytes
    )

    foreach ($quality in @(82, 60, 40)) {
        Remove-FileQuietly $Path
        $outputBytes = Save-JpegFile -Bitmap $Bitmap -Path $Path -Quality $quality
        if ($outputBytes -lt $InputBytes) {
            return [pscustomobject]@{ Path = $Path; Bytes = $outputBytes; Quality = $quality }
        }
    }
    Remove-FileQuietly $Path
    return $null
}

function Convert-ImageToCompressedPdf {
    param([string] $Path)

    $resolved = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
    $extension = [System.IO.Path]::GetExtension($resolved).ToLowerInvariant()
    if ($script:ImageExtensions -notcontains $extension) {
        throw "不支持的图片格式：$extension"
    }

    $inputFile = Get-Item -LiteralPath $resolved
    $inputBytes = $inputFile.Length
    $directory = $inputFile.DirectoryName
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($resolved)
    $source = $null
    $bitmap = $null
    $outputPath = $null

    try {
        Write-ProgressEvent -ProgressFile $ProgressFile -Percent 15 -Message "正在读取图片：$($inputFile.Name)"
        $source = [System.Drawing.Image]::FromFile($resolved)

        Write-ProgressEvent -ProgressFile $ProgressFile -Percent 40 -Message "正在调整图片分辨率：$($inputFile.Name)"
        $pdfMaxDim = [math]::Min($MaxDimension, 2048)
        $bitmap = New-WorkingBitmap -Image $source -Limit $pdfMaxDim

        Write-ProgressEvent -ProgressFile $ProgressFile -Percent 68 -Message "正在压缩并封装 PDF：$($inputFile.Name)"
        # 优先采用 Q78；若体积未小于原图，逐步尝试 Q65 / Q52；最终无论如何都会生成规范 PDF（如原图本身已是极小图则取最优体积）
        $bestBytes = $null
        $selectedQuality = 78
        foreach ($quality in @(78, 65, 52)) {
            $candidateBytes = Convert-BitmapToJpegBytes -Bitmap $bitmap -Quality $quality
            if ($null -eq $bestBytes -or $candidateBytes.Length -lt $bestBytes.Length) {
                $bestBytes = $candidateBytes
                $selectedQuality = $quality
            }
            if ($candidateBytes.Length -lt $inputBytes) {
                break
            }
        }

        $outputPath = Get-UniqueOutputPath -Directory $directory -Stem $stem -Suffix "-压缩" -Extension ".pdf"
        New-ImagePdfFile -JpegBytes $bestBytes -PixelWidth $bitmap.Width -PixelHeight $bitmap.Height -OutputPath $outputPath

        Write-ProgressEvent -ProgressFile $ProgressFile -Percent 95 -Message "正在完成写入：$($inputFile.Name)"
        $outputBytes = (Get-Item -LiteralPath $outputPath).Length
        $inputSize = Format-ByteSize $inputBytes
        $outputSize = Format-ByteSize $outputBytes
        Write-ToolLog -Source "compress-image" -Message "图片压缩为 PDF 成功：$resolved -> $outputPath ($inputBytes -> $outputBytes, Q=$selectedQuality)"

        $sizeNote = if ($outputBytes -lt $inputBytes) {
            $ratio = [math]::Round((1.0 - ($outputBytes / [double]$inputBytes)) * 100, 1)
            "$inputSize → $outputSize（省 ${ratio}%）"
        } else {
            "$inputSize → $outputSize（已封装为 PDF）"
        }

        return [pscustomobject]@{
            Ok          = $true
            OutputPath  = $outputPath
            InputBytes  = $inputBytes
            OutputBytes = $outputBytes
            Message     = "$($inputFile.Name)：已生成 $([System.IO.Path]::GetFileName($outputPath))，$sizeNote"
        }
    } catch {
        Remove-FileQuietly $outputPath
        throw
    } finally {
        if ($bitmap) { $bitmap.Dispose() }
        if ($source) { $source.Dispose() }
    }
}

function Compress-SingleImage {
    param([string] $Path)

    $resolved = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
    $extension = [System.IO.Path]::GetExtension($resolved).ToLowerInvariant()
    if ($script:ImageExtensions -notcontains $extension) {
        throw "不支持的图片格式：$extension"
    }

    $inputFile = Get-Item -LiteralPath $resolved
    $inputBytes = $inputFile.Length
    $directory = $inputFile.DirectoryName
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($resolved)
    $source = $null
    $bitmap = $null
    $outputPath = $null

    try {
        Write-ProgressEvent -ProgressFile $ProgressFile -Percent 15 -Message "正在读取图片：$($inputFile.Name)"
        $source = [System.Drawing.Image]::FromFile($resolved)
        Write-ProgressEvent -ProgressFile $ProgressFile -Percent 40 -Message "正在调整尺寸：$($inputFile.Name)"
        $bitmap = New-WorkingBitmap -Image $source -Limit $MaxDimension
        Write-ProgressEvent -ProgressFile $ProgressFile -Percent 70 -Message "正在编码图片：$($inputFile.Name)"

        if ($extension -eq ".png") {
            $outputPath = Get-UniqueOutputPath -Directory $directory -Stem $stem -Suffix "-压缩" -Extension ".png"
            $outputBytes = Save-PngFile -Bitmap $bitmap -Path $outputPath
            if ($outputBytes -ge $inputBytes) {
                Remove-FileQuietly $outputPath
                $outputPath = Get-UniqueOutputPath -Directory $directory -Stem $stem -Suffix "-压缩" -Extension ".jpg"
                $jpeg = Find-SmallerJpeg -Bitmap $bitmap -Path $outputPath -InputBytes $inputBytes
                if ($null -eq $jpeg) {
                    return [pscustomobject]@{ Ok = $false; Message = "$($inputFile.Name)：压缩后没有变小，未生成文件（原图已保留）" }
                }
                return [pscustomobject]@{
                    Ok         = $true
                    OutputPath = $jpeg.Path
                    Message    = "$($inputFile.Name)：$(Format-ByteSize $inputBytes) → $(Format-ByteSize $jpeg.Bytes)，已生成 JPEG 副本"
                }
            }
            return [pscustomobject]@{
                Ok         = $true
                OutputPath = $outputPath
                Message    = "$($inputFile.Name)：$(Format-ByteSize $inputBytes) → $(Format-ByteSize $outputBytes)"
            }
        }

        $outputPath = Get-UniqueOutputPath -Directory $directory -Stem $stem -Suffix "-压缩" -Extension ".jpg"
        $jpeg = Find-SmallerJpeg -Bitmap $bitmap -Path $outputPath -InputBytes $inputBytes
        if ($null -eq $jpeg) {
            return [pscustomobject]@{ Ok = $false; Message = "$($inputFile.Name)：压缩后没有变小，未生成文件（原图已保留）" }
        }
        $note = if ($extension -in @(".jpg", ".jpeg")) { "" } else { "，已转为 JPEG" }
        return [pscustomobject]@{
            Ok         = $true
            OutputPath = $jpeg.Path
            Message    = "$($inputFile.Name)：$(Format-ByteSize $inputBytes) → $(Format-ByteSize $jpeg.Bytes)$note"
        }
    } finally {
        if ($bitmap) { $bitmap.Dispose() }
        if ($source) { $source.Dispose() }
        if ($outputPath -and (Test-Path -LiteralPath $outputPath)) {
            $len = (Get-Item -LiteralPath $outputPath).Length
            if ($len -ge $inputBytes) { Remove-FileQuietly $outputPath }
        }
    }
}

$results = @(foreach ($rawPath in $InputPath) {
    $name = if ($rawPath) { [System.IO.Path]::GetFileName($rawPath) } else { "图片" }
    try {
        $result = if ($ToPdf) {
            Convert-ImageToCompressedPdf -Path $rawPath
        } else {
            Compress-SingleImage -Path $rawPath
        }
        Write-ProgressEvent -ProgressFile $ProgressFile -Percent 100 -Message "已完成：$name"
        $result
    } catch {
        Write-ToolLog -Source "compress-image" -Level "ERROR" -Message "处理失败：$rawPath -> $($_.Exception.Message)"
        $result = [pscustomobject]@{ Ok = $false; Message = "$name：$($_.Exception.Message)" }
        Write-ProgressEvent -ProgressFile $ProgressFile -Percent 100 -Message $result.Message
        $result
    }
})

$outputPayload = if ($results.Count -eq 1) { $results[0] } else { $results }
Write-JsonResultFile -ResultFile $ResultFile -Data $outputPayload

if ($Json) {
    $outputPayload | ConvertTo-Json -Depth 6 -Compress
    exit 0
}

if ($Quiet -or $ResultFile) {
    if ($Quiet -and -not $ResultFile) { $outputPayload }
    exit 0
}

$successTitle = if ($ToPdf) { "图片压缩为 PDF 完成" } else { "图片压缩完成" }
$failureTitle = if ($ToPdf) { "图片压缩为 PDF 完成（有失败项）" } else { "图片压缩完成（有失败项）" }
Show-ResultDialog -Results $results -SuccessTitle $successTitle -FailureTitle $failureTitle
