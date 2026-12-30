param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string[]] $InputPath,

    [switch] $Quiet,

    [switch] $Json,

    [string] $ProgressFile,

    [string] $ResultFile
)

$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "lib-common.ps1")

if (-not $Json -and -not $Quiet -and -not $ProgressFile -and -not $ResultFile) {
    $progressUi = Join-Path $PSScriptRoot "compress-progress.ps1"
    $uiArgs = @("-NoLogo", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden", "-File", $progressUi, "-Mode", "CompressToPdf", "-InputPath") + $InputPath
    & powershell.exe @uiArgs
    exit $LASTEXITCODE
}

$pdfScript = Join-Path $PSScriptRoot "compress-pdf.ps1"
$imageScript = Join-Path $PSScriptRoot "compress-image.ps1"
$officeScript = Join-Path $PSScriptRoot "convert-to-pdf.ps1"

function Invoke-OfficeCompressToPdf {
    param([string] $SourcePath)

    $resolved = (Resolve-Path -LiteralPath $SourcePath -ErrorAction Stop).ProviderPath
    $sourceFile = Get-Item -LiteralPath $resolved
    $sourceDir = $sourceFile.DirectoryName
    $sourceStem = [System.IO.Path]::GetFileNameWithoutExtension($resolved)
    $name = $sourceFile.Name

    $tempWorkDir = Join-Path $env:TEMP ("compress-to-pdf-" + [guid]::NewGuid().ToString("N"))
    [void] (New-Item -ItemType Directory -Path $tempWorkDir -Force)

    try {
        # 阶段 1：通过 Office/WPS 屏幕优化模式导出临时 PDF（避免先生成超大打印版）
        $tempRawPdf = Join-Path $tempWorkDir "$sourceStem.pdf"
        Write-ProgressEvent -ProgressFile $ProgressFile -Percent 15 -Message "正在调用 Office 导出临时 PDF：$name"

        $convertArgs = @("-InputPath", $resolved, "-Mode", "Screen", "-OutputPath", $tempRawPdf)
        $convertResult = Invoke-ChildPowerShellJson -ScriptPath $officeScript -ScriptArguments $convertArgs -TimeoutSeconds 300
        if (-not $convertResult.Ok -or -not (Test-Path -LiteralPath $tempRawPdf -PathType Leaf)) {
            $errMsg = if ($convertResult -and $convertResult.Message) { [string] $convertResult.Message } else { "$name：Office 导出 PDF 失败。" }
            return [pscustomobject]@{ Ok = $false; Message = $errMsg }
        }

        $rawPdfBytes = (Get-Item -LiteralPath $tempRawPdf).Length
        Write-ProgressEvent -ProgressFile $ProgressFile -Percent 55 -Message "正在深度优化 PDF 图片与体积：$name"

        # 阶段 2：对临时 PDF 运行深度安全重编码（保留矢量文字清晰，显著压缩嵌入大图）
        $pdfArgs = @("-InputPath", $tempRawPdf, "-Deep")
        if ($ProgressFile) { $pdfArgs += @("-ProgressFile", $ProgressFile) }
        $compressResult = Invoke-ChildPowerShellJson -ScriptPath $pdfScript -ScriptArguments $pdfArgs -TimeoutSeconds 600

        $finalOutputPath = Get-UniqueOutputPath -Directory $sourceDir -Stem $sourceStem -Suffix "-压缩" -Extension ".pdf"

        if ($compressResult -and $compressResult.Ok -and $compressResult.OutputPath -and (Test-Path -LiteralPath $compressResult.OutputPath -PathType Leaf)) {
            Move-Item -LiteralPath $compressResult.OutputPath -Destination $finalOutputPath -Force
            $finalBytes = (Get-Item -LiteralPath $finalOutputPath).Length
            $rawSize = Format-ByteSize $rawPdfBytes
            $finalSize = Format-ByteSize $finalBytes
            $ratio = if ($rawPdfBytes -gt 0) { [math]::Round((1.0 - ($finalBytes / [double]$rawPdfBytes)) * 100, 1) } else { 0 }
            $pagesText = if ($compressResult.PSObject.Properties["Pages"] -and $compressResult.Pages) { "，$($compressResult.Pages) 页" } else { "" }
            Write-ToolLog -Source "compress-to-pdf" -Message "Office 压缩为 PDF 成功（含深度瘦身）：$resolved -> $finalOutputPath ($rawPdfBytes -> $finalBytes)"
            return [pscustomobject]@{
                Ok          = $true
                OutputPath  = $finalOutputPath
                OutputBytes = $finalBytes
                Message     = "$name：已生成 $([System.IO.Path]::GetFileName($finalOutputPath))（PDF $rawSize → $finalSize，省 ${ratio}%$pagesText）"
            }
        }

        # 如果 Screen 导出后的 PDF 已经非常精简（compress-pdf 返回 not_smaller 或跳过），保留该精简 PDF
        Move-Item -LiteralPath $tempRawPdf -Destination $finalOutputPath -Force
        $finalBytes = (Get-Item -LiteralPath $finalOutputPath).Length
        $finalSize = Format-ByteSize $finalBytes
        Write-ToolLog -Source "compress-to-pdf" -Message "Office 压缩为 PDF 成功（屏幕优化已达最优）：$resolved -> $finalOutputPath ($finalBytes bytes)"
        return [pscustomobject]@{
            Ok          = $true
            OutputPath  = $finalOutputPath
            OutputBytes = $finalBytes
            Message     = "$name：已生成 $([System.IO.Path]::GetFileName($finalOutputPath))（$finalSize，已屏幕优化）"
        }
    } finally {
        Remove-DirectoryQuietly $tempWorkDir
    }
}

$results = @(foreach ($rawPath in $InputPath) {
    $name = if ($rawPath) { [System.IO.Path]::GetFileName($rawPath) } else { "文件" }
    Write-ProgressEvent -ProgressFile $ProgressFile -Percent 5 -Message "正在识别文件：$name"

    try {
        if (-not (Test-Path -LiteralPath $rawPath -PathType Leaf)) {
            throw "找不到文件。"
        }

        $extension = [System.IO.Path]::GetExtension($rawPath).ToLowerInvariant()

        if ($script:PdfExtensions -contains $extension) {
            $pdfArgs = @("-InputPath", $rawPath)
            if ($ProgressFile) { $pdfArgs += @("-ProgressFile", $ProgressFile) }
            $result = Invoke-ChildPowerShellJson -ScriptPath $pdfScript -ScriptArguments $pdfArgs -TimeoutSeconds 600
            Write-ProgressEvent -ProgressFile $ProgressFile -Percent 100 -Message "已完成：$name"
            $result
            continue
        }

        if ($script:ImageExtensions -contains $extension) {
            $imgArgs = @("-InputPath", $rawPath, "-ToPdf")
            if ($ProgressFile) { $imgArgs += @("-ProgressFile", $ProgressFile) }
            $result = Invoke-ChildPowerShellJson -ScriptPath $imageScript -ScriptArguments $imgArgs -TimeoutSeconds 180
            Write-ProgressEvent -ProgressFile $ProgressFile -Percent 100 -Message "已完成：$name"
            $result
            continue
        }

        if ($script:OfficeExtensions -contains $extension) {
            $result = Invoke-OfficeCompressToPdf -SourcePath $rawPath
            Write-ProgressEvent -ProgressFile $ProgressFile -Percent 100 -Message "已完成：$name"
            $result
            continue
        }

        Write-ProgressEvent -ProgressFile $ProgressFile -Percent 100 -Message "$name：暂不支持此格式"
        [pscustomobject]@{
            Ok      = $false
            Message = "$name：暂不支持此格式。支持 PDF、PPT/Word 及常见图片（JPG/PNG/BMP/TIF/GIF）。"
        }
    } catch {
        Write-ToolLog -Source "compress-to-pdf" -Level "ERROR" -Message "处理失败：$rawPath -> $($_.Exception.Message)"
        $errResult = [pscustomobject]@{
            Ok      = $false
            Message = "$name：$($_.Exception.Message)"
        }
        Write-ProgressEvent -ProgressFile $ProgressFile -Percent 100 -Message $errResult.Message
        $errResult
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

Show-ResultDialog -Results $results -SuccessTitle "压缩为 PDF 完成" -FailureTitle "压缩为 PDF 完成（有失败项）"
