# 公共基础函数库：扩展名配置、日志、进度事件、路径去重、COM 安全释放、子进程调用与纯 .NET 图片封装 PDF

Set-StrictMode -Version 2.0

$script:WordExtensions = @(".doc", ".docx", ".docm", ".dot", ".dotx", ".dotm")
$script:PowerPointExtensions = @(".ppt", ".pptx", ".pptm", ".pot", ".potx", ".potm", ".pps", ".ppsx", ".ppsm")
$script:OfficeExtensions = $script:WordExtensions + $script:PowerPointExtensions
$script:ImageExtensions = @(".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".gif")
$script:PdfExtensions = @(".pdf")
$script:CompressToPdfExtensions = $script:PdfExtensions + $script:OfficeExtensions + $script:ImageExtensions

$script:Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$script:LogDirectory = Join-Path $env:LOCALAPPDATA "ImagePdfContextMenu\logs"
$script:LogMaxBytes = 512KB

function Write-ToolLog {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Message,

        [ValidateSet("INFO", "WARN", "ERROR")]
        [string] $Level = "INFO",

        [string] $Source = "core"
    )

    try {
        if (-not (Test-Path -LiteralPath $script:LogDirectory)) {
            [void] (New-Item -ItemType Directory -Path $script:LogDirectory -Force)
        }
        $logFile = Join-Path $script:LogDirectory "context-menu.log"
        if (Test-Path -LiteralPath $logFile) {
            $info = Get-Item -LiteralPath $logFile -ErrorAction SilentlyContinue
            if ($info -and $info.Length -ge $script:LogMaxBytes) {
                $backupFile = Join-Path $script:LogDirectory "context-menu.prev.log"
                if (Test-Path -LiteralPath $backupFile) {
                    Remove-Item -LiteralPath $backupFile -Force -ErrorAction SilentlyContinue
                }
                Move-Item -LiteralPath $logFile -Destination $backupFile -Force -ErrorAction SilentlyContinue
            }
        }
        $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss.fff"
        $line = "[$timestamp] [$Level] [$Source] $Message" + [Environment]::NewLine
        [System.IO.File]::AppendAllText($logFile, $line, $script:Utf8NoBom)
    } catch {
        # 日志写入失败不影响主流程
    }
}

function Format-ByteSize {
    param([long] $Bytes)

    if ($Bytes -lt 1KB) { return "${Bytes} B" }
    if ($Bytes -lt 1MB) { return "$([math]::Round($Bytes / 1KB, 1)) KB" }
    return "$([math]::Round($Bytes / 1MB, 2)) MB"
}

function Get-UniqueOutputPath {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Directory,

        [Parameter(Mandatory = $true)]
        [string] $Stem,

        [Parameter(Mandatory = $true)]
        [string] $Suffix,

        [Parameter(Mandatory = $true)]
        [string] $Extension
    )

    $normalizedExt = if ($Extension.StartsWith(".")) { $Extension } else { ".$Extension" }
    $candidate = Join-Path $Directory "$Stem$Suffix$normalizedExt"
    $index = 2
    while (Test-Path -LiteralPath $candidate) {
        $candidate = Join-Path $Directory "$Stem$Suffix ($index)$normalizedExt"
        $index++
    }
    return $candidate
}

function Remove-FileQuietly {
    param([string] $Path)

    if ($Path -and (Test-Path -LiteralPath $Path)) {
        Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
    }
}

function Remove-DirectoryQuietly {
    param([string] $Path)

    if ($Path -and (Test-Path -LiteralPath $Path)) {
        Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Write-ProgressEvent {
    param(
        [string] $ProgressFile,

        [int] $Percent,

        [string] $Message
    )

    if (-not $ProgressFile) { return }
    $clamped = [math]::Max(0, [math]::Min(100, $Percent))
    $payload = [ordered]@{ percent = $clamped; message = $Message }
    $line = ($payload | ConvertTo-Json -Compress) + [Environment]::NewLine

    for ($attempt = 0; $attempt -lt 5; $attempt++) {
        try {
            [System.IO.File]::AppendAllText($ProgressFile, $line, $script:Utf8NoBom)
            return
        } catch {
            Start-Sleep -Milliseconds 30
        }
    }
}

function Write-JsonResultFile {
    param(
        [string] $ResultFile,

        [Parameter(Mandatory = $true)]
        [object] $Data
    )

    if (-not $ResultFile) { return }
    $json = $Data | ConvertTo-Json -Depth 6 -Compress
    [System.IO.File]::WriteAllText($ResultFile, $json, $script:Utf8NoBom)
}

function Read-JsonResultFile {
    param([string] $ResultFile)

    if (-not $ResultFile -or -not (Test-Path -LiteralPath $ResultFile)) { return $null }
    $raw = [System.IO.File]::ReadAllText($ResultFile, $script:Utf8NoBom).Trim()
    if (-not $raw) { return $null }
    return ($raw | ConvertFrom-Json)
}

function Release-ComObject {
    param([object] $Object)

    if ($null -ne $Object) {
        try {
            if ([System.Runtime.InteropServices.Marshal]::IsComObject($Object)) {
                [void] [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object)
            }
        } catch {
            # 忽略释放阶段异常
        }
    }
}

function Quote-ProcessArgument {
    param([string] $Value)

    if ($null -eq $Value) { return '""' }
    if ($Value -eq "") { return '""' }
    $escaped = $Value -replace '(\\*)"', '$1$1\"'
    $escaped = $escaped -replace '(\\+)$', '$1$1'
    return '"' + $escaped + '"'
}

function Invoke-ExternalProcess {
    param(
        [Parameter(Mandatory = $true)]
        [string] $FilePath,

        [Parameter(Mandatory = $true)]
        [string[]] $Arguments,

        [string] $WorkingDirectory = "",

        [int] $TimeoutSeconds = 300
    )

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $FilePath
    $psi.Arguments = (($Arguments | ForEach-Object { Quote-ProcessArgument ([string] $_) }) -join " ")
    if ($WorkingDirectory) { $psi.WorkingDirectory = $WorkingDirectory }
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true

    $proc = New-Object System.Diagnostics.Process
    $proc.StartInfo = $psi

    try {
        [void] $proc.Start()
        $stdoutTask = $proc.StandardOutput.ReadToEndAsync()
        $stderrTask = $proc.StandardError.ReadToEndAsync()

        $timeoutMs = if ($TimeoutSeconds -gt 0) { $TimeoutSeconds * 1000 } else { [int]::MaxValue }
        if (-not $proc.WaitForExit($timeoutMs)) {
            try { $proc.Kill() } catch {}
            throw "子任务执行超时（超过 ${TimeoutSeconds} 秒）。"
        }
        $proc.WaitForExit()

        return [pscustomobject]@{
            ExitCode = $proc.ExitCode
            StdOut   = $stdoutTask.GetAwaiter().GetResult()
            StdErr   = $stderrTask.GetAwaiter().GetResult()
        }
    } finally {
        $proc.Dispose()
    }
}

function Invoke-ChildPowerShellJson {
    param(
        [Parameter(Mandatory = $true)]
        [string] $ScriptPath,

        [Parameter(Mandatory = $true)]
        [string[]] $ScriptArguments,

        [int] $TimeoutSeconds = 300
    )

    $resultFile = Join-Path $env:TEMP ("ctx-result-" + [guid]::NewGuid().ToString("N") + ".json")
    try {
        $psExe = (Get-Command powershell.exe -ErrorAction Stop).Source
        $args = @(
            "-NoLogo", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden",
            "-File", $ScriptPath
        ) + $ScriptArguments + @("-ResultFile", $resultFile, "-Quiet")

        $exec = Invoke-ExternalProcess -FilePath $psExe -Arguments $args -WorkingDirectory (Split-Path -Parent $ScriptPath) -TimeoutSeconds $TimeoutSeconds
        $parsed = Read-JsonResultFile -ResultFile $resultFile
        if ($null -ne $parsed) {
            return $parsed
        }

        $errDetail = if ($exec.StdErr -and $exec.StdErr.Trim()) {
            $exec.StdErr.Trim()
        } elseif ($exec.StdOut -and $exec.StdOut.Trim()) {
            $exec.StdOut.Trim()
        } else {
            "退出码 $($exec.ExitCode)"
        }
        throw "子脚本未返回有效结果：$errDetail"
    } finally {
        Remove-FileQuietly $resultFile
    }
}

function Show-ResultDialog {
    param(
        [Parameter(Mandatory = $true)]
        [object[]] $Results,

        [Parameter(Mandatory = $true)]
        [string] $SuccessTitle,

        [Parameter(Mandatory = $true)]
        [string] $FailureTitle
    )

    Add-Type -AssemblyName System.Windows.Forms
    $failed = @($Results | Where-Object { -not $_.Ok }).Count -gt 0
    $title = if ($failed) { $FailureTitle } else { $SuccessTitle }
    $icon = if ($failed) { [System.Windows.Forms.MessageBoxIcon]::Warning } else { [System.Windows.Forms.MessageBoxIcon]::Information }
    $messages = @($Results | ForEach-Object { $_.Message } | Where-Object { $_ })
    [void] [System.Windows.Forms.MessageBox]::Show(
        ($messages -join [Environment]::NewLine),
        $title,
        [System.Windows.Forms.MessageBoxButtons]::OK,
        $icon
    )
}

function New-ImagePdfFile {
    <#
    .SYNOPSIS
    使用纯 .NET 将标准 Baseline RGB JPEG 字节数组直接封装为规范的单页 PDF 1.4 文件（无外部依赖、不重复编码图像）。
    #>
    param(
        [Parameter(Mandatory = $true)]
        [byte[]] $JpegBytes,

        [Parameter(Mandatory = $true)]
        [int] $PixelWidth,

        [Parameter(Mandatory = $true)]
        [int] $PixelHeight,

        [Parameter(Mandatory = $true)]
        [string] $OutputPath
    )

    if ($PixelWidth -le 0 -or $PixelHeight -le 0) {
        throw "图片尺寸无效：${PixelWidth}x${PixelHeight}"
    }

    # 按 96 DPI 计算页面点尺寸，并将长边规整至不超过 A4 高度（841.89 pt），保持像素无损且阅读比例舒适
    $pageWidth = [double] $PixelWidth * 72.0 / 96.0
    $pageHeight = [double] $PixelHeight * 72.0 / 96.0
    $maxPt = 841.89
    $longest = [math]::Max($pageWidth, $pageHeight)
    if ($longest -gt $maxPt) {
        $ratio = $maxPt / $longest
        $pageWidth = $pageWidth * $ratio
        $pageHeight = $pageHeight * $ratio
    }

    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $wStr = [math]::Round($pageWidth, 2).ToString("0.##", $inv)
    $hStr = [math]::Round($pageHeight, 2).ToString("0.##", $inv)

    $ascii = [System.Text.Encoding]::ASCII
    $stream = New-Object System.IO.MemoryStream
    try {
        $writeAscii = {
            param([string] $Text)
            $bytes = $ascii.GetBytes($Text)
            $stream.Write($bytes, 0, $bytes.Length)
        }

        # PDF 文件头 + 二进制注释行
        & $writeAscii "%PDF-1.4`n"
        $binComment = [byte[]] @(0x25, 0xE2, 0xE3, 0xCF, 0xD3, 0x0A)
        $stream.Write($binComment, 0, $binComment.Length)

        $offsets = New-Object System.Collections.Generic.List[long]

        # 1: Catalog
        $offsets.Add($stream.Position)
        & $writeAscii "1 0 obj`n<< /Type /Catalog /Pages 2 0 R >>`nendobj`n"

        # 2: Pages
        $offsets.Add($stream.Position)
        & $writeAscii "2 0 obj`n<< /Type /Pages /Kids [3 0 R] /Count 1 >>`nendobj`n"

        # 3: Page
        $offsets.Add($stream.Position)
        & $writeAscii "3 0 obj`n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 $wStr $hStr] /Resources << /XObject << /Im0 4 0 R >> >> /Contents 5 0 R >>`nendobj`n"

        # 4: Image XObject (DCTDecode)
        $offsets.Add($stream.Position)
        & $writeAscii "4 0 obj`n<< /Type /XObject /Subtype /Image /Width $PixelWidth /Height $PixelHeight /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length $($JpegBytes.Length) >>`nstream`n"
        $stream.Write($JpegBytes, 0, $JpegBytes.Length)
        & $writeAscii "`nendstream`nendobj`n"

        # 5: Content Stream
        $contentCmd = "q $wStr 0 0 $hStr 0 0 cm /Im0 Do Q`n"
        $contentBytes = $ascii.GetBytes($contentCmd)
        $offsets.Add($stream.Position)
        & $writeAscii "5 0 obj`n<< /Length $($contentBytes.Length) >>`nstream`n"
        $stream.Write($contentBytes, 0, $contentBytes.Length)
        & $writeAscii "endstream`nendobj`n"

        # xref
        $xrefPos = $stream.Position
        & $writeAscii "xref`n0 $($offsets.Count + 1)`n"
        & $writeAscii "0000000000 65535 f `r`n"
        foreach ($offset in $offsets) {
            $entry = $offset.ToString("0000000000", $inv) + " 00000 n `r`n"
            & $writeAscii $entry
        }

        # trailer
        & $writeAscii "trailer`n<< /Size $($offsets.Count + 1) /Root 1 0 R >>`nstartxref`n$xrefPos`n%%EOF`n"

        $parentDir = Split-Path -Parent $OutputPath
        if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
            [void] (New-Item -ItemType Directory -Path $parentDir -Force)
        }
        [System.IO.File]::WriteAllBytes($OutputPath, $stream.ToArray())
    } finally {
        $stream.Dispose()
    }
}
