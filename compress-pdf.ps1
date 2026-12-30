param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string[]] $InputPath,

    [switch] $Quiet,

    [switch] $Json,

    [switch] $Deep,

    [string] $ProgressFile,

    [string] $ResultFile
)

$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "lib-common.ps1")

if (-not $Json -and -not $Quiet -and -not $ProgressFile -and -not $ResultFile) {
    $progressUi = Join-Path $PSScriptRoot "compress-progress.ps1"
    $mode = if ($Deep) { "DeepPdf" } else { "CompressToPdf" }
    $uiArgs = @("-NoLogo", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden", "-File", $progressUi, "-Mode", $mode, "-InputPath") + $InputPath
    if ($Deep) { $uiArgs += "-Deep" }
    & powershell.exe @uiArgs
    exit $LASTEXITCODE
}

function Resolve-PdfEngine {
    $bundledExecutable = Join-Path $PSScriptRoot "compress-pdf.exe"
    if (Test-Path -LiteralPath $bundledExecutable -PathType Leaf) {
        return [pscustomobject]@{
            FilePath   = $bundledExecutable
            PrefixArgs = @()
            Kind       = "BundledExe"
        }
    }

    $pythonScript = Join-Path $PSScriptRoot "compress-pdf.py"
    if (-not (Test-Path -LiteralPath $pythonScript -PathType Leaf)) {
        throw "未找到内置 PDF 引擎（compress-pdf.exe）或 compress-pdf.py。"
    }

    $pythonInfo = Get-Command python.exe -ErrorAction SilentlyContinue
    if ($pythonInfo) {
        return [pscustomobject]@{
            FilePath   = $pythonInfo.Source
            PrefixArgs = @($pythonScript)
            Kind       = "Python"
        }
    }

    $launcherInfo = Get-Command py.exe -ErrorAction SilentlyContinue
    if ($launcherInfo) {
        return [pscustomobject]@{
            FilePath   = $launcherInfo.Source
            PrefixArgs = @("-3", $pythonScript)
            Kind       = "PyLauncher"
        }
    }

    throw "未找到内置 PDF 引擎或 Python 3。请使用完整打包目录，或安装 Python 3 后重试。"
}

$engine = $null
$engineError = $null
try {
    $engine = Resolve-PdfEngine
} catch {
    $engineError = $_.Exception.Message
}

$results = @(foreach ($rawPath in $InputPath) {
    $name = if ($rawPath) { [System.IO.Path]::GetFileName($rawPath) } else { "PDF" }
    try {
        if ($engineError) { throw $engineError }
        if (-not (Test-Path -LiteralPath $rawPath -PathType Leaf)) {
            throw "找不到 PDF 文件。"
        }

        $resolvedPath = (Resolve-Path -LiteralPath $rawPath -ErrorAction Stop).ProviderPath
        $args = @($engine.PrefixArgs) + @("--input", $resolvedPath, "--json")
        if ($Deep) { $args += "--deep" }
        if ($ProgressFile) { $args += @("--progress-file", $ProgressFile) }

        $exec = Invoke-ExternalProcess -FilePath $engine.FilePath -Arguments $args -WorkingDirectory $PSScriptRoot -TimeoutSeconds 600
        $raw = if ($exec.StdOut) { $exec.StdOut.Trim() } else { "" }
        if (-not $raw) {
            $errText = if ($exec.StdErr) { $exec.StdErr.Trim() } else { "PDF 压缩引擎无输出（退出码 $($exec.ExitCode)）" }
            throw $errText
        }

        $item = $raw | ConvertFrom-Json
        if ($item.ok) {
            $inputBytes = [long] $item.input_bytes
            $outputBytes = [long] $item.output_bytes
            $inputSize = Format-ByteSize $inputBytes
            $outputSize = Format-ByteSize $outputBytes
            $ratio = if ($inputBytes -gt 0) { [math]::Round((1.0 - ($outputBytes / $inputBytes)) * 100, 1) } else { 0 }
            Write-ToolLog -Source "compress-pdf" -Message "压缩成功：$resolvedPath -> $($item.output) ($inputBytes -> $outputBytes, Deep=$Deep)"
            [pscustomobject]@{
                Ok          = $true
                OutputPath  = [string] $item.output
                InputBytes  = $inputBytes
                OutputBytes = $outputBytes
                Pages       = [int] $item.pages
                Message     = "$name：$inputSize → $outputSize（省 ${ratio}%，$($item.pages) 页）"
            }
        } elseif ($item.error -eq "not_smaller") {
            Write-ToolLog -Source "compress-pdf" -Message "未变小跳过：$resolvedPath (Deep=$Deep)"
            $tip = if (-not $Deep) { "，可尝试右键「深度压缩 PDF（更小）」" } else { "" }
            [pscustomobject]@{
                Ok        = $false
                ErrorCode = "not_smaller"
                Message   = "$name：压缩后没有变小，未生成文件（原 PDF 已保留$tip）"
            }
        } else {
            Write-ToolLog -Source "compress-pdf" -Level "ERROR" -Message "引擎返回错误：$resolvedPath -> $($item.error)"
            [pscustomobject]@{
                Ok        = $false
                ErrorCode = [string] $item.error
                Message   = "$name：$($item.error)"
            }
        }
    } catch {
        Write-ToolLog -Source "compress-pdf" -Level "ERROR" -Message "异常：$rawPath -> $($_.Exception.Message)"
        [pscustomobject]@{
            Ok        = $false
            ErrorCode = "exception"
            Message   = "$name：$($_.Exception.Message)"
        }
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

$successTitle = if ($Deep) { "深度 PDF 压缩完成" } else { "PDF 压缩完成" }
$failureTitle = if ($Deep) { "深度 PDF 压缩完成（有失败项）" } else { "PDF 压缩完成（有失败项）" }
Show-ResultDialog -Results $results -SuccessTitle $successTitle -FailureTitle $failureTitle
