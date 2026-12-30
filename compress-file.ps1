# 兼容薄包装：已重构并由 compress-to-pdf.ps1（「压缩为PDF」）取代，不再注册到右键菜单。
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string[]] $InputPath,

    [switch] $Quiet,

    [switch] $Json,

    [string] $ProgressFile,

    [string] $ResultFile
)

$ErrorActionPreference = "Stop"
$targetScript = Join-Path $PSScriptRoot "compress-to-pdf.ps1"

$forwardParams = @{ InputPath = $InputPath }
if ($Quiet) { $forwardParams["Quiet"] = $true }
if ($Json) { $forwardParams["Json"] = $true }
if ($ProgressFile) { $forwardParams["ProgressFile"] = $ProgressFile }
if ($ResultFile) { $forwardParams["ResultFile"] = $ResultFile }

& $targetScript @forwardParams
exit $LASTEXITCODE
