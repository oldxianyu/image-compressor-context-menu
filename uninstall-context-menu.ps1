param(
    [switch] $IncludeExternalCopyPath
)

$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "lib-common.ps1")

function Remove-RegistryKeyIfExists {
    param([string] $Path)

    if (Test-Path -LiteralPath $Path) {
        Remove-Item -LiteralPath $Path -Recurse -Force
    }
}

# 清理「压缩为PDF」
foreach ($extension in $script:CompressToPdfExtensions) {
    Remove-RegistryKeyIfExists "HKCU:\Software\Classes\SystemFileAssociations\$extension\shell\CompressToPdf"
}

# 清理「转为 PDF」
foreach ($extension in $script:OfficeExtensions) {
    Remove-RegistryKeyIfExists "HKCU:\Software\Classes\SystemFileAssociations\$extension\shell\OfficeToPdf"
}

# 清理旧版图片菜单
foreach ($extension in $script:ImageExtensions) {
    Remove-RegistryKeyIfExists "HKCU:\Software\Classes\SystemFileAssociations\$extension\shell\ImageCompressor"
}

# 清理 PDF 与旧版通配符「压缩文件」菜单
foreach ($path in @(
    "HKCU:\Software\Classes\SystemFileAssociations\.pdf\shell\PdfCompressor",
    "HKCU:\Software\Classes\SystemFileAssociations\.pdf\shell\PdfDeepCompressor",
    "HKCU:\Software\Classes\*\shell\FileCompressor"
)) {
    Remove-RegistryKeyIfExists $path
}

# 复制绝对路径菜单：默认不删除指向外部独立程序（如 copy-path.exe）的配置
$copyKeyPath = "HKCU:\Software\Classes\*\shell\CopyAbsolutePath"
if (Test-Path -LiteralPath $copyKeyPath) {
    $cmdPath = "$copyKeyPath\command"
    $cmdVal = if (Test-Path -LiteralPath $cmdPath) { (Get-ItemProperty -LiteralPath $cmdPath).'(default)' } else { "" }
    if ($IncludeExternalCopyPath -or ($cmdVal -match "copy-file-path\.ps1") -or (-not $cmdVal)) {
        Remove-RegistryKeyIfExists $copyKeyPath
    } else {
        Write-Host "已保留外部「复制文件绝对路径」菜单：$cmdVal"
    }
}

Write-Host "已移除右键「压缩为PDF」、「深度压缩 PDF」和「转为 PDF」菜单（含旧版「压缩文件」）。原文件和已生成的文件不会被删除。"
