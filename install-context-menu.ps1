$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "lib-common.ps1")

function Remove-RegistryKeyIfExists {
    param([string] $Path)

    if (Test-Path -LiteralPath $Path) {
        Remove-Item -LiteralPath $Path -Recurse -Force
    }
}

function Set-ContextMenuVerb {
    param(
        [Microsoft.Win32.RegistryKey] $RootKey,
        [string] $SubKeyPath,
        [string] $Label,
        [string] $Icon,
        [string] $Command
    )

    $verbKey = $RootKey.CreateSubKey($SubKeyPath)
    $commandKey = $verbKey.CreateSubKey("command")
    try {
        $verbKey.SetValue("MUIVerb", $Label)
        if ($Icon) { $verbKey.SetValue("Icon", $Icon) }
        $commandKey.SetValue("", $Command)
    } finally {
        $commandKey.Dispose()
        $verbKey.Dispose()
    }
}

function Remove-LegacyContextMenus {
    # 移除旧版通配符「压缩文件」菜单与历史旧键
    Remove-RegistryKeyIfExists "HKCU:\Software\Classes\*\shell\FileCompressor"
    Remove-RegistryKeyIfExists "HKCU:\Software\Classes\SystemFileAssociations\.pdf\shell\PdfCompressor"

    foreach ($extension in $script:ImageExtensions) {
        Remove-RegistryKeyIfExists "HKCU:\Software\Classes\SystemFileAssociations\$extension\shell\ImageCompressor"
    }
}

Remove-LegacyContextMenus

$registry = [Microsoft.Win32.Registry]::CurrentUser
$psPrefix = "powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File"

# 1. 复制文件绝对路径：若系统已配置外部独立程序（如 copy-path.exe），保留原样绝不覆盖
$copyKeyPath = "Software\Classes\*\shell\CopyAbsolutePath"
$existingCopyCmd = $null
$existingCopyKey = $registry.OpenSubKey("$copyKeyPath\command")
if ($null -ne $existingCopyKey) {
    try { $existingCopyCmd = [string] $existingCopyKey.GetValue("") } finally { $existingCopyKey.Dispose() }
}

$keepExternalCopyPath = ($existingCopyCmd -and ($existingCopyCmd -notmatch "copy-file-path\.ps1"))
if ($keepExternalCopyPath) {
    Write-Host "已保留现有的「复制文件绝对路径」配置：$existingCopyCmd"
} else {
    $copyPathScript = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "copy-file-path.ps1"))
    $copyPathCommand = "$psPrefix `"$copyPathScript`" -InputPath `"%1`""
    Set-ContextMenuVerb -RootKey $registry -SubKeyPath $copyKeyPath -Label "复制文件绝对路径" -Icon "$env:WINDIR\System32\imageres.dll,-5302" -Command $copyPathCommand
}

# 2. 压缩为PDF（取代旧版「压缩文件」，精准注册到 PDF、Office 与常见图片）
$compressToPdfScript = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "compress-to-pdf.ps1"))
$compressToPdfCommand = "$psPrefix `"$compressToPdfScript`" -InputPath `"%1`""
foreach ($extension in $script:CompressToPdfExtensions) {
    Set-ContextMenuVerb -RootKey $registry -SubKeyPath "Software\Classes\SystemFileAssociations\$extension\shell\CompressToPdf" -Label "压缩为PDF" -Icon "$env:WINDIR\System32\imageres.dll,-113" -Command $compressToPdfCommand
}

# 3. 深度压缩 PDF（更小）：仅针对 .pdf，用于扫描件/大图深度降采样瘦身
$pdfScriptPath = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "compress-pdf.ps1"))
$deepPdfCommand = "$psPrefix `"$pdfScriptPath`" -InputPath `"%1`" -Deep"
Set-ContextMenuVerb -RootKey $registry -SubKeyPath "Software\Classes\SystemFileAssociations\.pdf\shell\PdfDeepCompressor" -Label "深度压缩 PDF（更小）" -Icon "$env:WINDIR\System32\imageres.dll,-113" -Command $deepPdfCommand

# 4. 转为 PDF：仅针对 Word / PPT 常见格式，高清标准导出
$convertScriptPath = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "convert-to-pdf.ps1"))
$convertCommand = "$psPrefix `"$convertScriptPath`" -InputPath `"%1`""
foreach ($extension in $script:OfficeExtensions) {
    Set-ContextMenuVerb -RootKey $registry -SubKeyPath "Software\Classes\SystemFileAssociations\$extension\shell\OfficeToPdf" -Label "转为 PDF" -Icon "$env:WINDIR\System32\imageres.dll,-102" -Command $convertCommand
}

# 5. 检查 PDF 压缩引擎依赖
$bundledPdf = Join-Path $PSScriptRoot "compress-pdf.exe"
if (-not (Test-Path -LiteralPath $bundledPdf)) {
    $python = Get-Command python.exe -ErrorAction SilentlyContinue
    if (-not $python) { $python = Get-Command py.exe -ErrorAction SilentlyContinue }
    if (-not $python) {
        Write-Warning "PDF 右键菜单已注册，但未找到内置 PDF 引擎或 Python 3。"
    } else {
        $probe = if ($python.Name -eq "py.exe") { @("-3", "-c", "import pymupdf") } else { @("-c", "import pymupdf") }
        & $python.Source @probe 2>$null | Out-Null
        if ($LASTEXITCODE -ne 0) { Write-Warning "未找到 PyMuPDF；请执行 python -m pip install PyMuPDF 后再压缩 PDF。" }
    }
}

Write-Host "已安装到当前 Windows 用户。右键支持：压缩为PDF（PPT/Word/图片/PDF）、转为 PDF（PPT/Word）、深度压缩 PDF（PDF）。"
