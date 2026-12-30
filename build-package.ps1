$ErrorActionPreference = "Stop"

$projectRoot = $PSScriptRoot
$python = Get-Command python.exe -ErrorAction SilentlyContinue
if (-not $python) { throw "未找到 Python 3，无法构建 PDF 引擎。" }

& $python.Source -m pip install --upgrade pyinstaller
if ($LASTEXITCODE -ne 0) { throw "PyInstaller 安装失败。" }

$buildRoot = Join-Path $projectRoot "build\pyinstaller"
$packageRoot = Join-Path $projectRoot "package"
$packageDir = Join-Path $packageRoot "image-pdf-context-menu-windows-x64"
$zipPath = Join-Path $packageRoot "image-pdf-context-menu-windows-x64.zip"
if (Test-Path -LiteralPath $buildRoot) { Remove-Item -LiteralPath $buildRoot -Recurse -Force }
if (Test-Path -LiteralPath $packageDir) { Remove-Item -LiteralPath $packageDir -Recurse -Force }
if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
New-Item -ItemType Directory -Path $packageDir -Force | Out-Null

& $python.Source -m PyInstaller --onefile --console --clean --name compress-pdf --distpath (Join-Path $buildRoot "dist") --workpath (Join-Path $buildRoot "work") --specpath $buildRoot (Join-Path $projectRoot "compress-pdf.py")
if ($LASTEXITCODE -ne 0) { throw "PDF 引擎构建失败。" }

foreach ($name in @(
    "lib-common.ps1",
    "copy-file-path.ps1",
    "compress-to-pdf.ps1",
    "compress-file.ps1",
    "compress-image.ps1",
    "compress-pdf.ps1",
    "compress-progress.ps1",
    "convert-to-pdf.ps1",
    "install-context-menu.ps1",
    "uninstall-context-menu.ps1",
    "一键安装右键压缩.cmd",
    "卸载右键压缩.cmd",
    "README.md"
)) {
    Copy-Item -LiteralPath (Join-Path $projectRoot $name) -Destination (Join-Path $packageDir $name) -Force
}
Copy-Item -LiteralPath (Join-Path $buildRoot "dist\compress-pdf.exe") -Destination (Join-Path $packageDir "compress-pdf.exe") -Force
Compress-Archive -LiteralPath $packageDir -DestinationPath $zipPath -CompressionLevel Optimal -Force

Write-Host "打包完成：$zipPath"
