@echo off
setlocal
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0install-context-menu.ps1"
if errorlevel 1 (
    echo Installation failed.
    pause
    exit /b 1
)
echo.
echo Installation completed.
echo Right-click PPT/Word/Images/PDF for "压缩为PDF", PPT/Word for "转为 PDF", or PDF for "深度压缩 PDF（更小）".
echo To remove the menus later, double-click "卸载右键压缩.cmd" in this folder.
pause
