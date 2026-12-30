@echo off
setlocal
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0uninstall-context-menu.ps1"
if errorlevel 1 (
    echo Uninstallation failed.
    pause
    exit /b 1
)
echo.
echo Uninstallation completed. The right-click "压缩为PDF", "深度压缩 PDF" and "转为 PDF" menus were removed.
pause
