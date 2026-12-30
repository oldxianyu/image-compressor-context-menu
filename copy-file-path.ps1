param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string] $InputPath
)

$ErrorActionPreference = "Stop"

try {
    if (-not (Test-Path -LiteralPath $InputPath)) {
        throw "路径不存在：$InputPath"
    }

    $fullPath = [System.IO.Path]::GetFullPath($InputPath)

    # 直接调用 Win32 API 写入 CF_UNICODETEXT，避免 Set-Clipboard 在部分环境下卡死或产生多余换行
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class NativeClipboard {
    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool OpenClipboard(IntPtr hWndNewOwner);
    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool CloseClipboard();
    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool EmptyClipboard();
    [DllImport("user32.dll", SetLastError = true)]
    private static extern IntPtr SetClipboardData(uint uFormat, IntPtr hMem);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GlobalAlloc(uint uFlags, UIntPtr dwBytes);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GlobalLock(IntPtr hMem);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GlobalUnlock(IntPtr hMem);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GlobalFree(IntPtr hMem);

    public static void SetUnicodeText(string text) {
        if (text == null) text = "";
        int attempts = 10;
        while (!OpenClipboard(IntPtr.Zero)) {
            if (--attempts <= 0) throw new InvalidOperationException("无法打开剪贴板（可能正被其他程序占用）");
            System.Threading.Thread.Sleep(50);
        }
        try {
            if (!EmptyClipboard()) throw new InvalidOperationException("清空剪贴板失败");
            int byteCount = (text.Length + 1) * 2;
            IntPtr hGlobal = GlobalAlloc(0x0042, (UIntPtr)byteCount);
            if (hGlobal == IntPtr.Zero) throw new OutOfMemoryException("GlobalAlloc 失败");
            IntPtr target = GlobalLock(hGlobal);
            if (target == IntPtr.Zero) {
                GlobalFree(hGlobal);
                throw new InvalidOperationException("GlobalLock 失败");
            }
            try {
                Marshal.Copy(text.ToCharArray(), 0, target, text.Length);
            } finally {
                GlobalUnlock(hGlobal);
            }
            if (SetClipboardData(13, hGlobal) == IntPtr.Zero) {
                GlobalFree(hGlobal);
                throw new InvalidOperationException("SetClipboardData 失败");
            }
        } finally {
            CloseClipboard();
        }
    }
}
"@
    [NativeClipboard]::SetUnicodeText($fullPath)
} catch {
    Add-Type -AssemblyName System.Windows.Forms
    [void] [System.Windows.Forms.MessageBox]::Show(
        "复制文件绝对路径失败：$($_.Exception.Message)",
        "复制路径",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    )
    exit 1
}
