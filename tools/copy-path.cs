using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;

static class Program {
    [DllImport("user32.dll", SetLastError = true)]
    static extern bool OpenClipboard(IntPtr hWndNewOwner);
    [DllImport("user32.dll", SetLastError = true)]
    static extern bool CloseClipboard();
    [DllImport("user32.dll", SetLastError = true)]
    static extern bool EmptyClipboard();
    [DllImport("user32.dll", SetLastError = true)]
    static extern IntPtr SetClipboardData(uint uFormat, IntPtr hMem);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern IntPtr GlobalAlloc(uint uFlags, UIntPtr dwBytes);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern IntPtr GlobalLock(IntPtr hMem);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool GlobalUnlock(IntPtr hMem);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern IntPtr GlobalFree(IntPtr hMem);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    static extern int MessageBox(IntPtr hWnd, string text, string caption, uint type);

    static void SetUnicodeText(string text) {
        if (text == null) text = "";
        int attempts = 15;
        while (!OpenClipboard(IntPtr.Zero)) {
            if (--attempts <= 0) throw new InvalidOperationException("无法打开剪贴板（可能正被其他程序占用）");
            Thread.Sleep(30);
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

    [STAThread]
    static int Main(string[] args) {
        try {
            if (args.Length == 0 || string.IsNullOrEmpty(args[0])) {
                throw new ArgumentException("未收到文件路径参数");
            }
            string input = string.Join(" ", args);
            if (!File.Exists(input) && !Directory.Exists(input)) {
                input = args[0];
            }
            string fullPath = Path.GetFullPath(input);
            SetUnicodeText(fullPath);
            return 0;
        } catch (Exception ex) {
            MessageBox(IntPtr.Zero, "复制路径失败：" + ex.Message, "复制路径", 0x10);
            return 1;
        }
    }
}