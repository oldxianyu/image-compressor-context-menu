# Office 转 PDF 与右键「压缩为PDF」工具

Windows 当前用户右键菜单增强工具，提供**「压缩为PDF」**、**「转为 PDF」**与**「深度压缩 PDF（更小）」**三个精准分工的右键入口，全程不覆盖原文件、不误关用户已打开的 Office/WPS 窗口。

## 右键菜单功能矩阵

| 菜单项 | 注册范围 | 效果说明 | 输出命名 |
|---|---|---|---|
| **压缩为PDF** (`CompressToPdf`) | PPT / Word、图片（JPG/PNG/BMP/TIF/GIF）、PDF | - **PPT/Word**：以屏幕优化模式导出临时 PDF，再经安全重编码深度压缩（保持矢量文字清晰、压缩嵌入大图）<br>- **图片**：自动 EXIF 纠偏、合理缩放与 JPEG 压缩，直接封装为标准单页 PDF<br>- **PDF**：快速无损结构优化压缩（不损失画质） | `原文件名-压缩.pdf` |
| **转为 PDF** (`OfficeToPdf`) | PPT / Word 常见格式（`.ppt/.pptx/.pptm/.pot*/.pps*/.doc/.docx/.docm/.dot*`） | 调用 Microsoft Office（自动回退 WPS）按高清打印标准导出 PDF，带统一进度窗口 | `原文件名-转PDF.pdf` |
| **深度压缩 PDF（更小）** (`PdfDeepCompressor`) | `.pdf` | 面向扫描件/大图 PDF，按 120 DPI + JPEG 质量 62 安全重编码图像对象并清理冗余结构 | `原文件名-压缩.pdf` |

> **说明**：
> - 旧版通配符「压缩文件」（`*\shell\FileCompressor`）已彻底移除，不再污染无关文件类型的右键菜单。
> - 若系统已配置外部独立版「复制文件绝对路径」（如 `copy-path.exe`），安装/卸载脚本均会自动识别并原样保留，绝不覆盖或误删。
> - 调用 Office/WPS COM 转换时，脚本会先复制临时副本至 `%TEMP%`，转换完毕后仅关闭脚本自己打开的文档；**绝不会强制关闭用户已打开的 PowerPoint / Word / WPS 窗口**。

## 模块结构

- `lib-common.ps1`：公共核心库（扩展名清单、日志滚动 `%LOCALAPPDATA%\ImagePdfContextMenu\logs\context-menu.log`、进度事件、路径去重、COM 安全释放、带超时的子进程调用、纯 .NET 单页 JPEG-in-PDF 封装）。
- `compress-to-pdf.ps1`：「压缩为PDF」主入口，按文件类型路由并编排两阶段压缩流程。
- `convert-to-pdf.ps1`：Office / WPS 转 PDF 模块，支持 `Print`（高清）与 `Screen`（屏幕优化）双模式与进程安全保护。
- `compress-pdf.ps1`：PDF 压缩引擎封装，优先调用同目录内置 `compress-pdf.exe`，无内置 exe 时回退本地 Python 3 + `PyMuPDF`。
- `compress-image.ps1`：图片预处理模块，支持 `-ToPdf` 直接输出压缩单页 PDF。
- `compress-progress.ps1`：统一 WinForms 进度窗口，采用 UTF-8 结果文件避免控制台代码页中文乱码，完成后支持一键“定位输出文件”。
- `install-context-menu.ps1` / `uninstall-context-menu.ps1`：注册表安装与卸载脚本。

## 安装与卸载

直接双击 `一键安装右键压缩.cmd` 或在 PowerShell 执行：

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\install-context-menu.ps1
```

卸载请双击 `卸载右键压缩.cmd` 或执行：

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\uninstall-context-menu.ps1
```

## 本机自检

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\smoke-test.ps1
python .\tests\smoke-pdf.py
```

## 打包分发

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\build-package.ps1
```


## 附加工具（`tools/`）

### 1. 原生极速路径复制（`tools/copy-path.cs`）
直接调用 Win32 `CF_UNICODETEXT` 写入剪贴板（绕开部分 Windows 环境下 `Set-Clipboard` / OLE 卡死的问题，且比每次启动 PowerShell 现场 `Add-Type` 编译快得多）。

```powershell
C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe /nologo /target:winexe /optimize+ /out:"$env:USERPROFILE\.local\bin\copy-path.exe" .\tools\copy-path.cs
```

### 2. 冗余右键菜单屏蔽 / 恢复（`tools/block-clutter-menus.ps1`）
通过 Windows 官方的 `HKCU\Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked` 安全可逆地屏蔽常见冗余菜单项（WPS 全家桶、Google 云端硬盘、Microsoft Defender 扫描），并可选写入 ToDesk `LegacyDisable`：

```powershell
# 屏蔽并重启资源管理器立即生效
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\block-clutter-menus.ps1 -HideToDesk -RestartExplorer

# 一键恢复
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\block-clutter-menus.ps1 -Restore -RestartExplorer
```
