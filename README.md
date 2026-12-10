# QuickLook 专利文档预览

在 Windows 资源管理器里选中文档并按空格，即可阅读专利稿、核对批注与修订，或将旧版 Office 文件转换为新副本。

| 文件 | 按空格后的操作 |
| --- | --- |
| DOCX | 普通文档默认显示 Word 原版排版，含专利特征、批注或修订的文档默认进入专利透视。两种视图均可选中文字、跨段复制；点击「用 Word 打开」可编辑原件。 |
| DOC、XLS | 按钮分别生成同目录的 DOCX、XLSX。存在同名目标时，可查看已有文件或另存带「_已转换」后缀的新副本。 |
| XLSX | 由 QuickLook 内置查看器预览。 |

专利透视提供修订、终稿和原稿三种阅读状态，支持批注定位、权利要求引用检查、附图标记、搜索及按筛选条件复制意见。预览界面固定为浅色。

## 安装

1. 从 [Releases](https://github.com/vvangpc/quicklook-docxviewer/releases/latest) 下载 `QuickLook.Plugin.PatentDocxViewer.qlplugin`。
2. 启动 QuickLook，在资源管理器选中安装包并按空格，点击安装并重启 QuickLook。
3. 选中 DOCX 按空格预览。若此前另装了 OfficeViewer v6，请先停用该扩展。保留 QuickLook 随附的 OfficeViewer，以便预览表格和演示文稿。

已验证环境为 64 位 Windows、QuickLook 4.6.0 和 64 位 Microsoft 365 桌面版。透视页使用 WebView2 Runtime。原版排版及 DOC 转换需要 Word，XLS 转换需要 Excel。

## 从源码构建

在 Windows PowerShell 中运行 `.\build.ps1`。脚本使用 .NET Framework 自带的 C# 编译器，从当前用户的 QuickLook 安装目录读取 `QuickLook.Common.dll`，并从已安装的 `QuickLook.Plugin.PDFViewer-Native` 插件目录读取 WebView2 SDK 程序集和原生加载器。构建完成后可在 `dist` 中找到安装包。

`tests/core.ps1` 检查文档识别、文本解析与复制；`tests/office.ps1` 在本机 Word 和 Excel 上验证转换产物及原件保护。
