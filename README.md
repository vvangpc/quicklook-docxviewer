# QuickLook 返稿速览

在 Windows 资源管理器中选中 Word 返稿，按空格即可阅读改后正文。右侧「修订和批注」按正文顺序列出每一处改动。点任意条目即可跳到对应文字，也可以用「上一处」「下一处」依次核对。

新增和替换的文字在句中高亮，纯删除的位置显示「此处有删除」。批注随对应段落显示。定位依据是文件中保留的 Word 修订记录和批注。

| 文件 | 按空格后的操作 |
| --- | --- |
| 带修订或批注的 DOCX | 以只读方式打开改后正文，定位修订和批注。 |
| 无修订、无批注的 DOCX | 由 QuickLook 原有 Office 查看器预览，普通文档和专利稿使用相同规则。 |
| DOC、XLS | 通过按钮在原目录生成 DOCX 或 XLSX。已有同名文件时，可查看已有文件或生成带「_已转换」后缀的新副本。 |

## 安装

1. 启动 QuickLook，在资源管理器中选中 `QuickLook.Plugin.PatentDocxViewer.qlplugin` 并按空格。
2. 点击安装并重启 QuickLook。保留 QuickLook 随附的 OfficeViewer，用于普通 Office 文档预览。

插件面向 Windows 和 QuickLook 4.6.0。返稿速览使用 WPF；DOC 和 XLS 转换分别使用本机的 Word 和 Excel。

## 从源码构建

在 Windows PowerShell 中运行 `.\build.ps1`。脚本使用 .NET Framework 自带的 C# 编译器，从当前用户的 QuickLook 安装目录读取 `QuickLook.Common.dll`，并在 `dist` 目录生成安装包。已发布的安装包见 [GitHub Releases](https://github.com/vvangpc/quicklook-docxviewer/releases)。

`tests/core.ps1` 检查改后正文与批注定位，`tests/routing.ps1` 检查文件分流，`tests/office.ps1` 使用本机 Word 和 Excel 验证转换产物及原件保护。
