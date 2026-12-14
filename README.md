# QuickLook 返稿速览

在 Windows 资源管理器中选中 Word 返稿，按空格即可阅读改后全文。窗口直接定位到第一处可见的修订或批注。使用「上一处」「下一处」可按正文顺序核对。

- **定位**　点右侧条目跳到正文，再点同一条可回到该处。点正文高亮或批注意见，右侧会选中对应条目。同一处有多条意见时一并高亮。
- **对照**　新增和替换直接显示新文字，纯删除只显示「此处有删除」。把鼠标停在正文标记或右侧修订条目上可查看改动文字。很长的内容会在提示中截短。
- **筛选**　右侧漏斗按钮可按批注、修订和作者组合筛选。默认隐藏已解决的批注及格式修改，可在菜单中取消隐藏。批注及回复按一处计算，作者筛选会分别检查每条回复。筛选保留改后全文，每次打开恢复默认设置。
- **复制**　右侧复制按钮按正文顺序汇总当前筛选的全部意见，包括对应文字、作者、批注和回复、修改前后文字及可提取的删除内容。要复制正文选区，使用 `Ctrl+C`。

| 文件 | 按空格后的操作 |
| --- | --- |
| 带修订或批注的 DOCX | 以只读方式打开改后正文，定位修订和批注。 |
| 无修订、无批注的 DOCX | 由 QuickLook 原有 Office 查看器预览，普通文档和专利稿使用相同规则。 |
| DOC、XLS | 通过按钮在原目录生成 DOCX 或 XLSX。已有同名文件时，可查看已有文件或生成带「_已转换」后缀的新副本。 |

## 安装

1. 启动 QuickLook，在资源管理器中选中 `QuickLook.Plugin.PatentDocxViewer.qlplugin` 并按空格。
2. 点击安装并重启 QuickLook。保留 QuickLook 随附的 OfficeViewer，用于普通 Office 文档预览。

插件面向 Windows 和 QuickLook 4.6.0。返稿速览使用 WPF，根据文件保留的修订和批注进行定位。表格按行显示，公式以线性形式显示。DOC 和 XLS 转换分别使用本机的 Word 和 Excel。

QuickLook 启动后，插件会在空闲时用内存中的微型样本预热一次。期间不扫描文件夹，也不读取或缓存用户文档。新开的返稿窗口会跳过打开动画，其他格式沿用原设置。

## 从源码构建

在 Windows PowerShell 中运行 `.\build.ps1`。脚本使用 .NET Framework 自带的 C# 编译器，从当前用户的 QuickLook 安装目录读取 `QuickLook.Common.dll`，并在 `dist` 目录生成安装包。已发布的安装包见 [GitHub Releases](https://github.com/vvangpc/quicklook-docxviewer/releases)。

## 代码结构

- `Plugin` 根据扩展名分流。实际请求可取消后台的 `ReviewWarmup`，无需等待预热完成。`ReviewProbe` 流式检查 DOCX 中的修订和有效批注，读到首个匹配项即可返回。探测与正文读取共用 `Package` 的部件关系解析和 `ReviewMarkup` 的兼容分支规则。
- `ReviewTransition` 仅在 `Prepare` 阶段处理尚未显示且已有窗口句柄的 QuickLook 返稿窗口。沿用宿主的单窗口过渡控制方式，显示后复位。不修改 QuickLook 配置或系统动画设置。
- `ReviewReader` 在后台逐块读取正文，结合 `Numbering` 和 `ReviewComments` 生成按阅读顺序排列的定位点。每个窗口独占一份 `ReviewManuscript`。有图片时保留原压缩包的共享只读句柄，关闭预览时释放。
- `ReviewFilter` 复用已解析的正文，生成当前可见的定位点。`ReviewRanges` 计算跨段和重叠标记，`ReviewText` 按需生成悬停对照和复制文本。
- `ReviewPane` 优先呈现正文，随后创建侧栏。`ReviewEntries` 按索引创建访问过的条目，筛选后使用新的列表。`ReviewPageList` 在视口就绪时定位首处意见，管理虚拟分页和选区。`ReviewPageView` 排版文字和标记，`ReviewImageLoader` 合并相同图片的请求，并在页面移出时撤销尚未开始的任务。
- `OfficeConversion` 管理取消、超时和同名文件的顺延保存。`OfficeSession` 只管理本次转换的 Office 实例。关闭预览不取消已提交的转换。`QuickLookWindow` 核对窗口归属后再交给宿主匹配产物。升级 QuickLook 时需复核这里使用的宿主私有成员。

## 验证

在项目根目录用 Windows PowerShell 运行以下命令。测试不会安装插件或重启 QuickLook。

| 命令 | 范围 |
| --- | --- |
| `.\tests\run.ps1` | 编译后检查正文、分流、转换任务、宿主切换和离屏 WPF 控件。宿主切换使用测试替身。 |
| `.\tests\run.ps1 -Office` | 另用独立的 Word、Excel 实例转换临时样本，核对原件、公式、批注、并发命名及取消。 |
| `.\tests\benchmark.ps1` | 使用已编译的 DLL 分别测量分流与解析。每组预热一次，默认取 11 次中位数。可用 `-PluginAssembly` 指定旧版 DLL，比对输出摘要。耗时不包括宿主启动和窗口绘制。 |
| `.\tests\routing.ps1 -BenchmarkComments` | 测量 5000 条批注在首条命中、末条命中和无效引用等情形下的分流耗时。 |

验收打开速度时，分别记录 QuickLook 重启后的首次预览和连续预览。从资源管理器按空格开始，分别测量窗口出现和首处正文高亮显示。控件完成布局之后，桌面仍可能在播放窗口过渡。诊断时可只为测试进程设置 `QL_PATENT_FRAME_TIMING=1`，在临时目录的 `QL-Patent-Frames-*.log` 查看各阶段的 UTC 时间。日志不记录文件名或正文。
