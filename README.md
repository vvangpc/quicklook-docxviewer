# QuickLook DOCX 极速预览与返稿速览

面向 Windows 与 QuickLook 4.6.0 的纯 WPF `.docx` 极速预览插件。在资源管理器中选中任意 `.docx` 文档按空格即可毫秒级打开阅读，无需等待本机 Word 预览器冷启动；当文档包含修订或批注时，自动切入审阅分栏并定位到第一处可见意见。

| 文件类型 | 按空格后的行为 |
| --- | --- |
| 普通无修订、无批注的 DOCX | 全宽居中纯净阅读，不显示审阅工具栏与右侧侧栏，支持直接选区复制（`Ctrl+C`）。 |
| 带修订或批注的 DOCX | 以只读方式呈现改后全文，自动定位首处可见意见并显示右侧审阅列表。 |
| DOC、XLS | 显示一键转换页，通过后台独立 Word / Excel 在原目录生成 DOCX / XLSX 并自动切入预览；已有同名文件时可查看已有文件或顺延保存为 `_已转换` 新副本。 |

> 忽略以 `` `~$` `` 开头的 Word 临时锁文件；`.xlsx`、`.pptx` 等其他格式交由 QuickLook 原有插件处理。

## 审阅交互

- **定位**：点右侧条目跳到正文，再点同一条可滚回该处；点正文高亮或批注文本，右侧自动选中对应条目并高亮同位置的其他重叠意见。使用顶部「上一处」「下一处」可按正文顺序逐条核对。
- **对照**：新增与替换直接呈现改后文字，纯删除以「此处有删除」标记。鼠标悬停在正文修订标记或右侧条目上可查看修改前后对照（长内容自动截短）。
- **筛选**：右侧漏斗按钮支持按全部 / 仅批注 / 仅修订、作者及「隐藏已解决批注」「隐藏格式修改」组合筛选（两项默认隐藏，每次打开恢复默认）。若文档仅含格式修改或已解决批注，仍保留审阅栏以便随时取消隐藏查看。
- **复制**：右侧复制按钮按正文顺序汇总当前筛选的全部意见（含对应正文、作者、批注与回复、修改前后文字）；正文选区复制使用 `Ctrl+C`。

## 安装与部署

1. 在 Windows PowerShell 中运行 `.\build.ps1`，脚本调用系统自带 .NET Framework C# 编译器生成 `dist\QuickLook.Plugin.PatentDocxViewer.qlplugin`。
2. 运行 `.\deploy.ps1` 自动备份旧版、部署新包并重启 QuickLook；或在资源管理器中选中 `.qlplugin` 按空格安装。

## 代码结构（9 个核心模块）

- `src/Plugin.cs`：插件入口、O(1) 扩展名路由、`Prepare` 阶段提前异步预加载与跳过首开 DWM 窗口过渡动画。
- `src/Host.cs`：预览宿主容器（预加载已完成时同步首帧直出）、WPF 原生窗口按键事件、DOC / XLS 转换页与 `QuickLookWindow` 原窗跳转。
- `src/Package.cs`：共享只读 ZIP 包装、无尾部空转的正文流式块读取、内部部件关系规范化及线程安全媒体字节读取。
- `src/Numbering.cs`：`XmlReader` 单遍流式索引 `styles.xml`（跳过默认样式与潜藏样式块）与按需延迟加载 `numbering.xml`。
- `src/ReviewModel.cs`：文稿数据模型、筛选器（`ReviewFilter`）与 64 位区间定位表（`ReviewRanges`）。
- `src/ReviewReader.cs`：流式 OpenXML 正文/表格/页眉页脚/脚注读取、无闭包分配的属性变更扫描、按需批注线程加载与 OMML 公式线性化。
- `src/ReviewPane.cs`：无修订纯净全宽模式与审阅分栏模式、惰性虚拟化侧栏列表、筛选菜单及直写 `CF_UNICODETEXT` 剪贴板。
- `src/ReviewPageList.cs`：按 24 段分页的虚拟化正文列表、极简无壳 `RichTextBox` 模板、跨页拖选、并发图片加载器与单遍解码 / EMF 像素直转。
- `src/OfficeConverter.cs`：基于独立后台 STA 线程与进程归属核验的 DOC / XLS 只读转换，支持取消、30 秒超时与同名顺延发布。

## 验证

在项目根目录使用 Windows PowerShell 运行以下命令（均不会修改已安装的 QuickLook 插件）：

| 命令 | 说明 |
| --- | --- |
| `.\tests\run.ps1` | 编译并执行核心路由/解析回归（`core.ps1`）及离屏 WPF UI / 图像解码验证（`ui.ps1`）。 |
| `.\tests\run.ps1 -Office` | 额外调用本机 Word / Excel 验证原生 DOC / XLS 转换、公式、批注、并发顺延与取消。 |
| `.\tests\benchmark.ps1` | 测量分流（`CanHandle`）与解析（`ReviewReader.Read`）耗时中位数（含大样式表普通文档场景）。 |
