# RelaxExcel

Windows 截图收集与 Excel 排版工具。支持图片或文件夹拖入、文件夹监控、手动导入，提供图片卡片与放大预览、DPI 感知缩放、有序规则、逐行/节省空间排列，以及 Microsoft Excel COM 导出；可选择捆绑的 Greenshot 截图。另提供完全离线的 Excel 样式分析/去重工具，显示工作表样式与优化前后效果，并输出到新工作簿。界面使用 Avalonia XAML + C#，支持明亮/黑暗主题和简体中文、日本語、English、한국어切换。

## 版本与下载

主分支提供默认关闭的**有损实验功能**。历史安装包以对应版本为准。自动化校验通过不等于完成 Microsoft Excel 兼容性验收。

RelaxExcel 原名 RelaxCat。旧版升级继续使用原安装目录和设置。从 v0.6.1 起，便携版入口为 `RelaxExcel.exe`。

[下载 RelaxExcel v0.6.1](https://github.com/nanaminato/RelaxExcel/releases/tag/v0.6.1) · [查看更新说明](docs/releases/v0.6.1.md) · [全部版本](https://github.com/nanaminato/RelaxExcel/releases)

当前使用 [RelaxPack 构建](docs/packaging.md)。除非用户明确要求自包含，安装包和便携包均依赖目标机的 [.NET 10 x64 Runtime](https://dotnet.microsoft.com/download/dotnet/10.0)，无需单独安装 Desktop Runtime。历史附件可能采用不同格式。

- 安装版 `RelaxExcel-<版本>-Setup.exe` 按当前用户安装，并创建开始菜单快捷方式。
- 便携版 `RelaxExcel-<版本>-portable.zip` 请完整解压到独立目录，运行 `RelaxExcel.exe`。

需要 Windows 10 或更新版本、x64。图片导出、复制工作表模板和内容选择需要本机安装桌面版 Microsoft Excel。普通建表、图片提取、图片导入与预览、离线样式分析和优化均可独立使用。捆绑 Greenshot 另需 .NET Framework 4.8。

## 界面预览

界面采用 Windows 11 Fluent 风格。窗口变窄时左侧导航自动收为图标，悬停可查看提示。使用左上角返回按钮或 Alt+← 回到上一页。图片导入与导出命令在图片工作台显示，其他页面仍可直接拖入图片或文件夹。

以下截图展示主分支界面，使用合成图片和示例工作簿。优化结果因工作簿而异。

| 图片工作台（浅色） | 图片工作台（深色） |
| :---: | :---: |
| ![浅色工作台中的图片卡片和导出勾选框](docs/images/workspace-light.png) | ![深色工作台中的图片卡片和导出勾选框](docs/images/workspace-dark.png) |

| 独立预览窗口（100%） | 放大查看细节（150%） |
| :---: | :---: |
| ![按原始大小查看图片和底部工具栏](docs/images/preview.png) | ![深色主题下放大并拖动后的图片局部](docs/images/preview-zoom.png) |

| 工作簿生成器 | Excel 排版设置 |
| :---: | :---: |
| ![按每组两个编号生成五张工作表并设置整列背景色](docs/images/toolbox-generator.png) | ![设置图片间距、单元格对齐和导出起始位置](docs/images/settings-excel.png) |

| Excel 样式分析 | 批量优化 |
| :---: | :---: |
| ![工作表样式预览和重复格式统计](docs/images/excel-style-analysis.png) | ![两个子文件夹中六个工作簿的处理结果](docs/images/excel-batch.png) |

| 优化结果（浅色） | 优化结果（深色） |
| :---: | :---: |
| ![浅色主题下的格式数量变化和校验结果](docs/images/excel-style-result.png) | ![深色主题下的格式数量变化和校验结果](docs/images/excel-style-result-dark.png) |

## 从源码运行

需要构建用 .NET SDK 10.0.300（见 `global.json`，允许同一功能带的补丁更新）。SDK 已包含运行时；桌面应用与 Excel COM 工作流请在 Windows 上运行。

```powershell
dotnet run --project src/RelaxExcel.App -c Release
```

也可启动构建生成的 `src/RelaxExcel.App/bin/Release/net10.0-windows/RelaxExcel.exe`。

**在 Rider 中调试**时，选择 `Debug | Any CPU`。默认项目配置通过系统 `dotnet` 启动 `RelaxExcel.dll`，Debug 不生成独立 EXE，避免工作区的低完整性标签阻止 Rider 热重载管道连接。Release 仍生成 `RelaxExcel.exe`。

如果 Rider 仍尝试启动旧 EXE，请重新加载项目，或使用仓库中的 `RelaxExcel (dotnet)` 运行配置。该配置默认使用 `C:\Program Files\dotnet\dotnet.exe`。也可以在普通 PowerShell 中从仓库根目录运行以下命令，无需管理员权限。

```powershell
dotnet build src/RelaxExcel.App -c Debug
dotnet ./src/RelaxExcel.App/bin/Debug/net10.0-windows/RelaxExcel.dll
```

## 导出图片

1. 点击「导入图片」选择本地 PNG、JPEG 或 BMP，或把多张图片、文件夹直接拖入窗口——文件夹会递归导入子文件夹中的图片。首页以卡片展示每张图片；取消「参与导出」勾选可保留图片但不导出。卡片上的「复制」复制原始图片到剪贴板，「移除」只移出队列，不删除源文件。
2. 点击缩略图打开独立预览窗口。窗口默认最大化，可还原后调整大小或移至另一块屏幕。预览中的导出勾选框与卡片同步。
   - 滚轮以鼠标位置为中心缩放，放大后按住左键拖动。双击可在适应窗口与原始大小之间切换。适应窗口恰好为 100% 时，双击放大到 200%。
   - 点击缩放百分比或按 `1` 按原始像素查看，按 `0` 适应窗口。也可以使用 `+`、`-` 或滑块调整倍率。
   - 左右方向键切换图片，`F11` 切换全屏。全屏时将鼠标移至屏幕底部可调出工具栏。`Esc` 先退出全屏，再关闭预览。
   - 常见 4K 截图保留原始分辨率。超过约 2500 万像素或长边超过 16384 像素时，预览会等比缩小以限制内存占用。复制和导出仍使用原图。
3. 首页提供默认缩放比例、节省空间排列、排序与全部移除。点击左侧「设置」或「详细设置」，在「尺寸与规则」「Excel 排版」「外观与语言」独立设置页面调整其他选项。空模板使用 Excel 默认模板。顶部「切换明暗」也可快速切换主题。
4. 点击「导出到 Excel」，仅按队列顺序导出已勾选图片。首次创建工作簿，后续复用，导出前清空目标工作表中的全部图片并重新排版（保留单元格内容和非图片图形）；如果已关闭则重新创建。导出前会重新规范工作表行高、列宽，可能影响该工作表的原有内容。
5. 在 Excel 中自行保存。关闭 RelaxExcel 不会强行关闭已导出的工作簿。主题、语言、导出、截图和排序设置会自动保存，重启后恢复；图片队列仍仅保留在当前会话。连续输入会合并保存，关闭时立即保存。设置文件带版本号和备份，主文件损坏时尝试备份，两者都无效时使用默认设置并提示。

## 工作区整理

- 默认按文件最后修改时间从早到晚排列，导入完成后自动插入到正确位置，也适用于监控收到的新截图。可以切换为从晚到早或导入顺序；相同时间保持导入顺序。文件时间在导入时读取，之后修改磁盘文件不会自动重新排序。
- 也可以把多张图片或文件夹拖入窗口导入：文件夹按名称顺序递归展开子文件夹，同一张图片重复拖入只导入一次，非图片文件忽略；无法读取的文件夹在状态栏提示，其余内容照常导入。
- 导出和预览沿用当前工作区顺序；排序不会改变图片的导出勾选状态。
- 「全部移除」清空所有图片并释放预览和缩略图，只移出工作区，保留源文件及 Excel 中已导出的内容。导入或导出过程中不可清空；监控继续运行，后续新截图仍会进入工作区。

## 截图与文件夹监控

1. 点击左侧「截图与监控」，选择「Greenshot（随应用捆绑）」或「仅监控文件夹」，指定截图文件夹，然后点击「应用并启动」。默认关闭，不会在未选择时接管系统截图。
2. Greenshot 模式首次启动会从随应用分发的 ZIP 校验并解压官方便携预发行包，无需另装 Greenshot。当前捆绑版本为 `1.4.371-g78211b16d9`，适用于 Windows 10+ x64，需要 .NET Framework 4.8。来源、校验和及上游许可证位于 `vendor/greenshot/`，发布目录也包含这些文件。
3. 首次初始化后保留 Greenshot 的独立配置。截图快捷键、输出方式和保存目录请在 Greenshot 自身的设置中调整；RelaxExcel 启动集成时读取保存目录。修改保存目录后在 RelaxExcel 重新应用集成。
4. 文件夹模式不启动 Greenshot，可配合其他截图软件。只监听指定目录本层的 PNG/JPEG/BMP；启动时已有文件不会批量导入。新建、改写和原子重命名的图片等待稳定且可读取后进入现有队列，默认勾选导出；重复通知不会重复导入，暂时失败会重试。手动导入/Excel 导出忙碌时排队，完成后继续导入。
5. 修改来源、路径、快捷键后重新点击「应用并启动」。点击「停止监控」或选择「关闭」并应用，会解除监听并停止自有 Greenshot。启动过程中也可点击停止取消启动。关闭 RelaxExcel 会先取消当前工作、停止监控、清理自有进程树；截图文件会保留。

Greenshot 每个用户会话只允许运行一个实例。如果其他 Greenshot 已运行，RelaxExcel 会明确报错，保留其他实例；请手动退出它，或改用仅监控文件夹。Greenshot 意外退出会显示错误并停止监控，可重新应用启动。配置会自动保存。已选择集成时，下次启动 RelaxExcel 会自动启动 Greenshot 并监控。

图片原始像素不重采样，DPI 使用统一倍率参与尺寸计算，宽高保持源图片比例。重新规范 Excel 行列尺寸时也会保护已有图片的尺寸，并保留随单元格移动和缩放的设置。默认一图一行；节省空间模式按设计宽度换行。

在「设置 → Excel 排版」中：

- 「起始行」「起始列」指定第一张图片所在的单元格，默认第 1 行、第 1 列（A1），图片对齐单元格左上角。行列从 1 开始计数。每次导出先清空旧图片，再从配置的起始行开始；起始列也用于后续每行的左边界。设置自动保存，下次导出会按新设置替换旧图片。旧版 XLS 工作表按其实际行列上限检查。

- 水平和垂直间距可以分别选择「磅（pt）」或「单元格」，支持小数。1 个水平单元格对应规范化后的实际列宽，1 个纵向单元格对应实际行高。例如行高 18 pt 时，纵向 1.5 个单元格为 27 pt。列宽仍使用 Excel 字符单位，不能直接把 2.38 字符当成 2.38 pt；转换由 Excel 实际测量。
- 任一间距选择「单元格」后，可勾选「图片起点对齐单元格边缘」（默认关闭）。留足设定间距后，下一张图片的左边缘向右对齐列线，下一行图片的上边缘向下对齐行线。已在格线上的起点保持不变，使用磅的方向不受影响。节省空间模式按对齐后的位置判断是否换行。
- 「显示工作表网格线」控制目标工作表的网格线显示，默认开启，随工作簿保存。
- 勾选「导出后选中工作表全部图片」，成功导出后会在 Excel 中选中目标工作表的所有图片，不选中非图片对象，也不修改首页图片队列的勾选状态。默认关闭；取消或失败不执行全选。

规则按「单行条件 + 下一行 scale 赋值」成对填写，例如：

```text
width >= 1920 or height >= 1080
scale = 0.5

width < 1000 and height < 800
scale = 0.9
```

支持 `width`、`height`（原始像素）、`dpi`、`dpiX`、`dpiY`、`aspectRatio`；比较运算符 `< <= > >= == !=`；`and` 优先于 `or`，暂不支持括号。首条命中即生效，未命中时保持比例适配设计目标，并限制回退放大倍数。

「取消」在当前图片/COM 操作完成后生效，保留已完成的部分。再次导出会先清空目标工作表中的图片，再重新导出当前勾选的图片。源文件需保留至导出或复制完成。

## Excel 工具箱

从左侧「Excel 工具箱」切换工作簿生成器、内容选择器和图片提取器。普通建表和提取原图可以离线使用。复制模板和直接选中内容需要桌面版 Microsoft Excel。

### 工作簿生成器

点击命名示例，调整参数，检查右侧预览后创建 `.xlsx`。也可粘贴名称列表，每行一个。一次最多生成 1000 张工作表，名称不区分大小写，不能重名。

| 命名模板 | 参数 | 结果 |
| --- | --- | --- |
| `No.{n}` | 1 到 10 | No.1、No.2 … No.10 |
| `1-1-{n}` | 1 到 10 | 1-1-1、1-1-2 … 1-1-10 |
| `1-1-{start}~1-1-{end}` | 1 到 10，每组 2 个 | 1-1-1~1-1-2 … 1-1-9~1-1-10，共 5 张 |
| `Case_{index:000}` | 1 到 5，步长 2 | Case_001、Case_002、Case_003 |
| `{a}-{b}-{c}` | 2 × 3 × 5 | 1-1-1 … 2-3-5，共 30 张 |
| `{date:yyyy-MM-dd}` | 输入起止日期 | 每天一张，包括首尾两天 |

`{n}` 和 `{start}` 代表组内首个编号，`{end}` 取实际末号，`{index}` 从 1 依次递增。最后一组不足时保留该组。

如需套用版式，先在 Excel 打开模板，勾选「复制已打开的 Excel 工作表作为模板」，刷新列表并指定工作簿和工作表。新工作簿中的文本常量可包含 `{sheet}`、`{index}`、`{total}`、`{today}`，分别替换为工作表名称、序号、总数和当天日期。公式不做替换。完成后请在 Excel 中另存。

#### 工作表格式

行高（pt）和列宽（字符）可以分别设置，留空时沿用 Excel 默认值或模板原值。网格线可选「沿用原设置」「显示」「隐藏」。设置应用于所有新工作表，自动保存，和图片导出的排版设置相互独立。

展开「高级选项 · 整列背景色」，点击「添加颜色规则」。每行可以指定一个或多个列号、列字母或连续范围，例如 `A, 3, E:G`。点击色块或输入 `#RRGGBB` 颜色值。同一列只能出现在一条规则中。要取消某条规则，点击该行的 ×。复制模板时仅修改新工作簿的对应列。

### 内容选择器

打开 Excel 工作簿，结束单元格编辑，点击「刷新列表」并选择可见工作表。在「浮动对象」或「单元格」中勾选一个或多个类型，点击「统计匹配数」或「在 Excel 中选中」。无匹配时保留原选区。范围留空时查找所有对象或已使用的单元格，也可以填写 `A1:F30`。对象按左上角位置筛选，可限制名称和最小宽高（pt）。日期计入数字常量，公式按公式类型匹配。

### 图片提取器

浏览本地未加密的 `.xlsx` 或 `.xlsm`，选择全部或单张工作表，再选择输出目录。工具按表提取浮动图片的嵌入原文件，重复引用逐次保存，外部链接不下载。输出目录以 `-images` 结尾，重名时增加序号。提取结果保留原始尺寸，不应用 Excel 中的裁剪和缩放。可勾选将 PNG、JPEG、BMP 导入图片工作台。

## Excel 样式优化

离线分析 `.xlsx` / `.xlsm` 的样式表、引用关系和预计输出，不依赖 Excel。`.xls` 和加密工作簿不支持。源路径不能作为输出路径；请始终保留原件，使用独立输出目录。

### 选择处理模式

| 模式 | 开关 | 行为与边界 |
| --- | --- | --- |
| 默认优化 | 无 | 在已覆盖的引用范围内合并等价定义；保留命名样式身份及其基础 XF 所属关系。未知依赖会阻止索引改写。 |
| 未引用样式回收 | `--gc` | 默认关闭。仅回收已知引用图内不可达的定义；命名样式仍作为保留根。 |
| 复制名称清理 | `--remove-copied-named-styles` | 默认关闭。删除满足严格候选条件的复制名称；外部模板或程序仍可能依赖这些名称，必须先审核候选。 |
| 破坏性样式清理 | `--destructive-styles` | 默认关闭的有损实验功能。除 Normal 外删除命名样式与基础 XF 身份，断开继承，并执行回收。可能改变当前外观、保护、宏与后续编辑行为。 |

**有损输出的 `Verified=true` 仅表示选定结构校验通过，不表示外观或行为等价。** Microsoft Excel 原生打开、保存、重开及打印的完整验收仍待完成。模式细节见 [样式优化指南](docs/excel-style-optimizer.md) 和 [有损模式说明](docs/destructive-style-cleanup.md)。新增兼容处理及其适用版本见 [Office 元数据兼容验证](docs/destructive-compatibility-validation.md)。

### 单文件与批量使用

1. 打开「Excel 优化」，选择工作簿，确认模式后点击「分析」。查看 `styles.xml` 未压缩大小、各分区数量、预计删除数和跳过原因；“重复”或“未引用”数量不等于可删除数量。
2. 查看工作表样式预览，再选择「优化并另存为…」。原文件不改写；单文件输出位置若已有文件，可能被替换，请选新路径。
3. 完成后检查实际变化、校验范围及警告，并在目标 Excel 版本上打开输出进行复核。无可执行变化不代表失败，也不能把 ZIP 重新压缩算作样式删除。
4. 单文件确认符合预期后再使用「批量优化」。默认递归，保留相对子目录，默认保留原文件名；可勾选追加 `-optimized`（单文件与批处理共享，重启后保留）；已存在输出默认跳过，显式勾选覆盖后才替换，但始终禁止覆盖输入原件。请选择独立输出目录。逐文件显示结果，单个失败后继续，其余已完成结果保留。

分析与样式预览不展示单元格值、公式或批注。**完整报告、日志和截图仍可能包含路径、工作表名、命名样式名、格式代码或扩展标识**，分享前需审核。空白单元格不代表工作簿已完全去除敏感信息。

### 命令行

```powershell
# 只读分析；--json 输出机器可读结果
dotnet run --project tools/RelaxExcel.ExcelTool -c Release -- analyze path\to\book.xlsx --json

# 默认模式，输出目录须已存在，输出文件请选择新路径
dotnet run --project tools/RelaxExcel.ExcelTool -c Release -- optimize path\to\book.xlsx --output path\to\book.optimized.xlsx

# 批量处理，默认递归且跳过已有输出
dotnet run --project tools/RelaxExcel.ExcelTool -c Release -- batch path\to\input --output-dir path\to\output
```

三个命令均支持上表中的模式开关。保留 `.xlsx` / `.xlsm` 输入扩展名；宏二进制保留不代表宏行为已验证。遇到拒绝访问、跳过或无明显缩减时，按 [故障排查与验收](docs/excel-style-optimizer.md#故障排查) 检查原因，不要关闭系统保护来强行写入。

## 验证

[模块边界与验证流程](docs/architecture.md) 列出了项目依赖、取消行为、基准范围及本机集成要求。在 Windows 上用 PowerShell 7.3 或更新版本运行以下命令。

~~~powershell
./tools/verify-release.ps1
# 可选，增加本机 Excel 导出实测和工作区 RelaxPack 打包校验
./tools/verify-release.ps1 -Excel -Package
~~~

也可按需单独运行以下命令。

```powershell
dotnet build RelaxExcel.sln -c Release
dotnet test RelaxExcel.sln -c Release --no-build
dotnet run --project tests/RelaxExcel.App.SmokeTests -c Release --no-build
# 只跑 Excel 样式优化页面流程：生成 artifacts/excel-tool-sample.xlsx、执行分析/优化并截图
dotnet run --project tests/RelaxExcel.App.SmokeTests -c Release --no-build -- --excel-tool-only
# 只跑 Excel 批量优化页面流程
dotnet run --project tests/RelaxExcel.App.SmokeTests -c Release --no-build -- --excel-batch-only
# 可选：实际启动测试专用 Excel，导出并验证，然后关闭该测试实例
dotnet ./tests/RelaxExcel.App.SmokeTests/bin/Release/net10.0-windows/RelaxExcel.App.SmokeTests.dll --excel
# 仅在带低完整性标签的构建目录中，通过 exe 验证导出提示，不应启动 Excel
./tests/RelaxExcel.App.SmokeTests/bin/Release/net10.0-windows/RelaxExcel.App.SmokeTests.exe --excel-low-integrity
# 可选：真实 Greenshot 截图链路、切换、异常退出、关闭清理
# 需要没有其他 Greenshot 正在运行；测试恢复鼠标原位置，只清理自己的进程
dotnet ./tests/RelaxExcel.App.SmokeTests/bin/Release/net10.0-windows/RelaxExcel.App.SmokeTests.dll --greenshot --excel
```

以上是验证命令，不是本分支全部通过的声明。Core 测试包含 Excel 样式分析、去重映射、包保留、合并单元格与批量扫描/继续处理的用例；无界面冒烟测试用于检查页面与模型流程，不能代替 Windows 桌面与 Excel 实测。版本化验证记录见 [样式引用图验证](docs/excel-style-graph-validation.md) 和 [有损模式验证](docs/destructive-style-cleanup.md#verification-performed)。直接集成 Windows 原生截图工具及更多图片格式仍待后续实现。产品意图入口为 `.singularity/README.md`，截图集成验证记录为 `docs/capture-validation.md`，Excel 样式优化记录为 `docs/excel-style-optimizer.md`。

## 许可证

本项目采用 [The Unlicense](LICENSE)，将作品贡献到公共领域：可自由复制、修改、分发、商用或闭源再分发，无需署名。软件按现状提供，不附带任何担保。

随应用分发的 Greenshot 是独立的第三方程序，遵循 **GPL v3**，不受上述授权影响。分发时须保留其许可证与对应的未修改源码，详见 [`vendor/greenshot/README.md`](vendor/greenshot/README.md)。界面与图像处理依赖（Avalonia、SkiaSharp 等）以 MIT 许可发布，具体版本与许可声明见各自的 NuGet 包。

界面翻译维护在 `src/RelaxExcel.App/Localization/` 下的 `zh-CN.json`、`ja-JP.json`、`en-US.json`、`ko-KR.json`，构建/发布时复制到应用目录。语言包格式、回退行为及校验命令见 [本地化说明](docs/localization.md)。
