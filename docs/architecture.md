# 模块边界与验证流程

## 项目依赖

| 项目 | 直接引用 | 职责 |
| --- | --- | --- |
| RelaxExcel.Core | 无 | 图片尺寸与缩放规则、排版、导出协议、拖放路径解析、快捷键解析 |
| RelaxExcel.Excel | 无 | 本地 OOXML 分析、样式优化、验证、输出、批量任务、工作簿生成和原图提取 |
| RelaxExcel.Application | Core、Excel | 操作互斥、取消、图片导入和导出、截图生命周期、单文件与批量用例 |
| RelaxExcel.Infrastructure.Windows | Application | Excel COM、Windows 图像元数据、Greenshot、设置文件读写 |
| RelaxExcel.App | Application、Infrastructure.Windows | Avalonia 视图、样式、视图模型、窗口交互、缩略图缓存和依赖组装 |
| RelaxExcel.ExcelTool | Excel | 命令行解析与报告 |

桌面项目使用轻量 MVVM。窗口处理文件选择器、焦点、剪贴板、快捷键和关闭请求。视图模型保存页面状态，配套的 Actions 将服务结果转换成可本地化的状态。应用层不引用 Avalonia。文件夹监控使用跨平台的 FileSystemWatcher，放在 Application/FileMonitoring 中，以便在无 Windows 桌面环境下测试。使用独立库的调用方需要同步更新项目引用和命名空间前缀。离线工作簿处理代码位于 `RelaxExcel.Excel` 项目。CLI 参数、设置 JSON 和语言包格式保持兼容。

## 任务与资源

- 前台操作从开始解析文件夹至结束导入都持有同一个 OperationCoordinator 操作对象。释放时通知等待者。已结束或已取消的任务不能再更新进度。截图提供程序的启动与停止单独串行，监控导入等待前台空闲。
- ExcelSession 通过专用 STA 调度器调用 WorkbookManager、WorksheetNormalizer 和 ExcelPictureWriter。取消可以先释放工作台，正在执行的 COM 调用返回后恢复导出。再次导出前检查源文件是否可读。用户可见的工作簿继续交给用户保存。
- Excel 工具箱在同一 STA 上调用 ExcelSelector，通过 Excel 文档窗口获取工作簿，每次操作重新确认工作簿身份。选择与模板复制独立于图片导出的目标工作簿。工作簿生成器和模板复制共用 WorksheetLayout。离线建表使用列样式和默认行高，整列着色无需逐个写入空单元格。图片提取器按工作表、绘图、媒体的关系读取原图。离线建表和提取都在完成后发布临时输出。
- Windows Imaging Component 读取原始尺寸与 DPI。每批最多向界面提交 24 条记录。VirtualizingStackPanel 按行创建卡片，同时最多解码两张缩略图。LRU 缓存目标为 64 项，所有正在显示的图片受保护。预览、剪贴板及 Excel 使用原始文件。
- 优化器逐个处理 ZIP 条目。XmlReader 扫描工作表，按元素序号修补样式引用。需要修改的单张工作表仍会在内存中生成字节及文本副本。验证器比对修改部件的摘要、未修改部件和样式引用。WorkbookPublisher 在目标目录管理临时输出，发布前再次检查取消，移动文件时遵守覆盖选项。提交后取消仅跳过界面预览刷新。
- 有损清理允许在主分支提供，默认关闭，须主动启用。验证范围见[有损清理说明](destructive-style-cleanup.md)。开发与基准使用合成数据。使用其他样本须由用户明确提供并授权。

## 本地验证

Windows x64 需要 .NET 10 SDK、Python 3 和 PowerShell 7.3 或更新版本。在仓库根目录运行以下命令。

~~~powershell
./tools/verify-release.ps1
./tools/verify-release.ps1 -Excel -Package -RelaxPackRoot E:\Projects\RelaxPack
~~~

默认执行依赖方向和语言包检查、Release 构建、单元测试、无界面测试、千张图片滚动测试、默认与有损两种优化基准。测试宿主从单独的临时目录运行，降低工作区低完整性标签的影响。报告位于 artifacts/verification/本次运行ID 下。

| 文件 | 如何解读 |
| --- | --- |
| core.trx | 单元测试明细 |
| artifacts/gallery.json | 重复导入四张合成图共 1000 条，遍历 13 个滚动位置并返回顶部。记录耗时、卡片数、缓存数量和进程峰值工作集 |
| workbooks.json | 2048 个样式、12000 行合成数据。记录两种模式的 CLI 耗时、格式数和验证范围 |

耗时受运行环境影响。界面测试检查滚动可达性、缓存回收和勾选状态，工作簿测试检查源文件不变、输出验证和有损清理效果。Windows CI 默认不启动真实 Office 或 Greenshot，也不上传测试数据或生成发布包。

- **-Excel** 使用本机桌面 Excel 和合成图片，验证替换、模板恢复和工作簿复用。各 Office 版本仍需分别验收。
- **-Greenshot** 在独立测试目录启动真实提供程序，发送 F24 并截取当前屏幕。只在允许截图的隔离桌面中使用。
- **-Package** 调用工作区 tools/package-win-x64.ps1，检查 .NET 10 框架依赖模式、五个程序集、语言包、Greenshot、便携 ZIP 内容和两份产物的 SHA256。它不会安装或发布。
