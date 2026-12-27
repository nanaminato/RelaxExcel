# Windows x64 打包

默认使用框架依赖模式，安装版和便携版都需要目标机预装 x64 .NET 10 Runtime。明确要求内置 .NET 时，另用 `-SelfContained` 构建自包含版本。两种模式下 Greenshot 均另需 .NET Framework 4.8。

## 从工作区构建

使用 PowerShell 7 和 global.json 指定的 .NET 10 SDK。脚本默认读取 E:\Projects\RelaxPack 中已编译的 Release CLI 和 win-x64 Native AOT 引擎。CLI 需要 .NET 11 Runtime，仅用于构建。首次准备工具或更新 RelaxPack 源码后，在 RelaxPack 根目录用其指定的 SDK 和 MSVC C++ 工具链运行以下命令。

```powershell
dotnet build src/RelaxPack.Cli -c Release
./publish-engine.ps1 -Runtime win-x64
```

回到 RelaxExcel 源码根目录运行以下命令。可用 -RelaxPackRoot 或 RELAXPACK_ROOT 指向其他 RelaxPack 源码工作区。

```powershell
./tools/package-win-x64.ps1
```

需要同时发布内置 .NET 的安装版和便携版时，再运行一次。

```powershell
./tools/package-win-x64.ps1 -SelfContained
```

自包含包的文件名在版本号后增加 `-self-contained`。脚本会检查随包分发的 .NET 10 运行时声明和核心文件。两次构建各有独立的输出目录，发布时将两份 `SHA256SUMS.txt` 的内容合并为一份，核对四个文件的散列值。

版本优先使用 -Version 指定的 X.Y.Z。应用项目文件未修改时，优先使用 HEAD 唯一的 vX.Y.Z 标签。没有对应标签或项目文件有本地修改时，使用项目版本。打包前请核对工作区改动和版本，脚本不会自动递增版本号。

RelaxExcel 沿用原产品 ID `RelaxCat` 和默认安装目录，以兼容已有安装。RelaxPack 按产品 ID 命名输出，脚本校验后将文件改名为 `RelaxExcel-<版本>-Setup.exe` 和 `RelaxExcel-<版本>-portable.zip`，同步更新校验清单。便携版入口为 `RelaxExcel.exe`。

Release 默认将设置、截图和 Greenshot 配置保存在 `%LOCALAPPDATA%\RelaxExcel`。如果只有旧目录 `%LOCALAPPDATA%\RelaxCat`，升级后会继续使用它。Debug 在应用输出目录下使用同样的查找顺序，优先使用 `RelaxExcel.DebugData`，其次是 `RelaxCat.DebugData`。

安装向导的 `icon` 和 Windows 已安装应用的 `installedAppIcon` 是两个独立配置。脚本将 `src/RelaxExcel.App/Assets/relaxexcel.ico` 复制到生成的 `project.json` 旁边，打包后从 Setup 的图标组 1 加载 16 和 48 像素图标进行检查。

每次运行都会在 `artifacts/relaxpack/<构建 ID>` 下生成发布文件和项目清单。只分发脚本最后一行 `Verified packages in` 指向的目录中的安装器、便携 ZIP 和 SHA256SUMS.txt。

- 普通工作区默认输出到本次构建目录下的 `win-x64`。
- 如果发布的应用继承了 Windows 低完整性标签，脚本会将最终产物直接打包到 `%LOCALAPPDATA%\RelaxExcel-Builds\<版本>-<构建 ID>\win-x64`。
- 可用 `-OutputRoot` 指定其他输出根目录。若生成的安装器仍为低完整性，脚本将报错并停止分发验证。

## 安装时无法创建 RelaxCat.relaxpack-lock

安装器在目标目录旁创建临时锁，用于防止并发安装。低完整性的安装器通常无法写入 `%LOCALAPPDATA%\Programs`，即使当前用户有写权限也会报访问被拒绝。可用 `icacls <安装器路径>` 检查标签。若显示低完整性，请重新打包并从脚本报告的目录启动，避免从低完整性工作区运行。无需删除安装锁或放宽 Programs 目录权限。

`--silent --preview` 只检查包内容，不创建安装锁。实际安装还会注册当前用户的已安装应用并创建开始菜单快捷方式。正式发布前应在隔离的 Windows 环境验证安装、启动、升级、卸载和便携版启动。

## 优化审查

- 0.4.1 实测即使关闭应用调试信息，原生依赖仍携带约 100 MiB 的 SkiaSharp 和 HarfBuzzSharp 符号。Release 发布阶段统一排除 PDB，保留开发构建的符号。配合 solidBrotli，安装器从 51.7 MB 降至 22.6 MB，便携 ZIP 从 46.1 MB 降至 19.1 MB。
- 固定 win-x64，保留 Avalonia 原生库、外部语言文件和 Greenshot 便携包。未启用裁剪，避免在缺少 UI 和 Excel COM 回归验证时误删动态加载的依赖。
- 脚本检查框架引用、调试符号、语言文件、Greenshot 摘要、ZIP 清单及逐文件哈希，并核验 RelaxPack 输出的两个包的 SHA-256。哈希用于检查文件完整性，当前构建未配置代码签名。
