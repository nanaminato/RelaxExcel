# Windows x64 打包

除非用户明确要求自包含，所有发布和测试包均使用框架依赖模式。安装版和便携版都要求目标机预装 x64 .NET 10 Runtime。Greenshot 另需 .NET Framework 4.8。

## 从工作区构建

使用 PowerShell 7 和 global.json 指定的 .NET 10 SDK。脚本默认读取 E:\Projects\RelaxPack 中已编译的 Release CLI 和 win-x64 Native AOT 引擎。CLI 需要 .NET 11 Runtime，仅用于构建。首次准备工具或更新 RelaxPack 源码后，在 RelaxPack 根目录用其指定的 SDK 和 MSVC C++ 工具链运行以下命令。

```powershell
dotnet build src/RelaxPack.Cli -c Release
./publish-engine.ps1 -Runtime win-x64
```

回到 RelaxCat 根目录运行以下命令。可用 -RelaxPackRoot 或 RELAXPACK_ROOT 指向其他 RelaxPack 源码工作区。

```powershell
./tools/package-win-x64.ps1
```

版本优先使用 -Version 指定的 X.Y.Z，其次使用 HEAD 唯一的 vX.Y.Z 标签，最后使用应用项目版本。打包前请核对工作区改动和版本，脚本不会自动递增版本号。

每次运行都在 artifacts/relaxpack 下创建独立目录。只分发脚本验证通过的 win-x64 目录中的安装器、便携 ZIP 和 SHA256SUMS.txt。安装器注册到当前用户的已安装应用，并创建开始菜单快捷方式。可运行安装器加参数 `--silent --preview` 检查嵌入清单，退出码应为 0。正式发布前还需在目标环境验收安装、升级、卸载和便携版启动。

## 优化审查

- 0.4.1 实测即使关闭应用调试信息，原生依赖仍携带约 100 MiB 的 SkiaSharp 和 HarfBuzzSharp 符号。Release 发布阶段统一排除 PDB，保留开发构建的符号。配合 solidBrotli，安装器从 51.7 MB 降至 22.6 MB，便携 ZIP 从 46.1 MB 降至 19.1 MB。
- 固定 win-x64，保留 Avalonia 原生库、外部语言文件和 Greenshot 便携包。未启用裁剪，避免在缺少 UI 和 Excel COM 回归验证时误删动态加载的依赖。
- 脚本检查框架引用、调试符号、语言文件、Greenshot 摘要、ZIP 清单及逐文件哈希，并核验 RelaxPack 输出的两个包的 SHA-256。哈希用于检查文件完整性，当前构建未配置代码签名。
