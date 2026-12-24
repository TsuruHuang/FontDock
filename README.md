# FontDock 字体坞

在 Windows 桌面版 Word、Excel 和 PowerPoint 中共用一套字体收藏。选中文字，点一次 **开始 → FontDock → 收藏** 的图标，就能分别设置中英文的字体。

[下载最新版安装包](https://github.com/TsuruHuang/FontDock/releases/latest/download/FontDock-Setup.exe) · [版本记录](https://github.com/TsuruHuang/FontDock/releases) · [反馈问题](https://github.com/TsuruHuang/FontDock/issues) · [MITNC-1.0](LICENSE)

## 安装

1. 保存文档，退出 Word、Excel 和 PowerPoint。
2. 运行 `FontDock-Setup.exe`，选择单独的安装文件夹，点击 **安装**。安装包未做代码签名，可对照发行页的 SHA-256 校验下载文件。
3. 打开 Office 文档，在 **开始** 选项卡找到 **FontDock**。若未显示，在 **文件 → 选项 → 加载项 → COM 加载项** 查看 FontDock 是否已启用。

需要 .NET Framework 4.8 和 Windows PowerShell。安装器按 Office 位数为当前 Windows 用户注册 COM 加载项。已在 64 位 Windows 桌面版 Office 16.0（内部版本 20625）实测。未实测其他版本和 32 位 Office。网页版与 macOS 版不支持此插件。

## 日常使用

点 **收藏** 的下拉箭头，可以执行以下操作。

| 菜单 | 用法 |
| --- | --- |
| 全部收藏 | 查看字形预览，点一项直接应用到当前选区。 |
| 收藏当前字体 | 将选区的字体带入编辑窗口，核对名称和字体后保存。 |
| 首选字体 | 设置主按钮使用的中英文组合。留空一项可保留对应文字的原字体。 |
| 管理收藏 | 添加、改名、编辑、删除或拖动排序，也可以用上移、下移按钮。 |
| 备份与恢复 | 导出两类设置，导入 JSON 备份，或分别恢复收藏、首选字体的本地备份。 |
| GitHub 项目主页 | 用系统默认浏览器打开本仓库，查看新版本或反馈问题。 |

例如，将中文设为「等线」，英文设为「Times New Roman」，选中“样品 ABC”，再点主按钮。调整收藏列表不会改变主按钮的首选字体。预览使用系统字体回退，实际显示取决于本机安装的字体。

## 在三款 Office 中使用

- **Word** 支持选区和插入点，分别设置东亚文字和 ASCII 字体，单次应用可撤销。
- **PowerPoint** 支持选中文字、文本框、组合及其中的子形状，也可选中表格、行或单元格。选中部分文字时只处理选中的文本。
- **Excel** 对常量文本分段设置字体。空白、数字单元格使用所设英文字体。混排公式结果会跳过并提示，单一文字类型的公式结果可整格设置。两种字体相同时可以统一设置整格字体。分段操作一次最多 5,000 个单元格、15,000 个待格式化片段。

### Excel 提示缺字时怎么选

Excel 分段写入缺少字形的字体时，可能在保存后出现文本异常。FontDock 会先检查本机字体的字形覆盖。可安全使用临时字体时，会在写入前请你选择。

| 选择 | 结果 |
| --- | --- |
| 是 | 只对受影响单元格中缺字的那种文字临时使用等线或 Arial，不改收藏和首选项。 |
| 否 | 保留这些单元格的原格式，继续处理其他单元格。 |
| 取消 | 整次选区保持原样。 |

若连临时字体也无法确认覆盖，插件会跳过对应单元格并提示。Excel 的 COM 格式修改可能清空撤销历史，重要工作簿请先保存副本。

## 本地数据与卸载

收藏和首选项分别保存在 `%LOCALAPPDATA%\FontDock\Data` 下的 `favorites.json`、`preferences.json`。三款 Office 共享这些文件。导入备份会在确认后替换当前配置。配置损坏时可以保留原件并恢复。字体操作和备份在本机完成，打开项目主页时才会启动浏览器访问 GitHub。

升级时关闭 Office 并重新运行安装包。卸载请使用 **Windows 设置 → 应用 → 已安装的应用 → FontDock → 卸载**。升级和卸载均保留用户配置。

## 从源码构建

在 Windows PowerShell 中进入仓库根目录运行以下命令。生成的 DLL 和单文件安装包位于 `dist`。构建使用 .NET Framework 自带的 C# 编译器。新构建的 DLL 和安装包均嵌入许可全文，`dist/LICENSE.txt` 可随文件一起分发。

```powershell
.\Build.ps1
.\tests\Test.ps1
```

关闭三个 Office 应用后，可用以下命令在本机创建临时文档，运行真实宿主测试。测试使用等线、宋体、Yu Mincho、Times New Roman、Calibri 和 Arial 等本机字体。Excel 测试同时检查保存后的工作簿 XML 和重新打开的内容。临时文件写入 `tests\work`。

```powershell
.\tests\Test.ps1 -Office
# 安装本次构建后，校验已注册的 DLL，再运行宿主测试
.\tests\Test.ps1 -Office -Installed
```

`tests/ExcelCases.csv` 的末列记录修复前的历史现象，供回归测试对照。测试运行 38 个插件用例，跳过 4 个直接调用 Excel 的历史对照。

## 许可证

FontDock 采用 [MIT + NO CLAUDE 许可证（MITNC-1.0）](LICENSE)，也称 MIT-NC。这里的 NC 指 No Claude。适用本许可的独立用户可以使用、修改、再分发和商用。再分发时须保留版权声明、许可声明和第 2 节的限制。

第 2 节排除了 Anthropic 及条款列明的相关方。独立用户为自身目的选择工具的范围见第 2(c) 节。由于存在针对特定主体的限制，本项目属于源码可用软件。具体条款以仓库内的 [LICENSE](LICENSE) 为准。

许可证模板来自 [the-shop/mitnc](https://github.com/the-shop/mitnc/blob/5230ebdd3ca877695d18482a0c079fd1074df595/LICENSE)。
