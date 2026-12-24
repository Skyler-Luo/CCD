<div align="center">
  <img src="assets/logo.png" width="88" alt="CCD">
  <h1>CCD · 软件著作权源码文档生成器</h1>
  <p>从项目里选取完整源文件，逐行核对过滤结果，用 Word 实际分页，再导出可编辑的 DOCX 和 PDF。</p>
</div>

[![浅色工作台与版式示意](assets/screenshots/workspace.png)](assets/screenshots/workspace.png)

点击图片查看 3500 × 2250 原图。以下截图均来自 CCD 的实际窗口。

<details>
<summary>源码管理 · 目录勾选、输出顺序与逐行对照</summary>

[![原始源码与过滤结果](assets/screenshots/source.png)](assets/screenshots/source.png)

</details>

<details>
<summary>深色模式 · 字体、行距与页面边距</summary>

[![深色排版工作台](assets/screenshots/layout.png)](assets/screenshots/layout.png)

</details>

<details>
<summary>文档预览 · 真实分页、双页阅读与源码定位</summary>

[![预览 Word 导出的 PDF](assets/screenshots/preview.png)](assets/screenshots/preview.png)

</details>

## Windows 下载

在 [GitHub Releases](https://github.com/Skyler-Luo/CCD/releases) 中选择对应版本。下表介绍 v2.1.0 的 Windows x64 文件，已发布版本以下载页为准。

| 文件名后缀 | 适用场景 |
| --- | --- |
| `setup-x64.msi` | 安装到当前用户的 `%LOCALAPPDATA%\Programs\CCD`，添加开始菜单快捷方式 |
| `portable.zip` | 解压到可写目录后打开 `CCD\CCD.exe`。保留 `portable.flag`，偏好、草稿、日志和项目历史存入旁边的 `Data` 目录 |
| `full.zip` | 完整解压后使用 `CCD\CCD.exe` 和同目录的 `ccd-cli.exe`。个人设置独立于程序目录 |
| `standalone.exe` | 只需图形界面时直接启动单文件版 |
| `standalone.zip` | 单文件程序、说明、截图和许可证 |
| `SHA256.txt` | 下载文件校验清单。放在下载文件旁，在命令面板选择“下载文件校验”，或用 `Get-FileHash` 核对 |

以上程序无需另外安装 Python。**生成完整 DOCX 不依赖 Word**。真实分页预览、按页提取、实测选取、智能试排和 PDF 导出需要 Windows 上可正常启动的 Microsoft Word 桌面版。没有 Word 时，关闭“前 30 页 + 后 30 页”和“同时导出 PDF”，并清空自定义页码。

## 从源码到文档

1. **导入项目**。从首页新建、打开或拖入源码。按目录或文件设置后缀、排除路径和编码，可启用各级 `.gitignore` 规则。
2. **检查源码**。在“源码管理”里按模块勾选、搜索正文、查看原文与过滤结果，按需恢复原始行或给单个文件指定编码和过滤规则。可以拖动输出顺序，锁定必选文件，用目标页数推荐完整文件组合。推荐项会标出入口、核心逻辑、测试、生成文件和重复内容。确认选择后才会应用。
3. **设置文档**。填写软件名称、版本和著作权人，设置自动命名、页眉页脚、字体、行号、语法高亮及文件间隔。可保存自定义排版模板，也可载入自己的 DOCX 模板。模板原有正文和表格会保留。
4. **核对分页**。右侧 A4 为版式示意，估算行数未计折行。智能排版使用临时文档测量实际页数，可指定目标页数和每页最低行数，末页除外。默认保留字号和页边距，放宽限制后才会尝试调整。可先预览建议再应用。
5. **检查并导出**。“生成前检查”会报告文件变动、编码、敏感内容、疑似折行、字体、目标路径和文件占用等问题。对已有文档可检查空页、短页、页码连续性和 Word/PDF 页数。生成时先写临时文件，截取或 PDF 转换失败时保留原有输出。
6. **整理材料**。在材料中心生成软件信息清单、检查报告和说明书框架，添加其他材料，比较两份 DOCX 的文本，核对名称及版本后按自定义规则打包。说明书中的操作说明和截图需要自行补齐。

## 页面与源码定位

- 自定义范围优先于主界面的 60 页选项。`1-8,12,20-30` 指定原文页码，`+30,-30` 取前后各 30 页。重叠页只保留一次，原文不足 60 页时保留全文。可选择在各段保留原页码。
- 预览支持连续、双页和单页阅读，提供缩略图、全文搜索、适应宽度、适应页面和实际大小。单击文件跳页，单击可唯一匹配的正文定位源码。双击文件查看原始行，橙色标出截取中未保留的行。
- 修改源码或排版后按 `Ctrl+R` 刷新预览。相同配置和内容可复用缓存。应用会在预览与生成前核对文件内容，目录监听在大型项目中有数量上限，可用 `F5` 主动刷新。

## 过滤、隐私与项目文件

- Python 会过滤文档字符串和独立的三引号注释，保留赋值、参数等位置的字符串及其内部空行。例如 `value = """#内容"""` 会保留。语法错误时会退回词法处理，词法分析失败时保留原文，请复核差异。
- 支持多种语言的注释解析，包括 Shell 参数展开、YAML 字符串、Rust 嵌套注释。未知语言可设置整行注释前缀。每个文件过滤后为空时跳过，全部为空时停止生成。
- 可启用输出副本脱敏，原始文件保持不变。规则只能发现部分凭据，请在分享前复查成品和日志。源码管理的原文列仍显示真实内容。只打开可信的项目和模板。主动检查更新时会连接 GitHub，不会自动安装。
- 项目支持 `.ccd.json` 和 `.ccd`。保存采用相对路径，可读取旧版项目。覆盖保存前最多保留 10 份历史配置，历史不包含源码。首页可搜索、固定、复制、重新定位和恢复项目。
- Windows 编译版可在设置里启用 `.ccd` 双击打开和 `.ccd.json` 右键菜单，普通 JSON 的默认应用保持不变。移动或卸载前可在原程序中取消关联。设置里还可调整缓存上限、日志保留时间和 Word 超时，执行环境诊断或清空缓存。

## 快捷键

| 按键 | 操作 |
| --- | --- |
| `Ctrl+Shift+P` | 搜索并执行命令 |
| `Ctrl+N` / `Ctrl+O` / `Ctrl+S` / `Ctrl+Shift+S` | 新建、打开、保存、另存为 |
| `Ctrl+P` / `Ctrl+Enter` | 真实分页预览、生成文档 |
| `Ctrl+F` / `F5` | 查找源码、重新扫描 |
| `Ctrl+Z` / `Ctrl+Y` | 撤销、重做配置修改 |
| `Ctrl+B` / `Ctrl+,` | 折叠侧栏、打开设置 |
| `F11` / `Ctrl+滚轮` | 全屏预览、缩放 |
| `Esc` | 关闭弹窗或取消可中断任务 |

## 命令行

在包含 `ccd-cli.exe` 的目录中打开 PowerShell，替换示例中的路径。源码环境可将 `.\ccd-cli.exe` 换成 `python cli.py`。

```powershell
.\ccd-cli.exe -i .\src -e py -e js --gitignore --check
.\ccd-cli.exe -i .\src -e py -e js --exclude .\src\tests --redact -t "示例软件 V1.0" -o .\code.docx
.\ccd-cli.exe --project .\demo.ccd.json --pdf --ranges "1,3-4" -o .\sample.docx
.\ccd-cli.exe --project .\demo.ccd --pages-60-mode --pdf -o .\extract.docx
.\ccd-cli.exe --project .\demo.ccd --no-pages-60-mode --no-pdf -o .\complete.docx
.\ccd-cli.exe --verify .\CCD-v2.1.0-SHA256.txt
.\ccd-cli.exe --help
```

- `--project` 读取项目配置，显式命令行参数覆盖对应配置。手动选择的文件仍须在扫描范围内。`--gui --project .\demo.ccd` 可直接打开图形工作台。
- `-i`、`-e`、`--exclude` 和 `-c` 可重复指定。用 `--encoding` 指定编码，`--keep-blank-lines` 和 `--keep-comment-lines` 保留空行和注释，`--skip-blank-lines` 和 `--skip-comment-lines` 恢复过滤。
- `--font-name`、`--font-size`、`--line-spacing`、`--space-before` 和 `--space-after` 控制版式。字号、行距和段间距以磅计，页边距以厘米计。`--template` 指定 DOCX 模板。
- `--check` 不生成文档，检查发现错误返回 2。`--verify` 校验同目录内实际下载的文件，不一致或全部缺失会返回失败。自动化调用请核对退出码，命令行成功生成时会替换同名输出。

## 源码运行与构建

使用 64 位 Windows 和 Python 3.10。已有 `ccd` 环境可直接激活。

```powershell
conda activate ccd
python -m pip install -r requirements.txt
python main.py
```

```powershell
python -m unittest discover -s tests -v
$env:CCD_TEST_GUI = "1"
$env:CCD_TEST_WORD = "1"
python -m unittest discover -s tests -v
python -m pip install -r requirements-build.txt
.\build_release.bat v2.1.0
python scripts/check_release.py release/v2.1.0
```

默认测试不启动桌面 Word。开启上述变量后会使用临时项目操作 Qt 窗口和本机 Word。打包脚本要求版本号与 `src/core/studio.py` 一致，拒绝覆盖同版产物。校验脚本检查文件摘要、程序版本、DPI 声明、压缩包和命令行，并通过 Windows Installer 管理解压比对安装包文件。

[Windows 工作流](.github/workflows/windows.yml) 对主分支和拉取请求执行自动化检查。手动触发可生成构建产物，推送匹配版本的 `v*` 标签时会在验证后创建 GitHub Release。

## 许可证

项目采用 [GNU GPL v3](LICENSE)。依赖及相关声明见 [THIRD-PARTY.txt](THIRD-PARTY.txt)。
