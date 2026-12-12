<div align="center">
  <img src="assets/logo.png" width="88" alt="CCD">
  <h1>CCD · 软件著作权源码文档生成器</h1>
  <p>从项目目录选取源码，检查过滤结果，按指定版式生成 Word 和 PDF。</p>
  <a href="https://github.com/Skyler-Luo/CCD/releases/latest">下载最新版</a> ·
  <a href="CHANGELOG.md">更新日志</a> ·
  <a href="LICENSE">GPL-3.0</a>
</div>

[![浅色工作台 · 源码配置](assets/screenshots/workspace.png)](assets/screenshots/workspace.png)

点击截图查看 2800 × 1800 原图。展开下方两项可查看深色排版和实际文档预览。

<details>
<summary>深色模式 · 字体、段落和页面边距</summary>

[![深色模式下的页面排版](assets/screenshots/layout.png)](assets/screenshots/layout.png)

</details>

<details>
<summary>文档预览 · 翻页、缩放和前后 30 页定位</summary>

[![文档预览窗口](assets/screenshots/preview.png)](assets/screenshots/preview.png)

</details>

## Windows 下载

| v2.0.5 | 适用场景 |
| --- | --- |
| [单文件 EXE](https://github.com/Skyler-Luo/CCD/releases/download/v2.0.5/CCD-v2.0.5-standalone.exe) | 直接启动图形界面，无需安装 Python |
| [单文件 ZIP](https://github.com/Skyler-Luo/CCD/releases/download/v2.0.5/CCD-v2.0.5-standalone.zip) | 含主程序、使用说明和许可证 |
| [完整版 ZIP](https://github.com/Skyler-Luo/CCD/releases/download/v2.0.5/CCD-v2.0.5-full.zip) | 完整解压后运行 `CCD/CCD.exe`，或使用同目录的 `ccd-cli.exe` |
| [SHA-256 校验值](https://github.com/Skyler-Luo/CCD/releases/download/v2.0.5/CCD-v2.0.5-SHA256.txt) | 在 PowerShell 中运行 `Get-FileHash 文件名` 核对下载内容 |

普通 DOCX 生成无需 Word。**实际分页预览、前后 30 页截取、逐页检查和 PDF 导出需要 Windows 桌面版 Microsoft Word。**

## 第一次生成文档

1. **源码配置**　拖入源码目录或添加文件，确认后缀，按需读取 `.gitignore`。扫描后打开「目录与选取」，调整文件顺序，对照原始源码和过滤结果。
2. **源码检查**　查看行数、长行、重复内容、空文件和疑似敏感信息。检测和脱敏可能遗漏或误报，分享前请复核正文。CSV 报告可能包含本地路径。
3. **文档设置**　填写软件名称和版本，确认页眉、输出文件名和保存位置。可以保存为 `.ccd.json` 项目，供后续修改或批量生成使用。
4. **页面排版**　选择行距预设或调整字体、页边距、行号、页码与代码高亮。右侧 A4 示意图不计算长行折行，点击眼睛图标查看实际分页，使用书签跳转到对应文件。
5. **生成文档**　选择是否同时导出 PDF，点击「生成文档」。启用前后 30 页模式时，超过 60 页的文档保留开头和末尾各 30 页，不超过 60 页则保留全文。生成后请核对页数和内容。

常用快捷键：`Ctrl+N` 新建、`Ctrl+O` 打开、`Ctrl+S` 保存、`Ctrl+Shift+S` 另存为、`Ctrl+Enter` 生成。

「材料工具」可生成文件清单、说明书框架和 ZIP，比较正文差异，核对名称和版本。名称检索范围为正文与普通页眉。

## 过滤规则与常见问题

- **Python 三引号**　过滤独立的文档字符串和注释，保留赋值中的字符串，例如 `value = """#内容"""`。语法解析失败时仅过滤井号注释，请检查提示和原文件。
- **统计与导出**　v2.0.5 修复了部分过滤规则下行数不一致、路径含逗号或分号时被拆分，以及非法控制字符导致 DOCX 写入失败的问题。过滤后没有源码时保留原文档。
- **预览失败**　确认 Word 能正常打开文档，检查临时目录和输出目录是否可写，关闭占用目标文件的窗口。PDF 转换失败时可查看临时 DOCX。任务超时后可能仍有独立 Word 实例运行。
- **诊断**　在设置中查看日志和缓存，仅打开可信项目和模板。主动检查更新会访问 GitHub，不会自动安装。

## 命令行

在完整版解压后的 `CCD` 目录打开 PowerShell。示例中的源码目录和项目文件请替换为实际路径。

```powershell
.\ccd-cli.exe -i ".\src" -e py -e cpp -o code.docx
.\ccd-cli.exe -i ".\src" -e java --pages-60-mode --pdf -o submission.docx
.\ccd-cli.exe --project ".\project.ccd.json"
.\ccd-cli.exe --help
```

### 常用参数

| 参数 | 用途 | 示例 |
| --- | --- | --- |
| `--project` | 加载已保存的项目 | `--project project.ccd.json` |
| `--pages-60-mode` | 前后各 30 页 | `--pages-60-mode` |
| `-t, --title` | Word 页眉标题 | `--title "我的软件V1.0"` |
| `-i, --indir` | 源码目录（可指定多个） | `-i ./src -i ./lib` |
| `-e, --ext` | 提取的文件后缀（可指定多个） | `-e py -e java -e js` |
| `-c, --comment-char` | 手动指定需要过滤的单行注释前缀（可多个） | `-c "#" -c "//"` |
| `--font-name` | 字体名称 | `--font-name Consolas` |
| `--font-size` | 字号大小 | `--font-size 10.5` |
| `--space-before` | 段前间距 | `--space-before 0` |
| `--space-after` | 段后间距 | `--space-after 2.3` |
| `--line-spacing` | 固定行距（磅） | `--line-spacing 10.5` |
| `--exclude` | 需要排除的目录/文件路径（可多个） | `--exclude ./tests` |
| `-o, --outfile` | 输出的 Word 文件路径 | `-o code.docx` |
| `--template` | 自定义 Word 模板文件路径 | `--template template.docx` |
| `--encoding` | 文件读取编码（默认自动检测） | `--encoding utf-8` |
| `--keep-blank-lines` | 保留空行（默认过滤空行） | - |
| `--keep-comment-lines` | 保留注释（默认过滤注释） | - |
| `--pdf` | 是否同时导出 PDF 文件（仅限 Windows） | - |
| `--gui` | 启动图形界面 | - |
| `-v, --verbose` | 打印更详细的调试日志 | - |

## 从源码运行

在 Windows 上使用 Python 3.10 和独立环境。已有 `ccd` 环境可跳过创建命令。

```powershell
git clone https://github.com/Skyler-Luo/CCD.git
cd CCD
conda create -n ccd python=3.10
conda activate ccd
python -m pip install -r requirements.txt
python main.py
```

```powershell
python cli.py --help
python -m unittest discover -s tests -v
python -m pip install pyinstaller
.\build_release.bat v2.0.5
```

打包结果写入 `release/`，脚本会拒绝覆盖同版本文件。发布新版本前请同步修改 `src/core/studio.py` 中的版本号和更新日志。

## 项目结构

| 目录 | 内容 |
| --- | --- |
| `src/core/` | 扫描、语法解析、项目配置、Word 排版与 Office 自动化 |
| `src/ui/` | 工作台、预览、后台任务和弹窗 |
| `tests/` | 源码处理与导出回归测试 |
| `scripts/` | 图标生成和 Windows 发布打包 |

## 许可证

项目采用 [GNU GPL v3](LICENSE)。依赖及相关声明见 [THIRD-PARTY.txt](THIRD-PARTY.txt)。
