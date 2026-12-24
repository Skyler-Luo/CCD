if __name__ == "__main__":
    import multiprocessing

    multiprocessing.freeze_support()

import os
import sys
import logging

# 将项目根目录添加到 sys.path
sys.path.insert(0, os.path.abspath(os.path.dirname(__file__)))

import click

from src.core.code_processor import DEFAULT_COMMENT_CHARS, DEFAULT_EXTS, DEFAULT_INDIRS
from src.core.doc_generator import generate_code_doc
from src.core.studio import VERSION


@click.command(name="ccd")
@click.version_option(version=VERSION)
@click.option("--check", is_flag=True, help="执行生成前检查，不写入文档")
@click.option("--redact/--no-redact", default=None, help="脱敏输出副本")
@click.option("--gitignore/--no-gitignore", default=None, help="动态读取 .gitignore")
@click.option("--ranges", help="自定义页码，例如 1-8,12")
@click.option("--verify", type=click.Path(exists=True, dir_okay=False), help="校验下载目录中的 SHA256 清单")
@click.option("--project", type=click.Path(exists=True, dir_okay=False), help="使用已保存的 CCD 项目配置")
@click.option(
    "-t",
    "--title",
    default="软件著作权程序鉴别材料生成器V1.0",
    help="软件名称+版本号，默认为软件著作权程序鉴别材料生成器V1.0，此名称用于生成页眉",
)
@click.option(
    "-i",
    "--indir",
    "indirs",
    multiple=True,
    type=click.Path(exists=True),
    help="源码所在文件夹，可以指定多个，默认为当前目录",
)
@click.option("-e", "--ext", "exts", multiple=True, help="源代码后缀，可以指定多个，默认为Python源代码")
@click.option(
    "-c", "--comment-char", "comment_chars", multiple=True, help="注释字符串，可以指定多个，默认为#、//"
)
@click.option("--font-name", default="Consolas", help="字体，默认为Consolas")
@click.option("--font-size", default=10.5, type=click.FloatRange(min=1.0), help="字号，默认为五号，即10.5号")
@click.option("--space-before", default=0.0, type=click.FloatRange(min=0.0), help="段前间距，默认为0")
@click.option("--space-after", default=2.3, type=click.FloatRange(min=0.0), help="段后间距，默认为2.3")
@click.option("--line-spacing", default=10.5, type=click.FloatRange(min=0.0), help="行距，默认为固定值10.5")
@click.option(
    "--exclude",
    "excludes",
    multiple=True,
    type=click.Path(exists=True),
    help="需要排除的文件或路径，可以指定多个",
)
@click.option(
    "-o",
    "--outfile",
    default="code.docx",
    type=click.Path(exists=False),
    help="输出文件（docx格式），默认为当前目录的code.docx",
)
@click.option(
    "--template", "template_path", default=None, type=click.Path(exists=True), help="docx模板文件路径"
)
@click.option("--encoding", default="auto", help="源码文件编码，默认为自动检测")
@click.option("--keep-blank-lines/--skip-blank-lines", default=False, help="保留或过滤空行")
@click.option("--keep-comment-lines/--skip-comment-lines", default=False, help="保留或过滤注释行")
@click.option("--pdf/--no-pdf", default=False, help="同时导出PDF文件")
@click.option(
    "--header-title-align",
    default="左对齐",
    type=click.Choice(["左对齐", "居中", "右对齐"]),
    help="页眉标题对齐方式，默认为左对齐",
)
@click.option(
    "--page-number-position", default="页眉", type=click.Choice(["页眉", "页脚"]), help="页码位置，默认为页眉"
)
@click.option(
    "--page-number-align",
    default="右对齐",
    type=click.Choice(["左对齐", "居中", "右对齐"]),
    help="页码对齐方式，默认为右对齐",
)
@click.option("--pages-60-mode/--no-pages-60-mode", default=False, help="是否启用60页模式（前30页+后30页）")
@click.option("--top-margin", default=2.5, type=float, help="上边距 (cm)，默认2.5")
@click.option("--bottom-margin", default=2.5, type=float, help="下边距 (cm)，默认2.5")
@click.option("--left-margin", default=2.5, type=float, help="左边距 (cm)，默认2.5")
@click.option("--right-margin", default=2.5, type=float, help="右边距 (cm)，默认2.5")
@click.option("--header-distance", default=1.5, type=float, help="页眉距离顶端距离 (cm)，默认1.5")
@click.option("--footer-distance", default=1.75, type=float, help="页脚距离底端距离 (cm)，默认1.75")
@click.option("--header-font", default="宋体", help="页眉和页脚字体，默认宋体")
@click.option("--header-font-size", default=10.5, type=float, help="页眉和页脚字号，默认10.5")
@click.option("--page-number-format", default="{page}", help="页码格式，默认为 {page}")
@click.option("--gui", is_flag=True, help="启动图形界面")
@click.option("-v", "--verbose", is_flag=True, help="打印调试信息")
def main(
    title,
    indirs,
    exts,
    comment_chars,
    font_name,
    font_size,
    space_before,
    space_after,
    line_spacing,
    excludes,
    outfile,
    template_path,
    encoding,
    keep_blank_lines,
    keep_comment_lines,
    pdf,
    header_title_align,
    page_number_position,
    page_number_align,
    pages_60_mode,
    top_margin,
    bottom_margin,
    left_margin,
    right_margin,
    header_distance,
    footer_distance,
    header_font,
    header_font_size,
    page_number_format,
    gui,
    verbose,
    project,
    check,
    redact,
    gitignore,
    ranges,
    verify,
):
    if verify:
        from src.services.integrity import verify_downloads

        try:
            results = list(verify_downloads(verify))
            for name, ok in results:
                click.echo(({True: "通过  ", False: "不一致  ", None: "未下载，跳过  "}[ok]) + name)
            if any(ok is False for _, ok in results):
                raise click.ClickException("校验未通过")
        except (ValueError, OSError) as exc:
            raise click.ClickException(str(exc)) from exc
        return
    if gui:
        from src.ui.ui_main import launch_gui

        launch_gui(project)
        return 0
    if not indirs:
        indirs = DEFAULT_INDIRS
    if not exts:
        exts = DEFAULT_EXTS
    if not comment_chars:
        comment_chars = DEFAULT_COMMENT_CHARS
    if verbose:
        logging.basicConfig(level=logging.DEBUG)
    config = dict(
        title=title,
        indirs=indirs,
        exts=exts,
        comment_chars=comment_chars,
        font_name=font_name,
        font_size=font_size,
        space_before=space_before,
        space_after=space_after,
        line_spacing=line_spacing,
        excludes=excludes,
        outfile=outfile,
        template_path=template_path,
        skip_blank_lines=not keep_blank_lines,
        skip_comment_lines=not keep_comment_lines,
        encoding=encoding,
        export_pdf=pdf,
        header_title_align=header_title_align,
        page_number_position=page_number_position,
        page_number_align=page_number_align,
        pages_60_mode=pages_60_mode,
        top_margin=top_margin,
        bottom_margin=bottom_margin,
        left_margin=left_margin,
        right_margin=right_margin,
        header_distance=header_distance,
        footer_distance=footer_distance,
        header_font=header_font,
        header_font_size=header_font_size,
        page_number_format=page_number_format,
    )
    try:
        if project:
            from src.core.project import load_project

            saved = load_project(project)
            ctx = click.get_current_context()
            names = {
                "skip_blank_lines": "keep_blank_lines",
                "skip_comment_lines": "keep_comment_lines",
                "export_pdf": "pdf",
            }
            for key, value in config.items():
                if ctx.get_parameter_source(names.get(key, key)) == click.core.ParameterSource.COMMANDLINE:
                    saved[key] = value
            if ctx.get_parameter_source("pages_60_mode") == click.core.ParameterSource.COMMANDLINE:
                saved["options"]["ranges"] = ""
            config = saved
        for k, v in [("redact", redact), ("gitignore", gitignore), ("ranges", ranges)]:
            if v is not None:
                config.setdefault("options", {})[k] = v
        if check:
            from src.services.checks import preflight

            report = preflight(config)
            for level, area, message in report["issues"]:
                click.echo(f"{level} · {area} · {message}")
            if any(row[0] == "错误" for row in report["issues"]):
                raise click.exceptions.Exit(2)
            return
        result = generate_code_doc(**config)
    except click.exceptions.Exit:
        raise
    except (ValueError, OSError, RuntimeError, KeyError, TypeError) as exc:
        raise click.ClickException(str(exc)) from exc
    click.echo(
        f"{result['outfile']} · {result['file_count']} 个文件 · {result['total_lines']['total_lines']} 行"
    )
    if result.get("skipped_empty"):
        click.echo(f"已跳过 {result['skipped_empty']} 个过滤后为空的文件")
    for key in ("warning", "pdf_warning"):
        if result.get(key):
            click.echo(result[key], err=True)
    if result.get("warning") or result.get("pdf_warning"):
        raise click.exceptions.Exit(3)


if __name__ == "__main__":
    # Frozen Windows processes otherwise inherit an OEM encoding for redirected output.
    for stream in (sys.stdout, sys.stderr):
        if stream and not stream.isatty() and hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    main()
