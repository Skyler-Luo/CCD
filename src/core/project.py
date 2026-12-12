"""Portable project files and local source review."""
import hashlib
import json
import os
import re
import tempfile
from collections import Counter
from pathlib import Path

from .code_processor import decode_content, get_language_by_extension, process_source

LISTS = ('indirs', 'excludes', 'exts', 'comment_chars')
FLAGS = ('pages_60_mode', 'export_pdf', 'skip_blank_lines', 'skip_comment_lines')
NUMBERS = ('font_size', 'header_font_size', 'space_before', 'space_after',
           'line_spacing', 'top_margin', 'bottom_margin', 'left_margin', 'right_margin',
           'header_distance', 'footer_distance')
TEXT = ('title', 'outfile', 'font_name', 'header_font', 'encoding', 'page_number_format',
        'header_title_align', 'page_number_position', 'page_number_align')


def paths(config, transform):
    data = config.copy()
    for name in ('indirs', 'excludes', 'selected_files'):
        if data[name] is not None:
            data[name] = [transform(p) for p in data[name]]
    for name in ('outfile', 'template_path'):
        if data[name]:
            data[name] = transform(data[name])
    return data


def save_project(filename, config):
    target = Path(filename).absolute()
    def relative(path):
        try:
            return os.path.relpath(path, target.parent)
        except ValueError:
            return os.path.abspath(path)
    data = dict(version=1, config=paths(config, relative))
    with tempfile.TemporaryDirectory(dir=target.parent) as folder:
        tmp = Path(folder) / 'project.json'
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf8')
        os.replace(tmp, target)


def load_project(filename):
    target = Path(filename).absolute()
    data = json.loads(target.read_text(encoding='utf-8-sig'))
    config = data['config']
    from .studio import Options, asdict
    options = Options(**config.pop('options',{}))
    if data['version'] != 1 or set(config) != set(LISTS + FLAGS + NUMBERS + TEXT + ('template_path','selected_files')):
        raise ValueError('项目格式或版本不支持')
    for key in LISTS + ('selected_files',):
        if key == 'selected_files' and config[key] is None:
            continue
        if not isinstance(config[key], list) or not all(isinstance(p,str) and p for p in config[key]):
            raise ValueError(f'项目列表无效：{key}')
    for key in FLAGS + NUMBERS + TEXT:
        expected = bool if key in FLAGS else (float, int) if key in NUMBERS else str
        if not isinstance(config[key], expected):
            raise ValueError(f'项目参数无效：{key}')
    if not config['indirs'] or not config['exts'] or not config['outfile'].lower().endswith('.docx'):
        raise ValueError('请设置源码目录、文件后缀和 DOCX 输出路径')
    config["options"] = asdict(options)
    return paths(config, lambda p: os.path.abspath(target.parent / p))


SENSITIVE = re.compile(r"""(?i)(?:password|passwd|api[_-]?key|secret|access[_-]?token)\s*['"]?\s*[:=]\s*['"][^'"]+|-----BEGIN [\w ]*PRIVATE KEY-----|://[^/\s:]+:[^/\s]+@""")


def review(files, config, progress):
    totals, rows, hashes = Counter(), [], {}
    width = max(1, int((21-config['left_margin']-config['right_margin'])*72/2.54/config['font_size']*1.7))
    for i, path in enumerate(files):
        progress(i*100//len(files), f'检查 {i+1}/{len(files)} · {Path(path).name}')
        text = decode_content(path, config['encoding'])
        from .studio import mask
        source = mask(text) if config.get('options',{}).get('redact') else text
        lines, stats = process_source(source, get_language_by_extension(path),
            config['skip_blank_lines'], config['skip_comment_lines'], config['comment_chars'])
        totals.update(stats)
        digest = hashlib.sha256(text.encode()).digest()
        notes = []
        if digest in hashes:
            notes.append('内容重复：' + hashes[digest])
        hashes.setdefault(digest, path)
        if not lines:
            notes.append('过滤后为空')
        for label, numbers in (
            ('疑似敏感信息，原行', [i for i,x in enumerate(text.splitlines(),1) if SENSITIVE.search(x)]),
            ('可能换行，输出行', [i for i,x in enumerate(lines,1) if sum(2 if ord(c)>255 else 1 for c in x.expandtabs(4))>width])):
            if numbers:
                notes.append(f'{label} {numbers[:8]}（共 {len(numbers)} 处）')
        rows.append([path, stats['raw_lines'],stats['code_lines'],stats['comment_lines'],
                     stats['blank_lines'],len(lines),' / '.join(notes)])
    return dict(stats=dict(totals), rows=rows, file_count=len(files), mode='count')
