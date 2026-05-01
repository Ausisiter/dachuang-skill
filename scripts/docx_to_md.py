# -*- coding: utf-8 -*-
"""
批量将项目中所有 .docx 转换为 .md。

优先使用 Pandoc（需安装 pandoc CLI），回退使用 python-docx。
Pandoc 生成质量更高：保留表格、脚注、列表、内联格式等。
"""
import os, glob, sys, subprocess, shutil

try:
    import docx
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False


def find_pandoc():
    """查找 pandoc 可执行文件路径。"""
    pandoc_path = shutil.which('pandoc')
    if pandoc_path:
        return pandoc_path
    # Windows 常见安装路径
    for p in [
        r'C:\Program Files\Pandoc\pandoc.exe',
        r'C:\Program Files (x86)\Pandoc\pandoc.exe',
        os.path.expandvars(r'%LOCALAPPDATA%\Pandoc\pandoc.exe'),
        os.path.expandvars(r'%APPDATA%\Pandoc\pandoc.exe'),
    ]:
        if os.path.isfile(p):
            return p
    return None


def convert_with_pandoc(docx_path, md_path, pandoc_path='pandoc'):
    """使用 Pandoc 转换，保留最佳格式。"""
    # pandoc -f docx -t markdown --wrap=none -o output.md input.docx
    # --wrap=none 避免自动换行破坏中文
    # --markdown-headings=atx 使用 # 风格标题
    # -t gfm 使用 GitHub Flavored Markdown（表格支持更好）
    cmd = [
        pandoc_path,
        '-f', 'docx',
        '-t', 'gfm',          # GitHub Flavored Markdown，表格/任务列表支持好
        '--wrap=none',        # 不自动换行
        '--markdown-headings=atx',  # # 风格标题
        '-o', md_path,
        docx_path,
    ]
    result = subprocess.run(cmd, capture_output=True, text=True)
    if result.returncode == 0:
        return True, 'pandoc'
    else:
        return False, result.stderr


def convert_with_python_docx(docx_path, md_path):
    """使用 python-docx 回退方案。"""
    if not HAS_DOCX:
        raise ImportError('python-docx 未安装，请执行: pip install python-docx')

    doc = docx.Document(docx_path)
    lines = []

    for para in doc.paragraphs:
        text = para.text.strip() if para.text else ''
        if not text:
            lines.append('')
            continue
        style = para.style.name if para.style else ''

        if 'Heading 1' in style or 'heading 1' in style.lower() or '标题 1' in style:
            lines.append(f'# {text}')
        elif 'Heading 2' in style or 'heading 2' in style.lower() or '标题 2' in style:
            lines.append(f'## {text}')
        elif 'Heading 3' in style or 'heading 3' in style.lower() or '标题 3' in style:
            lines.append(f'### {text}')
        elif 'Heading 4' in style or 'heading 4' in style.lower() or '标题 4' in style:
            lines.append(f'#### {text}')
        else:
            # 检测加粗/斜体
            runs_parts = []
            for run in para.runs:
                t = run.text
                if not t:
                    continue
                if run.bold and run.italic:
                    t = f'***{t}***'
                elif run.bold:
                    t = f'**{t}**'
                elif run.italic:
                    t = f'*{t}*'
                runs_parts.append(t)
            if runs_parts:
                lines.append(''.join(runs_parts))
            else:
                lines.append(text)

    for ti, table in enumerate(doc.tables):
        lines.append(f'\n')
        rows = []
        for row in table.rows:
            cells = [cell.text.strip().replace('\n', ' ') for cell in row.cells]
            rows.append(cells)

        if rows:
            max_cols = max(len(r) for r in rows)
            for r in rows:
                while len(r) < max_cols:
                    r.append('')

            lines.append('| ' + ' | '.join(rows[0]) + ' |')
            lines.append('|' + '|'.join(['---'] * max_cols) + '|')
            for r in rows[1:]:
                lines.append('| ' + ' | '.join(r) + ' |')
            lines.append('')

    with open(md_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))


def convert_docx_to_md(docx_path, md_path, pandoc_path=None):
    """单个 docx 转 md，自动选择最佳引擎。"""
    if pandoc_path is None:
        pandoc_path = find_pandoc()

    if pandoc_path:
        ok, info = convert_with_pandoc(docx_path, md_path, pandoc_path)
        if ok:
            print(f'OK [pandoc] : {os.path.basename(docx_path)} -> {os.path.basename(md_path)}')
            return
        else:
            print(f'WARN: pandoc 失败 ({info[:100]}), 回退到 python-docx')

    convert_with_python_docx(docx_path, md_path)
    print(f'OK [docx]  : {os.path.basename(docx_path)} -> {os.path.basename(md_path)}')


def main():
    if len(sys.argv) > 1:
        base_dir = sys.argv[1]
    else:
        base_dir = os.getcwd()

    pandoc_path = find_pandoc()
    if pandoc_path:
        print(f'检测到 Pandoc: {pandoc_path}')
    else:
        print('未检测到 Pandoc，将使用 python-docx')
        print('建议安装 Pandoc 以获得更好的转换质量: https://pandoc.org/installing.html')

    docx_files = glob.glob(os.path.join(base_dir, '**', '*.docx'), recursive=True)
    print(f'找到 {len(docx_files)} 个 .docx 文件')

    for docx_path in docx_files:
        md_path = os.path.splitext(docx_path)[0] + '.md'
        try:
            convert_docx_to_md(docx_path, md_path, pandoc_path)
        except Exception as e:
            print(f'ERROR: {os.path.basename(docx_path)}: {e}')

    print('转换完成。')


if __name__ == '__main__':
    main()
