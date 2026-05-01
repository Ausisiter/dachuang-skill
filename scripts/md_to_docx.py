# -*- coding: utf-8 -*-
"""Convert .md to .docx. Pandoc preferred for structure, python-docx for Chinese formatting."""
import os, glob, sys, subprocess, shutil

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False


def find_pandoc():
    """查找 pandoc 可执行文件路径。"""
    pandoc_path = shutil.which('pandoc')
    if pandoc_path:
        return pandoc_path
    for p in [
        r'C:\Program Files\Pandoc\pandoc.exe',
        r'C:\Program Files (x86)\Pandoc\pandoc.exe',
        os.path.expandvars(r'%LOCALAPPDATA%\Pandoc\pandoc.exe'),
        os.path.expandvars(r'%APPDATA%\Pandoc\pandoc.exe'),
    ]:
        if os.path.isfile(p):
            return p
    return None


def convert_with_pandoc(md_path, docx_path, pandoc_path='pandoc'):
    """Pandoc: md → docx（结构完美，但字体/边距需后续调整）。"""
    cmd = [
        pandoc_path,
        '-f', 'gfm',
        '-t', 'docx',
        '--wrap=none',
        '-o', docx_path,
        md_path,
    ]
    result = subprocess.run(cmd, capture_output=True, text=True)
    return result.returncode == 0


def apply_chinese_styles(docx_path):
    """用 python-docx 调整 Pandoc 产出的 docx：中文字体、标题大小、页边距、首行缩进。"""
    if not HAS_DOCX:
        return
    doc = Document(docx_path)

    # Page margins
    for section in doc.sections:
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(3.18)
        section.right_margin = Cm(3.18)

    # Default font
    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(12)
    style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    for para in doc.paragraphs:
        para_text = para.text.strip()
        if not para_text:
            continue

        style_name = para.style.name if para.style else ''

        # Headings
        if 'Heading 1' in style_name or 'heading 1' in style_name.lower():
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.font.name = '黑体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                run.font.size = Pt(16)
                run.font.color.rgb = RGBColor(0, 0, 0)
        elif 'Heading 2' in style_name or 'heading 2' in style_name.lower():
            for run in para.runs:
                run.font.name = '黑体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                run.font.size = Pt(14)
                run.font.color.rgb = RGBColor(0, 0, 0)
        elif 'Heading 3' in style_name or 'heading 3' in style_name.lower():
            for run in para.runs:
                run.font.name = '黑体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                run.font.size = Pt(13)
                run.font.color.rgb = RGBColor(0, 0, 0)
        elif 'Heading' in style_name:
            for run in para.runs:
                run.font.name = '黑体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                run.font.color.rgb = RGBColor(0, 0, 0)
        # Body text
        elif 'Normal' in style_name or not style_name:
            for run in para.runs:
                run.font.name = '宋体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                run.font.size = Pt(12)
            para.paragraph_format.first_line_indent = Cm(0.74)

        # Bold in body: Pandoc uses "Strong" style or direct bold; ensure it's visible
        if 'Strong' in style_name:
            for run in para.runs:
                run.font.name = '宋体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                run.font.size = Pt(12)
                run.bold = True

    # Table formatting
    for table in doc.tables:
        for ri, row in enumerate(table.rows):
            for cell in row.cells:
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.font.name = '宋体'
                        run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                        run.font.size = Pt(10)
                        if ri == 0:
                            run.bold = True

    doc.save(docx_path)


def parse_md_to_docx_python(md_path, docx_path):
    """python-docx 纯手工解析 md → docx（Pandoc 不可用时的回退方案）。"""
    import re
    with open(md_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    doc = Document()

    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(12)
    style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    for section in doc.sections:
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(3.18)
        section.right_margin = Cm(3.18)

    i = 0
    in_code_block = False
    code_lines = []

    while i < len(lines):
        line = lines[i].rstrip('\n')

        if line.strip().startswith('```'):
            in_code_block = not in_code_block
            if not in_code_block and code_lines:
                p = doc.add_paragraph()
                run = p.add_run('\n'.join(code_lines))
                run.font.name = 'Consolas'
                run.font.size = Pt(9)
                p.paragraph_format.left_indent = Cm(1)
                code_lines = []
            i += 1
            continue

        if in_code_block:
            code_lines.append(line)
            i += 1
            continue

        if not line.strip():
            i += 1
            continue

        if line.startswith('# ') and not line.startswith('## '):
            text = line[2:].strip()
            p = doc.add_heading(text, level=1)
            for run in p.runs:
                run.font.name = '黑体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                run.font.size = Pt(16)
                run.font.color.rgb = RGBColor(0, 0, 0)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            i += 1
            continue

        if line.startswith('## ') and not line.startswith('### '):
            text = line[3:].strip()
            p = doc.add_heading(text, level=2)
            for run in p.runs:
                run.font.name = '黑体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                run.font.size = Pt(14)
                run.font.color.rgb = RGBColor(0, 0, 0)
            i += 1
            continue

        if line.startswith('### ') and not line.startswith('#### '):
            text = line[4:].strip()
            p = doc.add_heading(text, level=3)
            for run in p.runs:
                run.font.name = '黑体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                run.font.size = Pt(13)
                run.font.color.rgb = RGBColor(0, 0, 0)
            i += 1
            continue

        if line.startswith('#### '):
            text = line[5:].strip()
            p = doc.add_heading(text, level=4)
            for run in p.runs:
                run.font.name = '黑体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                run.font.size = Pt(12)
                run.font.color.rgb = RGBColor(0, 0, 0)
            i += 1
            continue

        # Table
        if line.strip().startswith('|') and line.strip().endswith('|'):
            table_lines = []
            while i < len(lines) and lines[i].strip().startswith('|'):
                table_lines.append(lines[i].strip())
                i += 1

            data_rows = []
            for tl in table_lines:
                cells = [c.strip() for c in tl.split('|')[1:-1]]
                if all(re.match(r'^[-: ]+$', c) for c in cells if c):
                    continue
                data_rows.append(cells)

            if data_rows:
                max_cols = max(len(r) for r in data_rows)
                table = doc.add_table(rows=len(data_rows), cols=max_cols, style='Table Grid')
                for ri, row_cells in enumerate(data_rows):
                    for ci, cell_text in enumerate(row_cells):
                        if ci < max_cols:
                            cell = table.rows[ri].cells[ci]
                            cell.text = cell_text
                            for p in cell.paragraphs:
                                for run in p.runs:
                                    run.font.name = '宋体'
                                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                                    run.font.size = Pt(10)
                                    if ri == 0:
                                        run.bold = True
                doc.add_paragraph()
            continue

        if line.strip() == '---':
            p = doc.add_paragraph()
            run = p.add_run('_' * 40)
            run.font.color.rgb = RGBColor(180, 180, 180)
            i += 1
            continue

        # Bullet / numbered list
        if line.strip().startswith(('- ', '* ', '+ ')):
            text = line.strip()[2:]
            p = doc.add_paragraph(text, style='List Bullet')
            for run in p.runs:
                run.font.name = '宋体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                run.font.size = Pt(12)
            i += 1
            continue

        if re.match(r'^\d+\.\s', line.strip()):
            text = re.sub(r'^\d+\.\s*', '', line.strip())
            p = doc.add_paragraph(text, style='List Number')
            for run in p.runs:
                run.font.name = '宋体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                run.font.size = Pt(12)
            i += 1
            continue

        # Paragraph
        p = doc.add_paragraph(line)
        for run in p.runs:
            run.font.name = '宋体'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            run.font.size = Pt(12)
        if p.style.name.startswith('Normal') and p.text.strip():
            p.paragraph_format.first_line_indent = Cm(0.74)
        i += 1

    doc.save(docx_path)


def md_to_docx(md_path, docx_path, pandoc_path=None):
    """单文件转换：Pandoc 优先，python-docx 回退。"""
    if pandoc_path is None:
        pandoc_path = find_pandoc()

    if pandoc_path:
        ok = convert_with_pandoc(md_path, docx_path, pandoc_path)
        if ok:
            apply_chinese_styles(docx_path)
            print(f'OK [pandoc] : {os.path.basename(md_path)} -> {os.path.basename(docx_path)}')
            return
        else:
            print(f'WARN: pandoc 失败，回退到 python-docx')

    if not HAS_DOCX:
        print('ERROR: python-docx 未安装，请执行: pip install python-docx')
        sys.exit(1)

    parse_md_to_docx_python(md_path, docx_path)
    print(f'OK [docx]  : {os.path.basename(md_path)} -> {os.path.basename(docx_path)}')


def main():
    if len(sys.argv) > 1:
        path = sys.argv[1]
    else:
        path = os.getcwd()

    pandoc_path = find_pandoc()
    if pandoc_path:
        print(f'检测到 Pandoc: {pandoc_path}')
    else:
        print('未检测到 Pandoc，将使用 python-docx')
        print('建议安装 Pandoc 以获得更好的转换质量: https://pandoc.org/installing.html')

    if os.path.isfile(path) and path.endswith('.md'):
        docx_path = path.replace('.md', '.docx')
        md_to_docx(path, docx_path, pandoc_path)
    elif os.path.isdir(path):
        md_files = glob.glob(os.path.join(path, '*.md'))
        print(f'找到 {len(md_files)} 个 MD 文件')
        for md_path in sorted(md_files):
            docx_path = md_path.replace('.md', '.docx')
            try:
                md_to_docx(md_path, docx_path, pandoc_path)
            except Exception as e:
                print(f'FAIL: {os.path.basename(md_path)}: {e}')
    else:
        print(f'用法: python md_to_docx.py <文件.md 或 目录>')
        sys.exit(1)

    print('Done.')


if __name__ == '__main__':
    main()
