# -*- coding: utf-8 -*-
"""将 Markdown 文件转换为 PDF，支持中文。"""
import markdown
import os
import sys


def md_to_pdf(md_path, pdf_path=None):
    """单个 Markdown 文件转 PDF。"""
    if pdf_path is None:
        pdf_path = os.path.splitext(md_path)[0] + '.pdf'

    with open(md_path, 'r', encoding='utf-8') as f:
        md_text = f.read()

    html_body = markdown.markdown(md_text, extensions=['tables', 'fenced_code', 'codehilite'])

    html_template = f'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<style>
body {{
    font-family: "SimSun", "宋体", "Microsoft YaHei", "微软雅黑", serif;
    font-size: 12pt;
    line-height: 1.8;
    max-width: 210mm;
    margin: 2cm auto;
    padding: 0 1cm;
    color: #000;
}}
h1 {{
    font-size: 16pt;
    text-align: center;
    font-family: "SimHei", "黑体", "Microsoft YaHei", sans-serif;
    margin: 20px 0;
}}
h2 {{
    font-size: 14pt;
    font-family: "SimHei", "黑体", "Microsoft YaHei", sans-serif;
    margin: 16px 0 8px 0;
}}
h3 {{
    font-size: 13pt;
    font-family: "SimHei", "黑体", "Microsoft YaHei", sans-serif;
    margin: 12px 0 6px 0;
}}
h4 {{
    font-size: 12pt;
    font-family: "SimHei", "黑体", "Microsoft YaHei", sans-serif;
    margin: 10px 0 4px 0;
}}
table {{
    border-collapse: collapse;
    width: 100%;
    margin: 10px 0;
    font-size: 9pt;
}}
td, th {{
    border: 1px solid #000;
    padding: 4px 6px;
    word-break: break-all;
}}
th {{
    background-color: #f0f0f0;
    font-weight: bold;
}}
p {{
    text-indent: 2em;
    margin: 0.5em 0;
}}
p:first-of-type {{
    text-indent: 0;
}}
pre {{
    background-color: #f5f5f5;
    padding: 10px;
    border: 1px solid #ddd;
    overflow-x: auto;
    font-size: 9pt;
}}
code {{
    background-color: #f0f0f0;
    padding: 1px 3px;
    font-size: 10pt;
}}
img {{
    max-width: 100%;
    height: auto;
}}
@page {{
    size: A4;
    margin: 2cm;
}}
</style>
</head>
<body>
{html_body}
</body>
</html>'''

    try:
        from weasyprint import HTML
        HTML(string=html_template).write_pdf(pdf_path)
        print(f'OK: {os.path.basename(md_path)} -> {os.path.basename(pdf_path)}')
    except ImportError:
        print("ERROR: 需要安装 weasyprint: pip install weasyprint")
        sys.exit(1)
    except Exception as e:
        print(f"ERROR: {os.path.basename(md_path)}: {e}")
        sys.exit(1)


def batch_convert(directory):
    """批量转换目录下所有 .md 为 .pdf。"""
    import glob
    md_files = glob.glob(os.path.join(directory, '*.md'))
    if not md_files:
        print(f'在 {directory} 中没有找到 .md 文件')
        return

    print(f'找到 {len(md_files)} 个 .md 文件')
    for md_path in md_files:
        md_to_pdf(md_path)
    print('批量转换完成。')


if __name__ == '__main__':
    if len(sys.argv) > 1:
        path = sys.argv[1]
        if os.path.isdir(path):
            batch_convert(path)
        else:
            md_to_pdf(path)
    else:
        print("用法: python md_to_pdf.py <文件.md 或 目录>")
        sys.exit(1)
