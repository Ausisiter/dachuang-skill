# -*- coding: utf-8 -*-
"""批量将 .xlsx 文件的所有 sheet 转换为 .csv（UTF-8 BOM，Excel 可直接打开）。"""
import os, glob, sys, csv
import openpyxl


def xlsx_to_csv(xlsx_path, csv_dir=None):
    """单个 xlsx 转 csv，每个 sheet 一个 csv 文件。"""
    if csv_dir is None:
        csv_dir = os.path.dirname(xlsx_path)

    base = os.path.splitext(os.path.basename(xlsx_path))[0]
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        safe_name = sheet_name.replace('/', '_').replace('\\', '_')
        csv_path = os.path.join(csv_dir, f'{base}_{safe_name}.csv')

        with open(csv_path, 'w', encoding='utf-8-sig', newline='') as f:
            writer = csv.writer(f)
            for row in ws.iter_rows(values_only=True):
                writer.writerow([str(c) if c is not None else '' for c in row])

        print(f'OK: {os.path.basename(xlsx_path)} [{sheet_name}] -> {os.path.basename(csv_path)}')

    wb.close()


def main():
    if len(sys.argv) > 1:
        base_dir = sys.argv[1]
    else:
        base_dir = os.getcwd()

    xlsx_files = glob.glob(os.path.join(base_dir, '**', '*.xlsx'), recursive=True)
    # 排除临时文件
    xlsx_files = [f for f in xlsx_files if not os.path.basename(f).startswith('~$')]
    print(f'找到 {len(xlsx_files)} 个 .xlsx 文件')

    for xlsx_path in xlsx_files:
        try:
            xlsx_to_csv(xlsx_path)
        except Exception as e:
            print(f'ERROR: {os.path.basename(xlsx_path)}: {e}')

    print('转换完成。')


if __name__ == '__main__':
    main()
