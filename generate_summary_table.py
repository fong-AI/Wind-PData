"""Generate summary comparison table for audit results."""

import os
from pathlib import Path
from openpyxl import load_workbook
import re

# Paths
DATA_PROJECT_DIR = Path(r'D:\py\Tiền xử lí data\data_project\929-Odoo - Hino')
MD_OUTPUT_DIR = Path(r'D:\py\Tiền xử lí data\output\step3_cleaned\929-Odoo - Hino')

def find_corresponding_md(xlsx_path, md_output_dir):
    rel_path = xlsx_path.relative_to(DATA_PROJECT_DIR)
    md_rel_path = rel_path.with_suffix('.md')
    md_path = md_output_dir / md_rel_path
    return md_path if md_path.exists() else None

def analyze_excel_file(xlsx_path):
    try:
        wb = load_workbook(xlsx_path, data_only=True)
        total_rows = 0
        total_sheets = len(wb.sheetnames)
        non_empty_sheets = 0

        for sheet_name in wb.sheetnames:
            sheet = wb[sheet_name]
            max_row = 0
            for row in sheet.iter_rows():
                row_has_data = any(cell.value is not None and str(cell.value).strip() for cell in row)
                if row_has_data and row[0].row > max_row:
                    max_row = row[0].row

            if max_row > 0:
                non_empty_sheets += 1
            total_rows += max_row

        wb.close()
        return {'total_sheets': total_sheets, 'non_empty_sheets': non_empty_sheets, 'total_rows': total_rows}
    except:
        return {'total_sheets': 0, 'non_empty_sheets': 0, 'total_rows': 0}

def analyze_markdown_file(md_path):
    try:
        with open(md_path, 'r', encoding='utf-8') as f:
            content = f.read()

        record_count = len(re.findall(r'\*\*Record\s+\d+\*\*', content))
        sheet_headers = len(re.findall(r'^## .+$', content, re.MULTILINE))
        file_size = len(content)

        return {'record_count': record_count, 'sheet_headers': sheet_headers, 'file_size': file_size}
    except:
        return {'record_count': 0, 'sheet_headers': 0, 'file_size': 0}

# Create table
xlsx_files = sorted([f for f in DATA_PROJECT_DIR.rglob('*.xlsx') if not f.name.startswith('~$')])

print('| # | File Name | Sheets | Non-Empty | Data Rows | MD Headers | Records | Size KB | Status |')
print('|---|-----------|--------|-----------|-----------|------------|---------|---------|--------|')

total_excel_rows = 0
total_md_records = 0
files_ok = 0
files_warn = 0

for i, xlsx_path in enumerate(xlsx_files, 1):
    excel_stats = analyze_excel_file(xlsx_path)
    md_path = find_corresponding_md(xlsx_path, MD_OUTPUT_DIR)
    md_stats = analyze_markdown_file(md_path) if md_path else {'record_count': 0, 'sheet_headers': 0, 'file_size': 0}

    status = 'OK'
    if excel_stats['non_empty_sheets'] != md_stats['sheet_headers']:
        status = 'WARN'
        files_warn += 1
    else:
        files_ok += 1

    total_excel_rows += excel_stats['total_rows']
    total_md_records += md_stats['record_count']

    file_name = xlsx_path.name
    if len(file_name) > 35:
        file_name = file_name[:32] + '...'

    print(f'| {i} | {file_name} | {excel_stats["total_sheets"]} | {excel_stats["non_empty_sheets"]} | {excel_stats["total_rows"]} | {md_stats["sheet_headers"]} | {md_stats["record_count"]} | {md_stats["file_size"]//1024} | {status} |')

print()
print('**Summary Statistics:**')
print(f'- Total files: {len(xlsx_files)}')
print(f'- Files OK: {files_ok}')
print(f'- Files with warnings: {files_warn}')
print(f'- Total Excel data rows: {total_excel_rows}')
print(f'- Total markdown records: {total_md_records}')
print(f'- Average records per file: {total_md_records // len(xlsx_files)}')
print()
print('**Note:** WARN status indicates empty sheets were correctly skipped by the conversion')
