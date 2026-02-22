"""
Comprehensive audit script for xlsx-to-markdown conversion quality.
Compares original Excel data against markdown output.
"""

import os
import json
import re
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# Paths
DATA_PROJECT_DIR = Path(r"D:\py\Tiền xử lí data\data_project\929-Odoo - Hino")
MD_OUTPUT_DIR = Path(r"D:\py\Tiền xử lí data\output\step3_cleaned\929-Odoo - Hino")

def count_merged_cells(sheet):
    """Count merged cell ranges in a sheet."""
    return len(sheet.merged_cells.ranges)

def analyze_excel_file(xlsx_path):
    """Analyze an Excel file and return detailed statistics."""
    try:
        wb = load_workbook(xlsx_path, data_only=True)
        stats = {
            'path': str(xlsx_path),
            'sheets': [],
            'total_sheets': len(wb.sheetnames),
            'error': None
        }

        for sheet_name in wb.sheetnames:
            sheet = wb[sheet_name]

            # Count non-empty rows and columns
            max_row = 0
            max_col = 0
            non_empty_cells = 0

            for row in sheet.iter_rows():
                row_has_data = False
                for cell in row:
                    if cell.value is not None and str(cell.value).strip():
                        non_empty_cells += 1
                        row_has_data = True
                        if cell.column > max_col:
                            max_col = cell.column

                if row_has_data and cell.row > max_row:
                    max_row = cell.row

            merged_count = count_merged_cells(sheet)

            sheet_stats = {
                'name': sheet_name,
                'data_rows': max_row,
                'data_cols': max_col,
                'non_empty_cells': non_empty_cells,
                'merged_cells': merged_count
            }
            stats['sheets'].append(sheet_stats)

        wb.close()
        return stats

    except Exception as e:
        return {
            'path': str(xlsx_path),
            'sheets': [],
            'total_sheets': 0,
            'error': str(e)
        }

def analyze_markdown_file(md_path):
    """Analyze a markdown file and return statistics."""
    try:
        with open(md_path, 'r', encoding='utf-8') as f:
            content = f.read()

        # Count various markdown elements
        record_blocks = re.findall(r'\*\*Record\s+\d+\*\*', content)
        sheet_headers = re.findall(r'^## .+$', content, re.MULTILINE)
        section_headers = re.findall(r'^### .+$', content, re.MULTILINE)
        bullet_items = re.findall(r'^- .+$', content, re.MULTILINE)
        content_lines = [line for line in content.split('\n') if line.strip()]

        # Check for truncation signs
        truncation_signs = []
        if content.endswith('...'):
            truncation_signs.append('Ends with ellipsis')
        if re.search(r'[^.!?]\s*$', content.strip()):
            last_line = content.strip().split('\n')[-1]
            if len(last_line) > 50 and not re.search(r'[.!?]$', last_line):
                truncation_signs.append('Last line may be incomplete')

        stats = {
            'path': str(md_path),
            'file_size': os.path.getsize(md_path),
            'total_chars': len(content),
            'record_count': len(record_blocks),
            'sheet_headers': sheet_headers,
            'sheet_header_count': len(sheet_headers),
            'section_header_count': len(section_headers),
            'bullet_count': len(bullet_items),
            'content_line_count': len(content_lines),
            'truncation_signs': truncation_signs,
            'error': None
        }

        return stats

    except Exception as e:
        return {
            'path': str(md_path),
            'file_size': 0,
            'total_chars': 0,
            'record_count': 0,
            'sheet_headers': [],
            'sheet_header_count': 0,
            'section_header_count': 0,
            'bullet_count': 0,
            'content_line_count': 0,
            'truncation_signs': [],
            'error': str(e)
        }

def find_corresponding_md(xlsx_path, md_output_dir):
    """Find the corresponding markdown file for an xlsx file."""
    # Get relative path from data_project root
    rel_path = xlsx_path.relative_to(DATA_PROJECT_DIR)

    # Change extension to .md
    md_rel_path = rel_path.with_suffix('.md')

    # Construct full md path
    md_path = md_output_dir / md_rel_path

    return md_path if md_path.exists() else None

def check_discrepancies(excel_stats, md_stats):
    """Check for discrepancies between Excel and Markdown."""
    issues = []

    if excel_stats.get('error'):
        issues.append(f"ERROR reading Excel: {excel_stats['error']}")
        return issues

    if md_stats.get('error'):
        issues.append(f"ERROR reading Markdown: {md_stats['error']}")
        return issues

    # Check if MD file exists
    if not md_stats:
        issues.append("CRITICAL: No corresponding markdown file found")
        return issues

    # Check file size
    if md_stats['file_size'] < 100:
        issues.append(f"CRITICAL: Markdown file suspiciously small ({md_stats['file_size']} bytes)")

    # Check truncation
    if md_stats['truncation_signs']:
        issues.append(f"WARNING: Possible truncation - {', '.join(md_stats['truncation_signs'])}")

    # Check sheet headers
    excel_sheet_names = [s['name'] for s in excel_stats['sheets']]
    md_sheet_headers = [h.replace('## ', '').strip() for h in md_stats['sheet_headers']]

    missing_sheets = []
    for sheet_name in excel_sheet_names:
        if sheet_name not in md_sheet_headers:
            missing_sheets.append(sheet_name)

    if missing_sheets:
        issues.append(f"CRITICAL: Missing sheet headers in MD: {', '.join(missing_sheets)}")

    extra_sheets = []
    for md_header in md_sheet_headers:
        if md_header not in excel_sheet_names:
            extra_sheets.append(md_header)

    if extra_sheets:
        issues.append(f"WARNING: Extra sheet headers in MD: {', '.join(extra_sheets)}")

    # Check record counts per sheet
    for sheet in excel_stats['sheets']:
        sheet_name = sheet['name']
        data_rows = sheet['data_rows']

        if sheet_name in md_sheet_headers:
            # This is a rough check - we can't easily match records to specific sheets
            # without more sophisticated parsing
            if data_rows > 0:
                # Just note sheets with data
                pass
            else:
                issues.append(f"INFO: Sheet '{sheet_name}' has 0 data rows in Excel")

    # Overall record count check
    total_excel_rows = sum(s['data_rows'] for s in excel_stats['sheets'])
    md_records = md_stats['record_count']

    if total_excel_rows > 0 and md_records == 0:
        issues.append(f"CRITICAL: Excel has {total_excel_rows} data rows but MD has 0 records")
    elif total_excel_rows > 0 and md_records > 0:
        # Allow for header rows (typically 1-2 per sheet)
        expected_records_min = total_excel_rows - (len(excel_stats['sheets']) * 3)
        expected_records_max = total_excel_rows

        if md_records < expected_records_min * 0.5:
            issues.append(f"WARNING: Record count mismatch - Excel has ~{total_excel_rows} rows, MD has {md_records} records (expected ~{expected_records_min}-{expected_records_max})")

    # Check if content is too sparse
    if md_stats['content_line_count'] < 10 and total_excel_rows > 10:
        issues.append(f"WARNING: Markdown content too sparse - only {md_stats['content_line_count']} lines for {total_excel_rows} Excel rows")

    return issues

def print_file_report(xlsx_path, excel_stats, md_stats, issues):
    """Print detailed report for a single file."""
    print("\n" + "="*80)
    print(f"FILE: {xlsx_path.name}")
    print("="*80)

    print("\nEXCEL STATISTICS:")
    if excel_stats.get('error'):
        print(f"  ERROR: {excel_stats['error']}")
    else:
        print(f"  Total Sheets: {excel_stats['total_sheets']}")
        for sheet in excel_stats['sheets']:
            print(f"\n  Sheet: '{sheet['name']}'")
            print(f"    Data Rows: {sheet['data_rows']}")
            print(f"    Data Columns: {sheet['data_cols']}")
            print(f"    Non-empty Cells: {sheet['non_empty_cells']}")
            print(f"    Merged Cells: {sheet['merged_cells']}")

    print("\nMARKDOWN STATISTICS:")
    if not md_stats:
        print("  ERROR: No markdown file found")
    elif md_stats.get('error'):
        print(f"  ERROR: {md_stats['error']}")
    else:
        print(f"  File Size: {md_stats['file_size']} bytes")
        print(f"  Total Characters: {md_stats['total_chars']}")
        print(f"  Record Blocks: {md_stats['record_count']}")
        print(f"  Sheet Headers (##): {md_stats['sheet_header_count']}")
        print(f"    Headers: {md_stats['sheet_headers']}")
        print(f"  Section Headers (###): {md_stats['section_header_count']}")
        print(f"  Bullet Items: {md_stats['bullet_count']}")
        print(f"  Content Lines: {md_stats['content_line_count']}")

    print("\nISSUES FOUND:")
    if issues:
        for issue in issues:
            if issue.startswith('CRITICAL'):
                print(f"  *** {issue}")
            elif issue.startswith('WARNING'):
                print(f"  **  {issue}")
            else:
                print(f"  *   {issue}")
    else:
        print("  None - conversion looks good!")

def main():
    """Main audit function."""
    print("COMPREHENSIVE XLSX-TO-MARKDOWN AUDIT")
    print("=" * 80)
    print(f"Data Project Directory: {DATA_PROJECT_DIR}")
    print(f"Markdown Output Directory: {MD_OUTPUT_DIR}")
    print("=" * 80)

    # Find all xlsx files
    xlsx_files = list(DATA_PROJECT_DIR.rglob('*.xlsx'))

    # Filter out temporary files
    xlsx_files = [f for f in xlsx_files if not f.name.startswith('~$')]

    print(f"\nFound {len(xlsx_files)} xlsx files to audit\n")

    all_issues = []
    file_reports = []

    for xlsx_path in sorted(xlsx_files):
        # Analyze Excel file
        excel_stats = analyze_excel_file(xlsx_path)

        # Find corresponding markdown
        md_path = find_corresponding_md(xlsx_path, MD_OUTPUT_DIR)

        # Analyze markdown if found
        md_stats = analyze_markdown_file(md_path) if md_path else None

        # Check for discrepancies
        issues = check_discrepancies(excel_stats, md_stats)

        # Store for summary
        file_reports.append({
            'xlsx_path': xlsx_path,
            'excel_stats': excel_stats,
            'md_stats': md_stats,
            'issues': issues
        })

        if issues:
            all_issues.extend([(xlsx_path.name, issue) for issue in issues])

        # Print file report
        print_file_report(xlsx_path, excel_stats, md_stats, issues)

    # Print summary
    print("\n\n" + "="*80)
    print("AUDIT SUMMARY")
    print("="*80)

    print(f"\nTotal Files Audited: {len(file_reports)}")

    critical_count = sum(1 for _, issue in all_issues if issue.startswith('CRITICAL'))
    warning_count = sum(1 for _, issue in all_issues if issue.startswith('WARNING'))
    info_count = sum(1 for _, issue in all_issues if issue.startswith('INFO'))

    print(f"Critical Issues: {critical_count}")
    print(f"Warnings: {warning_count}")
    print(f"Info: {info_count}")

    if critical_count > 0:
        print("\n*** CRITICAL ISSUES BY FILE ***")
        for filename, issue in all_issues:
            if issue.startswith('CRITICAL'):
                print(f"  {filename}: {issue}")

    if warning_count > 0:
        print("\n** WARNINGS BY FILE **")
        for filename, issue in all_issues:
            if issue.startswith('WARNING'):
                print(f"  {filename}: {issue}")

    files_with_issues = len([r for r in file_reports if r['issues']])
    files_ok = len(file_reports) - files_with_issues

    print(f"\n✓ Files OK: {files_ok}")
    print(f"✗ Files with Issues: {files_with_issues}")

    if files_ok == len(file_reports):
        print("\n🎉 ALL FILES PASSED AUDIT!")
    else:
        print(f"\n⚠ {files_with_issues} file(s) need attention")

if __name__ == '__main__':
    main()
