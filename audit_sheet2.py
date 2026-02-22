#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Audit Sheet2 conversion quality: Excel vs Markdown
"""

import openpyxl
import re
from pathlib import Path

# Paths
excel_path = r"D:\py\Tiền xử lí data\data_project\929-Odoo - Hino\Masterplan\Odoo - Hino - OOC Master Schedule.xlsx"
md_path = r"D:\py\Tiền xử lí data\output\step3_cleaned\929-Odoo - Hino\Masterplan\Odoo - Hino - OOC Master Schedule.md"

def read_excel_sheet2(path):
    """Read all non-empty values from Sheet2 column B"""
    wb = openpyxl.load_workbook(path, data_only=True)

    # Find Sheet2
    sheet = None
    for name in wb.sheetnames:
        if name.lower() == 'sheet2':
            sheet = wb[name]
            break

    if not sheet:
        print("ERROR: Sheet2 not found in Excel file")
        return []

    print(f"Found sheet: {sheet.title}")
    print(f"Sheet dimensions: {sheet.max_row} rows x {sheet.max_column} columns")

    # Read column B (index 2) for rows 1-41
    values = []
    for row in range(1, 42):  # rows 1-41
        cell = sheet.cell(row=row, column=2)  # Column B
        if cell.value is not None:
            val = str(cell.value).strip()
            if val:
                values.append((row, val))

    return values

def read_markdown_sheet2(path):
    """Read the Sheet2 section from markdown"""
    with open(path, 'r', encoding='utf-8') as f:
        content = f.read()

    # Find Sheet2 section
    match = re.search(r'^## Sheet2\s*$(.*?)(?=^## |\Z)', content, re.MULTILINE | re.DOTALL)
    if not match:
        print("ERROR: ## Sheet2 section not found in markdown")
        return []

    sheet2_content = match.group(1).strip()

    # Parse headers (###) and items (-)
    lines = sheet2_content.split('\n')
    items = []

    for line in lines:
        line = line.strip()
        if not line:
            continue

        # Section header
        if line.startswith('### '):
            header = line[4:].strip()
            items.append(('header', header))
        # Bullet item
        elif line.startswith('- '):
            item = line[2:].strip()
            items.append(('item', item))

    return items

def classify_excel_value(value):
    """Classify Excel value as header or item"""
    # Headers typically have numbers/dots/colons like "1.", "2.", "3.1"
    # Or end with colon
    if re.match(r'^\d+\.', value) or value.endswith(':'):
        return 'header'
    else:
        return 'item'

def normalize_text(text):
    """Normalize text for comparison"""
    # Remove extra spaces, normalize punctuation
    text = re.sub(r'\s+', ' ', text.strip())
    return text

def compare_data(excel_data, md_data):
    """Compare Excel vs Markdown data"""
    print("\n" + "="*80)
    print("AUDIT RESULTS")
    print("="*80)

    # Convert Excel data to structured format
    excel_items = []
    for row, value in excel_data:
        item_type = classify_excel_value(value)
        excel_items.append((row, item_type, normalize_text(value)))

    print(f"\nExcel Sheet2 (Column B):")
    print(f"  Total non-empty cells: {len(excel_items)}")
    headers_count = sum(1 for _, t, _ in excel_items if t == 'header')
    items_count = sum(1 for _, t, _ in excel_items if t == 'item')
    print(f"  Headers: {headers_count}")
    print(f"  Items: {items_count}")

    print(f"\nMarkdown Sheet2 section:")
    print(f"  Total entries: {len(md_data)}")
    md_headers_count = sum(1 for t, _ in md_data if t == 'header')
    md_items_count = sum(1 for t, _ in md_data if t == 'item')
    print(f"  Headers: {md_headers_count}")
    print(f"  Items: {md_items_count}")

    # Create normalized lists for comparison
    excel_headers = [(row, normalize_text(v)) for row, t, v in excel_items if t == 'header']
    excel_items_list = [(row, normalize_text(v)) for row, t, v in excel_items if t == 'item']

    md_headers = [normalize_text(v) for t, v in md_data if t == 'header']
    md_items_list = [normalize_text(v) for t, v in md_data if t == 'item']

    # Check for missing, extra, and wrong values
    print("\n" + "-"*80)
    print("HEADER COMPARISON")
    print("-"*80)

    missing_headers = []
    for row, header in excel_headers:
        if header not in md_headers:
            missing_headers.append((row, header))

    extra_headers = []
    for header in md_headers:
        if not any(header == h for _, h in excel_headers):
            extra_headers.append(header)

    if missing_headers:
        print(f"\n❌ MISSING HEADERS ({len(missing_headers)}):")
        for row, header in missing_headers:
            print(f"  Row {row}: {header}")
    else:
        print("\n✓ All Excel headers found in markdown")

    if extra_headers:
        print(f"\n⚠ EXTRA HEADERS ({len(extra_headers)}):")
        for header in extra_headers:
            print(f"  {header}")
    else:
        print("✓ No extra headers in markdown")

    print("\n" + "-"*80)
    print("ITEM COMPARISON")
    print("-"*80)

    missing_items = []
    for row, item in excel_items_list:
        if item not in md_items_list:
            missing_items.append((row, item))

    extra_items = []
    for item in md_items_list:
        if not any(item == i for _, i in excel_items_list):
            extra_items.append(item)

    if missing_items:
        print(f"\n❌ MISSING ITEMS ({len(missing_items)}):")
        for row, item in missing_items:
            print(f"  Row {row}: {item}")
    else:
        print("\n✓ All Excel items found in markdown")

    if extra_items:
        print(f"\n⚠ EXTRA ITEMS ({len(extra_items)}):")
        for item in extra_items:
            print(f"  {item}")
    else:
        print("✓ No extra items in markdown")

    # Check order
    print("\n" + "-"*80)
    print("ORDER VERIFICATION")
    print("-"*80)

    # Reconstruct order from Excel
    excel_sequence = [(t, v) for _, t, v in excel_items]

    if len(md_data) == len(excel_sequence):
        order_issues = []
        for i, ((e_type, e_val), (m_type, m_val)) in enumerate(zip(excel_sequence, md_data)):
            e_val_norm = normalize_text(e_val)
            m_val_norm = normalize_text(m_val)

            if e_type != m_type or e_val_norm != m_val_norm:
                order_issues.append((i+1, e_type, e_val_norm, m_type, m_val_norm))

        if order_issues:
            print(f"\n❌ ORDER ISSUES ({len(order_issues)}):")
            for pos, e_type, e_val, m_type, m_val in order_issues[:10]:  # Show first 10
                print(f"  Position {pos}:")
                print(f"    Excel: [{e_type}] {e_val}")
                print(f"    MD:    [{m_type}] {m_val}")
        else:
            print("\n✓ Order is correct")
    else:
        print(f"\n⚠ Cannot verify order - different counts (Excel: {len(excel_sequence)}, MD: {len(md_data)})")

    # Detailed side-by-side comparison
    print("\n" + "-"*80)
    print("DETAILED SIDE-BY-SIDE COMPARISON")
    print("-"*80)
    print("\nExcel (Column B) → Markdown (Sheet2)")
    print("-"*80)

    max_len = max(len(excel_items), len(md_data))
    for i in range(max_len):
        if i < len(excel_items):
            row, e_type, e_val = excel_items[i]
            excel_display = f"Row {row:2d} [{e_type:6s}] {e_val[:60]}"
        else:
            excel_display = " " * 70

        if i < len(md_data):
            m_type, m_val = md_data[i]
            md_display = f"[{m_type:6s}] {m_val[:60]}"
        else:
            md_display = ""

        # Check if they match
        if i < len(excel_items) and i < len(md_data):
            match = (e_type == m_type and normalize_text(e_val) == normalize_text(m_val))
            symbol = "✓" if match else "✗"
        else:
            symbol = "⚠"

        print(f"{symbol} {excel_display} | {md_display}")

    # Summary
    print("\n" + "="*80)
    print("SUMMARY")
    print("="*80)

    total_issues = len(missing_headers) + len(extra_headers) + len(missing_items) + len(extra_items)

    if total_issues == 0 and len(excel_items) == len(md_data):
        print("\n✅ PERFECT MATCH - No issues found!")
        print(f"   - All {len(excel_headers)} headers converted correctly")
        print(f"   - All {len(excel_items_list)} items converted correctly")
        print(f"   - Order is preserved")
    else:
        print(f"\n⚠ Issues found: {total_issues}")
        if missing_headers:
            print(f"   - Missing headers: {len(missing_headers)}")
        if extra_headers:
            print(f"   - Extra headers: {len(extra_headers)}")
        if missing_items:
            print(f"   - Missing items: {len(missing_items)}")
        if extra_items:
            print(f"   - Extra items: {len(extra_items)}")

def main():
    print("Reading Excel Sheet2...")
    excel_data = read_excel_sheet2(excel_path)

    if not excel_data:
        return

    print(f"\nFound {len(excel_data)} non-empty cells in column B")
    print("\nFirst 5 entries:")
    for row, value in excel_data[:5]:
        print(f"  Row {row}: {value[:80]}")

    print("\n" + "-"*80)
    print("Reading Markdown Sheet2...")
    md_data = read_markdown_sheet2(md_path)

    if not md_data:
        return

    print(f"\nFound {len(md_data)} entries in Sheet2 section")
    print("\nFirst 5 entries:")
    for item_type, value in md_data[:5]:
        print(f"  [{item_type}] {value[:80]}")

    # Compare
    compare_data(excel_data, md_data)

if __name__ == '__main__':
    main()
