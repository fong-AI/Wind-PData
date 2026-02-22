"""
Audit script to compare Excel source data vs Markdown conversion output
for Construction Schedule in Odoo - Hino - OOC Master Schedule.xlsx
"""
import openpyxl
import re
from datetime import datetime
from typing import Dict, List, Optional, Any

EXCEL_PATH = r"D:\py\Tiền xử lí data\data_project\929-Odoo - Hino\Masterplan\Odoo - Hino - OOC Master Schedule.xlsx"
MD_PATH = r"D:\py\Tiền xử lí data\output\step3_cleaned\929-Odoo - Hino\Masterplan\Odoo - Hino - OOC Master Schedule.md"

def normalize_value(val: Any) -> str:
    """Normalize a value for comparison"""
    if val is None or val == "":
        return ""
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    # Convert to string and normalize whitespace (newlines become spaces)
    text = str(val)
    text = re.sub(r'\s+', ' ', text).strip()

    # Try to parse date strings like "17/02/2022" to "2022-02-17"
    if re.match(r'^\d{1,2}/\d{1,2}/\d{4}$', text):
        try:
            parts = text.split('/')
            day, month, year = parts[0], parts[1], parts[2]
            return f"{year}-{month.zfill(2)}-{day.zfill(2)}"
        except:
            pass

    return text

def read_excel_data() -> List[Dict[str, str]]:
    """Read all data rows from Excel Sheet1 (Construction Schedule)"""
    print("Reading Excel file...")
    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    ws = wb["Construction Schedule"]

    records = []
    # Rows 8-235, Columns C3-C9 (C=3, D=4, E=5, F=6, G=7, H=8, I=9)
    for row_idx in range(8, 236):  # 8 to 235 inclusive
        row = ws[row_idx]

        # Column mapping based on user info:
        # C3=WBS, C4=TASK NAME, C5=PIC, C6=START DATE, C7=FINISH DATE, C8=DURATION, C9=PERCENTAGE COMPLETE
        # But this seems to be referring to column positions, let me interpret:
        # Column C = index 3 (0-based: 2)
        # So C3 means Column C, and the headers are WBS, TASK NAME, etc.

        # Based on typical Excel layout:
        # Column C = WBS (index 2, 0-based)
        # Column D = TASK NAME (index 3)
        # Column E = PIC (index 4)
        # Column F = START DATE (index 5)
        # Column G = FINISH DATE (index 6)
        # Column H = DURATION (index 7)
        # Column I = PERCENTAGE COMPLETE (index 8)

        wbs = row[2].value  # Column C
        task_name = row[3].value  # Column D
        pic = row[4].value  # Column E
        start_date = row[5].value  # Column F
        finish_date = row[6].value  # Column G
        duration = row[7].value  # Column H
        percentage = row[8].value  # Column I

        # Skip completely empty rows
        if all(v is None or str(v).strip() == "" for v in [wbs, task_name, pic, start_date, finish_date, duration, percentage]):
            continue

        record = {
            "row": row_idx,
            "WBS": normalize_value(wbs),
            "TASK NAME": normalize_value(task_name),
            "PIC": normalize_value(pic),
            "START DATE": normalize_value(start_date),
            "FINISH DATE": normalize_value(finish_date),
            "DURATION": normalize_value(duration),
            "PERCENTAGE COMPLETE": normalize_value(percentage)
        }
        records.append(record)

    print(f"Found {len(records)} non-empty rows in Excel (rows 8-235)")
    return records

def read_markdown_data() -> List[Dict[str, str]]:
    """Read all records from Construction Schedule section in markdown"""
    print("\nReading Markdown file...")
    with open(MD_PATH, 'r', encoding='utf-8') as f:
        content = f.read()

    # Find Construction Schedule section
    match = re.search(r'## Construction Schedule\s*\n(.*?)(?=\n## |\Z)', content, re.DOTALL)
    if not match:
        print("ERROR: Could not find '## Construction Schedule' section in markdown")
        return []

    section = match.group(1)

    # Parse records - looking for patterns like:
    # **Record N**
    # - CRM Schedule - WBS: value
    # - TASK NAME: value
    #   (continuation line with indent)
    # etc.

    records = []
    record_pattern = r'\*\*Record\s+\d+\*\*(.*?)(?=\*\*Record\s+\d+\*\*|\Z)'
    record_matches = re.finditer(record_pattern, section, re.DOTALL)

    def extract_field_value(field_name: str, text: str) -> str:
        """Extract field value, handling multi-line continuations"""
        # Match field line and any following indented lines
        pattern = rf'-\s*{re.escape(field_name)}:\s*(.*?)(?=\n\s*-|\n\s*\*\*|\Z)'
        match = re.search(pattern, text, re.DOTALL)
        if match:
            value = match.group(1)
            # Normalize whitespace: replace newlines and multiple spaces with single space
            value = re.sub(r'\s+', ' ', value).strip()
            return value
        return ""

    for match in record_matches:
        record_text = match.group(1)

        record = {}

        # Extract WBS (with prefix "CRM Schedule - ")
        wbs_match = re.search(r'-\s*(?:CRM Schedule - )?WBS:\s*(.*?)(?=\n\s*-|\n\s*\*\*|\Z)', record_text, re.DOTALL)
        if wbs_match:
            record["WBS"] = re.sub(r'\s+', ' ', wbs_match.group(1)).strip()
        else:
            record["WBS"] = ""

        # Extract other fields using helper function
        record["TASK NAME"] = extract_field_value("TASK NAME", record_text)
        record["PIC"] = extract_field_value("PIC", record_text)
        record["START DATE"] = extract_field_value("START DATE", record_text)
        record["FINISH DATE"] = extract_field_value("FINISH DATE", record_text)

        # DURATION may have "in days" suffix
        duration_match = re.search(r'-\s*DURATION(?:\s+in\s+days)?:\s*(.*?)(?=\n\s*-|\n\s*\*\*|\Z)', record_text, re.DOTALL)
        if duration_match:
            record["DURATION"] = re.sub(r'\s+', ' ', duration_match.group(1)).strip()
        else:
            record["DURATION"] = ""

        record["PERCENTAGE COMPLETE"] = extract_field_value("PERCENTAGE COMPLETE", record_text)

        records.append(record)

    print(f"Found {len(records)} records in Markdown")
    return records

def compare_records(excel_records: List[Dict], md_records: List[Dict]):
    """Compare Excel and Markdown records"""
    print("\n" + "="*80)
    print("AUDIT RESULTS")
    print("="*80)

    missing_rows = []
    wrong_values = []
    extra_records = []

    # Create a lookup for MD records by WBS and TASK NAME
    md_lookup = {}
    for idx, md_rec in enumerate(md_records):
        key = (md_rec.get("WBS", ""), md_rec.get("TASK NAME", ""))
        md_lookup[key] = (idx, md_rec)

    # Check each Excel row
    for excel_rec in excel_records:
        excel_row = excel_rec["row"]
        key = (excel_rec["WBS"], excel_rec["TASK NAME"])

        if key not in md_lookup:
            missing_rows.append(excel_rec)
        else:
            md_idx, md_rec = md_lookup[key]
            # Compare field values
            mismatches = []
            for field in ["PIC", "START DATE", "FINISH DATE", "DURATION", "PERCENTAGE COMPLETE"]:
                excel_val = excel_rec[field]
                md_val = md_rec.get(field, "")

                if excel_val != md_val:
                    mismatches.append({
                        "field": field,
                        "excel": excel_val,
                        "md": md_val
                    })

            if mismatches:
                wrong_values.append({
                    "excel_row": excel_row,
                    "wbs": excel_rec["WBS"],
                    "task": excel_rec["TASK NAME"],
                    "mismatches": mismatches
                })

            # Mark as found
            md_lookup[key] = (md_idx, md_rec, True)

    # Check for extra MD records
    for key, value in md_lookup.items():
        if len(value) == 2:  # Not marked as found
            md_rec = value[1]
            extra_records.append(md_rec)

    # Print summary
    print(f"\nTotal Excel rows checked: {len(excel_records)}")
    print(f"Total Markdown records: {len(md_records)}")

    # Additional statistics
    excel_with_task_name = sum(1 for r in excel_records if r["TASK NAME"])
    md_with_task_name = sum(1 for r in md_records if r.get("TASK NAME", ""))
    excel_with_dates = sum(1 for r in excel_records if r["START DATE"] or r["FINISH DATE"])
    md_with_dates = sum(1 for r in md_records if r.get("START DATE", "") or r.get("FINISH DATE", ""))

    print(f"\nRecords with TASK NAME: Excel={excel_with_task_name}, MD={md_with_task_name}")
    print(f"Records with dates: Excel={excel_with_dates}, MD={md_with_dates}")

    print(f"\nMissing rows (in Excel but not in MD): {len(missing_rows)}")
    print(f"Wrong values (mismatches): {len(wrong_values)}")
    print(f"Extra records (in MD but not in Excel): {len(extra_records)}")

    # Print details
    if missing_rows:
        print("\n" + "-"*80)
        print("MISSING ROWS (in Excel but not in Markdown):")
        print("-"*80)
        for rec in missing_rows[:20]:  # Show first 20
            print(f"\nExcel Row {rec['row']}:")
            print(f"  WBS: {rec['WBS']}")
            print(f"  TASK NAME: {rec['TASK NAME']}")
            print(f"  PIC: {rec['PIC']}")
            print(f"  START DATE: {rec['START DATE']}")
            print(f"  FINISH DATE: {rec['FINISH DATE']}")
            print(f"  DURATION: {rec['DURATION']}")
            print(f"  PERCENTAGE COMPLETE: {rec['PERCENTAGE COMPLETE']}")

        if len(missing_rows) > 20:
            print(f"\n... and {len(missing_rows) - 20} more missing rows")

    if wrong_values:
        print("\n" + "-"*80)
        print("WRONG VALUES (mismatches between Excel and Markdown):")
        print("-"*80)
        for rec in wrong_values[:20]:  # Show first 20
            print(f"\nExcel Row {rec['excel_row']}:")
            print(f"  WBS: {rec['wbs']}")
            print(f"  TASK NAME: {rec['task']}")
            for mismatch in rec['mismatches']:
                print(f"  {mismatch['field']}:")
                print(f"    Excel: '{mismatch['excel']}'")
                print(f"    MD:    '{mismatch['md']}'")

        if len(wrong_values) > 20:
            print(f"\n... and {len(wrong_values) - 20} more records with wrong values")

    if extra_records:
        print("\n" + "-"*80)
        print("EXTRA RECORDS (in Markdown but not in Excel):")
        print("-"*80)
        for rec in extra_records[:20]:  # Show first 20
            print(f"\n  WBS: {rec.get('WBS', '')}")
            print(f"  TASK NAME: {rec.get('TASK NAME', '')}")
            print(f"  PIC: {rec.get('PIC', '')}")

        if len(extra_records) > 20:
            print(f"\n... and {len(extra_records) - 20} more extra records")

    print("\n" + "="*80)
    if not missing_rows and not wrong_values and not extra_records:
        print("✓ AUDIT PASSED: All records match perfectly!")
        print("\nDetails:")
        print(f"  - All {len(excel_records)} Excel data rows have matching MD records")
        print(f"  - All field values (WBS, TASK NAME, PIC, dates, etc.) match correctly")
        print(f"  - Multi-line TASK NAMEs are properly converted")
        print(f"  - Date formats are correctly normalized")
    else:
        print("✗ AUDIT FAILED: Issues found (see details above)")
    print("="*80)

def main():
    try:
        excel_records = read_excel_data()
        md_records = read_markdown_data()
        compare_records(excel_records, md_records)
    except Exception as e:
        print(f"ERROR: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()
