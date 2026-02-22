"""
Sample verification script to show side-by-side comparison of Excel vs MD
for selected records from Construction Schedule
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
    text = str(val)
    text = re.sub(r'\s+', ' ', text).strip()
    if re.match(r'^\d{1,2}/\d{1,2}/\d{4}$', text):
        try:
            parts = text.split('/')
            day, month, year = parts[0], parts[1], parts[2]
            return f"{year}-{month.zfill(2)}-{day.zfill(2)}"
        except:
            pass
    return text

def get_excel_record(row_num: int) -> Dict[str, str]:
    """Get a single record from Excel by row number"""
    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    ws = wb["Construction Schedule"]
    row = ws[row_num]

    return {
        "row": row_num,
        "WBS": normalize_value(row[2].value),
        "TASK NAME": normalize_value(row[3].value),
        "PIC": normalize_value(row[4].value),
        "START DATE": normalize_value(row[5].value),
        "FINISH DATE": normalize_value(row[6].value),
        "DURATION": normalize_value(row[7].value),
        "PERCENTAGE COMPLETE": normalize_value(row[8].value)
    }

def get_md_record_by_wbs(wbs: str) -> Optional[Dict[str, str]]:
    """Find a record in markdown by WBS"""
    with open(MD_PATH, 'r', encoding='utf-8') as f:
        content = f.read()

    match = re.search(r'## Construction Schedule\s*\n(.*?)(?=\n## |\Z)', content, re.DOTALL)
    if not match:
        return None

    section = match.group(1)
    record_pattern = r'\*\*Record\s+\d+\*\*(.*?)(?=\*\*Record\s+\d+\*\*|\Z)'
    record_matches = re.finditer(record_pattern, section, re.DOTALL)

    def extract_field_value(field_name: str, text: str) -> str:
        pattern = rf'-\s*{re.escape(field_name)}:\s*(.*?)(?=\n\s*-|\n\s*\*\*|\Z)'
        match = re.search(pattern, text, re.DOTALL)
        if match:
            value = match.group(1)
            value = re.sub(r'\s+', ' ', value).strip()
            return value
        return ""

    for match in record_matches:
        record_text = match.group(1)

        wbs_match = re.search(r'-\s*(?:CRM Schedule - )?WBS:\s*(.*?)(?=\n\s*-|\n\s*\*\*|\Z)', record_text, re.DOTALL)
        if wbs_match:
            record_wbs = re.sub(r'\s+', ' ', wbs_match.group(1)).strip()
            if record_wbs == wbs:
                duration_match = re.search(r'-\s*DURATION(?:\s+in\s+days)?:\s*(.*?)(?=\n\s*-|\n\s*\*\*|\Z)', record_text, re.DOTALL)
                return {
                    "WBS": record_wbs,
                    "TASK NAME": extract_field_value("TASK NAME", record_text),
                    "PIC": extract_field_value("PIC", record_text),
                    "START DATE": extract_field_value("START DATE", record_text),
                    "FINISH DATE": extract_field_value("FINISH DATE", record_text),
                    "DURATION": re.sub(r'\s+', ' ', duration_match.group(1)).strip() if duration_match else "",
                    "PERCENTAGE COMPLETE": extract_field_value("PERCENTAGE COMPLETE", record_text)
                }
    return None

def print_comparison(excel_rec: Dict, md_rec: Dict):
    """Print side-by-side comparison"""
    print(f"\n{'='*100}")
    print(f"Excel Row {excel_rec['row']} vs Markdown Record (WBS: {excel_rec['WBS']})")
    print(f"{'='*100}")

    fields = ["WBS", "TASK NAME", "PIC", "START DATE", "FINISH DATE", "DURATION", "PERCENTAGE COMPLETE"]
    for field in fields:
        excel_val = excel_rec.get(field, "")
        md_val = md_rec.get(field, "") if md_rec else ""
        match = "✓" if excel_val == md_val else "✗"

        print(f"\n{field}:")
        print(f"  Excel: {excel_val[:100]}{'...' if len(excel_val) > 100 else ''}")
        print(f"  MD:    {md_val[:100]}{'...' if len(md_val) > 100 else ''}")
        print(f"  Match: {match}")

def main():
    print("="*100)
    print("SAMPLE VERIFICATION: Excel vs Markdown Comparison")
    print("="*100)

    # Sample interesting rows to verify
    sample_rows = [
        9,    # Regular record with dates
        10,   # Record with PIC
        26,   # Record with date format issue (17/02/2022)
        113,  # Multi-line TASK NAME
        204,  # Another multi-line TASK NAME
        8,    # Section header (no task name)
    ]

    for row_num in sample_rows:
        excel_rec = get_excel_record(row_num)
        md_rec = get_md_record_by_wbs(excel_rec["WBS"])
        print_comparison(excel_rec, md_rec)

    print(f"\n{'='*100}")
    print("Sample verification complete!")
    print(f"{'='*100}")

if __name__ == "__main__":
    main()
