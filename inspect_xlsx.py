import openpyxl
import glob
import os

base = "/home/phong/PROJECT/ai-knowledge-hub/data_projectname/data_project/1202-OdooCE - Maxbond - BA Documents/BluePrint"
files = glob.glob(os.path.join(base, "*.xlsx"))

for fpath in sorted(files):
    print("=" * 100)
    print(f"FILE: {os.path.basename(fpath)}")
    print("=" * 100)
    wb = openpyxl.load_workbook(fpath, data_only=True)
    for sname in wb.sheetnames:
        ws = wb[sname]
        print(f"\n  SHEET: {sname}")
        print(f"    Rows: {ws.max_row}, Cols: {ws.max_column}")

        # Merged cells
        merged = list(ws.merged_cells.ranges)
        print(f"    Merged cell ranges ({len(merged)}):")
        for m in merged:
            print(f"      {m}")

        # First 3 rows
        print(f"    First 3 rows:")
        for i, row in enumerate(ws.iter_rows(min_row=1, max_row=min(3, ws.max_row), values_only=False), 1):
            vals = [cell.value for cell in row]
            print(f"      Row {i}: {vals}")

        # Images
        images = ws._images if hasattr(ws, '_images') else []
        print(f"    Images: {len(images)}")

    wb.close()
    print()
