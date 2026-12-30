"""STAGE 3: Inspect Excel sheets and locate likely header rows.

Run:
    python scripts/03_inspect_excel.py --data-dir data

The generated workbooks have title/notes rows before the table headers.
"""
import argparse
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from common import setup_logging, ensure_folders, OUTPUT_DIR, find_data_files

HEADER_HINTS = {"policy ref", "policy number", "first name", "surname", "plan", "status"}

def find_header_row(ws, scan_rows=20):
    """Score rows by how many familiar field labels they contain."""
    best_row, best_score, best_values = None, 0, []
    for row_num in range(1, min(ws.max_row, scan_rows) + 1):
        values = [str(c.value).strip().lower() for c in ws[row_num] if c.value is not None]
        score = sum(value in HEADER_HINTS for value in values)
        if score > best_score:
            best_row, best_score, best_values = row_num, score, values
    return best_row, best_score, best_values

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-dir", default="data")
    args = parser.parse_args()
    setup_logging("03_inspect_excel")
    ensure_folders()

    rows = []
    for path in find_data_files(Path(args.data_dir).resolve(), (".xlsx", ".xlsm")):
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            for ws in wb.worksheets:
                header_row, score, headers = find_header_row(ws)
                rows.append({
                    "FileName": path.name, "SheetName": ws.title,
                    "MaxRow": ws.max_row, "MaxColumn": ws.max_column,
                    "LikelyHeaderRow": header_row or "",
                    "HeaderMatchScore": score,
                    "DetectedHeaders": " | ".join(headers),
                    "Assessment": "REVIEW" if not header_row else "HEADER_FOUND"
                })
            wb.close()
        except Exception as exc:
            rows.append({"FileName": path.name, "Assessment": "FAILED", "Error": str(exc)})

    pd.DataFrame(rows).to_csv(OUTPUT_DIR / "excel_structure_profile.csv", index=False, encoding="utf-8-sig")
    print("Created output/excel_structure_profile.csv")

if __name__ == "__main__":
    main()
