"""STAGE 5: Extract Excel worksheets with variable header positions.

Run:
    python scripts/05_extract_excel.py --data-dir data

The script scans the first 20 rows for a likely header, then maps source headings.
"""
import argparse
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from common import (setup_logging, ensure_folders, OUTPUT_DIR, find_data_files,
                    map_columns, filename_client_code, STANDARD_COLUMNS)

HEADER_HINTS = {"policy ref", "policy number", "first name", "surname", "plan", "status"}

def locate_header(raw, scan_rows=20):
    """Return the zero-based row index with the strongest header-label match."""
    best_index, best_score = None, 0
    for index in range(min(len(raw), scan_rows)):
        values = {str(v).strip().lower() for v in raw.iloc[index].dropna().tolist()}
        score = len(values & HEADER_HINTS)
        if score > best_score:
            best_index, best_score = index, score
    return best_index if best_score >= 2 else None

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-dir", default="data")
    args = parser.parse_args()
    setup_logging("05_extract_excel")
    ensure_folders()

    outputs = []
    for path in find_data_files(Path(args.data_dir).resolve(), (".xlsx",)):
        try:
            book = pd.ExcelFile(path, engine="openpyxl")
            for sheet in book.sheet_names:
                raw = pd.read_excel(path, sheet_name=sheet, header=None, dtype=str, engine="openpyxl")
                header_index = locate_header(raw)
                if header_index is None:
                    print(f"NO HEADER FOUND: {path.name} / {sheet}")
                    continue
                headers = raw.iloc[header_index].fillna("").astype(str).str.strip().tolist()
                data = raw.iloc[header_index + 1:].copy()
                data.columns = headers
                data = data.dropna(how="all")
                mapped = map_columns(data)
                mapped["ClientCode"] = mapped["ClientCode"].fillna(filename_client_code(path))
                mapped["SourceFile"] = path.name
                mapped["SourceFormat"] = "EXCEL"
                mapped["SourceRowNumber"] = [int(x) for x in range(header_index + 2, header_index + 2 + len(mapped))]
                mapped["ExtractionStatus"] = "EXTRACTED"
                mapped["ErrorReason"] = ""
                outputs.append(mapped)
                print(f"{path.name} | {sheet}: {len(mapped)} rows (header Excel row {header_index + 1})")
        except Exception as exc:
            print(f"FAILED: {path.name}: {exc}")

    result = pd.concat(outputs, ignore_index=True) if outputs else pd.DataFrame(columns=STANDARD_COLUMNS)
    result.to_csv(OUTPUT_DIR / "excel_extracted.csv", index=False, encoding="utf-8-sig")
    print(f"Total extracted rows: {len(result)}")

if __name__ == "__main__":
    main()
