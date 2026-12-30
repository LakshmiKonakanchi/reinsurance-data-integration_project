"""STAGE 12: Test whether incoming files can be opened and read.

Run:
    python scripts/12_file_failure_assessment.py --data-dir data

This is a controlled failure-assessment exercise. It does not repair files.
"""
import argparse
from pathlib import Path
import pandas as pd
import pdfplumber
from openpyxl import load_workbook
from common import setup_logging, ensure_folders, OUTPUT_DIR, find_data_files

def test_file(path):
    ext = path.suffix.lower()
    if ext == ".csv":
        # Read a small sample to check delimiter/encoding/readability.
        pd.read_csv(path, nrows=5, encoding="utf-8-sig")
    elif ext == ".xlsx":
        wb = load_workbook(path, read_only=True, data_only=True)
        _ = wb.sheetnames
        wb.close()
    elif ext == ".txt":
        path.read_text(encoding="utf-8", errors="strict")
    elif ext == ".pdf":
        with pdfplumber.open(path) as pdf:
            if len(pdf.pages) == 0:
                raise ValueError("PDF contains no pages")
            _ = pdf.pages[0].extract_text()
    return "READABLE", ""

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-dir", default="data")
    args = parser.parse_args()
    setup_logging("12_file_failure_assessment")
    ensure_folders()

    rows = []
    for path in find_data_files(Path(args.data_dir).resolve(), (".csv", ".xlsx", ".txt", ".pdf")):
        try:
            status, error = test_file(path)
        except Exception as exc:
            status, error = "FAILED", str(exc)
        rows.append({
            "FileName": path.name, "Format": path.suffix.lower(),
            "FileSizeBytes": path.stat().st_size,
            "ReadStatus": status, "ErrorReason": error
        })
        print(f"{status}: {path.name}")

    report = pd.DataFrame(rows)
    target = OUTPUT_DIR / "file_failure_assessment.csv"
    report.to_csv(target, index=False, encoding="utf-8-sig")
    print(f"Saved: {target}")

if __name__ == "__main__":
    main()
