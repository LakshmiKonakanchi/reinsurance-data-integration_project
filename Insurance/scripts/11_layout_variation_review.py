"""STAGE 11: Review differences in client file layouts.

Run:
    python scripts/11_layout_variation_review.py --data-dir data

Creates a simple review list from CSV headers and Excel worksheet/header profiles.
The purpose is to identify layout changes before changing extraction code.
"""
import argparse
from pathlib import Path
import pandas as pd
from common import setup_logging, ensure_folders, OUTPUT_DIR, find_data_files

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-dir", default="data")
    args = parser.parse_args()
    setup_logging("11_layout_variation_review")
    ensure_folders()
    data_dir = Path(args.data_dir).resolve()
    findings = []

    # Compare CSV column sets with the first CSV file as a baseline.
    csv_files = find_data_files(data_dir, (".csv",))
    baseline = None
    baseline_file = ""
    for path in csv_files:
        try:
            cols = list(pd.read_csv(path, nrows=0, encoding="utf-8-sig").columns)
            if baseline is None:
                baseline, baseline_file = set(cols), path.name
                findings.append({"FileName": path.name, "Format": "CSV",
                                 "Finding": "BASELINE", "Details": "First CSV used as comparison baseline"})
            else:
                missing = sorted(baseline - set(cols))
                additional = sorted(set(cols) - baseline)
                findings.append({
                    "FileName": path.name, "Format": "CSV",
                    "Finding": "LAYOUT_MATCH" if not missing and not additional else "LAYOUT_DIFFERENCE",
                    "Details": f"Missing vs baseline: {missing}; Additional: {additional}"
                })
        except Exception as exc:
            findings.append({"FileName": path.name, "Format": "CSV", "Finding": "READ_FAILED", "Details": str(exc)})

    # Use the Excel structure report if Stage 3 has already been run.
    excel_report = OUTPUT_DIR / "excel_structure_profile.csv"
    if excel_report.exists():
        excel = pd.read_csv(excel_report, dtype=str).fillna("")
        for _, row in excel.iterrows():
            findings.append({
                "FileName": row.get("FileName", ""),
                "Format": "EXCEL",
                "Finding": row.get("Assessment", "REVIEW"),
                "Details": f"Sheet={row.get('SheetName','')}; Header row={row.get('LikelyHeaderRow','')}; "
                           f"Headers={row.get('DetectedHeaders','')}"
            })
    else:
        findings.append({"FileName": "", "Format": "EXCEL", "Finding": "PROFILE_NOT_FOUND",
                         "Details": "Run Stage 3 before reviewing Excel layouts."})

    target = OUTPUT_DIR / "layout_variation_review.csv"
    pd.DataFrame(findings).to_csv(target, index=False, encoding="utf-8-sig")
    print(f"Saved layout review: {target}")

if __name__ == "__main__":
    main()
