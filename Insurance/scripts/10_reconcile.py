"""STAGE 10: Reconcile source file counts with extracted output counts.

Run:
    python scripts/10_reconcile.py --data-dir data

For this training pack, each source file is expected to contain 1,000 business
records. CSV/Excel/TXT/PDF source formats are counted independently.
"""
import argparse
from pathlib import Path
import pandas as pd
from common import setup_logging, ensure_folders, OUTPUT_DIR, find_data_files

OUTPUT_BY_FORMAT = {
    ".csv": "csv_extracted.csv",
    ".xlsx": "excel_extracted.csv",
    ".txt": "txt_extracted.csv",
    ".pdf": "pdf_extracted.csv",
}

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-dir", default="data")
    parser.add_argument("--expected-records", type=int, default=1000,
                        help="Expected business records per source file")
    args = parser.parse_args()
    setup_logging("10_reconcile")
    ensure_folders()

    source_counts = {}
    for ext in OUTPUT_BY_FORMAT:
        for path in find_data_files(Path(args.data_dir).resolve(), (ext,)):
            source_counts[path.name] = {
                "SourceFile": path.name, "Format": ext.lstrip(".").upper(),
                "ExpectedRecords": args.expected_records
            }

    extracted_by_file = {}
    for ext, output_name in OUTPUT_BY_FORMAT.items():
        output_path = OUTPUT_DIR / output_name
        if not output_path.exists():
            print(f"Missing output {output_name}; run the extraction stage first.")
            continue
        df = pd.read_csv(output_path, dtype=str, encoding="utf-8-sig")
        if "SourceFile" not in df.columns:
            continue
        counts = df.groupby("SourceFile").size().to_dict()
        extracted_by_file.update(counts)

    rows = []
    for file_name, info in source_counts.items():
        actual = int(extracted_by_file.get(file_name, 0))
        expected = info["ExpectedRecords"]
        rows.append({
            **info, "ExtractedRecords": actual,
            "Difference": expected - actual,
            "ReconciliationStatus": "MATCH" if expected == actual else "INVESTIGATE"
        })

    report = pd.DataFrame(rows)
    report.to_csv(OUTPUT_DIR / "reconciliation_report.csv", index=False, encoding="utf-8-sig")
    print(f"Source files checked: {len(report)}")
    print(report["ReconciliationStatus"].value_counts(dropna=False).to_string())
    print(f"Saved: {OUTPUT_DIR / 'reconciliation_report.csv'}")

if __name__ == "__main__":
    main()
