"""STAGE 4: Extract CSV records into the common target layout.

Run:
    python scripts/04_extract_csv.py --data-dir data
"""
import argparse
from pathlib import Path
import pandas as pd
from common import (setup_logging, ensure_folders, OUTPUT_DIR, find_data_files,
                    map_columns, filename_client_code, STANDARD_COLUMNS)

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-dir", default="data")
    args = parser.parse_args()
    setup_logging("04_extract_csv")
    ensure_folders()

    extracted = []
    for path in find_data_files(Path(args.data_dir).resolve(), (".csv",)):
        try:
            df = pd.read_csv(path, dtype=str, encoding="utf-8-sig")
            mapped = map_columns(df)
            mapped["ClientCode"] = mapped["ClientCode"].fillna(filename_client_code(path))
            mapped["SourceFile"] = path.name
            mapped["SourceFormat"] = "CSV"
            mapped["SourceRowNumber"] = range(2, len(mapped) + 2)  # header is row 1
            mapped["ExtractionStatus"] = "EXTRACTED"
            extracted.append(mapped)
            print(f"Extracted {len(mapped)} rows from {path.name}")
        except Exception as exc:
            print(f"FAILED: {path.name}: {exc}")

    result = pd.concat(extracted, ignore_index=True) if extracted else pd.DataFrame(columns=STANDARD_COLUMNS)
    target = OUTPUT_DIR / "csv_extracted.csv"
    result.to_csv(target, index=False, encoding="utf-8-sig")
    print(f"Total extracted rows: {len(result)}")
    print(f"Saved: {target}")

if __name__ == "__main__":
    main()
