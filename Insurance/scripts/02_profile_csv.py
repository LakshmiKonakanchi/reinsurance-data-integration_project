"""STAGE 2: Profile CSV files without changing them.

Run:
    python scripts/02_profile_csv.py --data-dir data

Creates output/csv_profile.csv and output/csv_column_profile.csv.
"""
import argparse
from pathlib import Path
import pandas as pd
from common import setup_logging, ensure_folders, OUTPUT_DIR, find_data_files

def read_csv_safely(path: Path) -> pd.DataFrame:
    """Try common encodings; keep values as text for reliable initial assessment."""
    last_error = None
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return pd.read_csv(path, dtype=str, encoding=encoding)
        except Exception as exc:
            last_error = exc
    raise last_error

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-dir", default="data")
    args = parser.parse_args()
    setup_logging("02_profile_csv")
    ensure_folders()

    summary, column_rows = [], []
    for path in find_data_files(Path(args.data_dir).resolve(), (".csv",)):
        try:
            df = read_csv_safely(path)
            summary.append({
                "FileName": path.name, "Rows": len(df), "Columns": len(df.columns),
                "ColumnNames": " | ".join(map(str, df.columns)),
                "DuplicateRows": int(df.duplicated().sum()),
                "CompletelyBlankRows": int(df.isna().all(axis=1).sum()),
                "ReadStatus": "SUCCESS", "Error": ""
            })
            for col in df.columns:
                values = df[col]
                column_rows.append({
                    "FileName": path.name, "ColumnName": col,
                    "NonNullCount": int(values.notna().sum()),
                    "NullCount": int(values.isna().sum()),
                    "BlankStringCount": int(values.fillna("").astype(str).str.strip().eq("").sum()),
                    "DistinctValues": int(values.nunique(dropna=True)),
                    "SampleValues": " | ".join(values.dropna().astype(str).head(3).tolist())
                })
        except Exception as exc:
            summary.append({"FileName": path.name, "ReadStatus": "FAILED", "Error": str(exc)})

    pd.DataFrame(summary).to_csv(OUTPUT_DIR / "csv_profile.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(column_rows).to_csv(OUTPUT_DIR / "csv_column_profile.csv", index=False, encoding="utf-8-sig")
    print("Created csv_profile.csv and csv_column_profile.csv")

if __name__ == "__main__":
    main()
