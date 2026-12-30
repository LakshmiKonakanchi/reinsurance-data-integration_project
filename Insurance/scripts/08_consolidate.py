"""STAGE 8: Combine the four extracted-format CSV outputs.

Run after scripts 04, 05, 06 and 07:
    python scripts/08_consolidate.py
"""
from pathlib import Path
import pandas as pd
from common import setup_logging, ensure_folders, OUTPUT_DIR, STANDARD_COLUMNS

INPUTS = ["csv_extracted.csv", "excel_extracted.csv", "txt_extracted.csv", "pdf_extracted.csv"]

def main():
    setup_logging("08_consolidate")
    ensure_folders()
    frames = []
    for name in INPUTS:
        path = OUTPUT_DIR / name
        if path.exists():
            df = pd.read_csv(path, dtype=str, encoding="utf-8-sig")
            for col in STANDARD_COLUMNS:
                if col not in df.columns:
                    df[col] = ""
            frames.append(df[STANDARD_COLUMNS])
            print(f"Loaded {name}: {len(df)} rows")
        else:
            print(f"Not found yet (run its extraction stage first): {name}")

    combined = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=STANDARD_COLUMNS)
    target = OUTPUT_DIR / "consolidated_client_data.csv"
    combined.to_csv(target, index=False, encoding="utf-8-sig")
    print(f"Combined rows: {len(combined)}")
    print(f"Saved: {target}")

if __name__ == "__main__":
    main()
