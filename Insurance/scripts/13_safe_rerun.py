"""STAGE 13: Rerun one format's extraction safely with a before/after snapshot.

Examples:
    python scripts/13_safe_rerun.py --stage csv
    python scripts/13_safe_rerun.py --stage excel

The extraction scripts write a fresh output file (they do not append). This makes
a full-format rerun repeatable and avoids duplicate rows from appending the same
source data twice. A timestamped copy of the previous output is retained.
"""
import argparse
from datetime import datetime
from pathlib import Path
import subprocess
import sys
import pandas as pd
from common import setup_logging, ensure_folders, OUTPUT_DIR, PROJECT_DIR

STAGES = {
    "csv": ("04_extract_csv.py", "csv_extracted.csv"),
    "excel": ("05_extract_excel.py", "excel_extracted.csv"),
    "txt": ("06_extract_txt.py", "txt_extracted.csv"),
    "pdf": ("07_extract_pdf.py", "pdf_extracted.csv"),
}

def count_rows(path):
    if not path.exists():
        return 0
    return len(pd.read_csv(path, dtype=str, encoding="utf-8-sig"))

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--stage", choices=STAGES.keys(), required=True)
    parser.add_argument("--data-dir", default="data")
    args = parser.parse_args()
    setup_logging("13_safe_rerun")

    script_name, output_name = STAGES[args.stage]
    output_path = OUTPUT_DIR / output_name
    before = count_rows(output_path)

    if output_path.exists():
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup = OUTPUT_DIR / f"{output_path.stem}_before_rerun_{stamp}.csv"
        backup.write_bytes(output_path.read_bytes())
        print(f"Previous output backed up to: {backup.name}")

    script_path = Path(__file__).resolve().parent / script_name
    command = [sys.executable, str(script_path), "--data-dir", args.data_dir]
    completed = subprocess.run(command, cwd=PROJECT_DIR, check=False)
    after = count_rows(output_path)

    report = pd.DataFrame([{
        "Format": args.stage.upper(), "RowsBeforeRerun": before,
        "RowsAfterRerun": after, "Difference": after - before,
        "ProcessExitCode": completed.returncode,
        "RerunStatus": "SUCCESS" if completed.returncode == 0 else "FAILED"
    }])
    report.to_csv(OUTPUT_DIR / "safe_rerun_report.csv", index=False, encoding="utf-8-sig")
    print(report.to_string(index=False))
    print("Check the rerun report and compare source-level counts before accepting the rerun.")

if __name__ == "__main__":
    main()
