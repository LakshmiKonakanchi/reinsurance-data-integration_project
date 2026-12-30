"""STAGE 14: Create a concise handover summary from completed reports.

Run after the earlier stages:
    python scripts/14_handover_summary.py

Creates output/handover_summary.txt. Missing reports are listed rather than
being treated as if the work was completed.
"""
from pathlib import Path
import pandas as pd
from common import setup_logging, ensure_folders, OUTPUT_DIR

REPORTS = [
    "file_inventory.csv", "csv_profile.csv", "csv_column_profile.csv",
    "excel_structure_profile.csv", "layout_variation_review.csv",
    "file_failure_assessment.csv", "exception_report.csv",
    "reconciliation_report.csv"
]

def main():
    setup_logging("14_handover_summary")
    ensure_folders()
    lines = [
        "MUNICH RE — LIFE INSURANCE CLIENT DATA HANDOVER",
        "=" * 52,
        "Purpose: summarise file receiving, assessment, extraction and validation evidence.",
        "This summary is generated from available output reports; it does not certify business approval.",
        ""
    ]
    for report_name in REPORTS:
        path = OUTPUT_DIR / report_name
        if not path.exists():
            lines.append(f"[NOT AVAILABLE] {report_name} — run the relevant stage.")
            continue
        try:
            df = pd.read_csv(path, dtype=str, encoding="utf-8-sig")
            lines.append(f"[AVAILABLE] {report_name} — {len(df)} report rows")
            if report_name == "file_inventory.csv" and "Extension" in df.columns:
                lines.append("  Files by extension:")
                for ext, count in df["Extension"].value_counts().items():
                    lines.append(f"    {ext}: {count}")
            if report_name == "reconciliation_report.csv" and "ReconciliationStatus" in df.columns:
                lines.append("  Reconciliation statuses:")
                for status, count in df["ReconciliationStatus"].value_counts().items():
                    lines.append(f"    {status}: {count}")
            if report_name == "exception_report.csv":
                lines.append(f"  Exceptions recorded: {len(df)}")
        except Exception as exc:
            lines.append(f"[READ ERROR] {report_name}: {exc}")
        lines.append("")

    lines.extend([
        "HANDOVER CHECKS",
        "- Original client files remain unchanged.",
        "- Source filename and row/page references are retained where available.",
        "- Exceptions are reported, not silently deleted.",
        "- Record-count differences require investigation before downstream use.",
        "- Confirm currency, reporting period and business scope before comparing financial totals.",
        "- Obtain business/data-owner clarification for unresolved exceptions.",
        ""
    ])
    target = OUTPUT_DIR / "handover_summary.txt"
    target.write_text("\n".join(lines), encoding="utf-8")
    print(f"Created handover summary: {target}")

if __name__ == "__main__":
    main()
