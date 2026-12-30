"""STAGE 9: Run basic business and technical quality checks.

Run:
    python scripts/09_quality_checks.py

This script flags issues; it does not delete or silently repair source records.
"""
from pathlib import Path
import pandas as pd
from common import setup_logging, ensure_folders, OUTPUT_DIR

INPUT = OUTPUT_DIR / "consolidated_client_data.csv"
VALID_STATUSES = {"active", "lapsed", "pending", "paid up", "surrendered", "in force"}

def main():
    setup_logging("09_quality_checks")
    ensure_folders()
    if not INPUT.exists():
        raise FileNotFoundError("Run scripts/08_consolidate.py first.")

    df = pd.read_csv(INPUT, dtype=str, encoding="utf-8-sig").fillna("")
    issues = []

    def add_issue(index, column, value, reason):
        row = df.iloc[index]
        issues.append({
            "SourceFile": row.get("SourceFile", ""),
            "SourceFormat": row.get("SourceFormat", ""),
            "SourceRowNumber": row.get("SourceRowNumber", ""),
            "PolicyNumber": row.get("PolicyNumber", ""),
            "ColumnName": column, "SourceValue": value, "Issue": reason
        })

    for i, row in df.iterrows():
        if not row["PolicyNumber"].strip():
            add_issue(i, "PolicyNumber", row["PolicyNumber"], "Missing policy number")
        if row["PolicyStatus"].strip() and row["PolicyStatus"].strip().lower() not in VALID_STATUSES:
            add_issue(i, "PolicyStatus", row["PolicyStatus"], "Unexpected policy status")
        if row["InceptionDate"].strip() and pd.isna(pd.to_datetime(row["InceptionDate"], errors="coerce", dayfirst=True)):
            add_issue(i, "InceptionDate", row["InceptionDate"], "Invalid or unrecognised date")
        premium = row["PremiumAmount"].strip().replace(",", "")
        premium = premium.replace(row["Currency"].strip(), "").strip()
        if premium and pd.isna(pd.to_numeric(premium, errors="coerce")):
            add_issue(i, "PremiumAmount", row["PremiumAmount"], "Premium is not numeric")
        if row["TransactionReference"].strip() == "":
            add_issue(i, "TransactionReference", "", "Missing transaction reference")

    # Duplicate transaction references are flagged, not removed.
    refs = df["TransactionReference"].str.strip()
    duplicate_mask = refs.ne("") & refs.duplicated(keep=False)
    for i in df.index[duplicate_mask]:
        add_issue(i, "TransactionReference", df.loc[i, "TransactionReference"], "Duplicate transaction reference")

    exception_df = pd.DataFrame(issues)
    exception_df.to_csv(OUTPUT_DIR / "exception_report.csv", index=False, encoding="utf-8-sig")

    # Preserve all rows; this is a status view, not a destructive filter.
    issue_counts = exception_df.groupby("SourceFile").size().rename("IssueCount").reset_index() if not exception_df.empty else pd.DataFrame(columns=["SourceFile", "IssueCount"])
    issue_counts.to_csv(OUTPUT_DIR / "quality_summary_by_file.csv", index=False, encoding="utf-8-sig")
    print(f"Records assessed: {len(df)}")
    print(f"Exceptions raised: {len(exception_df)}")
    print(f"Saved exception_report.csv and quality_summary_by_file.csv")

if __name__ == "__main__":
    main()
