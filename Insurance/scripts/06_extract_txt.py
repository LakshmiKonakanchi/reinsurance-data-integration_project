"""STAGE 6: Parse semi-structured TXT records.

Run:
    python scripts/06_extract_txt.py --data-dir data

This parser is deliberately explicit: it recognises the three record layouts in
the supplied synthetic training files. Real client layouts need their own rules.
"""
import argparse
from pathlib import Path
import re
import pandas as pd
from common import setup_logging, ensure_folders, OUTPUT_DIR, find_data_files, filename_client_code, STANDARD_COLUMNS

def first_match(patterns, text):
    """Try alternative regular expressions and return the first captured value."""
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE | re.MULTILINE)
        if match:
            return match.group(1).strip()
    return ""

def parse_record(block):
    """Extract one record block; missing matches are kept blank for later review."""
    row = {}
    row["PolicyNumber"] = first_match([
        r"Policy Ref\s*=\s*([^;|\n]+)", r"Policy Number:\s*([^|\n]+)",
        r"POLICY\s*=\s*([^|]+)"
    ], block)
    insured = first_match([
        r"Insured\s*=\s*([^\n]+)", r"Insured party:\s*([^\n]+)",
        r"Life assured:\s*([^;\n]+)"
    ], block)
    parts = insured.strip().split(maxsplit=1)
    row["InsuredFirstName"] = parts[0] if parts else ""
    row["InsuredLastName"] = parts[1] if len(parts) > 1 else ""

    row["ProductType"] = first_match([
        r"Plan:\s*([^|\n]+)", r"Policy Type:\s*([^|\n]+)",
        r"TYPE\s*=\s*([^|]+)"
    ], block)
    row["PolicyStatus"] = first_match([
        r"Current standing:\s*([^\n]+)", r"Status\s*\[([^\]]+)\]",
        r"STATUS\s*=\s*([^|\n]+)"
    ], block)
    row["InceptionDate"] = first_match([
        r"Commencement:\s*([^\n;]+)", r"Start date:\s*([^;\n]+)"
    ], block)
    row["ReportDate"] = first_match([r"Reporting date:\s*([^;]+)"], block)
    premium = first_match([r"Premium due:\s*(.*?)\s+[A-Z]{3}\b"], block)
    row["PremiumAmount"] = premium
    row["Currency"] = first_match([r"Premium due:.*?\s+([A-Z]{3})\b"], block)
    row["PaymentFrequency"] = first_match([r"Payment cycle:\s*([^;]+)"], block)
    row["PaymentMethod"] = first_match([r"Collection:\s*([^\n]+)"], block)
    row["ClaimReference"] = first_match([r"Claim ref\s+([^|\n]+)"], block)
    row["ClaimAmount"] = first_match([r"claim value\s+([^|\n]+)"], block)
    row["ClaimStatus"] = first_match([r"outcome\s+([^\n]+)"], block)
    return row

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-dir", default="data")
    args = parser.parse_args()
    setup_logging("06_extract_txt")
    ensure_folders()

    results = []
    for path in find_data_files(Path(args.data_dir).resolve(), (".txt",)):
        text = path.read_text(encoding="utf-8", errors="replace")
        blocks = re.split(r"(?=RECORD\s+\d+)", text)
        record_number = 0
        for block in blocks:
            if not re.search(r"RECORD\s+\d+", block):
                continue
            record_number += 1
            row = parse_record(block)
            row.update({
                "ClientCode": filename_client_code(path),
                "ClientName": path.name.split("_")[1] if "_" in path.name else "",
                "SourceFile": path.name,
                "SourceFormat": "TXT",
                "SourceRowNumber": record_number,
                "ExtractionStatus": "EXTRACTED" if row.get("PolicyNumber") else "REVIEW",
                "ErrorReason": "" if row.get("PolicyNumber") else "Policy number not parsed"
            })
            # Fill all common columns so each record has a consistent shape.
            for col in STANDARD_COLUMNS:
                row.setdefault(col, "")
            results.append(row)
        print(f"{path.name}: identified {record_number} record blocks")

    df = pd.DataFrame(results, columns=STANDARD_COLUMNS)
    df.to_csv(OUTPUT_DIR / "txt_extracted.csv", index=False, encoding="utf-8-sig")
    print(f"Saved {len(df)} TXT records")

if __name__ == "__main__":
    main()
