"""STAGE 7: Extract tabular rows from PDF statements.

Install first:
    pip install pdfplumber

Run:
    python scripts/07_extract_pdf.py --data-dir data

PDF extraction can vary with document layout. Always inspect the output and compare
page counts and record counts with the original statement.
"""
import argparse
from pathlib import Path
import re
import pandas as pd
import pdfplumber
from common import setup_logging, ensure_folders, OUTPUT_DIR, find_data_files, filename_client_code, STANDARD_COLUMNS

PDF_HEADERS = ["Line", "PolicyNumber", "Insured", "ProductType", "PolicyStatus",
               "InceptionDate", "PremiumAmount", "Currency", "TransactionDate", "TransactionReference"]

def clean_cell(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-dir", default="data")
    args = parser.parse_args()
    setup_logging("07_extract_pdf")
    ensure_folders()

    results = []
    for path in find_data_files(Path(args.data_dir).resolve(), (".pdf",)):
        extracted_count = 0
        try:
            with pdfplumber.open(path) as pdf:
                for page_number, page in enumerate(pdf.pages, start=1):
                    tables = page.extract_tables()
                    for table in tables:
                        for raw_row in table:
                            cells = [clean_cell(x) for x in raw_row]
                            # Skip header rows and short/noise rows.
                            if not cells or "Policy ref" in " ".join(cells):
                                continue
                            if len(cells) < 10 or not cells[1]:
                                continue
                            record = dict(zip(PDF_HEADERS, cells[:10]))
                            insured_parts = record.get("Insured", "").split(maxsplit=1)
                            row = {
                                "ClientCode": filename_client_code(path),
                                "PolicyNumber": record.get("PolicyNumber", ""),
                                "InsuredFirstName": insured_parts[0] if insured_parts else "",
                                "InsuredLastName": insured_parts[1] if len(insured_parts) > 1 else "",
                                "ProductType": record.get("ProductType", ""),
                                "PolicyStatus": record.get("PolicyStatus", ""),
                                "InceptionDate": record.get("InceptionDate", ""),
                                "PremiumAmount": record.get("PremiumAmount", ""),
                                "Currency": record.get("Currency", ""),
                                "TransactionDate": record.get("TransactionDate", ""),
                                "TransactionReference": record.get("TransactionReference", ""),
                                "SourceFile": path.name, "SourceFormat": "PDF",
                                "SourceRowNumber": extracted_count + 1, "SourcePage": page_number,
                                "ExtractionStatus": "EXTRACTED", "ErrorReason": ""
                            }
                            for col in STANDARD_COLUMNS:
                                row.setdefault(col, "")
                            results.append(row)
                            extracted_count += 1
            print(f"{path.name}: extracted {extracted_count} table rows")
        except Exception as exc:
            print(f"FAILED: {path.name}: {exc}")

    df = pd.DataFrame(results, columns=STANDARD_COLUMNS)
    df.to_csv(OUTPUT_DIR / "pdf_extracted.csv", index=False, encoding="utf-8-sig")
    print(f"Saved {len(df)} PDF rows")

if __name__ == "__main__":
    main()
