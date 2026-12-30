"""
Munich Re – Life Insurance File Assessment Pipeline
===================================================

A single-file version of Stages 1–12.

Install dependencies:
    pip install pandas openpyxl pdfplumber
    # Optional, only if you need legacy .xls files:
    pip install xlrd

Recommended project structure:
    munich_re_project/
        data/
        output/
        logs/
        munich_re_assessment.py

Run the complete assessment:
    python munich_re_assessment.py

Use a different input folder:
    python munich_re_assessment.py --data-dir "D:/MunichRe/data"

Change expected records per source file:
    python munich_re_assessment.py --expected-records 1000

Run selected stages:
    python munich_re_assessment.py --stages inventory profile extract consolidate quality reconcile layout failures

Notes:
- Source files are never modified.
- Extraction outputs are standardised, but source values are not silently corrected.
- Exceptions are reported for review.
- PDF table extraction depends on the layout of each client's PDF.
"""

from __future__ import annotations

import argparse
import logging
import re
import sys
from collections import Counter
from pathlib import Path
from typing import Any

import pandas as pd

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    from openpyxl import load_workbook
except ImportError:
    load_workbook = None


# ---------------------------------------------------------------------------
# 1. PROJECT CONFIGURATION
# ---------------------------------------------------------------------------

SCRIPT_DIR = Path(__file__).resolve().parent

# If this script is stored in an "scripts" folder, use its parent as the
# project root. Otherwise, treat the script's own folder as the project root.
PROJECT_DIR = SCRIPT_DIR.parent if SCRIPT_DIR.name.casefold() == "scripts" else SCRIPT_DIR

DEFAULT_DATA_DIR = PROJECT_DIR / "data"
OUTPUT_DIR = PROJECT_DIR / "output"
LOG_DIR = PROJECT_DIR / "logs"

SUPPORTED_EXTENSIONS = (".csv", ".xlsx", ".xlsm", ".xls", ".txt", ".pdf")

STANDARD_COLUMNS = [
    "ClientCode", "ClientName", "PolicyNumber", "InsuredFirstName",
    "InsuredLastName", "ProductType", "PolicyStatus", "InceptionDate",
    "ReportDate", "PremiumAmount", "Currency", "PaymentFrequency",
    "PaymentMethod", "BrokerCode", "BranchCode", "ClaimReference",
    "ClaimAmount", "ClaimStatus", "TransactionReference",
    "TransactionDate", "SourceSystem", "SourceFile", "SourceFormat",
    "SourceRowNumber", "SourcePage", "ExtractionStatus", "ErrorReason"
]

ALIASES = {
    "ClientCode": ["ClientCode", "Client Code"],
    "ClientName": ["ClientName", "Client Name", "Insurer", "Company"],
    "PolicyNumber": [
        "PolicyNumber", "Policy Ref", "Policy Ref.", "Policy Reference",
        "Policy Number", "POLICY", "Policy"
    ],
    "InsuredFirstName": ["InsuredFirstName", "First Name", "Given Name"],
    "InsuredLastName": ["InsuredLastName", "Surname", "Last Name", "Family Name"],
    "ProductType": ["ProductType", "Plan", "Product", "Policy Type"],
    "PolicyStatus": ["PolicyStatus", "Status", "Current standing", "Standing"],
    "InceptionDate": ["InceptionDate", "Start Date", "Commencement", "Policy Start Date"],
    "ReportDate": ["ReportDate", "Data Date", "Reporting date", "Report Date"],
    "PremiumAmount": ["PremiumAmount", "Premium (Local)", "Premium", "Premium due"],
    "Currency": ["Currency", "CCY", "Currency Code"],
    "PaymentFrequency": ["PaymentFrequency", "Frequency", "Payment cycle"],
    "PaymentMethod": ["PaymentMethod", "Collection Method", "Collection"],
    "BrokerCode": ["BrokerCode", "Broker ID", "Intermediary Code"],
    "BranchCode": ["BranchCode", "Branch", "Branch ID"],
    "ClaimReference": ["ClaimReference", "Claim Ref", "Claim Reference"],
    "ClaimAmount": ["ClaimAmount", "Claim Value", "Claim Amount"],
    "ClaimStatus": ["ClaimStatus", "Claim Outcome", "Claim Status"],
    "TransactionReference": ["TransactionReference", "Transaction Ref", "Txn Ref"],
    "TransactionDate": ["TransactionDate", "Transaction Date", "Txn date"],
    "SourceSystem": ["SourceSystem", "Origin", "Source System"],
}

HEADER_HINTS = {
    "policy ref", "policy number", "policy", "first name",
    "surname", "plan", "status", "policy reference"
}

VALID_STATUSES = {
    "active", "lapsed", "pending", "paid up", "surrendered", "in force"
}

INPUT_OUTPUTS = {
    ".csv": "csv_extracted.csv",
    ".xlsx": "excel_extracted.csv",
    ".xlsm": "excel_extracted.csv",
    ".xls": "excel_extracted.csv",
    ".txt": "txt_extracted.csv",
    ".pdf": "pdf_extracted.csv",
}

PDF_HEADERS = [
    "Line", "PolicyNumber", "Insured", "ProductType", "PolicyStatus",
    "InceptionDate", "PremiumAmount", "Currency", "TransactionDate",
    "TransactionReference"
]


# ---------------------------------------------------------------------------
# 2. COMMON UTILITIES
# ---------------------------------------------------------------------------

def ensure_folders() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    LOG_DIR.mkdir(parents=True, exist_ok=True)


def setup_logging() -> None:
    ensure_folders()
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        handlers=[
            logging.StreamHandler(),
            logging.FileHandler(LOG_DIR / "munich_re_assessment.log", encoding="utf-8")
        ],
        force=True,
    )


def find_data_files(data_dir: Path, extensions=SUPPORTED_EXTENSIONS) -> list[Path]:
    if not data_dir.exists():
        raise FileNotFoundError(
            f"Input folder not found: {data_dir}\n"
            "Create the folder or provide the correct path with --data-dir."
        )
    return sorted(
        p for p in data_dir.rglob("*")
        if p.is_file() and p.suffix.lower() in extensions
    )


def clean_header(value: Any) -> str:
    value = str(value).replace("\ufeff", "").strip()
    return re.sub(r"\s+", " ", value).casefold()


def filename_client_code(path: Path) -> str:
    match = re.match(r"^(C\d{3})_", path.name, flags=re.IGNORECASE)
    return match.group(1).upper() if match else ""


def read_csv_safely(path: Path, **kwargs) -> pd.DataFrame:
    last_error = None
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return pd.read_csv(path, encoding=encoding, **kwargs)
        except UnicodeDecodeError as exc:
            last_error = exc
    if last_error:
        raise last_error
    raise RuntimeError(f"Could not read CSV: {path}")


def save_report(df: pd.DataFrame, name: str) -> Path:
    ensure_folders()
    target = OUTPUT_DIR / name
    df.to_csv(target, index=False, encoding="utf-8-sig")
    logging.info("Saved %s (%s rows)", target, len(df))
    return target


def empty_standard_frame() -> pd.DataFrame:
    return pd.DataFrame(columns=STANDARD_COLUMNS)


def standardise_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Map aliases and prevent duplicate target headings from breaking output."""
    alias_lookup = {
        clean_header(alias): standard
        for standard, aliases in ALIASES.items()
        for alias in aliases
    }

    # Build target columns one at a time. If multiple source headings map to
    # one target, keep the first non-empty value and fill its gaps from others.
    result = pd.DataFrame(index=df.index)
    for standard in STANDARD_COLUMNS:
        matching = [
            col for col in df.columns
            if alias_lookup.get(clean_header(col)) == standard
        ]
        if matching:
            series = df[matching[0]].copy()
            for col in matching[1:]:
                series = series.where(
                    series.notna() & series.astype(str).str.strip().ne(""),
                    df[col]
                )
            result[standard] = series
        elif standard in df.columns:
            result[standard] = df[standard]
        else:
            result[standard] = pd.NA

    return result[STANDARD_COLUMNS]


def add_source_metadata(
    df: pd.DataFrame,
    path: Path,
    source_format: str,
    source_rows: list[int] | range,
    status: str = "EXTRACTED",
) -> pd.DataFrame:
    out = standardise_columns(df)
    out["ClientCode"] = out["ClientCode"].fillna("").astype(str)
    inferred_code = filename_client_code(path)
    out.loc[out["ClientCode"].str.strip().eq(""), "ClientCode"] = inferred_code
    out["SourceFile"] = path.name
    out["SourceFormat"] = source_format
    out["SourceRowNumber"] = list(source_rows)
    out["ExtractionStatus"] = status
    out["ErrorReason"] = out["ErrorReason"].fillna("")
    return out[STANDARD_COLUMNS]


def record_file_error(stage: str, path: Path, exc: Exception) -> dict:
    message = f"{type(exc).__name__}: {exc}"
    logging.exception("%s failed for %s", stage, path.name)
    return {
        "Stage": stage,
        "FileName": path.name,
        "Status": "FAILED",
        "ErrorReason": message,
    }


# ---------------------------------------------------------------------------
# 3. STAGE 1 – FILE INVENTORY
# ---------------------------------------------------------------------------

def stage_inventory(data_dir: Path) -> pd.DataFrame:
    logging.info("Stage 1: file inventory started")
    rows = []
    for path in find_data_files(data_dir):
        stat = path.stat()
        rows.append({
            "FileName": path.name,
            "RelativePath": str(path.relative_to(data_dir)),
            "Extension": path.suffix.lower(),
            "SizeBytes": stat.st_size,
            "SizeKB": round(stat.st_size / 1024, 2),
            "ModifiedDate": pd.Timestamp(stat.st_mtime, unit="s").isoformat(),
            "ClientCode": filename_client_code(path),
        })
    report = pd.DataFrame(rows)
    save_report(report, "file_inventory.csv")
    logging.info("Stage 1 completed: %s files inventoried", len(report))
    return report


# ---------------------------------------------------------------------------
# 4. STAGE 2 – CSV PROFILING
# ---------------------------------------------------------------------------

def stage_profile_csv(data_dir: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    logging.info("Stage 2: CSV profiling started")
    summary, column_rows, errors = [], [], []

    for path in find_data_files(data_dir, (".csv",)):
        try:
            df = read_csv_safely(path, dtype=str, keep_default_na=True)
            summary.append({
                "FileName": path.name,
                "Rows": len(df),
                "Columns": len(df.columns),
                "ColumnNames": " | ".join(map(str, df.columns)),
                "DuplicateRows": int(df.duplicated().sum()),
                "CompletelyBlankRows": int(df.isna().all(axis=1).sum()),
                "ReadStatus": "SUCCESS",
                "Error": "",
            })
            for col in df.columns:
                values = df[col]
                column_rows.append({
                    "FileName": path.name,
                    "ColumnName": str(col),
                    "NonNullCount": int(values.notna().sum()),
                    "NullCount": int(values.isna().sum()),
                    "BlankStringCount": int(
                        values.fillna("").astype(str).str.strip().eq("").sum()
                    ),
                    "DistinctValues": int(values.nunique(dropna=True)),
                    "SampleValues": " | ".join(
                        values.dropna().astype(str).head(3).tolist()
                    ),
                })
        except Exception as exc:
            summary.append({
                "FileName": path.name, "Rows": "", "Columns": "",
                "ColumnNames": "", "DuplicateRows": "", "CompletelyBlankRows": "",
                "ReadStatus": "FAILED", "Error": str(exc),
            })
            errors.append(record_file_error("CSV_PROFILE", path, exc))

    summary_df = pd.DataFrame(summary)
    columns_df = pd.DataFrame(column_rows)
    save_report(summary_df, "csv_profile.csv")
    save_report(columns_df, "csv_column_profile.csv")
    if errors:
        save_report(pd.DataFrame(errors), "processing_errors.csv")
    return summary_df, columns_df


# ---------------------------------------------------------------------------
# 5. STAGE 3 – EXCEL STRUCTURE INSPECTION
# ---------------------------------------------------------------------------

def find_header_row_openpyxl(ws, scan_rows: int = 30):
    best_row, best_score, best_values = None, 0, []
    for row_num in range(1, min(ws.max_row or 0, scan_rows) + 1):
        values = [
            str(cell.value).strip().casefold()
            for cell in ws[row_num]
            if cell.value is not None
        ]
        score = sum(value in HEADER_HINTS for value in values)
        if score > best_score:
            best_row, best_score, best_values = row_num, score, values
    return best_row, best_score, best_values


def stage_inspect_excel(data_dir: Path) -> pd.DataFrame:
    logging.info("Stage 3: Excel inspection started")
    rows = []

    for path in find_data_files(data_dir, (".xlsx", ".xlsm", ".xls")):
        try:
            if path.suffix.lower() == ".xls":
                # xlrd is required for old binary .xls workbooks.
                book = pd.ExcelFile(path, engine="xlrd")
                for sheet in book.sheet_names:
                    raw = pd.read_excel(book, sheet_name=sheet, header=None, nrows=30)
                    header_row, score, headers = locate_header_in_dataframe(raw)
                    rows.append({
                        "FileName": path.name, "SheetName": sheet,
                        "MaxRow": "", "MaxColumn": "",
                        "LikelyHeaderRow": header_row + 1 if header_row is not None else "",
                        "HeaderMatchScore": score,
                        "DetectedHeaders": " | ".join(headers),
                        "Assessment": "HEADER_FOUND" if header_row is not None else "REVIEW",
                    })
                continue

            if load_workbook is None:
                raise ImportError("Install openpyxl: pip install openpyxl")
            wb = load_workbook(path, read_only=True, data_only=True)
            try:
                for ws in wb.worksheets:
                    header_row, score, headers = find_header_row_openpyxl(ws)
                    rows.append({
                        "FileName": path.name, "SheetName": ws.title,
                        "MaxRow": ws.max_row, "MaxColumn": ws.max_column,
                        "LikelyHeaderRow": header_row or "",
                        "HeaderMatchScore": score,
                        "DetectedHeaders": " | ".join(headers),
                        "Assessment": "HEADER_FOUND" if header_row else "REVIEW",
                    })
            finally:
                wb.close()
        except Exception as exc:
            rows.append({
                "FileName": path.name, "SheetName": "",
                "Assessment": "FAILED", "Error": str(exc),
            })

    report = pd.DataFrame(rows)
    save_report(report, "excel_structure_profile.csv")
    return report


def locate_header_in_dataframe(raw: pd.DataFrame, scan_rows: int = 30):
    best_index, best_score, best_headers = None, 0, []
    for index in range(min(len(raw), scan_rows)):
        values = [
            str(v).strip().casefold()
            for v in raw.iloc[index].dropna().tolist()
        ]
        score = sum(value in HEADER_HINTS for value in values)
        if score > best_score:
            best_index, best_score, best_headers = index, score, values
    return best_index if best_score >= 2 else None, best_score, best_headers


# ---------------------------------------------------------------------------
# 6. STAGE 4 – CSV EXTRACTION
# ---------------------------------------------------------------------------

def stage_extract_csv(data_dir: Path) -> pd.DataFrame:
    logging.info("Stage 4: CSV extraction started")
    outputs, errors = [], []

    for path in find_data_files(data_dir, (".csv",)):
        try:
            df = read_csv_safely(path, dtype=str)
            mapped = add_source_metadata(
                df, path, "CSV", range(2, len(df) + 2)
            )
            outputs.append(mapped)
            logging.info("CSV extracted: %s (%s rows)", path.name, len(mapped))
        except Exception as exc:
            errors.append(record_file_error("CSV_EXTRACT", path, exc))

    result = pd.concat(outputs, ignore_index=True) if outputs else empty_standard_frame()
    save_report(result, "csv_extracted.csv")
    if errors:
        save_report(pd.DataFrame(errors), "csv_extraction_errors.csv")
    return result


# ---------------------------------------------------------------------------
# 7. STAGE 5 – EXCEL EXTRACTION
# ---------------------------------------------------------------------------

def stage_extract_excel(data_dir: Path) -> pd.DataFrame:
    logging.info("Stage 5: Excel extraction started")
    outputs, errors = [], []

    for path in find_data_files(data_dir, (".xlsx", ".xlsm", ".xls")):
        try:
            engine = "xlrd" if path.suffix.lower() == ".xls" else "openpyxl"
            book = pd.ExcelFile(path, engine=engine)
            for sheet in book.sheet_names:
                raw = pd.read_excel(
                    book, sheet_name=sheet, header=None, dtype=str
                )
                header_index, score, _ = locate_header_in_dataframe(raw)
                if header_index is None:
                    logging.warning("No header found: %s / %s", path.name, sheet)
                    continue

                headers = (
                    raw.iloc[header_index]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                    .tolist()
                )
                data = raw.iloc[header_index + 1:].copy()
                data.columns = headers
                data = data.dropna(how="all").copy()

                # Excel physical row numbers remain correct after blank-row removal.
                physical_rows = [
                    int(i + 1) for i in data.index
                ]
                mapped = add_source_metadata(
                    data, path, "EXCEL", physical_rows
                )
                outputs.append(mapped)
                logging.info(
                    "Excel extracted: %s / %s (%s rows; header row %s)",
                    path.name, sheet, len(mapped), header_index + 1
                )
        except Exception as exc:
            errors.append(record_file_error("EXCEL_EXTRACT", path, exc))

    result = pd.concat(outputs, ignore_index=True) if outputs else empty_standard_frame()
    save_report(result, "excel_extracted.csv")
    if errors:
        save_report(pd.DataFrame(errors), "excel_extraction_errors.csv")
    return result


# ---------------------------------------------------------------------------
# 8. STAGE 6 – TXT EXTRACTION
# ---------------------------------------------------------------------------

def first_match(patterns: list[str], text: str) -> str:
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE | re.MULTILINE)
        if match:
            return match.group(1).strip()
    return ""


def parse_txt_record(block: str) -> dict:
    row = {}
    row["PolicyNumber"] = first_match([
        r"Policy Ref\s*=\s*([^;|\n]+)",
        r"Policy Number:\s*([^|\n]+)",
        r"POLICY\s*=\s*([^|]+)",
    ], block)

    insured = first_match([
        r"Insured\s*=\s*([^\n]+)",
        r"Insured party:\s*([^\n]+)",
        r"Life assured:\s*([^;\n]+)",
    ], block)
    parts = insured.strip().split(maxsplit=1)
    row["InsuredFirstName"] = parts[0] if parts else ""
    row["InsuredLastName"] = parts[1] if len(parts) > 1 else ""

    patterns = {
        "ProductType": [r"Plan:\s*([^|\n]+)", r"Policy Type:\s*([^|\n]+)", r"TYPE\s*=\s*([^|]+)"],
        "PolicyStatus": [r"Current standing:\s*([^\n]+)", r"Status\s*\[([^\]]+)\]", r"STATUS\s*=\s*([^|\n]+)"],
        "InceptionDate": [r"Commencement:\s*([^\n;]+)", r"Start date:\s*([^;\n]+)"],
        "ReportDate": [r"Reporting date:\s*([^;]+)"],
        "PaymentFrequency": [r"Payment cycle:\s*([^;]+)"],
        "PaymentMethod": [r"Collection:\s*([^\n;]+)"],
        "ClaimReference": [r"Claim ref\s+([^|\n]+)"],
        "ClaimAmount": [r"claim value\s+([^|\n]+)"],
        "ClaimStatus": [r"outcome\s+([^\n|]+)"],
    }
    for column, regexes in patterns.items():
        row[column] = first_match(regexes, block)

    premium_match = re.search(
        r"Premium due:\s*(.*?)\s+([A-Z]{3})\b",
        block, flags=re.IGNORECASE
    )
    row["PremiumAmount"] = premium_match.group(1).strip() if premium_match else ""
    row["Currency"] = premium_match.group(2).upper() if premium_match else ""
    return row


def stage_extract_txt(data_dir: Path) -> pd.DataFrame:
    logging.info("Stage 6: TXT extraction started")
    results, errors = [], []

    for path in find_data_files(data_dir, (".txt",)):
        try:
            text = path.read_text(encoding="utf-8-sig", errors="replace")
            blocks = re.split(r"(?=RECORD\s+\d+)", text, flags=re.IGNORECASE)
            record_number = 0
            for block in blocks:
                if not re.search(r"RECORD\s+\d+", block, flags=re.IGNORECASE):
                    continue
                record_number += 1
                row = parse_txt_record(block)
                row.update({
                    "ClientCode": filename_client_code(path),
                    "ClientName": path.stem.split("_", 1)[1] if "_" in path.stem else "",
                    "SourceFile": path.name,
                    "SourceFormat": "TXT",
                    "SourceRowNumber": record_number,
                    "ExtractionStatus": "EXTRACTED" if row.get("PolicyNumber") else "REVIEW",
                    "ErrorReason": "" if row.get("PolicyNumber") else "Policy number not parsed",
                })
                results.append({col: row.get(col, "") for col in STANDARD_COLUMNS})
            logging.info("TXT identified: %s (%s record blocks)", path.name, record_number)
        except Exception as exc:
            errors.append(record_file_error("TXT_EXTRACT", path, exc))

    result = pd.DataFrame(results, columns=STANDARD_COLUMNS) if results else empty_standard_frame()
    save_report(result, "txt_extracted.csv")
    if errors:
        save_report(pd.DataFrame(errors), "txt_extraction_errors.csv")
    return result


# ---------------------------------------------------------------------------
# 9. STAGE 7 – PDF EXTRACTION
# ---------------------------------------------------------------------------

def clean_cell(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def stage_extract_pdf(data_dir: Path) -> pd.DataFrame:
    logging.info("Stage 7: PDF extraction started")
    results, errors = [], []

    for path in find_data_files(data_dir, (".pdf",)):
        try:
            if pdfplumber is None:
                raise ImportError("Install pdfplumber: pip install pdfplumber")

            extracted_count = 0
            with pdfplumber.open(path) as pdf:
                for page_number, page in enumerate(pdf.pages, start=1):
                    for table in (page.extract_tables() or []):
                        for raw_row in table:
                            cells = [clean_cell(x) for x in raw_row]
                            joined = " ".join(cells).casefold()
                            if not cells or "policy ref" in joined:
                                continue
                            if len(cells) < len(PDF_HEADERS) or not cells[1]:
                                continue

                            record = dict(zip(PDF_HEADERS, cells[:len(PDF_HEADERS)]))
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
                                "SourceFile": path.name,
                                "SourceFormat": "PDF",
                                "SourceRowNumber": extracted_count + 1,
                                "SourcePage": page_number,
                                "ExtractionStatus": "EXTRACTED",
                                "ErrorReason": "",
                            }
                            results.append({col: row.get(col, "") for col in STANDARD_COLUMNS})
                            extracted_count += 1
            logging.info("PDF extracted: %s (%s rows)", path.name, extracted_count)
        except Exception as exc:
            errors.append(record_file_error("PDF_EXTRACT", path, exc))

    result = pd.DataFrame(results, columns=STANDARD_COLUMNS) if results else empty_standard_frame()
    save_report(result, "pdf_extracted.csv")
    if errors:
        save_report(pd.DataFrame(errors), "pdf_extraction_errors.csv")
    return result


# ---------------------------------------------------------------------------
# 10. STAGE 8 – CONSOLIDATION
# ---------------------------------------------------------------------------

def stage_consolidate() -> pd.DataFrame:
    logging.info("Stage 8: consolidation started")
    frames = []

    for name in [
        "csv_extracted.csv", "excel_extracted.csv",
        "txt_extracted.csv", "pdf_extracted.csv"
    ]:
        path = OUTPUT_DIR / name
        if not path.exists():
            logging.warning("Extraction output not found: %s", name)
            continue
        df = read_csv_safely(path, dtype=str).fillna("")
        for col in STANDARD_COLUMNS:
            if col not in df.columns:
                df[col] = ""
        frames.append(df[STANDARD_COLUMNS])
        logging.info("Loaded %s: %s rows", name, len(df))

    combined = pd.concat(frames, ignore_index=True) if frames else empty_standard_frame()
    save_report(combined, "consolidated_client_data.csv")
    logging.info("Consolidated total: %s rows", len(combined))
    return combined


# ---------------------------------------------------------------------------
# 11. STAGE 9 – DATA QUALITY CHECKS
# ---------------------------------------------------------------------------

def stage_quality_checks() -> tuple[pd.DataFrame, pd.DataFrame]:
    logging.info("Stage 9: quality checks started")
    input_path = OUTPUT_DIR / "consolidated_client_data.csv"
    if not input_path.exists():
        raise FileNotFoundError("Run the consolidation stage first.")

    df = read_csv_safely(input_path, dtype=str).fillna("")
    issues = []

    def add_issue(index: int, column: str, value: str, reason: str):
        row = df.iloc[index]
        issues.append({
            "SourceFile": row.get("SourceFile", ""),
            "SourceFormat": row.get("SourceFormat", ""),
            "SourceRowNumber": row.get("SourceRowNumber", ""),
            "PolicyNumber": row.get("PolicyNumber", ""),
            "ColumnName": column,
            "SourceValue": value,
            "Issue": reason,
        })

    for i, row in df.iterrows():
        if not row["PolicyNumber"].strip():
            add_issue(i, "PolicyNumber", row["PolicyNumber"], "Missing policy number")

        status = row["PolicyStatus"].strip().casefold()
        if status and status not in VALID_STATUSES:
            add_issue(i, "PolicyStatus", row["PolicyStatus"], "Unexpected policy status")

        inception = row["InceptionDate"].strip()
        if inception and pd.isna(pd.to_datetime(inception, errors="coerce", dayfirst=True)):
            add_issue(i, "InceptionDate", inception, "Invalid or unrecognised date")

        premium_raw = row["PremiumAmount"].strip()
        currency = row["Currency"].strip()
        premium_clean = premium_raw.replace(",", "")
        if currency:
            premium_clean = re.sub(re.escape(currency), "", premium_clean, flags=re.IGNORECASE).strip()
        if premium_clean and pd.isna(pd.to_numeric(premium_clean, errors="coerce")):
            add_issue(i, "PremiumAmount", premium_raw, "Premium is not numeric")

        # This field may legitimately be absent in policy-only files. It is
        # therefore reported as a review item, not treated as a universal failure.
        if not row["TransactionReference"].strip() and row["SourceFormat"] in {"CSV", "PDF"}:
            add_issue(i, "TransactionReference", "", "Missing transaction reference")

    refs = df["TransactionReference"].astype(str).str.strip()
    duplicate_mask = refs.ne("") & refs.duplicated(keep=False)
    for i in df.index[duplicate_mask]:
        add_issue(i, "TransactionReference", df.loc[i, "TransactionReference"],
                  "Duplicate transaction reference")

    exception_df = pd.DataFrame(issues)
    save_report(exception_df, "exception_report.csv")

    if not exception_df.empty:
        summary = (
            exception_df.groupby("SourceFile", dropna=False)
            .size().rename("IssueCount").reset_index()
        )
    else:
        summary = pd.DataFrame(columns=["SourceFile", "IssueCount"])
    save_report(summary, "quality_summary_by_file.csv")
    logging.info("Quality checks: %s records, %s exceptions", len(df), len(exception_df))
    return exception_df, summary


# ---------------------------------------------------------------------------
# 12. STAGE 10 – SOURCE-TO-EXTRACT RECONCILIATION
# ---------------------------------------------------------------------------

def stage_reconcile(data_dir: Path, expected_records: int) -> pd.DataFrame:
    logging.info("Stage 10: reconciliation started")
    source_counts = {}

    for ext, output_name in INPUT_OUTPUTS.items():
        for path in find_data_files(data_dir, (ext,)):
            source_counts[path.name] = {
                "SourceFile": path.name,
                "Format": ext.lstrip(".").upper(),
                "ExpectedRecords": expected_records,
            }

    extracted_by_file = Counter()
    for output_name in set(INPUT_OUTPUTS.values()):
        output_path = OUTPUT_DIR / output_name
        if not output_path.exists():
            logging.warning("Missing extraction output: %s", output_name)
            continue
        df = read_csv_safely(output_path, dtype=str)
        if "SourceFile" in df.columns:
            extracted_by_file.update(df["SourceFile"].dropna().tolist())

    rows = []
    for file_name, info in source_counts.items():
        actual = int(extracted_by_file.get(file_name, 0))
        expected = info["ExpectedRecords"]
        rows.append({
            **info,
            "ExtractedRecords": actual,
            "Difference": expected - actual,
            "ReconciliationStatus": "MATCH" if expected == actual else "INVESTIGATE",
        })

    report = pd.DataFrame(rows)
    save_report(report, "reconciliation_report.csv")
    return report


# ---------------------------------------------------------------------------
# 13. STAGE 11 – LAYOUT VARIATION REVIEW
# ---------------------------------------------------------------------------

def stage_layout_review(data_dir: Path) -> pd.DataFrame:
    logging.info("Stage 11: layout variation review started")
    findings = []
    csv_files = find_data_files(data_dir, (".csv",))
    baseline, baseline_file = None, ""

    for path in csv_files:
        try:
            cols = list(read_csv_safely(path, nrows=0).columns)
            current = {clean_header(c) for c in cols}
            if baseline is None:
                baseline, baseline_file = current, path.name
                findings.append({
                    "FileName": path.name, "Format": "CSV",
                    "Finding": "BASELINE",
                    "Details": "First CSV used as comparison baseline",
                })
            else:
                missing = sorted(baseline - current)
                additional = sorted(current - baseline)
                findings.append({
                    "FileName": path.name, "Format": "CSV",
                    "Finding": "LAYOUT_MATCH" if not missing and not additional else "LAYOUT_DIFFERENCE",
                    "Details": (
                        f"Baseline file: {baseline_file}; "
                        f"Missing vs baseline: {missing}; Additional: {additional}"
                    ),
                })
        except Exception as exc:
            findings.append({
                "FileName": path.name, "Format": "CSV",
                "Finding": "READ_FAILED", "Details": str(exc),
            })

    excel_report = OUTPUT_DIR / "excel_structure_profile.csv"
    if excel_report.exists():
        excel = read_csv_safely(excel_report, dtype=str).fillna("")
        for _, row in excel.iterrows():
            findings.append({
                "FileName": row.get("FileName", ""),
                "Format": "EXCEL",
                "Finding": row.get("Assessment", "REVIEW"),
                "Details": (
                    f"Sheet={row.get('SheetName', '')}; "
                    f"Header row={row.get('LikelyHeaderRow', '')}; "
                    f"Headers={row.get('DetectedHeaders', '')}"
                ),
            })
    else:
        findings.append({
            "FileName": "", "Format": "EXCEL",
            "Finding": "PROFILE_NOT_FOUND",
            "Details": "Run Excel structure inspection before reviewing Excel layouts.",
        })

    report = pd.DataFrame(findings)
    save_report(report, "layout_variation_review.csv")
    return report


# ---------------------------------------------------------------------------
# 14. STAGE 12 – FILE READABILITY / FAILURE ASSESSMENT
# ---------------------------------------------------------------------------

def test_file_readability(path: Path) -> tuple[str, str]:
    ext = path.suffix.lower()
    if ext == ".csv":
        read_csv_safely(path, nrows=5)
    elif ext in {".xlsx", ".xlsm"}:
        if load_workbook is None:
            raise ImportError("Install openpyxl: pip install openpyxl")
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            _ = wb.sheetnames
        finally:
            wb.close()
    elif ext == ".xls":
        pd.ExcelFile(path, engine="xlrd")
    elif ext == ".txt":
        path.read_text(encoding="utf-8-sig", errors="strict")
    elif ext == ".pdf":
        if pdfplumber is None:
            raise ImportError("Install pdfplumber: pip install pdfplumber")
        with pdfplumber.open(path) as pdf:
            if not pdf.pages:
                raise ValueError("PDF contains no pages")
            _ = pdf.pages[0].extract_text()
    return "READABLE", ""


def stage_file_failures(data_dir: Path) -> pd.DataFrame:
    logging.info("Stage 12: file failure assessment started")
    rows = []
    for path in find_data_files(data_dir):
        try:
            status, error = test_file_readability(path)
        except Exception as exc:
            status, error = "FAILED", f"{type(exc).__name__}: {exc}"
            logging.error("Readability test failed for %s: %s", path.name, error)

        rows.append({
            "FileName": path.name,
            "RelativePath": str(path.relative_to(data_dir)),
            "Format": path.suffix.lower(),
            "FileSizeBytes": path.stat().st_size,
            "ReadStatus": status,
            "ErrorReason": error,
        })
    report = pd.DataFrame(rows)
    save_report(report, "file_failure_assessment.csv")
    return report


# ---------------------------------------------------------------------------
# 15. PIPELINE ORCHESTRATION
# ---------------------------------------------------------------------------

STAGE_NAMES = [
    "inventory", "profile", "excel-inspect", "extract",
    "consolidate", "quality", "reconcile", "layout", "failures"
]


def run_pipeline(data_dir: Path, expected_records: int, selected_stages: list[str]) -> None:
    # Pre-flight validation: stop before creating empty reports if the input
    # folder is missing or contains no supported source files.
    if not data_dir.exists():
        raise FileNotFoundError(
            f"Input data folder not found: {data_dir}\\n"
            "Expected the data folder beside the scripts folder, or pass --data-dir."
        )
    if not data_dir.is_dir():
        raise NotADirectoryError(f"Input path is not a directory: {data_dir}")

    input_files = find_data_files(data_dir)
    if not input_files:
        raise FileNotFoundError(
            f"No supported input files found in: {data_dir}\\n"
            f"Supported extensions: {', '.join(SUPPORTED_EXTENSIONS)}"
        )

    ensure_folders()
    logging.info("Munich Re file assessment pipeline started")
    logging.info("Project folder: %s", PROJECT_DIR)
    logging.info("Input folder: %s", data_dir)
    logging.info("Input files discovered: %s", len(input_files))

    stage_functions = {
        "inventory": lambda: stage_inventory(data_dir),
        "profile": lambda: stage_profile_csv(data_dir),
        "excel-inspect": lambda: stage_inspect_excel(data_dir),
        "extract": lambda: (
            stage_extract_csv(data_dir),
            stage_extract_excel(data_dir),
            stage_extract_txt(data_dir),
            stage_extract_pdf(data_dir),
        ),
        "consolidate": stage_consolidate,
        "quality": stage_quality_checks,
        "reconcile": lambda: stage_reconcile(data_dir, expected_records),
        "layout": lambda: stage_layout_review(data_dir),
        "failures": lambda: stage_file_failures(data_dir),
    }

    for stage in selected_stages:
        logging.info("=" * 65)
        logging.info("Running stage: %s", stage)
        try:
            stage_functions[stage]()
        except Exception:
            logging.exception("Stage '%s' failed. Pipeline will continue.", stage)

    logging.info("=" * 65)
    logging.info("Pipeline completed. Review output/ and logs/.")


def parse_args():
    parser = argparse.ArgumentParser(
        description="Assess and extract Munich Re life-insurance client files."
    )
    parser.add_argument(
        "--data-dir", type=Path, default=DEFAULT_DATA_DIR,
        help="Input data folder (default: ./data)"
    )
    parser.add_argument(
        "--expected-records", type=int, default=1000,
        help="Expected business records per source file for reconciliation."
    )
    parser.add_argument(
        "--stages", nargs="+", choices=STAGE_NAMES, default=STAGE_NAMES,
        help="Stages to run. Default: run all stages in the correct order."
    )
    return parser.parse_args()


def main():
    args = parse_args()
    setup_logging()
    data_dir = args.data_dir.expanduser().resolve()

    if args.expected_records < 0:
        raise ValueError("--expected-records cannot be negative.")

    try:
        run_pipeline(data_dir, args.expected_records, args.stages)
    except Exception as exc:
        logging.exception("Pipeline stopped: %s", exc)
        sys.exit(1)


if __name__ == "__main__":
    main()
