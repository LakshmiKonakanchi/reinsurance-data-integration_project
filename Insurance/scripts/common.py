"""Shared helpers for the Munich Re life-insurance file assessment exercises."""
from pathlib import Path
import logging
import re
import pandas as pd

PROJECT_DIR = Path(__file__).resolve().parents[1]
DEFAULT_DATA_DIR = PROJECT_DIR / "data"
OUTPUT_DIR = PROJECT_DIR / "output"
LOG_DIR = PROJECT_DIR / "logs"

# Common target columns used when combining different client formats.
STANDARD_COLUMNS = [
    "ClientCode", "ClientName", "PolicyNumber", "InsuredFirstName",
    "InsuredLastName", "ProductType", "PolicyStatus", "InceptionDate",
    "ReportDate", "PremiumAmount", "Currency", "PaymentFrequency",
    "PaymentMethod", "BrokerCode", "BranchCode", "ClaimReference",
    "ClaimAmount", "ClaimStatus", "TransactionReference",
    "TransactionDate", "SourceSystem", "SourceFile", "SourceFormat",
    "SourceRowNumber", "SourcePage", "ExtractionStatus", "ErrorReason"
]

# Source column aliases: different clients may use different headings.
ALIASES = {
    "ClientCode": ["ClientCode", "Client Code"],
    "ClientName": ["ClientName", "Client Name", "Insurer", "Company"],
    "PolicyNumber": ["PolicyNumber", "Policy Ref", "Policy Ref.", "Policy Reference",
                     "Policy Number", "POLICY", "Policy"],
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

def setup_logging(script_name: str) -> None:
    """Write informative messages to both the terminal and a log file."""
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        handlers=[
            logging.StreamHandler(),
            logging.FileHandler(LOG_DIR / f"{script_name}.log", encoding="utf-8")
        ],
        force=True,
    )

def ensure_folders() -> None:
    """Create output and log folders if they do not already exist."""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    LOG_DIR.mkdir(parents=True, exist_ok=True)

def find_data_files(data_dir: Path, extensions: tuple[str, ...]) -> list[Path]:
    """Find matching files recursively under the supplied data folder."""
    if not data_dir.exists():
        raise FileNotFoundError(
            f"Data folder not found: {data_dir}\n"
            "Copy your CSV, Excel, TXT and PDF folders into the project's data folder, "
            "or pass --data-dir with the correct folder."
        )
    return sorted(
        p for p in data_dir.rglob("*")
        if p.is_file() and p.suffix.lower() in extensions
    )

def clean_header(value) -> str:
    """Normalise a header enough to compare it with our alias dictionary."""
    return re.sub(r"\s+", " ", str(value).strip()).lower()

def map_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Rename recognised source headings to the common target column names."""
    lookup = {}
    for standard_name, aliases in ALIASES.items():
        for alias in aliases:
            lookup[clean_header(alias)] = standard_name

    rename_map = {}
    for column in df.columns:
        target = lookup.get(clean_header(column))
        if target:
            rename_map[column] = target

    result = df.rename(columns=rename_map).copy()

    # Ensure all common columns exist, even when a client did not provide them.
    for column in STANDARD_COLUMNS:
        if column not in result.columns:
            result[column] = pd.NA

    return result[STANDARD_COLUMNS]

def filename_client_code(path: Path) -> str:
    """The generated training files begin with a client code such as C001_."""
    match = re.match(r"(C\d{3})_", path.name)
    return match.group(1) if match else ""

def save_csv(df: pd.DataFrame, output_name: str) -> Path:
    """Save a UTF-8 CSV and return its exact path."""
    ensure_folders()
    target = OUTPUT_DIR / output_name
    df.to_csv(target, index=False, encoding="utf-8-sig")
    return target
