
"""
STAGE 1: Inventory all incoming client files.

Business purpose:
Identify the files received from insurance clients before
opening, extracting or modifying their contents.

Output:
    output/file_inventory.csv
    logs/01_inventory.log
"""

import argparse
import logging
from pathlib import Path

import pandas as pd

from common import (
    setup_logging,
    ensure_folders,
    OUTPUT_DIR,
    find_data_files
)


def main():

    # --------------------------------------------------
    # STEP 1: Read the incoming data folder argument
    # --------------------------------------------------

    parser = argparse.ArgumentParser()

    parser.add_argument(
        "--data-dir",
        default="data",
        help="Folder containing client files"
    )

    args = parser.parse_args()

    # --------------------------------------------------
    # STEP 2: Configure folders and logging
    # --------------------------------------------------

    setup_logging("01_inventory")
    ensure_folders()

    logging.info("Client file inventory started.")

    data_dir = Path(args.data_dir).resolve()

    # --------------------------------------------------
    # STEP 3: Search for incoming client files
    # --------------------------------------------------

    rows = []

    supported_formats = (
        ".csv",
        ".xlsx",
        ".xls",
        ".txt",
        ".pdf"
    )

    for file_path in find_data_files(
        data_dir,
        supported_formats
    ):

        rows.append({

            "FileName": file_path.name,

            "RelativePath": str(
                file_path.relative_to(data_dir)
            ),

            "Extension": file_path.suffix.lower(),

            "SizeKB": round(
                file_path.stat().st_size / 1024, 2
            ),

            "ModifiedDate": pd.Timestamp(
                file_path.stat().st_mtime,
                unit="s"
            ).isoformat(),

            "ClientCode": (
                file_path.name.split("_")[0]
                if file_path.name.startswith("C")
                else ""
            )
        })

    # --------------------------------------------------
    # STEP 4: Convert collected information into DataFrame
    # --------------------------------------------------

    report = pd.DataFrame(rows)

    # --------------------------------------------------
    # STEP 5: Save inventory report
    # --------------------------------------------------

    target = OUTPUT_DIR / "file_inventory.csv"

    report.to_csv(
        target,
        index=False,
        encoding="utf-8-sig"
    )

    # --------------------------------------------------
    # STEP 6: Write processing information to log
    # --------------------------------------------------

    logging.info(
        "Total files inventoried: %s",
        len(report)
    )

    logging.info(
        "Inventory report saved: %s",
        target
    )

    logging.info("Client file inventory completed successfully.")

    print(f"Files inventoried: {len(report)}")
    print(f"Report saved: {target}")


# ------------------------------------------------------
# STEP 7: Execute the main function
# ------------------------------------------------------

if __name__ == "__main__":
    main()
