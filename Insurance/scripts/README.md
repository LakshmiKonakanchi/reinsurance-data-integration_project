# Munich Re — Life Insurance Python Practice Roadmap

## Goal
Practise client-file receiving, assessment, extraction, standardisation, data-quality
validation, reconciliation, troubleshooting and handover using Python in VS Code.

This pack is designed for the synthetic dataset discussed in the Munich Re practice
project. It does not use SQL, a database, SSIS or cloud services.

## 1. Folder setup

Create this structure:

munich_re_python_roadmap/
    data/
        CSV/
        Excel/
        TXT/
        PDF/
    scripts/
        common.py
        01_inventory.py
        ...
    output/
    logs/
    requirements.txt

Copy the four dataset folders (CSV, Excel, TXT, PDF) into `data/`.
Do not edit the original files.

## 2. Create a virtual environment and install packages

Windows PowerShell:
    py -m venv .venv
    .\.venv\Scripts\Activate.ps1
    python -m pip install --upgrade pip
    pip install -r requirements.txt

Linux / macOS:
    python3 -m venv .venv
    source .venv/bin/activate
    python -m pip install --upgrade pip
    pip install -r requirements.txt

## 3. Run the stages in order

Run commands from the project root folder:

    python scripts/01_inventory.py --data-dir data
    python scripts/02_profile_csv.py --data-dir data
    python scripts/03_inspect_excel.py --data-dir data
    python scripts/04_extract_csv.py --data-dir data
    python scripts/05_extract_excel.py --data-dir data
    python scripts/06_extract_txt.py --data-dir data
    python scripts/07_extract_pdf.py --data-dir data
    python scripts/08_consolidate.py
    python scripts/09_quality_checks.py
    python scripts/10_reconcile.py --data-dir data
    python scripts/11_layout_variation_review.py --data-dir data
    python scripts/12_file_failure_assessment.py --data-dir data
    python scripts/13_safe_rerun.py --stage csv --data-dir data
    python scripts/14_handover_summary.py

Each script can be run independently, but stages 8–10 depend on outputs from earlier stages.

## 4. Roadmap

Day 1: File inventory — identify all received files and metadata.
Day 2: CSV assessment — inspect rows, columns, nulls, duplicates and sample values.
Day 3: Excel assessment — inspect worksheets and find variable header rows.
Day 4: CSV extraction — map CSV source fields into a common structure.
Day 5: Excel extraction — extract workbooks with different worksheet/header layouts.
Day 6: TXT extraction — parse semi-structured records using regular expressions.
Day 7: PDF extraction — extract statement tables and retain page references.
Day 8: Consolidation — combine the four format-specific outputs.
Day 9: Data quality — create exception reports without deleting bad records.
Day 10: Reconciliation — compare expected and extracted counts per file.
Day 11: Layout variation — handle changed client headers and missing/extra columns.
Day 12: Failure handling — unreadable files, encoding errors and extraction failures.
Day 13: Reruns — rerun a corrected file safely and avoid duplicate output rows.
Day 14: Documentation and handover — record layouts, rules, exceptions and evidence.

Scripts 11–14 support the final four practice days: layout review, file-read failure
assessment, safe format-level reruns and handover summary generation.

## 5. Expected output files

- file_inventory.csv
- csv_profile.csv
- csv_column_profile.csv
- excel_structure_profile.csv
- csv_extracted.csv
- excel_extracted.csv
- txt_extracted.csv
- pdf_extracted.csv
- consolidated_client_data.csv
- exception_report.csv
- quality_summary_by_file.csv
- reconciliation_report.csv

Logs are written under `logs/`.

## 6. Important business rules

- Never modify or overwrite original client files.
- Do not silently drop invalid records.
- Keep source filename, source row and PDF page where available.
- A policy may legitimately appear in multiple reporting periods. Do not use PolicyNumber
  alone as a universal duplicate key.
- A blank claim field may be legitimate when a policy has no claim.
- Reconcile record counts and financial totals only when the source and target scope,
  currency and reporting period are comparable.
- These scripts are learning examples. Inspect outputs and validate against source files
  before treating an extraction as correct.

## 7. Important limitation

The TXT and PDF parsers are written for the layouts in this synthetic practice pack.
Real client files can have different labels, layouts, scanned pages or table structures.
A senior engineer first profiles a new layout, documents the rules, tests on sample
records and only then processes the full file.
