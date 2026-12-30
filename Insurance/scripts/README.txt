LIFE INSURANCE CLIENT DATA — PYTHON PRACTICE PACK
==================================================

Purpose
-------
A synthetic, multi-client practice pack for receiving, inspecting, profiling and extracting
life-insurance data using Python in VS Code. No database or SQL is required.

Contents
--------
- CSV/: 10 client files
- Excel/: 10 client workbooks (.xlsx)
- TXT/: 10 semi-structured client extracts
- PDF/: 10 statement-style PDFs
- Each file contains 1,000 business records (minimum requirement met).
- Total: 40 files and 40,000 source records.

Business themes
---------------
Policy registers, premium receipts, claims registers, policy movements, monthly accounts,
in-force policies, premium arrears, claims payments, broker portfolios and policy exceptions.

Important
---------
All people, policy numbers, client names and transactions are fictional and generated for
training. Do not use this data for real insurance decisions.

Realistic challenges deliberately included
-------------------------------------------
- Variable Excel worksheet names and header row positions (rows 5–11).
- Introductory notes and title rows before Excel headers.
- TXT records with changing field order and labels.
- PDF statement tables that require text/table extraction and page-level checks.
- Missing values, mixed date formats, currency symbols, commas, leading/trailing spaces,
  inconsistent status spelling, and occasional missing references.
- Some fields are blank because they do not apply to every policy (for example claim fields).
- Values may be valid in one client's country/currency and not another.

Suggested Python libraries
--------------------------
pathlib, os, csv, pandas, openpyxl, pdfplumber (or pypdf for text extraction),
re, datetime, decimal, logging, json, collections.

Suggested practice order
------------------------
1. Inventory: list every file, extension, size, modified date.
2. Excel assessment: identify workbook sheet names, dimensions, header row and columns.
3. CSV assessment: inspect encoding, delimiter, headers, row counts and nulls.
4. TXT assessment: inspect record boundaries and build a parser for each client layout.
5. PDF assessment: extract text/tables and compare extracted row counts to 1,000.
6. Standardise extracted results into a common CSV structure.
7. Create an exception report; do not silently delete invalid records.
8. Reconcile: source records = extracted valid records + rejected/unparsed records.

Suggested output columns for your own consolidated CSV
------------------------------------------------------
ClientCode, ClientName, PolicyNumber, InsuredFirstName, InsuredLastName, ProductType,
PolicyStatus, InceptionDate, ReportDate, PremiumAmount, Currency, PaymentFrequency,
PaymentMethod, BrokerCode, BranchCode, ClaimReference, ClaimAmount, ClaimStatus,
TransactionReference, TransactionDate, SourceSystem, SourceFile, SourceFormat,
SourceRowNumber, ExtractionStatus, ErrorReason.

Note: PDF table extraction can be imperfect because PDF is a presentation format. Always
retain source file/page references and validate extracted values against the source.
