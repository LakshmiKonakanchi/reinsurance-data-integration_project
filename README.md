# Life Insurance Data Integration, Reconciliation & Analytics Platform

## Project Overview:

This project demonstrates an end-to-end Python-based data integration solution for processing life insurance data received from multiple clients in different file formats.
The objective is to simulate real-world insurance data engineering challenges, including file assessment, data ingestion, extraction, standardisation, data quality validation, reconciliation and exception handling.
The project uses synthetic life insurance datasets for learning and portfolio demonstration purposes.

## Business Problem:

Insurance organisations receive data from multiple clients and external partners in different formats and structures. These files may contain:
  
  - Different column names and data layouts.
  - Missing or invalid values.
  - Inconsistent date and number formats.
  - Duplicate records.
  - Unreadable or corrupted files.
  - Changes in file structures between submissions.

Manually processing these files can be time-consuming and can introduce data quality issues.
This project demonstrates how Python can automate the ingestion and assessment process.

## Project Objectives:

  - Automate the inventory of incoming client files.
  - Profile CSV files and inspect Excel structures.
  - Extract data from CSV, Excel, TXT and PDF files.
  - Standardise different source layouts into a common data structure.
  - Capture source file and extraction metadata.
  - Identify missing, invalid and inconsistent records.
  - Perform source-to-target reconciliation.
  - Generate data quality and exception reports.
  - Maintain traceability through logging and source metadata.

## Technologies Used

| Technology | Purpose |
|---|---|
| Python 3.12 | Data processing and automation |
| Pandas | Data extraction, transformation and profiling |
| OpenPyXL | Excel file inspection |
| PDFPlumber | PDF text and table extraction |
| Regular Expressions | Semi-structured TXT parsing |
| pathlib | File and directory management |
| Logging | Execution logs and error tracking |
| Jupyter Notebook | Development and documentation |
| VS Code | Python development environment |
| GitHub | Source code management and portfolio |

## Data Sources

The project uses synthetic life insurance datasets across four file formats.

| File Format | Number of Files | Processing Approach |
|---|---:|---|
| CSV | 10 | Pandas |
| Excel | 10 | Pandas and OpenPyXL |
| TXT | 10 | Python and Regular Expressions |
| PDF | 10 | PDFPlumber |
| **Total** | **40** | **Python-based ingestion** |

The datasets represent 10 simulated clients, with four files per client.

## Project Pipeline

The pipeline is organised into the following stages:

### Stage 1 – File Inventory
- Identify incoming files.
- Capture file names, extensions and sizes.
- Identify client information.
- Generate a file inventory report.

### Stage 2 – CSV Profiling
- Inspect CSV file structures.
- Identify column names and data types.
- Profile missing values.
- Assess source data quality without modifying original files.

### Stage 3 – Excel Inspection
- Identify workbook sheets.
- Inspect worksheet structures.
- Locate potential header rows.
- Assess variations in Excel layouts.

### Stage 4 – CSV Extraction
- Read CSV files.
- Map source columns to standard columns.
- Extract records into a common structure.
- Capture source metadata.

### Stage 5 – Excel Extraction
- Read Excel worksheets.
- Handle variable header positions.
- Standardise column names.
- Extract records into the common structure.

### Stage 6 – TXT Extraction
- Process semi-structured text files.
- Use regular expressions to identify relevant fields.
- Extract and standardise insurance records.

### Stage 7 – PDF Extraction
- Extract available text and tables from PDF files.
- Identify relevant insurance information.
- Transform extracted data into a standard structure.

### Stage 8 – Data Consolidation
- Combine extracted records from different file formats.
- Align records with the common target schema.
- Maintain source-level traceability.

### Stage 9 – Data Quality Assessment
- Identify missing mandatory values.
- Check invalid data.
- Identify duplicate records.
- Generate data quality exception reports.

### Stage 10 – Data Reconciliation
- Compare source and extracted record counts.
- Identify count differences.
- Generate reconciliation results.
- Support investigation of missing or rejected records.

### Stage 11 – Layout Variation Assessment
- Identify differences in source file structures.
- Review column and header variations.
- Support identification of changes in client submissions.

### Stage 12 – File Readability Assessment
- Identify files that cannot be processed.
- Capture extraction failures.
- Maintain error details for investigation.

## Standardised Data Structure

The extracted data is mapped into a common target structure containing fields such as:

- ClientCode
- ClientName
- PolicyNumber
- InsuredFirstName
- InsuredLastName
- ProductType
- PolicyStatus
- InceptionDate
- ReportDate
- PremiumAmount
- Currency
- PaymentFrequency
- PaymentMethod
- BrokerCode
- BranchCode
- ClaimReference
- ClaimAmount
- ClaimStatus
- TransactionReference
- TransactionDate
- SourceSystem
- SourceFile
- SourceFormat
- SourceRowNumber
- SourcePage
- ExtractionStatus
- ErrorReason

This standardisation makes it easier to consolidate data received from different clients and source systems.

## Expected Outputs

The pipeline generates reports and consolidated datasets, including:

- File inventory report.
- CSV profiling report.
- Excel structure assessment report.
- Extracted CSV records.
- Extracted Excel records.
- Extracted TXT records.
- Extracted PDF records.
- Consolidated insurance dataset.
- Data quality exception report.
- Reconciliation report.
- File readability assessment report.
- Execution logs.

## How to Run the Project

### 1. Clone the repository

```bash
git clone https://github.com/YOUR_USERNAME/life-insurance-data-integration-platform.git
```

### 2. Navigate to the project directory

```bash
cd life-insurance-data-integration-platform
```

### 3. Create a virtual environment

```bash
python3 -m venv ds_env
```

### 4. Activate the environment

```bash
source ds_env/bin/activate
```

### 5. Install dependencies

```bash
pip install -r requirements.txt
```

### 6. Configure the input data directory

Place the synthetic input files in the expected data directory structure.

### 7. Execute the pipeline

Run the Python scripts in the correct stage order, beginning with file inventory and profiling.

Alternatively, open the Jupyter Notebook in VS Code and execute the stages sequentially.

## Key Learning Outcomes

This project demonstrates practical experience in:

- Multi-source data ingestion.
- Python-based ETL development.
- Processing structured and semi-structured data.
- Data profiling and standardisation.
- Metadata management and data lineage.
- Data quality assessment.
- Source-to-target reconciliation.
- Exception handling and logging.
- Automated data processing workflows.

## Future Enhancements

- Implement automated daily and incremental file processing.
- Add configurable client-specific validation rules.
- Introduce automated schema change detection.
- Implement advanced PDF OCR for scanned documents.
- Add automated email notifications for processing failures.
- Integrate with SQL Server or PostgreSQL.
- Develop Power BI dashboards for data quality and reconciliation monitoring.

## Disclaimer

This is an independent learning and portfolio project developed using synthetic life insurance data. It does not contain actual client information or confidential company data and is not an official Munich Re project.

## Author

**Lakshmi**

Data Engineering | ETL Development | Python | Data Quality | Business Intelligence
