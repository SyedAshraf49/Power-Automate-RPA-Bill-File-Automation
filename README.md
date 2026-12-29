# Invoice Processing Automation: Python and Power Automate Desktop

A dual-implementation invoice-processing project that validates synthetic CSV data, assigns invoice priority, and produces an Excel summary and run log. The workflow is implemented in Python for repeatable data processing and in Power Automate Desktop (PAD) for local desktop and file automation.

> “Same business logic built twice — once in Python for data work, once as a Power Automate Desktop RPA flow for UI/file automation without code.”

## About the project

The project processes five synthetic invoice rows across three CSV files. It validates required values, normalizes invoice status, applies a strict priority rule, and records processing results. Invalid rows are skipped and logged; file-level errors are handled separately so processing can continue with the remaining files.

**Priority rule:** An invoice is `High` only when its numeric amount is greater than `50000` and its trimmed status is `Pending`, without regard to case. An amount equal to `50000` is `Normal`. All other valid invoices are `Normal`.

The Excel output uses these columns in order: `Contractor`, `BillNo`, `Amount`, `Status`, `Priority`, and `ProcessedDate`. The sample data is fictional and exists only for demonstration and testing.

## Run evidence

The repository currently contains the two output screenshots below. They show the workbook produced by the PAD flow and the final counts from a successful normal run.

### Excel summary workbook

![Excel workbook showing the five synthetic invoice rows, priority values, and processing date.](power-automate/screenshots/output-summary-workbook.png)

*Caption: PAD-generated `output_summary.xlsx` with the six required columns and five processed sample invoices. The two invoices that meet both priority conditions are marked `High`.*

### Successful run log

![Run log showing three files attempted and succeeded, five rows read and written, and zero errors.](power-automate/screenshots/successful-run-log.png)

*Caption: Normal-run totals in `run_log.txt`: three files attempted and succeeded, five rows read and written, and zero errors.*

## Implementations

### Power Automate Desktop

The PAD flow was built and run locally on Windows. It discovers CSV files, loops through files and rows, calls a `ValidateRow` subflow, assigns priority, appends valid rows to a data table, writes the Excel workbook, and records run totals. Row-validation errors and file-level errors have separate handling paths.

Use the [PAD flow guide](power-automate/flow_steps.md) to review the actions and configure paths for a local clone. The guide is documentation; the executable PAD flow itself runs in Power Automate Desktop and is not included as an exported flow package in this repository.

### Python companion

The Python implementation uses pandas and openpyxl to apply the same validation and priority rules, write `output_summary.xlsx`, create `run_log.txt`, and report summary counts.

From the repository root in Windows PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r python_version/requirements.txt
python python_version/clean_bills.py
```

Run the Python tests with:

```powershell
python -m unittest discover -s python_version/tests
```

## Example normal-run results

The committed sample output contains five valid invoice rows. The normal PAD run shown above processed three files with no errors. The sample priority outcomes are:

| Bill number | Amount | Status | Priority |
|---|---:|---|---|
| `INV-2026-001` | 60,000 | Pending | High |
| `INV-2026-002` | 50,000 | Pending | Normal |
| `INV-2026-003` | 75,000 | Paid | Normal |
| `INV-2026-004` | 50,001 | Pending | High |
| `INV-2026-005` | 32,000 | pending | Normal |

A separate invalid-row fixture is stored in `sample-data/invalid/` so it does not enter the standard run. Test it by copying it temporarily into the input folder, then remove it before a normal run. File-level error handling should be tested separately from row validation.

## Skills demonstrated

Power Automate Desktop (RPA), Python, pandas, openpyxl, CSV processing, Excel output automation, data validation, text normalization, conditional business rules, row- and file-level exception handling, logging, and unit testing.

**Project story:** “I automate with code where APIs exist, and with RPA where the process is file/UI based.”

## Repository structure

```text
.
├── README.md
├── input_invoices/                  # Three synthetic CSVs; five valid rows total
├── sample-data/invalid/              # Empty-Amount row-validation fixture
├── output_summary.xlsx                # Synthetic example output workbook
├── run_log.txt                        # Synthetic normal-run log
├── python_version/
│   ├── clean_bills.py                 # pandas implementation
│   ├── requirements.txt
│   └── tests/                          # Python unit tests
├── power-automate/
│   ├── flow_steps.md                  # PAD build and configuration guide
│   └── screenshots/                   # Genuine output and log evidence
└── docs/
    ├── process_document.md            # Process definition
    └── screening_notes.md             # Interview and screening notes
```

## Data and runtime notes

Use synthetic data only. Do not add real invoices, contractor information, credentials, or production records to the repository. PAD must run on a Windows desktop with access to the local cloned folder. GitHub stores the source, sample files, screenshots, and documentation; it does not run the desktop flow.

Vercel can host a separate static showcase, but it cannot execute PAD or access the desktop's local files. No Vercel deployment is part of this project.
