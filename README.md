# Invoice Processing: Python + Power Automate Desktop

A small invoice-processing companion to the [RBAC Dashboard internship project](https://github.com/SyedAshraf49/RBAC-Dashboard). It demonstrates the same data-cleaning rules in Python and in a planned Power Automate Desktop (PAD) flow: Python for repeatable data work, PAD for local file/UI automation.

> “Same business logic built twice — once in Python for data work, once as a Power Automate Desktop RPA flow for UI/file automation without code.”

## Scope and data safety

The input CSV schema is `Contractor,BillNo,Amount,Status`. The workflow validates each row, assigns priority, and writes a summary workbook and run log. Use **synthetic, fake data only**. Do not reuse credentials, contractor details, invoices, or other production data from the RBAC Dashboard or any workplace system. The RBAC project's README notes security concerns including plaintext passwords, seeded default accounts, a fallback Flask secret, and permissive CORS; this companion must not copy its credentials or sensitive data.

**Priority rule:** set `High` only when `Amount` is numeric and strictly greater than `50000`, and the trimmed, case-insensitive `Status` is `Pending`. Otherwise set `Normal`. `BillNo` must not be blank and `Amount` must be numeric. Log and skip invalid rows; continue processing. A blank Amount is invalid, not a zero-value invoice.

The Excel output columns, in this exact order, are `Contractor`, `BillNo`, `Amount`, `Status`, `Priority`, `ProcessedDate`. `ProcessedDate` is the local run date formatted `YYYY-MM-DD`.

## Repository layout

```text
.
├── README.md
├── input_invoices/                  # Synthetic valid CSV inputs (five rows across three files)
├── sample-data/
│   └── invalid/                     # Invalid empty-Amount test CSV; outside normal input
├── output_summary.xlsx              # Sanitized/synthetic sample output, when generated
├── run_log.txt                      # Sample run log, when generated
├── python_version/
│   ├── clean_bills.py               # Python companion (pandas + openpyxl)
│   ├── requirements.txt
│   └── tests/                       # Unit tests for business rules and edge cases
├── power-automate/
│   ├── flow_steps.md                # Build guide; does not itself contain an executable flow
│   └── screenshots/
│       └── README.md                # Screenshot checklist and placeholders guidance
└── docs/
    ├── process_document.md
    └── screening_notes.md
```

Generated outputs should be committed only if they contain sanitized, synthetic example data. Do not commit real invoices, secrets, credentials, or personal information.

## Run the Python companion

From the repository root in Windows PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r python_version/requirements.txt
python python_version/clean_bills.py
```

Run the tests with:

```powershell
python -m unittest discover -s python_version/tests
```

The Python script uses `pandas` and `openpyxl`, writes `output_summary.xlsx` and `run_log.txt`, and reports summary counts. Exact output behavior is defined by the implementation and its tests.

## Power Automate Desktop status and use

PAD is authored and run in Power Automate Desktop on a Windows desktop. GitHub holds supporting documentation and may hold an optional sanitized flow export; it does not host or execute the PAD runtime. **This repository does not yet include an implemented PAD flow.** Follow [`power-automate/flow_steps.md`](power-automate/flow_steps.md) to build and test one.

Configure the flow to use the local paths in the cloned repository for `input_invoices/`, output, and logs. Do not assume a cloud-hosted repository path grants local file access. Keep outputs local while developing; commit them only after confirming they are synthetic and sanitized.

Suggested build milestones:

1. **V1 — Read and inspect:** Get files → For each file → Read CSV → display row count.
2. **V2 — Process:** validate rows, apply priority rule, produce the ordered output and log.
3. **V3 — Harden:** add per-file On Error handling, a `ValidateRow` subflow, and bad-input tests.

Capture screenshots of the flow designer, variables pane, error block, and successful run after implementing the flow. The screenshot checklist explains how to add genuine screenshots without implying they already exist.

## Vercel note

Vercel could host a **separate static documentation or project-showcase site** if one is built. It cannot execute a PAD flow or replace the Windows flow's access to local files. No web app or Vercel deployment is part of the current scope, and deployment is not configured here.
