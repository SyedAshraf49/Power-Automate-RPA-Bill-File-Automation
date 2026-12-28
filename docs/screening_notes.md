# Screening notes

## One-line introduction

**“I automate with code where APIs exist, and with RPA where the process is file/UI based.”**

## Project story

This repository is a small invoice-processing companion to my internship RBAC Dashboard. The dashboard is a Flask/PostgreSQL project with contractor records, bill tracking, and EPBG. This companion uses synthetic CSVs to demonstrate data cleaning in a Python script and a planned Power Automate Desktop flow. It does not connect to the dashboard, reuse its accounts, or process production invoices.

The same rules are implemented in two ways: Python with pandas/openpyxl for data work, and PAD for a local desktop file/UI workflow. The input schema is `Contractor,BillNo,Amount,Status`. Rows require a numeric Amount and nonblank BillNo. Priority is `High` only when Amount is strictly above `50000` and trimmed Status is `Pending`, case-insensitively; otherwise it is `Normal`. The output has a fixed six-column order and a local `YYYY-MM-DD` processing date.

## What the project demonstrates

- Translating a clear business rule into deterministic data validation and classification.
- Separating row-level validation errors from file-level read failures so each can be handled appropriately.
- Continuing after invalid rows and failed files while recording useful log context and summary counts.
- Testing boundary cases, especially Amount equal to `50000`, status whitespace/case, empty Amount, and file-read recovery.
- Selecting automation based on the process: code for data transformation, PAD for Windows desktop file/UI automation.

## Be precise about implementation status

The Python companion is `python_version/clean_bills.py`; it uses pandas and openpyxl and produces `output_summary.xlsx`, `run_log.txt`, and summary counts. The PAD materials in this repository are currently build documentation, not evidence that a flow already exists. PAD flows are authored and run in Power Automate Desktop on Windows; GitHub is for supporting documentation and an optional sanitized export, not the PAD runtime.

A Vercel-hosted static showcase could be a separate project, but Vercel does not execute PAD or provide access to the local files used by the flow. This scope does not include a web app or configured deployment.

## Data and security boundaries

Use fake data only and never reuse credentials or production data. The RBAC Dashboard README flags plaintext passwords, seeded default accounts, a fallback Flask secret, and permissive CORS; those are project security concerns, not patterns to carry into this workflow. Commit generated workbook/log examples only after confirming they contain synthetic, sanitized data.

## Suggested demo sequence

1. Explain the two implementations and the selection principle in the opening line.
2. Show the Python run and tests, including the strict threshold and invalid-row behavior.
3. If and when the PAD flow is implemented, show its variables, per-file error block, and a successful synthetic-data run.
4. Explain that the empty-Amount fixture tests row validation; use a separate temporary missing/locked-file case to demonstrate file-level recovery.
