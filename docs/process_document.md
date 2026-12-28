# Invoice processing process document

## Purpose

This project demonstrates a small invoice-cleaning workflow using a Python companion and a planned Power Automate Desktop (PAD) flow. It complements the internship RBAC Dashboard by illustrating repeatable data processing and local file/UI automation; it does not connect to the dashboard or its database.

## Scope and inputs

Each input CSV uses the columns `Contractor`, `BillNo`, `Amount`, and `Status`. Normal test data consists of five synthetic valid rows split among three files under `input_invoices/`. A separate invalid fixture with an empty `Amount` is stored under `sample-data/invalid/` and must remain outside the normal input folder.

Use fake data only. Do not use real invoices, production records, passwords, or credentials from the RBAC Dashboard or another system. This project is a documentation and local-processing companion, not an integration with the RBAC application.

## Processing rules

For every row, confirm that `Amount` is numeric and trimmed `BillNo` is not blank. Log invalid rows and skip them without stopping later rows. For a valid row, set `Priority` to `High` only if numeric `Amount` is strictly greater than `50000` and trimmed `Status`, compared case-insensitively, is `Pending`. All other valid rows are `Normal`.

Produce the Excel columns in exactly this order: `Contractor`, `BillNo`, `Amount`, `Status`, `Priority`, `ProcessedDate`. Set `ProcessedDate` to the local run date in `YYYY-MM-DD` format.

## Error handling and results

Handle errors at two levels. A row validation error (such as an empty or nonnumeric Amount, or blank BillNo) is logged and skipped while processing continues. A file-level CSV read or processing failure is logged with the filename and available reason; processing then continues to the next file. Keep the error counts and log entries distinguishable by level.

A blank-Amount CSV can still be read normally, so that fixture tests `ValidateRow` and is not, by itself, proof that file-level error handling works. Separately test file recovery with a temporary missing or locked file and verify that the next file is processed.

The Python companion, `python_version/clean_bills.py`, uses pandas and openpyxl, writes `output_summary.xlsx` and `run_log.txt`, and reports summary counts. The PAD flow should be authored and run locally in Power Automate Desktop on Windows, using paths in the local cloned repository. This repository stores documentation and may store an optional sanitized flow export; it does not provide a PAD runtime.

## Development and deployment boundary

Implement the workflow in stages: V1 discovers files, reads CSVs, and displays row counts; V2 validates rows, applies priority, and writes output/logs; V3 adds per-file On Error handling, reusable `ValidateRow` checks, and bad-input tests.

Vercel could host a separate static documentation or project-showcase site if one is built. It cannot run PAD or replace local file access. No web app or Vercel deployment is included or configured in this scope. Commit generated workbooks and logs only when they are confirmed to contain sanitized synthetic examples.
