# Power Automate Desktop flow: build and test guide

This document records how to build and configure the completed local PAD flow. The automation was authored and run in Power Automate Desktop on Windows. GitHub stores this guide and output evidence; the executable flow has not been exported into the repository, and GitHub does not execute PAD.

## Inputs, outputs, and business rules

Read CSV files from the cloned repository's local `input_invoices/` folder. Expected columns are `Contractor`, `BillNo`, `Amount`, and `Status`. There are five synthetic valid rows across three CSV files. The deliberately invalid empty-Amount CSV is under `sample-data/invalid/`; keep it outside the normal input folder.

- A row is valid when `Amount` can be parsed as a number and trimmed `BillNo` is not blank.
- Log and skip an invalid row, then continue with the remaining rows and files.
- `Priority` is `High` only when numeric `Amount > 50000` (strictly greater) **and** trimmed, case-insensitive `Status` equals `Pending`. All other valid rows are `Normal`.
- Output columns, in order: `Contractor`, `BillNo`, `Amount`, `Status`, `Priority`, `ProcessedDate`.
- `ProcessedDate` is the local run date formatted `YYYY-MM-DD`.
- At file level, a CSV read failure must be logged with the filename and reason, then processing must continue with the next file.

## Typed variables

Use consistent variable names and types in the PAD Variables pane. Initialize values before the file loop. PAD may infer or display types slightly differently by action; keep the intended types below.

| Variable | PAD type | Purpose |
|---|---|---|
| `InputFolder` | Text | Local path to `input_invoices/` |
| `OutputFile` | Text | Local path for `output_summary.xlsx` |
| `LogFile` | Text | Local path for `run_log.txt` |
| `CurrentFile` | Text | File currently being processed |
| `CurrentStatus` | Text | Current row's status |
| `ErrorMessage` | Text | Error details for a failed file or invalid row |
| `Threshold` | Number | Set to `50000` |
| `Amount` | Number | Parsed row amount |
| `FilesAttempted` | Number | Files started |
| `FilesSucceeded` | Number | Files read and processed successfully |
| `RowsRead` | Number | Rows read from successfully read files |
| `RowsWritten` | Number | Valid rows included in output |
| `ErrorCount` | Number | Invalid rows and file-level failures logged |
| `IsValid` | Boolean | `ValidateRow` result |
| `IsPriority` | Boolean | Result of both priority conditions |
| `CsvFiles` | List | CSV paths returned from the input folder |
| `CurrentRows` | DataTable | Rows in the current CSV |
| `OutputRows` | DataTable | Valid rows and output columns |

Create `OutputRows` with the six output columns in the specified order. Use a local date value formatted as `yyyy-MM-dd` for each row's `ProcessedDate`.

## Build milestones

### V1 — Read and inspect

1. Set `InputFolder` to the cloned repository's local `input_invoices/` path.
2. Use **Get files in folder** to populate `CsvFiles` with CSV files only.
3. Add a **For each** over `CsvFiles`; assign the current item to `CurrentFile`.
4. Use **Read from CSV file** to populate `CurrentRows`, with the first row treated as column names.
5. Display the current filename and row count. Check that all three normal synthetic input files are found and their five rows are accounted for.

V1 is an inspection milestone only; it does not yet validate, classify, or write the final output.

### V2 — Validate, classify, and write

1. Create an empty `OutputRows` DataTable with columns exactly `Contractor`, `BillNo`, `Amount`, `Status`, `Priority`, `ProcessedDate`.
2. For each row in each successfully read `CurrentRows`, call a `ValidateRow` subflow (or equivalent reusable block). It returns `IsValid` and an explanatory `ErrorMessage`.
3. If invalid, increment `ErrorCount`, append the filename/row context and reason to the run log, and continue to the next row.
4. If valid, parse `Amount` as a Number and trim `Status`. Set `IsPriority` only if `Amount > Threshold` and the normalized status equals `Pending` without regard to case. Assign `High` when true; otherwise assign `Normal`.
5. Append the contractor, bill number, numeric amount, original status, priority, and local `YYYY-MM-DD` date to `OutputRows`. Increment `RowsWritten`.
6. Write the output DataTable to the local `OutputFile` as an Excel workbook, preserving the required column order. Write the run log to `LogFile` and report file, row, written-row, and error counts.

Avoid treating a failed numeric conversion as zero. Validate conversion before applying the priority rule.

### V3 — Recover from file errors and test bad inputs

Wrap the read/process work for each `CurrentFile` in a **per-file On Error** block. Increment `FilesAttempted` when starting a file. On a read or file-processing failure, capture the filename and available error details in `ErrorMessage`, increment `ErrorCount`, write the failure to the log, and continue to the next file. Increment `FilesSucceeded` only after that file has been read and processed successfully. A row validation failure is not a file failure; it should not stop the file loop.

`ValidateRow` should check that `Amount` is present and numeric and `BillNo` is not blank after trimming. If either check fails, return `IsValid = False` with a useful reason. Keep invalid-row logging distinct from file-read error logging.

## Test checklist

- Run V1 against the three synthetic CSVs and confirm the five normal-input rows are read.
- Check amounts below, equal to, and above `50000`; equality is **not** high priority.
- Check `Pending`, whitespace-padded `Pending`, and mixed-case variants. Only `Pending` with `Amount > 50000` is `High`.
- Check other statuses and amounts at or below the threshold produce `Normal`.
- Put `sample-data/invalid/` outside `InputFolder`; copy its empty-Amount fixture into a temporary test input only when testing `ValidateRow`. Confirm it is logged and skipped while later rows continue.
- The empty-Amount fixture tests **row validation**, not necessarily the file-level On Error block, because a CSV with a blank field can still be read successfully.
- Test file-level recovery separately from row validation. The completed flow test uses a temporary filename condition to raise a custom error inside the per-file error block; confirm the failed filename is logged and the outer loop continues. Remove the temporary test file afterward.
- Verify output column order, local `YYYY-MM-DD` date, counts, and that no real or sensitive data appears in output or logs.

## Screenshots

The current captures show the Excel output and a successful-run log. See [`screenshots/README.md`](screenshots/README.md). Add flow designer, Variables pane, and error-block captures when available; use genuine screenshots with synthetic data only.
