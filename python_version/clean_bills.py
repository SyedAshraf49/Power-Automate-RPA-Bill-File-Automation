"""Process synthetic invoice CSVs into a validated Excel summary.

Run from the repository root with:
    python python_version/clean_bills.py
"""
from __future__ import annotations

import argparse
import json
import math
from datetime import datetime
from pathlib import Path
from typing import Any, Mapping

import pandas as pd
from openpyxl.utils import get_column_letter

PROJECT_ROOT = Path(__file__).resolve().parents[1]
REQUIRED_INPUT_COLUMNS = ("Contractor", "BillNo", "Amount", "Status")
OUTPUT_COLUMNS = ("Contractor", "BillNo", "Amount", "Status", "Priority", "ProcessedDate")
PRIORITY_THRESHOLD = 50_000


def _is_missing(value: Any) -> bool:
    if value is None:
        return True
    try:
        result = pd.isna(value)
        return bool(result) if not hasattr(result, "__len__") else False
    except (TypeError, ValueError):
        return False


def validate_row(record: Mapping[str, Any], processed_date: str) -> tuple[dict[str, Any] | None, str | None]:
    """Validate the required bill number and numeric amount, then normalize a row."""
    bill_value = record.get("BillNo")
    bill_no = "" if _is_missing(bill_value) else str(bill_value).strip()
    if not bill_no:
        return None, "BillNo is blank"

    amount_value = record.get("Amount")
    if _is_missing(amount_value) or str(amount_value).strip() == "":
        return None, "Amount is blank or not numeric"
    parsed_amount = pd.to_numeric(amount_value, errors="coerce")
    if _is_missing(parsed_amount):
        return None, "Amount is blank or not numeric"
    amount = float(parsed_amount)
    if not math.isfinite(amount):
        return None, "Amount must be a finite number"

    status_value = record.get("Status")
    status = "" if _is_missing(status_value) else str(status_value).strip()
    contractor_value = record.get("Contractor")
    contractor = "" if _is_missing(contractor_value) else str(contractor_value).strip()
    priority = (
        "High"
        if amount > PRIORITY_THRESHOLD and status.casefold() == "pending"
        else "Normal"
    )

    return {
        "Contractor": contractor,
        "BillNo": bill_no,
        "Amount": amount,
        "Status": status,
        "Priority": priority,
        "ProcessedDate": processed_date,
    }, None


def _write_workbook(rows: list[dict[str, Any]], output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    result = pd.DataFrame(rows, columns=OUTPUT_COLUMNS)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        result.to_excel(writer, index=False, sheet_name="Invoices")
        sheet = writer.book["Invoices"]
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for index, column in enumerate(OUTPUT_COLUMNS, start=1):
            values = [str(sheet.cell(row=row, column=index).value or "") for row in range(1, sheet.max_row + 1)]
            sheet.column_dimensions[get_column_letter(index)].width = min(max(max(map(len, values), default=10) + 2, 12), 42)
        for cell in sheet["C"][1:]:
            cell.number_format = "#,##0.00"


def _summary_lines(summary: dict[str, int]) -> list[str]:
    return [
        "",
        "Run summary:",
        f"Files found: {summary['files_found']}",
        f"Files processed: {summary['files_processed']}",
        f"Files failed: {summary['files_failed']}",
        f"Rows read: {summary['rows_read']}",
        f"Rows written: {summary['rows_written']}",
        f"Invalid rows: {summary['invalid_rows']}",
        f"High priority rows: {summary['high_priority_rows']}",
        f"Normal priority rows: {summary['normal_priority_rows']}",
        f"Errors: {summary['errors']}",
    ]


def process_invoices(
    input_dir: Path,
    output_path: Path,
    log_path: Path,
    processed_date: str | None = None,
) -> dict[str, int]:
    """Process every top-level CSV, skipping bad files/rows and continuing the run."""
    started_at = datetime.now().astimezone()
    run_date = processed_date or started_at.date().isoformat()
    input_dir = Path(input_dir)
    output_path = Path(output_path)
    log_path = Path(log_path)
    csv_files = sorted(
        (path for path in input_dir.iterdir() if path.is_file() and path.suffix.lower() == ".csv"),
        key=lambda path: path.name.casefold(),
    ) if input_dir.is_dir() else []

    try:
        input_label = input_dir.resolve().relative_to(PROJECT_ROOT).as_posix()
    except ValueError:
        input_label = input_dir.name or str(input_dir)

    lines = [
        f"Run started: {started_at.isoformat(timespec='seconds')}",
        f"Input folder: {input_label}",
        f"Processed date: {run_date}",
    ]
    summary = {
        "files_found": len(csv_files),
        "files_processed": 0,
        "files_failed": 0,
        "rows_read": 0,
        "rows_written": 0,
        "invalid_rows": 0,
        "high_priority_rows": 0,
        "normal_priority_rows": 0,
        "errors": 0,
    }
    if not csv_files:
        lines.append("No .csv files found in the input folder.")

    output_rows: list[dict[str, Any]] = []
    for csv_path in csv_files:
        try:
            frame = pd.read_csv(
                csv_path,
                encoding="utf-8-sig",
                dtype={"Contractor": "string", "BillNo": "string", "Status": "string"},
                keep_default_na=False,
            )
            missing_columns = [column for column in REQUIRED_INPUT_COLUMNS if column not in frame.columns]
            if missing_columns:
                raise ValueError(f"missing required column(s): {', '.join(missing_columns)}")
        except Exception as exc:  # file-level failure: log it and continue to the next file
            summary["files_failed"] += 1
            summary["errors"] += 1
            lines.append(f"FILE_ERROR file={csv_path.name} reason={type(exc).__name__}: {exc}")
            continue

        summary["files_processed"] += 1
        summary["rows_read"] += len(frame)
        lines.append(f"FILE_OK file={csv_path.name} rows={len(frame)}")
        for csv_row_number, (_, row) in enumerate(frame.iterrows(), start=2):
            try:
                transformed, error = validate_row(row.to_dict(), run_date)
            except Exception as exc:  # row-level guard keeps later rows/files moving
                transformed, error = None, f"unexpected validation error: {type(exc).__name__}: {exc}"
            if error:
                summary["invalid_rows"] += 1
                summary["errors"] += 1
                lines.append(f"ROW_ERROR file={csv_path.name} row={csv_row_number} reason={error}")
                continue
            assert transformed is not None
            output_rows.append(transformed)
            if transformed["Priority"] == "High":
                summary["high_priority_rows"] += 1
            else:
                summary["normal_priority_rows"] += 1

    summary["rows_written"] = len(output_rows)
    try:
        _write_workbook(output_rows, output_path)
    except Exception as exc:
        lines.append(f"OUTPUT_ERROR file={output_path.name} reason={type(exc).__name__}: {exc}")
        lines.extend(_summary_lines(summary))
        log_path.parent.mkdir(parents=True, exist_ok=True)
        log_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
        raise

    lines.extend(_summary_lines(summary))
    log_path.parent.mkdir(parents=True, exist_ok=True)
    log_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return summary


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate invoice CSVs and write an Excel priority summary.")
    parser.add_argument("--input-dir", type=Path, default=PROJECT_ROOT / "input_invoices")
    parser.add_argument("--output", type=Path, default=PROJECT_ROOT / "output_summary.xlsx")
    parser.add_argument("--log", type=Path, default=PROJECT_ROOT / "run_log.txt")
    args = parser.parse_args()

    summary = process_invoices(args.input_dir, args.output, args.log)
    print(json.dumps(summary, indent=2))
    print(f"Excel output: {args.output}")
    print(f"Run log: {args.log}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
