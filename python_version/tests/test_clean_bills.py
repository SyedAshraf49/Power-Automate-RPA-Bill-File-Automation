import sys
import tempfile
import unittest
from pathlib import Path

import pandas as pd

SCRIPT_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SCRIPT_DIR))
from clean_bills import OUTPUT_COLUMNS, process_invoices, validate_row  # noqa: E402


class ValidateRowTests(unittest.TestCase):
    def test_high_requires_amount_above_threshold_and_pending_status(self):
        row, error = validate_row(
            {"Contractor": "Example Services", "BillNo": "INV-1", "Amount": "50001", "Status": " pending "},
            "2026-12-28",
        )
        self.assertIsNone(error)
        self.assertEqual(row["Priority"], "High")
        self.assertEqual(row["ProcessedDate"], "2026-12-28")
        self.assertEqual(row["Amount"], 50001.0)

    def test_exact_threshold_is_normal(self):
        row, error = validate_row(
            {"Contractor": "Example Services", "BillNo": "INV-2", "Amount": "50000", "Status": "Pending"},
            "2026-12-28",
        )
        self.assertIsNone(error)
        self.assertEqual(row["Priority"], "Normal")

    def test_non_pending_status_is_normal(self):
        row, error = validate_row(
            {"Contractor": "Example Services", "BillNo": "INV-3", "Amount": "90000", "Status": "Paid"},
            "2026-12-28",
        )
        self.assertIsNone(error)
        self.assertEqual(row["Priority"], "Normal")

    def test_blank_amount_is_rejected(self):
        row, error = validate_row(
            {"Contractor": "Example Services", "BillNo": "INV-4", "Amount": "", "Status": "Pending"},
            "2026-12-28",
        )
        self.assertIsNone(row)
        self.assertEqual(error, "Amount is blank or not numeric")

    def test_non_numeric_amount_is_rejected(self):
        row, error = validate_row(
            {"Contractor": "Example Services", "BillNo": "INV-5", "Amount": "fifty thousand", "Status": "Pending"},
            "2026-12-28",
        )
        self.assertIsNone(row)
        self.assertEqual(error, "Amount is blank or not numeric")

    def test_blank_bill_number_is_rejected(self):
        row, error = validate_row(
            {"Contractor": "Example Services", "BillNo": "  ", "Amount": "60000", "Status": "Pending"},
            "2026-12-28",
        )
        self.assertIsNone(row)
        self.assertEqual(error, "BillNo is blank")


class FileProcessingTests(unittest.TestCase):
    def test_file_schema_error_is_logged_and_later_file_is_processed(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            inputs = root / "input"
            inputs.mkdir()
            (inputs / "a_bad_schema.csv").write_text("Contractor,BillNo,Status\nBad,INV-X,Pending\n", encoding="utf-8")
            (inputs / "b_valid.csv").write_text(
                "Contractor,BillNo,Amount,Status\nGood Services,INV-OK,60001,Pending\n",
                encoding="utf-8",
            )
            output = root / "output_summary.xlsx"
            log = root / "run_log.txt"
            summary = process_invoices(inputs, output, log, processed_date="2026-12-28")

            self.assertEqual(summary["files_found"], 2)
            self.assertEqual(summary["files_processed"], 1)
            self.assertEqual(summary["files_failed"], 1)
            self.assertEqual(summary["rows_written"], 1)
            self.assertEqual(summary["errors"], 1)
            self.assertTrue(output.exists())
            self.assertIn("FILE_ERROR file=a_bad_schema.csv", log.read_text(encoding="utf-8"))
            workbook = pd.read_excel(output, sheet_name="Invoices")
            self.assertEqual(list(workbook.columns), list(OUTPUT_COLUMNS))
            self.assertEqual(workbook.loc[0, "Priority"], "High")

    def test_invalid_rows_are_skipped_and_logged(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            inputs = root / "input"
            inputs.mkdir()
            (inputs / "mixed.csv").write_text(
                "Contractor,BillNo,Amount,Status\n"
                "Good Services,INV-1,60000,Pending\n"
                "Empty Amount,INV-2,,Pending\n"
                "Blank Bill Number,,70000,Pending\n",
                encoding="utf-8",
            )
            output = root / "output_summary.xlsx"
            log = root / "run_log.txt"
            summary = process_invoices(inputs, output, log, processed_date="2026-12-28")

            self.assertEqual(summary["rows_read"], 3)
            self.assertEqual(summary["rows_written"], 1)
            self.assertEqual(summary["invalid_rows"], 2)
            self.assertEqual(summary["errors"], 2)
            contents = log.read_text(encoding="utf-8")
            self.assertIn("ROW_ERROR file=mixed.csv", contents)
            workbook = pd.read_excel(output, sheet_name="Invoices")
            self.assertEqual(len(workbook), 1)
            self.assertEqual(list(workbook.columns), list(OUTPUT_COLUMNS))


if __name__ == "__main__":
    unittest.main()
