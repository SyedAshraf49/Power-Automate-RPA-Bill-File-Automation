# Invalid invoice fixtures

These CSV files are deliberately excluded from `input_invoices/`. Copy `bill_bad_validation.csv` into the PAD input folder only for a validation test, then move it back before the normal run.

The file has an empty Amount and a blank BillNo. `ValidateRow` should log both rows as invalid, skip them in the workbook, and continue processing valid rows. This tests row validation. It does not necessarily cause the CSV reader to fail; test the per-file On Error block separately by temporarily making a listed file unavailable during a test run, then confirm the next file is still processed.
