# Reconciliation check

Orders read: 62. Invoices read: 54. Findings: 5.

- amount_mismatch: 1
- cancelled_but_invoiced: 1
- duplicate_invoice: 1
- missing_invoice: 1
- orphan_invoice: 1

Row numbers count rows that have data (header is row 1); empty rows are skipped, so a number can be lower than the Excel row. This lists differences only.
It does not say which side is right. Check each row in the store and the books.
