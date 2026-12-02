# storecheck: reference

Two small command-line checks for online store owners who use Salla and Daftra.
Standard library only (written and tested on Python 3.10; CI runs 3.9 to 3.13). It reads files you export yourself. It never logs in to any store or accounting system, never uploads, never changes anything.

It lists rows to look at. It does not say which side is right. It is not accounting or tax advice, and it does not replace a person who checks the books.

## 1. `recon`: store orders vs accounting invoices

```
python3 storecheck.py recon --orders orders.csv --invoices invoices.csv --map examples/recon_map.json --out out/
```

Writes `out/findings.csv` and `out/summary.md`. Findings:

| finding | meaning |
|---|---|
| missing_invoice | an order (not cancelled) that no invoice refers to |
| orphan_invoice | an invoice that refers to an order not in the orders file |
| duplicate_invoice | more than one invoice for one order |
| amount_mismatch | order total and invoice total differ by more than the tolerance (default 0.01) |
| cancelled_but_invoiced | order status is in `cancelled_statuses` but an invoice exists |
| duplicate_order_id | same order id twice in the orders file |
| missing_reference | an order with no id, or an invoice with no order reference (cannot be matched) |
| unreadable_total | a total that is not a number |

Order references keep their letters: `#100002` matches `100002` and Arabic digits are normalised, but `INV-1001-2002` never matches `2002`, and `AB12` never matches `ZX12`. Different spellings of one key inside one file are flagged `ambiguous_ref`. Totals accept `1,299.00`, `1.299,50`, Arabic digits and currency text.

## 2. `catalog`: supplier sheet to a store import file

```
python3 storecheck.py catalog --supplier supplier.csv --template store_template.csv --map examples/catalog_map.json --out out/
```

Writes `import_ready.csv` (every column of the template, in order), `needs_review.csv` (rows with a reason in `issues`) and `summary.md`. It checks: price is a number (two decimals), SKU repeated, required fields present, image values are web links. Category names are renamed through the map. Rows with a problem are never guessed, they go to `needs_review.csv`.

## Column names: read this first

Public help pages show that column names are not fixed:

- Salla order export: the merchant builds custom export templates, so the headers depend on the template chosen (help.salla.sa, article "Exporting orders", updated 8 April 2026).
- Daftra invoice export: the user picks "Invoice Fields" columns at export time (docs.daftra.com, "Exporting Sales Invoices").
- Salla product import: the merchant downloads a template that must keep every column; the help page names some fields (item type, product name, category, image, product type, price, description, requires shipping, SKU, cost price "and others") but not the full list (help.salla.sa, "Importing data using Excel", updated 14 March 2026).

So every column name here is set in a JSON map file. The files in `examples/` and `sample/` use example names on invented data. Before real use, point the map at the headers in your own files, and use the template you download from the store, not the example one. The tool stops with a clear message if a mapped column is missing.

## Formula-safe output

Any text cell in the output files that starts with `=`, `+`, `-` or `@` (or a tab or carriage return) and is not a plain number gets an apostrophe in front, so a spreadsheet does not run it as a formula. Pass `--raw` to switch this off.

## Size limits

Files are refused with a plain message above: 50 MB on disk, 100 MB after unzipping any part of an .xlsx, 200,000 data rows, 5,000,000 cells, 1,000 columns. A zipped file that expands far more than it should (a "zip bomb") is stopped by counting the real bytes read, and files with an XML DOCTYPE/entity declaration are refused. Files are read as a stream, not loaded whole. Amounts in brackets such as `(500)` and a Unicode minus are read as negative. References such as `1001.0` match `1001`; lettered references match only the same letters (`INV1001.0` matches `inv1001`). A negative product price goes to `needs_review.csv`. Untrusted values (cell text, column names, file names) are cut to 200 characters in error messages and finding details. The limits are constants at the top of the reading section in `storecheck.py`.

## Inputs

`.csv` (UTF-8, UTF-16 with a BOM, or Windows-1256 Arabic; comma, semicolon or tab; the store template header is read the same way) and `.xlsx` (first tab in workbook order). Output paths that are an input file, a hard link to one, or any symlink are refused.

## Tests

```
python3 -W error -m unittest discover -s tests
```

54 tests: each planted problem is found once, Arabic digits, cancelled orders, xlsx input, missing columns, Windows-1256 and UTF-16 files, formula-safe output, size caps, damaged xlsx, bad map files.

## Limits

- Not tested on real Salla or Daftra exports (none were used, by design).
- No VAT logic: it compares the two totals you map, nothing else.
- Salla's import limits (3,500 rows per file, one import per 24 hours, per a third-party guide, wasfi.app) are not enforced.
- Product options (colour, size) are not handled, only simple products.
