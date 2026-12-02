# storecheck

Find the differences between your online store and your books, and clean a supplier's price list into a file your store can import. Free, no install beyond Python, and it never touches your store or your accounts. You give it files you exported yourself.

## Who it is for

A small online shop (for example on Salla, with invoices in Daftra) that has the same two chores:

1. **"Do my orders and my invoices match?"** Every month someone compares the store's order export with the accounting invoice export by hand. `storecheck recon` does it in seconds and gives a list of rows to check: orders with no invoice, invoices with no order, two invoices for one order, totals that differ, cancelled orders that still have an invoice.
2. **"The supplier sent a messy Excel."** Prices like `1,299.00` or Arabic digits, repeated codes, missing names, broken image links. `storecheck catalog` puts the good rows in your store's import template and lists the rest, with the reason, for you to decide.

It does not decide what is right and it is not accounting or tax advice. It shows you where to look.

## Try it in one minute

You need Python 3.9 or newer. In this folder:

```
python3 storecheck.py recon --orders sample/orders.csv --invoices sample/invoices.csv --map examples/recon_map.json --out out_recon
python3 storecheck.py catalog --supplier sample/supplier.csv --template sample/salla_template_example.csv --map examples/catalog_map.json --out out_catalog
```

The sample files are invented. Compare your result with the finished output in `examples/output/`.

## What you get (from the invented sample)

`recon` found 62 orders and 54 invoices and listed 5 rows:

| finding | order | invoice | detail |
|---|---|---|---|
| amount_mismatch | 100007 | INV-1007 | order 822.83 vs invoice 847.83, difference 25.00 |
| missing_invoice | 100061 | | no invoice refers to this order |
| orphan_invoice | | INV-9002 | invoice refers to order "#199999" which is not in the orders file |
| duplicate_invoice | one order | two invoices | 2 invoices for one order |
| cancelled_but_invoiced | a cancelled order | INV-9003 | order status "ملغي" but an invoice exists |

`catalog` read 6 supplier rows: 2 ready for import, 4 need a decision (price "ask", image that is not a link, repeated code, missing name), each with its reason in `needs_review.csv`.

## Use it on your own files

1. Export orders from the store and invoices from the accounting system (CSV or Excel).
2. Copy `examples/recon_map.json` and change the column names to the headers in your files. Column names differ from shop to shop because both systems let you choose them, so this step is required.
3. Run the command above with your files. Read `findings.csv` and `summary.md`.
4. For products: download the import template from your store, point `catalog_map.json` at its headers and your supplier's headers, and check `import_ready.csv` against the template before you upload anything yourself.

Nothing is uploaded or changed by the tool. Output files open safely in Excel (cells that look like formulas get an apostrophe in front).

## Be careful with

- When a reference lands on one key from different spellings (for example INV-001-002 and INV-1-2 in the same file), or an order has several invoices, the row is flagged and its amounts are NOT compared against a guessed invoice. A blank total is unknown, never 0. A formula with no saved result (file never calculated in Excel) gives a warning in the summary.
- The first sheet of an .xlsx is found through the workbook's own tab list. If that cannot be resolved the file is refused, never guessed.
- It was built and tested on invented data only. Check the first real result by hand on a few rows.
- It compares the two totals you point it at. It does not know about VAT, shipping, discounts or partial refunds.
- Product options (size, colour) are not handled yet.

Full details, limits and the list of findings: `docs/REFERENCE.md`. License: MIT.
