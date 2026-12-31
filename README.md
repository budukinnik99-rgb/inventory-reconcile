# Inventory Reconcile

A small, local command-line utility for checking recorded inventory against a physical count. It compares two independent snapshots in kilograms and produces an auditable discrepancy report. The bundled examples are entirely fictional.

**Preview** — this is a standalone project for review, not a released package or an integration with an inventory system. The utility does not connect to any service, perform telemetry, or modify source files.

## Quick start

Requirements: Python 3.10 or later. CSV mode uses only the Python standard library. XLSX mode also requires openpyxl; install it in your own environment if it is not already present:

```sh
python -m pip install -r requirements.txt
```

Generate two blank templates (both CSV and XLSX are supported):

```sh
python inventory_reconcile.py template book.xlsx
python inventory_reconcile.py template counted.xlsx
```

Fill in the two spreadsheets independently, then run:

```sh
python inventory_reconcile.py reconcile book.xlsx counted.xlsx report.xlsx
```

To try the fictional CSV example directly:

```sh
python inventory_reconcile.py reconcile examples/book.csv examples/counted.csv demo.csv
```

Expected totals: **shortage 1.100 kg**, **surplus 0.25 kg**, 0 issues. These totals describe the sample only. For more options, use `python inventory_reconcile.py --help` or `python inventory_reconcile.py reconcile --help`.

## Input contract

Both files need the following unique headers in row 1 (order is flexible, extra named columns are ignored):

| Column | Meaning |
| --- | --- |
| sku | Explicit stock identifier, stored as text; case-sensitive after trimming surrounding whitespace. Required in default SKU mode. |
| name | Item description; required in explicit name mode. |
| quantity | Non-negative decimal quantity. Up to 24 integral and 12 fractional digits; no grouping separator, scientific notation, or formulas. |
| unit | `kg` or `кг` (case-insensitive). Other units must be converted separately. |

Use an explicit zero for confirmed zero stock. Leave missing counts blank rather than making them zero. For exact values or identifiers with leading zeros in Excel, format the input cells as Text **before** entering data. Excel itself limits numeric-cell precision; the tool cannot recover digits or leading zeros already lost by Excel. No formula cells or Excel error cells are accepted in the four required columns. Convert relevant formulas to verified values before importing. Blank rows are ignored, including formulas only in ignored columns if their row contains no item data other than those formulas (such rows may instead be flagged for review).

CSV files must be UTF-8 (BOM is supported); comma is the default delimiter. Use `--delimiter ";"` for semicolon-separated inputs and output. A decimal comma within comma-delimited CSV must be quoted. The delimiter is shared by the CSV inputs and output; XLSX ignores it. The active sheet is used by default. Choose a different sheet by passing `--book-sheet "Recorded"` and/or `--counted-sheet "Physical"`.

## Matching and safeguards

- Default: exact SKU matching. The tool does not silently match by name when SKUs differ. A differing name for the same valid SKU is reported as a review issue but the valid SKU's quantities are still compared.
- Optional: `--match name` matches names after Unicode NFKC normalization, case folding, and whitespace normalization. Use it only when the names are reliable. Different explicit SKUs under the same normalized name are ambiguous and excluded.
- Duplicate keys in either snapshot are excluded, never summed automatically. Consolidate only after checking whether rows represent different locations, batches, or mistakes.
- An absent row, invalid quantity/unit, ambiguous identity, or otherwise invalid required field blocks that item's comparison; a missing identifier is flagged as an issue. Missing records are never treated as zero.
- Reports do not overwrite existing files, including your inputs. Select a fresh output filename each run.

## Reading the result

`delta_kg = counted_kg − book_kg`. A negative delta creates a positive shortage value; a positive delta creates a positive surplus value. Both use decimal arithmetic and are reported separately, never netted. Totals include only comparable rows. A report containing review issues is partial and is not a basis for posting accounting adjustments.

XLSX reports contain five sheets: **Summary**, **Items**, **Shortages**, **Surpluses**, and **Issues**. Exact decimals are saved as text so Excel does not silently round them. Convert to numeric cells yourself only if its precision is sufficient. CSV reports contain SUMMARY, ITEM, and ISSUE records in one table; filter by status or record type. Text starting with spreadsheet formula characters is prefixed with an apostrophe in CSV reports for safer spreadsheet viewing; the XLSX reports use literal text cell types.

Exit codes:
- `0`: report or template created; no review issues in a report (ordinary shortages/surpluses do not count as errors).
- `2`: report created, with review issues requiring attention.
- `1`: a fatal input/output error was reported; a usable report could not be guaranteed.

## Tests

```sh
python -m unittest -v
```

Tests invoke the same command-line entry point as users and run in temporary directories. XLSX cases are skipped if openpyxl is missing; CSV cases still run. The preview was checked with Python 3.12.16 and openpyxl 3.1.5 on Linux.

## Scope and limits

This is a snapshot comparison, not a forensic stock-movement audit. It does not infer posting mistakes, location or lot transfers, timestamps, stock reservations, unit conversions, or physical losses. Both snapshots must cover the same inventory scope and time. It does not support old .xls files, live ERP access, binary encodings other than UTF-8 CSV, fuzzy matching, very large datasets exceeding available memory, or active spreadsheets with formulas in required cells.

The proposed license for this original preview is MIT; see LICENSE. No dependency code is bundled. Review the project before any public release.
