# Invoice PDF to Spreadsheet (Free Edition)

[中文说明](README.zh-CN.md)

Batch-extract Chinese electronic invoice PDFs (发票) into a CSV summary — **entirely on your own machine**. No uploads, no account, no network calls. Your financial data never leaves your computer.

Built for month-end reimbursement and bookkeeping: instead of copying each invoice into a spreadsheet by hand, point the tool at a folder and get one summary table with built-in sanity checks.

<!-- TODO before publishing: add a real screenshot, e.g.
![Terminal run and CSV output](docs/screenshots/demo.png)
Use only the mock invoices in examples/ — never real invoice data. -->

## What it extracts

Invoice number, issue date, seller, buyer, amount (excl. tax), tax, and total (incl. tax) — plus automatic checks:

- **Reconciliation**: flags rows where amount + tax ≠ total
- **Duplicate detection**: flags repeated invoice numbers (e.g. the same invoice saved twice)
- **Missing-field notes**: anything it couldn't extract is called out in the check column — it never pretends success
- **Totals row**: sums amount, tax, and total at the bottom

## Quick start

Requires Python 3.9+.

```bash
pip install pdfplumber

# One folder of invoices -> CSV (opens in Excel / WPS / Numbers)
python invoice2excel.py /path/to/invoices -o summary.csv

# Or specific files
python invoice2excel.py a.pdf b.pdf -o summary.csv
```

Try it with the included mock invoices (fictional data):

```bash
python invoice2excel.py examples -o test.csv
```

Expected: 4 invoices processed, 2 pass; 1 flagged for a duplicate invoice number, 1 for a reconciliation mismatch. That's the checker doing its job.

## Free vs. paid edition

| | Free (this repo) | Paid edition |
|---|---|---|
| Input | One folder (top level) or listed files | Multiple folders + recursive subfolders |
| Output | CSV | Formatted Excel (.xlsx): highlighted problem rows, filters, frozen header |
| Field extraction & checks | ✅ | ✅ |
| Runs locally, no uploads | ✅ | ✅ |
| Support | GitHub issues, best effort | Priority support & updates |

Paid edition: https://www.goofish.com/item?id=1109989167556
Custom work (extra fields, your own invoice layouts, workflow automation): https://www.goofish.com/item?id=1110963134091

## Limitations (read before relying on it)

- **Text-layer PDFs only.** Official Chinese e-invoice PDFs （数电发票 / 电子普通发票 / 电子专用发票） normally have a text layer and work. Scanned or photographed invoices have no text layer — the tool will explicitly mark them as unextractable. It does **not** do OCR.
- Invoice layouts vary; some fields may not extract from unusual layouts. Flagged rows need a manual check before booking.
- This is a data-entry aid, not a substitute for accounting review. Always book against the original invoice.

## Privacy

The tool reads only the PDFs you point it at and writes only the CSV you specify. No network access, no telemetry. It's a single Python file — read every line if you like.

## License

Source-available for personal and internal business use; resale/redistribution and offering it as a paid service are not permitted. See [LICENSE](LICENSE).

## About

Built with AI assistance and human-tested against mock invoices. Issues and layout samples (redacted!) are welcome — please never attach real invoices with personal or company data.
