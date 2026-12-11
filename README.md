# GSTFlow

An open-source starter tool for importing normalized GST invoice line items from CSV into a dedicated Excel workbook. Designed for small businesses that want repeatable imports without duplicate entries.

## Quick start

Requires Python 3.10 or newer. From the repository folder:

```sh
python -m pip install -r requirements.txt
python gstflow.py examples/invoices.csv invoices.xlsx
python gstflow.py examples/invoices.csv invoices.xlsx
python -m unittest discover -s tests
```

The first import adds two synthetic invoice lines; the second skips both. The tool rejects conflicting duplicates and invalid rows without saving changes. Use a dedicated workbook and keep backups. Close Excel before importing. Concurrent imports are not supported.

## Input format

Export your billing records, then map their columns to `examples/invoices.csv`. Each row is one invoice line. Required fields: seller GSTIN, financial year (`2026-27`), invoice number, ISO date (`YYYY-MM-DD`), stable line ID, product, quantity, taxable amount, GST rate (percent), GST amount, and total. Duplicate identity is seller GSTIN + financial year + invoice number + line ID. The same invoice may have multiple line items. Taxable amount is the line amount after discounts, before GST. Total is taxable amount plus GST. The GSTIN example is synthetic, not verified.

## Limitations

This is a local CSV importer, not a live Go GST Bill API integration. Actual Go GST Bill export headers have not been verified. It does not extract PDFs, split CGST/SGST/IGST, handle cess, credit notes, invoice-level rounding, or certify GST compliance. The GST validation allows a one-paise rounding difference; GSTIN checking is basic only. Use only synthetic data in public issues and examples. Do not upload customer invoices, credentials, or production workbooks.

## Roadmap

- Add a mapping configuration for real billing exports using anonymized samples.
- Add tax-component support and additional validation tests.
- Add a GUI and an optional documented Microsoft 365 integration.

Contributions are welcome; see CONTRIBUTING.md. Licensed under MIT.
