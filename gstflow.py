"""Import a normalized GST invoice CSV into a dedicated Excel workbook."""
import argparse
import csv
from datetime import date
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from tempfile import NamedTemporaryFile
from openpyxl import Workbook, load_workbook

FIELDS = ('seller_gstin','financial_year','invoice_number','invoice_date','line_id','product','quantity','taxable_amount','gst_rate','gst_amount','total')
CENT = Decimal('0.01')

def money(n):
    return n.quantize(CENT, rounding=ROUND_HALF_UP)

def parse(row):
    r = {k: (row.get(k) or '').strip() for k in FIELDS}
    if any(not v for v in r.values()):
        raise ValueError('Missing required field')
    r['seller_gstin'] = r['seller_gstin'].upper()
    if len(r['seller_gstin']) != 15 or not r['seller_gstin'].isalnum():
        raise ValueError('GSTIN must be 15 alphanumeric characters (format check only)')
    d = date.fromisoformat(r['invoice_date'])
    start = d.year if d.month >= 4 else d.year - 1
    if r['financial_year'] != f'{start}-{str(start+1)[-2:]}':
        raise ValueError('Financial year does not match invoice date')
    r['invoice_date'] = d.isoformat()
    for k in FIELDS[6:]:
        n = Decimal(r[k])
        if not n.is_finite() or n < 0:
            raise ValueError(f'Invalid {k}')
        if k in ('taxable_amount','gst_amount','total') and money(n) != n:
            raise ValueError(f'{k} has more than two decimal places')
        r[k] = n
    if r['quantity'] <= 0 or r['gst_rate'] > 100:
        raise ValueError('Quantity must be positive; GST rate must be 0–100')
    if abs(money(r['taxable_amount'] * r['gst_rate'] / 100) - r['gst_amount']) > CENT:
        raise ValueError('GST amount mismatch')
    if money(r['taxable_amount'] + r['gst_amount']) != r['total']:
        raise ValueError('Total mismatch')
    return tuple(r[k] for k in FIELDS)

def key(row):
    return tuple(row[i] for i in (0,1,2,4))

def equivalent(a,b):
    return all(str(x) == str(y) for x,y in zip(a[:6],b[:6])) and all(Decimal(str(x)) == Decimal(str(y)) for x,y in zip(a[6:],b[6:]))

def import_csv(source, output):
    source, output = Path(source), Path(output)
    if output.suffix.lower() != '.xlsx':
        raise ValueError('Output must be .xlsx')
    wb = load_workbook(output) if output.exists() else Workbook()
    if output.exists():
        if 'Invoices' not in wb.sheetnames:
            raise ValueError('Not a GSTFlow workbook')
        ws = wb['Invoices']
        if tuple(c.value for c in ws[1]) != FIELDS:
            raise ValueError('Unexpected workbook headers')
    else:
        ws = wb.active; ws.title = 'Invoices'; ws.append(FIELDS)
        ws.freeze_panes = 'A2'
    existing = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if key(row) in existing:
            raise ValueError('Duplicate key already in workbook')
        existing[key(row)] = row
    added = skipped = 0
    errors = []
    with source.open(encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames or not set(FIELDS).issubset(reader.fieldnames):
            raise ValueError('CSV missing required columns: '+', '.join(FIELDS))
        for i, row in enumerate(reader, 2):
            try:
                record = parse(row)
                k = key(record)
                if k in existing:
                    if not equivalent(existing[k], record):
                        raise ValueError('Duplicate key with conflicting data')
                    skipped += 1; continue
                existing[k] = record
                ws.append([float(v) if isinstance(v, Decimal) else v for v in record])
                # Force input text to remain text, never an Excel formula.
                for c in ws[ws.max_row][:6]: c.data_type = 's'
                added += 1
            except (ValueError, InvalidOperation) as exc:
                errors.append(f'Row {i}: {exc}')
    if errors:
        raise ValueError('Import rejected; workbook unchanged:\n'+'\n'.join(errors))
    if added or not output.exists():
        ws.auto_filter.ref = ws.dimensions
        output.parent.mkdir(parents=True, exist_ok=True)
        with NamedTemporaryFile(dir=output.parent, suffix='.xlsx', delete=False) as tmp:
            temp = Path(tmp.name)
        try:
            wb.save(temp); temp.replace(output)
        finally:
            temp.unlink(missing_ok=True)
    wb.close()
    return added, skipped

def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('csv'); p.add_argument('xlsx'); args=p.parse_args()
    try:
        added, skipped = import_csv(args.csv, args.xlsx)
    except (ValueError, OSError) as e:
        p.exit(1, f'Error: {e}\n')
    print(f'Imported {added} line(s); skipped {skipped} identical duplicate(s).')

if __name__ == '__main__': main()
