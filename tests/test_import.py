import tempfile
import unittest
from pathlib import Path
from openpyxl import load_workbook
from gstflow import import_csv

SAMPLE = Path(__file__).resolve().parents[1] / 'examples' / 'invoices.csv'

class ImportTests(unittest.TestCase):
    def test_repeat_import(self):
        with tempfile.TemporaryDirectory() as d:
            out = Path(d) / 'out.xlsx'
            self.assertEqual(import_csv(SAMPLE, out), (2,0))
            self.assertEqual(import_csv(SAMPLE, out), (0,2))
            with out.open('rb') as f:
                wb = load_workbook(f); self.assertEqual(wb['Invoices'].max_row, 3); wb.close()

    def test_conflict_preserves_workbook(self):
        with tempfile.TemporaryDirectory() as d:
            out = Path(d) / 'out.xlsx'; import_csv(SAMPLE, out)
            before = out.read_bytes(); other = Path(d) / 'other.csv'
            other.write_text(SAMPLE.read_text().replace('Demo dumbbell','Changed product'))
            with self.assertRaisesRegex(ValueError, 'conflicting'):
                import_csv(other, out)
            self.assertEqual(before, out.read_bytes())

    def test_invalid_total(self):
        with tempfile.TemporaryDirectory() as d:
            out = Path(d) / 'out.xlsx'; other = Path(d) / 'other.csv'
            other.write_text(SAMPLE.read_text().replace('1180','1181'))
            with self.assertRaisesRegex(ValueError, 'Total mismatch'):
                import_csv(other, out)
            self.assertFalse(out.exists())
