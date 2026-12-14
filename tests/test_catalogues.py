"""Fictional catalogue inputs, including a real PDF with a synthetic table."""
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import pandas as pd
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle

from pdf_catalogue import read_catalogues
from stock_catalogue import available_products


class CatalogueTests(unittest.TestCase):
    def test_catalogue_mapping_and_currency_conversion(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp)
            source = folder / 'supplier.xlsx'
            pd.DataFrame({
                'Product code': [1111111111111, 2222222222222, 'INVALID', 123, 3333333333333],
                'Name': ['Example A', 'Example B', 'Example C', 'Example D', 'Blank price'],
                'Cost': [10, 0, 4, 4, None], 'Pack': [2, 1, 1, 1, 1],
            }).to_excel(source, index=False)
            script = Path(__file__).resolve().parents[1] / 'normalise_catalogue.py'
            subprocess.run([sys.executable, str(script), str(source), '--ean', 'Product code',
                            '--price', 'Cost', '--title', 'Name', '--case-quantity', 'Pack',
                            '--contains-vat', 'NO', '--exchange-rate', '0.8', '--extra-cost', '0.5'],
                           cwd=folder, check=True, timeout=60)
            result = pd.read_excel(folder / 'Catalogue.xlsx')
            # Original rule adds extra cost before filtering zero prices.
            self.assertEqual(result['PRICE'].tolist(), [10.1, 0.5])
            self.assertEqual(result['CASE QUANTITY'].tolist(), [2, 1])

    def test_stock_filter_preserves_leading_zeros(self):
        stock = pd.DataFrame({
            'product_id': ['a', 'b', 'c', 'd', 'e'],
            'sku': ['00001234', '123', 'notnumeric', '999', '456'],
            'dealer_price': [1, 2, 3, 4, 5],
            'available_stock': ['3', '0', '2', 'bad', '-2'],
        })
        self.assertEqual(available_products(stock).sku.tolist(), ['00001234'])

    def test_pdf_table_and_duplicate_download(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp)
            pdf = folder / 'example.pdf'
            table = Table([
                ['Part Code', 'Trade Price', 'Retail Price'],
                ['X001', '£2.50', '£4.99'],
                ['X002', '£1,000.00', '£1,500.00'],
            ], colWidths=[125, 125, 125])
            table.setStyle(TableStyle([('GRID', (0, 0), (-1, -1), .5, colors.black)]))
            SimpleDocTemplate(str(pdf)).build([table])
            original = pdf.read_bytes()
            shutil.copyfile(pdf, folder / 'example (1).pdf')
            result = read_catalogues(str(folder))
            self.assertEqual(result['Trade Price'].tolist(), [2.5, 1000])
            self.assertEqual(result['Retail Price'].tolist(), [4.99, 1500])
            self.assertEqual(pdf.read_bytes(), original)
            self.assertTrue((folder / 'example (1).pdf').exists())


if __name__ == '__main__':
    unittest.main()
