"""Regression tests for the quantities and product identity used in purchasing."""
import subprocess
import tempfile
import unittest
from pathlib import Path

import pandas as pd
from demo import make_inputs, read_purchase, run_script


class PurchasingTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.folder = Path(self.temp.name)
        make_inputs(self.folder)

    def write_inventory(self, available, inbound=0):
        pd.DataFrame([
            {'asin': 'DEMO1', 'available': available, 'inbound-quantity': inbound},
            {'asin': 'DEMO2', 'available': 0, 'inbound-quantity': 0},
        ]).to_csv(self.folder / 'Inventory.csv', index=False)

    def write_market(self, **columns):
        path = self.folder / 'Market.xlsx'
        frame = pd.read_excel(path)
        for column, value in columns.items():
            if isinstance(value, str):
                frame[column] = frame[column].astype(object)
            frame.loc[0, column] = value
        frame.to_excel(path, index=False)

    def write_catalogue(self, ean, case=1):
        pd.DataFrame([{'EAN': ean, 'TITLE': 'Example puzzle', 'PRICE': 10,
                       'CASE QUANTITY': case}]).to_excel(self.folder / 'Catalogue.xlsx', index=False)

    def test_no_case_when_inventory_covers_demand(self):
        self.write_inventory(100)
        self.write_market(**{'Sales Rank: Drops last 30 days': 300})
        run_script(self.folder, 'product_analysis.py')
        self.assertTrue(read_purchase(self.folder).empty)

    def test_stock_floor_subtracts_inventory_once(self):
        self.write_inventory(1)
        self.write_catalogue(1111111111111)
        self.write_market(**{f'Sales Rank: Drops last {days} days': 0 for days in (30, 90, 180)})
        run_script(self.folder, 'product_analysis.py')
        self.assertEqual(read_purchase(self.folder)['Units to Buy'].tolist(), [1])

    def test_short_code_does_not_match_unrelated_ean(self):
        self.write_catalogue(123456)
        self.write_market(**{'Product Codes: EAN': 9781234567890})
        run_script(self.folder, 'product_analysis.py')
        self.assertTrue(read_purchase(self.folder).empty)

    def test_upc_and_zero_prefixed_ean_match(self):
        self.write_catalogue(123456789012)
        self.write_market(**{'Product Codes: EAN': '0123456789012, 9876543210987'})
        run_script(self.folder, 'product_analysis.py')
        self.assertEqual(read_purchase(self.folder)['ASIN'].tolist(), ['DEMO1'])

    def test_numeric_market_ean_with_blank_cell(self):
        path = self.folder / 'Market.xlsx'
        frame = pd.read_excel(path)
        frame.loc[1, 'Product Codes: EAN'] = None
        frame.to_excel(path, index=False)
        self.assertTrue(pd.api.types.is_float_dtype(pd.read_excel(path)['Product Codes: EAN']))
        run_script(self.folder, 'product_analysis.py')
        self.assertEqual(read_purchase(self.folder)['ASIN'].tolist(), ['DEMO1'])

    def test_latest_acquisition_and_no_duplicate_history(self):
        # The newest actual purchase has a different cost and supplier. The
        # old SKU is deliberately last in the export to test date ordering.
        pd.DataFrame([
            {'SKU': '2DEMO-14.12.25-STR:new2-11.00p', 'ASIN': 'DEMO1', 'Units': 6,
             'Net profit': 30, 'Cost of Goods': -66, 'Acquisition Date': '2025-12-14'},
            {'SKU': '1DEMO-1.11.25-STR:old-10.00p', 'ASIN': 'DEMO1', 'Units': 6,
             'Net profit': 30, 'Cost of Goods': -60, 'Acquisition Date': '2025-11-01'},
        ]).to_excel(self.folder / 'Sellerboard.xlsx', index=False)
        run_script(self.folder, 'replenish.py')
        result = pd.read_excel(self.folder / 'Replenish.xlsx')
        self.assertEqual(result['STORE'].tolist(), ['new2'])
        self.assertEqual(result['Total Profit'].tolist(), [60])
        self.assertEqual(result['Total CoG'].tolist(), [135])

    def test_actual_purchase_date_takes_precedence_over_sku_date(self):
        # The lower-cost SKU was acquired later, despite being created earlier.
        pd.DataFrame([
            {'SKU': '1DEMO-1.11.25-STR:new2-10.00p', 'ASIN': 'DEMO1', 'Units': 6,
             'Net profit': 30, 'Cost of Goods': -60, 'Acquisition Date': '2025-12-14'},
            {'SKU': '2DEMO-14.12.25-STR:old-11.00p', 'ASIN': 'DEMO1', 'Units': 6,
             'Net profit': 30, 'Cost of Goods': -66, 'Acquisition Date': '2025-11-01'},
        ]).to_excel(self.folder / 'Sellerboard.xlsx', index=False)
        run_script(self.folder, 'replenish.py')
        self.assertEqual(pd.read_excel(self.folder / 'Replenish.xlsx')['STORE'].tolist(), ['new2'])

    def test_dated_sku_fallback(self):
        pd.DataFrame([
            {'SKU': '2DEMO-14.12.25-STR:new2-10.00p', 'ASIN': 'DEMO1', 'Units': 6,
             'Net profit': 30, 'Cost of Goods': -60},
            {'SKU': '1DEMO-1.11.25-STR:old-11.00p', 'ASIN': 'DEMO1', 'Units': 6,
             'Net profit': 30, 'Cost of Goods': -66},
        ]).to_excel(self.folder / 'Sellerboard.xlsx', index=False)
        run_script(self.folder, 'replenish.py')
        self.assertEqual(pd.read_excel(self.folder / 'Replenish.xlsx')['STORE'].tolist(), ['new2'])

    def test_missing_purchase_dates_are_not_guessed(self):
        pd.DataFrame([
            {'SKU': 'DEMO-10.00P-STR:ALPHA-1', 'ASIN': 'DEMO1', 'Units': 6,
             'Net profit': 30, 'Cost of Goods': -60},
            {'SKU': 'DEMO-11.00P-STR:BETA-1', 'ASIN': 'DEMO1', 'Units': 6,
             'Net profit': 30, 'Cost of Goods': -66},
        ]).to_excel(self.folder / 'Sellerboard.xlsx', index=False)
        with self.assertRaises(subprocess.CalledProcessError):
            run_script(self.folder, 'replenish.py')
        self.assertFalse((self.folder / 'Replenish.xlsx').exists())


if __name__ == '__main__':
    unittest.main()
