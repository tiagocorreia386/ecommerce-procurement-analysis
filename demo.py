"""Run the purchasing and replenishment scripts with fictional exports."""
import argparse
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent


def make_inputs(folder):
    shutil.copyfile(ROOT / 'settings.example.json', folder / 'settings.json')
    pd.DataFrame([
        {'EAN': 1111111111111, 'TITLE': 'Example puzzle', 'PRICE': 10, 'CASE QUANTITY': 2},
        {'EAN': 2222222222222, 'TITLE': 'Example item', 'PRICE': 30, 'CASE QUANTITY': 1},
    ]).to_excel(folder / 'Catalogue.xlsx', index=False)

    market = []
    for i, ean in enumerate([1111111111111, 2222222222222], 1):
        market.append({
            'ASIN': f'DEMO{i}',
            'Title': 'Example puzzle' if i == 1 else 'Example item',
            'Product Codes: EAN': ean,
            'Languages': 'English',
            'Package: Weight (g)': 500,
            'Buy Box: Current': 35,
            'Buy Box: 30 days avg.': 34,
            'Buy Box: 180 days avg.': 32,
            'Buy Box Seller': 'Other seller',
            'Sales Rank: Current': 1500,
            'Count of retrieved live offers: New, FBA': 2,
            'FBA Fees:': 2,
            'Sales Rank: Drops last 30 days': 30,
            'Sales Rank: Drops last 90 days': 45,
            'Count of retrieved live offers: New, FBM': 1,
            'Sales Rank: Drops last 180 days': 90,
            'Reviews: Review Count': 50,
            'Brand': 'Example Brand',
            'Reviews: Ratings - Format Specific': 50,
            'Variation ASINs': f'DEMO{i}',
        })
    pd.DataFrame(market).to_excel(folder / 'Market.xlsx', index=False)

    pd.DataFrame([
        {'SKU': 'DEMO-10.00P-STR:ALPHA-1', 'ASIN': 'DEMO1', 'Units': 12,
         'Net profit': 60, 'Cost of Goods': -120},
        {'SKU': 'DEMO-30.00P-STR:BETA-2', 'ASIN': 'DEMO2', 'Units': 5,
         'Net profit': -10, 'Cost of Goods': -150},
    ]).to_excel(folder / 'Sellerboard.xlsx', index=False)
    pd.DataFrame([
        {'asin': 'DEMO1', 'available': 1, 'inbound-quantity': 1},
        {'asin': 'DEMO2', 'available': 0, 'inbound-quantity': 0},
    ]).to_csv(folder / 'Inventory.csv', index=False)
    pd.DataFrame({'Brands': ['Example excluded brand']}).to_excel(
        folder / 'Brands to not purchase.xlsx', index=False)
    pd.DataFrame({
        'SKU': ['DEMO-10.00P-STR:ALPHA-1', 'DEMO-30.00P-STR:BETA-2'],
        'STORE': ['Alpha', 'Beta'],
    }).to_excel(folder / 'Historic SKU stores.xlsx', index=False)


def run_script(folder, script):
    subprocess.run([sys.executable, str(ROOT / script)], cwd=folder,
                   check=True, timeout=60)


def read_purchase(folder):
    # The original worksheet includes a separate cost summary outside columns A:H.
    return pd.read_excel(folder / 'Products_To_Buy.xlsx', usecols='A:H').dropna(subset=['ASIN'])


def run(folder):
    make_inputs(folder)
    for script in ('product_analysis.py', 'replenish.py'):
        run_script(folder, script)
    purchase = read_purchase(folder)
    replenish = pd.read_excel(folder / 'Replenish.xlsx')
    assert purchase['ASIN'].tolist() == ['DEMO1']
    assert purchase['Units to Buy'].tolist() == [4]
    assert purchase['Break Even'].iloc[0] == 16.1
    workbook = load_workbook(folder / 'Products_To_Buy.xlsx')
    assert workbook.active['N3'].value == 40
    workbook.close()
    assert replenish['STORE'].tolist() == ['alpha']
    print(purchase[['ASIN', 'CoG', 'Break Even', 'Units to Buy']].to_string(index=False))
    print('Recommended store:', replenish['STORE'].iloc[0])


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--output', type=Path, help='Create a new folder for the fictional exports.')
    args = parser.parse_args()
    if args.output:
        args.output.mkdir(parents=True, exist_ok=False)
        run(args.output.resolve())
    else:
        with tempfile.TemporaryDirectory() as temp:
            run(Path(temp))
