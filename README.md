# E-commerce procurement analysis

I used these scripts to decide which wholesale products to buy for Amazon and which existing lines to replenish. The inputs were supplier catalogues, Keepa market data, Sellerboard sales history and inventory exports. The decision was not just whether a product was profitable: the quantity had to account for competition, stock already held, sales history, case sizes and the estimated rate of sales.

```text
Supplier Excel / CSV / PDF -> standardised catalogue
                             + Keepa, sales and inventory exports
                             -> product analysis and purchase quantities
                             -> replenishment priorities by supplier
```

`product_analysis.py` checks the buying conditions, calculates expected profit, ROI and break-even price, and recommends purchase quantities. `replenish.py` ranks suppliers using historical profit, cost and expected profit from replenishment. They are separate scripts because their business rules are different.

## Run the example

```sh
python -m pip install -r requirements-dev.txt
python demo.py --output example_run
python -m unittest discover -s tests -v
```

The demo generates fictional local exports and uses the original calculations with example settings. In this example, the puzzle passes the buying conditions and the other product does not.

| ASIN | Unit cost (£) | Break-even (£) | Units to buy | Purchase cost (£) |
|---|---:|---:|---:|---:|
| DEMO1 | 10.00 | 16.10 | 4 | 40.00 |

The replenishment result recommends supplier `alpha`. See the generated `Products_To_Buy.xlsx` and `Replenish.xlsx` for the working reports. The catalogue tests also generate a fictional PDF table and exercise the stock and currency conversion tools.

## Catalogue preparation

`normalise_catalogue.py` maps supplier columns to EAN, title, price and case quantity, with currency and cost adjustments. `pdf_catalogue.py` extracts tables from local PDFs; `stock_catalogue.py` filters an exported stock CSV. The original acquisition included Selenium downloads and supplier-specific extraction, which are not part of this offline version.

## About this version

The calculations are rule-based, not a machine learning forecast. Commercial thresholds and brand names in `settings.example.json` are illustrative, not the actual business settings. For multiple SKUs representing one ASIN, historical sales and stock are aggregated once. The latest actual acquisition date is preferred when supplied in the `Acquisition Date` column; the original SKU creation date is a fallback proxy if no acquisition date column exists. Ambiguous dates or a missing latest cost stop the calculation rather than selecting a cost arbitrarily. If SKU creation and purchase dates differ, supply the acquisition dates.

After review, case rounding no longer orders stock when the required quantity is zero, the minimum-stock floor subtracts inventory once, and product-code matching uses whole codes (including zero-prefixed UPC/EAN equivalents). The source also handles empty purchase reports, blank catalogue prices and duplicate PDF downloads.

This public version includes offline adaptations, fictional examples, tests and review corrections. The original pricing, profitability and purchasing calculation structure has been retained.
