# Offline version: original catalogue mapping and normalisation.
import argparse
import pandas as pd

parser = argparse.ArgumentParser()
parser.add_argument('catalogue')
parser.add_argument('--header-row', type=int, default=1)
parser.add_argument('--ean', required=True)
parser.add_argument('--price', required=True)
parser.add_argument('--title', default='N/A')
parser.add_argument('--case-quantity', default='N/A')
parser.add_argument('--contains-vat', choices=['YES','NO'], required=True)
parser.add_argument('--exchange-rate', type=float, default=1.0)
parser.add_argument('--extra-cost', type=float, default=0.0)
args = parser.parse_args()
catalogue_path = args.catalogue
start_row = args.header_row
try:
    df_original = pd.read_excel(catalogue_path, header = int(start_row) - 1)
except:
    df_original = pd.read_csv(catalogue_path, encoding='latin-1')
contains_VAT = args.contains_vat
exchange_rate = args.exchange_rate
extra_cost = args.extra_cost
ean_column = args.ean
title_column = args.title
price_column = args.price
cases_column = args.case_quantity
df_aux = df_original[[ean_column, price_column]].copy()

#define the case quantity column
if cases_column == 'N/A':
    df_aux['CASE QUANTITY'] = 1
else:
    df_aux['CASE QUANTITY'] = df_original[cases_column]

if title_column == 'N/A':
    df_aux['TITLE'] = ""
else:
    df_aux['TITLE'] = df_original[title_column]

#calculate the price
def price_to_use(row):
    if contains_VAT == "NO":
        price_VAT = float(row[price_column]) * 1.2
    else:
        price_VAT = row[price_column]

    price_pounds = price_VAT * float(exchange_rate)

    price = price_pounds + float(extra_cost)
        
    return round(price, 2)

df_aux['Price to use'] = df_aux.apply(price_to_use, axis=1)

#defining the final dataframe
df_final = df_aux[[ean_column, 'TITLE', 'Price to use', 'CASE QUANTITY']]

#renaming the columns
new_column_names = {ean_column: 'EAN',
                    title_column: 'TITLE',
                    'Price to use': 'PRICE'}

#defining the final catalogue and saving it
df_final = df_final.rename(columns=new_column_names)

#defining a function to remove a decimal value
def remove_decimal(ean):
    try:
        ean = float(ean)
        if ean.is_integer():
            return str(int(ean))
        else:
            return str(ean)
    except ValueError:
        return str(ean)

#initial catalogue
df_final = df_final.dropna(subset=['PRICE'])
df_final = df_final[df_final['PRICE'] != 0.0].copy()  #dropping prices = 0
df_final['EAN'] = df_final['EAN'].apply(remove_decimal)
df_final = df_final[df_final['EAN'].str.match('^\\d+$')]   #dropping all eans with non-numeric characters
df_final = df_final[df_final['EAN'].str.replace(' ', '').str.len() >= 6]   #dropping all eans with less than 6 characters

#saving the file to excel
file_path = 'Catalogue.xlsx'
df_final.to_excel(file_path, index=False)

