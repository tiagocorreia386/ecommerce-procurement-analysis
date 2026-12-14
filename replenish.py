# Offline version: original calculations; browser acquisition omitted.
import json
from pathlib import Path
import os
import time
import math
import re
import sys
import pandas as pd

# Run in a folder containing fictional input files and settings.json.
settings = json.loads(Path('settings.json').read_text(encoding='utf-8'))
sellerboard_path = 'Sellerboard.xlsx'
inventory_path = 'Inventory.csv'
#defining a fundction to check whether the files have been created for than 3 days ago
def check_file_creation_date(file_path): 
    file_creation_time = os.path.getmtime(file_path)   # Get the creation time of the file
    current_time = time.time()  # Get the current time
    time_difference_seconds = current_time - file_creation_time     # Calculate the difference in seconds
    time_difference_days = time_difference_seconds / (60.0 * 60.0 * 24.0)    # Convert the difference to days
    if time_difference_days > 3:   # Check if the file was created more than 3 days ago
        raise FileNotFoundError("The sellerboard and inventory files have not been refreshed for more than 3 days. Please refresh the file.")

check_file_creation_date(sellerboard_path)

#reading the sellerboard and inventory files
df_sellerboard = pd.read_excel(sellerboard_path, engine='openpyxl')
df_inventory = pd.read_csv(inventory_path)
    
#get all ASINs to analyse
df_sellerboard['ASIN'] = df_sellerboard['ASIN'].astype(str)
df_sellerboard = df_sellerboard[df_sellerboard['SKU'].notna()]
df_sellerboard = df_sellerboard[df_sellerboard['SKU'].str.contains(settings["replenishment"]["sku_marker"], case=False)]
df_keepa = pd.read_excel('Market.xlsx', engine='openpyxl')
#defining the variables to calculate RoI
shipping_fee_per_kg = settings["replenishment"]["shipping_fee_per_kg"]
uplift_if_no_FBA_sellers = settings["replenishment"]["uplift_if_no_FBA_sellers"]
prep_center_fee = settings["replenishment"]["prep_center_fee"]
fba_referral_fee_percent = settings["replenishment"]["fba_referral_fee_percent"]
vat_percent = settings["replenishment"]["vat_percent"]

#defining variables for tresholds 
profit_threshold = settings["replenishment"]["profit_threshold"]
roi_threshold = settings["replenishment"]["roi_threshold"]
min_reviews_to_buy = settings["replenishment"]["min_reviews_to_buy"]
max_CoG_to_purchase = settings["replenishment"]["max_CoG_to_purchase"]
max_special_brand_CoG_to_purchase = settings["replenishment"]["max_special_brand_CoG_to_purchase"]

#defining variables for initial units recommendations
days_to_cover = settings["replenishment"]["days_to_cover"]
max_days_to_cover = settings["replenishment"]["max_days_to_cover"]
Replenish_units_to_buy_amazon_buy_box = settings["replenishment"]["Replenish_units_to_buy_amazon_buy_box"]

#defining variables for replenish purchases
min_stock_to_hold = settings["replenishment"]["min_stock_to_hold"]
qtt_sold_treshold = settings["replenishment"]["qtt_sold_treshold"]

#defining variables for special_brand purchases
buy_SpecialBrand_reviews_less_10 = settings["replenishment"]["buy_SpecialBrand_reviews_less_10"]
buy_SpecialBrand_reviews_less_100 = settings["replenishment"]["buy_SpecialBrand_reviews_less_100"]
buy_SpecialBrand_reviews_more_100 = settings["replenishment"]["buy_SpecialBrand_reviews_more_100"]
df_problem_brands = pd.read_excel('Brands to not purchase.xlsx', engine='openpyxl')
#gather the SKU and ASIN from the sellerboard file
columns = ['SKU', 'ASIN']
if 'Acquisition Date' in df_sellerboard.columns:
    columns.append('Acquisition Date')
df_calcs = df_sellerboard[columns].copy()

#take the price out of the SKU
def extract_cost(sku):
    try:
        if sku[:4] == "amzn":
            pattern = r'(\d{1,2}\.\d{1,2})[Pp]' # this is the RegEx to get the cost out of the amazon refurbished products
        else:
            pattern = r'([\d.]+)[Pp]' #this is the RegEx to get the cost out of the normal products
        match = re.search(pattern, sku)
        if match:
            return round(float(match.group(1)), 2)
        else:
            return None
    except:
        return None

df_calcs['CoG'] = df_calcs['SKU'].apply(extract_cost)
# The cost and store must correspond to the most recent acquisition, not the
# export order. Older SKU formats may not carry a date. Refuse ambiguous costs.
def latest_purchase(rows):
    rows = rows.drop_duplicates(subset=['SKU', 'Acquisition Date'] if 'Acquisition Date' in rows else ['SKU'])
    if len(rows) == 1:
        return rows.iloc[0]
    if 'Acquisition Date' in rows:
        dates = pd.to_datetime(rows['Acquisition Date'], errors='coerce')
    else:
        # The original SKU contains the date it was created during listing preparation.
        # Use that as a proxy when actual purchase dates are unavailable.
        dates = pd.to_datetime(rows['SKU'].str.extract(r'-(\d{1,2}\.\d{1,2}\.\d{2})-', expand=False),
                               format='%d.%m.%y', errors='coerce')
    if dates.isna().any():
        raise ValueError(f'Cannot establish latest acquisition for ASIN {rows.iloc[0]["ASIN"]}: missing acquisition or SKU date')
    latest = rows.loc[dates.eq(dates.max())]
    if len(latest) != 1:
        raise ValueError(f'Ambiguous latest acquisition for ASIN {rows.iloc[0]["ASIN"]}: multiple SKUs on same date')
    return latest.iloc[0]

if not df_calcs.empty:
    df_calcs = pd.DataFrame([latest_purchase(rows) for _, rows in df_calcs.groupby('ASIN', sort=False)])
if df_calcs['CoG'].isna().any():
    raise ValueError('Latest acquisition has an invalid or missing cost in its SKU.')
df_calcs.reset_index(drop=True, inplace=True)

#grabbing the data needed from Keepa, defining the numeric variables & renaming the columns
#may need to check if all these are needed afterwards
df_keepa['ASIN'] = df_keepa['ASIN'].astype(str)
df_keepa = df_keepa.drop_duplicates(subset='ASIN', keep='first')
keepa_columns_to_merge = ['ASIN','Title', 'Package: Weight (g)', 'Buy Box: Current', 'Buy Box: 30 days avg.', 'Buy Box: 180 days avg.', 'Buy Box Seller', 'Sales Rank: Current', 
                          'Count of retrieved live offers: New, FBA', 'FBA Fees:', 'Sales Rank: Drops last 30 days', 'Sales Rank: Drops last 90 days', 'Count of retrieved live offers: New, FBM', 
                          'Sales Rank: Drops last 180 days', 'Reviews: Review Count', 'Brand', 'Reviews: Ratings - Format Specific', 'Variation ASINs']
df_calcs = pd.merge(df_calcs, df_keepa[keepa_columns_to_merge], on='ASIN', how='inner', validate='many_to_one')

if df_calcs.empty:
    pd.DataFrame(columns=['STORE', 'Total CoG', 'Total Profit', 'Catalogue Type',
                          'Analysed?', 'Order', 'Payment', 'Extra']).to_excel(
        'Replenish.xlsx', index=False)
    print('No matching products; empty replenishment report generated.')
    sys.exit(0)

#renaming some columns
rename_columns = {'PRICE': 'CoG', 'CASE QUANTITY': 'Case Quantity', 'Package: Weight (g)' : 'Pkg Wght in Grams', 'Buy Box: Current' : 'Current Price',
                 'Buy Box: 30 days avg.' : 'Avg 30-day Price', 'Buy Box: 180 days avg.' : 'Avg 180-day Price', 'FBA Fees:' : 'FBA Prep Fee_Aux',
                 'Count of retrieved live offers: New, FBA' : 'Number of FBA Sellers', 'Sales Rank: Drops last 30 days' : 'Avg 30-day Sales',
                 'Sales Rank: Drops last 90 days' : 'Avg 90-day Sales', 'Sales Rank: Drops last 180 days' : 'Avg 180-day Sales', 'Sales Rank: Current' : "Current Sales Rank",
                 'Reviews: Review Count' : 'Number of Reviews', 'Reviews: Ratings - Format Specific' : 'ASIN Reviews', 'Count of retrieved live offers: New, FBM' : "Number of FBM Sellers"}
df_calcs.rename(columns=rename_columns, inplace=True)

#convert columns to numerals where applicable
columns_to_convert = ['CoG','Pkg Wght in Grams', 'Current Price', 'Avg 30-day Price', 'Avg 180-day Price', 'Number of FBA Sellers', 'FBA Prep Fee_Aux', 'Avg 30-day Sales',
                      'Avg 90-day Sales', 'Avg 180-day Sales', 'Number of Reviews', 'ASIN Reviews', 'Current Sales Rank', "Number of FBM Sellers"] 
df_calcs[columns_to_convert] = df_calcs[columns_to_convert].apply(pd.to_numeric, errors='coerce').fillna(0).astype(float)

#create function to sum data
def calculate_available_sum(df_calcs, df_inventory, first_column, return_column, sum_column):
    sums_by_asin = {}
    for asin in df_calcs[first_column].unique():
        filtered_inventory = df_inventory[df_inventory[return_column] == asin]
        sum_available = filtered_inventory[sum_column].sum()
        sums_by_asin[asin] = sum_available
    return df_calcs[first_column].map(sums_by_asin)

#grabbing the data from the manage inventory health data frame & calculating the total stock
df_calcs['Available Inventory'] = calculate_available_sum(df_calcs, df_inventory, 'ASIN', 'asin', 'available')
df_calcs['Inbound Inventory'] = calculate_available_sum(df_calcs, df_inventory, 'ASIN', 'asin', 'inbound-quantity')

#grabbing the data from the sellerboard data frame
df_calcs['Total Units Sold'] = calculate_available_sum(df_calcs, df_sellerboard, 'ASIN', 'ASIN', 'Units')
df_calcs['Total Profit'] = calculate_available_sum(df_calcs, df_sellerboard, 'ASIN', 'ASIN', 'Net profit')
df_calcs['Total CoG before prep-center'] = - calculate_available_sum(df_calcs, df_sellerboard, 'ASIN', 'ASIN', 'Cost of Goods')
df_calcs['Total CoG'] = df_calcs['Total CoG before prep-center'] + prep_center_fee * df_calcs['Total Units Sold']

#defining the total stock
df_calcs['Total Inventory'] = df_calcs['Available Inventory']  + df_calcs['Inbound Inventory']

#defining the shipping fee
df_calcs['Shipping Fee'] = df_calcs['Pkg Wght in Grams'].apply(lambda x: round(x / 1000 * shipping_fee_per_kg, 2))

#defining the expected price to sell
def selling_price(row):
    if row['Number of FBA Sellers'] == 0:
        return round(max(row['Current Price'], row['Avg 30-day Price'], row['Avg 180-day Price']) * (1 + uplift_if_no_FBA_sellers), 2)
    elif row['Current Price'] == 0 and row['Avg 30-day Price'] == 0:
        return row['Avg 180-day Price']
    elif row['Current Price'] == 0 and row['Avg 30-day Price'] != 0:
        return row['Avg 30-day Price']
    else:
        return round(min(row['Current Price'], row['Avg 30-day Price']), 2)
    
df_calcs['Selling Price'] = df_calcs.apply(selling_price, axis=1)

#defining FBA prep fees
avg_prep_fee = round(df_calcs[df_calcs['FBA Prep Fee_Aux'] != 0]['FBA Prep Fee_Aux'].mean(), 2)
df_calcs['FBA Prep Fee'] = df_calcs['FBA Prep Fee_Aux'].replace(0, avg_prep_fee)

#calculating the variations of an ASIN
def variations(row):
    variation_asins = str(row['Variation ASINs'])
    if variation_asins == "":
        return 1.0
    else:
        return len(variation_asins.split(','))

df_calcs['Number of Variations'] = df_calcs.apply(variations, axis=1)

#defining reviews column
def reviews(row):
    if row['Number of Variations'] == 1.0:
        return row['Number of Reviews']
    else:
        return min(row['Number of Reviews'], row['ASIN Reviews'])

df_calcs['Variation Reviews'] = df_calcs.apply(reviews, axis=1)

#defining the profit
def profit_calculator(row):
    return round((row['Selling Price'] - row['CoG'])  / (1 + vat_percent) - row['Selling Price'] * fba_referral_fee_percent - row['FBA Prep Fee'] - prep_center_fee - row['Shipping Fee'], 2)

df_calcs['Profit'] = df_calcs.apply(profit_calculator, axis=1)

#calculating the RoI
def roi_calculator(row):
    return row['Profit'] / row['CoG']

df_calcs['RoI'] = df_calcs.apply(roi_calculator, axis=1)

#calculating the sales velocity
def sales_velocity(row):
    return max(row['Avg 30-day Sales'] / 30.0, row['Avg 90-day Sales'] / 90.0, row['Avg 180-day Sales'] / 180.0, 0.0)

df_calcs['Sales Velocity'] = df_calcs.apply(sales_velocity, axis=1)

#checking if a product is a special_brand
df_calcs['SpecialBrand Check'] = df_calcs['Title'].str.contains(settings["replenishment"]["special_brand"], case=False) | df_calcs['Brand'].str.contains(settings["replenishment"]["special_brand"], case=False)

#checking if the product is a problematic brand
def check_problematic_brands(title, brands):
    for brand in brands:
        if brand.lower() in title.lower():
            return True
    return False

df_calcs['Problematic Brand'] = df_calcs['Title'].apply(lambda x: check_problematic_brands(x, df_problem_brands['Brands']))

#check if the listing is search suppressed
def search_supressed(row):
    total_sellers = row["Number of FBM Sellers"] + row['Number of FBA Sellers']
    return total_sellers > 0.0 and row['Current Sales Rank'] == 0.0

df_calcs['Search Supressed'] = df_calcs.apply(search_supressed, axis=1)

#checking if product is whithin buying parameters
def buying_parameters(row):
    roi_check = row['RoI'] > roi_threshold
    profit_check = row['Profit'] > profit_threshold
    reviews_check = row['Variation Reviews'] > min_reviews_to_buy
    search_suppressed_check = not row['Search Supressed']
    problematic_brand_check = not row['Problematic Brand']
    if row['SpecialBrand Check']:
        cog_check = row['CoG'] < max_special_brand_CoG_to_purchase
    else:
        cog_check = row['CoG'] < max_CoG_to_purchase
    if row['Total Inventory'] > 0.0 and row['Total Units Sold'] == 0.0:
        stock_sales_check = False
    else:
        stock_sales_check = True
    if row['Total Profit'] <= 0.0 and row['Total Units Sold'] > 0.0:
        historical_profit_check = False
    else:
        historical_profit_check = True
    
    return roi_check and profit_check and reviews_check and cog_check and stock_sales_check and historical_profit_check and search_suppressed_check and problematic_brand_check

df_calcs['Within Buying Parameters'] = df_calcs.apply(buying_parameters, axis=1)

#calculation initial recommended units to purchase
def initial_recommended_units(row):
    if row['Total Inventory'] > 0 and row['Total Units Sold'] == 0:
        return 0.0
    else:
        return math.ceil(row['Sales Velocity'] / ((row['Number of FBA Sellers']) + 1) * days_to_cover * row['Variation Reviews'] / max(1.0, row['Number of Reviews']))

df_calcs['Initial Recommended Units'] = df_calcs.apply(initial_recommended_units, axis=1)

#defining the units to buy
def purchase_units(row):
           
    if row['Within Buying Parameters'] == False: #do not purchase anything if outside buying parameters
        return 0.0

    else: 
        min_units = min_stock_to_hold
        if row['Total Units Sold'] <= qtt_sold_treshold:
            max_units = qtt_sold_treshold
        else:
            max_units = row['Total Units Sold']

        #defining the units to purchase
        return max(min_units, min(row['Initial Recommended Units'], max_units))

df_calcs['Units To Buy for Normals'] = df_calcs.apply(purchase_units, axis=1)

#defining special brand units to buy
def SpecialBrand_units(row):
    if row['SpecialBrand Check'] and row['Within Buying Parameters']:
        if row['Variation Reviews'] <= 10.0:
            return buy_SpecialBrand_reviews_less_10
        elif row['Variation Reviews'] <= 100.0:
            return buy_SpecialBrand_reviews_less_100
        else:
            return buy_SpecialBrand_reviews_more_100
    else:
        return 0.0

df_calcs['SpecialBrand Units to Buy'] = df_calcs.apply(SpecialBrand_units, axis=1)

#calculating stock to purchase before cases and before Amazon
def Units_to_Buy(row):
    sum_column = max(row['SpecialBrand Units to Buy'], row['Units To Buy for Normals'])
    result = max(0, sum_column - row['Total Inventory'])
    return result

df_calcs['Units to Buy Before Amazon'] = df_calcs.apply(Units_to_Buy, axis=1)

#Defining units to buy if Amazon is in the buybox
def amazon_check(row):
    if str(row['Buy Box Seller']).lower() == "amazon":
        return min(row['Units to Buy Before Amazon'], Replenish_units_to_buy_amazon_buy_box)
    else:
        return row['Units to Buy Before Amazon']
        
df_calcs['Units to Buy'] = df_calcs.apply(amazon_check, axis=1)

#calculate the expected profit
df_calcs['Expected Profit'] = df_calcs['Units to Buy'] * df_calcs['Profit']

#get the stores for the historic SKUs
df_stores = pd.read_excel("Historic SKU stores.xlsx", engine='openpyxl')
df_calcs = pd.merge(df_calcs, df_stores[['SKU', 'STORE']], on='SKU', how='left', validate='many_to_one')

#get the store names for the new SKUs
sku_to_analyse = df_calcs[(df_calcs['STORE'].isna() | (df_calcs['STORE'] == '')) & df_calcs['SKU'].str.contains("STR:", case=False)]
for idx in sku_to_analyse.index:
    match = re.search(r'STR:([^-]+)-', df_calcs.loc[idx, 'SKU'], re.I)
    if match:
        df_calcs.loc[idx, 'STORE'] = match.group(1)

#remove rows not neccessary for the analysis
df_calcs = df_calcs[df_calcs['Units to Buy'] != 0]
df_calcs = df_calcs.dropna(subset=['STORE'])
df_calcs['STORE'] = df_calcs['STORE'].str.lower()

#take the unique stores
unique_stores = df_calcs['STORE'].unique()

#create a new dataframe with the unique stores
df_replenish = pd.DataFrame({'STORE': unique_stores})   

#get the data for the replenish spreadsheet
df_replenish['Expected Profit'] = calculate_available_sum(df_replenish, df_calcs, 'STORE', 'STORE', 'Expected Profit')
df_replenish['Total CoG'] = calculate_available_sum(df_replenish, df_calcs, 'STORE', 'STORE', 'Total CoG')
df_replenish['Total Profit'] = calculate_available_sum(df_replenish, df_calcs, 'STORE', 'STORE', 'Total Profit')

#calculate the historic RoI
df_replenish['Historic RoI'] = round(df_replenish['Total Profit'] / df_replenish['Total CoG'], 4)

#rank columns
df_replenish['Rank Expected Profit'] = df_replenish['Expected Profit'].rank(ascending=False)
df_replenish['Rank Historic RoI'] = df_replenish['Historic RoI'].rank(ascending=False)
df_replenish['Total Rank'] = df_replenish['Rank Expected Profit'] + df_replenish['Rank Historic RoI']

#getting the final rank to prevent ties and sort it
df_replenish['Final Rank'] = df_replenish['Total Rank'].rank(method='min', ascending=True)
df_replenish = df_replenish.sort_values(by=['Final Rank', 'Rank Expected Profit'])

#delete soime columns which are not required
columns_to_delete = ['Expected Profit', 'Historic RoI', 'Rank Expected Profit', 'Rank Historic RoI', 'Total Rank', 'Final Rank']
df_replenish_final = df_replenish.drop(columns=columns_to_delete, errors='ignore')

# create the the new required columns
df_replenish_final[['Catalogue Type', 'Analysed?', 'Order', 'Payment', 'Extra']] = None

#saving the replenish file
df_replenish_final.to_excel('Replenish.xlsx', index=False)

