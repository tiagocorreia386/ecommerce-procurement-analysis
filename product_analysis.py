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
catalogue_path = 'Catalogue.xlsx'
try:
    df_catalogue = pd.read_excel(catalogue_path, engine='openpyxl')
except:
    df_catalogue = pd.read_csv(catalogue_path)
print(df_catalogue)


#delete duplicates, 0s and blanks of EAN column & price column
df_catalogue.drop_duplicates(subset=['EAN'], keep='first', inplace=True)
df_catalogue.dropna(subset=['EAN'], inplace=True)
df_catalogue = df_catalogue[df_catalogue['EAN'] != 0]
df_catalogue = df_catalogue[df_catalogue['EAN'] != ""]
df_catalogue.dropna(subset=['PRICE'], inplace=True)
df_catalogue = df_catalogue[df_catalogue['PRICE'] != 0]
df_catalogue = df_catalogue[df_catalogue['PRICE'] != ""]

#drop all eans with non-numeric characters
mask = df_catalogue['EAN'].notna() & df_catalogue['EAN'].astype(str).str.match('^\\d+$')
df_catalogue = df_catalogue[mask]
df_keepa_uncleaned = pd.read_excel('Market.xlsx', engine='openpyxl')
# delete duplicate ASINS
df_keepa_uncleaned = df_keepa_uncleaned.drop_duplicates(subset="ASIN", keep="first")

################################################################################################################################

# remove ASINS with duplicate EANS

# define the eans column and clean it
df_keepa_uncleaned['original_index'] = df_keepa_uncleaned.index
df_keepa_uncleaned['Product Codes: EAN'] = (
    df_keepa_uncleaned['Product Codes: EAN']
    .astype(str)  # Convert to string to avoid int/str mismatch
    .str.replace(" ", "")  # Remove spaces to prevent mismatches
    .str.split(',')
)

# explode the EANs
df_keepa_exploded = df_keepa_uncleaned.explode('Product Codes: EAN')

# filter the EANs
ean_counts = df_keepa_exploded['Product Codes: EAN'].value_counts()
duplicate_eans = ean_counts[ean_counts > 1].index
asin_to_remove = df_keepa_exploded[df_keepa_exploded['Product Codes: EAN'].isin(duplicate_eans)]['ASIN'].unique()
df_filtered = df_keepa_exploded[~df_keepa_exploded['ASIN'].isin(asin_to_remove)]

# put the dataframe back together
df_keepa = df_filtered.groupby('original_index').agg(
    lambda x: ', '.join(map(str, x)) if x.name == 'Product Codes: EAN' else x.iloc[0]
)

################################################################################################################################

# Function to check which asins are in different language than english
def should_buy(row):
    # Convert Title and Languages to lowercase for consistent comparison
    title_lower = row['Title'].lower()
    languages_lower = str(row['Languages']).lower()
    
    # Step 1: Check if Title contains "jigsaw", "puzzle"
    if any(keyword in title_lower for keyword in ['jigsaw', 'puzzle']):
        return True
    
    # Step 2: Check if Languages is empty or contains "englis"
    if languages_lower == '' or 'english' in languages_lower:
        return True
    
    # Step 3: If Languages contains "italian", do not buy
    if 'italian' in languages_lower:
        return False
    
    # Default case, buy if empty
    return True

# Applying the function to the dataframe
df_keepa['ShouldBuy'] = df_keepa.apply(should_buy, axis=1)
df_keepa = df_keepa[df_keepa['ShouldBuy'] == True]
df_keepa = df_keepa.drop(columns=['ShouldBuy'])
#defining the variables to calculate RoI
shipping_fee_per_kg = settings["product_analysis"]["shipping_fee_per_kg"]
uplift_if_no_FBA_sellers = settings["product_analysis"]["uplift_if_no_FBA_sellers"]
prep_center_fee = settings["product_analysis"]["prep_center_fee"]
fba_referral_fee_percent = settings["product_analysis"]["fba_referral_fee_percent"]
vat_percent = settings["product_analysis"]["vat_percent"]

#defining variables for tresholds 
profit_threshold = settings["product_analysis"]["profit_threshold"]
roi_threshold = settings["product_analysis"]["roi_threshold"]
min_reviews_to_buy = settings["product_analysis"]["min_reviews_to_buy"]
pack_keywords = settings["product_analysis"]["pack_keywords"]
backpack_keywords = settings["product_analysis"]["backpack_keywords"]
pack_price_check = settings["product_analysis"]["pack_price_check"]
max_CoG_to_purchase = settings["product_analysis"]["max_CoG_to_purchase"]
max_special_brand_CoG_to_purchase = settings["product_analysis"]["max_special_brand_CoG_to_purchase"]

#defining variables for initial units recommendations
days_to_cover = settings["product_analysis"]["days_to_cover"]
max_days_to_cover = settings["product_analysis"]["max_days_to_cover"]
NoSales_units_to_buy_amazon_buy_box = settings["product_analysis"]["NoSales_units_to_buy_amazon_buy_box"]
Replenish_units_to_buy_amazon_buy_box = settings["product_analysis"]["Replenish_units_to_buy_amazon_buy_box"]

#defining varaibles for 1st time purchases
NoSales_Less10Reviews_MinUnits = settings["product_analysis"]["NoSales_Less10Reviews_MinUnits"]
NoSales_Less10Reviews_MaxUnits = settings["product_analysis"]["NoSales_Less10Reviews_MaxUnits"]
NoSales_Less100Reviews_MinUnits = settings["product_analysis"]["NoSales_Less100Reviews_MinUnits"]
NoSales_Less100Reviews_MaxUnits = settings["product_analysis"]["NoSales_Less100Reviews_MaxUnits"]
NoSales_More100Reviews_MinUnits = settings["product_analysis"]["NoSales_More100Reviews_MinUnits"]
NoSales_More100Reviews_MaxUnits = settings["product_analysis"]["NoSales_More100Reviews_MaxUnits"]

#defining variables for replenish purchases
min_stock_to_hold = settings["product_analysis"]["min_stock_to_hold"]
qtt_sold_treshold = settings["product_analysis"]["qtt_sold_treshold"]

#defining variables for special_brand purchases
buy_SpecialBrand_reviews_less_10 = settings["product_analysis"]["buy_SpecialBrand_reviews_less_10"]
buy_SpecialBrand_reviews_less_100 = settings["product_analysis"]["buy_SpecialBrand_reviews_less_100"]
buy_SpecialBrand_reviews_more_100 = settings["product_analysis"]["buy_SpecialBrand_reviews_more_100"]

#defining variables for purchases of prodcuts w/o FBA sellers
buy_NoFBASellers_reviews_less_10 = settings["product_analysis"]["buy_NoFBASellers_reviews_less_10"]
buy_NoFBASellers_reviews_less_100 = settings["product_analysis"]["buy_NoFBASellers_reviews_less_100"]
buy_NoFBASellers_reviews_more_100 = settings["product_analysis"]["buy_NoFBASellers_reviews_more_100"]
#reading the files
df_sellerboard = pd.read_excel(sellerboard_path, engine='openpyxl')
df_inventory = pd.read_csv(inventory_path)
df_problem_brands = pd.read_excel('Brands to not purchase.xlsx', engine='openpyxl')

#create the asin column in the df_catalogue in order to match the data afterwards
df_keepa['Product Codes: EAN'] = df_keepa['Product Codes: EAN'].astype(str)
df_keepa['ASIN'] = df_keepa['ASIN'].astype(str)
df_catalogue['EAN'] = df_catalogue['EAN'].astype(str)

def canonical_ean(code):
    code = str(code).strip()
    if re.fullmatch(r'\d+\.0', code):
        code = code[:-2]
    if len(code) == 12 and code.isdigit():
        return '0' + code
    return code

market_codes = df_keepa['Product Codes: EAN'].map(
    lambda codes: {canonical_ean(code) for code in codes.split(',')}
)
asin_list = []
for ean in df_catalogue['EAN']:
    matching_row = df_keepa[market_codes.map(lambda codes: canonical_ean(ean) in codes)]
    if matching_row['ASIN'].nunique() == 1:
        asin_list.append(str(matching_row['ASIN'].iloc[0]))
    else:
        asin_list.append(None)

df_catalogue['ASIN'] = asin_list

#fill the CASE QUANTITY column with "1" if it doesnt exist
if 'CASE QUANTITY' not in df_catalogue.columns:
    df_catalogue['CASE QUANTITY'] = 1
else:
    pass

#fill in the Title column with "" if it doesnt exist
if 'TITLE' not in df_catalogue.columns:
    df_catalogue['TITLE'] = ""
else:
    pass

#grabbing the initial data
df_calcs = df_catalogue[['EAN', 'TITLE', 'PRICE', 'CASE QUANTITY', 'ASIN']].copy()

#renaming the title column to avoid confusion
df_calcs.rename(columns={'TITLE': 'CATALOGUE TITLE'}, inplace=True)

#grabbing the data needed from Keepa, defining the numeric variables & renaming the columns
df_keepa['ASIN'] = df_keepa['ASIN'].astype(str)
keepa_columns_to_merge = ['ASIN','Title', 'Package: Weight (g)', 'Buy Box: Current', 'Buy Box: 30 days avg.', 'Buy Box: 180 days avg.', 'Buy Box Seller', 'Sales Rank: Current', 
                          'Count of retrieved live offers: New, FBA', 'FBA Fees:', 'Sales Rank: Drops last 30 days', 'Sales Rank: Drops last 90 days', 'Count of retrieved live offers: New, FBM', 
                          'Sales Rank: Drops last 180 days', 'Reviews: Review Count', 'Brand', 'Reviews: Ratings - Format Specific', 'Variation ASINs']
df_calcs = pd.merge(df_calcs, df_keepa[keepa_columns_to_merge], on='ASIN', how='inner')

#delete duplicates, zeros, errors and blanks
df_calcs.drop_duplicates(subset=['ASIN'], keep='first', inplace=True)
df_calcs.dropna(subset=['ASIN'], inplace=True)
df_calcs = df_calcs[df_calcs['ASIN'] != 0]
df_calcs = df_calcs[df_calcs['ASIN'] != ""]

# No matched products: keep the original report layout and zero totals.
if df_calcs.empty:
    columns = ['EAN', 'ASIN', 'Amazon Title', 'CATALOGUE TITLE', 'CoG',
               'Break Even', 'Units to Buy', 'Case Quantity']
    with pd.ExcelWriter('Products_To_Buy.xlsx', engine='openpyxl') as writer:
        pd.DataFrame(columns=columns).to_excel(writer, index=False)
        sheet = writer.book.active
        sheet['M3'], sheet['N3'] = 'TOTAL COST WITH VAT', 0
        sheet['M4'], sheet['N4'] = 'TOTAL COST WITHOUT VAT', 0
    print('No matching products; empty purchase report generated.')
    sys.exit(0)

#renaming some columns
rename_columns = {'PRICE': 'CoG', 'CASE QUANTITY': 'Case Quantity', 'Package: Weight (g)' : 'Pkg Wght in Grams', 'Buy Box: Current' : 'Current Price', 'Title' : 'Amazon Title',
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

#checking if product is a pack
def pack_check(row):
    row_lower = row['Amazon Title'].lower()
    #checking if there is a number before or after x
    cond1 =  bool(re.search(r'\d+\s*x\s*\d+|\d+\s*x|\s*x\s*\d+', row_lower))
    #check if the title contains the bundle words
    cond2_pack = any(pack_keyword in row_lower for pack_keyword in pack_keywords)
    #check if the title contains the backpack words
    cond2_backpack = any(backpack_keyword in row_lower for backpack_keyword in backpack_keywords)
    #check selling price greater than pack condition
    cond3 = row['Selling Price'] > row['CoG'] * pack_price_check
    #conditions check
    initial_condtion = cond1 or cond2_pack
    second_condtion = initial_condtion and  cond3
    final_condition = second_condtion and not cond2_backpack
    return final_condition

df_calcs['Pack Check'] = df_calcs.apply(pack_check, axis=1)

#checking if a product is a special_brand
df_calcs['SpecialBrand Check'] = df_calcs['Amazon Title'].str.contains(settings["product_analysis"]["special_brand"], case=False) | df_calcs['Brand'].str.contains(settings["product_analysis"]["special_brand"], case=False)

#checking if the product is a problematic brand
def check_problematic_brands(title, brands):
    for brand in brands:
        if brand.lower() in title.lower():
            return True
    return False

df_calcs['Problematic Brand'] = df_calcs['Amazon Title'].apply(lambda x: check_problematic_brands(x, df_problem_brands['Brands']))

#check if the listing is search suppressed
def search_supressed(row):
    total_sellers = row["Number of FBM Sellers"] + row['Number of FBA Sellers']
    return total_sellers > 0.0 and row['Current Sales Rank'] == 0

df_calcs['Search Supressed'] = df_calcs.apply(search_supressed, axis=1)

#checking if product is whithin buying parameters
def buying_parameters(row):
    roi_check = row['RoI'] > roi_threshold
    profit_check = row['Profit'] > profit_threshold
    reviews_check = row['Variation Reviews'] > min_reviews_to_buy
    pack_check = not row['Pack Check']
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
    
    return roi_check and profit_check and reviews_check and pack_check and cog_check and stock_sales_check and historical_profit_check and search_suppressed_check and problematic_brand_check

df_calcs['Within Buying Parameters'] = df_calcs.apply(buying_parameters, axis=1)

#calculation initial recommended units to purchase
def initial_recommended_units(row):
    if row['Total Inventory'] > 0 and row['Total Units Sold'] == 0:
        return 0.0
    else:
        return math.ceil(row['Sales Velocity'] / ((row['Number of FBA Sellers']) + 1) * days_to_cover * row['Variation Reviews'] / max(1.0, row['Number of Reviews']))

df_calcs['Initial Recommended Units'] = df_calcs.apply(initial_recommended_units, axis=1)

#defining the units to buy - first time or replenish - regular products
def purchase_units(row):
           
    if row['Within Buying Parameters'] == False: #do not purchase anything if outside buying parameters
        return 0.0

    else:
        
        if row['Total Units Sold'] == 0:  #first time purchase condition to define minimums and maximums

            if row['Variation Reviews'] <= 10.0:
                min_units = NoSales_Less10Reviews_MinUnits
                max_units = NoSales_Less10Reviews_MaxUnits
            elif row['Variation Reviews'] <= 100.0:
                min_units = NoSales_Less100Reviews_MinUnits
                max_units = NoSales_Less100Reviews_MaxUnits
            else:
                min_units = NoSales_More100Reviews_MinUnits
                max_units = NoSales_More100Reviews_MaxUnits
        
        else:   #replenish condition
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

#defining units to buy for products without FBA sellers 
def NoFBASellers_units(row):
    if row['Number of FBA Sellers'] == 0.0 and row['Within Buying Parameters']:
        if row['Variation Reviews'] <= 10.0:
            return buy_NoFBASellers_reviews_less_10
        elif row['Variation Reviews'] <= 100.0:
            return buy_NoFBASellers_reviews_less_100
        else:
            return buy_NoFBASellers_reviews_more_100
    else:
        return 0.0
    
df_calcs['No FBA Sellers Units to Buy'] = df_calcs.apply(NoFBASellers_units, axis=1)

#defining stock to buy for special brand & products with no FBA sellers
df_calcs['Units To Buy For Specials'] = df_calcs['No FBA Sellers Units to Buy'] + df_calcs['SpecialBrand Units to Buy']

#calculating stock to purchase before cases and before Amazon
def Units_to_Buy(row):
    sum_column = max(row['Units To Buy For Specials'], row['Units To Buy for Normals'])
    result = max(0, sum_column - row['Total Inventory'])
    return result

df_calcs['Units to Buy Before Cases & Before Amazon'] = df_calcs.apply(Units_to_Buy, axis=1)

#Defining units to buy if Amazon is in the buybox
def amazon_check(row):
    if str(row['Buy Box Seller']).lower() == "amazon":

        if row['Total Units Sold'] == 0:
            return min(row['Units to Buy Before Cases & Before Amazon'], NoSales_units_to_buy_amazon_buy_box)
        else:
            return min(row['Units to Buy Before Cases & Before Amazon'], Replenish_units_to_buy_amazon_buy_box)
    else:
        return row['Units to Buy Before Cases & Before Amazon']
        
df_calcs['Units to Buy Before Cases'] = df_calcs.apply(amazon_check, axis=1)

#define the max sotck to purchase for cases
def max_stock(row):
    if str(row['Buy Box Seller']).lower() == "amazon":
        if row['Total Units Sold'] == 0:
            return max_days_to_cover / days_to_cover * NoSales_units_to_buy_amazon_buy_box
        else:
            return max_days_to_cover / days_to_cover * Replenish_units_to_buy_amazon_buy_box
    else:
        return math.ceil(row['Sales Velocity'] / (row['Number of FBA Sellers'] + 1.0) * max_days_to_cover * row['Variation Reviews'] / max(1.0, row['Number of Reviews']))

df_calcs['Max Stock'] = df_calcs.apply(max_stock, axis=1)

#define the final units to buy
def case_units(row):
    if row['Units to Buy Before Cases'] <= 0:
        return 0.0
    if row['Case Quantity'] == 1.0:
        return row['Units to Buy Before Cases'] 
    else:
        if row['Case Quantity'] > row['Max Stock'] or not row['Within Buying Parameters']:
            return 0.0
        else:
            return min(max(row['Units to Buy Before Cases'], row['Case Quantity']), row['Case Quantity'] * max(1.0, int(row['Units to Buy Before Cases'] / row['Case Quantity'])))
 
df_calcs['Units to Buy'] = df_calcs.apply(case_units, axis=1)

# final check on sales rank


# remove the products that we are not going to buy
df_calcs = df_calcs[df_calcs['Units to Buy'] != 0]

#calcualting the total cost of the products to buy
df_calcs['Total Cost'] = df_calcs['CoG'] * df_calcs['Units to Buy']
total_cost = df_calcs['Total Cost'].sum()

#defining Break even
def find_break_even_price(row):
    if 1 / (1 + vat_percent) <= fba_referral_fee_percent:
        raise ValueError('Break-even price is undefined for these fee settings.')
    selling_price = row['CoG']
    profit = (selling_price - row['CoG']) / (1 + vat_percent) - selling_price * fba_referral_fee_percent - row['FBA Prep Fee'] - prep_center_fee - row['Shipping Fee']
    while profit < 0:
        selling_price += 0.01
        profit = (selling_price - row['CoG']) / (1 + vat_percent) - selling_price * fba_referral_fee_percent - row['FBA Prep Fee'] - prep_center_fee - row['Shipping Fee']
    return round(selling_price, 2)

df_calcs['Break Even'] = df_calcs.apply(find_break_even_price, axis=1)

#saving the units to buy file
df_purchase = df_calcs[['EAN', 'ASIN', 'Amazon Title', 'CATALOGUE TITLE', 'CoG', 'Break Even', 'Units to Buy', 'Case Quantity']]
df_purchase = df_purchase.sort_values(by='Units to Buy')
purchase_path = 'Products_To_Buy.xlsx'
df_purchase.to_excel('Products_To_Buy.xlsx', index=False)

#save the total cost in the file
with pd.ExcelWriter(purchase_path, engine='openpyxl', mode='a') as writer:
    workbook = writer.book
    sheet = workbook.active
    sheet['M3'] = 'TOTAL COST WITH VAT'
    sheet['M4'] = 'TOTAL COST WITHOUT VAT'
    sheet['N3'] = total_cost
    sheet['N4'] = round(total_cost / (1 + vat_percent), 2)

