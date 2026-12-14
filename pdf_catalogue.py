import argparse
import os
import re
import pdfplumber
import pandas as pd


def read_catalogues(folder_path):
    # Get all files in the folder
    files = sorted((f for f in os.listdir(folder_path) if f.lower().endswith('.pdf') and os.path.isfile(os.path.join(folder_path, f))), key=lambda f: (bool(re.search(r' \(\d+\)$', os.path.splitext(f)[0])), f))

    # Get file paths
    file_paths = [os.path.join(folder_path, f) for f in files]

    # Create a set of base names (without the "(1)", "(2)", etc.)
    base_names = set()
    filtered_paths = []

    for path in file_paths:
        filename = os.path.basename(path)
        base_name = re.sub(r' \(\d+\)$', '', os.path.splitext(filename)[0])  # Remove "(1)", "(2)", etc.
    
        if base_name not in base_names:
            base_names.add(base_name)
            filtered_paths.append(path)

    # file_paths now contains only unique base names
    file_paths = filtered_paths

    # Count files
    file_count = len(file_paths)

    # main loop to get the data
    catalogues = {}
    for i in range(1,file_count+1):

        # Open the PDF
        with pdfplumber.open(file_paths[i - 1]) as pdf:
            all_data = []  # Store all extracted table data
            header = None  # Store header row

            for page in pdf.pages:
                table = page.extract_table()
            
                if table:
                    for row in table:
                        if row and "Part Code" in row[0]:  # Find the correct header
                            header = row  # Set this row as the header
                        elif header:  # Only add rows after finding the header
                            all_data.append(row)

        # Convert to DataFrame, keeping all rows (including blanks)
        df = pd.DataFrame(all_data, columns=header)

        # Fill any completely empty cells with NaN (optional)
        df = df.map(lambda x: x if x != "" else None)

        # Remove rows where 'Part Code' is None (NaN)
        df = df.dropna(subset=['Part Code'])

        # save the data frame into a global name
        catalogues[f"df_catalogue_{i}"] = df

    #Have all the catalogues into one df 
    df_catalogue_full = pd.DataFrame()
    for i in range(1,file_count+1):
        df = catalogues[f"df_catalogue_{i}"]
        df_catalogue_full = pd.concat([df_catalogue_full, df], ignore_index=True)

    # Convert to numeric some columns
    df_catalogue_full['Trade Price'] = df_catalogue_full['Trade Price'].replace({'£': '', ',': ''}, regex=True).astype(float)
    df_catalogue_full['Retail Price'] = df_catalogue_full['Retail Price'].replace({'£': '', ',': ''}, regex=True).astype(float)
    return df_catalogue_full


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Extract tables from local PDF catalogues")
    parser.add_argument("folder")
    parser.add_argument("output")
    args = parser.parse_args()
    read_catalogues(args.folder).to_excel(args.output, index=False, engine="openpyxl")
