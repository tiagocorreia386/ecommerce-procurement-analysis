import argparse
import pandas as pd


def available_products(df_download):
    # Keep only the required columns
    df_catalogue = df_download[["product_id", "sku", "dealer_price", "available_stock"]]

    # Convert available_stock to numeric (forcing errors to NaN)
    df_catalogue["available_stock"] = pd.to_numeric(df_catalogue["available_stock"], errors="coerce")

    # Remove rows where available_stock is NaN, zero, or empty
    df_catalogue = df_catalogue.dropna(subset=["available_stock"])  # Remove NaN values
    df_catalogue = df_catalogue[df_catalogue["available_stock"] > 0]  # Keep only positive stock

    # Find rows where sku contains non-numeric characters
    df_catalogue = df_catalogue[df_catalogue["sku"].str.match(r"^\d+$", na=False)] # Keep only purely numeric EANs
    return df_catalogue


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Filter a local supplier stock export")
    parser.add_argument("source")
    parser.add_argument("output")
    args = parser.parse_args()
    df_download = pd.read_csv(args.source, sep=";", dtype={"sku": "string"})
    available_products(df_download).to_csv(args.output, index=False)
