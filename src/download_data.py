"""Fetch the Olist CSVs used by this project.

The dataset is CC BY-NC-SA 4.0 (see DATA_LICENSE.md) and is not committed to the repo.
Run this once before build_dataset.py.
"""
import os
import urllib.request

BASE = ("https://huggingface.co/datasets/miminmoons/"
        "olist-ecommerce-for-delivery-and-review-prediction/resolve/main/data/")

FILES = [
    "olist_orders_dataset.csv",
    "olist_order_items_dataset.csv",
    "olist_order_payments_dataset.csv",
    "olist_order_reviews_dataset.csv",
    "olist_customers_dataset.csv",
    "olist_products_dataset.csv",
    "olist_sellers_dataset.csv",
    "product_category_name_translation.csv",
]

OUT = os.path.join(os.path.dirname(__file__), "..", "data", "raw")


def main():
    os.makedirs(OUT, exist_ok=True)
    for name in FILES:
        dest = os.path.join(OUT, name)
        if os.path.exists(dest) and os.path.getsize(dest) > 1000:
            print(f"skip {name} (already there)")
            continue
        print(f"fetch {name} ...")
        urllib.request.urlretrieve(BASE + name, dest)
    print("done ->", os.path.abspath(OUT))


if __name__ == "__main__":
    main()
