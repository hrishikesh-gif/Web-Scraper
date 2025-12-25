import requests
from bs4 import BeautifulSoup
import pandas as pd
import os
import re
import time
from openpyxl import load_workbook
from openpyxl.styles import numbers
# this code can scrap label name sku and price 

BASE_URL = "https://haloluxe.com/collections/halo-baby?page={}"

# Fake browser headers (Shopify sometimes blocks bots without this)
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) "
                  "Chrome/120.0 Safari/537.36"
}


def get_category_from_url(url):
    """Extract category name from collection URL"""
    match = re.search(r'collections/([^?]+)', url)
    if match:
        raw = match.group(1)
        raw = raw.replace("view-all-", "")  # remove "view-all-"
        return raw.replace("-", " ").title()
    return "Unknown"


CATEGORY = get_category_from_url(BASE_URL)


def get_product_links(page_url):
    """Extract all product links from a listing page."""
    try:
        response = requests.get(page_url, headers=HEADERS, timeout=10)
        if response.status_code != 200:
            return []
        soup = BeautifulSoup(response.text, "html.parser")
        product_cards = soup.select("div.product-card a.product-card-link")
        links = ["https://haloluxe.com" + card["href"] for card in product_cards if card.get("href")]
        return list(set(links))  # remove duplicates
    except Exception as e:
        print(f"Error fetching {page_url}: {e}")
        return []


def scrape_product_data(product_url):
    """Fetch product name, SKU & Price using Shopify JSON endpoint."""
    try:
        handle = product_url.split("/products/")[-1]
        json_url = f"https://haloluxe.com/products/{handle}.json"

        for attempt in range(3):  # retry up to 3 times
            try:
                response = requests.get(json_url, headers=HEADERS, timeout=10)
                if response.status_code == 200:
                    break
                time.sleep(2)
            except Exception as e:
                if attempt == 2:
                    raise e
                time.sleep(2)

        data = response.json().get("product", {})
        name = data.get("title", "N/A")

        sku = "N/A"
        price = "N/A"
        if "variants" in data and data["variants"]:
            sku = data["variants"][0].get("sku", "N/A") or "N/A"
            price = data["variants"][0].get("price", "N/A") or "N/A"

        return {
            "Category": CATEGORY,
            "Product Name": name,
            "SKU": sku,
            "Price": price
        }

    except Exception as e:
        print(f"❌ Error scraping {product_url}: {e}")
        return None


def main():
    all_data = []
    page = 1

    while True:
        page_url = BASE_URL.format(page)
        product_links = get_product_links(page_url)

        print(f"Scraping page {page}... Found {len(product_links)} products")

        if not product_links:
            print("No more products. Scraping finished.")
            break

        for link in product_links:
            data = scrape_product_data(link)
            if data:
                all_data.append(data)
            time.sleep(1)  # avoid hitting too fast

        page += 1

    df = pd.DataFrame(all_data)

    # Save to Desktop
    desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
    file_path = os.path.join(desktop_path, "haloluxe_baby.xlsx")
    df.to_excel(file_path, index=False)

    # Apply USD currency formatting to Price column
    wb = load_workbook(file_path)
    ws = wb.active
    for row in range(2, ws.max_row + 1):  # skip header row
        ws[f"D{row}"].number_format = numbers.FORMAT_CURRENCY_USD_SIMPLE
    wb.save(file_path)

    print(f"✅ Data saved to {file_path}")


if __name__ == "__main__":
    main()
