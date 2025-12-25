import requests
from bs4 import BeautifulSoup
import pandas as pd
import os
import re
import time
from openpyxl import load_workbook
from openpyxl.styles import numbers
#this code can scrape through array of multiple category of links in one go  

# ==============================
# CONFIGURATION
# ==============================
COLLECTION_URLS = [
    "https://haloluxe.com/collections/valentines-day?page={}",
    "https://haloluxe.com/collections/wedding?page={}",
    "https://haloluxe.com/collections/parties?page={}",
    "https://haloluxe.com/collections/school?page={}",
    "https://haloluxe.com/collections/everyday-wear?page={}",
    "https://haloluxe.com/collections/gift?page={}"
]


HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) "
                  "Chrome/120.0 Safari/537.36"
}

# ==============================
# HELPER FUNCTIONS
# ==============================

def get_category_from_url(url):
    """Extract category name from collection URL"""
    match = re.search(r'collections/([^?]+)', url)
    if match:
        raw = match.group(1)
        raw = raw.replace("view-all-", "")  # remove "view-all-"
        return raw.replace("-", " ").title()
    return "Unknown"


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


def scrape_product_data(product_url, category):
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
            "Category": category,
            "Product Name": name,
            "SKU": sku,
            "Price": price
        }

    except Exception as e:
        print(f"❌ Error scraping {product_url}: {e}")
        return None


# ==============================
# MAIN SCRAPER
# ==============================

def scrape_collection(base_url):
    """Scrape all products for a given collection URL."""
    category = get_category_from_url(base_url)
    print(f"\n🚀 Scraping category: {category}")
    all_data = []
    page = 1

    while True:
        page_url = base_url.format(page)
        product_links = get_product_links(page_url)
        print(f"  Page {page}: Found {len(product_links)} products")

        if not product_links:
            print(f"✅ Finished category: {category}")
            break

        for link in product_links:
            data = scrape_product_data(link, category)
            if data:
                all_data.append(data)
            time.sleep(1)  # avoid hitting too fast

        page += 1

    # Save to Excel for this category
    if all_data:
        df = pd.DataFrame(all_data)
        desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")

        # Safe filename (replace spaces with underscores)
        file_name = f"haloluxe_{category.lower().replace(' ', '_')}.xlsx"
        file_path = os.path.join(desktop_path, file_name)

        df.to_excel(file_path, index=False)

        # Apply USD currency formatting
        wb = load_workbook(file_path)
        ws = wb.active
        for row in range(2, ws.max_row + 1):
            ws[f"D{row}"].number_format = numbers.FORMAT_CURRENCY_USD_SIMPLE
        wb.save(file_path)

        print(f"💾 Saved: {file_path}")
    else:
        print(f"⚠️ No products found for {category}")


def main():
    for url in COLLECTION_URLS:
        scrape_collection(url)

    print("\n🎉 All collections scraped successfully! Each saved separately on Desktop.")


if __name__ == "__main__":
    main()
