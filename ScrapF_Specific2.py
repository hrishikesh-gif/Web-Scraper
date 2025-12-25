import requests
import pandas as pd
import os
import re
import time
import urllib.parse
from openpyxl import load_workbook
from openpyxl.styles import Font, numbers
#this code is for specific filter like here it is age group in that all the subfilters are extracted 
# =====================================
# CONFIGURATION
# =====================================

BASE_URL = ("https://haloluxe.com/collections/shop-all?"
            "sort_by=manual&filter.p.m.custom.material_filter={}"
            "&filter.v.price.gte=&filter.v.price.lte=#")

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0 Safari/537.36"
    )
}

MATERIAL_FILTERS = [
    "Acrylic", "Corduroy", "Cotton", "Denim", "Gemstones", "Knit", "Lace",
    "Leather", "Linen", "Organza", "Pearl", "Ruching Fabric", "Satin",
    "Suede", "Tulle", "Tweed", "Vegan Leather", "Velvet"
]


# =====================================
# HELPER FUNCTIONS
# =====================================

def get_product_links(page_url):
    """Extract product links from a filter page."""
    try:
        res = requests.get(page_url, headers=HEADERS, timeout=10)
        if res.status_code != 200:
            print(f"⚠️  Failed to load: {page_url}")
            return []
        html = res.text
        # Extract product URLs in Shopify JSON-LD/HTML
        links = re.findall(r'"url":"(\/products\/[^"]+)"', html)
        full_links = ["https://haloluxe.com" + l.replace("\\u0026", "&") for l in links]
        return list(set(full_links))
    except Exception as e:
        print(f"❌ Error fetching product links: {e}")
        return []


def scrape_product_json(product_url):
    """Fetch product details from the Shopify JSON endpoint."""
    try:
        handle = product_url.split("/products/")[-1].split("?")[0]
        json_url = f"https://haloluxe.com/products/{handle}.json"
        res = requests.get(json_url, headers=HEADERS, timeout=10)
        if res.status_code != 200:
            return None

        data = res.json().get("product", {})
        name = data.get("title", "N/A")

        sku = "N/A"
        price = "N/A"
        if "variants" in data and data["variants"]:
            sku = data["variants"][0].get("sku", "N/A") or "N/A"
            price = data["variants"][0].get("price", "N/A") or "N/A"

        return {
            "Product Name": name,
            "SKU": sku,
            "Price": price
        }
    except Exception as e:
        print(f"❌ Error scraping {product_url}: {e}")
        return None


# =====================================
# MAIN SCRAPER
# =====================================

def main():
    all_data = []

    for material in MATERIAL_FILTERS:
        print(f"\n🧵 Scraping Material: {material}")
        safe_material = urllib.parse.quote(material)
        url = BASE_URL.format(safe_material)

        product_links = get_product_links(url)
        print(f"   → Found {len(product_links)} products")

        for link in product_links:
            data = scrape_product_json(link)
            if data:
                data["Material"] = material
                all_data.append(data)
            time.sleep(0.8)  # polite delay

    if not all_data:
        print("\n⚠️ No data collected. Check site structure or filter names.")
        return

    df = pd.DataFrame(all_data)
    df = df[["Material", "Product Name", "SKU", "Price"]]

    # Save to Desktop
    desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
    file_path = os.path.join(desktop_path, "haloluxe_shop_all_materials.xlsx")
    df.to_excel(file_path, index=False)

    # Apply USD formatting + Bold duplicates
    wb = load_workbook(file_path)
    ws = wb.active

    # Detect duplicate products by Product Name
    product_names = [ws[f"B{row}"].value for row in range(2, ws.max_row + 1)]
    duplicates = {name for name in product_names if product_names.count(name) > 1}

    for row in range(2, ws.max_row + 1):
        product_cell = ws[f"B{row}"]
        if product_cell.value in duplicates:
            product_cell.font = Font(bold=True)
        ws[f"D{row}"].number_format = numbers.FORMAT_CURRENCY_USD_SIMPLE

    wb.save(file_path)
    print(f"\n✅ Scraping complete! File saved at: {file_path}")


# =====================================
# RUN
# =====================================

if __name__ == "__main__":
    main()
