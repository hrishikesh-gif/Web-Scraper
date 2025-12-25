import requests
import pandas as pd
import os
import time
from openpyxl import load_workbook
from openpyxl.styles import Font, numbers
#this code is for specific filter like here it is material in that all the subfilters are extracted 

# ==============================
# CONFIGURATION
# ==============================

BASE_COLLECTION = "https://haloluxe.com/collections/shop-all"
FILTERS = [
    "Acrylic", "Corduroy", "Cotton", "Denim", "Gemstones", "Knit", "Lace",
    "Leather", "Linen", "Organza", "Pearl", "Ruching Fabric", "Satin",
    "Suede", "Tulle", "Tweed", "Vegan Leather", "Velvet"
]


HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) "
                  "Chrome/120.0 Safari/537.36"
}


# ==============================
# HELPER FUNCTIONS
# ==============================

def scrape_product_data(handle):
    """Fetch product info using Shopify JSON endpoint"""
    try:
        json_url = f"https://haloluxe.com/products/{handle}.json"
        r = requests.get(json_url, headers=HEADERS, timeout=10)
        if r.status_code != 200:
            return None
        data = r.json().get("product", {})
        name = data.get("title", "N/A")
        sku = "N/A"
        price = "N/A"
        if data.get("variants"):
            sku = data["variants"][0].get("sku", "N/A")
            price = data["variants"][0].get("price", "N/A")
        return name, sku, price
    except Exception:
        return None


def get_product_handles(filter_value):
    """Get product handles from a filtered collection page"""
    # Replace spaces and special chars for URL encoding
    encoded = filter_value.replace(" ", "+")
    url = f"{BASE_COLLECTION}?sort_by=manual&filter.p.m.custom.material_filter={encoded}"
    print(f"  🔍 Fetching products for filter: {filter_value}")
    r = requests.get(url, headers=HEADERS, timeout=10)
    if r.status_code != 200:
        print(f"  ⚠️  Failed to load {filter_value}")
        return []

    handles = []
    # Search for "/products/handle" patterns
    for part in r.text.split('"'):
        if "/products/" in part:
            handle = part.split("/products/")[-1].split('"')[0].split("?")[0].strip("/")
            if handle and handle not in handles:
                handles.append(handle)
    return list(set(handles))


# ==============================
# MAIN SCRAPER
# ==============================

def main():
    all_data = []
    seen_products = set()

    for filter_value in FILTERS:
        handles = get_product_handles(filter_value)
        print(f"  ➜ Found {len(handles)} products under {filter_value}")

        for handle in handles:
            result = scrape_product_data(handle)
            if result:
                name, sku, price = result
                all_data.append({
                    "Material": filter_value,
                    "Product Name": name,
                    "SKU": sku,
                    "Price": price
                })
            time.sleep(0.5)

    # Convert to DataFrame
    df = pd.DataFrame(all_data)

    # Save to Desktop
    desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    file_path = os.path.join(desktop, "haloluxe_shop_all_materialfilters.xlsx")
    df.to_excel(file_path, index=False)
    print(f"\n💾 Data saved to: {file_path}")

    # ==============================
    # FORMAT EXCEL (Bold duplicates + currency format)
    # ==============================
    wb = load_workbook(file_path)
    ws = wb.active

    # Apply USD currency format to Price column (D)
    for row in range(2, ws.max_row + 1):
        ws[f"D{row}"].number_format = numbers.FORMAT_CURRENCY_USD_SIMPLE

    # Detect duplicates by Product Name and make them bold
    name_col = [ws[f"B{row}"].value for row in range(2, ws.max_row + 1)]
    duplicates = {name for name in name_col if name_col.count(name) > 1}

    bold_font = Font(bold=True)
    for row in range(2, ws.max_row + 1):
        if ws[f"B{row}"].value in duplicates:
            for col in "ABCD":
                ws[f"{col}{row}"].font = bold_font

    wb.save(file_path)
    print("✨ Excel formatting applied (duplicates bold, price formatted).")
    print("✅ Scraping complete!")


if __name__ == "__main__":
    main()
