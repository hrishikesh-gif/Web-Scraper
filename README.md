# 🕷️ Web Scraper for Content Management Team

An **automated Python-based web scraping solution** developed to extract accurate product data from client websites and export it into structured Excel reports.
This tool eliminates manual data collection, reduces errors, and speeds up daily content operations.

---

## 📌 Project Overview

The **Web Scraper for Content Management Team** automates the extraction of product details such as **product name, SKU, price, and category** from Shopify-based websites.
Different scraper scripts are available to handle **specific use cases**, such as price-only extraction, category-specific scraping, or multi-collection scraping.

The tool is currently used as an **internal automation utility** for daily reporting and content updates.

---

## ✨ Features

* Automated web scraping using Python
* Multiple scraper scripts for different requirements
* Page-by-page scraping until the last page
* Category detection from URLs
* SKU and price extraction using Shopify JSON endpoints
* Excel report generation with formatting
* Duplicate product detection and handling
* Support for multiple collections and filters
* Fast and reusable data extraction workflow

---

## 🧠 Tech Stack

* **Language:** Python
* **Libraries:**

  * `requests`
  * `BeautifulSoup`
  * `pandas`
  * `openpyxl`
* **Platform:** Local machine (Windows)
* **Data Source:** Shopify public product JSON endpoints

---

## 📂 Project Structure

```text
├── README.md
├── scrap_Wprice.py        # Scraper for price-specific extraction
├── ScrapF_Specific1.py    # Scraper for specific collection/filter (v1)
├── ScrapF_Specific2.py    # Scraper for specific collection/filter (v2)
├── ScrapFMultiple.py      # Scraper for multiple collections
├── ScrapWPrice.py         # Price-based scraping with formatting
├── test.py                # Testing / validation script
└── Web Scraper Project Report.docx
```

> ℹ️ Multiple scraper files exist to support different client or collection requirements.

---

## ⚙️ Installation (Step-by-Step)

### 1️⃣ Clone the repository

```bash
git clone https://github.com/your-username/web-scraper.git
cd web-scraper
```

### 2️⃣ Create a virtual environment (recommended)

```bash
python -m venv venv
source venv/binactivate        # Windows: venv\Scripts\activate
```

### 3️⃣ Install dependencies

```bash
pip install requests beautifulsoup4 pandas openpyxl
```

---

## ▶️ Running the Scraper

Run the script based on your requirement:

### Example commands

```bash
python scrap_Wprice.py
```

```bash
python ScrapFMultiple.py
```

```bash
python ScrapF_Specific1.py
```

📁 **Output:**
Excel files are generated automatically and saved locally with proper formatting.

---

## 📘 Usage Instructions

1. Choose the appropriate scraper file based on your use case:

   * **Price-only scraping**
   * **Single collection scraping**
   * **Multiple collection scraping**
2. Run the selected Python script.
3. The scraper will:

   * Navigate all pages automatically
   * Extract product details
   * Detect categories
   * Remove or highlight duplicates
4. A formatted Excel report is generated and saved locally.

---

## 📊 Output Data Fields

The generated Excel files typically include:

* Category
* Product Name
* SKU
* Price (USD)

---

## ⚡ Performance Metrics

| Process            | Time           |
| ------------------ | -------------- |
| Manual extraction  | 1 – 1.75 hours |
| Automated scraping | 4 – 5 minutes  |

✔️ Each run can generate:

* 8–9 Excel sheets
* 250–350 products per sheet

---

## 🔐 Security & Privacy

* No authentication required
* No credentials stored
* No personal or user data handled
* Uses publicly accessible website data only

---

## ⚠️ Limitations

* Website structure changes may require code updates
* High request frequency may cause rate limiting
* Designed primarily for Shopify-based websites

---

## 🔮 Future Improvements

* Scheduled or automated scraping
* Stock availability extraction
* Discount and offer scraping
* Central configuration for multiple websites

---

## 🤝 Contributing (Optional)

Contributions are welcome:

1. Fork the repository
2. Create a feature branch
3. Commit your changes
4. Open a pull request

---

## 📄 License

This project is intended for **internal organizational use**.
Third-party libraries are subject to their respective licenses.

---

## 👤 Contributors & Acknowledgements

**Hrishikesh Tayade**

* Design
* Development
* Testing

**Content Management Team**

* Requirements
* Validation

---

## 📚 References

* Shopify Product JSON Documentation
* Python Requests Documentation
* BeautifulSoup Documentation
* Pandas Documentation

---


