import time
import pandas as pd
import unicodedata
import re
from DrissionPage import ChromiumPage, ChromiumOptions, Chromium
from playwright.async_api import async_playwright
from playwright_stealth import Stealth

# -------- CONFIG --------
INPUT_FILE = r"E:\uberits_automation\input\Coffee_instock_cc_2025_11_12 (2).xlsx"        # input Excel
OUTPUT_FILE = r"E:\uberits_automation\output\test.xlsx"                              # Where you get output
URL_COLUMN = "product_url"                                                           # column containing website URLs
VALUE_COLUMN = "product_name"                                                        # column containing values to check
WAIT_TIME = 0                                                                        # seconds to wait for page load

#----------------------------------------------------------------------------------------------------------------------#

def normalizeBrowser(text):
    """Normalize text for comparison with special number handling"""

    # Handle numbers
    if isinstance(text, float):
        # Check if float has no fractional part (e.g., 12.0, 45.00)
        if text.is_integer():
            text = str(int(text))        # Convert to int → string
        else:
            text = str(text)             # Keep as proper float string
        return text

    if isinstance(text, int):
        return str(text)

    # Handle non-string input
    if not isinstance(text, str):
        return ""

    # Normalize string
    text = text.strip().lower()
    text = unicodedata.normalize("NFKD", text)
    text = re.sub(r"\s+", " ", text)
    return text

def normalizeExcel(text):
    """Normalize text for comparison with special number handling"""

    # Handle numbers
    if isinstance(text, float):
        # Check if float has no fractional part (e.g., 12.0, 45.00)
        if text.is_integer():
            text = str(int(text))        # Convert to int → string
        else:
            text = str(text)             # Keep as proper float string
        return text

    if isinstance(text, int):
        return str(text)

    # Handle non-string input
    if not isinstance(text, str):
        return ""

    # Normalize string
    text = text.strip().lower()
    text = unicodedata.normalize("NFKD", text)
    return text

def fetch_response(tab, url):
    tab.get(url)
    print("Created by | MASTER MANAV 🤓 | Helped by | Vaibhav Solanki 😎 | Co-founder | Megh prajapati 🦁 |")
    data = tab.html
    return data

def process_excel():
    options = ChromiumOptions().auto_port()
    options.headless(False)
    options.incognito(True)
    options.set_argument("--no-sandbox")
    options.set_argument("--disable-setuid-sandbox")
    options.set_argument("--disable-web-security")
    options.set_argument("--disable-web-security")
    options.set_argument("--ignore-certificate-errors")
    options.set_argument("--start-maximized")
    page = ChromiumPage(addr_or_opts=options)

    df = pd.read_excel(INPUT_FILE)
    results = []
    cache = {}  # cache page text so each URL loads once

    for idx, row in df.iterrows():
        url = str(row.get(URL_COLUMN, "")).strip()
        value = normalizeExcel(row.get(VALUE_COLUMN, ""))

        print(f"\n🔎 Row {idx+1}: Searching '{value}' in {url}")

        if not url:
            status = "⚠️ Blank URL"
        elif not value:
            status = "⚠️ Blank Value"
        else:
            # if url not in cache:
            page.clear_cache()
            cache[url] = fetch_response(page, url)

            page_text = normalizeBrowser(cache[url])
            if not page_text:
                status = "❌ Could not fetch page"
            elif value in page_text:
                status = "✅ Found"
            else:
                status = "❌ Not Found"

        print(f"➡️ Result: {status}")
        results.append({
            "row": idx + 1,
            "url_checked": url,
            "value_searched": row.get(VALUE_COLUMN, ""),
            "status": status
        })
        time.sleep(WAIT_TIME)
        # tab.close()
    else:
        page.close()
        output_df = pd.DataFrame(results)
        output_df.to_excel(OUTPUT_FILE, index=False)
        print(f"\n📄 Report saved to {OUTPUT_FILE}")

if __name__ == "__main__":
    startTime = time.time()
    process_excel()
    print("Time Taken : ", time.time() - startTime)
