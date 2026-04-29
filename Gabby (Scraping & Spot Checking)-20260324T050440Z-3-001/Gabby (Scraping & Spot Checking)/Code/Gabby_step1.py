from urllib.request import Request, urlopen
from bs4 import BeautifulSoup
import pandas as pd
import os
import time

BASE_URL = "https://gabby.com"  # ✅ Fixed: match the collection domain

COLLECTION_URLS = [
    "https://gabby.com/pillows-rugs/rugs/performance-rugs",
    #"https://gabriellawhite.com/collections/indoor-storage?sort_by=manual"
]

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) "
                  "Chrome/120.0.0.0 Safari/537.36"
}

products = []

for collection_url in COLLECTION_URLS:
    page = 1
    while True:
        if page == 1:
            url = collection_url
        else:
            # ✅ Fixed: use ? if no query string exists, & if it does
            separator = "&" if "?" in collection_url else "?"
            url = f"{collection_url}{separator}page={page}"

        print(f"Scraping page {page}: {url}")

        try:
            req = Request(url, headers=HEADERS)
            html = urlopen(req, timeout=20).read()
        except Exception as e:
            print("Request failed:", e)
            break

        soup = BeautifulSoup(html, "html.parser")
        items = soup.find_all("li", class_="group/product-card")

        if not items:
            print("No more products found.")
            break

        for item in items:
            product_name = ""
            product_url = ""
            image_url = ""

            # Product name & URL
            h3 = item.find("h3")
            if h3:
                a = h3.find("a", href=True)
                if a:
                    product_name = a.get_text(strip=True)
                    product_url = BASE_URL + a["href"]

            # Image URL (fallback chain)
            img = item.find("img")
            if img:
                image_url = (
                    img.get("data-src")
                    or img.get("src")
                    or img.get("srcset", "").split(" ")[0]
                )
                if image_url and image_url.startswith("//"):
                    image_url = "https:" + image_url

            if product_name and product_url and image_url:
                products.append({
                    "Source": product_url,
                    "Image URL": image_url,
                    "Product Name": product_name,
                })

        page += 1
        time.sleep(1)

# Save to Excel
df = pd.DataFrame(products)

file_name = "Rugs.xlsx"
current_folder = os.path.dirname(os.path.abspath(__file__))
file_path = os.path.join(current_folder, file_name)

df.to_excel(file_path, index=False)

print("\n✅ Scraping completed successfully")
print(f"Total products scraped: {len(products)}")
print(f"File saved at: {file_path}")