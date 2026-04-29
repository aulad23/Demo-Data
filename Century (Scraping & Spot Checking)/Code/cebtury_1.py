import requests
from bs4 import BeautifulSoup
import pandas as pd
import os

# ================== CONFIG ==================
BASE_URL = "https://shop.centuryfurniture.com/collections/all?filter.v.price.gte=&filter.v.price.lte=&filter.p.product_type=Credenzas"
PARAMS = {
    "filter.p.product_type": "",
    "sort_by": "title-ascending"
}
TOTAL_PAGES =3

DOWNLOAD_PATH = "century_Cabinets.xlsx"
# ============================================

all_products = []

for page in range(1, TOTAL_PAGES + 1):  # page 1 থেকে 13
    print(f"\n🔎 Scraping page {page} ...")
    PARAMS["page"] = page
    response = requests.get(BASE_URL, params=PARAMS)
    if response.status_code != 200:
        print(f"❌ Failed to fetch page {page}")
        continue

    soup = BeautifulSoup(response.text, "lxml")

    # প্রতিটি product wrapper = div যার মধ্যে link + image থাকে
    product_wrappers = soup.find_all("div", class_="card-wrapper")
    for wrapper in product_wrappers:
        # Product link + name
        a_tag = wrapper.find("a", {"id": lambda x: x and "CardLink" in x})
        if not a_tag:
            continue
        product_name = a_tag.get_text(strip=True)
        product_url = "https://shop.centuryfurniture.com" + a_tag.get("href")

        # Image বের করা
        img_tag = wrapper.find("img")
        image_url = None
        if img_tag and img_tag.has_attr("srcset"):
            srcset_url = img_tag["srcset"].split(",")[0].strip().split(" ")[0]
            image_url = "https:" + srcset_url.split("&width")[0]
        elif img_tag and img_tag.has_attr("src"):
            image_url = "https:" + img_tag["src"].split("&width")[0]

        # live print
        print(f"✅ {product_name} | {image_url}")

        all_products.append({
            "Product URL": product_url,
            "Image URL": image_url,
            "Product Name": product_name
        })

# DataFrame বানানো
df = pd.DataFrame(all_products, columns=["Product URL", "Image URL", "Product Name"])

# Excel ফাইল save
df.to_excel(DOWNLOAD_PATH, index=False)
print(f"\n✅ Scraping complete. File saved to: {DOWNLOAD_PATH}")
