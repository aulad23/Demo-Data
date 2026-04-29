import os
import time
import pandas as pd
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager

# ==== Base Settings ====
base_url = "https://www.alliedmaker.com"
start_url = "https://www.alliedmaker.com/Products/custitem_type/Floor-Lamp"

# ==== Save output in same folder as script ====
script_dir = os.path.dirname(os.path.abspath(__file__))
output_file = os.path.join(script_dir, "alliedmaker_Floor_Lamps.xlsx")

# ==== Setup Selenium Chrome (headless) ====
options = Options()
options.add_argument("--headless=new")
options.add_argument("--disable-gpu")
options.add_argument("--no-sandbox")
options.add_argument("--window-size=1920,1080")

driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)

# ==== Scraping Starts ====
all_products = []
url = start_url

while url:
    print(f"Scraping page: {url}")
    driver.get(url)
    time.sleep(3)

    soup = BeautifulSoup(driver.page_source, "html.parser")
    products = soup.find_all("div", class_="facets-item-cell-list")

    if not products:
        print("No products found on this page.")
        break

    for p in products:

        # --- Name ---
        name_tag = p.select_one(".facets-item-cell-list-name span[itemprop='name']")
        product_name = name_tag.get_text(strip=True) if name_tag else ""

        # Skip if no product name (banners usually have no proper name)
        if not product_name or len(product_name) < 3:
            continue

        # --- URL ---
        link_tag = p.select_one("a.facets-item-cell-list-name[href], a.facets-item-cell-list-anchor[href]")
        if not link_tag:
            link_tag = p.find("a", href=True)
        product_url = base_url + link_tag["href"] if link_tag else ""

        # --- Image ---
        img_tag = p.find("img", class_="facets-item-cell-list-image")
        image_url = img_tag["src"].split("?")[0] if img_tag else ""

        # Skip if image is category banner or ad
        if "Commerce-category-banners" in image_url:
            continue

        # Skip if image is empty or suspiciously short
        if not image_url or len(image_url) < 10:
            continue

        # Add only real products
        all_products.append({
            "Product Url": product_url,
            "Image Url": image_url,
            "Product Name": product_name
        })

    # ==== Pagination ====
    next_page_tag = soup.find("a", {"class": "pagination-next"})
    if next_page_tag and "href" in next_page_tag.attrs:
        url = base_url + next_page_tag["href"]
        time.sleep(2)
    else:
        url = None

driver.quit()

# ==== Save to Excel ====
df = pd.DataFrame(all_products, columns=["Product Url", "Image Url", "Product Name"])
df.to_excel(output_file, index=False)

print(f"\n✅ Done! File saved to:\n{output_file}")
