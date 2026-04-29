from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, StaleElementReferenceException, ElementClickInterceptedException
from bs4 import BeautifulSoup
import time
import pandas as pd

# --- Setup Selenium ---
options = webdriver.ChromeOptions()
options.add_argument("--start-maximized")
driver = webdriver.Chrome(options=options)
wait = WebDriverWait(driver, 15)

category_urls = [
    "https://theodorealexander.com/item/category/type/value/console-tables",
    #"https://theodorealexander.com/item/category/type/value/rectangular--oval-dining-table",
    #"https://theodorealexander.com/item/category/type/value/sideboards--buffets"
]

data = []

def dismiss_overlays():
    """Try to close any cookie banners or popups."""
    overlay_selectors = [
        "button[id*='cookie']",
        "button[class*='cookie']",
        "button[class*='accept']",
        "button[class*='close']",
        "[aria-label='Close']",
        ".modal-close",
        ".popup-close",
    ]
    for sel in overlay_selectors:
        try:
            btn = driver.find_element(By.CSS_SELECTOR, sel)
            if btn.is_displayed():
                btn.click()
                time.sleep(1)
        except:
            pass

def safe_click(element):
    """Try normal click first, fall back to JS click."""
    try:
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", element)
        time.sleep(0.8)
        dismiss_overlays()  # Dismiss any overlay before clicking
        element.click()
    except ElementClickInterceptedException:
        print("⚠️ Regular click intercepted, using JS click...")
        driver.execute_script("arguments[0].click();", element)

for url in category_urls:
    page = 1
    total_pages = 12 # manuall page number

    driver.get(url)
    time.sleep(3)
    dismiss_overlays()

    while page <= total_pages:
        print(f"Scraping {url}, page {page}...")

        try:
            wait.until(EC.presence_of_all_elements_located((By.CSS_SELECTOR, "div.info")))
        except TimeoutException:
            print("❌ Timeout waiting for products to load.")
            break

        soup = BeautifulSoup(driver.page_source, "html.parser")
        products = soup.find_all("div", class_="info")

        for product in products:
            a_tag = product.find("a", class_="productImage")
            product_url = "https://theodorealexander.com" + a_tag["href"] if a_tag else None

            img_tag = a_tag.find("img") if a_tag else None
            image_url = img_tag["src"] if img_tag else None

            name_tag = product.find("div", class_="name").find("a")
            product_name = name_tag["title"] if name_tag else None

            sku_tag = product.find("div", class_="sku")
            sku = sku_tag.text.strip() if sku_tag else None

            data.append({
                "Product URL": product_url,
                "Image URL": image_url,
                "Product Name": product_name,
                "SKU": sku
            })

        if page == total_pages:
            break

        # --- Click Next Button ---
        try:
            next_button = wait.until(EC.element_to_be_clickable(
                (By.CSS_SELECTOR, "button.page-link.first-last[data-page='next']")
            ))
            safe_click(next_button)
            page += 1
            time.sleep(2.5)

            # Wait for page to reload with new products
            wait.until(EC.staleness_of(next_button))
        except (TimeoutException, StaleElementReferenceException):
            print("⚠️ Next button not found — stopping early.")
            break

# --- Cleanup ---
driver.quit()

df = pd.DataFrame(data)
df.to_excel("theodore_Consoles.xlsx", index=False)
print(f"✅ Done! {len(df)} products scraped and saved.")