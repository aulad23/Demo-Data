# -*- coding: utf-8 -*-
# Chaddock Product Detail Scraper with Live Print and Column Order
# ✅ Added Weight, Arm, Seat, and Com column scraping

import time
import re
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from pathlib import Path

WAIT_TIMEOUT = 15
BATCH_SIZE = 5

# Input Excel - input
INPUT_XLSX = Path("chaddock_Nightstands.xlsx")
# Output Excel - output
OUTPUT_XLSX = Path("chaddock_Nightstands_details.xlsx")

# -------------------------- Helper Functions --------------------------
def connect_driver():
    opts = Options()
    opts.add_argument("--start-maximized")
    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=opts)
    return driver

def clean_text(text):
    """Remove illegal characters for Excel"""
    if not text:
        return ""
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]', '', text)

def parse_overall(overall_text):
    """Parse dimensions from strings like '22 W 25 D 39 H'"""
    dims = {"Weight": "", "Width": "", "Depth": "", "Diameter": "", "Height": ""}
    if not overall_text:
        return dims
    matches = re.findall(r'(\d+\.?\d*)\s*(W|D|H|WIDTH|DEPTH|HEIGHT)?', overall_text.upper())
    for val, dim in matches:
        val = val.strip()
        if dim in ["W", "WIDTH"]:
            dims["Width"] = val
        elif dim in ["D", "DEPTH"]:
            dims["Depth"] = val
        elif dim in ["H", "HEIGHT"]:
            dims["Height"] = val
    return dims

def extract_product_details(driver, url):
    details = {
        "Description": "", "Weight": "", "Width": "", "Depth": "", "Diameter": "", "Height": "",
        "Arm": "", "Seat": "", "Com": ""
    }

    try:
        driver.get(url)
        WebDriverWait(driver, WAIT_TIMEOUT).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "div.grid_4"))
        )
        time.sleep(0.5)
    except TimeoutException:
        print(f"⚠️ Timeout loading {url}")
        return details

    # Description
    try:
        desc_el = driver.find_element(By.CSS_SELECTOR, "div.grid_4 > div[style*='margin-top:20px']:nth-of-type(2)")
        details["Description"] = clean_text(desc_el.text.strip())
    except:
        pass

    # Overall Dimensions
    try:
        overall_el = driver.find_element(
            By.CSS_SELECTOR,
            "tr#ctl00_ctl00_ChildBodyContent_PageContent_trDimensionsOverall td:nth-of-type(2)"
        )
        overall_text = overall_el.text.strip()
        parsed = parse_overall(overall_text)
        for k, v in parsed.items():
            details[k] = v
    except:
        pass

    # Arm Height
    try:
        arm_el = driver.find_element(
            By.CSS_SELECTOR,
            "tr#ctl00_ctl00_ChildBodyContent_PageContent_trDimensionsArmHeight td:nth-of-type(2)"
        )
        details["Arm"] = clean_text(arm_el.text.strip())
    except:
        pass

    # Seat Dimensions
    try:
        seat_el = driver.find_element(
            By.CSS_SELECTOR,
            "tr#ctl00_ctl00_ChildBodyContent_PageContent_trDimensionsSeat td:nth-of-type(2)"
        )
        details["Seat"] = clean_text(seat_el.text.strip())
    except:
        pass

    # COM Fabric
    try:
        com_el = driver.find_element(
            By.CSS_SELECTOR,
            "tr#ctl00_ctl00_ChildBodyContent_PageContent_trComFabric td:nth-of-type(2)"
        )
        details["Com"] = clean_text(com_el.text.strip())
    except:
        pass

    # Diameter
    try:
        diameter_el = driver.find_element(
            By.CSS_SELECTOR,
            "tr#ctl00_ctl00_ChildBodyContent_PageContent_trDiameter td:nth-of-type(2)"
        )
        details["Diameter"] = clean_text(diameter_el.text.strip())
    except:
        pass

    # Weight
    try:
        weight_el = driver.find_element(
            By.CSS_SELECTOR,
            "tr#ctl00_ctl00_ChildBodyContent_PageContent_trWeight td:nth-of-type(2)"
        )
        details["Weight"] = clean_text(weight_el.text.strip())
    except:
        pass

    return details

# -------------------------- Main --------------------------
def main():
    if not INPUT_XLSX.exists():
        print(f"❌ Input Excel not found: {INPUT_XLSX}")
        return

    df = pd.read_excel(INPUT_XLSX)
    if "Product URL" not in df.columns:
        print("❌ Column 'Product URL' not found in Excel")
        return

    # Add new columns if missing
    for col in ["Description", "Weight", "Width", "Depth", "Diameter", "Height", "Arm", "Seat", "Com"]:
        if col not in df.columns:
            df[col] = ""

    driver = connect_driver()

    try:
        total_products = len(df)
        for start in range(0, total_products, BATCH_SIZE):
            end = min(start + BATCH_SIZE, total_products)
            batch_df = df.iloc[start:end]
            print(f"\n🚀 Scraping products {start+1} to {end}...")

            for idx, row in batch_df.iterrows():
                url = row["Product URL"]
                print(f"[{idx+1}/{total_products}] Scraping: {url}")
                details = extract_product_details(driver, url)
                for k, v in details.items():
                    df.at[idx, k] = v

                # Live print
                print(f"   🏷️ Description: {details['Description'][:60]}{'...' if len(details['Description'])>60 else ''}")
                print(f"   ⚖️ Weight: {details['Weight']}")
                print(f"   📏 Width: {details['Width']}, Depth: {details['Depth']}, Height: {details['Height']}, Diameter: {details['Diameter']}")
                print(f"   💺 Arm: {details['Arm']}, Seat: {details['Seat']}, COM: {details['Com']}")
                print("-" * 60)
                time.sleep(0.5)

        # Reorder columns
        original_cols = ["Product Name", "Product URL", "Image URL", "SKU"]
        new_cols = ["Description", "Weight", "Width", "Depth", "Diameter", "Height", "Arm", "Seat", "Com"]
        df = df[original_cols + new_cols]

        # Save to Excel safely
        df.to_excel(OUTPUT_XLSX, index=False)
        print(f"\n✅ All products updated! Saved to: {OUTPUT_XLSX}")

    finally:
        driver.quit()

if __name__ == "__main__":
    main()
