# ===================================================
# ✅ Fairfield_step2.py (UPDATED with new columns)
# Reads Step 1 Excel and scrapes detailed product info
# ===================================================

import os
import time
import re
import pandas as pd
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

# --- CONFIGURATION ---
INPUT_FILENAME = "Desk_Chairs.xlsx"  # Step 1 output file
OUTPUT_FILENAME = "Desk_Chairs_Full.xlsx"  # Final output

PAGE_WAIT = 20
HEADLESS = True

# --- HELPER FUNCTIONS ---

def extract_detail_value(soup, label):
    """Extract value from Details section by label name"""
    try:
        # Find all p tags with class mb-2
        p_tags = soup.find_all("p", class_="mb-2")
        for p in p_tags:
            label_span = p.find("span", class_="generic-description")
            if label_span and label.lower() in label_span.get_text(strip=True).lower():
                value_span = p.find("span", class_="generic-description-value")
                if value_span:
                    return value_span.get_text(strip=True)
        return "N/A"
    except Exception:
        return "N/A"

def extract_numeric_value(value_str):
    """Extract numeric value from string like '28.00"' -> '28.00' """
    if value_str == "N/A" or not value_str:
        return "N/A"
    # Remove " symbol and any extra characters
    cleaned = re.sub(r'["\s]', '', value_str)
    # Try to extract number
    match = re.search(r'[\d.]+', cleaned)
    if match:
        return match.group()
    return "N/A"

def extract_com_value(value_str):
    """Extract COM numeric value from string like '2.50 yards' -> '2.50' """
    if value_str == "N/A" or not value_str:
        return "N/A"
    match = re.search(r'[\d.]+', value_str)
    if match:
        return match.group()
    return "N/A"

def extract_dimensions(soup):
    """Extract dimensions from h4 tag - returns like: 28.00"w x 20.00"d x 28.00"h"""
    try:
        # Method 1: Find h4 with class generic-description containing "Dimensions"
        h4_tags = soup.find_all("h4", class_="generic-description")
        for h4 in h4_tags:
            if "Dimensions" in h4.get_text():
                value_span = h4.find("span", class_="generic-description-value")
                if value_span:
                    return value_span.get_text(strip=True)
        
        # Method 2: Find any h4 containing "Dimensions:"
        all_h4 = soup.find_all("h4")
        for h4 in all_h4:
            text = h4.get_text()
            if "Dimensions:" in text:
                value_span = h4.find("span", class_="generic-description-value")
                if value_span:
                    return value_span.get_text(strip=True)
                match = re.search(r'Dimensions:\s*(.+)', text)
                if match:
                    return match.group(1).strip()
        
        return "N/A"
    except Exception as e:
        print(f"      Dimensions error: {e}")
        return "N/A"

def extract_description(soup):
    """Extract description from Inspiration accordion"""
    try:
        # Find all accordion containers
        accordions = soup.find_all("div", class_="container-fluid accordion")
        
        for accordion in accordions:
            header_row = accordion.find("div", class_=lambda x: x and "accordion-header" in x)
            if header_row:
                header_text = header_row.get_text(strip=True)
                if "Inspiration" in header_text:
                    content_row = accordion.find("div", class_=lambda x: x and "accordion-content" in x)
                    if content_row:
                        p_tag = content_row.find("p", class_="generic-description")
                        if p_tag:
                            return p_tag.get_text(strip=True)
        
        # Method 2: Try finding by data-test attribute
        containers = soup.find_all("div", {"data-test": "container"})
        for container in containers:
            rows = container.find_all("div", {"data-test": "row"})
            for i, row in enumerate(rows):
                if "Inspiration" in row.get_text():
                    if i + 1 < len(rows):
                        p_tag = rows[i + 1].find("p", class_="generic-description")
                        if p_tag:
                            return p_tag.get_text(strip=True)
        
        return "N/A"
    except Exception as e:
        print(f"      Description error: {e}")
        return "N/A"

def extract_details_full(soup):
    """Extract full Details section text formatted properly"""
    try:
        accordions = soup.find_all("div", class_="container-fluid accordion")
        
        for accordion in accordions:
            header_row = accordion.find("div", class_=lambda x: x and "accordion-header" in x)
            if header_row:
                header_text = header_row.get_text(strip=True)
                if "Details" in header_text and "Inspiration" not in header_text:
                    content_row = accordion.find("div", class_=lambda x: x and "accordion-content" in x)
                    if content_row:
                        text_parts = []
                        
                        intro_p = content_row.find("p", class_=lambda x: x and "mb-20" in str(x))
                        if intro_p:
                            text_parts.append(intro_p.get_text(strip=True))
                            text_parts.append("")
                        
                        detail_items = content_row.find_all("p", class_="mb-2")
                        for item in detail_items:
                            label_span = item.find("span", class_="generic-description")
                            value_span = item.find("span", class_="generic-description-value")
                            if label_span and value_span:
                                label = label_span.get_text(strip=True)
                                value = value_span.get_text(strip=True)
                                text_parts.append(f"{label} {value}")
                        
                        if text_parts:
                            return "\n\n".join(text_parts)
        
        # Method 2
        containers = soup.find_all("div", {"data-test": "container"})
        for container in containers:
            rows = container.find_all("div", {"data-test": "row"})
            for i, row in enumerate(rows):
                row_text = row.get_text()
                if "Details" in row_text and "Inspiration" not in row_text:
                    if i + 1 < len(rows):
                        content_row = rows[i + 1]
                        text_parts = []
                        
                        intro_p = content_row.find("p", class_=lambda x: x and "mb-20" in str(x))
                        if intro_p:
                            text_parts.append(intro_p.get_text(strip=True))
                            text_parts.append("")
                        
                        detail_items = content_row.find_all("p", class_="mb-2")
                        for item in detail_items:
                            label_span = item.find("span", class_="generic-description")
                            value_span = item.find("span", class_="generic-description-value")
                            if label_span and value_span:
                                label = label_span.get_text(strip=True)
                                value = value_span.get_text(strip=True)
                                text_parts.append(f"{label} {value}")
                        
                        if text_parts:
                            return "\n\n".join(text_parts)
        
        return "N/A"
    except Exception as e:
        print(f"      Details error: {e}")
        return "N/A"

def extract_tearsheet_url(driver, soup):
    """Extract Collection Tearsheet PDF URL"""
    try:
        tearsheet_links = driver.find_elements(By.CSS_SELECTOR, "a.download-link")
        for link in tearsheet_links:
            try:
                h2_text = link.find_element(By.CSS_SELECTOR, "h2.nav-link").text
                if "Tearsheet" in h2_text:
                    href = link.get_attribute("href")
                    if href:
                        return href
            except:
                pass
        
        links = soup.find_all("a", class_="download-link")
        for link in links:
            h2_tag = link.find("h2", class_="nav-link")
            if h2_tag and "Tearsheet" in h2_tag.get_text():
                href = link.get("href", "")
                if href:
                    return href
        
        all_links = soup.find_all("a", href=True)
        for link in all_links:
            href = link.get("href", "")
            if "tearsheet" in href.lower() or "Tearsheet" in href:
                return href
        
        try:
            result = driver.execute_script("""
                var links = document.querySelectorAll('a');
                for (var i = 0; i < links.length; i++) {
                    var text = links[i].innerText || '';
                    if (text.includes('Tearsheet')) {
                        return links[i].href || links[i].getAttribute('href') || '';
                    }
                }
                return '';
            """)
            if result:
                return result
        except:
            pass
        
        return "N/A"
    except Exception as e:
        print(f"      Tearsheet error: {e}")
        return "N/A"

def click_accordions(driver):
    """Click all accordion headers to expand them"""
    try:
        time.sleep(1)
        headers = driver.find_elements(By.CSS_SELECTOR, "div[data-test='row']")
        for header in headers:
            try:
                text = header.text
                if "Details" in text or "Inspiration" in text:
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", header)
                    time.sleep(0.3)
                    driver.execute_script("arguments[0].click();", header)
                    time.sleep(0.5)
            except Exception:
                pass
    except Exception:
        pass

# --- MAIN SCRAPER ---
def scrape_product_details():
    # Read Step 1 Excel
    if not os.path.exists(INPUT_FILENAME):
        print(f"❌ Input file not found: {INPUT_FILENAME}")
        return
    
    df = pd.read_excel(INPUT_FILENAME)
    print(f"📄 Loaded {len(df)} products from {INPUT_FILENAME}")
    
    # Initialize new columns (including NEW columns)
    new_columns = [
        "Product Family Id",
        "Description",
        "Weight",
        "Width",
        "Depth",
        "Height",
        "Length",
        "Finish",
        "Dimensions",
        "Materials",
        "Details",
        "Cube",
        "Custom Finishes",
        "Nailhead Small",
        "Nailhead Medium",
        "Country of origin",
        "Tearsheet URL",
        # ✅ NEW COLUMNS
        "Arm Height",
        "Inside seat width",
        "Inside seat depth",
        "Seat height",
        "Inside back height",
        "Nailhead application",
        "COM",
        "Standard seat",
        "Standard back",
        "Seat construction",
        "Back construction",
        "Spring construction"
    ]
    
    for col in new_columns:
        df[col] = "N/A"
    
    # Copy Product Name to Product Family Id
    if "Product Name" in df.columns:
        df["Product Family Id"] = df["Product Name"]
    
    # Setup Selenium
    options = webdriver.ChromeOptions()
    if HEADLESS:
        options.add_argument("--headless=new")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--lang=en-US")
    options.add_argument(
        "--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
    
    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
    
    try:
        total = len(df)
        for idx, row in df.iterrows():
            url = row.get("Source", "")
            if not url or url == "N/A":
                print(f"⚠️ [{idx+1}/{total}] No URL, skipping...")
                continue
            
            print(f"\n🔍 [{idx+1}/{total}] Scraping: {url}")
            
            try:
                driver.get(url)
                
                WebDriverWait(driver, PAGE_WAIT).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "div[data-test='container'], div.accordion"))
                )
                time.sleep(2)
                
                click_accordions(driver)
                time.sleep(1)
                click_accordions(driver)
                time.sleep(1)
                
                soup = BeautifulSoup(driver.page_source, "html.parser")
                
                # ========== EXTRACT ALL DATA ==========
                
                # Dimensions
                dimensions = extract_dimensions(soup)
                df.at[idx, "Dimensions"] = dimensions
                
                # Description
                description = extract_description(soup)
                df.at[idx, "Description"] = description
                
                # Full Details text
                details_full = extract_details_full(soup)
                df.at[idx, "Details"] = details_full
                
                # Individual fields from Details
                weight = extract_detail_value(soup, "Weight")
                df.at[idx, "Weight"] = extract_numeric_value(weight)
                
                width = extract_detail_value(soup, "Width")
                df.at[idx, "Width"] = extract_numeric_value(width)
                
                depth = extract_detail_value(soup, "Depth")
                df.at[idx, "Depth"] = extract_numeric_value(depth)
                
                height = extract_detail_value(soup, "Height")
                df.at[idx, "Height"] = extract_numeric_value(height)
                
                length = extract_detail_value(soup, "Length")
                df.at[idx, "Length"] = extract_numeric_value(length)
                
                finish = extract_detail_value(soup, "Standard Finish")
                df.at[idx, "Finish"] = finish
                
                materials = extract_detail_value(soup, "Materials")
                df.at[idx, "Materials"] = materials
                
                cube = extract_detail_value(soup, "Cube")
                df.at[idx, "Cube"] = cube
                
                custom_finishes = extract_detail_value(soup, "Custom Finishes")
                df.at[idx, "Custom Finishes"] = custom_finishes
                
                nailhead_small = extract_detail_value(soup, "Nailhead Small")
                df.at[idx, "Nailhead Small"] = nailhead_small
                
                nailhead_medium = extract_detail_value(soup, "Nailhead Medium")
                df.at[idx, "Nailhead Medium"] = nailhead_medium
                
                country = extract_detail_value(soup, "Country of origin")
                df.at[idx, "Country of origin"] = country
                
                # Tearsheet URL
                tearsheet = extract_tearsheet_url(driver, soup)
                df.at[idx, "Tearsheet URL"] = tearsheet
                
                # ========== NEW COLUMNS ==========
                
                # Arm Height (numeric)
                arm_height = extract_detail_value(soup, "Arm height")
                df.at[idx, "Arm Height"] = extract_numeric_value(arm_height)
                
                # Inside seat width (numeric)
                inside_seat_width = extract_detail_value(soup, "Inside seat width")
                df.at[idx, "Inside seat width"] = extract_numeric_value(inside_seat_width)
                
                # Inside seat depth (numeric)
                inside_seat_depth = extract_detail_value(soup, "Inside seat depth")
                df.at[idx, "Inside seat depth"] = extract_numeric_value(inside_seat_depth)
                
                # Seat height (numeric)
                seat_height = extract_detail_value(soup, "Seat height")
                df.at[idx, "Seat height"] = extract_numeric_value(seat_height)
                
                # Inside back height (numeric)
                inside_back_height = extract_detail_value(soup, "Inside back height")
                df.at[idx, "Inside back height"] = extract_numeric_value(inside_back_height)
                
                # Nailhead application (text)
                nailhead_app = extract_detail_value(soup, "Nailhead application")
                df.at[idx, "Nailhead application"] = nailhead_app
                
                # COM (numeric from "2.50 yards" -> "2.50")
                com = extract_detail_value(soup, "COM")
                df.at[idx, "COM"] = extract_com_value(com)
                
                # Standard seat (text)
                standard_seat = extract_detail_value(soup, "Standard seat")
                df.at[idx, "Standard seat"] = standard_seat
                
                # Standard back (text)
                standard_back = extract_detail_value(soup, "Standard back")
                df.at[idx, "Standard back"] = standard_back
                
                # Seat construction (text)
                seat_construction = extract_detail_value(soup, "Seat construction")
                df.at[idx, "Seat construction"] = seat_construction
                
                # Back construction (text)
                back_construction = extract_detail_value(soup, "Back construction")
                df.at[idx, "Back construction"] = back_construction
                
                # Spring construction (text)
                spring_construction = extract_detail_value(soup, "Spring construction")
                df.at[idx, "Spring construction"] = spring_construction
                
                # Print summary
                print(f"   📐 Dimensions: {dimensions}")
                print(f"   📝 Description: {description[:50]}..." if len(str(description)) > 50 else f"   📝 Description: {description}")
                print(f"   🪑 Arm H:{df.at[idx, 'Arm Height']}, Seat H:{df.at[idx, 'Seat height']}, COM:{df.at[idx, 'COM']}")
                print(f"   ✅ W:{df.at[idx, 'Width']}, D:{df.at[idx, 'Depth']}, H:{df.at[idx, 'Height']}")
                
            except Exception as e:
                print(f"   ❌ Error: {e}")
            
            time.sleep(1)
            
            # Save progress every 10 products
            if (idx + 1) % 10 == 0:
                df.to_excel(OUTPUT_FILENAME, index=False)
                print(f"💾 Progress saved ({idx+1}/{total})")
    
    finally:
        driver.quit()
    
    # Final save with correct column order
    column_order = [
        "Source",
        "Image Url", 
        "Product Name",
        "SKU",
        "Product Family Id",
        "Description",
        "Weight",
        "Width",
        "Depth",
        "Height",
        "Length",
        "Finish",
        "Dimensions",
        "Materials",
        "Details",
        "Cube",
        "Custom Finishes",
        "Nailhead Small",
        "Nailhead Medium",
        "Country of origin",
        "Tearsheet URL",
        # NEW COLUMNS
        "Arm Height",
        "Inside seat width",
        "Inside seat depth",
        "Seat height",
        "Inside back height",
        "Nailhead application",
        "COM",
        "Standard seat",
        "Standard back",
        "Seat construction",
        "Back construction",
        "Spring construction"
    ]
    
    final_columns = [col for col in column_order if col in df.columns]
    df = df[final_columns]
    
    df.to_excel(OUTPUT_FILENAME, index=False)
    print(f"\n✅ Saved {len(df)} products → {OUTPUT_FILENAME}")
    print("\n📊 Sample data:")
    print(df[["Product Name", "Arm Height", "Seat height", "COM", "Standard seat"]].head(3).to_string())

# --- RUN ---
if __name__ == "__main__":
    scrape_product_details()