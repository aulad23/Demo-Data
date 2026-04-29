import time
import signal
import sys
from pathlib import Path
import pandas as pd

from selenium import webdriver
from selenium.webdriver import ChromeOptions
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, StaleElementReferenceException

# ================= CONFIG =================
BASE_LISTING = "https://www.arteriorshome.com/shop/accessories/centerpieces-bowls"
HEADLESS = False
DELAY_AFTER_LOAD_MORE = 6.0
DELAY_SCROLL_STEP = 0.6
WAIT_SECS = 20
MAX_LOAD_MORE_CLICKS = 50

SCRIPT_DIR = Path(__file__).parent.resolve()
OUTPUT_FILE = SCRIPT_DIR / "Arteriors_Bowls_Vases.xlsx"
# =========================================

all_rows = []
seen_urls = set()
driver = None


def save_and_exit(reason=""):
    global driver
    if reason:
        print(f"\n[!] {reason}")
    if driver:
        try:
            driver.quit()
        except Exception:
            pass
    if all_rows:
        df = pd.DataFrame(all_rows, columns=["Source", "Image URL", "Product Name", "SKU"])
        OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
        df.to_excel(OUTPUT_FILE, index=False)
        print(f"[✓] {len(all_rows)} products saved -> {OUTPUT_FILE}")
    else:
        print("[x] No products found, file not saved.")
    sys.exit(0)


def handle_signal(sig, frame):
    save_and_exit("Interrupted! Saving collected data...")

signal.signal(signal.SIGINT, handle_signal)
signal.signal(signal.SIGTERM, handle_signal)


def make_driver():
    opts = ChromeOptions()
    if HEADLESS:
        opts.add_argument("--headless=new")
    opts.add_argument("--window-size=1920,1080")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    # Block images to speed up loading (optional - comment out if images needed for scraping)
    # opts.add_experimental_option("prefs", {"profile.managed_default_content_settings.images": 2})
    opts.add_argument(
        "--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
    drv = webdriver.Chrome(options=opts)
    drv.implicitly_wait(0)  # Disable implicit wait; use explicit waits
    return drv


def click_cookie_if_any(drv):
    """Dismiss cookie/consent banners if present."""
    selectors = [
        "//button[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'),'accept')]",
        "//button[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'),'agree')]",
        "//button[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'),'allow')]",
    ]
    for sel in selectors:
        try:
            btn = WebDriverWait(drv, 4).until(EC.element_to_be_clickable((By.XPATH, sel)))
            btn.click()
            time.sleep(0.8)
            print("   [✓] Cookie/consent banner dismissed")
            return
        except Exception:
            continue


def debug_page_structure(drv):
    """
    Helper: print what product-related elements are found on the page.
    Run this once to understand the actual DOM structure.
    """
    print("\n=== DEBUG: Page Structure ===")
    checks = [
        ("div[id^='slide-']", "slide- divs"),
        ("li.product", "li.product"),
        ("li.klevuProduct", "li.klevuProduct"),
        (".product-item", ".product-item"),
        ("article", "article tags"),
        ("[data-product-id]", "[data-product-id]"),
        ("[data-sku]", "[data-sku]"),
        ("a[href*='/shop/']", "links with /shop/"),
        ("img[src*='arteriors']", "arteriors images"),
    ]
    for css, label in checks:
        els = drv.find_elements(By.CSS_SELECTOR, css)
        if els:
            print(f"   FOUND {len(els):3d} × {label}")
            # Print first element's outer HTML snippet
            try:
                snippet = els[0].get_attribute("outerHTML")[:300].replace("\n", " ")
                print(f"           Sample: {snippet}")
            except Exception:
                pass
    print("=== END DEBUG ===\n")


def find_product_cards(drv):
    """
    Try multiple selector strategies to find product card elements.
    Returns the best matching list.
    """
    strategies = [
        "div[id^='slide-']",
        "li.product-item",
        "li.item.product.product-item",
        "div.product-item-info",
        "[data-product-id]",
        "div.card",
        "li[class*='product']",
        "article[class*='product']",
    ]
    for sel in strategies:
        els = drv.find_elements(By.CSS_SELECTOR, sel)
        if len(els) > 0:
            print(f"   [selector] Using: '{sel}' -> {len(els)} cards found")
            return els, sel
    return [], ""


def scroll_to_bottom(drv):
    """Slowly scroll to page bottom to trigger lazy loading."""
    last_pos = -1
    while True:
        current_pos = drv.execute_script("return window.scrollY")
        if current_pos == last_pos:
            break
        last_pos = current_pos
        next_pos = current_pos + 800
        drv.execute_script(f"window.scrollTo(0, {next_pos});")
        time.sleep(DELAY_SCROLL_STEP)
        at_bottom = drv.execute_script(
            "return (window.scrollY + window.innerHeight) >= document.body.scrollHeight - 10"
        )
        if at_bottom:
            break
    # Final scroll to absolute bottom
    drv.execute_script("window.scrollTo(0, document.body.scrollHeight);")
    time.sleep(0.5)


def get_load_more_button(drv):
    """Find the Load More / Next page button."""
    strategies = [
        (By.CSS_SELECTOR, "button[rel='next']"),
        (By.CSS_SELECTOR, "button.btn-secondary[class*='load']"),
        (By.XPATH, "//button[.//span[normalize-space(text())='Load More']]"),
        (By.XPATH, "//button[normalize-space(text())='Load More']"),
        (By.XPATH, "//a[normalize-space(text())='Load More']"),
        (By.XPATH, "//button[contains(@class,'load-more')]"),
        (By.CSS_SELECTOR, "[data-action='load-more']"),
        (By.CSS_SELECTOR, ".load-more-btn"),
    ]
    for by, selector in strategies:
        try:
            btn = drv.find_element(by, selector)
            if btn.is_displayed() and not btn.get_attribute("disabled"):
                return btn
        except Exception:
            continue
    return None


def count_cards(drv):
    cards, _ = find_product_cards(drv)
    return len(cards)


def extract_products(drv):
    """
    Extract product info from current page state.
    Returns list of [source_url, img_url, name, sku]
    """
    slides, active_selector = find_product_cards(drv)

    if not slides:
        print("   [!] No product cards found with any selector!")
        return []

    data = []
    for slide in slides:
        try:
            # ---- Source URL ----
            source = ""
            try:
                a_tags = slide.find_elements(By.CSS_SELECTOR, "a[href]")
                for a in a_tags:
                    href = a.get_attribute("href") or ""
                    # Filter to product detail links only
                    if "/shop/" in href and href.count("/") >= 5:
                        source = href
                        break
                if not source and a_tags:
                    source = a_tags[0].get_attribute("href") or ""
            except StaleElementReferenceException:
                continue
            except Exception:
                pass

            # ---- Image URL ----
            img_url = ""
            # Try <source> webp srcset first
            try:
                src_els = slide.find_elements(By.CSS_SELECTOR, "source[type='image/webp']")
                for src_el in src_els:
                    srcset = src_el.get_attribute("srcset") or ""
                    if srcset:
                        img_url = srcset.split(",")[0].strip().split(" ")[0]
                        break
            except Exception:
                pass
            # Fallback: <img> src
            if not img_url:
                try:
                    img_els = slide.find_elements(By.CSS_SELECTOR, "img")
                    for img in img_els:
                        src = img.get_attribute("src") or img.get_attribute("data-src") or ""
                        if src and not src.endswith(".svg") and "placeholder" not in src.lower():
                            img_url = src
                            break
                except Exception:
                    pass

            # ---- Product Name ----
            name = ""
            name_selectors = [
                # Most specific first
                "span.text-primary.mt-1",
                "span.text-primary",
                "span.text-2xs.md\\:text-sm",
                ".product-name",
                ".product-item-name",
                "h2",
                "h3",
                "h4",
                ".name",
                "[class*='product-name']",
                "[class*='title']",
            ]
            for sel in name_selectors:
                try:
                    els = slide.find_elements(By.CSS_SELECTOR, sel)
                    for el in els:
                        txt = el.text.strip()
                        if txt and len(txt) > 1:
                            name = txt
                            break
                    if name:
                        break
                except Exception:
                    continue

            # Fallback: aria-label
            if not name:
                try:
                    for a in slide.find_elements(By.CSS_SELECTOR, "a[aria-label]"):
                        label = a.get_attribute("aria-label") or ""
                        label = label.replace("View ", "").strip()
                        if label:
                            name = label
                            break
                except Exception:
                    pass

            # Fallback: img alt
            if not name:
                try:
                    for img in slide.find_elements(By.CSS_SELECTOR, "img[alt]"):
                        alt = img.get_attribute("alt") or ""
                        if alt and len(alt) > 2:
                            name = alt
                            break
                except Exception:
                    pass

            # ---- SKU from URL slug ----
            # e.g. /nyla-lamp-pte16-934 -> SKU = pte16-934
            sku = ""
            if source:
                slug = source.rstrip("/").split("/")[-1]
                # Arteriors SKU pattern: letters+digits-digits (e.g. PTE16-934, DCH01-001)
                import re
                sku_match = re.search(r'([A-Za-z]{2,5}\d{1,5}-\d{2,5})$', slug)
                if sku_match:
                    sku = sku_match.group(1).upper()
                else:
                    # Fallback: last 2 hyphen-separated parts
                    parts = slug.rsplit("-", 2)
                    if len(parts) >= 3:
                        sku = "-".join(parts[-2:])
                    elif len(parts) == 2:
                        sku = parts[-1]
                    else:
                        sku = slug

            if source or name:
                data.append([source, img_url, name, sku])

        except StaleElementReferenceException:
            continue
        except Exception as e:
            print(f"   [warn] Error extracting product: {e}")
            continue

    return data


def collect_current_products():
    rows = extract_products(driver)
    added = 0
    for r in rows:
        key = r[0] if r[0] else r[2]
        if key and key not in seen_urls:
            all_rows.append(r)
            seen_urls.add(key)
            added += 1
    return len(rows), added


def wait_for_page_ready(drv, timeout=10):
    """Wait until JS is done rendering."""
    try:
        WebDriverWait(drv, timeout).until(
            lambda d: d.execute_script("return document.readyState") == "complete"
        )
    except Exception:
        pass


def main():
    global driver

    driver = make_driver()

    try:
        print(f"[->] Opening: {BASE_LISTING}")
        driver.get(BASE_LISTING)

        # Wait for page load
        wait_for_page_ready(driver)
        time.sleep(4)  # Extra wait for JS framework to hydrate

        click_cookie_if_any(driver)

        # Debug: show what's on the page
        debug_page_structure(driver)

        print("[->] Waiting for products to load...")
        found = False
        # Try multiple selectors
        for sel in ["div[id^='slide-']", "li.product-item", "li[class*='product']", ".product-item-info"]:
            try:
                WebDriverWait(driver, WAIT_SECS).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, sel))
                )
                print(f"   [✓] Products detected via: {sel}")
                found = True
                break
            except TimeoutException:
                continue

        if not found:
            print("   [!] No product cards detected after waiting. Debugging page source...")
            # Save page source for manual inspection
            with open(SCRIPT_DIR / "debug_page.html", "w", encoding="utf-8") as f:
                f.write(driver.page_source)
            print(f"   [!] Page source saved to: {SCRIPT_DIR / 'debug_page.html'}")
            print("   [!] Continuing anyway...")

        time.sleep(2)

        # First scroll to bottom, collect initial products
        print("\n[->] Initial scroll to load all visible products...")
        scroll_to_bottom(driver)
        time.sleep(2)

        total_cards, added = collect_current_products()
        print(f"   -> Cards visible: {total_cards} | New collected: {added} | Total: {len(all_rows)}")

        if total_cards == 0:
            print("\n   [!] Still no cards found. Re-running debug after scroll...")
            debug_page_structure(driver)

        click_num = 0

        # Main loop: click Load More until exhausted
        while click_num <= MAX_LOAD_MORE_CLICKS:

            btn = get_load_more_button(driver)
            if btn is None:
                print("\n   [✓] No 'Load More' button found - all products loaded!")
                break

            cards_before = count_cards(driver)

            print(f"\n   [->] Scrolling 'Load More' button into view...")
            try:
                driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", btn)
                time.sleep(1.2)
            except StaleElementReferenceException:
                btn = get_load_more_button(driver)
                if not btn:
                    break

            # Re-fetch to avoid stale element
            btn = get_load_more_button(driver)
            if btn is None:
                print("   [!] Button disappeared after scroll. Stopping.")
                break

            try:
                driver.execute_script("arguments[0].click();", btn)
            except Exception as e:
                print(f"   [!] Click failed: {e}. Trying regular click...")
                try:
                    btn.click()
                except Exception:
                    print("   [!] Both click methods failed. Stopping.")
                    break

            click_num += 1
            print(f"   [✓] 'Load More' clicked #{click_num} — waiting for new items...")

            # Wait until card count increases
            try:
                WebDriverWait(driver, WAIT_SECS).until(
                    lambda d: count_cards(d) > cards_before
                )
                new_count = count_cards(driver)
                print(f"   [✓] Cards: {cards_before} -> {new_count}")
            except TimeoutException:
                print(f"   [!] No new cards within {WAIT_SECS}s. Waiting extra...")
                time.sleep(DELAY_AFTER_LOAD_MORE)

            time.sleep(DELAY_AFTER_LOAD_MORE)

            # Scroll down to lazy-load new card images/data
            print("   [~] Scrolling to lazy-load new items...")
            scroll_to_bottom(driver)
            time.sleep(2)

            total_cards, added = collect_current_products()
            names_found = sum(1 for r in all_rows if r[2])
            print(
                f"   -> Cards: {total_cards} | New: {added} | "
                f"Total: {len(all_rows)} | With Name: {names_found}/{len(all_rows)}"
            )

    except Exception as e:
        import traceback
        traceback.print_exc()
        save_and_exit(f"Error: {e}")

    save_and_exit("Scraping complete!")


if __name__ == "__main__":
    main()