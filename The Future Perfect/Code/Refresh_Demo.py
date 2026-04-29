# filename: tfp_bulk_detail_scraper.py
# - Uses ONE input Excel file that you specify
# - Input must have columns: Product URL | Image URL | Product Name | List Price
# - Output file name is also specified manually
# - Output: All original fields + Technical Specs fields + dynamic builder step columns
#
# CLIENT UPDATES:
# - "Product URL" → "Source" in output
# - "List Price" → "Price" in output
# - Added "Manufacturer" column (always "The Future Perfect")
# - Image URL now scraped from detail page (owl-carousel active slide)
#
# Builder step columns are created dynamically based on actual step names on the site.
# e.g. "Fabric", "Finish", "Upholstery", "Size", "Components" etc.
# If a product has "Upholstery" → Upholstery column gets data
# If a product has "Fabric" → Fabric column gets data
# Each gets its OWN column by its real name.

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time, os, re, json, openpyxl
from openpyxl import Workbook

# ------------------- CONFIG -------------------

BASE_FOLDER = os.path.dirname(os.path.abspath(__file__))

INPUT_FILE_NAME = "thefutureperfec_Wall_Covering.Xlsx"
OUTPUT_FILE_NAME = "thefutureperfect_Wall_Covering_Final.Xlsx"

HEADLESS = False
BATCH_SAVE = 5
WAIT_TIMEOUT = 15

MANUFACTURER = "The Future Perfect"

# ---------------------------------------------


def make_driver():
    opts = Options()
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--window-size=1400,1000")
    if HEADLESS:
        opts.add_argument("--headless=new")
    return webdriver.Chrome(options=opts)


def normalize_sku(raw: str) -> str:
    if not raw:
        return ""
    raw = raw.strip().strip(",;/|")
    m = re.match(r'([A-Za-z0-9]+-[A-Za-z0-9]+)', raw)
    if m:
        return m.group(1)
    parts = re.split(r'[-\s,/|]+', raw)
    if len(parts) >= 2 and parts[0] and parts[1]:
        return f"{parts[0]}-{parts[1]}"
    return raw


def extract_sku_from_anywhere(driver):
    try:
        script_tag = driver.find_element(By.ID, "nitro-telemetry-meta").get_attribute("innerHTML")
        m = re.search(r'"sku"\s*:\s*"([^"]+)"', script_tag)
        if m:
            return m.group(1).strip()
    except:
        pass
    try:
        scripts = driver.find_elements(By.XPATH, "//script[@type='application/ld+json']")
        for s in scripts:
            try:
                data = json.loads(s.get_attribute("innerText") or "{}")
            except:
                continue
            data = data if isinstance(data, list) else [data]
            for obj in data:
                if isinstance(obj, dict):
                    if "sku" in obj:
                        return str(obj["sku"]).strip()
                    offer = obj.get("offers")
                    if isinstance(offer, dict) and "sku" in offer:
                        return str(offer["sku"]).strip()
    except:
        pass
    try:
        el = driver.find_element(By.XPATH, "//*[contains(translate(text(),'sku','SKU'),'SKU')]")
        m = re.search(r'SKU[:\s#-]*([A-Za-z0-9._-]+)', el.text, re.I)
        if m:
            return m.group(1).strip()
    except:
        pass
    return ""


def _get_real_img_url(img_el):
    """
    Given an <img> element, return the real (non-placeholder) image URL.
    Checks src, data-src, and srcset — skips data: URIs and SVG placeholders.
    """
    # Try src first (works if lazy load already fired)
    src = img_el.get_attribute("src") or ""
    if src and src.startswith("http") and "/wp-content/uploads/" in src:
        return src.strip()

    # Try data-src (owl-carousel lazy pattern)
    data_src = img_el.get_attribute("data-src") or ""
    if data_src and data_src.startswith("http"):
        return data_src.strip()

    # Try data-lazy-src (another common lazy pattern)
    lazy_src = img_el.get_attribute("data-lazy-src") or ""
    if lazy_src and lazy_src.startswith("http"):
        return lazy_src.strip()

    # Try srcset — grab the first (highest resolution) URL
    srcset = img_el.get_attribute("srcset") or ""
    if srcset:
        # srcset format: "url1 2400w, url2 1536w, ..."
        first_entry = srcset.split(",")[0].strip()
        url_part = first_entry.split(" ")[0].strip()
        if url_part and url_part.startswith("http"):
            return url_part

    # Fallback: src even without /wp-content/ check
    if src and src.startswith("http") and "data:" not in src:
        return src.strip()

    return ""


def get_detail_page_image_url(driver):
    """
    Extract the main product image URL from the detail page.
    Handles lazy-loaded owl-carousel images by checking data-src, srcset, etc.
    Falls back to JSON-LD image or og:image meta tag.
    """
    # METHOD 1: Scroll to carousel area to trigger lazy loading
    try:
        carousel = driver.find_element(By.CSS_SELECTOR, "div.owl-carousel, div.product-slides")
        driver.execute_script("arguments[0].scrollIntoView(true);", carousel)
        time.sleep(1)
    except:
        pass

    # METHOD 2: owl-carousel active slide img
    try:
        img_el = driver.find_element(
            By.CSS_SELECTOR, "div.owl-item.active div.slide img"
        )
        url = _get_real_img_url(img_el)
        if url:
            return url
    except:
        pass

    # METHOD 3: any owl-item slide img (first one)
    try:
        img_el = driver.find_element(
            By.CSS_SELECTOR, "div.owl-item div.slide img"
        )
        url = _get_real_img_url(img_el)
        if url:
            return url
    except:
        pass

    # METHOD 4: any slide img (broader selector)
    try:
        img_el = driver.find_element(
            By.CSS_SELECTOR, "div.slide img"
        )
        url = _get_real_img_url(img_el)
        if url:
            return url
    except:
        pass

    # METHOD 5: product gallery img
    try:
        img_el = driver.find_element(
            By.CSS_SELECTOR, "div.product-gallery img, div.product_gallery img"
        )
        url = _get_real_img_url(img_el)
        if url:
            return url
    except:
        pass

    # METHOD 6: JSON-LD structured data "image" field
    try:
        scripts = driver.find_elements(By.XPATH, "//script[@type='application/ld+json']")
        for s in scripts:
            try:
                data = json.loads(s.get_attribute("innerText") or "{}")
            except:
                continue
            items = data if isinstance(data, list) else [data]
            for obj in items:
                if isinstance(obj, dict) and "image" in obj:
                    img_val = obj["image"]
                    if isinstance(img_val, str) and img_val.startswith("http"):
                        return img_val.strip()
                    if isinstance(img_val, list) and img_val:
                        first = img_val[0]
                        if isinstance(first, str) and first.startswith("http"):
                            return first.strip()
                        if isinstance(first, dict):
                            u = first.get("url") or first.get("contentUrl") or ""
                            if u and u.startswith("http"):
                                return u.strip()
    except:
        pass

    # METHOD 7: og:image meta tag
    try:
        meta = driver.find_element(By.CSS_SELECTOR, "meta[property='og:image']")
        content = meta.get_attribute("content") or ""
        if content and content.startswith("http"):
            return content.strip()
    except:
        pass

    return ""


def get_description(driver):
    for sel in [
        "div.description p",
        "div.product-description p",
        "//div[contains(@class,'description')]"
    ]:
        try:
            if sel.startswith("//"):
                return driver.find_element(By.XPATH, sel).text.strip()
            else:
                return driver.find_element(By.CSS_SELECTOR, sel).text.strip()
        except:
            continue
    return ""


def get_specifications_and_dimensions(driver):
    specs_text = ""
    dimensions_text = ""
    try:
        section = driver.find_element(
            By.CSS_SELECTOR,
            "section.border.technical[data-script-init='ProductTechSpecs']"
        )
        spec_divs = section.find_elements(By.CSS_SELECTOR, "div.spec")
        parts = []
        for spec in spec_divs:
            try:
                label_el = spec.find_element(By.TAG_NAME, "h6")
                label = label_el.text.strip()
            except:
                label = ""
            # Get ALL <p> tags and join them (some specs have multi-line values in separate <p>s)
            value = ""
            try:
                p_els = spec.find_elements(By.TAG_NAME, "p")
                value_parts = [p.text.strip() for p in p_els if p.text.strip()]
                value = "\n".join(value_parts)
            except:
                value = ""
            if not label and not value:
                continue
            if label and value:
                parts.append(f"{label}: {value}")
            elif label:
                parts.append(label)
            else:
                parts.append(value)
            if label and "dimension" in label.lower() and value and not dimensions_text:
                dimensions_text = value
        specs_text = " | ".join(parts)
    except:
        pass
    return specs_text, dimensions_text


def get_all_tech_spec_fields(driver):
    fields = {
        "Designer": "", "Maker": "", "Collection": "",
        "Lead Time": "", "Origin": "", "Production": "",
        "Date": "", "Tariff Disclaimer": "", "Tearsheet Link": "",
        "Illumination": "", "Suspension": "", "Socket": "", "Wattage": "",
    }
    try:
        section = driver.find_element(
            By.CSS_SELECTOR,
            "section.border.technical[data-script-init='ProductTechSpecs']"
        )
        spec_divs = section.find_elements(By.CSS_SELECTOR, "div.spec")
        for spec in spec_divs:
            try:
                label_el = spec.find_element(By.TAG_NAME, "h6")
                label = label_el.text.strip()
            except:
                label = ""
            if not label:
                continue
            label_lower = label.lower().strip()
            value = ""
            try:
                a_el = spec.find_element(By.CSS_SELECTOR, "p a")
                value = a_el.text.strip()
            except:
                pass
            if not value:
                try:
                    p_els = spec.find_elements(By.TAG_NAME, "p")
                    value_parts = [p.text.strip() for p in p_els if p.text.strip()]
                    value = "\n".join(value_parts)
                except:
                    pass
            if "designer" in label_lower:
                fields["Designer"] = value
            elif "maker" in label_lower or "manufacturer" in label_lower:
                fields["Maker"] = value
            elif "collection" in label_lower:
                fields["Collection"] = value
            elif "lead time" in label_lower:
                fields["Lead Time"] = value
            elif "origin" in label_lower:
                fields["Origin"] = value
            elif "production" in label_lower:
                fields["Production"] = value
            elif "date" in label_lower:
                fields["Date"] = value
            elif "tariff" in label_lower:
                try:
                    p_els = spec.find_elements(By.TAG_NAME, "p")
                    tariff_parts = [p.text.strip() for p in p_els if p.text.strip()]
                    fields["Tariff Disclaimer"] = "\n".join(tariff_parts)
                except:
                    fields["Tariff Disclaimer"] = value
            elif "illumination" in label_lower:
                fields["Illumination"] = value
            elif "suspension" in label_lower:
                fields["Suspension"] = value

        # Parse Socket and Wattage from Illumination text
        illum = fields.get("Illumination", "")
        if illum:
            socket_matches = re.findall(
                r'\b([EG](?:U)?\d+(?:\.\d+)?(?:\s*/\s*[EG](?:U)?\d+(?:\.\d+)?)?)\b',
                illum
            )
            if socket_matches:
                seen = []
                for s in socket_matches:
                    s_clean = s.replace(" ", "")
                    if s_clean not in seen:
                        seen.append(s_clean)
                fields["Socket"] = ", ".join(seen)

            watt_matches = re.findall(
                r'(\d+(?:\s*x\s*\d+)?\s*Watts?\b(?:\s+[A-Z]\d+[A-Za-z0-9]*)?)',
                illum, re.I
            )
            if watt_matches:
                seen_w = []
                for w in watt_matches:
                    w_clean = w.strip().rstrip(",.")
                    if w_clean not in seen_w:
                        seen_w.append(w_clean)
                fields["Wattage"] = ", ".join(seen_w)
        try:
            downloads_div = section.find_element(By.CSS_SELECTOR, "div.downloads")
            tearsheet_a = downloads_div.find_element(By.CSS_SELECTOR, "a[rel='download']")
            href = tearsheet_a.get_attribute("href") or ""
            if href:
                if href.startswith("/"):
                    href = "https://www.thefutureperfect.com" + href
                fields["Tearsheet Link"] = href
        except:
            pass
    except:
        pass
    return fields


# =============================================
# DYNAMIC builder step extraction
# =============================================

def _open_product_builder(driver):
    builder_previews = driver.find_elements(By.CSS_SELECTOR, "div.product_builder_preview")
    if not builder_previews:
        return False
    opened = False
    try:
        cta = driver.find_element(By.CSS_SELECTOR, "div.product_builder_preview a[rel='product-builder:open']")
        driver.execute_script("arguments[0].click();", cta)
        opened = True
    except:
        pass
    if not opened:
        try:
            choose_btn = driver.find_element(By.XPATH, "//a[contains(text(),'Choose Options')]")
            driver.execute_script("arguments[0].click();", choose_btn)
            opened = True
        except:
            pass
    if not opened:
        try:
            opener = driver.find_element(By.CSS_SELECTOR, "[rel='product-builder:open']")
            driver.execute_script("arguments[0].click();", opener)
            opened = True
        except:
            pass
    if not opened:
        return False
    try:
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "section.product_builder.open"))
        )
    except:
        time.sleep(4)
    time.sleep(2)
    return True


def _get_step_display_name(step_element):
    """Get the human-readable name from the step's h4 header. Title-cased."""
    try:
        h4 = step_element.find_element(By.CSS_SELECTOR, "h4")
        name = h4.text.strip()
        if name.lower().startswith("select "):
            name = name[7:].strip()
        return name.title()
    except:
        return ""


def _click_step_header(driver, step_element):
    try:
        header = step_element.find_element(By.CSS_SELECTOR, "h4")
        driver.execute_script("arguments[0].click();", header)
        time.sleep(1.5)
    except:
        pass


def _select_first_option_in_step_element(driver, step_element):
    try:
        _click_step_header(driver, step_element)
        time.sleep(0.5)
    except:
        pass
    try:
        data_type = step_element.get_attribute("data-type") or ""
        step_sel = f"section.product_builder div.step[data-type='{data_type}']"
        WebDriverWait(driver, 5).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, f"{step_sel} div.option"))
        )
    except:
        time.sleep(1)
    option_links = step_element.find_elements(By.CSS_SELECTOR, "div.option a[rel='product-builder:select']")
    if option_links:
        driver.execute_script("arguments[0].click();", option_links[0])
        time.sleep(2)
        return True
    option_links = step_element.find_elements(By.CSS_SELECTOR, "div.option a")
    if option_links:
        driver.execute_script("arguments[0].click();", option_links[0])
        time.sleep(2)
        return True
    return False


def _extract_option_names_from_step_element(driver, step_element):
    names = []
    data_type = step_element.get_attribute("data-type") or ""
    step_sel = f"section.product_builder div.step[data-type='{data_type}']"

    _click_step_header(driver, step_element)
    time.sleep(1.5)

    try:
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, f"{step_sel} div.option"))
        )
    except:
        time.sleep(3)

    # METHOD 1: span.title inside detail links
    try:
        title_els = step_element.find_elements(
            By.CSS_SELECTOR, "div.option a[rel='product-builder:details'] span.title"
        )
        for el in title_els:
            name = el.text.strip()
            if name and name not in names:
                names.append(name)
    except:
        pass

    # METHOD 2: aria-label or title on detail links
    if not names:
        try:
            option_links = step_element.find_elements(
                By.CSS_SELECTOR, "div.option a[rel='product-builder:details']"
            )
            for link in option_links:
                name = link.get_attribute("aria-label") or link.get_attribute("title") or ""
                name = name.strip()
                if name and name not in names:
                    names.append(name)
        except:
            pass

    # METHOD 3: aria-label or title on SELECT links
    if not names:
        try:
            select_links = step_element.find_elements(
                By.CSS_SELECTOR, "div.option a[rel='product-builder:select']"
            )
            for link in select_links:
                name = link.get_attribute("aria-label") or link.get_attribute("title") or ""
                name = name.strip()
                if name and name not in names:
                    names.append(name)
        except:
            pass

    # METHOD 4: img alt text inside options
    if not names:
        try:
            imgs = step_element.find_elements(By.CSS_SELECTOR, "div.option img[alt]")
            for img in imgs:
                name = img.get_attribute("alt") or ""
                name = name.strip()
                if name and name not in names:
                    names.append(name)
        except:
            pass

    # METHOD 5: data-name, data-title, data-label on option or its link
    if not names:
        try:
            opts = step_element.find_elements(By.CSS_SELECTOR, "div.option")
            for opt in opts:
                name = ""
                try:
                    name = opt.find_element(By.CSS_SELECTOR, "span.title").text.strip()
                except:
                    pass
                if not name:
                    try:
                        name = opt.find_element(By.CSS_SELECTOR, "span.info_title").text.strip()
                    except:
                        pass
                if not name:
                    try:
                        a_el = opt.find_element(By.TAG_NAME, "a")
                        name = (a_el.get_attribute("aria-label")
                                or a_el.get_attribute("title")
                                or a_el.get_attribute("data-name")
                                or a_el.get_attribute("data-title")
                                or "").strip()
                    except:
                        pass
                if not name:
                    try:
                        img = opt.find_element(By.TAG_NAME, "img")
                        name = (img.get_attribute("alt") or "").strip()
                    except:
                        pass
                if not name:
                    name = (opt.get_attribute("data-name")
                            or opt.get_attribute("data-title")
                            or opt.get_attribute("data-label")
                            or "").strip()
                if not name:
                    try:
                        raw = opt.text.strip()
                        if raw and len(raw) < 80:
                            name = raw.split("\n")[0].strip()
                    except:
                        pass
                if name and name not in names:
                    names.append(name)
        except:
            pass

    return names


def _close_builder(driver):
    try:
        from selenium.webdriver.common.keys import Keys
        driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ESCAPE)
        time.sleep(0.5)
    except:
        pass


def get_all_builder_steps(driver):
    """
    Dynamically extract ALL builder steps and their options.
    Returns dict like:
      {"Fabric": "Option1, Option2", "Finish": "Oak, Walnut"}
    """
    result = {}

    try:
        if not _open_product_builder(driver):
            return result

        builder_section = driver.find_element(By.CSS_SELECTOR, "section.product_builder")
        all_steps = builder_section.find_elements(By.CSS_SELECTOR, "div.step[data-type]")

        if not all_steps:
            _close_builder(driver)
            return result

        for step_el in all_steps:
            data_type = step_el.get_attribute("data-type") or ""
            display_name = _get_step_display_name(step_el)

            if not display_name:
                display_name = data_type.replace("_", " ").replace("-", " ").title()

            if not display_name:
                continue

            option_names = _extract_option_names_from_step_element(driver, step_el)

            if not option_names:
                print(f"      ⏳ Retrying '{display_name}' after extra wait...")
                time.sleep(3)
                option_names = _extract_option_names_from_step_element(driver, step_el)
            result[display_name] = ", ".join(option_names) if option_names else ""

            print(f"      Builder step '{display_name}' ({data_type}): {len(option_names)} options")

            _select_first_option_in_step_element(driver, step_el)

        _close_builder(driver)

    except Exception as e:
        print(f"   ⚠️ Builder extraction error: {e}")

    return result


# =============================================
# Existing helper functions
# =============================================

def extract_weight_from_specs(specs_text: str) -> str:
    if not specs_text or not isinstance(specs_text, str):
        return ""
    m = re.search(r'Weight[^|]*', specs_text, re.I)
    if not m:
        return ""
    m_num = re.search(r'([0-9]+(?:\.[0-9]+)?)', m.group(0))
    if m_num:
        return m_num.group(1)
    return ""


def extract_dimension_values(dim_text: str):
    length = width = depth = diameter = height = ""
    if not dim_text or not isinstance(dim_text, str):
        return length, width, depth, diameter, height
    t = dim_text.replace("″", '"').replace("\u201c", '"').replace("\u201d", '"')
    t = t.replace("′", "'").replace("\u2018", "'").replace("\u2019", "'")
    t = t.replace("×", "x").replace("X", "x")
    t = re.sub(r"\s+", " ", t).strip()
    m = re.search(r'\bL(?:ength)?\s*([0-9]+(?:\.[0-9]+)?)', t, re.I)
    if m: length = m.group(1)
    m = re.search(r'\bW(?:idth)?\s*([0-9]+(?:\.[0-9]+)?)', t, re.I)
    if m: width = m.group(1)
    m = re.search(r'\bD(?:epth)?\s*([0-9]+(?:\.[0-9]+)?)', t, re.I)
    if m: depth = m.group(1)
    m = re.search(r'\b(?:DIA\.?|Dia\.?|Dia|\u00d8)\s*([0-9]+(?:\.[0-9]+)?)', t, re.I)
    if m: diameter = m.group(1)
    m = re.search(r'\bH(?:eight)?\s*([0-9]+(?:\.[0-9]+)?)', t, re.I)
    if m: height = m.group(1)
    return length, width, depth, diameter, height


def extract_seat_and_arm_values(text: str):
    seat_height = seat_depth = seat_length = ""
    arm_height = arm_width = arm_depth = ""
    if not text or not isinstance(text, str):
        return seat_height, seat_depth, seat_length, arm_height, arm_width, arm_depth
    t = re.sub(r"\s+", " ", text.replace("\n", " ")).strip()
    m = re.search(r'Seat Height[:\s]*([0-9]+(?:\.[0-9]+)?)', t, re.I)
    if m: seat_height = m.group(1)
    m = re.search(r'Seat Depth[:\s]*([0-9]+(?:\.[0-9]+)?)', t, re.I)
    if m: seat_depth = m.group(1)
    m = re.search(r'Seat Length[:\s]*([0-9]+(?:\.[0-9]+)?)', t, re.I)
    if m: seat_length = m.group(1)
    m = re.search(r'Arm Height[:\s]*([0-9]+(?:\.[0-9]+)?)', t, re.I)
    if m: arm_height = m.group(1)
    m = re.search(r'Arm Width[:\s]*([0-9]+(?:\.[0-9]+)?)', t, re.I)
    if m: arm_width = m.group(1)
    m = re.search(r'Arm Depth[:\s]*([0-9]+(?:\.[0-9]+)?)', t, re.I)
    if m: arm_depth = m.group(1)
    return seat_height, seat_depth, seat_length, arm_height, arm_width, arm_depth


def extract_com_col_base(specs_text: str, dimensions_text: str):
    com = col = base = ""
    if isinstance(specs_text, str):
        t_spec = re.sub(r"\s+", " ", specs_text.replace("\n", " ")).strip()
        m = re.search(r'(?:\bCOM\b[^0-9]*|Upholstery Requirements[^0-9]*)([0-9]+(?:\.[0-9]+)?)', t_spec, re.I)
        if m: com = m.group(1)
        m = re.search(r'\bCOL\b[^0-9]*([0-9]+(?:\.[0-9]+)?)', t_spec, re.I)
        if m: col = m.group(1)
    parts = []
    if isinstance(dimensions_text, str) and dimensions_text.strip():
        parts.append(dimensions_text.strip())
    if isinstance(specs_text, str) and specs_text.strip():
        parts.append(specs_text.strip())
    if parts:
        t = " | ".join(parts)
        m = re.search(r'(Base[^|]+)', t, re.I)
        if m: base = m.group(1).strip()
    return com, col, base


def extract_canopy(specs_text: str) -> str:
    if not specs_text or not isinstance(specs_text, str):
        return ""
    t = re.sub(r"\s+", " ", specs_text.replace("\n", " ")).strip()
    m = re.search(r'Canopy[^|]*', t, re.I)
    if not m:
        return ""
    m_num = re.search(r'([0-9]+(?:\.[0-9]+)?)\s*["″]', m.group(0))
    if m_num:
        return m_num.group(1)
    return ""


def extract_shade_details(specs_text: str, dimensions_text: str) -> str:
    parts = []
    if isinstance(dimensions_text, str) and dimensions_text.strip():
        parts.append(dimensions_text.strip())
    if isinstance(specs_text, str) and specs_text.strip():
        parts.append(specs_text.strip())
    if not parts:
        return ""
    t = " | ".join(parts)
    m = re.search(r'Shade\s*:?\s*([^|]+)', t, re.I)
    if m:
        return m.group(1).strip()
    m2 = re.search(r'(Shade[^|]+)', t, re.I)
    if m2:
        block = m2.group(1).strip()
        return re.sub(r'^Shade\s*:?\s*', '', block, flags=re.I).strip()
    return ""


def extract_materials(specs_text: str) -> str:
    if not specs_text or not isinstance(specs_text, str):
        return ""
    m = re.search(r'(Materials[^|]+)', specs_text, re.I)
    if not m:
        return ""
    block = m.group(1).strip()
    return re.sub(r'^Materials\s*:?\s*', '', block, flags=re.I).strip()


def atomic_save(wb, final_path: str):
    tmp_path = final_path + ".tmp"
    wb.save(tmp_path)
    os.replace(tmp_path, final_path)


def to_title_case(text: str) -> str:
    """Convert text to Title Case. E.g. 'KOKO CORDED PENDANT' → 'Koko Corded Pendant'"""
    if not text or not isinstance(text, str):
        return ""
    return text.strip().title()


def extract_product_family_id(product_name: str) -> str:
    """
    Extract Product Family Id from Product Name.
    Splits at the FIRST occurrence of  ,  .  -  –  —  _
    and returns the part before it, title-cased.

    E.g. 'KOKO CORDED PENDANT – 10″ UNLACQUERED BRASS' → 'Koko Corded Pendant'
         'Some Chair - Large'                           → 'Some Chair'
         'Simple Name'                                  → 'Simple Name'
    """
    if not product_name or not isinstance(product_name, str):
        return ""
    # Split at first separator: comma, period, hyphen, en-dash, em-dash, underscore
    parts = re.split(r'[,.\-–—_]', product_name, maxsplit=1)
    family = parts[0].strip()
    return to_title_case(family)


# =============================================
# MAIN SCRAPE FUNCTION (TWO-PASS)
# =============================================

def scrape_excel(driver, input_path, output_path):
    print(f"\n📘 Input file: {os.path.basename(input_path)}")
    print(f"📁 Output file: {os.path.basename(output_path)}")

    wb_in = openpyxl.load_workbook(input_path)
    ws_in = wb_in.active

    product_rows = []
    for row in ws_in.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        product_rows.append({
            "Product URL": row[0],
            "Image URL": row[1],
            "Product Name": row[2],
            "List Price": row[3] if len(row) > 3 else "",
        })

    if not product_rows:
        print("⚠️ No products found in input file.")
        return

    # =============================================
    # PASS 1: Scrape all products, discover all builder step names
    # =============================================
    all_data = []
    all_builder_step_names = []

    for i, prod in enumerate(product_rows, 1):
        url = str(prod["Product URL"]).strip()
        print(f"\n({i}/{len(product_rows)}) → {url}")
        try:
            driver.get(url)
            WebDriverWait(driver, WAIT_TIMEOUT).until(
                EC.presence_of_element_located((By.TAG_NAME, "body"))
            )
            time.sleep(1)
        except Exception as e:
            print("❌ Page load failed:", e)
            all_data.append(None)
            continue

        sku = normalize_sku(extract_sku_from_anywhere(driver))
        desc = get_description(driver)
        specs_text, dimensions_text = get_specifications_and_dimensions(driver)
        weight = extract_weight_from_specs(specs_text)
        length, width, depth, diameter, height = extract_dimension_values(dimensions_text)

        combined_text = (specs_text or "") + " | " + (dimensions_text or "")
        seat_height, seat_depth, seat_length, arm_height, arm_width, arm_depth = \
            extract_seat_and_arm_values(combined_text)

        com, col, base = extract_com_col_base(specs_text, dimensions_text)
        canopy = extract_canopy(specs_text)
        shade_details = extract_shade_details(specs_text, dimensions_text)
        materials = extract_materials(specs_text)

        product_name = prod["Product Name"]
        product_name_formatted = to_title_case(product_name)
        product_family_id = extract_product_family_id(product_name)
        desc_formatted = to_title_case(desc)
        tech_fields = get_all_tech_spec_fields(driver)

        # IMAGE URL: now scraped from detail page instead of input Excel
        detail_image_url = get_detail_page_image_url(driver)
        if not detail_image_url:
            # Fallback to input Excel image if detail page scrape fails
            detail_image_url = prod.get("Image URL", "") or ""
            if detail_image_url:
                print(f"   ⚠️ Detail page image not found, using input Excel image")

        # DYNAMIC builder extraction
        builder_steps = get_all_builder_steps(driver)

        for step_name in builder_steps:
            if step_name not in all_builder_step_names:
                all_builder_step_names.append(step_name)
                print(f"   📌 New column discovered: '{step_name}'")

        step_summary = " | ".join([f"{k}={'YES' if v else 'NO'}" for k, v in builder_steps.items()])
        print(f"   ✅ SKU={sku} | {step_summary if step_summary else 'No builder'}")

        all_data.append({
            "url": url,
            "image_url": detail_image_url,
            "product_name": product_name_formatted,
            "product_family_id": product_family_id,
            "list_price": str(prod["List Price"] or "").replace("$", "").strip(),
            "sku": sku, "desc": desc_formatted, "weight": weight,
            "specs_text": specs_text, "materials": materials,
            "dimensions_text": dimensions_text,
            "length": length, "width": width, "depth": depth,
            "diameter": diameter, "height": height,
            "seat_height": seat_height, "seat_depth": seat_depth,
            "seat_length": seat_length,
            "arm_height": arm_height, "arm_width": arm_width,
            "arm_depth": arm_depth,
            "com": com, "col": col, "base": base,
            "canopy": canopy, "shade_details": shade_details,
            "tech_fields": tech_fields,
            "builder_steps": builder_steps,
        })

    # =============================================
    # PASS 2: Write output with all discovered columns
    # =============================================
    print(f"\n📊 Builder step columns found: {all_builder_step_names}")

    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "TFP Details"

    fixed_headers = [
        "Manufacturer", "Source", "Image URL", "Product Name", "Product Family Id",
        "Price", "SKU", "Description", "Weight",
        "Specifications", "Materials", "Dimensions",
        "Length", "Width", "Depth", "Diameter",
        "Height", "Seat Height", "Seat Depth", "Seat Length",
        "Arm Height", "Arm Width", "Arm Depth",
        "COM", "COL", "Base", "Canopy", "Shade Details",
        "Designer", "Maker", "Collection", "Lead Time", "Origin",
        "Production", "Date", "Tariff Disclaimer", "Tearsheet Link",
        "Illumination", "Suspension", "Socket", "Wattage",
    ]

    # Dynamic columns appended after fixed ones
    all_headers = fixed_headers + all_builder_step_names
    ws_out.append(all_headers)

    for data in all_data:
        if data is None:
            continue
        tf = data["tech_fields"]
        fixed_values = [
            MANUFACTURER,                   # Manufacturer = "The Future Perfect"
            data["url"],                    # Source
            data["image_url"],              # Image URL (from detail page)
            data["product_name"],           # Product Name
            data["product_family_id"],      # Product Family Id
            data["list_price"],             # Price
            data["sku"], data["desc"], data["weight"],
            data["specs_text"], data["materials"], data["dimensions_text"],
            data["length"], data["width"], data["depth"],
            data["diameter"], data["height"],
            data["seat_height"], data["seat_depth"], data["seat_length"],
            data["arm_height"], data["arm_width"], data["arm_depth"],
            data["com"], data["col"], data["base"],
            data["canopy"], data["shade_details"],
            tf["Designer"], tf["Maker"], tf["Collection"],
            tf["Lead Time"], tf["Origin"], tf["Production"],
            tf["Date"], tf["Tariff Disclaimer"], tf["Tearsheet Link"],
            tf["Illumination"], tf["Suspension"], tf["Socket"], tf["Wattage"],
        ]

        # Dynamic builder step values
        builder_values = [data["builder_steps"].get(sn, "") for sn in all_builder_step_names]

        ws_out.append(fixed_values + builder_values)

    atomic_save(wb_out, output_path)
    print(f"\n✅ Finished {os.path.basename(output_path)}")
    print(f"   Products: {len([d for d in all_data if d])}")
    print(f"   Fixed columns: {len(fixed_headers)}")
    print(f"   Builder columns: {all_builder_step_names}")
    print(f"   Total columns: {len(all_headers)}")


def main():
    input_path = os.path.join(BASE_FOLDER, INPUT_FILE_NAME)
    output_path = os.path.join(BASE_FOLDER, OUTPUT_FILE_NAME)

    if not os.path.exists(input_path):
        print(f"❌ Input file not found: {input_path}")
        return

    driver = make_driver()
    try:
        scrape_excel(driver, input_path, output_path)
    except Exception as e:
        print(f"❌ Error during scraping: {e}")
    finally:
        driver.quit()

    print("\n🎉 Done! Details file created.")


if __name__ == "__main__":
    main()