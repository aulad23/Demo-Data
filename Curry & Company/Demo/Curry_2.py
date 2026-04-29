from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
import pandas as pd
import time
import os
import re

# ---------- Script Folder Path ----------
script_dir = os.path.dirname(os.path.abspath(__file__))

# ---------- Setup Chrome ----------
options = Options()
options.add_argument("--headless=new")
options.add_argument("--disable-blink-features=AutomationControlled")
driver = webdriver.Chrome(options=options)

# ---------- Load existing Excel ----------
excel_file = os.path.join(script_dir, "currey_flush-mounts.xlsx")
df_existing = pd.read_excel(excel_file)

required_cols = ["Product URL", "Image URL", "Product Name", "SKU"]
df_existing = df_existing[required_cols]

print(f"🔎 {len(df_existing)} product URLs loaded.")

all_data = []


# ----------------- HELPERS -----------------

def get_variation_key(img_el):
    """Thumbnail alt/data-text → Variation name"""
    if img_el is None:
        return ""
    return (img_el.get_attribute("data-text") or img_el.get_attribute("alt") or "").strip()


def sku_from_page():
    try:
        return driver.find_element(By.CSS_SELECTOR, "span.paragraph-2b-reg").text.strip()
    except:
        return ""


def get_product_header(row, alt_name=None):
    product_url = driver.current_url or row["Product URL"]

    # Product Name
    product_name = row["Product Name"]
    try:
        h1 = driver.find_element(By.CSS_SELECTOR, "h1")
        txt = h1.text.strip()
        if txt:
            product_name = txt
    except:
        if alt_name:
            product_name = alt_name

    # Image URL
    image_url = row["Image URL"]
    try:
        img = driver.find_element(By.CSS_SELECTOR, "picture img")
        src = img.get_attribute("src")
        if src and src.startswith("http"):
            image_url = src
    except:
        pass

    return product_url, image_url, product_name


def get_description():
    try:
        return driver.find_element(
            By.CSS_SELECTOR,
            "div.account-paragraph-s.mb-8.md\\:mb-10"
        ).text.strip()
    except:
        return ""


def get_dimensions():
    """Fetch raw dimension string from Dimensions accordion"""
    try:
        summ = driver.find_element(
            By.XPATH,
            "//span[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'dimensions')]"
            "/ancestor::div[contains(@class,'MuiAccordionSummary-root')]"
        )
        driver.execute_script("arguments[0].click();", summ)
        time.sleep(1)

        raw = driver.find_element(
            By.CSS_SELECTOR,
            "div.mb-6.paragraph-2b-reg.flex.gap-2.flex-wrap"
        ).text.strip()

        driver.execute_script("arguments[0].click();", summ)
        time.sleep(0.4)

        return raw
    except:
        return ""


def parse_dimensions(text):
    """
    Example:
        28"w x 18.5"d x 27.75"h
        58"dia x 34"h

    W / w  -> Width
    D / d  -> Depth
    H / h  -> Height
    L / l  -> Length
    Dia    -> Diameter
    """
    out = {"Width": "", "Depth": "", "Height": "", "Length": "", "Diameter": ""}

    if not isinstance(text, str) or not text.strip():
        return out

    txt = text.lower()
    parts = re.findall(r'([\d\.]+)\s*"\s*([a-z\.]+)', txt)

    for v, t in parts:
        t = t.strip(".")
        if t == "w":
            out["Width"] = v
        elif t == "d":
            out["Depth"] = v
        elif t == "h":
            out["Height"] = v
        elif t == "l":
            out["Length"] = v
        elif t == "dia":
            out["Diameter"] = v

    return out


def get_weight_text():
    try:
        return driver.find_element(
            By.XPATH,
            "//span[contains(text(),'Item Weight')]/ancestor::div[contains(@class,'flex justify-between')]"
        ).text.strip()
    except:
        return ""


def clean_weight(txt):
    if not isinstance(txt, str):
        return ""
    m = re.search(r'([0-9]+(?:\.[0-9]+)?)', txt)
    return m.group(1) if m else ""


def get_spec_table():
    """
    Returns full Specifications block (any *Specifications accordion).
    """
    try:
        summ = driver.find_element(
            By.XPATH,
            "//span[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'specifications')]"
            "/ancestor::div[contains(@class,'MuiAccordionSummary-root')]"
        )
        root = summ.find_element(
            By.XPATH, "./ancestor::div[contains(@class,'MuiAccordion-root')]"
        )

        expanded = "Mui-expanded" in (root.get_attribute("class") or "")

        if not expanded:
            driver.execute_script("arguments[0].click();", summ)
            time.sleep(1)

        txt = root.find_element(
            By.XPATH, ".//div[contains(@class,'MuiAccordionDetails-root')]"
        ).text.strip()

        if not expanded:
            driver.execute_script("arguments[0].click();", summ)
            time.sleep(0.3)

        return txt

    except:
        return ""


def parse_specs(spec_text):
    """
    Specifications table থেকে:
      - Finish        → 'Finish' লাইন এর পরের non-empty লাইন
      - Color Temperature → 'Color Temperature' এর পরের digit থাকা লাইন
      - Socket Type   → 'Socket Type' এর পরের লাইন, না থাকলে 'Socket'
      - Wattage       → 'Watts per Socket/Item' এর পরের digit থাকা লাইন, না থাকলে 'Wattage'
    """
    fields = {
        "Finish": "",
        "Color Temperature": "",
        "Socket Type": "",
        "Wattage": ""
    }

    if not isinstance(spec_text, str) or not spec_text.strip():
        return fields

    lines = [x.strip() for x in spec_text.split("\n") if x.strip()]

    def get_after(keyword, require_digit=False):
        kw = keyword.lower()
        idx = -1
        for i, ln in enumerate(lines):
            if kw in ln.lower():
                idx = i
                break
        if idx == -1:
            return ""

        for j in range(idx + 1, len(lines)):
            ln = lines[j].strip()
            if not ln:
                continue
            if require_digit and not re.search(r"\d", ln):
                continue
            return ln
        return ""

    # Finish → label-এর পরের non-empty line
    fields["Finish"] = get_after("Finish", require_digit=False)

    # Color Temperature → label-এর পরের digit থাকা line
    fields["Color Temperature"] = get_after("Color Temperature", require_digit=True)

    # Socket Type → আগে Socket Type, না থাকলে Socket
    socket_val = get_after("Socket Type", require_digit=False)
    if not socket_val:
        socket_val = get_after("Socket", require_digit=False)
    fields["Socket Type"] = socket_val

    # Wattage → আগে Watts per Socket/Item, না থাকলে Wattage
    watt_val = get_after("Watts per Socket/Item", require_digit=True)
    if not watt_val:
        watt_val = get_after("Wattage", require_digit=True)
    fields["Wattage"] = watt_val

    return fields


def get_common_prefix_multiple(names):
    """Multiple names → word-based common prefix for Product Family Id."""
    if not names:
        return ""

    split_names = [n.split() for n in names if isinstance(n, str) and n.strip()]
    if not split_names:
        return ""

    min_len = min(len(s) for s in split_names)
    prefix = []

    for i in range(min_len):
        w = split_names[0][i]
        if all(other[i] == w for other in split_names):
            prefix.append(w)
        else:
            break

    return " ".join(prefix).strip()


def get_dimension_extras():
    """
    Dimensions accordion থেকে বের করবে:
    - Shade Details (সব shade related rows → শুধু value, comma separated)
    - Canopy         (full value: e.g. 1.5"h x 5.75"dia.)
    - Seat Height / Width / Depth
    - Arm Height / Width / Length
    """
    fields = {
        "Shade Details": "",
        "Canopy": "",
        "Seat Height": "",
        "Seat Width": "",
        "Seat Depth": "",
        "Arm Height": "",
        "Arm Width": "",
        "Arm Length": ""
    }

    shade_values = []

    try:
        # Dimensions accordion root
        summ = driver.find_element(
            By.XPATH,
            "//span[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'dimensions')]"
            "/ancestor::div[contains(@class,'MuiAccordionSummary-root')]"
        )
        root = summ.find_element(
            By.XPATH, "./ancestor::div[contains(@class,'MuiAccordion-root')]"
        )

        expanded = "Mui-expanded" in (root.get_attribute("class") or "")
        if not expanded:
            driver.execute_script("arguments[0].click();", summ)
            time.sleep(1)

        details = root.find_element(
            By.XPATH, ".//div[contains(@class,'MuiAccordionDetails-root')]"
        )
        rows = details.find_elements(By.CSS_SELECTOR, "div.paragraph-2b-reg")

        for row_el in rows:
            spans = row_el.find_elements(By.TAG_NAME, "span")
            if not spans:
                continue

            label = spans[0].text.strip()
            value = spans[-1].text.strip()

            if not label or not value:
                continue

            l_lower = label.lower()

            # Canopy
            if l_lower == "canopy":
                fields["Canopy"] = value
                continue

            # Shade related → only VALUE store, no label
            if "shade" in l_lower:
                shade_values.append(value)
                continue

            # Seat fields
            if l_lower.startswith("seat height"):
                fields["Seat Height"] = value
                continue
            if l_lower.startswith("seat width"):
                fields["Seat Width"] = value
                continue
            if l_lower.startswith("seat depth"):
                fields["Seat Depth"] = value
                continue

            # Arm fields
            if l_lower.startswith("arm height"):
                fields["Arm Height"] = value
                continue
            if l_lower.startswith("arm width"):
                fields["Arm Width"] = value
                continue
            if l_lower.startswith("arm length"):
                fields["Arm Length"] = value
                continue

        if shade_values:
            # Join only values, no labels
            fields["Shade Details"] = ", ".join(shade_values)

        if not expanded:
            driver.execute_script("arguments[0].click();", summ)
            time.sleep(0.3)

    except:
        pass

    return fields


# ----------------- MAIN LOOP -----------------
for idx, row in df_existing.iterrows():

    url = row["Product URL"]
    print(f"\n🔗 Scraping: {url}")

    driver.get(url)
    time.sleep(3)

    # Variation thumbnails
    try:
        thumbs = driver.find_elements(By.CSS_SELECTOR, "img[data-title='Image-Vary']")
    except:
        thumbs = []

    seen = set()

    # Detect active variation (optional)
    active = None
    for t in thumbs:
        cls = t.get_attribute("class") or ""
        if "border-primary-charcoal" in cls:
            active = t
            break

    if not active and thumbs:
        active = thumbs[0]

    if active:
        seen.add(get_variation_key(active))

    # ---------- BASE PRODUCT ----------
    p_url, p_img, p_name = get_product_header(row)
    desc = get_description()

    # For Product Family Id: base + all variation names
    variation_names = []
    for t in thumbs:
        key = get_variation_key(t)
        if key:
            variation_names.append(key)

    all_names = [p_name] + variation_names
    family_id = get_common_prefix_multiple(all_names)
    if not family_id:
        family_id = p_name

    # Dimensions
    dim_text = get_dimensions()
    dim_vals = parse_dimensions(dim_text)

    # Weight
    w_text = get_weight_text()
    w_clean = clean_weight(w_text)

    # Dimension extras (Shade / Canopy / Seat / Arm)
    dim_extra = get_dimension_extras()

    # Specifications
    spec_text = get_spec_table()
    spec_vals = parse_specs(spec_text)

    base_row = {
        "Product URL": p_url,
        "Image URL": p_img,
        "Product Name": p_name,
        "SKU": row["SKU"],
        "Product Family Id": family_id,
        "Description": desc,
        "Dimension": dim_text,

        "Width": dim_vals["Width"],
        "Depth": dim_vals["Depth"],
        "Diameter": dim_vals["Diameter"],
        "Length": dim_vals["Length"],
        "Height": dim_vals["Height"],

        "Weight": w_clean,

        # Dimension extras
        "Shade Details": dim_extra["Shade Details"],
        "Canopy": dim_extra["Canopy"],
        "Seat Height": dim_extra["Seat Height"],
        "Seat Width": dim_extra["Seat Width"],
        "Seat Depth": dim_extra["Seat Depth"],
        "Arm Height": dim_extra["Arm Height"],
        "Arm Width": dim_extra["Arm Width"],
        "Arm Length": dim_extra["Arm Length"],

        # Specs
        "Finish": spec_vals["Finish"],
        "Color Temperature": spec_vals["Color Temperature"],
        "Socket Type": spec_vals["Socket Type"],
        "Wattage": spec_vals["Wattage"],

        "Specifications": spec_text
    }

    all_data.append(base_row)

    # ---------- VARIATIONS ----------
    for t in thumbs:
        key = get_variation_key(t)
        if not key or key in seen:
            continue

        print(f"   → Variation: {key}")
        driver.execute_script("arguments[0].click();", t)
        time.sleep(2)

        p_url_v, p_img_v, p_name_v = get_product_header(row, alt_name=key)
        desc_v = get_description()

        dim_text_v = get_dimensions()
        dim_vals_v = parse_dimensions(dim_text_v)

        w_text_v = get_weight_text()
        w_clean_v = clean_weight(w_text_v)

        dim_extra_v = get_dimension_extras()

        spec_text_v = get_spec_table()
        spec_vals_v = parse_specs(spec_text_v)

        sku_v = sku_from_page()

        var_row = {
            "Product URL": p_url_v,
            "Image URL": p_img_v,
            "Product Name": p_name_v,
            "SKU": sku_v,
            "Product Family Id": family_id,
            "Description": desc_v,
            "Dimension": dim_text_v,

            "Width": dim_vals_v["Width"],
            "Depth": dim_vals_v["Depth"],
            "Diameter": dim_vals_v["Diameter"],
            "Length": dim_vals_v["Length"],
            "Height": dim_vals_v["Height"],

            "Weight": w_clean_v,

            "Shade Details": dim_extra_v["Shade Details"],
            "Canopy": dim_extra_v["Canopy"],
            "Seat Height": dim_extra_v["Seat Height"],
            "Seat Width": dim_extra_v["Seat Width"],
            "Seat Depth": dim_extra_v["Seat Depth"],
            "Arm Height": dim_extra_v["Arm Height"],
            "Arm Width": dim_extra_v["Arm Width"],
            "Arm Length": dim_extra_v["Arm Length"],

            "Finish": spec_vals_v["Finish"],
            "Color Temperature": spec_vals_v["Color Temperature"],
            "Socket Type": spec_vals_v["Socket Type"],
            "Wattage": spec_vals_v["Wattage"],

            "Specifications": spec_text_v
        }

        all_data.append(var_row)
        seen.add(key)

driver.quit()

# ---------- SAVE ----------
final_file = os.path.join(script_dir, "currey_flush-mounts_final.xlsx")
pd.DataFrame(all_data).to_excel(final_file, index=False)

print(f"\n💾 DONE → {final_file}")
