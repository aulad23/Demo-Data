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
excel_file = os.path.join(script_dir,"currey_Bowls_Vases.xlsx")
df_existing = pd.read_excel(excel_file)

required_cols = ["Product URL", "Image URL", "Product Name", "SKU"]
df_existing = df_existing[required_cols]

print(f"🔎 {len(df_existing)} product URLs loaded.")

all_data = []

# ---------- Duplicate SKU tracker (শুধু base row এর জন্য) ----------
seen_skus = set()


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


def get_list_price():
    try:
        spans = driver.find_elements(By.CSS_SELECTOR, "div.rounded-sm.flex.gap-1\\.5 span")
        for span in spans:
            txt = span.text.strip()
            if txt.startswith("$"):
                return txt.replace("$", "").strip()
        return ""
    except:
        return ""


def get_spec_table():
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
    1) আগের hardcoded fields হুবহু আগের logic এ (Finish, Color Temperature,
       Socket Type, Wattage, Material, Drawer Details, Floor Protection, Hardware Details)
    2) এর বাইরে নতুন কোনো key-value পেলে → extra dict এ "Spec: Key" → Value

    Returns: (fixed_fields_dict, extra_fields_dict)
    """
    fixed = {
        "Finish": "",
        "Color Temperature": "",
        "Socket Type": "",
        "Wattage": "",
        "Material": "",
        "Drawer Details": "",
        "Floor Protection": "",
        "Hardware Details": "",
    }

    extra = {}

    if not isinstance(spec_text, str) or not spec_text.strip():
        return fixed, extra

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

    # ── আগের hardcoded logic হুবহু ──
    fixed["Finish"]            = get_after("Finish",              require_digit=False)
    fixed["Color Temperature"] = get_after("Color Temperature",   require_digit=True)

    socket_val = get_after("Socket Type", require_digit=False)
    if not socket_val:
        socket_val = get_after("Socket", require_digit=False)
    fixed["Socket Type"] = socket_val

    watt_val = get_after("Watts per Socket/Item", require_digit=True)
    if not watt_val:
        watt_val = get_after("Wattage", require_digit=True)
    fixed["Wattage"] = watt_val

    fixed["Material"]         = get_after("Material",         require_digit=False)
    fixed["Drawer Details"]   = get_after("Drawer Details",   require_digit=False)
    fixed["Floor Protection"] = get_after("Floor Protection", require_digit=False)
    fixed["Hardware Details"] = get_after("Hardware Details", require_digit=False)

    # ── নতুন: বাকি key-value যেগুলো hardcoded list এ নেই ──
    # Known labels (lowercase) যেগুলো আগেই handle হয়েছে
    known_labels = {
        "finish", "color temperature", "socket type", "socket",
        "watts per socket/item", "wattage", "material",
        "drawer details", "floor protection", "hardware details"
    }

    # Line pairs: line[0]=key, line[1]=value, line[2]=key, ...
    i = 0
    while i < len(lines) - 1:
        key   = lines[i]
        value = lines[i + 1]

        # এই key কি already known/hardcoded?
        if key.lower() not in known_labels:
            extra[key] = value

        i += 2

    return fixed, extra


def get_common_prefix_multiple(names):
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

            if l_lower == "canopy":
                fields["Canopy"] = value
                continue
            if "shade" in l_lower:
                shade_values.append(value)
                continue
            if l_lower.startswith("seat height"):
                fields["Seat Height"] = value
                continue
            if l_lower.startswith("seat width"):
                fields["Seat Width"] = value
                continue
            if l_lower.startswith("seat depth"):
                fields["Seat Depth"] = value
                continue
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
            fields["Shade Details"] = ", ".join(shade_values)

        if not expanded:
            driver.execute_script("arguments[0].click();", summ)
            time.sleep(0.3)

    except:
        pass

    return fields


# =========================================================
# নতুন Helper Functions
# =========================================================

def open_accordion_by_text(label_text):
    try:
        summ = driver.find_element(
            By.XPATH,
            f"//span[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'{label_text.lower()}')]"
            "/ancestor::div[contains(@class,'MuiAccordionSummary-root')]"
        )
        root = summ.find_element(
            By.XPATH, "./ancestor::div[contains(@class,'MuiAccordion-root')]"
        )
        expanded = "Mui-expanded" in (root.get_attribute("class") or "")
        if not expanded:
            driver.execute_script("arguments[0].click();", summ)
            time.sleep(1)
        return root, summ, expanded
    except:
        return None, None, False


def close_accordion(summ, was_expanded):
    if not was_expanded and summ:
        try:
            driver.execute_script("arguments[0].click();", summ)
            time.sleep(0.3)
        except:
            pass


def get_additional_details():
    result = {}

    root, summ, was_expanded = open_accordion_by_text("Additional Details")
    if root is None:
        return result

    try:
        details = root.find_element(
            By.XPATH, ".//div[contains(@class,'MuiAccordionDetails-root')]"
        )
        rows = details.find_elements(
            By.CSS_SELECTOR, "div.break-inside-avoid-column"
        )

        for row_el in rows:
            try:
                label_el = row_el.find_element(
                    By.CSS_SELECTOR, "div.text-secondary-warmth span"
                )
                label = label_el.text.strip()
                if not label:
                    continue

                try:
                    link_el = row_el.find_element(By.TAG_NAME, "a")
                    value = link_el.get_attribute("href") or link_el.text.strip()
                except:
                    try:
                        val_el = row_el.find_element(
                            By.CSS_SELECTOR, "div > span.text-right"
                        )
                        value = val_el.text.strip()
                    except:
                        value = ""

                if label:
                    result[label] = value

            except:
                continue

    except:
        pass

    close_accordion(summ, was_expanded)
    return result


def get_accordion_list_text(label_text):
    root, summ, was_expanded = open_accordion_by_text(label_text)
    if root is None:
        return ""

    text_parts = []
    try:
        details = root.find_element(
            By.XPATH, ".//div[contains(@class,'MuiAccordionDetails-root')]"
        )
        items = details.find_elements(By.TAG_NAME, "li")
        for li in items:
            t = li.text.strip()
            if t:
                text_parts.append(t)
    except:
        pass

    close_accordion(summ, was_expanded)
    return " | ".join(text_parts)


def get_shipping_info():
    fields = {
        "Shipping Method": "",
        "Shipping Weight": "",
        "Number of Boxes": ""
    }

    try:
        section = driver.find_element(By.ID, "shippingSection")
        rows = section.find_elements(
            By.CSS_SELECTOR, "div.break-inside-avoid-column"
        )

        for row_el in rows:
            try:
                label_el = row_el.find_element(
                    By.CSS_SELECTOR, "div.text-secondary-warmth span"
                )
                label = label_el.text.strip()

                val_el = row_el.find_element(
                    By.CSS_SELECTOR, "div > span.text-right"
                )
                value = val_el.text.strip()

                if "Shipping Method" in label:
                    fields["Shipping Method"] = value
                elif "Shipping Weight" in label:
                    fields["Shipping Weight"] = clean_weight(value)
                elif "Number of Boxes" in label:
                    fields["Number of Boxes"] = value

            except:
                continue

    except:
        pass

    return fields


def get_resource_links():
    fields = {
        "Tearsheet Link": "",
        "High Res Image Link": ""
    }

    try:
        section = driver.find_element(By.ID, "resourcesSection")
        links = section.find_elements(By.TAG_NAME, "a")

        for a in links:
            data_text = a.get_attribute("data-text") or ""
            href = a.get_attribute("href") or ""

            if "Tearsheet" in data_text and not fields["Tearsheet Link"]:
                fields["Tearsheet Link"] = href
            elif "High Resolution Image" in data_text and not fields["High Res Image Link"]:
                fields["High Res Image Link"] = href

    except:
        pass

    return fields


# ----------------- MAIN LOOP -----------------
for idx, row in df_existing.iterrows():

    url = row["Product URL"]
    input_sku = str(row["SKU"]).strip()

    # ── Duplicate SKU check ──
    if input_sku and input_sku in seen_skus:
        print(f"\n⏭️  Duplicate SKU [{input_sku}] — skipped: {url}")
        continue

    print(f"\n🔗 Scraping: {url}")

    driver.get(url)
    time.sleep(3)

    # Variation thumbnails
    try:
        thumbs = driver.find_elements(By.CSS_SELECTOR, "img[data-title='Image-Vary']")
    except:
        thumbs = []

    seen = set()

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

    variation_names = []
    for t in thumbs:
        key = get_variation_key(t)
        if key:
            variation_names.append(key)

    all_names = [p_name] + variation_names
    family_id = get_common_prefix_multiple(all_names)
    if not family_id:
        family_id = p_name

    dim_text  = get_dimensions()
    dim_vals  = parse_dimensions(dim_text)

    w_text  = get_weight_text()
    w_clean = clean_weight(w_text)

    dim_extra = get_dimension_extras()

    spec_text = get_spec_table()
    spec_vals, spec_extra = parse_specs(spec_text)

    add_details = get_additional_details()
    cert_text   = get_accordion_list_text("Certifications")
    maint_text  = get_accordion_list_text("Maintenance")
    ship_info   = get_shipping_info()
    res_links   = get_resource_links()

    base_row = {
        # ── পুরনো columns (একই order) ──────────────────────────
        "Product URL":       p_url,
        "Image URL":         p_img,
        "Product Name":      p_name,
        "SKU":               input_sku,
        "List Price":        get_list_price(),
        "Product Family Id": family_id,
        "Description":       desc,
        "Dimension":         dim_text,

        "Width":    dim_vals["Width"],
        "Depth":    dim_vals["Depth"],
        "Diameter": dim_vals["Diameter"],
        "Length":   dim_vals["Length"],
        "Height":   dim_vals["Height"],

        "Weight": w_clean,

        # Dimension extras
        "Shade Details": dim_extra["Shade Details"],
        "Canopy":        dim_extra["Canopy"],
        "Seat Height":   dim_extra["Seat Height"],
        "Seat Width":    dim_extra["Seat Width"],
        "Seat Depth":    dim_extra["Seat Depth"],
        "Arm Height":    dim_extra["Arm Height"],
        "Arm Width":     dim_extra["Arm Width"],
        "Arm Length":    dim_extra["Arm Length"],

        # Specs — hardcoded fields (আগের মতো)
        "Finish":             spec_vals["Finish"],
        "Color Temperature":  spec_vals["Color Temperature"],
        "Socket Type":        spec_vals["Socket Type"],
        "Wattage":            spec_vals["Wattage"],

        "Specifications": spec_text,

        "Material":         spec_vals["Material"],
        "Drawer Details":   spec_vals["Drawer Details"],
        "Floor Protection": spec_vals["Floor Protection"],
        "Hardware Details": spec_vals["Hardware Details"],

        # Specs — নতুন dynamic fields (hardcoded list এ নেই এমন)
        **{f"Spec: {k}": v for k, v in spec_extra.items()},

        # Additional Details
        **{f"AD: {k}": v for k, v in add_details.items()},

        # Certifications & Ratings
        "Certifications & Ratings": cert_text,

        # Maintenance & Care
        "Maintenance & Care": maint_text,

        # Shipping
        "Shipping Method":  ship_info["Shipping Method"],
        "Shipping Weight":  ship_info["Shipping Weight"],
        "Number of Boxes":  ship_info["Number of Boxes"],

        # Resource links
        "Tearsheet Link":      res_links["Tearsheet Link"],
        "High Res Image Link": res_links["High Res Image Link"],
    }

    all_data.append(base_row)

    if input_sku:
        seen_skus.add(input_sku)

    # ---------- VARIATIONS ----------
    for t in thumbs:
        key = get_variation_key(t)
        if not key or key in seen:
            continue

        print(f"   → Variation: {key}")
        driver.execute_script("arguments[0].click();", t)
        time.sleep(2)

        p_url_v, p_img_v, p_name_v = get_product_header(row, alt_name=key)
        desc_v      = get_description()
        dim_text_v  = get_dimensions()
        dim_vals_v  = parse_dimensions(dim_text_v)
        w_text_v    = get_weight_text()
        w_clean_v   = clean_weight(w_text_v)
        dim_extra_v = get_dimension_extras()
        spec_text_v = get_spec_table()
        spec_vals_v, spec_extra_v = parse_specs(spec_text_v)
        sku_v       = sku_from_page()

        add_details_v = get_additional_details()
        cert_text_v   = get_accordion_list_text("Certifications")
        maint_text_v  = get_accordion_list_text("Maintenance")
        ship_info_v   = get_shipping_info()
        res_links_v   = get_resource_links()

        var_row = {
            "Product URL":       p_url_v,
            "Image URL":         p_img_v,
            "Product Name":      p_name_v,
            "SKU":               sku_v,
            "List Price":        get_list_price(),
            "Product Family Id": family_id,
            "Description":       desc_v,
            "Dimension":         dim_text_v,

            "Width":    dim_vals_v["Width"],
            "Depth":    dim_vals_v["Depth"],
            "Diameter": dim_vals_v["Diameter"],
            "Length":   dim_vals_v["Length"],
            "Height":   dim_vals_v["Height"],

            "Weight": w_clean_v,

            # Dimension extras
            "Shade Details": dim_extra_v["Shade Details"],
            "Canopy":        dim_extra_v["Canopy"],
            "Seat Height":   dim_extra_v["Seat Height"],
            "Seat Width":    dim_extra_v["Seat Width"],
            "Seat Depth":    dim_extra_v["Seat Depth"],
            "Arm Height":    dim_extra_v["Arm Height"],
            "Arm Width":     dim_extra_v["Arm Width"],
            "Arm Length":    dim_extra_v["Arm Length"],

            # Specs — hardcoded fields (আগের মতো)
            "Finish":             spec_vals_v["Finish"],
            "Color Temperature":  spec_vals_v["Color Temperature"],
            "Socket Type":        spec_vals_v["Socket Type"],
            "Wattage":            spec_vals_v["Wattage"],

            "Specifications": spec_text_v,

            "Material":         spec_vals_v["Material"],
            "Drawer Details":   spec_vals_v["Drawer Details"],
            "Floor Protection": spec_vals_v["Floor Protection"],
            "Hardware Details": spec_vals_v["Hardware Details"],

            # Specs — নতুন dynamic fields
            **{f"Spec: {k}": v for k, v in spec_extra_v.items()},

            # Additional Details
            **{f"AD: {k}": v for k, v in add_details_v.items()},

            # Certifications & Ratings
            "Certifications & Ratings": cert_text_v,

            # Maintenance & Care
            "Maintenance & Care": maint_text_v,

            # Shipping
            "Shipping Method":  ship_info_v["Shipping Method"],
            "Shipping Weight":  ship_info_v["Shipping Weight"],
            "Number of Boxes":  ship_info_v["Number of Boxes"],

            # Resource links
            "Tearsheet Link":      res_links_v["Tearsheet Link"],
            "High Res Image Link": res_links_v["High Res Image Link"],
        }

        all_data.append(var_row)
        seen.add(key)

driver.quit()

# ---------- SAVE ----------
final_file = os.path.join(script_dir,"currey_Bowls_Vases_final.xlsx")
pd.DataFrame(all_data).to_excel(final_file, index=False)

print(f"\n💾 DONE → {final_file}")