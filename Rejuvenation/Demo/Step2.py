# -*- coding: utf-8 -*-
# Rejuvenation Step-2 — UPDATED v4
# ✅ FIX 1: parse_size_sections() — handles "12" Semi-Flush Mount" style headings
# ✅ FIX 2: Shade Details — compact format "12, 7-7/8" (width value, height value only)
# ✅ FIX 3: Product Specifications column → Wattage + Socket parse
# ✅ FIX 4: Wattage — only "60W" captured, trailing text stripped
# ✅ FIX 5 (v4 NEW): Height column — shade variants excluded, shade height stays in Shade Details only

import re
import time
import json
import html
import datetime
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# =========================
# CONFIG
# =========================
VENDOR_NAME   = "Rejuvenation"
CATEGORY_NAME = "Knobs"
INPUT_XLSX    = "rejuvenation_Knobs.xlsx"
OUTPUT_XLSX   = "rejuvenation_Knobs_DETAILS.xlsx"

WAIT_TIMEOUT   = 18
POLITE_DELAY   = 0.6
AUTOSAVE_EVERY = 10


def strip_inch(s: str) -> str:
    return (s or "").replace('"', '').replace("'", "").replace("\u2033", "").replace("\u2032", "").strip()

def clean_space(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "")).strip()

def sku_fallback(vendor: str, category: str, idx: int) -> str:
    v = re.sub(r"[^A-Za-z]", "", vendor or "").upper()[:3] or "VEN"
    c = re.sub(r"[^A-Za-z]", "", category or "").upper()[:2] or "CA"
    return f"{v}{c}{idx}"

def get_text_safe(driver, css: str, timeout: int = 2) -> str:
    try:
        el = WebDriverWait(driver, timeout).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, css))
        )
        return clean_space(el.text)
    except Exception:
        return ""

def click_if_exists(driver, css: str, timeout: int = 2) -> bool:
    try:
        el = WebDriverWait(driver, timeout).until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, css))
        )
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
        time.sleep(0.2)
        el.click()
        return True
    except Exception:
        return False

def extract_current_sku(driver) -> str:
    t = get_text_safe(driver, '[data-test-id="sku-display"]', timeout=2)
    if not t:
        return ""
    m = re.search(r"SKU\s*:\s*([A-Za-z0-9\-_]+)", t)
    return m.group(1).strip() if m else ""

def html_to_text(s: str) -> str:
    s = (s or "").strip()
    if not s:
        return ""
    s = html.unescape(s)
    if "<" in s and ">" in s:
        try:
            from bs4 import BeautifulSoup
            soup = BeautifulSoup(s, "html.parser")
            for br in soup.find_all(["br", "p", "li", "div"]):
                br.append(" ")
            s = soup.get_text(" ", strip=True)
        except Exception:
            s = re.sub(r"<\s*br\s*/?\s*>", " ", s, flags=re.I)
            s = re.sub(r"</\s*(p|li|div|ul|ol|h\d)\s*>", " ", s, flags=re.I)
            s = re.sub(r"<[^>]+>", " ", s)
            s = re.sub(r"\s+", " ", s).strip()
    return clean_space(s)

def clean_price(raw: str) -> str:
    s = (raw or "").strip()
    if not s or s == "nan":
        return ""
    prices = re.findall(r'\$([0-9]{1,3}(?:,[0-9]{3})*(?:\.[0-9]{1,2})?)', s)
    if not prices:
        return s
    if len(prices) == 1:
        return prices[0]
    low, high = prices[0], prices[1]
    if low == high:
        return low
    return f"{low} - {high}"


# =========================
# DIMENSION PARSER
# =========================
def _norm_dim_text(t: str) -> str:
    t = (t or "")
    t = t.replace("\u2033", '"').replace("\u201c", '"').replace("\u201d", '"')
    t = t.replace("\u2019", "'").replace("\u2013", "-").replace("\u2014", "-")
    t = re.sub(r"[ \t]+", " ", t)
    return t.strip()

def _to_float_str(x: str) -> str:
    s = strip_inch((x or "").strip())
    if not s:
        return ""
    s = re.sub(r"^(\d+)\s*-\s*(\d+)\s*/\s*(\d+)$", r"\1 \2/\3", s)
    m = re.match(r"^(\d+)\s+(\d+)\s*/\s*(\d+)$", s)
    if m:
        whole, num, den = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return str(round(whole + (num / den), 4)).rstrip("0").rstrip(".")
    m = re.match(r"^(\d+)\s*/\s*(\d+)$", s)
    if m:
        num, den = int(m.group(1)), int(m.group(2))
        return str(round(num / den, 4)).rstrip("0").rstrip(".")
    if re.match(r"^\d+(\.\d+)?$", s):
        return s
    return ""

def _find_weight(dim_text: str) -> str:
    t = dim_text or ""
    m = re.search(r"(?:item\s*)?weight\s*[:\-\s]*([0-9]+(?:\.[0-9]+)?)", t, flags=re.I)
    if m:
        return m.group(1)
    m2 = re.search(r"\bfixture\s*weight\b[^0-9]*([0-9]+(?:\.[0-9]+)?)", t, flags=re.I)
    if m2:
        return m2.group(1)
    m3 = re.search(r"[A-Za-z][A-Za-z\s]+:\s*([0-9]+(?:\.[0-9]+)?)\s*lbs", t, flags=re.I)
    return m3.group(1) if m3 else ""

def _kv_value(t: str, keys) -> str:
    num = r'([0-9]+(?:\.[0-9]+)?(?:\s+[0-9]+/\d+)?(?:-[0-9]+/\d+)?)"?'
    for k in keys:
        pat = re.escape(k) if any(c in k for c in "/.()") else rf'\b{k}\b'
        m = re.search(pat + r'\s*:\s*' + num, t, flags=re.I)
        if m:
            return _to_float_str(m.group(1))
    return ""

def _kv_value_standalone(t: str, key: str) -> str:
    num = r'([0-9]+(?:\.[0-9]+)?(?:\s+[0-9]+/\d+)?(?:-[0-9]+/\d+)?)"?'
    m = re.search(r'(?:^|\n)\s*' + re.escape(key) + r'\s*:\s*' + num, t, flags=re.I)
    if m:
        return _to_float_str(m.group(1))
    return ""

def _kv_raw_value(t: str, keys) -> str:
    num = r'([0-9]+(?:\.[0-9]+)?(?:\s+[0-9]+/\d+)?(?:-[0-9]+/\d+)?)"?'
    for k in keys:
        pat = re.escape(k) if any(c in k for c in "/.()") else rf'\b{k}\b'
        m = re.search(pat + r'\s*:\s*' + num, t, flags=re.I)
        if m:
            return clean_space(m.group(1))
    return ""


# =========================
# ✅ FIX 2 + FIX 5 (v4):
#   _collect_shade_details() → compact "12, 7-7/8" format (values only, no key names)
#   Height column will NEVER receive shade height values
# =========================
def _collect_shade_details(t: str) -> str:
    """
    Extracts shade dimension values and returns them as compact comma-separated string.
    Example output: "12, 7-7/8"  (Fixture Width w/ Shade, Length/Height w/ Shade)

    Key names are NOT included in output — only the numeric values.
    Projection w/ Shade appended if present and different.
    """
    width_keys = [
        "Fixture Width w/ Shade",
        "Fixture Width with Shade",
    ]
    height_keys = [
        "Length/Height w/ Shade",
        "Length / Height with Shade",
        "Length/Height with Shade",
    ]
    projection_keys = [
        "Projection with Shade",
        "Projection W/ Shade",
        "Projection w/ Shade",
    ]
    num_pat = r'([0-9]+(?:\.[0-9]+)?(?:\s*[0-9]+/[0-9]+)?(?:-[0-9]+/[0-9]+)?)"?'

    def _find_first(keys):
        for k in keys:
            m = re.search(re.escape(k) + r'\s*:\s*' + num_pat, t, flags=re.I)
            if m:
                raw = m.group(1).strip()
                # Preserve fractional form (e.g. "7-7/8") — don't convert to decimal
                return strip_inch(raw) if strip_inch(raw) else raw
        return ""

    width_val      = _find_first(width_keys)
    height_val     = _find_first(height_keys)
    projection_val = _find_first(projection_keys)

    parts = []
    if width_val:
        parts.append(width_val)
    if height_val:
        parts.append(height_val)
    if projection_val and projection_val not in parts:
        parts.append(projection_val)

    return ", ".join(parts)


# =========================
# ✅ FIX 4: Wattage — শুধু number + W capture, trailing text বাদ
# =========================
def _extract_wattage(t: str) -> str:
    parts = []
    m = re.search(r"\bmax\.?\s*wattage\s*(?:per\s*socket)?\b\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*W\b", t, flags=re.I)
    if m:
        parts.append(f"{m.group(1)}W")
    else:
        m2 = re.search(r"\bmax\s*wattage\b[^0-9]*([0-9]+(?:\.[0-9]+)?)\s*W\b", t, flags=re.I)
        if m2:
            parts.append(f"{m2.group(1)}W")
    if not parts:
        m3 = re.search(r"\bmax\s*bulb\s*wattage\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*W\b", t, flags=re.I)
        if m3:
            parts.append(f"{m3.group(1)}W")
    if not parts:
        m4 = re.search(r"(?:^|\n)\s*wattage\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*W\b", t, flags=re.I)
        if m4:
            parts.append(f"{m4.group(1)}W")
    if not parts:
        m5 = re.search(r"\bwattage\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*W\b", t, flags=re.I)
        if m5:
            parts.append(f"{m5.group(1)}W")
    me = re.search(r"\benergy\s*efficiency\b\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*CFM\s*/\s*Watt\b", t, flags=re.I)
    if me:
        parts.append(f"{me.group(1)} CFM/Watt")
    return ", ".join(dict.fromkeys(p for p in parts if p))

def _extract_socket(t: str) -> str:
    sock, num = "", ""
    m = re.search(r"\bsocket\s*type(?:/integrated\s*led)?\b\s*:\s*([A-Za-z0-9\-_/]+)", t, flags=re.I)
    if m:
        sock = clean_space(m.group(1)).strip(",")
    m2 = re.search(r"\bnumber\s*of\s*sockets\b\s*:\s*([0-9]+)", t, flags=re.I)
    if m2:
        num = m2.group(1)
    if sock and num:
        return f"{sock}, {num}"
    return sock or num or ""


def _extract_canopy(t: str) -> str:
    m = re.search(r'Canopy\s*/?\s*Base\s*:\s*([^\n]+)', t, flags=re.I)
    if m:
        val = strip_inch(clean_space(m.group(1)))
        if val:
            return val
    v = _kv_raw_value(t, ["Canopy/Base Diameter", "Canopy / Base Diameter", "Canopy Diameter", "Base Diameter"])
    return strip_inch(v.strip()) if v else ""

def _extract_clearance(t: str) -> str:
    m = re.search(r"\bclearance\b\s*[:\-\s]*([0-9]+(?:\.[0-9]+)?(?:\s+[0-9]+/\d+)?(?:-[0-9]+/\d+)?)", t, flags=re.I)
    return _to_float_str(m.group(1)) if m else ""

def _extract_diagonal_depth(t: str) -> str:
    return _kv_value(t, ["Diagonal Depth"])

def _extract_frame_height(t: str) -> str:
    return _kv_value(t, ["Frame Height"])

def _extract_leg_height(t: str) -> str:
    return _kv_value(t, ["Leg Height"])

def _extract_removable_legs(t: str) -> str:
    m = re.search(r"\bremovable\s*legs?\b\s*:\s*(yes|no)", t, flags=re.I)
    return m.group(1).capitalize() if m else ""

def _extract_vault_mount(t: str) -> str:
    m = re.search(r"Vault Mount\s*:\s*([^\n]+)", t, flags=re.I)
    return clean_space(m.group(1)) if m else ""

def _extract_contract_grade(t: str) -> str:
    m = re.search(r"(Contract Grade[^\n]*)", t, flags=re.I)
    return clean_space(m.group(1)) if m else ""

def _extract_control_type(t: str) -> str:
    m = re.search(r"Control Type\s*:\s*([^\n]+)", t, flags=re.I)
    return clean_space(m.group(1)) if m else ""


def _parse_dimension_subsections(dim_text: str) -> dict:
    t = _norm_dim_text(dim_text or "")
    if not t:
        return {}
    desc_signals = [
        "details you'll appreciate", "care instructions",
        "designed by our team", "conforms to ul standards",
        "product specifications\n\naluminum",
    ]
    t_lower = t.lower()
    if any(sig in t_lower for sig in desc_signals):
        has_real_dim = any(re.search(p, t_lower) for p in [
            r'\bfixture width\b', r'\blength/height\b', r'\bcanopy/base\b',
            r'\bwidth\s*:\s*\d', r'\bheight\s*:\s*\d',
        ])
        if not has_real_dim:
            return {}
    lines = [ln.strip() for ln in re.split(r"[\r\n]+", t) if ln.strip()]
    if not lines:
        lines = [s.strip() for s in re.split(r"\s{2,}", t) if s.strip()]
    heading_pattern = re.compile(
        r'^(?:\#{1,4}\s*)?'
        r'('
        r'(?:\d+[\"\']?\s*(?:Width|Height|Depth|Shelf|Cabinet|Door|Piece|Set))'
        r'|(?:(?:Single|Double|Triple)\s+Door\s+Cabinet)'
        r'|(?:\d+[\"\']?\s+Shelf)'
        r'|(?:[A-Z][A-Za-z\s]+(?:Cabinet|Shelf|Section|Unit|Piece|Base|Top|Hutch|Drawer))'
        r')',
        re.I
    )
    sections = {}
    current_heading = ""
    current_lines = []
    for ln in lines:
        clean_ln = re.sub(r'^#{1,4}\s*', '', ln).strip()
        is_heading = False
        if ":" not in clean_ln and heading_pattern.match(clean_ln):
            is_heading = True
        elif ":" not in clean_ln and len(clean_ln) < 50 and not any(c.isdigit() for c in clean_ln[:3]):
            words = clean_ln.split()
            if 1 <= len(words) <= 6 and clean_ln[0].isupper():
                is_heading = True
        if is_heading and clean_ln:
            if current_heading and current_lines:
                sections[current_heading] = " | ".join(current_lines)
            current_heading = clean_ln
            current_lines = []
        else:
            if clean_ln:
                current_lines.append(clean_ln)
    if current_heading and current_lines:
        sections[current_heading] = " | ".join(current_lines)
    return sections


def _extract_additional_dimensions_as_dict(t: str) -> dict:
    known_keys_lower = {
        "width", "height", "depth", "diameter", "weight",
        "fixture width", "fixture width with shade", "fixture width w/ shade",
        "fixture width w/o shade",
        "length/height", "length / height", "length / height with shade",
        "length/height w/ shade", "length/height with shade",
        "projection", "projection with shade", "projection w/ shade",
        "overall diameter", "canopy/base diameter", "canopy / base diameter",
        "canopy diameter", "base diameter", "width/diameter",
        "canopy/base", "canopy / base",
        "seat width", "seat height", "seat depth", "arm height",
        "arm depth", "arm length", "arm width", "width with arms",
        "length", "overall length",
        "fixture weight", "item weight",
        "socket type", "socket type/integrated led", "number of sockets",
        "max. wattage", "max wattage", "max. wattage per socket",
        "max bulb wattage", "wattage",
        "energy efficiency", "clearance",
        "diagonal depth", "frame height", "leg height", "removable legs",
        "vault mount", "contract grade", "control type",
    }

    num_pat = r'([0-9]+(?:\.[0-9]+)?(?:\s*[0-9]+/[0-9]+)?(?:-[0-9]+/[0-9]+)?\s*(?:"|\'|lbs\.?|lb|in|ft|cm|mm|W|CFM/Watt)?)'
    pairs = re.findall(
        r'([A-Za-z][A-Za-z /\-\'\.]+?)\s*:\s*' + num_pat,
        t, flags=re.I
    )
    extra = {}
    for key_raw, val_raw in pairs:
        key_clean = clean_space(key_raw).strip()
        key_lower = key_clean.lower()
        if key_lower in known_keys_lower:
            continue
        val_clean = strip_inch(clean_space(val_raw).strip())
        if not val_clean:
            continue
        val_num = _to_float_str(re.sub(r'\s*(?:lbs?\.?|in|ft|cm|mm)\s*$', '', val_clean, flags=re.I))
        if val_num and key_clean not in extra:
            extra[key_clean] = val_num
    return extra


def parse_size_sections(dim_text: str) -> dict:
    t = str(dim_text or "").strip()
    if not t:
        return {}
    lines = [ln.strip() for ln in re.split(r"[\r\n]+", t) if ln.strip()]
    size_heading_pat = re.compile(r'^(\d+)["\u2033]\s*(.*)$')
    candidates = []
    for i, ln in enumerate(lines):
        m = size_heading_pat.match(ln)
        if m:
            num_key   = m.group(1)
            remainder = m.group(2).strip()
            full_name = f'{num_key}" {remainder}'.strip() if remainder else f'{num_key}"'
            candidates.append((num_key, full_name, i))
    if len(candidates) < 2:
        inline_candidates = []
        for m in re.finditer(r'(\d+)"\s+(?:Diameter|Width|Width/Diameter)\s*:', t):
            pos = m.start()
            before = t[:pos].rstrip()
            if before and before[-1] == ':':
                continue
            num_key   = m.group(1)
            full_name = f'{num_key}"'
            inline_candidates.append((num_key, full_name, pos))
        if len(inline_candidates) < 2:
            return {}
        sections = {}
        for i, (num_key, full_name, start) in enumerate(inline_candidates):
            end = inline_candidates[i + 1][2] if i + 1 < len(inline_candidates) else len(t)
            sections[num_key] = {"name": full_name, "text": t[start:end].strip()}
        return sections
    sections = {}
    for i, (num_key, full_name, line_idx) in enumerate(candidates):
        end_idx      = candidates[i + 1][2] if i + 1 < len(candidates) else len(lines)
        section_lines = lines[line_idx + 1: end_idx]
        sections[num_key] = {"name": full_name, "text": "\n".join(section_lines)}
    return sections


def _selected_size_from_legends(legends: dict) -> str:
    for label, val in legends.items():
        if label.lower().strip() in ("size", "overall width", "width", "diameter"):
            m = re.match(r'(\d+)', str(val).strip())
            if m:
                return m.group(1)
    return ""


def size_section_override(dim_fields: dict, dimension_text: str, legends: dict) -> dict:
    sections = parse_size_sections(dimension_text)
    if not sections:
        return dim_fields
    selected_size = _selected_size_from_legends(legends)
    if not selected_size or selected_size not in sections:
        return dim_fields
    sec_info = sections[selected_size]
    dim_fields["Size Name"] = sec_info["name"]
    section = sec_info["text"]
    t = _norm_dim_text(section)

    def _parse_val(raw: str) -> str:
        raw = strip_inch(raw)
        frac = re.match(r'^(\d+)-(\d+)/(\d+)$', raw)
        if frac:
            return str(round(int(frac.group(1)) + int(frac.group(2)) / int(frac.group(3)), 4)).rstrip("0").rstrip(".")
        return _to_float_str(raw)

    # ✅ FIX 5 (v4): Plain "Height:" ONLY — shade variants must NOT go to Height column
    # "Length/Height w/ Shade" and "Length/Height with Shade" are shade → Shade Details only
    if not dim_fields.get("Height"):
        m = re.search(
            r'(?<!\w)height\s*:\s*([0-9]+(?:[./\-][0-9]+(?:/[0-9]+)?)?)"?',
            t, re.I
        )
        if m:
            # Extra guard: check preceding text for shade indicators
            match_start = m.start()
            preceding = t[max(0, match_start - 40):match_start].lower()
            if "shade" not in preceding and "w/" not in preceding:
                dim_fields["Height"] = _parse_val(m.group(1))

    if not dim_fields.get("Weight"):
        m = re.search(r'\bweight\s*:\s*([0-9]+(?:\.[0-9]+)?)', t, re.I)
        if m:
            dim_fields["Weight"] = m.group(1)
    if not dim_fields.get("Canopy"):
        mc = re.search(r'Canopy\s*/?\s*Base\s*:\s*([^\n]+)', t, re.I)
        if mc:
            dim_fields["Canopy"] = strip_inch(clean_space(mc.group(1)))
    if not dim_fields.get("Clearance"):
        m = re.search(r'\bClearance\s*:\s*([0-9]+(?:[./\-][0-9]+(?:/[0-9]+)?)?)"?', t, re.I)
        if m:
            dim_fields["Clearance"] = _parse_val(m.group(1))

    # Shade Details from the size section
    shade = _collect_shade_details(t)
    if shade and not dim_fields.get("Shade Details"):
        dim_fields["Shade Details"] = shade
    return dim_fields


def parse_dimension_fields(dimension_text: str) -> dict:
    t = _norm_dim_text(dimension_text or "")
    result = {
        "Weight": "", "Width": "", "Depth": "", "Diameter": "", "Height": "",
        "Size Name": "",
        "Seat Width": "", "Seat Height": "", "Seat Depth": "", "Arm Height": "",
        "Shade Details": "", "Wattage": "", "Socket": "", "Canopy": "",
        "Length": "", "Arm Depth": "", "Arm Width": "",
        "Clearance": "",
        "Diagonal Depth": "", "Frame Height": "", "Leg Height": "", "Removable Legs": "",
        "Control Type": "", "Vault Mount": "", "Contract Grade": "",
    }
    if not t:
        return result

    result["Weight"] = _find_weight(t)

    # Width — standalone only, not shade variant
    w = _kv_value_standalone(t, "Width")
    if not w:
        m_fw = re.search(r'\bFixture Width\b(?!\s*w[/i])', t, re.I)
        if m_fw:
            w = _kv_value(t, ["Fixture Width"])

    # ✅ FIX 5 (v4): Height — explicitly exclude shade variants
    # Only capture plain "Height:" where preceding text has no shade indicator
    h = ""
    m_h = re.search(
        r'(?<!\w)Height\s*:\s*([0-9]+(?:\.[0-9]+)?(?:\s+[0-9]+/\d+)?(?:-[0-9]+/\d+)?)"?',
        t, flags=re.I
    )
    if m_h:
        match_start = m_h.start()
        preceding = t[max(0, match_start - 40):match_start].lower()
        # If "shade" or "w/" appears right before "Height:", it's a shade variant — skip
        if "shade" not in preceding and "w/" not in preceding:
            h = _to_float_str(m_h.group(1))

    # Non-shade Length/Height fallback
    if not h:
        m_lh = re.search(
            r'\bLength\s*/?\s*Height\b(?!\s*w[/i]|\s*with\s*Shade)\s*:\s*'
            r'([0-9]+(?:\.[0-9]+)?(?:\s+[0-9]+/\d+)?(?:-[0-9]+/\d+)?)"?',
            t, flags=re.I
        )
        if m_lh:
            h = _to_float_str(m_lh.group(1))

    # Depth / Projection (non-shade only)
    d = _kv_value(t, ["Depth"])
    if not d:
        m_pr = re.search(
            r'\bProjection\b(?!\s*w[/i]|\s*with\s*Shade)\s*:\s*'
            r'([0-9]+(?:\.[0-9]+)?(?:\s+[0-9]+/\d+)?(?:-[0-9]+/\d+)?)"?',
            t, flags=re.I
        )
        if m_pr:
            d = _to_float_str(m_pr.group(1))

    dia = _kv_value(t, [
        "Overall Diameter", "Diameter", "Width/Diameter",
        "Canopy/Base Diameter", "Canopy Diameter", "Base Diameter",
    ])

    length    = _kv_value(t, ["Length", "Overall Length"])
    arm_depth = _kv_value(t, ["Arm Depth", "Arm Length"])
    arm_width = _kv_value(t, ["Arm Width", "Width with Arms"])

    if w:         result["Width"]    = w
    if h:         result["Height"]   = h
    if d:         result["Depth"]    = d
    if dia:       result["Diameter"] = dia
    if length:    result["Length"]   = length
    if arm_depth: result["Arm Depth"] = arm_depth
    if arm_width: result["Arm Width"] = arm_width

    # ✅ FIX 2: Compact shade details — "12, 7-7/8"
    result["Shade Details"]  = _collect_shade_details(t)
    result["Wattage"]        = _extract_wattage(t)
    result["Socket"]         = _extract_socket(t)
    result["Canopy"]         = _extract_canopy(t)
    result["Clearance"]      = _extract_clearance(t)
    result["Diagonal Depth"] = _extract_diagonal_depth(t)
    result["Frame Height"]   = _extract_frame_height(t)
    result["Leg Height"]     = _extract_leg_height(t)
    result["Removable Legs"] = _extract_removable_legs(t)
    result["Control Type"]   = _extract_control_type(t)
    result["Vault Mount"]    = _extract_vault_mount(t)
    result["Contract Grade"] = _extract_contract_grade(t)

    for pattern, key in [
        (r"\bseat\s*height\b", "Seat Height"),
        (r"\bseat\s*width\b",  "Seat Width"),
        (r"\bseat\s*depth\b",  "Seat Depth"),
        (r"\barm\s*height\b",  "Arm Height"),
    ]:
        m = re.search(pattern + r'\s*[:\-\s]*([0-9]+(?:\.[0-9]+)?(?:\s+[0-9]+/\d+)?(?:-[0-9]+/\d+)?)"?', t, flags=re.I)
        if m:
            result[key] = _to_float_str(m.group(1))
    return result


def _extract_number_of_sockets(t: str) -> str:
    m = re.search(r"\bnumber\s*of\s*sockets\b\s*:\s*([0-9]+)", t, flags=re.I)
    return m.group(1) if m else ""

def _extract_max_wattage(t: str) -> str:
    m = re.search(r"\bmax\.?\s*wattage\s*(?:per\s*socket)?\b\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*W\b", t, flags=re.I)
    if m:
        return f"{m.group(1)}W"
    m2 = re.search(r"\bmax\s*wattage\b[^0-9]*([0-9]+(?:\.[0-9]+)?)\s*W\b", t, flags=re.I)
    if m2:
        return f"{m2.group(1)}W"
    return ""

def _extract_max_bulb_wattage(t: str) -> str:
    m = re.search(r"\bmax\s*bulb\s*wattage\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*W\b", t, flags=re.I)
    return f"{m.group(1)}W" if m else ""


def parse_wattage_socket_from_specs(product_specs_text: str) -> dict:
    t = _norm_dim_text(product_specs_text or "")
    return {
        "Wattage":            _extract_wattage(t),
        "Socket":             _extract_socket(t),
        "Number of Sockets":  _extract_number_of_sockets(t),
        "Max Wattage":        _extract_max_wattage(t),
        "Max Bulb Wattage":   _extract_max_bulb_wattage(t),
    }


def attr_size_fallback(dim_fields: dict, legends: dict, dimension_text: str = "") -> dict:
    if dim_fields.get("Diameter"):
        return dim_fields
    src = (dimension_text or "").lower()
    has_width = bool(re.search(r'(?:^|\n)\s*width\s*:', src, re.M))
    has_depth = bool(re.search(r'\bdepth\s*:', src))
    if has_width and has_depth:
        return dim_fields
    for label, val in legends.items():
        label_l = label.lower().strip()
        if label_l in ("overall diameter", "diameter"):
            m = re.match(r'^(\d+(?:\.\d+)?)', str(val).strip())
            if m:
                dim_fields["Diameter"] = m.group(1)
                return dim_fields
    return dim_fields


# =========================
# STOOL SECTIONS
# =========================
_STOOL_SECTION_PAT = re.compile(r'^((?:COUNTER|BAR)\s+(?:HEIGHT|STOOL))$', re.I)
_STOOL_KEYWORD_MAP = {
    "counter height": "counter", "counter stool": "counter",
    "bar height":     "bar",     "bar stool":     "bar",
}

def parse_stool_sections(dim_text: str) -> dict:
    lines = [ln.strip() for ln in re.split(r"[\r\n]+", dim_text or "") if ln.strip()]
    sections = {}
    current = None
    buf = []
    for ln in lines:
        if _STOOL_SECTION_PAT.match(ln):
            if current and buf:
                sections[current.lower()] = "\n".join(buf)
            current = ln.strip()
            buf = []
        else:
            if current:
                buf.append(ln)
    if current and buf:
        sections[current.lower()] = "\n".join(buf)
    return sections

def _stool_section_for_legends(sections: dict, legends: dict) -> str:
    attr_h = ""
    for label, val in legends.items():
        if label.lower().strip() == "height":
            attr_h = (val or "").lower()
            break
    target = "counter" if "counter" in attr_h else "bar" if "bar" in attr_h else None
    if not target:
        return list(sections.values())[0] if sections else ""
    for sec_name, sec_text in sections.items():
        for kw, mapping in _STOOL_KEYWORD_MAP.items():
            if kw in sec_name and mapping == target:
                return sec_text
    return list(sections.values())[0] if sections else ""

def stool_section_override(dim_fields: dict, dimension_text: str, legends: dict) -> dict:
    sections = parse_stool_sections(dimension_text)
    if not sections:
        return dim_fields
    sec_text = _stool_section_for_legends(sections, legends)
    if not sec_text:
        return dim_fields
    for field, pat in [
        ("Height",      r'\bheight\s*:\s*([0-9]+(?:[./\-][0-9]+(?:/[0-9]+)?)?)"?'),
        ("Width",       r'\bwidth\s*:\s*([0-9]+(?:[./\-][0-9]+(?:/[0-9]+)?)?)"?'),
        ("Depth",       r'\bdepth\s*:\s*([0-9]+(?:[./\-][0-9]+(?:/[0-9]+)?)?)"?'),
        ("Weight",      r'\bweight\s*:\s*([0-9]+(?:\.[0-9]+)?)'),
        ("Seat Height", r'\bseat\s*height\s*:\s*([0-9]+(?:[./\-][0-9]+(?:/[0-9]+)?)?)"?'),
    ]:
        if not dim_fields.get(field):
            m = re.search(pat, sec_text, re.I)
            if m:
                dim_fields[field] = _to_float_str(m.group(1))
    return dim_fields


# =========================
# FINISH / LEGENDS
# =========================
def extract_finish_from_legends(driver) -> str:
    try:
        legends = driver.find_elements(By.CSS_SELECTOR, 'legend[data-test-id^="prompt-for-product-attribute-"]')
    except Exception:
        legends = []
    items = []
    for leg in legends:
        try:
            full = clean_space(leg.text)
            label = full.split(":", 1)[0].strip() if full else ""
            label_l = label.lower()
            spans = leg.find_elements(By.CSS_SELECTOR, "span")
            sel_val = ""
            for sp in spans[::-1]:
                txt = clean_space(sp.text)
                if txt:
                    sel_val = txt
                    break
            if sel_val:
                items.append((label_l, sel_val))
        except Exception:
            continue
    if not items:
        return ""
    for label_l, val in items:
        if "wood finish" in label_l: return val
    for label_l, val in items:
        if "finish" in label_l: return val
    for label_l, val in items:
        if "material" in label_l: return val
    return items[-1][1]

def extract_finish(driver) -> str:
    v = extract_finish_from_legends(driver)
    if v:
        return v
    t = get_text_safe(driver, '[data-test-id="guided-accordion-header-attribute-value"]', timeout=1)
    if t:
        return t
    try:
        checked = driver.find_elements(By.CSS_SELECTOR, "ul[data-test-id^='guided-pip-step-'] input[type='radio']:checked")
        if checked:
            _id = checked[0].get_attribute("id") or ""
            if _id:
                lab = driver.find_elements(By.CSS_SELECTOR, f"label#accordion-label-{_id}")
                if lab:
                    t2 = clean_space(lab[0].text)
                    if t2:
                        return t2
    except Exception:
        pass
    return ""


def extract_all_legend_selectors(driver) -> dict:
    result = {}
    try:
        legends = driver.find_elements(By.CSS_SELECTOR, 'legend[data-test-id^="prompt-for-product-attribute-"]')
    except Exception:
        legends = []
    for leg in legends:
        try:
            full = clean_space(leg.text)
            if not full:
                continue
            label = full.split(":", 1)[0].strip()
            label_clean = re.sub(r"^Select\s+", "", label, flags=re.I).strip()
            spans = leg.find_elements(By.CSS_SELECTOR, "span")
            sel_val = ""
            for sp in spans[::-1]:
                txt = clean_space(sp.text)
                if txt:
                    sel_val = txt
                    break
            if not sel_val and ":" in full:
                sel_val = full.split(":", 1)[1].strip()
            if label_clean and sel_val:
                result[label_clean] = sel_val
        except Exception:
            continue
    return result


def extract_badges(driver) -> str:
    badges = []
    badge_selectors = [
        '[data-test-id="product-flag"]', '[data-test-id="product-badge"]',
        '.product-badge', '.pip-badge', '.product-flag',
        '[class*="badge"]', '[class*="flag"]',
    ]
    for css in badge_selectors:
        try:
            els = driver.find_elements(By.CSS_SELECTOR, css)
            for el in els:
                txt = clean_space(el.text)
                if txt and len(txt) < 80 and txt not in badges:
                    badges.append(txt)
        except Exception:
            continue
    return " | ".join(badges) if badges else ""


def _jsonld_description(driver) -> str:
    try:
        scripts = driver.find_elements(By.CSS_SELECTOR, 'script[type="application/ld+json"]')
        for sc in scripts:
            raw = (sc.get_attribute("innerText") or "").strip()
            if not raw:
                continue
            try:
                data = json.loads(raw)
            except Exception:
                continue
            def walk(obj):
                if isinstance(obj, dict):
                    if "description" in obj and isinstance(obj["description"], str) and obj["description"].strip():
                        return html_to_text(obj["description"])
                    for v in obj.values():
                        r = walk(v)
                        if r: return r
                elif isinstance(obj, list):
                    for it in obj:
                        r = walk(it)
                        if r: return r
                return ""
            got = walk(data)
            if got: return got
    except Exception:
        pass
    return ""

def extract_overview_description(driver) -> str:
    targets = {"overview", "details", "description"}
    click_if_exists(driver, '[data-accordion-list="product"][data-accordion-item="0product"] button', timeout=2)
    time.sleep(0.25)
    try:
        els = driver.find_elements(By.CSS_SELECTOR, '#accordion-panel-0product span.rich-text')
        if els:
            txt = html_to_text(clean_space(els[0].text))
            if txt: return txt
    except Exception:
        pass
    try:
        items = driver.find_elements(By.CSS_SELECTOR, '[data-accordion-list="product"] [data-accordion-item]')
        for it in items:
            head = it.find_elements(By.CSS_SELECTOR, '[data-test-id="product-accordion-heading"]')
            if not head: continue
            h = clean_space(head[0].text).lower()
            if h in targets:
                btn = it.find_elements(By.CSS_SELECTOR, "button")
                if btn:
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn[0])
                    time.sleep(0.2)
                    try: btn[0].click()
                    except Exception: driver.execute_script("arguments[0].click();", btn[0])
                    time.sleep(0.35)
                rt = it.find_elements(By.CSS_SELECTOR, "span.rich-text")
                if rt:
                    txt = html_to_text(clean_space(rt[0].text))
                    if txt: return txt
    except Exception:
        pass
    j = _jsonld_description(driver)
    if j: return j
    try:
        meta = driver.find_elements(By.CSS_SELECTOR, 'meta[name="description"]')
        if meta:
            c = html_to_text(meta[0].get_attribute("content") or "")
            if c: return c
    except Exception:
        pass
    return ""


def _extract_subsection_from_overview(driver, subsection_title: str) -> str:
    click_if_exists(driver, '[data-accordion-list="product"][data-accordion-item="0product"] button', timeout=2)
    time.sleep(0.25)
    try:
        panel = driver.find_elements(By.CSS_SELECTOR, '#accordion-panel-0product')
        if not panel:
            items = driver.find_elements(By.CSS_SELECTOR, '[data-accordion-list="product"] [data-accordion-item]')
            for it in items:
                head = it.find_elements(By.CSS_SELECTOR, '[data-test-id="product-accordion-heading"]')
                if head and clean_space(head[0].text).lower() == "overview":
                    btn = it.find_elements(By.CSS_SELECTOR, "button")
                    if btn:
                        driver.execute_script("arguments[0].click();", btn[0])
                        time.sleep(0.35)
                    panel = [it]
                    break
        if panel:
            result = driver.execute_script("""
                var panel = arguments[0];
                var target = arguments[1].toLowerCase().trim();
                var headings = panel.querySelectorAll('h3, h4, h5, strong, b');
                for (var i = 0; i < headings.length; i++) {
                    var hText = (headings[i].innerText || '').toLowerCase().trim();
                    if (hText === target || hText.indexOf(target) !== -1) {
                        var collected = [];
                        var next = headings[i].nextElementSibling
                            || headings[i].parentElement.nextElementSibling;
                        for (var j = 0; j < 15 && next; j++) {
                            var tag = (next.tagName || '').toLowerCase();
                            if (tag === 'h3' || tag === 'h4' || tag === 'h5') break;
                            var innerH = next.querySelectorAll('h3, h4, h5');
                            if (innerH.length > 0) break;
                            var t = (next.innerText || '').trim();
                            if (t) collected.push(t);
                            next = next.nextElementSibling;
                        }
                        if (collected.length > 0) return collected.join(' | ');
                        var parent = headings[i].parentElement;
                        if (parent) {
                            var ul = parent.querySelector('ul');
                            if (!ul) ul = parent.nextElementSibling;
                            if (ul && ul.tagName && ul.tagName.toLowerCase() === 'ul') {
                                var lis = ul.querySelectorAll('li');
                                var items = [];
                                for (var k = 0; k < lis.length; k++) {
                                    var lt = (lis[k].innerText || '').trim();
                                    if (lt) items.push(lt);
                                }
                                if (items.length > 0) return items.join(' | ');
                            }
                        }
                    }
                }
                return '';
            """, panel[0], subsection_title)
            if result and clean_space(result):
                return clean_space(result)
    except Exception:
        pass
    return ""

def extract_details_youll_appreciate(driver) -> str:
    return _extract_subsection_from_overview(driver, "Details You'll Appreciate")

def extract_product_specifications(driver) -> str:
    return _extract_subsection_from_overview(driver, "Product Specifications")

def extract_care_instructions(driver) -> str:
    return _extract_subsection_from_overview(driver, "Care Instructions")


def extract_dimensions_text(driver) -> str:
    def looks_like_specs(txt: str) -> bool:
        t_lower = (txt or "").lower()
        strict_patterns = [
            r'\bwidth\s*:\s*\d', r'\bheight\s*:\s*\d', r'\bdepth\s*:\s*\d',
            r'\bdiameter\s*:\s*\d', r'\bweight\s*:\s*\d', r'\blength\s*:\s*\d',
            r'\bclearance\s*:\s*\d', r'\bseat\s+(?:width|height|depth)\s*:\s*\d',
            r'\barm\s+(?:height|depth|width)\s*:\s*\d', r'\bleg\s+height\s*:\s*\d',
            r'\bfixture\s+width\s*(?:w/)?\s*(?:shade)?\s*:\s*\d',
            r'\bwidth/diameter\s*:\s*\d',
            r'\bcanopy\s*/?\s*base\s*:\s*',
            r'\blength\s*/\s*height\s*(?:w/)?\s*(?:shade)?\s*:\s*\d',
            r'\bprojection\s*(?:w/)?\s*(?:shade)?\s*:\s*\d',
            r'^\d+"\s+(?:semi-flush|pendant|chandelier|sconce|flush)',
        ]
        return any(re.search(p, t_lower, re.M) for p in strict_patterns)

    def is_description_text(txt: str) -> bool:
        t_lower = (txt or "").lower()
        desc_signals = [
            "details you'll appreciate", "care instructions",
            "product specifications", "designed by our team",
            "conforms to ul standards",
            "socket type", "number of sockets",
            "max. wattage", "max wattage", "max bulb wattage",
        ]
        has_desc = any(sig in t_lower for sig in desc_signals)
        has_dims = looks_like_specs(txt)
        if has_desc and not has_dims:
            return True
        return False

    try:
        items = driver.find_elements(By.CSS_SELECTOR, '[data-accordion-list="product"] [data-accordion-item]')
        for it in items:
            head = it.find_elements(By.CSS_SELECTOR, '[data-test-id="product-accordion-heading"]')
            if not head:
                continue
            h = clean_space(head[0].text).lower()
            if h != "dimensions":
                continue
            btn = it.find_elements(By.CSS_SELECTOR, "button")
            if btn:
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn[0])
                time.sleep(0.2)
                try:
                    btn[0].click()
                except Exception:
                    driver.execute_script("arguments[0].click();", btn[0])
                time.sleep(0.4)
            panel_id = ""
            try:
                panel_id = (btn[0].get_attribute("aria-controls") or "").strip() if btn else ""
            except Exception:
                pass
            if panel_id:
                panel = driver.find_elements(By.CSS_SELECTOR, f"#{panel_id}")
                if panel:
                    try:
                        txt = driver.execute_script("return arguments[0].innerText || '';", panel[0])
                    except Exception:
                        txt = clean_space(panel[0].text)
                    txt = (txt or "").strip()
                    if txt and not is_description_text(txt):
                        return txt
            rt = it.find_elements(By.CSS_SELECTOR, "span.rich-text")
            if rt:
                try:
                    txt = driver.execute_script("return arguments[0].innerText || '';", rt[0])
                except Exception:
                    txt = rt[0].text
                txt = (txt or "").strip()
                if txt and not is_description_text(txt):
                    return txt
            full = clean_space(it.text)
            heading_txt = clean_space(head[0].text)
            body = full.replace(heading_txt, "", 1).strip()
            if body and not is_description_text(body):
                return body
    except Exception:
        pass

    for panel_idx in range(6):
        try:
            click_if_exists(
                driver,
                f'[data-accordion-list="product"][data-accordion-item="{panel_idx}product"] button',
                timeout=2
            )
            time.sleep(0.25)
            panels = driver.find_elements(By.CSS_SELECTOR, f'#accordion-panel-{panel_idx}product span.rich-text')
            if panels:
                try:
                    txt = driver.execute_script("return arguments[0].innerText || '';", panels[0])
                except Exception:
                    txt = panels[0].text
                txt = (txt or "").strip()
                if txt and looks_like_specs(txt) and not is_description_text(txt):
                    return txt
        except Exception:
            continue

    try:
        items = driver.find_elements(By.CSS_SELECTOR, '[data-accordion-list="product"] [data-accordion-item]')
        for it in items:
            head = it.find_elements(By.CSS_SELECTOR, '[data-test-id="product-accordion-heading"]')
            if not head:
                continue
            h = clean_space(head[0].text).lower()
            if h in {"overview", "details", "description", "shipping + returns",
                      "shipping and returns", "shipping", "assembly instructions",
                      "assembly", "reviews", "q&a"}:
                continue
            btn = it.find_elements(By.CSS_SELECTOR, "button")
            if btn:
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn[0])
                time.sleep(0.2)
                try:
                    btn[0].click()
                except Exception:
                    driver.execute_script("arguments[0].click();", btn[0])
                time.sleep(0.35)
            panel_id = ""
            try:
                panel_id = (btn[0].get_attribute("aria-controls") or "").strip() if btn else ""
            except Exception:
                pass
            if panel_id:
                panel = driver.find_elements(By.CSS_SELECTOR, f"#{panel_id}")
                if panel:
                    try:
                        txt = driver.execute_script("return arguments[0].innerText || '';", panel[0])
                        txt = (txt or "").strip()
                    except Exception:
                        txt = clean_space(panel[0].text)
                    if txt and looks_like_specs(txt) and not is_description_text(txt):
                        return txt
    except Exception:
        pass

    try:
        body_text = driver.execute_script("return document.body.innerText || '';") or ""
        lines = [ln.strip() for ln in re.split(r"[\r\n]+", body_text) if ln.strip()]
        dim_lines = []
        dim_keywords = [
            "fixture width", "length/height", "length / height",
            "canopy/base", "canopy / base",
            "projection", "fixture weight",
            "width:", "height:", "depth:", "diameter:",
            "width/diameter:", "clearance:",
        ]
        size_heading_pat = re.compile(r'^\d+"\s+\w')
        collecting = False
        for ln in lines:
            ln_lower = ln.lower()
            is_size_heading = bool(size_heading_pat.match(ln))
            is_dim_line = any(kw in ln_lower for kw in dim_keywords)
            if is_size_heading:
                collecting = True
                dim_lines.append(ln)
            elif collecting and (is_dim_line or ln_lower.startswith("canopy")):
                dim_lines.append(ln)
            elif is_dim_line:
                dim_lines.append(ln)
            elif collecting and len(dim_lines) > 0:
                pass
        if dim_lines:
            result = "\n".join(dim_lines[:80])
            if looks_like_specs(result):
                return result
    except Exception:
        pass

    return ""


def extract_shipping_returns(driver) -> str:
    targets = {"shipping + returns", "shipping and returns", "shipping returns", "shipping"}
    try:
        items = driver.find_elements(By.CSS_SELECTOR, '[data-accordion-list="product"] [data-accordion-item]')
        for it in items:
            head = it.find_elements(By.CSS_SELECTOR, '[data-test-id="product-accordion-heading"]')
            if not head: continue
            h = clean_space(head[0].text).lower()
            if h not in targets: continue
            btn = it.find_elements(By.CSS_SELECTOR, "button")
            if btn:
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn[0])
                time.sleep(0.2)
                try: btn[0].click()
                except Exception: driver.execute_script("arguments[0].click();", btn[0])
                time.sleep(0.35)
            panel_id = ""
            try:
                panel_id = (btn[0].get_attribute("aria-controls") or "").strip() if btn else ""
            except Exception:
                pass
            if panel_id:
                panel = driver.find_elements(By.CSS_SELECTOR, f"#{panel_id}")
                if panel:
                    return html_to_text(clean_space(panel[0].text))
            rt = it.find_elements(By.CSS_SELECTOR, "span.rich-text")
            if rt:
                return html_to_text(clean_space(rt[0].text))
            full = html_to_text(clean_space(it.text))
            heading_text = clean_space(head[0].text)
            return full.replace(heading_text, "", 1).strip()
    except Exception:
        pass
    return ""


def extract_assembly_instructions_url(driver) -> str:
    targets = {"assembly instructions", "assembly"}
    try:
        items = driver.find_elements(By.CSS_SELECTOR, '[data-accordion-list="product"] [data-accordion-item]')
        for it in items:
            head = it.find_elements(By.CSS_SELECTOR, '[data-test-id="product-accordion-heading"]')
            if not head: continue
            h = clean_space(head[0].text).lower()
            if h not in targets: continue
            btn = it.find_elements(By.CSS_SELECTOR, "button")
            if btn:
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn[0])
                time.sleep(0.2)
                try: btn[0].click()
                except Exception: driver.execute_script("arguments[0].click();", btn[0])
                time.sleep(0.35)
            links = it.find_elements(By.CSS_SELECTOR, "a[href]")
            for lnk in links:
                href = (lnk.get_attribute("href") or "").strip()
                if href and (".pdf" in href.lower() or "instruction" in href.lower()):
                    return href
            panel_id = ""
            try:
                panel_id = (btn[0].get_attribute("aria-controls") or "").strip() if btn else ""
            except Exception:
                pass
            if panel_id:
                panel = driver.find_elements(By.CSS_SELECTOR, f"#{panel_id}")
                if panel:
                    for lnk in panel[0].find_elements(By.CSS_SELECTOR, "a[href]"):
                        href = (lnk.get_attribute("href") or "").strip()
                        if href and ".pdf" in href.lower():
                            return href
    except Exception:
        pass
    try:
        for lnk in driver.find_elements(By.CSS_SELECTOR, 'a[href*="assembly"], a[href*="instruction"]'):
            href = (lnk.get_attribute("href") or "").strip()
            if href and ".pdf" in href.lower():
                return href
    except Exception:
        pass
    return ""


def extract_product_family_id(product_name: str) -> str:
    n = clean_space(product_name).replace(",", " ")
    parts = [p for p in n.split(" ") if p.strip()]
    return " ".join(parts[:3]) if parts else ""

def get_variation_radio_inputs(driver):
    radios = []
    seen = set()
    try:
        inputs = driver.find_elements(By.CSS_SELECTOR, 'ul[data-test-id="product-attributes"] input[type="radio"]')
        for inp in inputs:
            _id = inp.get_attribute("id") or ""
            if _id and _id not in seen:
                seen.add(_id)
                radios.append(inp)
    except Exception:
        pass
    return radios

def click_radio_by_id(driver, rid: str) -> bool:
    try:
        lab = driver.find_elements(By.CSS_SELECTOR, f'label[for="{rid}"]')
        if lab:
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", lab[0])
            time.sleep(0.2)
            try: lab[0].click()
            except Exception: driver.execute_script("arguments[0].click();", lab[0])
            return True
    except Exception:
        pass
    return False

def get_main_image_url(driver) -> str:
    try:
        imgs = driver.find_elements(By.CSS_SELECTOR,
            '[data-test-id^="thumbnail-widget-img"] img, '
            '[data-test-id="thumbnail-widget-img-0"]')
        for img in imgs:
            srcset = img.get_attribute("srcset") or img.get_attribute("data-srcset") or ""
            if srcset:
                entries = [e.strip() for e in srcset.split(",") if e.strip()]
                best_url, best_w = "", 0
                for entry in entries:
                    parts = entry.split()
                    if len(parts) >= 2:
                        w_str = parts[-1].replace("w", "")
                        try:
                            w = int(w_str)
                            if w > best_w:
                                best_w = w
                                best_url = parts[0]
                        except ValueError:
                            pass
                if best_url:
                    return clean_space(best_url)
    except Exception:
        pass
    try:
        og = driver.find_elements(By.CSS_SELECTOR, 'meta[property="og:image"]')
        if og:
            url = clean_space(og[0].get_attribute("content") or "")
            url = re.sub(r'(img\d+)c\.jpg', r'\1o.jpg', url)
            return url
    except Exception:
        pass
    try:
        for im in driver.find_elements(By.CSS_SELECTOR, 'img'):
            src = (im.get_attribute("src") or "").strip()
            if src and ("assets.rjimgs.com" in src or "rjimgs" in src):
                src = re.sub(r'(img\d+)c\.jpg', r'\1o.jpg', src)
                return src
    except Exception:
        pass
    return ""


def extract_list_price(driver) -> str:
    selectors = [
        '[data-test-id="product-price"]', '[data-test-id="price-display"]',
        '.product-price', '.pip-price',
    ]
    for css in selectors:
        try:
            els = driver.find_elements(By.CSS_SELECTOR, css)
            for el in els:
                txt = clean_space(el.text)
                if txt and "$" in txt:
                    return clean_price(txt)
        except Exception:
            continue
    try:
        scripts = driver.find_elements(By.CSS_SELECTOR, 'script[type="application/ld+json"]')
        for sc in scripts:
            raw = (sc.get_attribute("innerText") or "").strip()
            if not raw:
                continue
            try:
                data = json.loads(raw)
            except Exception:
                continue
            def find_price(obj):
                if isinstance(obj, dict):
                    if "price" in obj:
                        return str(obj["price"])
                    for v in obj.values():
                        r = find_price(v)
                        if r: return r
                elif isinstance(obj, list):
                    for it in obj:
                        r = find_price(it)
                        if r: return r
                return ""
            p = find_price(data)
            if p:
                return clean_price(f"${p}")
    except Exception:
        pass
    return ""


def connect_driver():
    opts = Options()
    opts.add_argument("--start-maximized")
    return webdriver.Chrome(options=opts)


FIXED_COLS = [
    "Manufacturer", "Source", "Image URL", "Product Name", "SKU", "Product Family Id",
    "Description", "Weight", "Width", "Depth", "Diameter", "Length", "Height",
    "Size Name",
    "Price", "Finish", "Dimension",
    "Seat Width", "Seat Height", "Seat Depth", "Arm Height", "Arm Depth", "Arm Width",
    "Shade Details", "Wattage", "Socket", "Canopy", "Clearance",
    "Number of Sockets", "Max Wattage", "Max Bulb Wattage",
    "Diagonal Depth", "Frame Height", "Leg Height", "Removable Legs",
    "Control Type", "Vault Mount", "Contract Grade",
    "Details You'll Appreciate", "Product Specifications", "Care Instructions",
    "Shipping Info", "Assembly Instructions URL", "Badges",
]

SEEN_DYNAMIC_COLS = set()


def register_dynamic_cols(row_dict: dict):
    for k in row_dict:
        if k.startswith("Attr: ") or k.startswith("Dims: ") or k.startswith("Dim: "):
            SEEN_DYNAMIC_COLS.add(k)


def save_now(out_rows):
    if not out_rows:
        return
    dynamic_attr_keys = sorted([k for k in SEEN_DYNAMIC_COLS if k.startswith("Attr: ")])
    dynamic_dims_keys = sorted([k for k in SEEN_DYNAMIC_COLS if k.startswith("Dims: ")])
    dynamic_dim_keys  = sorted([k for k in SEEN_DYNAMIC_COLS if k.startswith("Dim: ")])
    final_cols = FIXED_COLS + dynamic_dim_keys + dynamic_attr_keys + dynamic_dims_keys

    clean_rows = []
    for row in out_rows:
        clean_row = {col: row.get(col, "") for col in final_cols}
        clean_rows.append(clean_row)

    df_out = pd.DataFrame(clean_rows, columns=final_cols)
    target = OUTPUT_XLSX
    for attempt in range(5):
        try:
            df_out.to_excel(target, index=False)
            print(f"✅ Saved {len(df_out)} rows → {target}")
            return
        except PermissionError:
            ts = datetime.datetime.now().strftime("%H%M%S")
            target = OUTPUT_XLSX.replace(".xlsx", f"_autosave_{ts}.xlsx")
            print(f"⚠️  File locked. Saving as: {target}")
            time.sleep(1.5)
    print(f"❌ Could not save after 5 attempts.")


# =========================
# MAIN SCRAPER
# =========================
def scrape_details_from_excel():
    df_in = pd.read_excel(INPUT_XLSX)
    if "Product URL" not in df_in.columns:
        raise Exception("Input Excel must contain 'Product URL' column")

    driver = connect_driver()
    wait = WebDriverWait(driver, WAIT_TIMEOUT)

    out_rows = []
    global_index = 0
    base_product_count = 0

    try:
        for _, row in df_in.iterrows():
            base_url = str(row.get("Product URL") or "").strip()
            if not base_url:
                continue

            base_img     = str(row.get("Image URL") or "").strip()
            product_name = clean_space(str(row.get("Product Name") or ""))
            list_price   = clean_space(str(row.get("List Price") or ""))

            global_index += 1
            base_product_count += 1

            print(f"\n[{base_product_count}] {base_url}")

            driver.get(base_url)
            time.sleep(POLITE_DELAY)

            try:
                wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, '[data-test-id="product-title"], h1')))
            except Exception:
                pass

            title = get_text_safe(driver, '[data-test-id="product-title"]', timeout=1)
            if title:
                product_name = title

            product_family_id = extract_product_family_id(product_name)

            live_price = extract_list_price(driver)
            if live_price:
                list_price = live_price

            desc            = html_to_text(extract_overview_description(driver))
            dimension       = extract_dimensions_text(driver)
            dim_fields      = parse_dimension_fields(dimension)
            dim_subsections = _parse_dimension_subsections(dimension)
            extra_dims      = _extract_additional_dimensions_as_dict(_norm_dim_text(dimension))

            details_appreciate = html_to_text(extract_details_youll_appreciate(driver))
            prod_specs         = html_to_text(extract_product_specifications(driver))
            care_instr         = html_to_text(extract_care_instructions(driver))
            shipping_info      = html_to_text(extract_shipping_returns(driver))
            assembly_url       = extract_assembly_instructions_url(driver)
            badges             = extract_badges(driver)
            all_legends        = extract_all_legend_selectors(driver)
            radios             = get_variation_radio_inputs(driver)

            spec_number_of_sockets = ""
            spec_max_wattage = ""
            spec_max_bulb_wattage = ""

            if prod_specs:
                specs_parsed = parse_wattage_socket_from_specs(prod_specs)
                if not dim_fields["Wattage"] and specs_parsed["Wattage"]:
                    dim_fields["Wattage"] = specs_parsed["Wattage"]
                if not dim_fields["Socket"] and specs_parsed["Socket"]:
                    dim_fields["Socket"] = specs_parsed["Socket"]
                spec_number_of_sockets = specs_parsed["Number of Sockets"]
                spec_max_wattage       = specs_parsed["Max Wattage"]
                spec_max_bulb_wattage  = specs_parsed["Max Bulb Wattage"]

            dim_fields = attr_size_fallback(dim_fields, all_legends, dimension)
            dim_fields = size_section_override(dim_fields, dimension, all_legends)
            dim_fields = stool_section_override(dim_fields, dimension, all_legends)

            def build_row(sku_val, finish_val, img_val, legend_overrides=None, df_override=None, extra_dims_override=None):
                df = df_override if df_override else dim_fields
                ed = extra_dims_override if extra_dims_override else extra_dims
                r = {
                    "Manufacturer":              VENDOR_NAME,
                    "Source":                    base_url,
                    "Image URL":                 img_val,
                    "Product Name":              product_name,
                    "SKU":                       sku_val,
                    "Product Family Id":         product_family_id,
                    "Description":               desc,
                    "Weight":                    df["Weight"],
                    "Width":                     df["Width"],
                    "Depth":                     df["Depth"],
                    "Diameter":                  df["Diameter"],
                    "Length":                    df["Length"],
                    "Height":                    df["Height"],
                    "Size Name":                 df.get("Size Name", ""),
                    "Price":                     list_price,
                    "Finish":                    finish_val,
                    "Dimension":                 dimension,
                    "Seat Width":                df["Seat Width"],
                    "Seat Height":               df["Seat Height"],
                    "Seat Depth":                df["Seat Depth"],
                    "Arm Height":                df["Arm Height"],
                    "Arm Depth":                 df["Arm Depth"],
                    "Arm Width":                 df["Arm Width"],
                    "Shade Details":             df["Shade Details"],
                    "Wattage":                   df["Wattage"],
                    "Socket":                    df["Socket"],
                    "Canopy":                    df["Canopy"],
                    "Clearance":                 df["Clearance"],
                    "Diagonal Depth":            df["Diagonal Depth"],
                    "Frame Height":              df["Frame Height"],
                    "Leg Height":                df["Leg Height"],
                    "Removable Legs":            df["Removable Legs"],
                    "Control Type":              df["Control Type"],
                    "Vault Mount":               df["Vault Mount"],
                    "Contract Grade":            df["Contract Grade"],
                    "Details You'll Appreciate": details_appreciate,
                    "Product Specifications":    prod_specs,
                    "Care Instructions":         care_instr,
                    "Number of Sockets":         spec_number_of_sockets,
                    "Max Wattage":               spec_max_wattage,
                    "Max Bulb Wattage":          spec_max_bulb_wattage,
                    "Shipping Info":             shipping_info,
                    "Assembly Instructions URL": assembly_url,
                    "Badges":                    badges,
                }
                for ek, ev in ed.items():
                    r[f"Dim: {ek}"] = ev
                current_legends = legend_overrides if legend_overrides else all_legends
                for label, val in current_legends.items():
                    r[f"Attr: {label}"] = val
                for heading, content in dim_subsections.items():
                    r[f"Dims: {heading}"] = content
                register_dynamic_cols(r)
                return r

            if not radios:
                sku    = extract_current_sku(driver) or sku_fallback(VENDOR_NAME, CATEGORY_NAME, global_index)
                finish = extract_finish(driver)
                img    = get_main_image_url(driver) or base_img
                out_rows.append(build_row(sku, finish, img))
            else:
                for vi, inp in enumerate(radios, start=1):
                    rid = inp.get_attribute("id") or ""
                    if not rid:
                        continue
                    click_radio_by_id(driver, rid)
                    time.sleep(0.8)

                    sku = extract_current_sku(driver)
                    if not sku:
                        sku = sku_fallback(VENDOR_NAME, CATEGORY_NAME, int(f"{global_index}{vi}"))

                    finish          = extract_finish(driver)
                    img             = get_main_image_url(driver) or base_img
                    current_legends = extract_all_legend_selectors(driver)

                    vp = extract_list_price(driver)
                    if vp:
                        list_price = vp

                    var_dim = dict(dim_fields)

                    sections = parse_size_sections(dimension)
                    if sections:
                        var_dim["Width"] = var_dim["Depth"] = var_dim["Diameter"] = ""
                        var_dim["Height"] = var_dim["Weight"] = ""
                        var_dim["Shade Details"] = ""
                        var_dim["Size Name"] = ""

                    var_dim = attr_size_fallback(var_dim, current_legends, dimension)
                    var_dim = size_section_override(var_dim, dimension, current_legends)
                    var_dim = stool_section_override(var_dim, dimension, current_legends)

                    if prod_specs:
                        specs_parsed = parse_wattage_socket_from_specs(prod_specs)
                        if not var_dim.get("Wattage") and specs_parsed["Wattage"]:
                            var_dim["Wattage"] = specs_parsed["Wattage"]
                        if not var_dim.get("Socket") and specs_parsed["Socket"]:
                            var_dim["Socket"] = specs_parsed["Socket"]

                    var_extra = dict(extra_dims)
                    if sections:
                        selected_size = _selected_size_from_legends(current_legends)
                        if selected_size and selected_size in sections:
                            section_text = _norm_dim_text(sections[selected_size]["text"])
                            var_extra = _extract_additional_dimensions_as_dict(section_text)

                    out_rows.append(build_row(
                        sku, finish, img,
                        legend_overrides=current_legends,
                        df_override=var_dim,
                        extra_dims_override=var_extra,
                    ))

            if base_product_count % AUTOSAVE_EVERY == 0:
                save_now(out_rows)

    finally:
        try:
            driver.quit()
        except Exception:
            pass

    save_now(out_rows)
    print(f"\n{'='*50}")
    print(f"Done! Total rows: {len(out_rows)}")
    print(f"Saved: {OUTPUT_XLSX}")


if __name__ == "__main__":
    scrape_details_from_excel()