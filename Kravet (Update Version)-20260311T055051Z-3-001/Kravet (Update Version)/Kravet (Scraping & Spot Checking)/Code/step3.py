# step3.py
# Extract Width, Depth, Diameter, Height, Length (inches-only) + Weight (lb-only) + extra fields
# Fixed column order:
# Product URL, Image URL, Product Name, SKU, Description,
# Width, Depth, Diameter, Height, Length, Weight, Finish, Color,
# Socket, Wattage, Lightsource, Color Temperature, Extension, Rating, Shade Details, Base, Canopy, Chain Length,
# Seat Number, Base/Foot Type, COM Available, COM, COL, COT, Arm Height, Seat Height, Seat Depth, Cushion

import re
import pandas as pd
from fractions import Fraction

# --------- I/O ---------
in_path  = "kravet_Nightstands_step2_details.xlsx"
out_path = "kravet_Nightstands_step2_with_dims_plus.xlsx"

# --------- Load ---------
df = pd.read_excel(in_path)

# Clean/normalize Details text
details_series = df.get("Details", pd.Series([""] * len(df))).fillna("").astype(str)
details_series = details_series.str.replace("\u00a0", " ", regex=False)  # normalize NBSP

def extract_key(details_text: str, keys) -> str:
    """
    Pulls the value for the first matching key from a comma- or semicolon-
    separated 'Key: Value' string. Case-insensitive.
    Matches lazily up to the next delimiter or end-of-string.
    """
    if isinstance(keys, str):
        keys = [keys]

    # tolerant delimiter class: comma, semicolon, or pipe
    for key in keys:
        m = re.search(
            rf"(?is)\b{re.escape(key)}\s*:\s*(.+?)(?:\s*[;,|]\s*\b[A-Za-z][A-Za-z ./&-]*:|$)",
            details_text
        )
        if m:
            return m.group(1).strip()
    # basic fallback (up to next comma/semicolon/pipe)
    for key in keys:
        m = re.search(rf"(?i)\b{re.escape(key)}\s*:\s*([^,;|]+)", details_text)
        if m:
            return m.group(1).strip()
    return ""

# --------- Inches-only helpers ---------
# Matches: 12", 12.5", 12 1/2", 1/4", 12 in, 12 in., 12 inch, 12 inches, 28in
INCH_PATTERN = re.compile(
    r'(?i)(?P<val>\d+(?:\.\d+)?(?:\s+\d+/\d+)?|\d+/\d+)\s*(?:["”]|in\.?|inch(?:es)?)\b'
)

def _to_float_str(num_text: str) -> str:
    """Convert '12', '12.5', '12 1/2', '1/4' -> decimal string (no trailing .0)"""
    num_text = num_text.strip()

    # mixed fraction "12 1/2"
    if " " in num_text and "/" in num_text:
        whole, frac = num_text.split(None, 1)
        try:
            val = float(whole) + float(Fraction(frac))
            return f"{val:.4f}".rstrip("0").rstrip(".")
        except Exception:
            pass

    # pure fraction "1/4"
    if "/" in num_text and " " not in num_text:
        try:
            val = float(Fraction(num_text))
            return f"{val:.4f}".rstrip("0").rstrip(".")
        except Exception:
            pass

    # plain int/float
    try:
        val = float(num_text)
        return f"{val:.4f}".rstrip("0").rstrip(".")
    except Exception:
        return ""

def keep_inches_only(text: str) -> str:
    """
    Return only the first inches value found in `text` as a clean decimal string.
    If there is no inches value, return "" (ignore cm or other units).
    """
    if not text:
        return ""
    m = INCH_PATTERN.search(text)
    if not m:
        return ""
    raw = m.group("val")
    return _to_float_str(raw)

# --------- Pound-only helper (with kg fallback) ---------
# Examples it can handle:
# "Weight: 18 lb", "18 lbs.", "18 pounds", "8.2 kg", "8kg", "Weight 12 lb (5.4 kg)"
LB_PATTERN = re.compile(r'(?i)(?P<val>\d+(?:\.\d+)?)\s*(?:lb|lbs|pounds?)\b')
KG_PATTERN = re.compile(r'(?i)(?P<val>\d+(?:\.\d+)?)\s*(?:kg|kilograms?)\b')

def keep_pounds_only(text: str) -> str:
    """
    Return numeric pounds as string. Prefer explicit lb/lbs first.
    If only kg present, convert kg -> lb (× 2.20462) and round to 2 decimals.
    If neither, return "".
    """
    if not text:
        return ""
    m_lb = LB_PATTERN.search(text)
    if m_lb:
        try:
            return str(float(m_lb.group("val"))).rstrip("0").rstrip(".")
        except Exception:
            return ""

    m_kg = KG_PATTERN.search(text)
    if m_kg:
        try:
            kg = float(m_kg.group("val"))
            lb = kg * 2.20462
            return f"{lb:.2f}".rstrip("0").rstrip(".")
        except Exception:
            return ""
    return ""

# --------- Extract primary dims (raw) ---------
df["Width_raw"]     = details_series.apply(lambda s: extract_key(s, ["Width", "W", "Overall Width"]))
df["Depth_raw"]     = details_series.apply(lambda s: extract_key(s, ["Depth", "D", "Overall Depth", "Projection"]))
df["Diameter_raw"]  = details_series.apply(lambda s: extract_key(s, ["Diameter", "Dia.", "Dia", "Ø", "Overall Diameter", "Diameter of Housing"]))
df["Height_raw"]    = details_series.apply(lambda s: extract_key(s, ["Height", "H", "Overall Height", "Fixture Height", "O/A Height"]))
df["Length_raw"]    = details_series.apply(lambda s: extract_key(s, ["Length", "L", "Overall Length"]))

# If a feed provides Length instead of Depth, use it as Depth when Depth is empty (raw stage)
df["Depth_raw"] = df["Depth_raw"].mask(df["Depth_raw"].eq("") & df["Length_raw"].ne(""), df["Length_raw"])

# --------- Extra fields (raw, keep as-is) ---------
df["Socket"]            = details_series.apply(lambda s: extract_key(s, ["Socket Type", "Socket"]))
df["Wattage"]           = details_series.apply(lambda s: extract_key(s, ["Wattage", "Max Wattage", "Max Watts"]))
df["Lightsource"]       = details_series.apply(lambda s: extract_key(s, ["Light Source", "Lightsource", "Lamp Type", "Bulb Type"]))
df["Color Temperature"] = details_series.apply(lambda s: extract_key(s, ["Color Temperature", "Kelvin", "CCT"]))
df["Extension"]         = details_series.apply(lambda s: extract_key(s, ["Extension", "Ext."]))
df["Rating"]            = details_series.apply(lambda s: extract_key(s, ["Rating", "UL Rating", "ETL Rating", "Damp Rated", "Wet Rated", "Dry Rated"]))
df["Shade Details"]     = details_series.apply(lambda s: extract_key(s, ["Shade Details", "Shade", "Shade Material"]))
# Canopy keyed (fallback)
_canopy_keyed          = details_series.apply(lambda s: extract_key(s, ["Canopy Dimensions", "Canopy"]))
df["Chain Length"]      = details_series.apply(lambda s: extract_key(s, ["Chain Length", "Chain", "Overall Chain Length", "Chain or Cable Length"]))

# New: Finish, Color, Weight (raw)
df["Finish_raw"]        = details_series.apply(lambda s: extract_key(s, ["Finish", "Finishes", "Finish/Color", "Color/Finish", "Metal Finish", "Wood Finish"]))
df["Color_raw"]         = details_series.apply(lambda s: extract_key(s, ["Color", "Finish Color", "Shade Color", "Glass Color"]))
df["Weight_raw"]        = details_series.apply(lambda s: extract_key(s, ["Weight", "Net Weight", "Fixture Weight", "Overall Weight"]))

# --------- Base (robust normalization) ----------
# Normalize to exactly "Candelabra" or "Medium" when patterns/codes match.
CANDELABRA_RE = re.compile(r'(?i)\b(candelabra|candleabra|cand\.)\s*(?:base)?\b')
MEDIUM_RE     = re.compile(r'(?i)\b(medium|std\.?|standard)\s*(?:edison\s*)?(?:base)?\b')
E12_RE        = re.compile(r'(?i)\bE\s*12\b')
E26_27_RE     = re.compile(r'(?i)\bE\s*2[67]\b')

def _classify_base(s: str) -> str:
    if not s:
        return ""
    # Strong phrase matches
    if CANDELABRA_RE.search(s):
        return "Candelabra"
    if MEDIUM_RE.search(s):
        return "Medium"
    # Code matches
    if E12_RE.search(s):
        return "Candelabra"
    if E26_27_RE.search(s):
        return "Medium"
    return ""

def normalize_base(details_text: str) -> str:
    # 1) Scan full free text
    v = _classify_base(details_text)
    if v:
        return v
    # 2) Check socket-like keyed fields first
    socket_like = extract_key(details_text, ["Socket Type", "Socket", "Lamp Base"])
    v = _classify_base(socket_like)
    if v:
        return v
    # 3) Check explicit "Base:" keyed value
    base_keyed = extract_key(details_text, ["Base"])
    v = _classify_base(base_keyed)
    if v:
        return v
    # 4) Last fallback: whatever vendor put in "Base:" (might be backplate text)
    return (base_keyed or "").strip()

df["Base"] = details_series.apply(normalize_base)

# Canopy (final): prefer keyed value (already extracted above)
df["Canopy"] = _canopy_keyed

# --------- Wattage + Shades Details post-processing (bug-fixed) ----------
# Example: "Wattage: 60W. 40W with shades." -> Wattage="60W."  Shade Details adds "40W with shades."
WATT_TOKEN_RE   = re.compile(r'(?i)\b\d+(?:\.\d+)?\s*W\b')
WITH_SHADES_RE  = re.compile(r'(?is)\b\d+(?:\.\d+)?\s*W[^.]*\bwith\s+shades?\b[^.]*\.?')

def split_wattage_and_shades(watt_text: str):
    """Return (primary_wattage_sentence, with_shades_phrase_or_empty)"""
    if not watt_text:
        return "", ""

    text = str(watt_text).strip()

    # Try to take the first sentence if it contains a watt token
    primary = ""
    m_sent = re.match(r'(?s)(.*?\.)(.*)$', text)
    if m_sent:
        first_sentence = m_sent.group(1).strip()
        if WATT_TOKEN_RE.search(first_sentence):
            primary = first_sentence

    if not primary:
        m_first = WATT_TOKEN_RE.search(text)
        if m_first:
            token = m_first.group(0)
            end_period = "." if not text[m_first.end():].strip().startswith((".",";")) else ""
            primary = token + end_period

    # Extract "... with shades" phrase (full fragment up to period)
    with_shades = ""
    m_ws = WITH_SHADES_RE.search(text)
    if m_ws:
        with_shades = m_ws.group(0).strip()
        if not with_shades.endswith("."):
            with_shades += "."

    return (primary.strip(), with_shades.strip())

# Tuple -> aligned Series (no .name usage)
w_split   = df["Wattage"].apply(split_wattage_and_shades)
w_primary = w_split.apply(lambda t: t[0] if isinstance(t, tuple) and t and t[0] else "")
w_shades  = w_split.apply(lambda t: t[1] if isinstance(t, tuple) and t and len(t) > 1 and t[1] else "")

# If we found a primary wattage, use it; otherwise keep original
w_primary = pd.Series(w_primary, index=df.index)
df["Wattage"] = w_primary.mask(w_primary.eq(""), df["Wattage"])

# Merge "with shades" phrase into Shade Details (no dup, NaN-safe)
df["Shade Details"] = df["Shade Details"].fillna("").astype(str)

def merge_shade_details(existing: str, extra: str) -> str:
    existing = (existing or "").strip()
    extra    = (extra or "").strip()
    if not extra:
        return existing
    if extra.lower() in existing.lower():
        return existing
    if not existing:
        return extra
    return f"{existing} {extra}".strip()

df["Shade Details"] = [
    merge_shade_details(existing, extra)
    for existing, extra in zip(df["Shade Details"], w_shades)
]

# --------- Keep ONLY inches for W/D/H/Diameter/Length; pounds for Weight ---------
df["Width"]    = df["Width_raw"].apply(keep_inches_only)
df["Depth"]    = df["Depth_raw"].apply(keep_inches_only)
df["Diameter"] = df["Diameter_raw"].apply(keep_inches_only)
df["Height"]   = df["Height_raw"].apply(keep_inches_only)
df["Length"]   = df["Length_raw"].apply(keep_inches_only)
df["Weight"]   = df["Weight_raw"].apply(keep_pounds_only)

# --------- Finish / Color final (keep vendor text) ---------
df["Finish"] = df["Finish_raw"].fillna("").astype(str).str.strip()
df["Color"]  = df["Color_raw"].fillna("").astype(str).str.strip()

# ================== NEW FURNITURE FIELDS ==================
# Raw pulls
df["Seat Number_raw"]     = details_series.apply(lambda s: extract_key(s, ["Seat Number", "Seats", "Seating Capacity"]))
df["Base/Foot Type_raw"]  = details_series.apply(lambda s: extract_key(s, ["Base/Foot Type", "Base Type", "Foot Type", "Base Style", "Leg Base", "Base/Foot"]))
df["COM Available_raw"]   = details_series.apply(lambda s: extract_key(s, ["COM Available", "COM/COL Available", "COM/COL/COT Available"]))
df["COM_raw"]             = details_series.apply(lambda s: extract_key(s, ["COM"]))
df["COL_raw"]             = details_series.apply(lambda s: extract_key(s, ["COL"]))
df["COT_raw"]             = details_series.apply(lambda s: extract_key(s, ["COT"]))
df["Arm Height_raw"]      = details_series.apply(lambda s: extract_key(s, ["Arm Height", "Armrest Height"]))
df["Seat Height_raw"]     = details_series.apply(lambda s: extract_key(s, ["Seat Height"]))
df["Seat Depth_raw"]      = details_series.apply(lambda s: extract_key(s, ["Seat Depth"]))
df["Cushion_raw"]         = details_series.apply(lambda s: extract_key(s, ["Cushion", "Cushion Type", "Cushion Fill", "Seat Cushion"]))

# Normalize COM Available to a simple Yes/No if possible, otherwise keep vendor text
def normalize_yes_no(text: str) -> str:
    if not text:
        return ""
    t = text.strip().lower()
    # signal words
    yes_words = ["yes", "available", "y", "supported"]
    no_words  = ["no", "not available", "n", "unavailable"]
    if any(w in t for w in yes_words) and not any(w in t for w in no_words):
        return "Yes"
    if any(w in t for w in no_words) and not any(w in t for w in yes_words):
        return "No"
    # fallback: keep vendor text
    return text.strip()

# Final normalized values
df["Seat Number"]     = df["Seat Number_raw"].fillna("").astype(str).str.strip()
df["Base/Foot Type"]  = df["Base/Foot Type_raw"].fillna("").astype(str).str.strip()
df["COM Available"]   = df["COM Available_raw"].apply(normalize_yes_no)
df["COM"]             = df["COM_raw"].fillna("").astype(str).str.strip()
df["COL"]             = df["COL_raw"].fillna("").astype(str).str.strip()
df["COT"]             = df["COT_raw"].fillna("").astype(str).str.strip()
df["Arm Height"]      = df["Arm Height_raw"].apply(keep_inches_only)
df["Seat Height"]     = df["Seat Height_raw"].apply(keep_inches_only)
df["Seat Depth"]      = df["Seat Depth_raw"].apply(keep_inches_only)
df["Cushion"]         = df["Cushion_raw"].fillna("").astype(str).str.strip()
# ================== END NEW FIELDS ==================

# --------- Guarantee required columns exist ---------
REQUIRED_ORDER = [
    "Product URL",
    "Image URL",
    "Product Name",
    "SKU",
    "Description",
    "Width",      # inches-only decimal
    "Depth",      # inches-only decimal
    "Diameter",   # inches-only decimal
    "Height",     # inches-only decimal
    "Length",     # inches-only decimal
    "Weight",     # lb-only number (string)
    "Finish",
    "Color",
    # ---- extras in your requested order ----
    "Socket",
    "Wattage",
    "Lightsource",
    "Color Temperature",
    "Extension",
    "Rating",
    "Shade Details",
    "Base",
    "Canopy",
    "Chain Length",
    # ---- new furniture fields in your given order ----
    "Seat Number",
    "Base/Foot Type",
    "COM Available",
    "COM",
    "COL",
    "COT",
    "Arm Height",
    "Seat Height",
    "Seat Depth",
    "Cushion",
]

for col in REQUIRED_ORDER:
    if col not in df.columns:
        df[col] = ""  # create empty if missing

# --------- Reorder columns (append any leftovers after the required set) ---------
remaining = [c for c in df.columns if c not in REQUIRED_ORDER]
df = df[REQUIRED_ORDER + remaining]

# --------- Save ---------
df.to_excel(out_path, index=False)
print(f"Done. Saved to {out_path}")
