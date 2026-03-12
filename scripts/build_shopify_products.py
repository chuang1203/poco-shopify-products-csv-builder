#!/usr/bin/env python3
import argparse
import csv
import json
import os
import re
import shutil
import zipfile
from collections import Counter, defaultdict
from copy import deepcopy
from html import escape
from pathlib import Path
from xml.etree import ElementTree as ET


NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"a": NS_MAIN, "p": NS_PKG}

ET.register_namespace("", NS_MAIN)


CLOTHING_FIT_KEY_SETS = {
    "tops": [
        "Top Length",
        "Sleeve Length Type",
        "Neckline",
        "Sleeve Style",
        "Closure",
        "Style Fit",
        "Layering",
        "Warmth Level",
        "Stretch Level",
    ],
    "dresses": [
        "Dress Length",
        "Sleeve Length Type",
        "Neckline",
        "Sleeve Style",
        "Closure",
        "Style Fit",
        "Layering",
        "Warmth Level",
        "Stretch Level",
    ],
    "bottoms": [
        "Waist Height",
        "Leg Length",
        "Leg Shape",
        "Closure",
        "Style Fit",
        "Stretch Level",
        "Adjustability",
        "Lining",
        "Warmth Level",
    ],
    "skirts": [
        "Skirt Length",
        "Waist Height",
        "Closure",
        "Style Fit",
        "Layering",
        "Warmth Level",
    ],
    "accessories": [
        "Size Fit",
        "Wear Style",
        "Closure",
    ],
}

BOTTOM_CATEGORIES = {
    "pants",
    "shorts",
    "skort",
    "skirt",
    "leggings",
    "sweatpants",
    "dress",
    "dresses",
}

SIZE_MAP = {
    "110": "110/4-5Y",
    "110cm": "110/4-5Y",
    "120": "120/6-7Y",
    "120cm": "120/6-7Y",
    "130": "130/7-8Y",
    "130cm": "130/7-8Y",
    "140": "140/9-10Y",
    "140cm": "140/9-10Y",
    "150": "150/11-12Y",
    "150cm": "150/11-12Y",
    "160": "160/12-13Y",
    "160cm": "160/12-13Y",
    "4-12岁;L（头围54CM-58CM）": "L (54-58cm)",
    "4-12岁;M（头围50CM-54CM）": "M (50-54cm)",
    "L（脚长18-22CM）": "L (18-22cm)",
    "M（脚长14-18CM）": "M (14-18cm)",
    "L": "L",
    "M": "M",
    "S": "S",
    "": "Default Title",
}

CATEGORY_MAP = {
    "T-shirt": (
        "Apparel & Accessories > Clothing > Clothing Tops > T-Shirts",
        "T-Shirts",
    ),
    "T-shirts": (
        "Apparel & Accessories > Clothing > Clothing Tops > T-Shirts",
        "T-Shirts",
    ),
    "Shirt": (
        "Apparel & Accessories > Clothing > Clothing Tops > Blouses",
        "Blouses",
    ),
    "Sweatshirt": (
        "Apparel & Accessories > Clothing > Clothing Tops > Sweatshirts",
        "Sweatshirts",
    ),
    "Outwear": (
        "Apparel & Accessories > Clothing > Outerwear > Coats & Jackets",
        "Outerwear",
    ),
    "Dresses": (
        "Apparel & Accessories > Clothing > Dresses",
        "Dresses",
    ),
    "Dress": (
        "Apparel & Accessories > Clothing > Dresses",
        "Dresses",
    ),
    "Pants": (
        "Apparel & Accessories > Clothing > Pants",
        "Pants",
    ),
    "Shorts": (
        "Apparel & Accessories > Clothing > Shorts",
        "Shorts",
    ),
    "Leggings": (
        "Apparel & Accessories > Clothing > Activewear > Activewear Pants > Leggings",
        "Leggings",
    ),
    "Skirt": (
        "Apparel & Accessories > Clothing > Skirts",
        "Skirts",
    ),
    "Skort": (
        "Apparel & Accessories > Clothing > Skorts",
        "Skorts",
    ),
    "Bag": (
        "Apparel & Accessories > Handbags, Wallets & Cases > Handbags",
        "Bags",
    ),
    "Hat": (
        "Apparel & Accessories > Clothing Accessories > Hats",
        "Hats",
    ),
    "Accessories": (
        "Apparel & Accessories > Clothing Accessories",
        "Accessories",
    ),
    "Socks": (
        "Apparel & Accessories > Clothing > Socks & Hosiery",
        "Socks",
    ),
}

PRODUCT_METAFIELD_CLOTHING_FIT = "Clothing Fit (product.metafields.custom.clothing_fit)"
PRODUCT_METAFIELD_COMPOSITION = "Fabric Composition (ISO) (product.metafields.custom.composition)"
PRODUCT_METAFIELD_DESIGN = "Design Notes (product.metafields.custom.design_notes)"
PRODUCT_METAFIELD_FABRIC_FOCUS = "Fabric Focus (product.metafields.custom.fabric_focus)"
PRODUCT_METAFIELD_MODEL = "Model # (product.metafields.custom.model)"
PRODUCT_METAFIELD_CARE = "Care instructions (product.metafields.shopify.care-instructions)"
PRODUCT_METAFIELD_FIT = "Fit (product.metafields.shopify.fit)"
PRODUCT_METAFIELD_CLOTHING_CATEGORIES = "Clothing Categories (product.metafields.custom.clothing_categories)"

CARGO_HEADER_ALIASES = {
    "product name": "Product Name",
    "color": "Color (EN)",
    "fabric composition": "Fabric",
    "the focus of fabric description": "Product Description",
    "design details": "Design (EN)",
    "unique selling point": "Detail Highlights (EN)",
    "eu msrp": "MSRP EUR",
}


def norm_space(value):
    if value is None:
        return ""
    value = str(value).replace("\r", " ").replace("\n", " ").replace("\xa0", " ")
    value = value.replace("“", '"').replace("”", '"').replace("’", "'").replace("–", "-").replace("—", "-")
    return re.sub(r"\s+", " ", value).strip()


def norm_key(value):
    return norm_space(value).lower()


def slugify(value):
    value = norm_space(value).lower()
    value = value.replace("&", " and ")
    value = re.sub(r"[^a-z0-9]+", "-", value)
    value = re.sub(r"-{2,}", "-", value).strip("-")
    return value or "product"


def excel_col_name(index):
    chars = []
    while index:
        index, rem = divmod(index - 1, 26)
        chars.append(chr(65 + rem))
    return "".join(reversed(chars))


def col_to_num(col):
    n = 0
    for ch in col:
        if ch.isalpha():
            n = n * 26 + ord(ch.upper()) - 64
    return n


def safe_float(value, default=0.0):
    try:
        return float(str(value).strip())
    except Exception:
        return default


def locate_cargo_sheet(rows_by_sheet):
    if "All" in rows_by_sheet:
        return "All", 3
    for sheet_name, rows in rows_by_sheet.items():
        for idx, row in enumerate(rows[:10]):
            header_keys = {norm_key(value) for value in row}
            if "sku" in header_keys and ("art- nr." in header_keys or "product name" in header_keys or "product name" in header_keys):
                return sheet_name, idx
    first_sheet = next(iter(rows_by_sheet))
    return first_sheet, 0


def canonical_cargo_key(name):
    raw = norm_space(name)
    if not raw:
        return raw
    return CARGO_HEADER_ALIASES.get(norm_key(raw), raw)


def infer_category_from_title(title):
    text = norm_key(title)
    if not text:
        return ""
    if any(token in text for token in ("bag", "backpack", "purse")):
        return "Bag"
    if any(token in text for token in ("hat", "cap", "beanie", "beret")):
        return "Hat"
    if "sock" in text:
        return "Socks"
    if "skort" in text:
        return "Skort"
    if any(token in text for token in ("dress", "qipao", "cheongsam")):
        return "Dresses"
    if "skirt" in text:
        return "Skirt"
    if "legging" in text:
        return "Leggings"
    if any(token in text for token in ("shorts", "short ", " short")):
        return "Shorts"
    if any(token in text for token in ("pants", "trousers", "sweatpants", "joggers", "jeans", "flare")):
        return "Pants"
    if any(token in text for token in ("sweatshirt", "hoodie", "sweater", "pullover")):
        return "Sweatshirt"
    if any(token in text for token in ("jacket", "coat", "outerwear", "cardigan", "vest")):
        return "Outwear"
    if any(token in text for token in ("t-shirt", "t shirt", "tee")):
        return "T-shirt"
    if any(token in text for token in ("shirt", "blouse", "top", "bottoming")):
        return "Shirt"
    return "Accessories"


def normalize_cargo_record(record):
    normalized = {}
    for key, value in record.items():
        normalized[canonical_cargo_key(key)] = value
    normalized["Product Name"] = first_nonempty(normalized.get("Product Name", ""), record.get("Product name", ""))
    normalized["Color (EN)"] = first_nonempty(normalized.get("Color (EN)", ""), record.get("Color", ""))
    normalized["Fabric"] = first_nonempty(normalized.get("Fabric", ""), record.get("Fabric composition", ""))
    normalized["Product Description"] = first_nonempty(
        normalized.get("Product Description", ""),
        record.get("The focus of fabric description", ""),
        record.get("Print story", ""),
    )
    normalized["Design (EN)"] = first_nonempty(normalized.get("Design (EN)", ""), record.get("Design Details", ""))
    normalized["Detail Highlights (EN)"] = first_nonempty(
        normalized.get("Detail Highlights (EN)", ""),
        record.get("Unique Selling Point", ""),
    )
    normalized["MSRP EUR"] = first_nonempty(normalized.get("MSRP EUR", ""), record.get("EU MSRP", ""))
    normalized["Category"] = first_nonempty(normalized.get("Category", ""), infer_category_from_title(normalized.get("Product Name", "")))
    return normalized


def load_xlsx_rows(path):
    with zipfile.ZipFile(path) as zf:
        shared_strings = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root.findall(".//a:si", {"a": NS_MAIN}):
                shared_strings.append("".join(t.text or "" for t in si.iterfind(".//a:t", {"a": NS_MAIN})))
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_map = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels.findall("p:Relationship", NS)}
        sheets = []
        for sheet in wb.find("a:sheets", {"a": NS_MAIN}):
            rid = sheet.attrib["{" + NS_REL + "}id"]
            target = "xl/" + rel_map[rid].lstrip("/")
            sheets.append((sheet.attrib["name"], target))
        out = {}
        for sheet_name, target in sheets:
            root = ET.fromstring(zf.read(target))
            rows = []
            for row in root.findall(".//a:sheetData/a:row", {"a": NS_MAIN}):
                values = []
                for cell in row.findall("a:c", {"a": NS_MAIN}):
                    match = re.match(r"([A-Z]+)", cell.attrib.get("r", "A1"))
                    idx = col_to_num(match.group(1))
                    while len(values) < idx:
                        values.append("")
                    cell_type = cell.attrib.get("t")
                    if cell_type == "inlineStr":
                        inline = cell.find("a:is", {"a": NS_MAIN})
                        text = "".join(t.text or "" for t in inline.iterfind(".//a:t", {"a": NS_MAIN})) if inline is not None else ""
                    else:
                        value_node = cell.find("a:v", {"a": NS_MAIN})
                        raw = "" if value_node is None else (value_node.text or "")
                        if cell_type == "s" and raw.isdigit() and int(raw) < len(shared_strings):
                            text = shared_strings[int(raw)]
                        else:
                            text = raw
                    values[idx - 1] = text
                rows.append(values)
            out[sheet_name] = rows
        return out


def load_cargo(path):
    rows_by_sheet = load_xlsx_rows(path)
    sheet_name, header_idx = locate_cargo_sheet(rows_by_sheet)
    rows = rows_by_sheet[sheet_name]
    header = rows[header_idx]
    index = {}
    for idx, name in enumerate(header):
        if name not in index:
            index[name] = idx
    data = []
    carry = defaultdict(dict)
    for row_no, row in enumerate(rows[header_idx + 1 :], start=header_idx + 2):
        sku = norm_space(row[index["SKU"]] if len(row) > index["SKU"] else "")
        if not sku:
            continue
        record = {}
        for key in header:
            idx = index[key]
            value = row[idx] if len(row) > idx else ""
            value = value if value is not None else ""
            value_norm = norm_space(value)
            if value_norm == "Same as above":
                value_norm = carry[sku].get(key, "")
            elif value_norm:
                carry[sku][key] = value_norm
            record[key] = value_norm
        record = normalize_cargo_record(record)
        record["_row_no"] = row_no
        data.append(record)
    return header, data


def load_erp(path):
    rows = load_xlsx_rows(path)
    first_sheet = next(iter(rows.values()))
    header = first_sheet[0]
    data = []
    for row in first_sheet[1:]:
        rec = {}
        for idx, key in enumerate(header):
            rec[key] = norm_space(row[idx] if len(row) > idx else "")
        if rec.get("商品编码"):
            data.append(rec)
    return header, data


def load_shopify(path):
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        rows = []
        for row in reader:
            rows.append({k: row.get(k, "") for k in reader.fieldnames})
    return reader.fieldnames, rows


def collect_model_folder_hints(workdir):
    hints = defaultdict(list)
    model_root = Path(workdir) / "模特"
    if not model_root.exists():
        return hints
    for child in model_root.iterdir():
        if not child.is_dir():
            continue
        name = child.name
        matches = re.findall(r"(SS[0-9A-Z]+)", name, flags=re.IGNORECASE)
        if not matches:
            continue
        hint_text = re.sub(r"SS[0-9A-Z+（）()]+", " ", name, flags=re.IGNORECASE)
        hint_text = norm_space(hint_text)
        for code in matches:
            hints[code.upper()].append(hint_text)
    return hints


def is_bottom_like(category):
    category_key = norm_key(category)
    return any(token in category_key for token in BOTTOM_CATEGORIES)


def build_fit_haystack(cargo_row, folder_hints):
    parts = [
        cargo_row.get("Product Name", ""),
        cargo_row.get("Category", ""),
        cargo_row.get("Product Description", ""),
        cargo_row.get("Design (EN)", ""),
        cargo_row.get("Detail Highlights (EN)", ""),
        cargo_row.get("Fabric", ""),
        " ".join(folder_hints),
    ]
    return " ".join(norm_space(part).lower() for part in parts if part).strip()


def has_any(text, patterns):
    return any(pattern in text for pattern in patterns)


def parse_fabric_metrics(fabric_text):
    percentages = [safe_float(value) for value in re.findall(r"(\d+(?:\.\d+)?)\s*%", fabric_text)]
    stretch_pct = 0.0
    if re.search(r"elastane|spandex|lycra", fabric_text.lower()):
        stretch_pct = max(percentages or [8.0])
    return {"stretch_pct": stretch_pct}


def classify_fit_group(cargo_row):
    category = norm_key(cargo_row.get("Category", ""))
    title = norm_key(cargo_row.get("Product Name", ""))
    if category in ("dress", "dresses") or " dress" in title or title.endswith("dress"):
        return "dresses"
    if category in ("skirt", "skort"):
        return "skirts"
    if category in ("pants", "leggings", "shorts", "sweatpants"):
        return "bottoms"
    if category in ("bag", "hat", "accessories", "socks"):
        return "accessories"
    return "tops"


def infer_top_length(cargo_row, text, group):
    if group != "tops":
        return "—"
    if has_any(text, ["tunic"]):
        return "Tunic"
    if has_any(text, ["longline"]):
        return "Longline"
    if has_any(text, ["cropped", "crop top", "short-length"]):
        return "Cropped"
    if has_any(text, ["hip length", "hip-length"]):
        return "Hip"
    category = norm_key(cargo_row.get("Category", ""))
    title = norm_key(cargo_row.get("Product Name", ""))
    if has_any(title, ["hoodie", "jacket", "sweatshirt", "shirt"]):
        return "Hip"
    if category in ("t-shirt", "t-shirts"):
        return "Waist"
    return "—"


def infer_dress_length(text):
    if has_any(text, ["maxi"]):
        return "Maxi"
    if has_any(text, ["midi"]):
        return "Midi"
    if has_any(text, ["above knee", "mini"]):
        return "Above Knee"
    if has_any(text, ["knee length", "knee-length"]):
        return "Knee"
    return "—"


def infer_skirt_length(cargo_row, text):
    if has_any(text, ["midi"]):
        return "Midi"
    if has_any(text, ["knee length", "knee-length"]):
        return "Knee"
    if has_any(text, ["mini", "above knee"]):
        return "Above Knee"
    if norm_key(cargo_row.get("Category", "")) == "skort":
        return "Above Knee"
    return "—"


def infer_sleeve_length(cargo_row, text):
    title = norm_key(cargo_row.get("Product Name", ""))
    if has_any(text, ["sleeveless", "tank", "cami", "camisole", "halter", "strap top", "suspender", "strap dress", "vest"]):
        return "Sleeveless"
    if has_any(text, ["long sleeve", "hoodie", "sweatshirt", "jacket", "sun jacket", "coat", "cuffs", "bucket hat cape"]):
        return "Long"
    category = norm_key(cargo_row.get("Category", ""))
    if category in ("t-shirt", "t-shirts", "shirt", "dress", "dresses"):
        return "Short"
    return "—"


def infer_neckline(text):
    if has_any(text, ["hoodie", "hooded", "hood"]):
        return "Hooded"
    if has_any(text, ["mandarin"]):
        return "Mandarin"
    if has_any(text, ["half-high neck", "half high neck"]):
        return "Half-High Neck"
    if has_any(text, ["high neck", "mock neck", "turtleneck"]):
        return "High Neck"
    if has_any(text, ["v-neck", "v neck"]):
        return "V-Neck"
    if has_any(text, ["crew", "round neck", "tee", "t-shirt", "t shirt", "sweatshirt", "tank", "dress"]):
        return "Crew"
    if has_any(text, ["polo", "collar", "collared", "blouse"]):
        return "Collared"
    if " shirt " in " {} ".format(text) and "t-shirt" not in text and "t shirt" not in text and "sweatshirt" not in text:
        return "Collared"
    return "—"


def infer_sleeve_style(text):
    if has_any(text, ["inner fitted sleeve"]):
        return "Inner Fitted Sleeve"
    if has_any(text, ["wide sleeve", "ruffle sleeve", "cape-sleeve", "cape sleeve", "flutter sleeve"]):
        return "Wide Sleeve"
    if has_any(text, ["batwing"]):
        return "Batwing"
    if has_any(text, ["drop shoulder"]):
        return "Drop Shoulder"
    if has_any(text, ["raglan"]):
        return "Raglan"
    if has_any(text, ["lantern"]):
        return "Lantern"
    if has_any(text, ["puff"]):
        return "Puff"
    return "Regular"


def infer_closure(cargo_row, text, group):
    if has_any(text, ["zip", "zip hoodie", "zip jacket", "zipper"]):
        return "Zip"
    if has_any(text, ["frog button", "frog buttons"]):
        return "Frog Buttons"
    if has_any(text, ["snap", "snaps"]):
        return "Snaps"
    if has_any(text, ["button", "buttons"]):
        return "Buttons"
    if has_any(text, ["wrap"]):
        return "Wrap"
    if has_any(text, ["drawcord", "toggle", "drawstring"]):
        return "Drawcord"
    if has_any(text, ["tie", "self-tie", "bow tie"]):
        return "Tie"
    if has_any(text, ["strap", "cami", "camisole", "halter", "suspender"]) and group in ("tops", "dresses", "accessories"):
        return "Strap"
    if group in ("bottoms", "skirts"):
        return "Pull-on"
    if group in ("tops", "dresses"):
        return "Pullover"
    return "None"


def infer_style_fit(cargo_row, text, group):
    if group in ("dresses", "skirts") and has_any(text, ["a-line", "a line", "a字"]):
        return "A-line"
    if has_any(text, ["oversized"]):
        return "Oversized"
    if has_any(text, ["fitted", "second skin", "body-hug", "body hugging"]):
        return "Fitted"
    if has_any(text, ["slim", "close fit", "close-fitting", "close fitting", "修身", "贴身"]):
        return "Slim"
    if has_any(text, ["relaxed", "loose", "roomy", "breezy", "parachute", "宽松", "降落伞"]):
        return "Relaxed"
    return "Regular"


def infer_layering(cargo_row, text, group):
    if has_any(text, ["set", "套装"]):
        return "Set"
    if group == "tops" and has_any(text, ["layering", "base layer", "bottoming", "camisole", "cami"]):
        return "Base Layer"
    if group == "dresses" and has_any(text, ["set", "two-piece"]):
        return "Set"
    if group == "tops" and has_any(text, ["jacket", "hoodie", "outerwear", "sun jacket"]):
        return "Outerwear"
    if group == "tops" and has_any(text, ["sweatshirt", "knit", "sweater"]):
        return "Mid Layer"
    return "—"


def infer_warmth_level(text):
    if has_any(text, ["down", "down filled"]):
        return "Extra Warm"
    if has_any(text, ["padded", "fleece", "bonded fleece"]):
        return "Warm"
    if has_any(text, ["hoodie", "sweatshirt", "lined"]):
        return "Medium"
    if has_any(text, ["mesh", "summer", "sun jacket", "quick-dry", "quick dry", "cool", "lightweight", "breathable"]):
        return "Light"
    return "—"


def infer_stretch_level(cargo_row, text):
    metrics = parse_fabric_metrics(cargo_row.get("Fabric", ""))
    stretch_pct = metrics["stretch_pct"]
    if has_any(text, ["high stretch", "high-stretch", "second skin", "yoga", "4-way stretch"]) or stretch_pct >= 15:
        return "High Stretch"
    if has_any(text, ["stretch", "stretchy", "elastic", "quick-dry knit", "dry-fit", "dry fit"]) or stretch_pct >= 5:
        return "Stretch"
    if stretch_pct > 0:
        return "Slight"
    return "None"


def infer_waist_height(text):
    if has_any(text, ["high waist", "high-waist", "high rise", "high-rise"]):
        return "High"
    if has_any(text, ["low waist", "low-rise", "low rise"]):
        return "Low"
    if has_any(text, ["elastic waist", "waistband", "mid rise", "mid-rise"]):
        return "Mid"
    return "—"


def infer_leg_length(cargo_row, text):
    category = norm_key(cargo_row.get("Category", ""))
    title = norm_key(cargo_row.get("Product Name", ""))
    if category == "shorts" or has_any(text, [" shorts", "shorts ", "shorts/"]):
        return "Shorts"
    if has_any(text, ["cropped", "capri", "7/8"]):
        return "Cropped"
    if category in ("pants", "leggings", "sweatpants") or has_any(title, ["pants", "leggings", "joggers"]):
        return "Full"
    return "—"


def infer_leg_shape(text):
    if has_any(text, ["banana"]):
        return "Banana"
    if has_any(text, ["parachute", "降落伞"]):
        return "Parachute"
    if has_any(text, ["jogger", "束脚", "rib cuffs", "cuffs hug ankles", "cinched cuffs"]):
        return "Jogger"
    if has_any(text, ["flare", "flared", "喇叭", "微喇"]):
        return "Flare"
    if has_any(text, ["wide-leg", "wide leg", "wide swing", "wide legs"]):
        return "Wide"
    if has_any(text, ["straight", "直筒"]):
        return "Straight"
    if has_any(text, ["leggings", "slim"]):
        return "Slim"
    return "—"


def infer_adjustability(text):
    waist = has_any(text, ["adjustable waist", "waist adjustable", "adjustable waistband", "detachable belt", "button tabs"])
    cuff = has_any(text, ["adjustable cuff", "cuff adjustable", "toggle", "drawcord hem", "cuff toggles", "cinched cuffs"])
    if waist and cuff:
        return "Both"
    if waist:
        return "Waist Adjustable"
    if cuff:
        return "Cuff Adjustable"
    return "None"


def infer_lining(text):
    if has_any(text, ["down filled", "down-filled"]):
        return "Down Filled"
    if has_any(text, ["padded"]):
        return "Padded"
    if has_any(text, ["bonded fleece", "fleece-lined", "fleece lined"]):
        return "Bonded Fleece"
    if has_any(text, ["lining", "lined"]):
        return "Lined"
    return "None"


def infer_size_fit(cargo_row, text):
    size = norm_key(cargo_row.get("Size", ""))
    if "one size" in size:
        return "One Size"
    if has_any(size, ["s/m/l", "s/m", "m/l"]) or has_any(text, ["adjustable"]):
        return "S/M/L" if has_any(size, ["s/m/l", "s/m", "m/l"]) else "Adjustable"
    if has_any(text, ["close fit", "close-fitting", "close fitting", "knee-high", "knee high"]):
        return "Close Fit"
    if has_any(text, ["adjustable", "reversible", "snap-brim", "snap brim"]):
        return "Adjustable"
    return "Regular"


def infer_wear_style(cargo_row, text):
    category = norm_key(cargo_row.get("Category", ""))
    title = norm_key(cargo_row.get("Product Name", ""))
    if category == "hat" or has_any(title, ["hat", "bucket hat", "headband"]):
        return "Hat"
    if has_any(text, ["leg warmers"]):
        return "Leg Warmers"
    if category == "bag" or has_any(text, ["backpack", "sling bag", "cross-body", "cross body"]):
        return "Backpack"
    if has_any(text, ["charm", "bracelet", "necklace"]):
        return "Charm"
    if has_any(text, ["blanket"]):
        return "Blanket"
    return "—"


def build_fit_string(keys, values):
    return "; ".join("{}: {}".format(key, values.get(key, "—") or "—") for key in keys)


def infer_clothing_fit(cargo_row, folder_hints):
    group = classify_fit_group(cargo_row)
    text = build_fit_haystack(cargo_row, folder_hints)
    if group == "tops":
        values = {
            "Top Length": infer_top_length(cargo_row, text, group),
            "Sleeve Length Type": infer_sleeve_length(cargo_row, text),
            "Neckline": infer_neckline(text),
            "Sleeve Style": infer_sleeve_style(text),
            "Closure": infer_closure(cargo_row, text, group),
            "Style Fit": infer_style_fit(cargo_row, text, group),
            "Layering": infer_layering(cargo_row, text, group),
            "Warmth Level": infer_warmth_level(text),
            "Stretch Level": infer_stretch_level(cargo_row, text),
        }
    elif group == "dresses":
        values = {
            "Dress Length": infer_dress_length(text),
            "Sleeve Length Type": infer_sleeve_length(cargo_row, text),
            "Neckline": infer_neckline(text),
            "Sleeve Style": infer_sleeve_style(text),
            "Closure": infer_closure(cargo_row, text, group),
            "Style Fit": infer_style_fit(cargo_row, text, group),
            "Layering": infer_layering(cargo_row, text, group),
            "Warmth Level": infer_warmth_level(text),
            "Stretch Level": infer_stretch_level(cargo_row, text),
        }
    elif group == "bottoms":
        values = {
            "Waist Height": infer_waist_height(text),
            "Leg Length": infer_leg_length(cargo_row, text),
            "Leg Shape": infer_leg_shape(text),
            "Closure": infer_closure(cargo_row, text, group),
            "Style Fit": infer_style_fit(cargo_row, text, group),
            "Stretch Level": infer_stretch_level(cargo_row, text),
            "Adjustability": infer_adjustability(text),
            "Lining": infer_lining(text),
            "Warmth Level": infer_warmth_level(text),
        }
    elif group == "skirts":
        values = {
            "Skirt Length": infer_skirt_length(cargo_row, text),
            "Waist Height": infer_waist_height(text),
            "Closure": infer_closure(cargo_row, text, group),
            "Style Fit": infer_style_fit(cargo_row, text, group),
            "Layering": infer_layering(cargo_row, text, group),
            "Warmth Level": infer_warmth_level(text),
        }
    else:
        values = {
            "Size Fit": infer_size_fit(cargo_row, text),
            "Wear Style": infer_wear_style(cargo_row, text),
            "Closure": infer_closure(cargo_row, text, group),
        }
    return build_fit_string(CLOTHING_FIT_KEY_SETS[group], values), []


def build_body_html(description, highlights):
    blocks = []
    if description:
        blocks.append("<p>{}</p>".format(escape(description)))
    if highlights:
        items = [norm_space(x) for x in re.split(r"[•\u2022]+", highlights) if norm_space(x)]
        if not items:
            items = [highlights]
        list_items = "".join("<li>{}</li>".format(escape(item)) for item in items)
        blocks.append("<ul>{}</ul>".format(list_items))
    return "".join(blocks)


def build_tags(cargo_rows):
    pieces = []
    for row in cargo_rows:
        pieces.extend(
            [
                row.get("Print Story", ""),
                row.get("Category", ""),
                row.get("SKU", ""),
                row.get("Color (EN)", ""),
            ]
        )
    seen = set()
    tags = []
    for value in pieces:
        value = norm_space(value).replace("\n", " ")
        if not value:
            continue
        key = value.lower()
        if key in seen:
            continue
        seen.add(key)
        tags.append(value)
    return ", ".join(tags)


def first_nonempty(*values):
    for value in values:
        if norm_space(value):
            return norm_space(value)
    return ""


def sanitize_image_fields(row):
    image_src = norm_space(row.get("Image Src", ""))
    row["Image Src"] = image_src
    if image_src:
        return row
    row["Image Position"] = ""
    row["Image Alt Text"] = ""
    return row


def cargo_row_meta(cargo_row, fallback_row=None):
    base = fallback_row or {}
    category_value = cargo_row.get("Category", "")
    product_category, product_type = CATEGORY_MAP.get(
        category_value,
        ("Apparel & Accessories > Clothing", category_value or "Clothing"),
    )
    return {
        "Title": first_nonempty(cargo_row.get("Product Name"), base.get("Title", "")),
        "Body (HTML)": build_body_html(cargo_row.get("Product Description", ""), cargo_row.get("Detail Highlights (EN)", "")),
        "Vendor": "Poco Blush",
        "Product Category": first_nonempty(base.get("Product Category", ""), product_category),
        "Type": first_nonempty(base.get("Type", ""), product_type),
        "Tags": build_tags([cargo_row]),
        "SEO Title": first_nonempty(cargo_row.get("Product Name", ""), base.get("SEO Title", "")),
        "SEO Description": first_nonempty(cargo_row.get("Product Description", ""), base.get("SEO Description", ""))[:320],
        PRODUCT_METAFIELD_COMPOSITION: cargo_row.get("Fabric", ""),
        PRODUCT_METAFIELD_DESIGN: cargo_row.get("Design (EN)", ""),
        PRODUCT_METAFIELD_FABRIC_FOCUS: base.get(PRODUCT_METAFIELD_FABRIC_FOCUS, ""),
        PRODUCT_METAFIELD_MODEL: cargo_row.get("SKU", ""),
        PRODUCT_METAFIELD_CLOTHING_CATEGORIES: base.get(PRODUCT_METAFIELD_CLOTHING_CATEGORIES, ""),
    }


def variant_price(cargo_row, existing_row=None):
    price = cargo_row.get("EU_Gross_MSRP_xx90_EUR", "") or cargo_row.get("MSRP EUR", "")
    if price:
        return "{:.2f}".format(safe_float(price))
    return existing_row.get("Variant Price", "") if existing_row else ""


def map_erp_size(raw, existing_value=""):
    raw = norm_space(raw)
    if existing_value:
        return existing_value
    if raw in SIZE_MAP:
        return SIZE_MAP[raw]
    raw_simple = raw.replace("（", "(").replace("）", ")")
    return SIZE_MAP.get(raw_simple, raw or "Default Title")


def normalize_color_en(cargo_color):
    return norm_space(cargo_color)


def extract_art_from_sku(sku, art_candidates):
    sku_upper = sku.upper()
    matches = [art for art in art_candidates if sku_upper.startswith(art.upper())]
    if not matches:
        return None
    longest = max(len(art) for art in matches)
    finalists = sorted({art for art in matches if len(art) == longest})
    if len(finalists) == 1:
        return finalists[0]
    return None


def update_dimension(sheet_root, new_col_idx):
    dim = sheet_root.find("a:dimension", {"a": NS_MAIN})
    if dim is None:
        return
    ref = dim.attrib.get("ref", "")
    if ":" in ref:
        start, end = ref.split(":", 1)
    else:
        start, end = ref, ref
    match = re.match(r"([A-Z]+)(\d+)", end)
    if not match:
        return
    end_row = match.group(2)
    dim.attrib["ref"] = "{}:{}{}".format(start, excel_col_name(new_col_idx), end_row)


def write_cargo_copy_with_fit(source_path, target_path, fit_by_row_number):
    with zipfile.ZipFile(source_path) as src, zipfile.ZipFile(target_path, "w", zipfile.ZIP_DEFLATED) as dst:
        wb = ET.fromstring(src.read("xl/workbook.xml"))
        rels = ET.fromstring(src.read("xl/_rels/workbook.xml.rels"))
        rel_map = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels.findall("p:Relationship", NS)}
        rows_by_sheet = load_xlsx_rows(source_path)
        cargo_sheet_name, header_idx = locate_cargo_sheet(rows_by_sheet)
        sheet_path = None
        for sheet in wb.find("a:sheets", {"a": NS_MAIN}):
            if sheet.attrib["name"] == cargo_sheet_name:
                rid = sheet.attrib["{" + NS_REL + "}id"]
                sheet_path = "xl/" + rel_map[rid].lstrip("/")
                break
        if sheet_path is None:
            raise RuntimeError("Cargo sheet not found in cargo workbook")
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == sheet_path:
                root = ET.fromstring(data)
                sheet_data = root.find("a:sheetData", {"a": NS_MAIN})
                rows = {int(row.attrib["r"]): row for row in sheet_data.findall("a:row", {"a": NS_MAIN})}
                header_row_no = header_idx + 1
                header_row = rows[header_row_no]
                next_col = max((col_to_num(re.sub(r"\d+", "", cell.attrib.get("r", ""))) for cell in header_row.findall("a:c", {"a": NS_MAIN})), default=0) + 1
                header_cell = ET.Element("{" + NS_MAIN + "}c", {"r": "{}{}".format(excel_col_name(next_col), header_row_no), "t": "inlineStr"})
                inline = ET.SubElement(header_cell, "{" + NS_MAIN + "}is")
                text_node = ET.SubElement(inline, "{" + NS_MAIN + "}t")
                text_node.text = "Clothing Fit"
                header_row.append(header_cell)
                for row_no, fit_value in fit_by_row_number.items():
                    if not fit_value:
                        continue
                    row = rows.get(row_no)
                    if row is None:
                        continue
                    cell = ET.Element("{" + NS_MAIN + "}c", {"r": "{}{}".format(excel_col_name(next_col), row_no), "t": "inlineStr"})
                    inline = ET.SubElement(cell, "{" + NS_MAIN + "}is")
                    text_node = ET.SubElement(inline, "{" + NS_MAIN + "}t")
                    text_node.text = fit_value
                    row.append(cell)
                update_dimension(root, next_col)
                data = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + ET.tostring(root, encoding="utf-8")
            dst.writestr(info, data)


def group_existing_shopify_rows(rows):
    handles = defaultdict(list)
    sku_to_row = {}
    for idx, row in enumerate(rows):
        row_copy = deepcopy(row)
        row_copy["_idx"] = idx
        handles[row["Handle"]].append(row_copy)
        sku = norm_space(row.get("Variant SKU", ""))
        if sku:
            sku_to_row[sku] = row_copy
    return handles, sku_to_row


def build_existing_prefix_maps(existing_handles, art_candidates):
    art_to_handles = defaultdict(set)
    model_to_handles = defaultdict(set)
    for handle, rows in existing_handles.items():
        for row in rows:
            sku = norm_space(row.get("Variant SKU", ""))
            if not sku:
                continue
            art = extract_art_from_sku(sku, art_candidates)
            if art:
                art_to_handles[art].add(handle)
                model_to_handles[art[:7]].add(handle)
    return art_to_handles, model_to_handles


def build_cargo_indexes(cargo_rows):
    by_art = {}
    by_model = defaultdict(list)
    for row in cargo_rows:
        art = row.get("Art- Nr.", "").upper()
        model = row.get("SKU", "").upper()
        if art:
            by_art[art] = row
        if model:
            by_model[model].append(row)
    return by_art, by_model


def build_erp_indexes(erp_rows):
    by_sku = {}
    for row in erp_rows:
        by_sku[row["商品编码"]] = row
    return by_sku


def patch_existing_row(row, cargo_row, erp_row, first_row, current_handle_fit, is_product_row=False):
    meta = cargo_row_meta(cargo_row, first_row)
    if is_product_row:
        for key, value in meta.items():
            row[key] = value
        row["Vendor"] = "Poco Blush"
        row["Tags"] = build_tags([cargo_row])
    row["Variant Inventory Tracker"] = "shopify"
    row["Variant Inventory Policy"] = "deny"
    row["Variant Fulfillment Service"] = "manual"
    row["Variant Requires Shipping"] = "true"
    row["Variant Taxable"] = "true"
    row["Variant Price"] = variant_price(cargo_row, row)
    row["Variant SKU"] = erp_row["商品编码"]
    row["Image Src"] = first_nonempty(erp_row.get("图片", ""), row.get("Image Src", ""))
    row["Image Alt Text"] = first_nonempty(row.get("Image Alt Text", ""), meta["Title"])
    sanitize_image_fields(row)
    row[PRODUCT_METAFIELD_COMPOSITION] = cargo_row.get("Fabric", "") or row.get(PRODUCT_METAFIELD_COMPOSITION, "")
    row[PRODUCT_METAFIELD_DESIGN] = cargo_row.get("Design (EN)", "") or row.get(PRODUCT_METAFIELD_DESIGN, "")
    row[PRODUCT_METAFIELD_MODEL] = cargo_row.get("SKU", "") or row.get(PRODUCT_METAFIELD_MODEL, "")
    if current_handle_fit:
        row[PRODUCT_METAFIELD_CLOTHING_FIT] = current_handle_fit


def empty_row_from_header(header):
    return {col: "" for col in header}


def infer_option_structure(model_rows, erp_rows_for_model):
    colors = [normalize_color_en(row.get("Color (EN)", "")) for row in model_rows if normalize_color_en(row.get("Color (EN)", ""))]
    unique_colors = []
    for color in colors:
        if color not in unique_colors:
            unique_colors.append(color)
    size_values = [norm_space(r.get("规格", "")) for r in erp_rows_for_model]
    nonempty_sizes = [s for s in size_values if s and s != "非质量问题不支持退换货"]
    has_size = bool(nonempty_sizes)
    multi_color = len(unique_colors) > 1
    if not has_size and not multi_color:
        return ("Title", "", "Default Title", "")
    if not has_size and multi_color:
        return ("Color", "", None, "")
    if has_size and not multi_color:
        return ("Size", "", None, "")
    return ("Size", "Color", None, None)


def make_new_product_rows(header, handle, model, cargo_rows, erp_rows, existing_handles_set):
    first_cargo = cargo_rows[0]
    option1_name, option2_name, default_opt1, _ = infer_option_structure(cargo_rows, erp_rows)
    by_art = {row["Art- Nr."].upper(): row for row in cargo_rows}
    rows = []
    existing_handle_candidate = handle
    if existing_handle_candidate in existing_handles_set:
        existing_handle_candidate = "{}-{}".format(handle, slugify(model))
    product_meta = cargo_row_meta(first_cargo)
    tags = build_tags(cargo_rows)
    title = product_meta["Title"]
    fit_value = first_cargo.get("Clothing Fit", "")
    for idx, erp_row in enumerate(sorted(erp_rows, key=lambda row: row["商品编码"])):
        art = None
        for candidate in by_art:
            if erp_row["商品编码"].upper().startswith(candidate):
                art = candidate
                break
        cargo_row = by_art.get(art, first_cargo)
        row = empty_row_from_header(header)
        row["Handle"] = existing_handle_candidate
        if idx == 0:
            row["Title"] = title
            row["Body (HTML)"] = build_body_html(cargo_row.get("Product Description", ""), cargo_row.get("Detail Highlights (EN)", ""))
            row["Vendor"] = "Poco Blush"
            row["Product Category"] = product_meta["Product Category"]
            row["Type"] = product_meta["Type"]
            row["Tags"] = tags
            row["Published"] = "false"
            row["SEO Title"] = product_meta["SEO Title"]
            row["SEO Description"] = product_meta["SEO Description"]
            row["Status"] = "draft"
            row[PRODUCT_METAFIELD_COMPOSITION] = cargo_row.get("Fabric", "")
            row[PRODUCT_METAFIELD_DESIGN] = cargo_row.get("Design (EN)", "")
            row[PRODUCT_METAFIELD_MODEL] = cargo_row.get("SKU", "")
            row[PRODUCT_METAFIELD_CLOTHING_FIT] = fit_value
        row["Option1 Name"] = option1_name
        row["Option1 Value"] = default_opt1 or map_erp_size(erp_row.get("规格", ""))
        row["Option2 Name"] = option2_name
        if option2_name:
            row["Option2 Value"] = normalize_color_en(cargo_row.get("Color (EN)", "")) or norm_space(erp_row.get("颜色", ""))
        elif option1_name == "Color":
            row["Option1 Value"] = normalize_color_en(cargo_row.get("Color (EN)", "")) or norm_space(erp_row.get("颜色", ""))
        row["Variant SKU"] = erp_row["商品编码"]
        row["Variant Inventory Tracker"] = "shopify"
        row["Variant Inventory Policy"] = "deny"
        row["Variant Fulfillment Service"] = "manual"
        row["Variant Price"] = variant_price(cargo_row)
        row["Variant Requires Shipping"] = "true"
        row["Variant Taxable"] = "true"
        row["Image Src"] = norm_space(erp_row.get("图片", ""))
        row["Image Alt Text"] = title
        sanitize_image_fields(row)
        rows.append(row)
    return rows


def choose_existing_handle_for_art(art, art_to_handles):
    handles = sorted(art_to_handles.get(art.upper(), set()))
    return handles[0] if len(handles) == 1 else ""


def ensure_header(existing_header):
    header = list(existing_header)
    if PRODUCT_METAFIELD_CLOTHING_FIT not in header:
        header.append(PRODUCT_METAFIELD_CLOTHING_FIT)
    return header


def build_outputs(cargo_rows, erp_rows, shopify_header, shopify_rows, review_path, summary_path, out_csv_path):
    header = ensure_header(shopify_header)
    existing_handles, existing_by_sku = group_existing_shopify_rows(shopify_rows)
    cargo_by_art, cargo_by_model = build_cargo_indexes(cargo_rows)
    art_candidates = sorted(cargo_by_art.keys(), key=len, reverse=True)
    art_to_handles, _ = build_existing_prefix_maps(existing_handles, art_candidates)
    erp_by_sku = build_erp_indexes(erp_rows)

    review_rows = []
    summary = Counter()
    existing_output_rows = []
    existing_handle_fit = {}
    new_rows_by_handle = defaultdict(list)
    new_handle_seen = set(existing_handles.keys())
    erp_rows_by_model = defaultdict(list)

    for cargo_row in cargo_rows:
        fit_value = cargo_row.get("Clothing Fit", "")
        if not fit_value:
            review_rows.append(
                {
                    "kind": "clothing_fit_unresolved",
                    "identifier": cargo_row.get("Art- Nr.", "") or cargo_row.get("SKU", ""),
                    "detail": "Clothing Fit empty after inference",
                }
            )
            summary["fit_unresolved"] += 1
        else:
            existing_handle = choose_existing_handle_for_art(cargo_row.get("Art- Nr.", ""), art_to_handles)
            if existing_handle and existing_handle not in existing_handle_fit:
                existing_handle_fit[existing_handle] = fit_value

    resolved_new_rows = []
    exact_existing_skus = set(existing_by_sku.keys())

    for erp_row in erp_rows:
        sku = erp_row["商品编码"]
        art = extract_art_from_sku(sku, art_candidates)
        if sku in exact_existing_skus:
            summary["existing_exact_sku"] += 1
            continue
        if art is None:
            review_rows.append(
                {
                    "kind": "join_unresolved",
                    "identifier": sku,
                    "detail": "No unique cargo Art- Nr. prefix match",
                }
            )
            summary["join_unresolved"] += 1
            continue
        cargo_row = cargo_by_art[art]
        existing_handle = choose_existing_handle_for_art(art, art_to_handles)
        if existing_handle:
            resolved_new_rows.append((existing_handle, cargo_row, erp_row))
            summary["existing_missing_variant"] += 1
        else:
            erp_rows_by_model[cargo_row["SKU"].upper()].append(erp_row)
            summary["new_candidate_variant"] += 1

    for handle, rows in existing_handles.items():
        first_variant = next((row for row in rows if norm_space(row.get("Variant SKU", ""))), rows[0])
        first_sku = norm_space(first_variant.get("Variant SKU", ""))
        first_row = rows[0]
        first_art = extract_art_from_sku(first_sku, art_candidates) if first_sku else None
        cargo_row = cargo_by_art.get(first_art) if first_art else None
        for row in rows:
            row = {col: row.get(col, "") for col in header}
            sku = norm_space(row.get("Variant SKU", ""))
            if sku and sku in erp_by_sku:
                art = extract_art_from_sku(sku, art_candidates)
                if art and art in cargo_by_art:
                    patch_existing_row(
                        row,
                        cargo_by_art[art],
                        erp_by_sku[sku],
                        first_row,
                        existing_handle_fit.get(handle, ""),
                        is_product_row=(row.get("_idx") == first_row.get("_idx")),
                    )
            elif row.get(PRODUCT_METAFIELD_CLOTHING_FIT):
                pass
            elif existing_handle_fit.get(handle):
                row[PRODUCT_METAFIELD_CLOTHING_FIT] = existing_handle_fit[handle]
            if row.get("_idx") == first_row.get("_idx") and cargo_row:
                meta = cargo_row_meta(cargo_row, first_row)
                for key, value in meta.items():
                    row[key] = value
                if existing_handle_fit.get(handle):
                    row[PRODUCT_METAFIELD_CLOTHING_FIT] = existing_handle_fit[handle]
            existing_output_rows.append(row)

    rows_to_add_by_handle = defaultdict(list)
    for handle, cargo_row, erp_row in resolved_new_rows:
        rows_to_add_by_handle[handle].append((cargo_row, erp_row))

    final_existing_rows = []
    seen_added = set()
    handle_groups = defaultdict(list)
    for row in existing_output_rows:
        handle_groups[row["Handle"]].append(row)
    for handle, rows in handle_groups.items():
        final_existing_rows.extend(rows)
        additions = rows_to_add_by_handle.get(handle, [])
        if not additions:
            continue
        first_row = rows[0]
        option1_name = first_row.get("Option1 Name", "") or "Size"
        option2_name = first_row.get("Option2 Name", "")
        for cargo_row, erp_row in sorted(additions, key=lambda item: item[1]["商品编码"]):
            sku = erp_row["商品编码"]
            if sku in seen_added:
                continue
            seen_added.add(sku)
            new_row = empty_row_from_header(header)
            new_row["Handle"] = handle
            new_row["Option1 Name"] = option1_name
            new_row["Option1 Value"] = map_erp_size(erp_row.get("规格", ""))
            new_row["Option2 Name"] = option2_name
            if option2_name:
                art_prefix = cargo_row.get("Art- Nr.", "").upper()
                existing_values = {
                    r.get("Option2 Value", "")
                    for r in rows
                    if r.get("Option2 Value", "") and norm_space(r.get("Variant SKU", "")).upper().startswith(art_prefix)
                }
                if not existing_values:
                    existing_values = {r.get("Option2 Value", "") for r in rows if r.get("Option2 Value", "")}
                color_value = normalize_color_en(cargo_row.get("Color (EN)", ""))
                if not color_value and len(existing_values) == 1:
                    color_value = next(iter(existing_values))
                elif len(existing_values) == 1:
                    color_value = next(iter(existing_values))
                new_row["Option2 Value"] = color_value
            patch_existing_row(new_row, cargo_row, erp_row, first_row, existing_handle_fit.get(handle, ""))
            final_existing_rows.append(new_row)

    for model, model_erp_rows in sorted(erp_rows_by_model.items()):
        cargo_model_rows = cargo_by_model.get(model, [])
        if not cargo_model_rows:
            review_rows.append(
                {
                    "kind": "new_product_unresolved",
                    "identifier": model,
                    "detail": "Resolved ERP rows but no cargo model rows",
                }
            )
            summary["new_product_unresolved"] += len(model_erp_rows)
            continue
        if any(not row.get("Clothing Fit", "") for row in cargo_model_rows):
            review_rows.append(
                {
                    "kind": "new_product_skipped",
                    "identifier": model,
                    "detail": "Missing Clothing Fit in cargo copy",
                }
            )
            summary["new_product_skipped"] += len(model_erp_rows)
            continue
        title_source = first_nonempty(cargo_model_rows[0].get("Product Name", ""), model)
        handle = slugify(title_source)
        if handle in new_handle_seen:
            handle = "{}-{}".format(handle, slugify(model))
        new_handle_seen.add(handle)
        rows = make_new_product_rows(header, handle, model, cargo_model_rows, model_erp_rows, set(existing_handles.keys()))
        new_rows_by_handle[handle].extend(rows)
        summary["new_product_variants"] += len(rows)
        summary["new_products"] += 1

    final_rows = final_existing_rows
    for handle in sorted(new_rows_by_handle.keys()):
        final_rows.extend(new_rows_by_handle[handle])

    seen_keys = set()
    for row in final_rows:
        key = (
            row.get("Handle", ""),
            row.get("Option1 Value", ""),
            row.get("Option2 Value", ""),
            row.get("Variant SKU", ""),
        )
        if key in seen_keys and row.get("Variant SKU"):
            review_rows.append(
                {
                    "kind": "duplicate_variant",
                    "identifier": row.get("Variant SKU", ""),
                    "detail": "Duplicate handle/option combination in output",
                }
            )
            summary["duplicate_variant"] += 1
        seen_keys.add(key)

    with open(out_csv_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=header)
        writer.writeheader()
        for row in final_rows:
            sanitize_image_fields(row)
            writer.writerow({col: row.get(col, "") for col in header})

    with open(review_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["kind", "identifier", "detail"])
        writer.writeheader()
        for row in review_rows:
            writer.writerow(row)

    summary_payload = {
        "existing_exact_sku": summary["existing_exact_sku"],
        "existing_missing_variant": summary["existing_missing_variant"],
        "new_candidate_variant": summary["new_candidate_variant"],
        "new_product_variants": summary["new_product_variants"],
        "new_products": summary["new_products"],
        "join_unresolved": summary["join_unresolved"],
        "fit_unresolved": summary["fit_unresolved"],
        "new_product_skipped": summary["new_product_skipped"],
        "duplicate_variant": summary["duplicate_variant"],
        "output_rows": len(final_rows),
    }
    with open(summary_path, "w", encoding="utf-8") as f:
        json.dump(summary_payload, f, ensure_ascii=False, indent=2)


def main():
    parser = argparse.ArgumentParser(description="Generate a Poco Shopify CSV and cargo copy with Clothing Fit.")
    parser.add_argument("--cargo", default="Poco Blush - 2025 SS Collection - EN - All.xlsx")
    parser.add_argument("--erp", default="商品资料_20260309183508_146437075_1.xlsx")
    parser.add_argument("--existing", default="Shopify已上品.csv")
    parser.add_argument("--cargo-out", default="Poco Blush - 2025 SS Collection - EN - All.with-clothing-fit.xlsx")
    parser.add_argument("--out", default="shopify_products_25ss.csv")
    parser.add_argument("--review-out", default="shopify_products_25ss_review.csv")
    parser.add_argument("--summary-out", default="shopify_products_25ss_summary.json")
    args = parser.parse_args()

    cargo_header, cargo_rows = load_cargo(args.cargo)
    if "Clothing Fit" not in cargo_header:
        cargo_header = cargo_header + ["Clothing Fit"]
    model_folder_hints = collect_model_folder_hints(Path(args.cargo).resolve().parent)
    fit_by_row_number = {}
    for cargo_row in cargo_rows:
        hint_keys = [cargo_row.get("SKU", "").upper(), cargo_row.get("Art- Nr.", "").upper()]
        folder_hints = []
        for key in hint_keys:
            folder_hints.extend(model_folder_hints.get(key, []))
        fit_value, conflicts = infer_clothing_fit(cargo_row, folder_hints)
        cargo_row["Clothing Fit"] = fit_value
        cargo_row["_fit_conflicts"] = conflicts
        fit_by_row_number[cargo_row["_row_no"]] = fit_value

    write_cargo_copy_with_fit(args.cargo, args.cargo_out, fit_by_row_number)

    _, erp_rows = load_erp(args.erp)
    shopify_header, shopify_rows = load_shopify(args.existing)
    build_outputs(
        cargo_rows,
        erp_rows,
        shopify_header,
        shopify_rows,
        args.review_out,
        args.summary_out,
        args.out,
    )


if __name__ == "__main__":
    main()
