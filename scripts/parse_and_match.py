"""Offline parser & matcher: maps cached BB & POLT24 catalog data to RFQ items.

Reads strictly from ./cache/bb_catalog_items.json, ./cache/polt24_product_details.json,
and the source workbook (read-only). Writes ./cache/parsed_matches.json.
"""

from __future__ import annotations

import json
import re
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
WORKBOOK_SRC = ROOT / "source" / "Metric Fastener Bulk RFQ Bundle (M2\u2013M8).xlsx"
CACHE_DIR = ROOT / "cache"
VAT_RATE = 1.24

# Standard family mapping: workbook col C -> (allowed primary standards, allowed TX standards)
STD_FAMILIES: dict[str, tuple[set[str], set[str]]] = {
    "DIN 912 / ISO 4762": ({"DIN 912", "ISO 4762"}, {"ISO 14579"}),
    "ISO 10642 / DIN 7991": ({"ISO 10642", "DIN 7991"}, {"ISO 14581"}),
    "ISO 7380-1": ({"ISO 7380", "ISO 7380-1"}, {"ISO 14583"}),
    "DIN 125 / ISO 7089": ({"DIN 125", "ISO 7089"}, set()),
    "DIN 9021 / ISO 7093-1": ({"DIN 9021", "ISO 7093", "ISO 7093-1"}, set()),
    "DIN 127": ({"DIN 127"}, set()),
    "DIN 934 / ISO 4032": ({"DIN 934", "ISO 4032"}, set()),
    "DIN 985 / ISO 10511": ({"DIN 985", "ISO 10511"}, set()),
    "DIN 439 / ISO 4035": ({"DIN 439", "ISO 4035"}, set()),
    "DIN 6923 / DIN EN 1661": ({"DIN 6923", "EN 1661", "DIN EN 1661"}, set()),
}

# Inner-hole diameter mapping for DIN 125 / DIN 9021 washers on Baltic Bolt
WASHER_ID_MAP = {
    "M2": "2.2",
    "M2.5": "2.7",
    "M3": "3.2",
    "M4": "4.3",
    "M5": "5.3",
    "M6": "6.4",
    "M8": "8.4",
}

ANCHOR_SKUS_BB = {"23403010", "01303006", "01303008", "22703010", "22203010", "11403010", "010642080000030010", "23403008", "23403008M"}


def norm_num(s: str) -> str:
    s = s.strip().replace(",", ".")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s


def load_rfq_items() -> list[dict[str, Any]]:
    wb = openpyxl.load_workbook(WORKBOOK_SRC, data_only=True, read_only=True)
    items: list[dict[str, Any]] = []
    for tab, max_row in [("Bolts", 134), ("Washers & Nuts", 44)]:
        ws = wb[tab]
        for r_idx, row in enumerate(ws.iter_rows(min_row=2, max_row=max_row, values_only=True), start=2):
            if not row[0]:
                continue
            length = None
            if tab == "Bolts" and row[5] not in (None, "—", "-"):
                length = norm_num(str(row[5]))
            items.append({
                "tab": tab,
                "row": r_idx,
                "id": str(row[0]).strip(),
                "category": str(row[1] or "").strip(),
                "standard_raw": str(row[2] or "").strip(),
                "tx_alt_raw": str(row[3] or "").strip(),
                "size": str(row[4] or "").strip().upper(),
                "length": length,
                "pref_grade": str(row[7] or "").strip(),
                "sub_ok": str(row[8] or "").strip(),
                "qty": int(row[9] or 0),
                "orig_k": str(row[10] or ""),
                "orig_l": row[11],
            })
    wb.close()
    return items


def classify_material(text: str, group_name: str = "") -> tuple[str, str]:
    """Return (grade_code, drive). grade_code examples: 8.8, 8.8 ZP, 10.9, 10.9 ZP, 12.9, A2, A4, 4.8 ZP, CLASS8 ZP, EXCLUDED:xxx."""
    s = f" {group_name} {text} "
    su = s.upper()
    # Drive detection
    drive = "TX" if re.search(r"\b(?:TX|TORX|ISO\s*14579|ISO\s*14581|ISO\s*14583)\b", su) else "HEX"

    # Hard exclusions (non-steel/stainless exotic materials or specialty coatings)
    if re.search(r"\b(BUMAX|A5|1\.4571|1\.4462|1\.7218|TI\b|TITANIUM|BRONZE|BRONZ|MESSING|\bMS\b|\bAL\b|ALUMIN|\bCU\b|COPPER|NYLON|PLASTIC|PA6)\b", su):
        return "EXCLUDED_MAT", drive
    if re.search(r"\b(FLZN|FLZNL|HDG|KUUMTSINK|480H|NITRO|ZINC\s*PLATED\s*8\s*TLP|8\s*TLP|TLP)\b", su):
        # Hot-dip galv / zinc flake / thick-layer passivated: keep in All_Variants but tag distinctly
        if "HDG" in su or "KUUMTSINK" in su:
            return "HDG", drive
        return "COATED_SPEC", drive

    is_zp = bool(re.search(r"\b(ZP|ZN|ZINC|TSINK|GALV)\b", su))
    is_black = bool(re.search(r"\b(BLACK|MUST|OXIDE|PLAIN)\b", su))

    if re.search(r"\bA4\b|A4-\d+|1\.4401|1\.4404", su):
        return "A4", drive
    if re.search(r"\bA2\b|A2-\d+|1\.4301|1\.4307|1\.4310", su):
        return "A2", drive
    if re.search(r"\b12\.9\b", su):
        return "12.9 ZP" if is_zp else "12.9", drive
    if re.search(r"\b10\.9\b", su):
        return "10.9 ZP" if is_zp else "10.9", drive
    if re.search(r"\b8\.8\b", su):
        return "8.8 ZP" if is_zp else "8.8", drive
    if re.search(r"\b4\.8\b", su):
        return "4.8 ZP" if is_zp else "4.8", drive
    # Nuts classes
    if re.search(r"\b(?:04|05)\b", su):
        return "04 ZP" if is_zp else "04", drive
    if re.search(r"\b(?:6/8|CLASS\s*8|KLASS\s*8|\b8\b)\b", su):
        # Avoid matching "M 8" or "8" as the washer/nut size at end of string
        no_size = re.sub(r"\bM?\s*(?:2[.,]5|2|3|4|5|6|8)(?:\s*MM)?\s*$", "", su.strip())
        if re.search(r"\b(?:6/8|CLASS\s*8|KLASS\s*8|8)\b", no_size):
            return "CLASS8 ZP" if is_zp else "CLASS8", drive
    if re.search(r"\b(?:CLASS\s*10|\b10\b)\b", re.sub(r"\bM?\s*\d+(?:[.,]\d+)?\s*$", "", su.strip())):
        return "CLASS10 ZP" if is_zp else "CLASS10", drive
    # Washers hardness (140HV / 200HV / 300HV)
    if re.search(r"\b(140\s*HV|200\s*HV|300\s*HV|140/100\s*HV|STEEL)\b", su):
        return "STEEL ZP" if is_zp else "STEEL", drive
    # Nuts class 4 / 5 / 6
    no_size = re.sub(r"\bM?\s*(?:2[.,]5|2|3|4|5|6|8)(?:\s*MM)?\s*$", "", su.strip())
    if re.search(r"\b(?:4|5|6)\b", no_size):
        return "LOW_CLASS ZP" if is_zp else "LOW_CLASS", drive
    if is_zp:
        return "STEEL ZP", drive
    return "OTHER", drive


def is_grade_eligible(item: dict[str, Any], grade: str, drive: str, is_flanged_t2: bool = False) -> tuple[bool, str]:
    """Return (eligible_for_col_M_O, reason_if_not)."""
    if is_flanged_t2:
        return False, "ISO7380_TYPE2"
    if grade in ("EXCLUDED_MAT", "HDG", "COATED_SPEC", "OTHER"):
        return False, f"GRADE_{grade}"
    if grade in ("4.8", "4.8 ZP"):
        return False, "GRADE_4.8"
    if grade in ("LOW_CLASS", "LOW_CLASS ZP"):
        return False, "GRADE_LOW_CLASS"

    sub = item["sub_ok"].lower()
    pref = item["pref_grade"].lower()
    allow_tx = "tx" in sub

    if drive == "TX" and not allow_tx:
        return False, "TX_NOT_ALLOWED"

    # Bolts
    if item["tab"] == "Bolts":
        if grade in ("8.8 ZP", "8.8", "10.9 ZP", "10.9", "12.9", "12.9 ZP", "A2", "A4"):
            # Check if 12.9 or stainless (A2/A4) is allowed for this row
            if grade in ("12.9", "12.9 ZP") and not ("12.9" in pref or "12.9" in sub):
                return False, "GRADE_12.9_NOT_LISTED"
            if grade == "A2" and not ("a2" in pref or "a2" in sub):
                return False, "GRADE_A2_NOT_LISTED"
            if grade == "A4" and not ("a2" in pref or "a2" in sub or "a4" in pref or "a4" in sub):
                return False, "GRADE_A4_NOT_LISTED"
            if grade in ("8.8", "8.8 ZP") and not ("8.8" in pref or "8.8" in sub):
                # e.g. ISO 7380-1 prefers 10.9/A2, DIN 912 M2/M2.5 prefers 12.9/A2
                return False, "GRADE_8.8_NOT_LISTED"
            if grade in ("10.9", "10.9 ZP") and not ("10.9" in pref or "10.9" in sub):
                return False, "GRADE_10.9_NOT_LISTED"
            return True, ""
        return False, f"GRADE_{grade}"

    # Washers & Nuts
    cat = item["category"]
    if "Washer" in cat:
        if grade in ("STEEL ZP", "STEEL", "A2", "A4"):
            return True, ""
        return False, f"GRADE_{grade}"
    if cat == "Thin Nut":
        if grade in ("04 ZP", "04", "A2", "A4", "CLASS8 ZP", "CLASS8", "CLASS10 ZP", "CLASS10"):
            return True, ""
        return False, f"GRADE_{grade}"
    # Hex Nut, Nyloc Nut, Flange Nut
    if grade in ("CLASS8 ZP", "CLASS8", "CLASS10 ZP", "CLASS10", "8.8 ZP", "8.8", "A2", "A4"):
        return True, ""
    return False, f"GRADE_{grade}"


def grade_preference_rank(item: dict[str, Any], grade: str, drive: str) -> int:
    """Tie-breaker when prices are equal: prefer ZP/preferred grade, A2 over A4, and HEX drive."""
    rank = 0
    if drive == "TX":
        rank += 50
    if grade == "A4":
        rank += 1
    if "ZP" in grade:
        rank -= 2
    if item["pref_grade"].lower().startswith("12.9") and "12.9" in grade:
        rank -= 1
    if "8.8 zp" in item["pref_grade"].lower() and grade == "8.8 ZP":
        rank -= 3
    if "10.9 zp" in item["pref_grade"].lower() and grade == "10.9 ZP":
        rank -= 3
    return rank


def parse_bb_item(raw: dict[str, Any]) -> dict[str, Any] | None:
    name = str(raw.get("name") or "").strip()
    pl = str(raw.get("parentLabel") or "").strip()
    gname = str(raw.get("groupName") or "").strip()
    full_u = f"{pl} {gname} {name}".upper()

    # Skip fine-pitch, left-hand, inch, specialty non-metric
    if re.search(r"\b(FINE|PEEN|LEFT|VASAK|LH\b|UNF|UNC|TOLL|INCH|83912|88912|83125|83934)\b", full_u):
        return None
    if re.search(r"M\s*\d+\s*[xX\u00d7]\s*(?:0[.,]\d+|1[.,]25|1[.,]5|1[.,]75|2|3)\s*$", name.upper()):
        # Could be fine pitch nut like "M 22 x 1.5" — skip nuts with pitch
        if any(k in pl for k in ("934", "4032", "985", "10511", "439", "4035", "6923", "1661")):
            return None

    # Determine standard
    std = None
    for s in ["DIN 912", "ISO 4762", "ISO 14579", "ISO 10642", "DIN 7991", "ISO 14581",
              "ISO 7380-1", "ISO 7380", "ISO 14583", "DIN 125", "ISO 7089", "DIN 9021",
              "ISO 7093-1", "ISO 7093", "DIN 127", "DIN 934", "ISO 4032", "DIN 985",
              "ISO 10511", "DIN 439", "ISO 4035", "DIN 6923", "EN 1661"]:
        if pl.upper() == s or re.search(rf"\b{re.escape(s)}\b", name.upper()):
            std = s
            break
    if not std:
        return None

    is_flanged_t2 = bool(std in ("ISO 7380", "ISO 7380-1") and re.search(r"\b(TYPE\s*2|TÜÜP\s*2|7380-2)\b", full_u))

    # Extract size & length
    is_bolt = std in ("DIN 912", "ISO 4762", "ISO 14579", "ISO 10642", "DIN 7991", "ISO 14581", "ISO 7380", "ISO 7380-1", "ISO 14583")
    size = None
    length = None
    if is_bolt:
        m = re.search(r"\bM?\s*(2[.,]5|2|3|4|5|6|8)\s*[xX\u00d7]\s*([\d,.]+)\b", name)
        if not m:
            return None
        size = "M" + norm_num(m.group(1))
        length = norm_num(m.group(2))
    else:
        # Washer or nut — grab trailing dimension token (ignore "type A", "form B", "mm")
        tail = re.sub(r"\s*(?:type\s*[ab]|tüüp\s*[ab]|form\s*[ab]|mm)\s*$", "", name, flags=re.I).strip()
        m = re.search(r"(?:^|\s)M?\s*([\d.,]+)$", tail, re.I)
        if not m:
            return None
        tok = norm_num(m.group(1))
        if std in ("DIN 125", "DIN 9021"):
            inv = {v: k for k, v in WASHER_ID_MAP.items()}
            if tok in inv:
                size = inv[tok]
            elif f"M{tok}" in WASHER_ID_MAP:
                # Some entries might already be nominal
                return None  # avoid confusing 2.5 (for M2.3) with M2.5 (2.7)
            else:
                return None
        else:
            if f"M{tok}" in WASHER_ID_MAP:
                size = f"M{tok}"
            else:
                return None

    grade, drive = classify_material(name, gname)
    basis = int(raw.get("priceBasis") or 100)
    price_incl = float(raw.get("priceWithVat") or 0)
    if price_incl <= 0:
        return None
    price_100_incl = price_incl * (100.0 / basis)
    price_100_excl = round(price_100_incl / VAT_RATE, 2)
    avail = float(raw.get("availableAmount") or 0)
    order_avail = float(raw.get("orderAvailableAmount") or 0)
    pack = raw.get("itemsPerPack")
    unit_flag = "" if basis == 100 else f"NORM_FROM_BASIS_{basis}"

    # Check DIN 127 Form A vs B note
    form_note = ""
    if std == "DIN 127":
        if re.search(r"\bTYPE\s*A\b|\bTÜÜP\s*A\b", full_u):
            form_note = "Form A"
        elif re.search(r"\bTYPE\s*B\b|\bTÜÜP\s*B\b", full_u):
            form_note = "Form B"
    elif std in ("DIN 125", "DIN 439"):
        if re.search(r"\bTYPE\s*A\b|\bTÜÜP\s*A\b", full_u):
            form_note = "Form A"
        elif re.search(r"\bTYPE\s*B\b|\bTÜÜP\s*B\b", full_u):
            form_note = "Form B"

    return {
        "supplier": "Baltic Bolt",
        "productId": raw.get("productId"),
        "sku": str(raw.get("code") or ""),
        "name": name,
        "standard": std,
        "size": size,
        "length": length,
        "grade": grade,
        "drive": drive,
        "is_flanged_t2": is_flanged_t2,
        "form_note": form_note,
        "pack_size": pack,
        "avail_qty": avail,
        "order_avail_qty": order_avail,
        "in_stock": avail > 0,
        "price_basis": basis,
        "raw_price_str": f"€{price_incl:.2f} / {basis} pcs (incl. 24% VAT)",
        "price_100_incl": round(price_100_incl, 2),
        "price_100_excl": price_100_excl,
        "vat_basis": "by-group priceWithVat / 1.24 (excl. pending API check)",
        "unit_flag": unit_flag,
        "url": f"https://www.balticbolt.ee/Products/details/{raw.get('productId')}",
    }


def parse_polt24_item(raw: dict[str, Any]) -> dict[str, Any] | None:
    title = str(raw.get("title") or "").strip()
    sku = str(raw.get("sku") or "").strip()
    specs = str(raw.get("specsSnippet") or "")
    combined = f"{title} {sku} {specs}"
    comb_u = combined.upper()

    # Determine standard
    std = None
    for s in ["DIN 912", "DIN912", "ISO 4762", "ISO4762", "ISO 14579", "ISO14579",
              "ISO 10642", "ISO10642", "DIN 7991", "DIN7991", "ISO 14581", "ISO14581",
              "ISO 7380-1", "ISO7380-1", "ISO 7380", "ISO7380", "ISO 14583", "ISO14583",
              "DIN 125", "DIN125", "ISO 7089", "ISO7089", "DIN 9021", "DIN9021",
              "ISO 7093-1", "ISO 7093", "DIN 127", "DIN127", "DIN 934", "DIN934",
              "ISO 4032", "ISO4032", "DIN 985", "DIN985", "ISO 10511", "ISO10511",
              "DIN 439", "DIN439", "ISO 4035", "ISO4035", "DIN 6923", "DIN6923", "EN 1661"]:
        if re.search(rf"\b{re.escape(s)}\b", comb_u):
            std = re.sub(r"^(DIN|ISO)(\d)", r"\1 \2", s)
            break
    if not std:
        return None

    is_bolt = std in ("DIN 912", "ISO 4762", "ISO 14579", "ISO 10642", "DIN 7991", "ISO 14581", "ISO 7380", "ISO 7380-1", "ISO 14583")
    is_flanged_t2 = bool(std in ("ISO 7380", "ISO 7380-1") and re.search(r"7380-2|FLANGE", title.upper()))
    size = None
    length = None
    if is_bolt:
        m = re.search(r"\bM(2[.,]5|2|3|4|5|6|8)\s*[xX\u00d7]\s*([\d,.]+)", title)
        if not m:
            m = re.search(r"\bM(2[.,]5|2|3|4|5|6|8)\s*[xX\u00d7]\s*([\d,.]+)", sku.upper())
        if not m:
            return None
        size = "M" + norm_num(m.group(1))
        length = norm_num(m.group(2))
    else:
        m = re.search(r"\bM(2[.,]5|2|3|4|5|6|8)\b", title.upper())
        if not m:
            return None
        size = "M" + norm_num(m.group(1))

    grade, drive = classify_material(title, sku)
    # Polish POLT24 steel washers ("Zinc-Plated Steel") and 8.8 hex nuts
    if "ZINC-PLATED" in title.upper() or "-ZN" in sku.upper():
        if "Washer" in title or std in ("DIN 125", "DIN 9021", "ISO 7089"):
            grade = "STEEL ZP"
        elif std == "DIN 934" and "8.8" in comb_u:
            grade = "8.8 ZP"

    # Parse price (prefer unitPriceText "€3.57 per 100 pcs")
    unit_text = str(raw.get("unitPriceText") or "").strip()
    cur_text = str(raw.get("curPriceText") or "").strip()
    tax_label = str(raw.get("taxLabel") or "Tax included").strip()
    unit_flag = ""
    price_100_gross = None
    raw_price_str = ""
    m_u = re.search(r"(\d+[.,]\d+)\s*(?:€)?\s*per\s*100", unit_text, re.I) or re.search(r"€\s*(\d+[.,]\d+)\s*per\s*100", unit_text, re.I)
    if m_u:
        price_100_gross = float(m_u.group(1).replace(",", "."))
        raw_price_str = f"{unit_text} ({tax_label})"
    else:
        m_c = re.search(r"(\d+[.,]\d+)", cur_text)
        if m_c:
            price_100_gross = float(m_c.group(1).replace(",", ".")) * 100.0
            unit_flag = "FALLBACK_PCS_X100"
            raw_price_str = f"{cur_text} / pc -> x100 ({tax_label})"
    if price_100_gross is None or price_100_gross <= 0:
        return None

    excl = round(price_100_gross / VAT_RATE, 2)
    stock_qty = raw.get("stockQty")
    stock_text_low = str(raw.get("stockText") or "").lower()
    ld_avail_low = str(raw.get("ldAvailability") or "").lower()
    explicit_oos = ("out of stock" in stock_text_low) or ("outofstock" in ld_avail_low)
    explicit_instock = ("in stock" in stock_text_low) or ("instock" in ld_avail_low)
    if stock_qty is not None:
        try:
            qty_num = int(stock_qty)
            in_stock = qty_num > 0 and not explicit_oos
            stock_state = "OK" if in_stock else "OOS"
        except (TypeError, ValueError):
            qty_num = 0
            in_stock = False
            stock_state = "PARSE_ERROR"
    elif explicit_oos:
        qty_num = 0
        in_stock = False
        stock_state = "OOS"
    elif explicit_instock:
        qty_num = 0
        in_stock = False
        stock_state = "PARSE_ERROR"
    else:
        qty_num = 0
        in_stock = False
        stock_state = "PARSE_ERROR"

    return {
        "supplier": "POLT24",
        "productId": None,
        "sku": sku,
        "name": title,
        "standard": std,
        "size": size,
        "length": length,
        "grade": grade,
        "drive": drive,
        "is_flanged_t2": is_flanged_t2,
        "form_note": "Form A" if re.search(r"\b125\s*A\b", title.upper()) else "",
        "pack_size": 100,
        "avail_qty": qty_num,
        "order_avail_qty": qty_num,
        "in_stock": in_stock,
        "stock_state": stock_state,
        "price_basis": 100,
        "raw_price_str": raw_price_str,
        "price_100_incl": round(price_100_gross, 2),
        "price_100_excl": excl,
        "vat_basis": f"{tax_label} (24% VAT -> /1.24)",
        "unit_flag": unit_flag,
        "url": raw.get("url", ""),
    }


def main() -> int:
    rfq_items = load_rfq_items()
    bb_raw = json.loads((CACHE_DIR / "bb_catalog_items.json").read_text(encoding="utf-8"))
    p24_raw = json.loads((CACHE_DIR / "polt24_product_details.json").read_text(encoding="utf-8"))

    # Parse catalogs & index by (std, size, length)
    bb_parsed = []
    seen_bb = set()
    for r in bb_raw:
        p = parse_bb_item(r)
        if p and p["sku"] not in seen_bb:
            seen_bb.add(p["sku"])
            bb_parsed.append(p)
    print(f"Parsed BB relevant items: {len(bb_parsed)} (from {len(bb_raw)} raw rows)")

    p24_parsed = []
    seen_p24 = set()
    for r in p24_raw:
        p = parse_polt24_item(r)
        if p and p["sku"] not in seen_p24:
            seen_p24.add(p["sku"])
            p24_parsed.append(p)
    print(f"Parsed POLT24 relevant items: {len(p24_parsed)} (from {len(p24_raw)} raw pages)")

    # Build lookup index by (std, size, length)
    def build_idx(rows: list[dict[str, Any]]) -> dict[tuple[str, str, str | None], list[dict[str, Any]]]:
        idx: dict[tuple[str, str, str | None], list[dict[str, Any]]] = {}
        for x in rows:
            key = (x["standard"], x["size"], x["length"])
            idx.setdefault(key, []).append(x)
        return idx

    bb_idx = build_idx(bb_parsed)
    p24_idx = build_idx(p24_parsed)

    ts = datetime.now(timezone.utc).isoformat(timespec="seconds")
    scrape_log: list[dict[str, Any]] = []
    all_variants: list[dict[str, Any]] = []
    bb_winners_pids: set[int] = set()
    anchor_bb_pids: set[int] = set()
    for p in bb_parsed:
        if p["sku"] in ANCHOR_SKUS_BB and isinstance(p["productId"], int):
            anchor_bb_pids.add(p["productId"])

    for item in rfq_items:
        prim_stds, tx_stds = STD_FAMILIES[item["standard_raw"]]
        allowed_stds = prim_stds | tx_stds
        for supplier, s_idx in [("Baltic Bolt", bb_idx), ("POLT24", p24_idx)]:
            candidates: list[dict[str, Any]] = []
            for st in allowed_stds:
                candidates.extend(s_idx.get((st, item["size"], item["length"]), []))
            # Deduplicate by SKU (keep first)
            dedup: dict[str, dict[str, Any]] = {}
            for c in candidates:
                dedup.setdefault(c["sku"], c)
            cands = list(dedup.values())

            eligible_instock = []
            eligible_oos = []
            only_reasons = set()
            for c in cands:
                ok, reason = is_grade_eligible(item, c["grade"], c["drive"], c["is_flanged_t2"])
                all_variants.append({
                    "tab": item["tab"],
                    "item_id": item["id"],
                    "supplier": supplier,
                    "sku": c["sku"],
                    "standard": c["standard"],
                    "name": c["name"],
                    "grade": c["grade"],
                    "drive": c["drive"],
                    "form_note": c["form_note"],
                    "pack_size": c["pack_size"],
                    "avail_qty": c["avail_qty"],
                    "in_stock": c["in_stock"],
                    "raw_price_str": c["raw_price_str"],
                    "price_100_excl": c["price_100_excl"],
                    "eligible": ok,
                    "excl_reason": reason,
                    "url": c["url"],
                    "productId": c["productId"],
                })
                if ok:
                    if c["in_stock"]:
                        eligible_instock.append(c)
                    else:
                        eligible_oos.append(c)
                else:
                    only_reasons.add(reason)

            # Select winner
            winner = None
            alt_summary = ""
            if eligible_instock:
                eligible_instock.sort(key=lambda x: (x["price_100_excl"], grade_preference_rank(item, x["grade"], x["drive"]), -x["avail_qty"]))
                winner = eligible_instock[0]
                status = "OK"
                if supplier == "Baltic Bolt" and isinstance(winner["productId"], int):
                    bb_winners_pids.add(winner["productId"])
                # Brief alts note (up to 2 other in-stock eligible variants)
                alts = [f"{a['sku']} ({a['grade']}, €{a['price_100_excl']:.2f})" for a in eligible_instock[1:3]]
                if alts:
                    alt_summary = "; ".join(alts)
            elif eligible_oos:
                eligible_oos.sort(key=lambda x: (x["price_100_excl"], grade_preference_rank(item, x["grade"], x["drive"])))
                winner = eligible_oos[0]
                if supplier == "Baltic Bolt":
                    status = "ON_REQUEST"
                    if isinstance(winner["productId"], int):
                        bb_winners_pids.add(winner["productId"])
                else:
                    # Distinguish confirmed OOS from missing DOM / PARSE_ERROR
                    if any(x.get("stock_state") == "PARSE_ERROR" for x in eligible_oos) and not any(x.get("stock_state") == "OOS" for x in eligible_oos):
                        status = "PARSE_ERROR"
                    else:
                        status = "OOS"
            elif "GRADE_ONLY_A4" in only_reasons:
                status = "GRADE_ONLY_A4"
                a4s = sorted([c for c in cands if c["grade"] == "A4" and c["in_stock"]], key=lambda x: x["price_100_excl"])
                if not a4s:
                    a4s = sorted([c for c in cands if c["grade"] == "A4"], key=lambda x: x["price_100_excl"])
                if a4s:
                    winner = a4s[0]
            elif cands:
                status = "NEEDS_REVIEW"
                cands_s = sorted(cands, key=lambda x: (not x["in_stock"], x["price_100_excl"]))
                winner = cands_s[0]
            else:
                status = "NOT_FOUND"

            # Record entry
            log_row = {
                "tab": item["tab"],
                "item_id": item["id"],
                "supplier": supplier,
                "status": status,
                "matched_sku": winner["sku"] if winner else "",
                "matched_std": winner["standard"] if winner else "",
                "grade": winner["grade"] if winner else "",
                "drive": winner["drive"] if winner else "",
                "form_note": winner["form_note"] if winner else "",
                "pack_size": winner["pack_size"] if winner else "",
                "avail_qty": winner["avail_qty"] if winner else "",
                "order_avail_qty": winner["order_avail_qty"] if winner else "",
                "in_stock": winner["in_stock"] if winner else False,
                "raw_price_str": winner["raw_price_str"] if winner else "",
                "vat_basis": winner["vat_basis"] if winner else "",
                "price_100_incl": winner["price_100_incl"] if winner else None,
                "price_100_excl": winner["price_100_excl"] if (winner and status == "OK") else None,
                "ref_price_100_excl": winner["price_100_excl"] if winner else None,
                "alt_summary": alt_summary,
                "only_reasons": sorted(only_reasons),
                "unit_flag": winner["unit_flag"] if winner else "",
                "url": winner["url"] if winner else "",
                "productId": winner["productId"] if winner else None,
                "ts": ts,
            }
            scrape_log.append(log_row)

    # Stats summary
    from collections import Counter
    for sup in ("Baltic Bolt", "POLT24"):
        cnt = Counter(r["status"] for r in scrape_log if r["supplier"] == sup)
        print(f"{sup:12s} status counts: {dict(cnt)}")

    out = {
        "rfq_items": rfq_items,
        "scrape_log": scrape_log,
        "all_variants": all_variants,
        "bb_enrich_pids": sorted(bb_winners_pids | anchor_bb_pids),
    }
    (CACHE_DIR / "parsed_matches.json").write_text(json.dumps(out, ensure_ascii=False), encoding="utf-8")
    print(f"Wrote parsed_matches.json: {len(scrape_log)} log rows, {len(all_variants)} variant rows, {len(out['bb_enrich_pids'])} BB productIds to enrich.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
