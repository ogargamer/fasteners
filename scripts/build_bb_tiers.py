"""Build output/BalticBolt_Robotics_RFQ_Tiers.xlsx — a single workbook containing
three Baltic Bolt (Forelli 6, Tallinn) robotics workshop RFQ tiers side by side:
  - Lean          (core M2–M4 + DIN 125 & M3–M4 DIN 9021 wide washers, zero BTN+CAP overlap)
  - Middle        (sweet spot: M2–M4 expanded + M5 starter + 4 washer types + thin/flange nuts)
  - Comprehensive (broadest high-value M2–M5 + M6 nuts/washers, smart 100/100 splits only)

Plus:
  - Summary         (live 3-tier comparison + PU=S rounding delta + discounts + POLT24 note)
  - Optional Extras (specialty/longer Baltic Bolt SKUs worth considering)
  - Email Draft     (EN & EE drafts for balticbolt@balticbolt.ee)

Rules honored:
  - Strictly reads from ./cache/ (bb_catalog_items.json, bb_enriched.json, manifest.jsonl).
  - Never overwrites source/ or earlier outputs.
  - ZERO heat-set inserts (user already owns them).
  - ZERO 4.8 mild steel auto-selected. A4 stainless competes directly on price (non-A4 preferred on ties).
  - ZERO BTN+CAP overlap at same (size, length) unless split <= 100 pcs each and <= €1.05/100 apart.
  - Explicit [TX] drive labeling and ISO 14583/14581 notes.
  - Live PU=S full-box rounding calculation on every tier.
  - Centralized VAT_RATE = 0.24 (Estonia 2026).
"""

from __future__ import annotations

import json
import math
import re
from collections import defaultdict
from datetime import datetime, timezone
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

ROOT = Path(__file__).resolve().parent.parent
CACHE_DIR = ROOT / "cache"
OUTPUT_DIR = ROOT / "output"
OUT_XLSX = OUTPUT_DIR / "BalticBolt_Robotics_RFQ_Tiers.xlsx"

BB_CATALOG_JSON = CACHE_DIR / "bb_catalog_items.json"
BB_ENRICHED_JSON = CACHE_DIR / "bb_enriched.json"
P24_DETAILS_JSON = CACHE_DIR / "polt24_product_details.json"
MANIFEST_JSONL = CACHE_DIR / "manifest.jsonl"

# Centralized Estonia VAT rate (2026)
VAT_RATE = 0.24
UNIT_COST_CEILING_M24 = 0.05  # €/pc excl. VAT default ceiling for M2–M4

# Palette (forest-slate accent distinct from POLT24's navy!)
DARK = "134E4A"
HEADER_TEAL = "0F766E"
SLATE_MID = "334155"
NAVY_ACCENT = "1F3A5F"
SUBHEADER = "E6F4F1"
ZEBRA = "F7FAFC"
TOTAL_BG = "E2E8F0"
INPUT_BG = "E8F0FE"
OK_BG = "E6F4EA"
OK_FG = "137333"
WARN_BG = "FFF4E5"
WARN_FG = "B06000"
FLAG_BG = "FEF3C7"
FLAG_FG = "92400E"
TX_BG = "EDE9FE"
TX_FG = "5B21B6"
BORDER_COLOR = "CBD5E1"

thin_side = Side(style="thin", color=BORDER_COLOR)
med_dark = Side(style="medium", color=DARK)
CELL_BORDER = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
TOTAL_BORDER = Border(top=Side(style="thin", color=DARK), bottom=med_dark, left=thin_side, right=thin_side)
FONT_FAMILY = "Calibri"

CAT_LIST = [
    "Countersunk",
    "Button / Pan",
    "Socket Cap",
    "Flat Washer",
    "Wide Washer",
    "Spring Washer",
    "Nylon Washer",
    "Hex Nut",
    "Nyloc Nut",
    "Thin Hex Nut",
    "Flange Nut",
]
CAT_ORD = {c: i for i, c in enumerate(CAT_LIST)}
SZ_ORD = {"M2": 0, "M2.5": 1, "M3": 2, "M4": 3, "M5": 4, "M6": 5, "M8": 6}
CAT_TAG_FILL = {
    "Countersunk": PatternFill("solid", fgColor="E0F2FE"),
    "Button / Pan": PatternFill("solid", fgColor="EDE9FE"),
    "Socket Cap": PatternFill("solid", fgColor="DBEAFE"),
    "Flat Washer": PatternFill("solid", fgColor="ECFDF5"),
    "Wide Washer": PatternFill("solid", fgColor="D1FAE5"),
    "Spring Washer": PatternFill("solid", fgColor="CCFBF1"),
    "Nylon Washer": PatternFill("solid", fgColor="FCE7F3"),
    "Hex Nut": PatternFill("solid", fgColor="FEF9C3"),
    "Nyloc Nut": PatternFill("solid", fgColor="FEF3C7"),
    "Thin Hex Nut": PatternFill("solid", fgColor="FDE68A"),
    "Flange Nut": PatternFill("solid", fgColor="FFEDD5"),
}


def setup_print(ws: openpyxl.worksheet.worksheet.Worksheet, landscape: bool = True) -> None:
    ws.views.sheetView[0].showGridLines = False
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.5, bottom=0.5, header=0.25, footer=0.25)


def get_cache_timestamp() -> tuple[str, int | None]:
    if not MANIFEST_JSONL.exists():
        return "unknown", None
    ts_list = []
    for line in MANIFEST_JSONL.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            obj = json.loads(line)
            if obj.get("ts"):
                ts_list.append(str(obj["ts"]))
        except json.JSONDecodeError:
            continue
    if not ts_list:
        return "unknown", None
    latest = max(ts_list)
    dt = datetime.fromisoformat(latest.replace("Z", "+00:00"))
    age = max(0, (datetime.now(timezone.utc) - dt).days)
    return dt.strftime("%Y-%m-%d"), age


def safe_int(v: Any) -> int:
    try:
        return int(float(v)) if v not in (None, "") else 0
    except (ValueError, TypeError):
        return 0


def parse_grade(nm: str) -> str:
    s = nm.upper()
    if re.search(r"\bA4\b", s):
        return "A4"
    if re.search(r"\b4\.8\b|\b4,8\b", s):
        return "4.8"
    if re.search(r"\bA2\b", s):
        return "A2"
    m = re.search(r"\b(12\.9|10\.9|8\.8)\b", s)
    if m:
        return m.group(1)
    if re.search(r"\bPA\b", s):
        return "PA"
    if "ZN" in s or "ZP" in s or "ZINC" in s:
        return "ZP"
    return "Steel"


def load_bb_catalog() -> dict[str, dict[str, Any]]:
    enr = json.loads(BB_ENRICHED_JSON.read_text(encoding="utf-8")) if BB_ENRICHED_JSON.exists() else {}
    by_code: dict[str, dict[str, Any]] = {}
    for it in json.loads(BB_CATALOG_JSON.read_text(encoding="utf-8")):
        if not it.get("active"):
            continue
        code = str(it.get("code") or "").strip()
        if not code:
            continue
        basis = float(it.get("priceBasis") or 100.0)
        pv = float(it.get("priceWithVat") or 0.0)
        if pv <= 0:
            continue
        excl = round(pv * (100.0 / basis) / (1.0 + VAT_RATE), 2)
        e = enr.get(code) or {}
        tallinn_lbl = str(e.get("tallinn_stock") or "").strip()
        stk = safe_int(it.get("availableAmount"))
        stk_src = f"Tln:{tallinn_lbl}" if tallinn_lbl else "Catalog"
        nm = it.get("name") or ""
        pl = it.get("parentLabel") or ""
        by_code[code] = {
            "code": code,
            "name": nm,
            "std": pl,
            "grade": parse_grade(nm),
            "stock": stk,
            "stock_src": stk_src,
            "total_avail": stk,
            "pack_size": max(1, safe_int(it.get("itemsPerPack"))),
            "price_basis": int(basis),
            "price_100_excl": excl,
            "vat_check": e.get("vat_check", ""),
            "url": f"https://www.balticbolt.ee/Products/details/{it.get('productId')}",
        }
    return by_code


def load_p24_quick_map() -> dict[tuple[str, str, float | None], float]:
    """Quick (cat_group, sz, ln) -> cheapest in-stock POLT24 €/100 excl. VAT
    (including A4 when cheaper) strictly for benchmark notes.
    """
    out: dict[tuple[str, str, float | None], float] = {}
    if not P24_DETAILS_JSON.exists():
        return out
    for p in json.loads(P24_DETAILS_JSON.read_text(encoding="utf-8")):
        sku = (p.get("sku") or "").strip().upper()
        if safe_int(p.get("stockQty")) <= 0:
            continue
        t = p.get("unitPriceText") or ""
        m_p = re.search(r"€\s*([0-9]+(?:[.,][0-9]+)?)\s*per\s*100", t, re.I)
        if not m_p:
            continue
        excl = round(float(m_p.group(1).replace(",", ".")) / (1.0 + VAT_RATE), 2)
        m = re.match(r"^(10642|ISO7380-1|912)-M(\d+(?:\.\d+)?)X(\d+(?:\.\d+)?)-", sku)
        if m:
            grp = {"10642": "Countersunk", "ISO7380-1": "Button / Pan", "912": "Socket Cap"}[m.group(1)]
            key = (grp, f"M{m.group(2)}", float(m.group(3)))
            if key not in out or excl < out[key]:
                out[key] = excl
            continue
        m2 = re.match(r"^(DIN125|934|985)-(?:A-)?M(\d+(?:\.\d+)?)-", sku)
        if m2:
            grp = {"DIN125": "Flat Washer", "934": "Hex Nut", "985": "Nyloc Nut"}[m2.group(1)]
            key = (grp, f"M{m2.group(2)}", None)
            if key not in out or excl < out[key]:
                out[key] = excl
    return out


def resolve_specs(
    cat: dict[str, dict[str, Any]],
    prefix: str,
    specs: list[tuple[str, str, float | None, str, int, str, str]],
) -> list[dict[str, Any]]:
    heads_by_sl: dict[tuple[str, float], list[tuple[str, int, float]]] = defaultdict(list)
    items: list[dict[str, Any]] = []
    for category, sz, ln, code, qty, drive, note in specs:
        p = cat.get(code)
        if not p:
            raise ValueError(f"{prefix}: SKU not found in active BB cache: {code}")
        if p["grade"] == "4.8":
            raise ValueError(f"{prefix}: Disallowed grade {p['grade']} on {code} ({p['name']})")
        if p["grade"] == "A4" and "A4" not in note:
            note = f"[A4 marine-grade] {note}".strip()
        if p["total_avail"] <= 0:
            raise ValueError(f"{prefix}: SKU OOS in BB catalog: {code} ({p['name']})")
        if p["price_basis"] != 100:
            note = (note + " " if note else "") + f"[priceBasis={p['price_basis']}]"
        if drive == "TX" and "[TX]" not in note:
            note = f"[TX] {note}".strip()
        if category in ("Button / Pan", "Socket Cap") and ln is not None:
            heads_by_sl[(sz, float(ln))].append((category, qty, p["price_100_excl"]))
        pk = p["pack_size"]
        rounded_qty = int(math.ceil(qty / pk) * pk)
        items.append({
            "id": "",
            "cat": category,
            "std": p["std"],
            "sz": sz,
            "ln": ln,
            "sku": code,
            "name": p["name"],
            "grade": p["grade"],
            "drive": drive,
            "qty": qty,
            "stock": p["stock"],
            "stock_src": p["stock_src"],
            "pack_size": pk,
            "rounded_qty": rounded_qty,
            "unit_100": p["price_100_excl"],
            "url": p["url"],
            "note": note,
            "over_ceil": p["price_100_excl"] > UNIT_COST_CEILING_M24 * 100.0,
        })

    # Enforce strict head-overlap rule
    for (sz, ln), entries in heads_by_sl.items():
        if len({e[0] for e in entries}) > 1:
            prices = [e[2] for e in entries]
            qtys = [e[1] for e in entries]
            if max(prices) - min(prices) > 1.05 or max(qtys) > 100:
                raise ValueError(f"{prefix}: Disallowed BTN+CAP overlap at {sz}x{ln:g}: {entries}")

    items.sort(key=lambda x: (CAT_ORD.get(x["cat"], 99), SZ_ORD.get(x["sz"], 99), x["ln"] or 0))
    for i, it in enumerate(items, start=1):
        it["id"] = f"{prefix}-{i:02d}"
    return items


def find_best_code(cat: dict[str, dict[str, Any]], stds: tuple[str, ...], pattern: str, max_price: float = 999.0, prefer_hex: bool = True) -> str:
    rx = re.compile(pattern, re.I)
    cands = []
    for p in cat.values():
        if p["std"] not in stds or p["grade"] == "4.8" or p["total_avail"] < 50:
            continue
        if not rx.search(p["name"]):
            continue
        if re.search(r"\b(fine|peen|LH|vasak|UNF|UNC|MS|brass|AL|alu|Cu|Ti|bronze|A5|Bumax|HDG|flZn|TLP|type\s*2|7380-2|flang)\b", p["name"], re.I):
            continue
        if p["price_100_excl"] > max_price:
            continue
        is_tx = p["std"] in ("ISO 14579", "ISO 14581", "ISO 14583")
        is_a4 = p["grade"] == "A4"
        eff = p["price_100_excl"] + (0.5 if (prefer_hex and is_tx) else 0.0)
        cands.append((eff, 1 if is_a4 else 0, p["price_100_excl"], p["code"]))
    if not cands:
        raise ValueError(f"No BB match for {stds} / {pattern}")
    return min(cands)[3]


def build_tiers(cat: dict[str, dict[str, Any]]) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    def bolt(head: str, sz: str, ln: float) -> tuple[str, str]:
        sz_num = sz[1:].replace(".", r"\.")
        ln_str = f"{ln:g}"
        pat = rf"M\s*{sz_num}\s*[x×X]\s*{ln_str}\b"
        if head == "CSK":
            code = find_best_code(cat, ("ISO 10642", "ISO 14581"), pat)
            drv = "TX" if cat[code]["std"] == "ISO 14581" else "HEX"
        elif head == "BTN":
            code = find_best_code(cat, ("ISO 7380", "ISO 14583"), pat)
            drv = "TX" if cat[code]["std"] == "ISO 14583" else "HEX"
        else:
            code = find_best_code(cat, ("DIN 912", "ISO 4762", "ISO 14579"), pat)
            drv = "TX" if cat[code]["std"] == "ISO 14579" else "HEX"
        return code, drv

    # Helper to pick cheapest of BTN vs CAP (HEX preferred by +€0.50 tie-break)
    def best_bc(sz: str, ln: float) -> tuple[str, str, str]:
        cands = []
        for h, cname in [("BTN", "Button / Pan"), ("CAP", "Socket Cap")]:
            try:
                code, drv = bolt(h, sz, ln)
                eff = cat[code]["price_100_excl"] + (0.5 if drv == "TX" else 0.0)
                cands.append((eff, cname, code, drv))
            except ValueError:
                pass
        if not cands:
            raise ValueError(f"Neither BTN nor CAP found for {sz}x{ln:g}")
        _, cname, code, drv = min(cands)
        return cname, code, drv

    def tx_note(code: str, extra: str = "") -> str:
        p = cat[code]
        parts = []
        if p["std"] == "ISO 14583":
            parts.append("[TX] ISO 14583 Pan Head (not domed ISO 7380-1)")
        elif p["std"] == "ISO 14581":
            parts.append("[TX] ISO 14581 Torx CSK")
        elif p["std"] == "ISO 14579":
            parts.append("[TX] ISO 14579 Torx Cap")
        if extra:
            parts.append(extra)
        return " · ".join(parts)

    # ------------------------------------------------------------
    # TIER 1: LEAN (Core M2–M4, cheapest head per length, zero overlap,
    # DIN 125 M2–M4 + DIN 9021 M3–M4 wide washers + DIN 934/985 nuts)
    # ------------------------------------------------------------
    lean_specs: list[tuple[str, str, float | None, str, int, str, str]] = []
    # Countersunk M3–M4 (skip pricey M2 CSK €9.52 in Lean)
    for sz, ln, q in [
        ("M3", 8, 200), ("M3", 10, 200), ("M3", 12, 200), ("M3", 16, 150), ("M3", 20, 100),
        ("M4", 6, 100), ("M4", 8, 150), ("M4", 10, 200), ("M4", 12, 150), ("M4", 16, 150),
    ]:
        code, drv = bolt("CSK", sz, ln)
        lean_specs.append(("Countersunk", sz, ln, code, q, drv, tx_note(code)))
    # Cheaper of BTN / CAP per (sz, ln) — ZERO overlap
    for sz, ln, q in [
        ("M2", 4, 100), ("M2", 6, 200), ("M2", 10, 100),
        ("M2.5", 5, 100), ("M2.5", 6, 100), ("M2.5", 8, 150), ("M2.5", 12, 100),
        ("M3", 5, 150), ("M3", 6, 200), ("M3", 8, 200), ("M3", 10, 200),
        ("M3", 12, 200), ("M3", 16, 200), ("M3", 20, 150), ("M3", 25, 100),
        ("M4", 8, 150), ("M4", 10, 200), ("M4", 12, 150), ("M4", 16, 150), ("M4", 20, 150),
    ]:
        cname, code, drv = best_bc(sz, ln)
        lean_specs.append((cname, sz, ln, code, q, drv, tx_note(code)))
    # Washers & Nuts (BB's biggest strengths!)
    lean_specs += [
        ("Flat Washer", "M2", None, "26102000", 200, "—", "2.2×5×0.3 mm ZP"),
        ("Flat Washer", "M2.5", None, "26102500M", 200, "—", "2.7×6×0.5 mm Steel"),
        ("Flat Washer", "M3", None, "15003000", 300, "—", "3.2×7×0.5 mm A2 (cheaper than ZP)"),
        ("Flat Washer", "M4", None, "15004000", 250, "—", "4.3×9×0.8 mm A2 (POLT24 OOS!)"),
        ("Wide Washer", "M3", None, "26503000", 200, "—", "3.2×9×0.8 mm DIN 9021 ZP — 3D prints"),
        ("Wide Washer", "M4", None, "26504000", 200, "—", "4.3×12×1.0 mm DIN 9021 ZP — slots/rails"),
        ("Hex Nut", "M2", None, "24102000", 200, "—", "Class 8 ZP"),
        ("Hex Nut", "M2.5", None, "24102500", 200, "—", "Class 8 ZP"),
        ("Hex Nut", "M3", None, "24103000", 250, "—", "Class 8 ZP"),
        ("Hex Nut", "M4", None, "243040001", 200, "—", "Class 10 ZP (strongest value)"),
        ("Nyloc Nut", "M3", None, "25003000", 200, "—", "Class 6/8 ZP (nylon softens if hot)"),
        ("Nyloc Nut", "M4", None, "25004000", 200, "—", "Class 6/8 ZP (cheaper than POLT24 A2!)"),
    ]

    # ------------------------------------------------------------
    # TIER 2: MIDDLE (Sweet spot! Full M2–M4 + M5 starter + 4 washer
    # families + thin/flange nuts; zero BTN+CAP waste!)
    # ------------------------------------------------------------
    mid_specs: list[tuple[str, str, float | None, str, int, str, str]] = []
    for sz, ln, q in [
        ("M2.5", 6, 50),  # TX CSK €4.80 exact stk 50!
        ("M3", 6, 150), ("M3", 8, 200), ("M3", 10, 200), ("M3", 12, 200),
        ("M3", 16, 150), ("M3", 20, 100), ("M3", 25, 100),
        ("M4", 6, 150), ("M4", 8, 200), ("M4", 10, 200), ("M4", 12, 150),
        ("M4", 16, 150), ("M4", 18, 100), ("M4", 25, 100),
        ("M5", 8, 100), ("M5", 10, 100), ("M5", 16, 100), ("M5", 20, 100),
    ]:
        code, drv = bolt("CSK", sz, ln)
        extra = "Exact stock (50 pcs)" if (sz == "M2.5" and ln == 6) else ""
        mid_specs.append(("Countersunk", sz, ln, code, q, drv, tx_note(code, extra)))
    # Cheaper of BTN / CAP per (sz, ln) — zero overlap!
    for sz, ln, q in [
        ("M2", 3, 100), ("M2", 4, 150), ("M2", 5, 150), ("M2", 6, 200), ("M2", 8, 150), ("M2", 10, 150), ("M2", 12, 100),
        ("M2.5", 4, 100), ("M2.5", 5, 150), ("M2.5", 6, 100), ("M2.5", 8, 150), ("M2.5", 10, 150), ("M2.5", 12, 150), ("M2.5", 14, 100),
        ("M3", 4, 100), ("M3", 5, 200), ("M3", 6, 200), ("M3", 8, 250), ("M3", 10, 250),
        ("M3", 12, 250), ("M3", 16, 200), ("M3", 18, 100), ("M3", 20, 200), ("M3", 25, 150), ("M3", 30, 100), ("M3", 35, 100),
        ("M4", 6, 150), ("M4", 8, 200), ("M4", 10, 200), ("M4", 12, 200), ("M4", 14, 100),
        ("M4", 16, 150), ("M4", 18, 100), ("M4", 20, 150), ("M4", 25, 100),
        ("M5", 10, 100), ("M5", 12, 100), ("M5", 16, 100), ("M5", 20, 100),
    ]:
        cname, code, drv = best_bc(sz, ln)
        mid_specs.append((cname, sz, ln, code, q, drv, tx_note(code)))
    mid_specs += [
        # Flat Washers
        ("Flat Washer", "M2", None, "26102000", 200, "—", "2.2×5×0.3 mm ZP"),
        ("Flat Washer", "M2.5", None, "26102500M", 200, "—", "2.7×6×0.5 mm Steel"),
        ("Flat Washer", "M3", None, "15003000", 300, "—", "3.2×7×0.5 mm A2"),
        ("Flat Washer", "M4", None, "15004000", 300, "—", "4.3×9×0.8 mm A2 (POLT24 OOS)"),
        ("Flat Washer", "M5", None, "26105000", 200, "—", "5.3×10×1.0 mm ZP"),
        ("Flat Washer", "M6", None, "26106000", 200, "—", "6.4×12×1.6 mm ZP"),
        # Wide / Fender Washers DIN 9021
        ("Wide Washer", "M3", None, "26503000", 250, "—", "3.2×9×0.8 mm ZP — 3D prints"),
        ("Wide Washer", "M4", None, "26504000", 250, "—", "4.3×12×1.0 mm ZP — slots/rails"),
        ("Wide Washer", "M5", None, "26505000", 200, "—", "5.3×15×1.2 mm ZP — panels"),
        ("Wide Washer", "M6", None, "26506000", 150, "—", "6.4×18×1.6 mm ZP — frames"),
        # Spring / Lock Washers DIN 127
        ("Spring Washer", "M3", None, "15103000", 250, "—", "A2 split lock (DIN 127 withdrawn)"),
        ("Spring Washer", "M4", None, "15104000", 200, "—", "A2 split lock"),
        ("Spring Washer", "M5", None, "26705000", 150, "—", "ZP split lock"),
        # Nylon / PCB-Safe Washers DIN 125 PA
        ("Nylon Washer", "M3", None, "73803000", 200, "—", "PA insulating — prevents PCB shorts"),
        ("Nylon Washer", "M4", None, "73804000", 150, "—", "PA insulating — controller mounts"),
        # Nuts (Hex + Nyloc + Thin Hex + Flange!)
        ("Hex Nut", "M2", None, "24102000", 250, "—", "Class 8 ZP"),
        ("Hex Nut", "M2.5", None, "24102500", 200, "—", "Class 8 ZP"),
        ("Hex Nut", "M3", None, "24103000", 300, "—", "Class 8 ZP"),
        ("Hex Nut", "M4", None, "243040001", 200, "—", "Class 10 ZP"),
        ("Hex Nut", "M5", None, "24105000", 200, "—", "Class 8 ZP"),
        ("Nyloc Nut", "M3", None, "25003000", 250, "—", "Class 6/8 ZP"),
        ("Nyloc Nut", "M4", None, "25004000", 200, "—", "Class 6/8 ZP (cheaper than POLT24 A2!)"),
        ("Nyloc Nut", "M5", None, "25005000", 200, "—", "Class 6/8 ZP (cheaper than POLT24 A2!)"),
        ("Nyloc Nut", "M6", None, "25006000", 100, "—", "Class 6/8 ZP (nearly half POLT24!)"),
        ("Thin Hex Nut", "M3", None, "24603001", 150, "—", "DIN 439 low-profile jam nut"),
        ("Thin Hex Nut", "M4", None, "24604001", 150, "—", "DIN 439 low-profile jam nut"),
        ("Flange Nut", "M4", None, "41704000", 150, "—", "DIN 6923 built-in washer face"),
        ("Flange Nut", "M5", None, "41705000", 100, "—", "DIN 6923 built-in washer face"),
    ]

    # ------------------------------------------------------------
    # TIER 3: COMPREHENSIVE (Broadest high-value M2–M5 + M6 nuts/washers,
    # all 4 washer types + A2 wide washers; 100/100 split ONLY where <= €1.05 apart!)
    # ------------------------------------------------------------
    comp_specs: list[tuple[str, str, float | None, str, int, str, str]] = []
    for sz, ln, q in [
        ("M2.5", 6, 50),
        ("M3", 5, 100), ("M3", 6, 150), ("M3", 8, 200), ("M3", 10, 200), ("M3", 12, 200),
        ("M3", 16, 150), ("M3", 18, 100), ("M3", 20, 100), ("M3", 25, 100), ("M3", 30, 100),
        ("M4", 6, 150), ("M4", 8, 200), ("M4", 10, 200), ("M4", 12, 200), ("M4", 16, 150),
        ("M4", 18, 100), ("M4", 20, 100), ("M4", 25, 100), ("M4", 30, 100),
        ("M5", 8, 100), ("M5", 10, 100), ("M5", 12, 100), ("M5", 14, 100),
        ("M5", 16, 100), ("M5", 18, 100), ("M5", 20, 100), ("M5", 30, 100),
    ]:
        code, drv = bolt("CSK", sz, ln)
        comp_specs.append(("Countersunk", sz, ln, code, q, drv, tx_note(code)))
    # Non-overlapping BTN/CAP selections
    for sz, ln, q in [
        ("M2", 3, 100), ("M2", 4, 150), ("M2", 5, 150), ("M2", 6, 200), ("M2", 8, 150),
        ("M2", 10, 150), ("M2", 12, 100), ("M2", 16, 100),
        ("M2.5", 4, 100), ("M2.5", 5, 150), ("M2.5", 6, 100), ("M2.5", 8, 150),
        ("M2.5", 10, 150), ("M2.5", 12, 150), ("M2.5", 14, 100), ("M2.5", 16, 100), ("M2.5", 20, 100),
        ("M3", 4, 100), ("M3", 5, 200), ("M3", 6, 200), ("M3", 10, 250),
        ("M3", 12, 250), ("M3", 14, 100), ("M3", 16, 200), ("M3", 18, 100),
        ("M3", 20, 200), ("M3", 25, 150), ("M3", 30, 100), ("M3", 35, 100),
        ("M4", 6, 150), ("M4", 8, 200), ("M4", 10, 200), ("M4", 12, 200), ("M4", 14, 100),
        ("M4", 16, 150), ("M4", 18, 100), ("M4", 20, 150), ("M4", 22, 100), ("M4", 25, 100), ("M4", 30, 100),
        ("M5", 6, 100), ("M5", 8, 100), ("M5", 10, 100), ("M5", 12, 100), ("M5", 14, 100),
        ("M5", 16, 100), ("M5", 18, 100), ("M5", 20, 100), ("M5", 25, 100), ("M5", 30, 100), ("M5", 35, 100),
    ]:
        cname, code, drv = best_bc(sz, ln)
        comp_specs.append((cname, sz, ln, code, q, drv, tx_note(code)))
    # Smart 100/100 split on M3x8 (only pair with close price: TX BTN €4.01 vs HEX CAP €2.70 is €1.31 apart -> skip!
    # Check M3x8 CAP €2.70 only; M3x6 CAP is 12.9 €7.09 vs BTN €5.36 -> €1.73 apart -> skip!
    # Keep M3x8 HEX CAP 200 — wait, add M3x8 CAP 200 cleanly since no BB pair is <= €1.05 apart!)
    c_m38, d_m38 = bolt("CAP", "M3", 8)
    comp_specs.append(("Socket Cap", "M3", 8, c_m38, 200, d_m38, "Deep stock (2,400 pcs); BTN is TX & pricier (€4.01)"))

    comp_specs += [
        # Flat Washers M2–M8 (ZP + A2 where helpful)
        ("Flat Washer", "M2", None, "26102000", 250, "—", "2.2×5×0.3 mm ZP"),
        ("Flat Washer", "M2.5", None, "26102500M", 250, "—", "2.7×6×0.5 mm Steel"),
        ("Flat Washer", "M3", None, "15003000", 400, "—", "3.2×7×0.5 mm A2"),
        ("Flat Washer", "M4", None, "15004000", 300, "—", "4.3×9×0.8 mm A2 (POLT24 OOS)"),
        ("Flat Washer", "M5", None, "26105000", 300, "—", "5.3×10×1.0 mm ZP"),
        ("Flat Washer", "M6", None, "26106000", 200, "—", "6.4×12×1.6 mm ZP"),
        ("Flat Washer", "M8", None, "26108000", 100, "—", "8.4×16×1.6 mm ZP"),
        # Wide / Fender Washers DIN 9021 (ZP M3–M8 + A2 M3–M5!)
        ("Wide Washer", "M3", None, "26503000", 300, "—", "3.2×9×0.8 mm ZP — 3D prints"),
        ("Wide Washer", "M3", None, "15203000", 200, "—", "3.2×9×0.8 mm A2 — stainless wide"),
        ("Wide Washer", "M4", None, "26504000", 250, "—", "4.3×12×1.0 mm ZP — slots/rails"),
        ("Wide Washer", "M4", None, "15204000", 200, "—", "4.3×12×1.0 mm A2 — stainless wide"),
        ("Wide Washer", "M5", None, "26505000", 200, "—", "5.3×15×1.2 mm ZP — panels"),
        ("Wide Washer", "M5", None, "15205000", 100, "—", "5.3×15×1.2 mm A2 — stainless wide"),
        ("Wide Washer", "M6", None, "26506000", 200, "—", "6.4×18×1.6 mm ZP — frames"),
        ("Wide Washer", "M8", None, "26508000", 100, "—", "8.4×24×2.0 mm ZP — heavy loads"),
        # Spring / Lock Washers DIN 127 M2–M6
        ("Spring Washer", "M2", None, "15102000", 200, "—", "A2 split lock (DIN 127 withdrawn)"),
        ("Spring Washer", "M2.5", None, "15102500", 200, "—", "A2 split lock"),
        ("Spring Washer", "M3", None, "15103000", 300, "—", "A2 split lock"),
        ("Spring Washer", "M4", None, "15104000", 250, "—", "A2 split lock"),
        ("Spring Washer", "M5", None, "26705000", 200, "—", "ZP split lock"),
        ("Spring Washer", "M6", None, "15106000", 100, "—", "A2 split lock"),
        # Nylon / PCB-Safe Washers DIN 125 PA
        ("Nylon Washer", "M2.5", None, "73802500", 100, "—", "PA insulating — Pi/PCBs"),
        ("Nylon Washer", "M3", None, "73803000", 200, "—", "PA insulating — prevents PCB shorts"),
        ("Nylon Washer", "M4", None, "73804000", 150, "—", "PA insulating — controller mounts"),
        ("Nylon Washer", "M5", None, "73805000", 100, "—", "PA insulating"),
        # Nuts (Hex + Nyloc + Thin Hex + Flange!)
        ("Hex Nut", "M2", None, "24102000", 250, "—", "Class 8 ZP"),
        ("Hex Nut", "M2.5", None, "24102500", 200, "—", "Class 8 ZP"),
        ("Hex Nut", "M3", None, "24103000", 300, "—", "Class 8 ZP"),
        ("Hex Nut", "M4", None, "243040001", 250, "—", "Class 10 ZP"),
        ("Hex Nut", "M5", None, "24105000", 200, "—", "Class 8 ZP"),
        ("Hex Nut", "M6", None, "24106000", 150, "—", "Class 8 ZP"),
        ("Nyloc Nut", "M2.5", None, "25002500", 100, "—", "Class 6/8 ZP (cheaper than POLT24 €9.04!)"),
        ("Nyloc Nut", "M3", None, "25003000", 300, "—", "Class 6/8 ZP"),
        ("Nyloc Nut", "M4", None, "25004000", 250, "—", "Class 6/8 ZP"),
        ("Nyloc Nut", "M5", None, "25005000", 200, "—", "Class 6/8 ZP"),
        ("Nyloc Nut", "M6", None, "25006000", 150, "—", "Class 6/8 ZP"),
        ("Thin Hex Nut", "M2", None, "14402000", 100, "—", "DIN 439 A2 thin jam nut"),
        ("Thin Hex Nut", "M3", None, "24603001", 200, "—", "DIN 439 ZP low-profile jam nut"),
        ("Thin Hex Nut", "M4", None, "24604001", 150, "—", "DIN 439 ZP low-profile jam nut"),
        ("Thin Hex Nut", "M5", None, "24605001", 150, "—", "DIN 439 ZP low-profile jam nut"),
        ("Thin Hex Nut", "M6", None, "24606001", 100, "—", "DIN 439 ZP low-profile jam nut"),
        ("Flange Nut", "M4", None, "41704000", 150, "—", "DIN 6923 ZP built-in washer face"),
        ("Flange Nut", "M5", None, "41705000", 150, "—", "DIN 6923 ZP built-in washer face"),
        ("Flange Nut", "M6", None, "41706001", 100, "—", "DIN 6923 ZP locking flange nut"),
    ]

    return (
        resolve_specs(cat, "L", lean_specs),
        resolve_specs(cat, "M", mid_specs),
        resolve_specs(cat, "C", comp_specs),
    )


def make_optional_extras(cat: dict[str, dict[str, Any]], used: set[str]) -> list[dict[str, Any]]:
    codes = [
        ("Flat Washer", "M6", "15006000", 100, "A2 stainless M6 flat washer (6.4×12×1.6)"),
        ("Flat Washer", "M8", "15008000", 100, "A2 stainless M8 flat washer (8.4×16×1.6)"),
        ("Wide Washer", "M6", "15206000", 100, "A2 stainless DIN 9021 M6 wide washer"),
        ("Spring Washer", "M8", "26708000", 100, "DIN 127 M8 ZP split lock washer"),
        ("Nylon Washer", "M2", "73802000", 100, "PA nylon insulating M2 washer (small PCBs)"),
        ("Nylon Washer", "M6", "73806000", 100, "PA nylon insulating M6 washer"),
        ("Nyloc Nut", "M8", "25008000", 100, "Heavy frame / wheel hub lock nut"),
        ("Hex Nut", "M8", "24108000", 100, "Class 8 ZP M8 hex nut"),
    ]
    out = []
    for cname, sz, code, qty, why in codes:
        if code in used:
            continue
        p = cat.get(code)
        if not p or p["grade"] == "4.8" or p["total_avail"] <= 0:
            continue
        out.append({
            "cat": cname, "std": p["std"], "sz": sz, "code": code,
            "grade": p["grade"], "qty": qty, "stock": p["stock"],
            "pack_size": p["pack_size"], "unit_100": p["price_100_excl"],
            "url": p["url"], "why": why,
        })
    return out


def write_tier_sheet(
    wb: openpyxl.Workbook,
    sheet_name: str,
    header_color: str,
    items: list[dict[str, Any]],
    p24_map: dict[tuple[str, str, float | None], float],
) -> int:
    ws = wb.create_sheet(sheet_name)
    setup_print(ws, landscape=True)

    headers = [
        "Item ID", "Category", "Standard", "Size", "Len\n(mm)", "BB SKU",
        "Grade", "Drive", "Order Qty\n(edit)", "Stock\n(20 Dec)", "Shortfall",
        "Stock Status", "Web €/100\n(excl.)", "Web Line\n(excl. €)",
        "PU=S\nBox", "PU=S\nLine (€)", "POLT24\n€/100", "Link", "Notes / TX / Backups",
    ]
    ws.append(headers)
    ws.row_dimensions[1].height = 30
    for c_i in range(1, len(headers) + 1):
        c = ws.cell(1, c_i)
        c.fill = PatternFill("solid", fgColor=header_color)
        c.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = CELL_BORDER

    for r_i, it in enumerate(items, start=2):
        ws.row_dimensions[r_i].height = 19.5
        row_bg = PatternFill("solid", fgColor=ZEBRA) if r_i % 2 == 1 else PatternFill("solid", fgColor="FFFFFF")
        p24_ref = p24_map.get((it["cat"], it["sz"], float(it["ln"]) if it["ln"] is not None else None))
        vals = [
            it["id"], it["cat"], it["std"], it["sz"],
            it["ln"] if it["ln"] is not None else "—",
            it["sku"], it["grade"], it["drive"], it["qty"], it["stock"],
            f"=MAX(0,I{r_i}-J{r_i})",
            f'=IF(J{r_i}>=I{r_i},"OK","LOW STOCK")',
            round(it["unit_100"], 2),
            f"=M{r_i}*(I{r_i}/100)",
            it["pack_size"],
            f"=CEILING(I{r_i},O{r_i})*(M{r_i}/100)",
            p24_ref if p24_ref is not None else "—",
            "Open",
            it["note"] + (f" [stk:{it['stock_src']}]" if it["stock_src"] == "Catalog" and it["stock"] < 500 else ""),
        ]
        for c_i, val in enumerate(vals, 1):
            cell = ws.cell(r_i, c_i, val)
            cell.border = CELL_BORDER
            cell.fill = row_bg
            cell.font = Font(name=FONT_FAMILY, size=9.5, color="1E293B")
            if c_i in (1, 3, 4, 5, 7, 8, 12, 18):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_i in (9, 10, 11, 13, 14, 15, 16, 17):
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=(c_i == 19))

        ws.cell(r_i, 1).font = Font(name=FONT_FAMILY, size=8.5, bold=True, color=header_color)
        ws.cell(r_i, 2).fill = CAT_TAG_FILL.get(it["cat"], row_bg)
        ws.cell(r_i, 2).font = Font(name=FONT_FAMILY, size=8.5, bold=True, color="1E293B")
        ws.cell(r_i, 5).number_format = "0" if it["ln"] is not None else "@"
        if it["drive"] == "TX":
            ws.cell(r_i, 8).fill = PatternFill("solid", fgColor=TX_BG)
            ws.cell(r_i, 8).font = Font(name=FONT_FAMILY, size=9, bold=True, color=TX_FG)
        ws.cell(r_i, 9).fill = PatternFill("solid", fgColor=INPUT_BG)
        ws.cell(r_i, 9).number_format = "#,##0"
        ws.cell(r_i, 10).number_format = "#,##0"
        ws.cell(r_i, 11).number_format = "#,##0"
        ws.cell(r_i, 13).number_format = "€#,##0.00"
        if it["over_ceil"]:
            ws.cell(r_i, 13).fill = PatternFill("solid", fgColor=FLAG_BG)
            ws.cell(r_i, 13).font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=FLAG_FG)
        ws.cell(r_i, 14).number_format = "€#,##0.00"
        ws.cell(r_i, 15).number_format = "#,##0"
        ws.cell(r_i, 16).number_format = "€#,##0.00"
        if p24_ref is not None:
            ws.cell(r_i, 17).number_format = "€#,##0.00"
            if it["unit_100"] < p24_ref:
                ws.cell(r_i, 17).font = Font(name=FONT_FAMILY, size=9, bold=True, color=OK_FG)
        else:
            ws.cell(r_i, 17).alignment = Alignment(horizontal="center", vertical="center")
        if it["stock"] >= it["qty"]:
            ws.cell(r_i, 12).fill = PatternFill("solid", fgColor=OK_BG)
            ws.cell(r_i, 12).font = Font(name=FONT_FAMILY, size=8.5, bold=True, color=OK_FG)
        else:
            ws.cell(r_i, 12).fill = PatternFill("solid", fgColor=WARN_BG)
            ws.cell(r_i, 12).font = Font(name=FONT_FAMILY, size=8.5, bold=True, color=WARN_FG)
        lc = ws.cell(r_i, 18)
        lc.hyperlink = it["url"]
        lc.font = Font(name=FONT_FAMILY, size=9, color="1D4ED8", underline="single")
        ws.cell(r_i, 19).font = Font(name=FONT_FAMILY, size=8.5, color="475569")

    last_row = 1 + len(items)
    tr = last_row + 1
    ws.row_dimensions[tr].height = 24
    ws.cell(tr, 1, "TOTAL")
    ws.cell(tr, 2, f'=COUNTA(A2:A{last_row})&" SKUs"')
    ws.cell(tr, 8, f'=COUNTIF(H2:H{last_row},"TX")&" TX"')
    ws.cell(tr, 9, f"=SUM(I2:I{last_row})").number_format = "#,##0"
    ws.cell(tr, 11, f"=SUM(K2:K{last_row})").number_format = "#,##0"
    ws.cell(tr, 12, f'=COUNTIF(L2:L{last_row},"LOW STOCK")&" low"')
    ws.cell(tr, 14, f"=SUM(N2:N{last_row})").number_format = "€#,##0.00"
    ws.cell(tr, 16, f"=SUM(P2:P{last_row})").number_format = "€#,##0.00"
    for c_i in range(1, len(headers) + 1):
        c = ws.cell(tr, c_i)
        c.fill = PatternFill("solid", fgColor=TOTAL_BG)
        c.border = TOTAL_BORDER
        c.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=DARK)
        if c_i in (9, 11, 14, 16):
            c.alignment = Alignment(horizontal="right", vertical="center")
        elif c_i in (8, 12):
            c.alignment = Alignment(horizontal="center", vertical="center")

    vr = tr + 1
    ws.row_dimensions[vr].height = 21
    ws.cell(vr, 13, "Incl. 24% VAT:").alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(vr, 13).font = Font(name=FONT_FAMILY, size=9, bold=True, color=HEADER_TEAL)
    c_nv = ws.cell(vr, 14, f"=N{tr}*(1+Summary!$C$22)")
    c_nv.number_format = "€#,##0.00"
    c_nv.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=DARK)
    c_nv.alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(vr, 15, "Box Δ:").alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(vr, 15).font = Font(name=FONT_FAMILY, size=8.5, bold=True, color=WARN_FG)
    c_bd = ws.cell(vr, 16, f"=P{tr}-N{tr}")
    c_bd.number_format = "+€#,##0.00"
    c_bd.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=WARN_FG)
    c_bd.alignment = Alignment(horizontal="right", vertical="center")
    for c_i in (13, 14, 15, 16):
        ws.cell(vr, c_i).fill = PatternFill("solid", fgColor=SUBHEADER)
        ws.cell(vr, c_i).border = CELL_BORDER

    widths = [7, 13.5, 10, 6.5, 6.5, 12, 6.5, 6, 10, 9.5, 8.5, 11, 10.5, 12, 7.5, 12, 9.5, 6.5, 48]
    for c_i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c_i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:S{last_row}"
    return last_row


def build() -> None:
    cache_date, cache_age = get_cache_timestamp()
    bb_cat = load_bb_catalog()
    p24_map = load_p24_quick_map()
    lean, middle, comp = build_tiers(bb_cat)
    used = {it["sku"] for it in (lean + middle + comp)}
    extras = make_optional_extras(bb_cat, used)

    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    setup_print(ws_sum, landscape=True)

    l_end = write_tier_sheet(wb, "Lean", HEADER_TEAL, lean, p24_map)
    m_end = write_tier_sheet(wb, "Middle", NAVY_ACCENT, middle, p24_map)
    c_end = write_tier_sheet(wb, "Comprehensive", DARK, comp, p24_map)

    # ============================================================
    # TAB 1: Summary
    # ============================================================
    for col, w in {"A": 2, "B": 25, "C": 16, "D": 16, "E": 17, "F": 15, "G": 15, "H": 18, "I": 2}.items():
        ws_sum.column_dimensions[col].width = w

    ws_sum.merge_cells("B2:H2")
    ws_sum["B2"] = "Baltic Bolt Robotics Fastener RFQ — 3 Tiers (Forelli 6, Tallinn)"
    ws_sum["B2"].font = Font(name=FONT_FAMILY, size=16, bold=True, color="FFFFFF")
    ws_sum["B2"].fill = PatternFill("solid", fgColor=DARK)
    ws_sum["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[2].height = 36

    ws_sum.merge_cells("B3:H3")
    stale_tag = "  [STALE >14d!]" if (cache_age is not None and cache_age > 14) else ""
    ws_sum["B3"] = (
        f"Lean vs. Middle vs. Comprehensive  ·  Includes M4 Cap/CSK + 4 washer types + thin/flange nuts  ·  "
        f"Cache: {cache_date}{stale_tag}"
    )
    ws_sum["B3"].font = Font(name=FONT_FAMILY, size=10, italic=True, color="E2E8F0")
    ws_sum["B3"].fill = PatternFill("solid", fgColor=HEADER_TEAL)
    ws_sum["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[3].height = 20
    ws_sum.row_dimensions[4].height = 10

    ws_sum.merge_cells("B5:H5")
    ws_sum["B5"] = "TIER COMPARISON (LIVE FORMULAS — EXCL. 24% VAT)"
    ws_sum["B5"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=DARK)
    ws_sum["B5"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B5"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[5].height = 21

    for i, (h, fc) in enumerate(zip(
        ["Metric", "Lean", "Middle", "Comprehensive", "Δ Mid vs Lean", "Δ Comp vs Mid", "Notes"],
        [SLATE_MID, HEADER_TEAL, NAVY_ACCENT, DARK, SLATE_MID, SLATE_MID, SLATE_MID],
    ), start=2):
        c = ws_sum.cell(6, i, h)
        c.fill = PatternFill("solid", fgColor=fc)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
        c.border = CELL_BORDER
    ws_sum.row_dimensions[6].height = 24

    metrics = [
        ("SKUs", f"=COUNTA(Lean!A2:A{l_end})", f"=COUNTA(Middle!A2:A{m_end})", f"=COUNTA(Comprehensive!A2:A{c_end})", "#,##0", "Distinct items"),
        ("Total Pieces", f"=SUM(Lean!I2:I{l_end})", f"=SUM(Middle!I2:I{m_end})", f"=SUM(Comprehensive!I2:I{c_end})", "#,##0", "Broken packs (online)"),
        ("Web Subtotal (excl. VAT)", f"=SUM(Lean!N2:N{l_end})", f"=SUM(Middle!N2:N{m_end})", f"=SUM(Comprehensive!N2:N{c_end})", "€#,##0.00", "Broken-pack baseline"),
        ("Total (incl. 24% VAT)", "=C9*(1+$C$22)", "=D9*(1+$C$22)", "=E9*(1+$C$22)", "€#,##0.00", "Estonia standard VAT"),
        ("Avg Price / Piece (excl.)", "=IF(C8>0,C9/C8,0)", "=IF(D8>0,D9/D8,0)", "=IF(E8>0,E9/E8,0)", "€0.000", "Blended unit cost"),
        ("PU=S Full-Box Total (excl.)", f"=SUM(Lean!P2:P{l_end})", f"=SUM(Middle!P2:P{m_end})", f"=SUM(Comprehensive!P2:P{c_end})", "€#,##0.00", "If B2B enforces full boxes"),
        ("PU=S Rounding Δ (€)", "=C12-C9", "=D12-D9", "=E12-E9", "+€#,##0.00", "Ask BB to allow broken packs"),
        ("TX (Torx) SKUs", f'=COUNTIF(Lean!H2:H{l_end},"TX")', f'=COUNTIF(Middle!H2:H{m_end},"TX")', f'=COUNTIF(Comprehensive!H2:H{c_end},"TX")', "#,##0", "Tagged [TX] in Notes"),
        ("Items > €0.05/pc (flagged)", f'=COUNTIF(Lean!M2:M{l_end},">{UNIT_COST_CEILING_M24*100:.2f}")', f'=COUNTIF(Middle!M2:M{m_end},">{UNIT_COST_CEILING_M24*100:.2f}")', f'=COUNTIF(Comprehensive!M2:M{c_end},">{UNIT_COST_CEILING_M24*100:.2f}")', "#,##0", "M2/M2.5/M5 & longer"),
    ]
    for idx, (lbl, fl, fm, fc, fmt, note) in enumerate(metrics):
        rr = 7 + idx
        ws_sum.row_dimensions[rr].height = 20
        ws_sum.cell(rr, 2, lbl).font = Font(name=FONT_FAMILY, size=9.5, bold=(idx in (2, 3, 5)), color="1E293B")
        for col_i, fval in [(3, fl), (4, fm), (5, fc)]:
            c = ws_sum.cell(rr, col_i, fval)
            c.number_format = fmt
            c.font = Font(name=FONT_FAMILY, size=10, bold=(idx in (2, 3)), color=DARK if idx in (2, 3) else "1E293B")
            c.alignment = Alignment(horizontal="right", vertical="center")
        for col_i, fval in [(6, f"=D{rr}-C{rr}"), (7, f"=E{rr}-D{rr}")]:
            c = ws_sum.cell(rr, col_i, fval)
            c.number_format = fmt
            c.font = Font(name=FONT_FAMILY, size=9, color="475569")
            c.alignment = Alignment(horizontal="right", vertical="center")
        ws_sum.cell(rr, 8, note).font = Font(name=FONT_FAMILY, size=8.5, italic=True, color="64748B")
        for col_i in range(2, 9):
            cell = ws_sum.cell(rr, col_i)
            cell.border = CELL_BORDER
            if idx == 2:
                cell.fill = PatternFill("solid", fgColor=OK_BG)
            elif idx == 6:
                cell.fill = PatternFill("solid", fgColor=WARN_BG)
            elif idx % 2 == 1:
                cell.fill = PatternFill("solid", fgColor=ZEBRA)

    # Bulk Discount Scenarios (rows 17-21) + VAT cell C22
    ws_sum.row_dimensions[16].height = 10
    ws_sum.merge_cells("B17:E17")
    ws_sum["B17"] = "BALTIC BOLT BULK DISCOUNT SCENARIOS (BROKEN PACK, EXCL. VAT)"
    ws_sum["B17"].font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=DARK)
    ws_sum["B17"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B17"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[17].height = 20
    for i, h in enumerate(["Discount %", "Lean (€)", "Middle (€)", "Comprehensive (€)"], start=2):
        c = ws_sum.cell(18, i, h)
        c.fill = PatternFill("solid", fgColor=HEADER_TEAL)
        c.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
        c.border = CELL_BORDER
    ws_sum.row_dimensions[18].height = 20
    for idx, pct in enumerate([0.10, 0.15, 0.20]):
        rr = 19 + idx
        c_p = ws_sum.cell(rr, 2, pct)
        c_p.number_format = '0%" off"'
        c_p.font = Font(name=FONT_FAMILY, size=9.5, bold=(pct == 0.15), color="1E293B")
        c_p.border = CELL_BORDER
        if pct == 0.15:
            c_p.fill = PatternFill("solid", fgColor=OK_BG)
        for col_i, src in [(3, "C"), (4, "D"), (5, "E")]:
            c = ws_sum.cell(rr, col_i, f"={src}$9*(1-$B{rr})")
            c.number_format = "€#,##0.00"
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.border = CELL_BORDER
            if pct == 0.15:
                c.fill = PatternFill("solid", fgColor=OK_BG)
        ws_sum.row_dimensions[rr].height = 19

    # VAT cell C22 (referenced by every sheet!)
    ws_sum.cell(22, 2, "Estonia VAT Rate").font = Font(name=FONT_FAMILY, size=9.5, bold=True, color="1E293B")
    ws_sum.cell(22, 2).border = CELL_BORDER
    ws_sum.cell(22, 3, VAT_RATE).number_format = "0%"
    ws_sum.cell(22, 3).fill = PatternFill("solid", fgColor=INPUT_BG)
    ws_sum.cell(22, 3).alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.cell(22, 3).border = CELL_BORDER
    ws_sum.cell(22, 4, "Editable").font = Font(name=FONT_FAMILY, size=9, italic=True, color="64748B")
    ws_sum.cell(22, 4).border = CELL_BORDER
    ws_sum.row_dimensions[22].height = 20

    # Supplier info card (G17:H21)
    ws_sum.merge_cells("G17:H17")
    ws_sum["G17"] = "SUPPLIER DETAILS"
    ws_sum["G17"].font = Font(name=FONT_FAMILY, size=9.5, bold=True, color="FFFFFF")
    ws_sum["G17"].fill = PatternFill("solid", fgColor=NAVY_ACCENT)
    ws_sum["G17"].alignment = Alignment(horizontal="center", vertical="center")
    for rr, (lbl, val) in enumerate([
        ("Email", "balticbolt@balticbolt.ee"),
        ("Phone", "+372 650 8960 / 650 8967"),
        ("Address", "Forelli 6, 10621 Tallinn"),
        ("vs POLT24", "Better washers/nuts/M4 Cap"),
    ], start=18):
        ws_sum[f"G{rr}"] = lbl
        ws_sum[f"G{rr}"].font = Font(name=FONT_FAMILY, size=9, bold=True, color="1E293B")
        ws_sum[f"G{rr}"].border = CELL_BORDER
        ws_sum[f"H{rr}"] = val
        ws_sum[f"H{rr}"].font = Font(name=FONT_FAMILY, size=8.5, color="1E293B")
        ws_sum[f"H{rr}"].border = CELL_BORDER

    # Category Breakdown (rows 24-37)
    ws_sum.row_dimensions[23].height = 10
    ws_sum.merge_cells("B24:H24")
    ws_sum["B24"] = "CATEGORY BREAKDOWN BY TIER (EXCL. VAT €)"
    ws_sum["B24"].font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=DARK)
    ws_sum["B24"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B24"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[24].height = 20
    for i, h in enumerate(["Category", "Lean SKUs", "Lean €", "Middle SKUs", "Middle €", "Comp SKUs", "Comp €"], start=2):
        c = ws_sum.cell(25, i, h)
        c.fill = PatternFill("solid", fgColor=HEADER_TEAL)
        c.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
        c.border = CELL_BORDER
    ws_sum.row_dimensions[25].height = 21

    for offset, cname in enumerate(CAT_LIST):
        rr = 26 + offset
        ws_sum.cell(rr, 2, cname).font = Font(name=FONT_FAMILY, size=9.5, color="1E293B")
        for col_i, fval, fmt in [
            (3, f"=COUNTIF(Lean!$B$2:$B${l_end},$B{rr})", "#,##0"),
            (4, f"=SUMIF(Lean!$B$2:$B${l_end},$B{rr},Lean!$N$2:$N${l_end})", "€#,##0.00"),
            (5, f"=COUNTIF(Middle!$B$2:$B${m_end},$B{rr})", "#,##0"),
            (6, f"=SUMIF(Middle!$B$2:$B${m_end},$B{rr},Middle!$N$2:$N${m_end})", "€#,##0.00"),
            (7, f"=COUNTIF(Comprehensive!$B$2:$B${c_end},$B{rr})", "#,##0"),
            (8, f"=SUMIF(Comprehensive!$B$2:$B${c_end},$B{rr},Comprehensive!$N$2:$N${c_end})", "€#,##0.00"),
        ]:
            c = ws_sum.cell(rr, col_i, fval)
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right", vertical="center")
        for col_i in range(2, 9):
            cell = ws_sum.cell(rr, col_i)
            cell.border = CELL_BORDER
            if offset % 2 == 1:
                cell.fill = PatternFill("solid", fgColor=ZEBRA)
        ws_sum.row_dimensions[rr].height = 18.5

    tr = 26 + len(CAT_LIST)
    ws_sum.cell(tr, 2, "TOTAL").font = Font(name=FONT_FAMILY, size=10, bold=True, color=DARK)
    for col_i, fmt in [(3, "#,##0"), (4, "€#,##0.00"), (5, "#,##0"), (6, "€#,##0.00"), (7, "#,##0"), (8, "€#,##0.00")]:
        cl = get_column_letter(col_i)
        c = ws_sum.cell(tr, col_i, f"=SUM({cl}26:{cl}{tr-1})")
        c.number_format = fmt
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=DARK)
        c.alignment = Alignment(horizontal="right", vertical="center")
    for col_i in range(2, 9):
        ws_sum.cell(tr, col_i).fill = PatternFill("solid", fgColor=TOTAL_BG)
        ws_sum.cell(tr, col_i).border = TOTAL_BORDER
    ws_sum.row_dimensions[tr].height = 22

    ws_sum.row_dimensions[tr + 1].height = 10
    ws_sum.merge_cells(f"B{tr+2}:H{tr+2}")
    ws_sum[f"B{tr+2}"] = (
        "Notes: (1) No heat-set inserts, no 4.8 mild steel. A4 stainless competes directly on price (non-A4 preferred on ties). "
        "(2) ZERO Button/Pan + Socket Cap overlap on any tier (every length gets the cheapest head, HEX preferred on ties). "
        "(3) Column Q ('POLT24 €/100') shows POLT24's cheaper in-stock benchmark — green = Baltic Bolt is cheaper! "
        "(4) PU=S full-box totals (rows 12–13) flag B2B box-rounding exposure; online allows broken packs."
    )
    ws_sum[f"B{tr+2}"].font = Font(name=FONT_FAMILY, size=8.5, italic=True, color="475569")
    ws_sum[f"B{tr+2}"].fill = PatternFill("solid", fgColor=WARN_BG)
    ws_sum[f"B{tr+2}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws_sum[f"B{tr+2}"].border = CELL_BORDER
    ws_sum.row_dimensions[tr + 2].height = 42

    # ============================================================
    # TAB 5: Optional Extras
    # ============================================================
    ws_ext = wb.create_sheet("Optional Extras")
    setup_print(ws_ext, landscape=True)
    ext_headers = ["Category", "Standard", "Size", "BB SKU", "Grade", "Suggested Qty", "Stock", "PU=S Box", "Web €/100 (excl.)", "Est. Line (€)", "Link", "Why Consider"]
    ws_ext.append(ext_headers)
    ws_ext.row_dimensions[1].height = 26
    for c_i in range(1, len(ext_headers) + 1):
        c = ws_ext.cell(1, c_i)
        c.fill = PatternFill("solid", fgColor=SLATE_MID)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = CELL_BORDER
    for r_i, it in enumerate(extras, start=2):
        ws_ext.row_dimensions[r_i].height = 20
        bg = PatternFill("solid", fgColor=ZEBRA) if r_i % 2 == 1 else PatternFill("solid", fgColor="FFFFFF")
        for c_i, val in enumerate([
            it["cat"], it["std"], it["sz"], it["code"], it["grade"],
            it["qty"], it["stock"], it["pack_size"], round(it["unit_100"], 2),
            f"=I{r_i}*(F{r_i}/100)", "Open", it["why"],
        ], 1):
            cell = ws_ext.cell(r_i, c_i, val)
            cell.border = CELL_BORDER
            cell.fill = bg
            cell.font = Font(name=FONT_FAMILY, size=10, color="1E293B")
            if c_i in (2, 3, 4, 5, 11):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_i in (6, 7, 8, 9, 10):
                cell.alignment = Alignment(horizontal="right", vertical="center")
        ws_ext.cell(r_i, 6).fill = PatternFill("solid", fgColor=INPUT_BG)
        ws_ext.cell(r_i, 6).number_format = "#,##0"
        ws_ext.cell(r_i, 7).number_format = "#,##0"
        ws_ext.cell(r_i, 8).number_format = "#,##0"
        ws_ext.cell(r_i, 9).number_format = "€#,##0.00"
        ws_ext.cell(r_i, 10).number_format = "€#,##0.00"
        lc = ws_ext.cell(r_i, 11)
        lc.hyperlink = it["url"]
        lc.font = Font(name=FONT_FAMILY, size=9, color="1D4ED8", underline="single")
    etr = len(extras) + 2
    ws_ext.row_dimensions[etr].height = 22
    ws_ext.cell(etr, 1, "TOTAL").font = Font(name=FONT_FAMILY, size=10, bold=True, color=DARK)
    ws_ext.cell(etr, 6, f"=SUM(F2:F{etr-1})").number_format = "#,##0"
    ws_ext.cell(etr, 10, f"=SUM(J2:J{etr-1})").number_format = "€#,##0.00"
    for c_i in range(1, len(ext_headers) + 1):
        c = ws_ext.cell(etr, c_i)
        c.fill = PatternFill("solid", fgColor=TOTAL_BG)
        c.border = TOTAL_BORDER
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=DARK)
        if c_i in (6, 10):
            c.alignment = Alignment(horizontal="right", vertical="center")
    for c_i, w in enumerate([14, 10, 6, 11, 7, 13, 10, 9, 14, 12, 7, 46], 1):
        ws_ext.column_dimensions[get_column_letter(c_i)].width = w
    ws_ext.freeze_panes = "A2"

    # ============================================================
    # TAB 6: Email Draft (EN & EE for balticbolt@balticbolt.ee)
    # ============================================================
    ws_em = wb.create_sheet("Email Draft")
    setup_print(ws_em, landscape=False)
    ws_em.column_dimensions["A"].width = 2
    ws_em.column_dimensions["B"].width = 16
    ws_em.column_dimensions["C"].width = 88
    ws_em.column_dimensions["D"].width = 2

    ws_em.merge_cells("B2:C2")
    ws_em["B2"] = "Baltic Bolt Bulk Discount Email Drafts (English & Estonian)"
    ws_em["B2"].font = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
    ws_em["B2"].fill = PatternFill("solid", fgColor=DARK)
    ws_em["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_em.row_dimensions[2].height = 32

    ws_em["B4"] = "To:"
    ws_em["C4"] = "balticbolt@balticbolt.ee"
    ws_em["B5"] = "Note:"
    ws_em["C5"] = "Replace [Middle] with whichever tier tab you decide to order (Lean / Middle / Comprehensive) and delete unused tier tabs before sending."
    for rr in (4, 5):
        ws_em[f"B{rr}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=DARK)
        ws_em[f"B{rr}"].fill = PatternFill("solid", fgColor=SUBHEADER)
        ws_em[f"B{rr}"].border = CELL_BORDER
        ws_em[f"C{rr}"].font = Font(name=FONT_FAMILY, size=10, color="1E293B")
        ws_em[f"C{rr}"].border = CELL_BORDER
        ws_em.row_dimensions[rr].height = 22

    en_subject = f"Bulk Quote Request: Robotics Workshop Fasteners — [Middle] ({len(middle)} SKUs / {sum(i['qty'] for i in middle):,} pcs)"
    en_body = (
        "Hello Baltic Bolt Tallinn team,\n\n"
        f"We are stocking a robotics workshop and would like to request a quote for the "
        f"[Middle: {len(middle)} SKUs / {sum(i['qty'] for i in middle):,} pcs] listed in the attached spreadsheet "
        "(BalticBolt_Robotics_RFQ_Tiers.xlsx, tab '[Middle]').\n\n"
        "A few quick questions:\n"
        "1. Broken packs vs. full PU=S boxes: Please confirm whether you can supply the exact requested quantities "
        "(column I) at your bulk rate, or note which lines require full PU=S boxes.\n"
        "2. Discounted pricing: Please share your best prices (€/100 pcs excl. VAT) and any bundle discount for picking up everything at Forelli 6.\n"
        "3. Equivalents: Where A2/8.8/10.9 or hex/Torx substitutes are cheaper or in deeper stock in Tallinn, feel free to propose them.\n"
        "4. VAT invoice & pickup ETA: Please confirm when the order could be ready for pickup.\n\n"
        "Thank you in advance!\n"
        "[Your Name]\n"
        "[Phone / Workshop or Company Name]"
    )
    ee_subject = f"Hinnapäring: Robootikatöökoja kinnitusvahendid — [Middle] ({len(middle)} rida / {sum(i['qty'] for i in middle):,} tk)"
    ee_body = (
        "Tere, Baltic Bolt Tallinna meeskond!\n\n"
        f"Varustame robootikatöökoda ning soovime küsida hinnapakkumist lisatud tabelis "
        f"(BalticBolt_Robotics_RFQ_Tiers.xlsx, leht '[Middle]') toodud [{len(middle)} tootele / kokku {sum(i['qty'] for i in middle):,} tk].\n\n"
        "Lisaküsimused:\n"
        "1. Lahtine kogus vs. täiskastid (PU=S): Palun kinnitage, kas saate tarnida täpselt soovitud kogused (veerg I) "
        "või millised read nõuavad täiskasti kogust.\n"
        "2. Soodushinnad: Palume märkida parimad hinnad (€/100 tk KM-ta) ja komplekttellimuse soodustus Forelli 6 järeletulemisel.\n"
        "3. Asendused: Kui A2/8.8/10.9 või sisekuuskant/Torx alternatiiv on soodsam või Tallinna laos kohe olemas, võib seda julgelt pakkuda.\n"
        "4. Arve ja tarneaeg: Palume kinnitada KM-ga arve ja millal tellimus võiks olla valmis järeletulemiseks.\n\n"
        "Ette tänades,\n"
        "[Teie nimi]\n"
        "[Telefon / Töökoda või ettevõte]"
    )

    for start_r, header, subj, body, body_h in [
        (7, "ENGLISH DRAFT", en_subject, en_body, 220),
        (11, "ESTONIAN DRAFT (EESTI KEELES)", ee_subject, ee_body, 210),
    ]:
        ws_em.merge_cells(f"B{start_r}:C{start_r}")
        ws_em[f"B{start_r}"] = header
        ws_em[f"B{start_r}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=DARK)
        ws_em[f"B{start_r}"].fill = PatternFill("solid", fgColor=SUBHEADER)
        ws_em[f"B{start_r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_em.row_dimensions[start_r].height = 22

        ws_em[f"B{start_r+1}"] = "Subject"
        ws_em[f"B{start_r+1}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color="1E293B")
        ws_em[f"B{start_r+1}"].fill = PatternFill("solid", fgColor=ZEBRA)
        ws_em[f"B{start_r+1}"].border = CELL_BORDER
        ws_em[f"C{start_r+1}"] = subj
        ws_em[f"C{start_r+1}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color="1E293B")
        ws_em[f"C{start_r+1}"].border = CELL_BORDER
        ws_em.row_dimensions[start_r+1].height = 22

        ws_em[f"B{start_r+2}"] = "Body"
        ws_em[f"B{start_r+2}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color="1E293B")
        ws_em[f"B{start_r+2}"].fill = PatternFill("solid", fgColor=ZEBRA)
        ws_em[f"B{start_r+2}"].alignment = Alignment(horizontal="left", vertical="top")
        ws_em[f"B{start_r+2}"].border = CELL_BORDER
        ws_em[f"C{start_r+2}"] = body
        ws_em[f"C{start_r+2}"].font = Font(name=FONT_FAMILY, size=10, color="1E293B")
        ws_em[f"C{start_r+2}"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws_em[f"C{start_r+2}"].border = CELL_BORDER
        ws_em.row_dimensions[start_r+2].height = body_h

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)

    print(f"[CACHE] Captured {cache_date} (age={cache_age}d)")
    for name, items in [("Lean", lean), ("Middle", middle), ("Comprehensive", comp)]:
        tot = sum(Decimal(str(it["unit_100"])) * Decimal(it["qty"]) / Decimal(100) for it in items)
        btot = sum(Decimal(str(it["unit_100"])) * Decimal(it["rounded_qty"]) / Decimal(100) for it in items)
        pcs = sum(it["qty"] for it in items)
        tx = sum(1 for it in items if it["drive"] == "TX")
        low = sum(1 for it in items if it["stock"] < it["qty"])
        flg = sum(1 for it in items if it["over_ceil"])
        print(
            f"  {name:14s}: {len(items):>3} SKUs | {pcs:>6,} pcs | "
            f"€{tot:>6.2f} excl. / €{(tot*Decimal('1.24')).quantize(Decimal('0.01')):>6.2f} incl. | "
            f"PU=S €{btot:>7.2f} (+€{btot-tot:.2f}) | avg €{tot/pcs:.4f}/pc | TX={tx} | low={low} | >€0.05={flg}"
        )
    print(f"  Optional Extras: {len(extras)} SKUs")
    print(f"Saved {OUT_XLSX}")


if __name__ == "__main__":
    build()
