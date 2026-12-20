"""Build output/POLT24_Robotics_RFQ_Comprehensive.xlsx — an expanded,
high-value robotics workshop RFQ workbook from cached POLT24 data
(+ a clearly separated Baltic Bolt 'Tallinn Washer Add-On' tab for
washer types/diameters POLT24 does not stock or has out of stock).

Reads strictly from:
  - ./cache/parsed_matches.json
  - ./cache/polt24_product_details.json
  - ./cache/polt24_extra_categories.json
  - ./cache/bb_catalog_items.json
  - ./cache/manifest.jsonl

Never modifies source workbooks or POLT24_Robotics_RFQ.xlsx.
"""

from __future__ import annotations

import json
import re
from collections import defaultdict
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

ROOT = Path(__file__).resolve().parent.parent
CACHE_DIR = ROOT / "cache"
OUTPUT_DIR = ROOT / "output"
OUT_XLSX = OUTPUT_DIR / "POLT24_Robotics_RFQ_Comprehensive.xlsx"

PM_JSON = CACHE_DIR / "parsed_matches.json"
P24_DETAILS_JSON = CACHE_DIR / "polt24_product_details.json"
P24_EXTRA_JSON = CACHE_DIR / "polt24_extra_categories.json"
BB_CATALOG_JSON = CACHE_DIR / "bb_catalog_items.json"
MANIFEST_JSONL = CACHE_DIR / "manifest.jsonl"

# Centralized Estonia VAT rate (2026)
VAT_RATE = 0.24
UNIT_COST_CEILING_M24 = 0.05  # default €/pc excl. VAT for M2–M4 (flagged above, not dropped)

# Palette (slate-navy)
NAVY = "1F3A5F"
HEADER_BLUE = "2C5282"
TEAL_HEADER = "0F766E"
SUBHEADER = "EBF1F8"
ZEBRA = "F7FAFC"
TOTAL_BG = "E2E8F0"
INPUT_BG = "E8F0FE"
OK_BG = "E6F4EA"
OK_FG = "137333"
WARN_BG = "FFF4E5"
WARN_FG = "B06000"
FLAG_BG = "FEF3C7"
FLAG_FG = "92400E"
CARD_BG = "F8FAFC"
BORDER_COLOR = "CBD5E1"

thin_side = Side(style="thin", color=BORDER_COLOR)
med_navy = Side(style="medium", color=NAVY)
CELL_BORDER = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
TOTAL_BORDER = Border(top=Side(style="thin", color=NAVY), bottom=med_navy, left=thin_side, right=thin_side)
FONT_FAMILY = "Calibri"

SZ_ORD = {"M2": 0, "M2.5": 1, "M3": 2, "M4": 3, "M5": 4, "M6": 5, "M8": 6}
CAT_ORD = {
    "Countersunk": 0,
    "Button Head": 1,
    "Socket Cap": 2,
    "Flat Washer": 3,
    "Hex Nut": 4,
    "Nyloc Nut": 5,
    "Square Nut": 6,
    "Heat-Set Insert": 7,
}
CAT_TAG_FILL = {
    "Countersunk": PatternFill("solid", fgColor="E0F2FE"),
    "Button Head": PatternFill("solid", fgColor="EDE9FE"),
    "Socket Cap": PatternFill("solid", fgColor="DBEAFE"),
    "Flat Washer": PatternFill("solid", fgColor="ECFDF5"),
    "Hex Nut": PatternFill("solid", fgColor="ECFDF5"),
    "Nyloc Nut": PatternFill("solid", fgColor="ECFDF5"),
    "Square Nut": PatternFill("solid", fgColor="FEF9C3"),
    "Heat-Set Insert": PatternFill("solid", fgColor="FFE4E6"),
}

# Washer nominal hole → inner/outer dimensions (DIN standard reference)
DIN_WASHER_DIMS = {
    ("DIN 125", "M2"): "2.2×5×0.3",
    ("DIN 125", "M2.5"): "2.7×6×0.5",
    ("DIN 125", "M3"): "3.2×7×0.5",
    ("DIN 125", "M4"): "4.3×9×0.8",
    ("DIN 125", "M5"): "5.3×10×1.0",
    ("DIN 125", "M6"): "6.4×12×1.6",
    ("DIN 125", "M8"): "8.4×16×1.6",
    ("DIN 9021", "M3"): "3.2×9×0.8 (wide)",
    ("DIN 9021", "M4"): "4.3×12×1.0 (wide)",
    ("DIN 9021", "M5"): "5.3×15×1.2 (wide)",
    ("DIN 9021", "M6"): "6.4×18×1.6 (wide)",
    ("DIN 9021", "M8"): "8.4×24×2.0 (wide)",
    ("ISO 7093", "M8"): "8.4×24×2.0 (wide)",
    ("DIN 127", "M2"): "split spring",
    ("DIN 127", "M2.5"): "split spring",
    ("DIN 127", "M3"): "split spring",
    ("DIN 127", "M4"): "split spring",
    ("DIN 127", "M5"): "split spring",
    ("DIN 127", "M6"): "split spring",
    ("DIN 127", "M8"): "split spring",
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


def parse_gross_100(text: str | None) -> float | None:
    if not text:
        return None
    m = re.search(r"€\s*([0-9]+(?:[.,][0-9]+)?)\s*per\s*100", text, re.I)
    if m:
        return float(m.group(1).replace(",", "."))
    return None


def safe_int(v: Any) -> int:
    try:
        return int(float(v)) if v not in (None, "") else 0
    except (ValueError, TypeError):
        return 0


def infer_grade_from_sku(sku: str) -> str:
    s = sku.upper()
    for g in ("A2", "A4", "12.9", "10.9", "8.8"):
        if g in s:
            return g
    if "ZN" in s:
        return "ZN"
    if "THR-INS" in s:
        return "Brass"
    return ""


def load_p24_catalog() -> dict[str, dict[str, Any]]:
    by_sku: dict[str, dict[str, Any]] = {}
    for p in json.loads(P24_DETAILS_JSON.read_text(encoding="utf-8")):
        sku = (p.get("sku") or "").strip()
        if not sku:
            continue
        gross = parse_gross_100(p.get("unitPriceText"))
        excl = round(gross / (1.0 + VAT_RATE), 2) if gross is not None else None
        by_sku[sku] = {
            "sku": sku,
            "title": p.get("title") or "",
            "url": p.get("url") or "",
            "stock": safe_int(p.get("stockQty")),
            "price_100_gross": gross,
            "price_100_excl": excl,
            "grade": infer_grade_from_sku(sku),
            "tax_basis": "per 100 pcs incl. 24% VAT / 1.24",
        }
    if P24_EXTRA_JSON.exists():
        for p in json.loads(P24_EXTRA_JSON.read_text(encoding="utf-8")):
            sku = (p.get("sku") or "").strip()
            if not sku:
                continue
            gross = parse_gross_100(p.get("unitPriceText"))
            excl = round(gross / (1.0 + VAT_RATE), 2) if gross is not None else None
            by_sku[sku] = {
                "sku": sku,
                "title": p.get("title") or "",
                "url": p.get("url") or "",
                "stock": safe_int(p.get("stockQty")),
                "price_100_gross": gross,
                "price_100_excl": excl,
                "grade": infer_grade_from_sku(sku),
                "tax_basis": "per 100 pcs incl. 24% VAT / 1.24",
            }
    return by_sku


def make_order_items(cat: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
    """Curated comprehensive, good-value POLT24 robotics workshop bundle.
    Every price, stock count, and URL is pulled strictly from ./cache/.
    """
    # (item_id, category, std, size, length_or_None, sku, qty, drive, backup_note)
    specs = [
        # --- Countersunk ISO 10642 (M2–M3; M4 not stocked at POLT24) ---
        ("C-01", "Countersunk", "ISO 10642", "M2", 6, "10642-M2X6-10.9", 200, "HEX", "Only M2 CSK in stock; strong 10.9 alloy (note: black oxide)"),
        ("C-02", "Countersunk", "ISO 10642", "M3", 5, "10642-M3X5-A2", 100, "HEX", ""),
        ("C-03", "Countersunk", "ISO 10642", "M3", 6, "10642-M3X6-A2", 200, "HEX", ""),
        ("C-04", "Countersunk", "ISO 10642", "M3", 8, "10642-M3X8-A2", 250, "HEX", "Low stock; alt in stock: 10642-M3X8-10.9 (400 pcs)"),
        ("C-05", "Countersunk", "ISO 10642", "M3", 10, "10642-M3X10-A2", 250, "HEX", ""),
        ("C-06", "Countersunk", "ISO 10642", "M3", 12, "10642-M3X12-A2", 250, "HEX", ""),
        ("C-07", "Countersunk", "ISO 10642", "M3", 16, "10642-M3X16-A2", 250, "HEX", ""),
        ("C-08", "Countersunk", "ISO 10642", "M3", 20, "10642-M3X20-A2", 200, "HEX", ""),
        ("C-09", "Countersunk", "ISO 10642", "M3", 25, "10642-M3X25-A2", 100, "HEX", "Low stock (99); alt in stock: 10642-M3X25-10.9 (500 pcs)"),
        ("C-10", "Countersunk", "ISO 10642", "M3", 30, "10642-M3X30-A2", 100, "HEX", "Alt in stock: 10642-M3X30-10.9 (500 pcs)"),

        # --- Button Head ISO 7380-1 (M3–M5; covers all M4 lengths since M4 Cap is unstocked) ---
        ("B-01", "Button Head", "ISO 7380-1", "M3", 6, "ISO7380-1-M3X6-A2", 200, "HEX", ""),
        ("B-02", "Button Head", "ISO 7380-1", "M3", 8, "ISO7380-1-M3X8-A2", 250, "HEX", ""),
        ("B-03", "Button Head", "ISO 7380-1", "M3", 10, "ISO7380-1-M3X10-A2", 250, "HEX", "Very low stock (2); covered by 912-M3X10-A2 or 7380-1 M3x10 10.9"),
        ("B-04", "Button Head", "ISO 7380-1", "M3", 12, "ISO7380-1-M3X12-A2", 250, "HEX", "Low stock (75); covered by 912-M3X12-A2 (794 pcs)"),
        ("B-05", "Button Head", "ISO 7380-1", "M3", 16, "ISO7380-1-M3X16-A2", 200, "HEX", "Low stock (63); alt: 7380-1-M3X16-10.9 (882 pcs) or 912-M3X16-A2"),
        ("B-06", "Button Head", "ISO 7380-1", "M3", 20, "ISO7380-1-M3X20-A2", 200, "HEX", ""),
        ("B-07", "Button Head", "ISO 7380-1", "M4", 6, "ISO7380-1-M4X6-A2", 150, "HEX", "New vs lean bundle — handy for thin brackets"),
        ("B-08", "Button Head", "ISO 7380-1", "M4", 8, "ISO7380-1-M4X8-A2", 200, "HEX", ""),
        ("B-09", "Button Head", "ISO 7380-1", "M4", 10, "ISO7380-1-M4X10-10.9", 200, "HEX", "Note: 10.9 black oxide (rusts in damp areas)"),
        ("B-10", "Button Head", "ISO 7380-1", "M4", 12, "ISO7380-1-M4X12-A2", 200, "HEX", "Low stock (64); alt in stock: ISO7380-1-M4X12-10.9 (390 pcs)"),
        ("B-11", "Button Head", "ISO 7380-1", "M4", 16, "ISO7380-1-M4X16-10.9", 200, "HEX", "Alt A2: ISO7380-1-M4X16-A2 (300 pcs)"),
        ("B-12", "Button Head", "ISO 7380-1", "M4", 20, "ISO7380-1-M4X20-10.9", 200, "HEX", "Alt A2: ISO7380-1-M4X20-A2 (100 pcs)"),
        ("B-13", "Button Head", "ISO 7380-1", "M4", 25, "ISO7380-1-M4X25-10.9", 100, "HEX", "New long M4; >€0.05/pc ceiling (flagged). Alt A2: 100 pcs"),
        ("B-14", "Button Head", "ISO 7380-1", "M5", 10, "ISO7380-1-M5X10-A2", 100, "HEX", "New M5 extrusion/panel starter"),
        ("B-15", "Button Head", "ISO 7380-1", "M5", 12, "ISO7380-1-M5X12-10.9", 100, "HEX", "New M5 extrusion/panel starter (10.9)"),
        ("B-16", "Button Head", "ISO 7380-1", "M5", 16, "ISO7380-1-M5X16-A2", 100, "HEX", "New M5 (>€0.05/pc — normal for M5)"),
        ("B-17", "Button Head", "ISO 7380-1", "M5", 20, "ISO7380-1-M5X20-10.9", 100, "HEX", "New M5 (>€0.05/pc — normal for M5)"),

        # --- Socket Cap DIN 912 (M2, M2.5, M3 full range + M5 structural starter) ---
        ("S-01", "Socket Cap", "DIN 912", "M2", 4, "912-M2X4-A2", 100, "HEX", "New short M2; >€0.05/pc & low stock (90). Ask restock ETA"),
        ("S-02", "Socket Cap", "DIN 912", "M2", 5, "912-M2X5-A2", 150, "HEX", ""),
        ("S-03", "Socket Cap", "DIN 912", "M2", 6, "912-M2X6-A2", 200, "HEX", ""),
        ("S-04", "Socket Cap", "DIN 912", "M2", 8, "912-M2X8-A2", 200, "HEX", ""),
        ("S-05", "Socket Cap", "DIN 912", "M2", 10, "912-M2X10-A2", 200, "HEX", "Low stock (160); alt: 912-M2X10-12.9 (198 pcs)"),
        ("S-06", "Socket Cap", "DIN 912", "M2", 12, "912-M2X12-A2", 100, "HEX", "New M2 length; >€0.05/pc (flagged)"),
        ("S-07", "Socket Cap", "DIN 912", "M2", 16, "912-M2X16-A2", 100, "HEX", "New M2 length; >€0.05/pc (flagged)"),
        ("S-08", "Socket Cap", "DIN 912", "M2", 20, "912-M2X20-A2", 100, "HEX", "New M2 length; >€0.05/pc (flagged)"),
        ("S-09", "Socket Cap", "DIN 912", "M2.5", 5, "912-M2.5X5-A2", 150, "HEX", ""),
        ("S-10", "Socket Cap", "DIN 912", "M2.5", 6, "912-M2.5X6-A2", 200, "HEX", ""),
        ("S-11", "Socket Cap", "DIN 912", "M2.5", 8, "912-M2.5X8-A2", 200, "HEX", "Low stock (98); alt: 912-M2.5X8-12.9 (198 pcs)"),
        ("S-12", "Socket Cap", "DIN 912", "M2.5", 12, "912-M2.5X12-A2", 200, "HEX", "Low stock (100); alt: 912-M2.5X12-12.9 (398 pcs)"),
        ("S-13", "Socket Cap", "DIN 912", "M2.5", 20, "912-M2.5X20-A2", 100, "HEX", "New long M2.5 (Pi/standoff stacks); >€0.05/pc"),
        ("S-14", "Socket Cap", "DIN 912", "M3", 4, "912-M3X4-A2", 100, "HEX", "New ultra-short M3 for PCBs/brackets"),
        ("S-15", "Socket Cap", "DIN 912", "M3", 5, "912-M3X5-A2", 200, "HEX", ""),
        ("S-16", "Socket Cap", "DIN 912", "M3", 6, "912-M3X6-A2", 200, "HEX", "New Cap alongside Button; huge stock"),
        ("S-17", "Socket Cap", "DIN 912", "M3", 8, "912-M3X8-A2", 250, "HEX", "New Cap alongside Button; deep stock (4,735)"),
        ("S-18", "Socket Cap", "DIN 912", "M3", 10, "912-M3X10-A2", 250, "HEX", "New Cap; backs up low-stock Button M3x10"),
        ("S-19", "Socket Cap", "DIN 912", "M3", 12, "912-M3X12-A2", 250, "HEX", "New Cap; backs up low-stock Button M3x12"),
        ("S-20", "Socket Cap", "DIN 912", "M3", 14, "912-M3X14-12.9", 100, "HEX", "New intermediate length; >€0.05/pc (12.9 black oxide)"),
        ("S-21", "Socket Cap", "DIN 912", "M3", 16, "912-M3X16-A2", 200, "HEX", "New Cap; backs up low-stock Button M3x16"),
        ("S-22", "Socket Cap", "DIN 912", "M3", 18, "912-M3X18-A2", 100, "HEX", "New intermediate length for 3D prints"),
        ("S-23", "Socket Cap", "DIN 912", "M3", 20, "912-M3X20-A2", 200, "HEX", "New Cap alongside Button"),
        ("S-24", "Socket Cap", "DIN 912", "M3", 25, "912-M3X25-A2", 200, "HEX", ""),
        ("S-25", "Socket Cap", "DIN 912", "M3", 30, "912-M3X30-A2", 100, "HEX", "New long M3; >€0.05/pc (good value)"),
        ("S-26", "Socket Cap", "DIN 912", "M3", 35, "912-M3X35-A2", 100, "HEX", "New long M3 for motor mounts/towers; >€0.05/pc"),
        ("S-27", "Socket Cap", "DIN 912", "M5", 10, "912-M5X10-A2", 100, "HEX", "New M5 motor/extrusion mount"),
        ("S-28", "Socket Cap", "DIN 912", "M5", 12, "912-M5X12-A2", 100, "HEX", "New M5 (>€0.05/pc — normal for M5)"),
        ("S-29", "Socket Cap", "DIN 912", "M5", 16, "912-M5X16-A2", 100, "HEX", "New M5 (>€0.05/pc — normal for M5)"),
        ("S-30", "Socket Cap", "DIN 912", "M5", 20, "912-M5X20-A2", 100, "HEX", "New M5 (>€0.05/pc — normal for M5)"),

        # --- Flat Washers DIN 125 (all non-A4 in stock at POLT24) ---
        ("W-01", "Flat Washer", "DIN 125", "M2", None, "DIN125-M2-A2", 250, "—", "2.2×5×0.3 mm · Low stock (39) — ask restock ETA"),
        ("W-02", "Flat Washer", "DIN 125", "M2.5", None, "DIN125-M2.5-A2", 250, "—", "2.7×6×0.5 mm · Low stock (76) — ask restock ETA"),
        ("W-03", "Flat Washer", "DIN 125", "M3", None, "DIN125-M3-A2", 500, "—", "3.2×7×0.5 mm · Deep stock (bumped to 500 pcs)"),
        ("W-04", "Flat Washer", "DIN 125", "M5", None, "DIN125-M5-A2", 300, "—", "5.3×10×1.0 mm · New! (M4 OOS; wide/spring washers → BB tab)"),

        # --- Hex Nuts DIN 934 ---
        ("N-01", "Hex Nut", "DIN 934", "M2", None, "934-M2-A2", 250, "—", ""),
        ("N-02", "Hex Nut", "DIN 934", "M3", None, "934-M3-A2", 250, "—", "Low stock (62); alt in stock: 934-M3-8.8 (2,340 pcs)"),
        ("N-03", "Hex Nut", "DIN 934", "M4", None, "934-M4-A2", 200, "—", ""),

        # --- Nyloc Nuts DIN 985 ---
        ("L-01", "Nyloc Nut", "DIN 985", "M3", None, "985-M3-A2", 250, "—", "Note: nylon softens near hot motors/heaters"),
        ("L-02", "Nyloc Nut", "DIN 985", "M4", None, "985-M4-A2", 200, "—", "Note: nylon softens near hot motors/heaters"),
        ("L-03", "Nyloc Nut", "DIN 985", "M5", None, "985-M5-A2", 200, "—", "New M5 vibration-resistant nut"),
        ("L-04", "Nyloc Nut", "DIN 985", "M6", None, "985-M6-A2", 100, "—", "New M6 frame/bracket nut"),

        # --- Square Nuts DIN 562 / DIN 557 (newly discovered on POLT24!) ---
        ("Q-01", "Square Nut", "DIN 562", "M3", None, "562-M3-A2", 200, "—", "New! Thin square nut — ideal for 3D-printed captive pockets"),
        ("Q-02", "Square Nut", "DIN 562", "M4", None, "562-M4-A2", 150, "—", "New! Thin square nut for tight slots / extrusions"),
        ("Q-03", "Square Nut", "DIN 557", "M4", None, "557-M4-A2", 100, "—", "New! Standard square nut (2020/3030 rail friendly)"),

        # --- Brass Heat-Set Threaded Inserts (newly discovered on POLT24!) ---
        ("I-01", "Heat-Set Insert", "Brass Insert", "M2.5", 4, "THR-INS-M2.5X4", 100, "—", "New! 3D-print heat-set insert; >€0.05/pc (flagged — good value)"),
        ("I-02", "Heat-Set Insert", "Brass Insert", "M3", 3, "THR-INS-M3X3", 100, "—", "New! Short M3x3 insert for thin walls; >€0.05/pc (flagged)"),
        ("I-03", "Heat-Set Insert", "Brass Insert", "M3", 4, "THR-INS-M3X5x4", 100, "—", "New! Voron-style M3x5x4 insert (2,449 in stock); >€0.05/pc"),
        ("I-04", "Heat-Set Insert", "Brass Insert", "M3", 5.7, "THR-INS-M3X5.7", 100, "—", "New! Deep M3x5.7 insert for high-pullout joints; >€0.05/pc"),
    ]

    items: list[dict[str, Any]] = []
    for iid, category, std, sz, ln, sku, qty, drive, note in specs:
        p = cat.get(sku)
        if not p or p["price_100_excl"] is None:
            raise ValueError(f"Missing or unpriced POLT24 SKU in cache: {sku} ({iid})")
        if p["stock"] <= 0:
            raise ValueError(f"SKU is out of stock in cache: {sku} ({iid})")
        items.append({
            "id": iid,
            "cat": category,
            "std": std,
            "sz": sz,
            "ln": ln,
            "sku": sku,
            "grade": p["grade"],
            "drive": drive,
            "qty": qty,
            "stock": p["stock"],
            "unit_100": p["price_100_excl"],
            "url": p["url"],
            "note": note,
            "over_ceil": p["price_100_excl"] > UNIT_COST_CEILING_M24 * 100.0,
        })
    return items


def make_optional_extras(cat: dict[str, dict[str, Any]], used_skus: set[str]) -> list[dict[str, Any]]:
    # (category, std, size, length_or_None, sku, qty, why)
    specs = [
        ("Flat Washer", "DIN 125", "M6", None, "DIN125-M6-A4", 60, "A4 acid-proof (6.4×12×1.6) — only M6 washer in stock at POLT24 (take all 60)"),
        ("Flat Washer", "DIN 125", "M8", None, "DIN125-M8-A4", 21, "A4 acid-proof (8.4×16×1.6) — low stock (21 pcs)"),
        ("Nyloc Nut", "DIN 985", "M2.5", None, "985-M2.5-A2", 100, "Pricey for M2.5 (9¢/pc), great if building drones/RPi rigs"),
        ("Nyloc Nut", "DIN 985", "M8", None, "985-M8-A2", 100, "Heavy frame / wheel hub lock nuts"),
        ("Socket Cap", "DIN 912", "M2.5", 10, "912-M2.5X10-12.9", 100, "12.9 alloy; pricey (14¢/pc) — add only if needed"),
        ("Socket Cap", "DIN 912", "M2.5", 16, "912-M2.5X16-12.9", 100, "12.9 alloy; pricey (16¢/pc) — add only if needed"),
        ("Socket Cap", "DIN 912", "M3", 40, "912-M3X40-A2", 50, "Extra-long M3 (only 50 pcs in stock)"),
        ("Socket Cap", "DIN 912", "M3", 45, "912-M3X45-A2", 100, "Extra-long M3 for tall standoffs / stacks"),
        ("Socket Cap", "DIN 912", "M3", 50, "912-M3X50-A2", 100, "Extra-long M3 for tall frames"),
        ("Socket Cap", "DIN 912", "M5", 6, "912-M5X6-A2", 100, "Short M5 for thin aluminum plates"),
        ("Socket Cap", "DIN 912", "M5", 8, "912-M5X8-A2", 100, "Common M5 length for extrusion T-nuts"),
        ("Socket Cap", "DIN 912", "M5", 25, "912-M5X25-A2", 100, "Medium-long M5 for structural joints"),
        ("Socket Cap", "DIN 912", "M5", 40, "912-M5X40-A2", 100, "Long M5 for double-plate clamps"),
        ("Button Head", "ISO 7380-1", "M5", 30, "ISO7380-1-M5X30-10.9", 100, "Low-profile long M5 (10.9)"),
        ("Button Head", "ISO 7380-1", "M5", 35, "ISO7380-1-M5X35-10.9", 100, "Low-profile long M5 (10.9)"),
    ]
    out = []
    for category, std, sz, ln, sku, qty, why in specs:
        if sku in used_skus:
            continue
        p = cat.get(sku)
        if not p or p["price_100_excl"] is None or p["stock"] <= 0:
            continue
        out.append({
            "cat": category,
            "std": std,
            "sz": sz,
            "ln": ln,
            "sku": sku,
            "grade": p["grade"],
            "qty": qty,
            "stock": p["stock"],
            "unit_100": p["price_100_excl"],
            "url": p["url"],
            "why": why,
        })
    return out


def make_bb_washer_addon() -> list[dict[str, Any]]:
    """Verified Baltic Bolt (Forelli 6, Tallinn) washers filling POLT24's gaps:
    - M4/M6/M8 DIN 125 (M4 is OOS at POLT24; M6/M8 only A4 at POLT24)
    - Wide / Fender Washers DIN 9021 (M3–M8, ZP + A2)
    - Spring / Lock Washers DIN 127 (M2–M6)
    - Insulating PA (Nylon) Washers DIN 125 (M2.5–M5, PCB-safe!)
    """
    bb_list = json.loads(BB_CATALOG_JSON.read_text(encoding="utf-8"))
    by_code = {str(it.get("code")): it for it in bb_list if it.get("active")}

    # (group_label, std, size, code, suggested_qty, note)
    specs = [
        # Fill POLT24 OOS / A4-only flat washer gaps
        ("Flat (POLT24 gap)", "DIN 125", "M4", "15004000", 300, "Fills POLT24 OOS M4! A2 stainless (4.3×9×0.8)"),
        ("Flat (POLT24 gap)", "DIN 125", "M4", "26104000", 200, "Cheaper/bulk ZP alt for M4 (4.3×9×0.8)"),
        ("Flat (POLT24 gap)", "DIN 125", "M6", "26106000", 200, "Non-A4 M6 flat washer (6.4×12×1.6) — cheaper than POLT24 A4"),
        ("Flat (POLT24 gap)", "DIN 125", "M6", "15006000", 100, "A2 stainless M6 flat washer (6.4×12×1.6)"),
        ("Flat (POLT24 gap)", "DIN 125", "M8", "26108000", 100, "Non-A4 M8 flat washer (8.4×16×1.6)"),
        # Wide / Fender Washers (DIN 9021) — great for 3D prints, plywood, slotted rails!
        ("Wide / Fender", "DIN 9021", "M3", "26503000", 300, "3.2×9×0.8 mm Steel ZP — spreads load on 3D prints"),
        ("Wide / Fender", "DIN 9021", "M3", "15203000", 200, "3.2×9×0.8 mm A2 stainless — rust-free wide M3"),
        ("Wide / Fender", "DIN 9021", "M4", "26504000", 250, "4.3×12×1.0 mm Steel ZP — ideal for 2020/slot brackets"),
        ("Wide / Fender", "DIN 9021", "M4", "15204000", 200, "4.3×12×1.0 mm A2 stainless — rust-free wide M4"),
        ("Wide / Fender", "DIN 9021", "M5", "26505000", 200, "5.3×15×1.2 mm Steel ZP — great for extrusion panels"),
        ("Wide / Fender", "DIN 9021", "M5", "15205000", 100, "5.3×15×1.2 mm A2 stainless"),
        ("Wide / Fender", "DIN 9021", "M6", "26506000", 200, "6.4×18×1.6 mm Steel ZP — huge stock, ultra-cheap"),
        ("Wide / Fender", "DIN 9021", "M8", "26508000", 100, "8.4×24×2.0 mm Steel ZP — heavy frame / caster loads"),
        # Spring / Lock Washers (DIN 127)
        ("Spring / Lock", "DIN 127", "M2", "15102000", 200, "A2 split lock washer (note: DIN 127 withdrawn, ok for light loads)"),
        ("Spring / Lock", "DIN 127", "M2.5", "15102500", 200, "A2 split lock washer"),
        ("Spring / Lock", "DIN 127", "M3", "15103000", 300, "A2 split lock washer"),
        ("Spring / Lock", "DIN 127", "M4", "15104000", 250, "A2 split lock washer"),
        ("Spring / Lock", "DIN 127", "M5", "26705000", 200, "Steel ZP split lock washer"),
        ("Spring / Lock", "DIN 127", "M6", "15106000", 100, "A2 split lock washer"),
        # Insulating Nylon / PA Washers (DIN 125 PA) — PCB safe!
        ("Nylon / PCB-Safe", "DIN 125", "M2.5", "73802500", 100, "PA nylon insulating washer for Pi/PCBs"),
        ("Nylon / PCB-Safe", "DIN 125", "M3", "73803000", 200, "PA nylon insulating washer — prevents PCB trace shorts"),
        ("Nylon / PCB-Safe", "DIN 125", "M4", "73804000", 150, "PA nylon insulating washer for sensor/controller mounts"),
        ("Nylon / PCB-Safe", "DIN 125", "M5", "73805000", 100, "PA nylon insulating washer"),
    ]

    out = []
    for grp, std, sz, code, qty, note in specs:
        it = by_code.get(code)
        if not it:
            continue
        basis = float(it.get("priceBasis") or 100.0)
        pv = float(it.get("priceWithVat") or 0.0)
        excl = round(pv * (100.0 / basis) / (1.0 + VAT_RATE), 2)
        pk = safe_int(it.get("itemsPerPack"))
        avail = safe_int(it.get("availableAmount"))
        pid = it.get("productId")
        nm = it.get("name") or ""
        grade = "PA" if " PA " in f" {nm} " else ("A2" if "A2" in nm else ("ZP" if "ZP" in nm else "Steel"))
        out.append({
            "group": grp,
            "std": std,
            "sz": sz,
            "code": code,
            "grade": grade,
            "name": nm,
            "qty": qty,
            "stock": avail,
            "pack_size": pk,
            "unit_100": excl,
            "url": f"https://www.balticbolt.ee/Products/details/{pid}",
            "note": note,
        })
    return out


def build() -> None:
    cache_date, cache_age = get_cache_timestamp()
    p24_cat = load_p24_catalog()
    main_items = make_order_items(p24_cat)
    used_skus = {it["sku"] for it in main_items}
    extras = make_optional_extras(p24_cat, used_skus)
    bb_washers = make_bb_washer_addon()

    wb = openpyxl.Workbook()

    # ============================================================
    # TAB 1: Summary
    # ============================================================
    ws_sum = wb.active
    ws_sum.title = "Summary"
    setup_print(ws_sum, landscape=True)

    sum_widths = {"A": 2, "B": 22, "C": 12, "D": 12, "E": 15, "F": 15, "G": 15, "H": 15, "I": 18, "J": 2}
    for col, w in sum_widths.items():
        ws_sum.column_dimensions[col].width = w

    ws_sum.merge_cells("B2:I2")
    ws_sum["B2"] = "POLT24 Comprehensive Robotics Workshop RFQ (M2–M5 + Inserts)"
    ws_sum["B2"].font = Font(name=FONT_FAMILY, size=16, bold=True, color="FFFFFF")
    ws_sum["B2"].fill = PatternFill("solid", fgColor=NAVY)
    ws_sum["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[2].height = 36

    ws_sum.merge_cells("B3:I3")
    stale_tag = "  [STALE >14d!]" if (cache_age is not None and cache_age > 14) else ""
    ws_sum["B3"] = (
        f"Expanded value bundle: full M2–M3 Cap + M4 Button + M5 starter + Square Nuts + Heat-Set Inserts  ·  "
        f"Cache: {cache_date}{stale_tag}"
    )
    ws_sum["B3"].font = Font(name=FONT_FAMILY, size=10, italic=True, color="E2E8F0")
    ws_sum["B3"].fill = PatternFill("solid", fgColor=HEADER_BLUE)
    ws_sum["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[3].height = 20
    ws_sum.row_dimensions[4].height = 10

    last_ord = 1 + len(main_items)
    last_bb = 1 + len(bb_washers)

    kpis = [
        ("B", "C", "POLT24 SKUs", f"=COUNTA('Order List'!A2:A{last_ord})", "#,##0", "vs 39 in lean RFQ"),
        ("D", "E", "TOTAL PIECES", f"=SUM('Order List'!I2:I{last_ord})", "#,##0", "vs 7,900 in lean RFQ"),
        ("F", "G", "POLT24 EXCL. VAT", f"=SUM('Order List'!N2:N{last_ord})", "€#,##0.00", "vs €170.14 in lean RFQ"),
        ("H", "I", "POLT24 INCL. 24% VAT", "=F6*(1+$C$10)", "€#,##0.00", "Estonia standard VAT"),
    ]
    ws_sum.row_dimensions[5].height = 18
    ws_sum.row_dimensions[6].height = 28
    ws_sum.row_dimensions[7].height = 16
    for c1, c2, lbl, formula, numfmt, sub in kpis:
        ws_sum.merge_cells(f"{c1}5:{c2}5")
        ws_sum.merge_cells(f"{c1}6:{c2}6")
        ws_sum.merge_cells(f"{c1}7:{c2}7")
        ws_sum[f"{c1}5"] = lbl
        ws_sum[f"{c1}5"].font = Font(name=FONT_FAMILY, size=9, bold=True, color=HEADER_BLUE)
        ws_sum[f"{c1}5"].alignment = Alignment(horizontal="center", vertical="center")
        ws_sum[f"{c1}6"] = formula
        ws_sum[f"{c1}6"].font = Font(name=FONT_FAMILY, size=17, bold=True, color=NAVY)
        ws_sum[f"{c1}6"].number_format = numfmt
        ws_sum[f"{c1}6"].alignment = Alignment(horizontal="center", vertical="center")
        ws_sum[f"{c1}7"] = sub
        ws_sum[f"{c1}7"].font = Font(name=FONT_FAMILY, size=8, italic=True, color="64748B")
        ws_sum[f"{c1}7"].alignment = Alignment(horizontal="center", vertical="center")
        for rr in (5, 6, 7):
            for cc in (c1, c2):
                cell = ws_sum[f"{cc}{rr}"]
                cell.fill = PatternFill("solid", fgColor=CARD_BG)
                cell.border = Border(
                    left=med_navy if cc == c1 else None,
                    right=thin_side if cc == c2 else None,
                    top=thin_side if rr == 5 else None,
                    bottom=thin_side if rr == 7 else None,
                )

    ws_sum.row_dimensions[8].height = 10

    # Parameters & Supplier cards (rows 9-12)
    ws_sum.merge_cells("B9:D9")
    ws_sum["B9"] = "PARAMETERS & FLAGS"
    ws_sum["B9"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_sum["B9"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B9"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum["B10"] = "Estonia VAT Rate"
    ws_sum["C10"] = VAT_RATE
    ws_sum["C10"].number_format = "0%"
    ws_sum["C10"].fill = PatternFill("solid", fgColor=INPUT_BG)
    ws_sum["D10"] = "Editable"
    ws_sum["B11"] = "Low-Stock SKUs"
    ws_sum["C11"] = f'=COUNTIF(\'Order List\'!L2:L{last_ord},"LOW STOCK")'
    ws_sum["C11"].number_format = "#,##0"
    ws_sum["D11"] = "See backup notes"
    ws_sum["D11"].font = Font(name=FONT_FAMILY, size=9, italic=True, color=WARN_FG)
    ws_sum["B12"] = "Items > €0.05/pc"
    ws_sum["C12"] = f"=COUNTIF('Order List'!M2:M{last_ord},\">{UNIT_COST_CEILING_M24*100:.2f}\")"
    ws_sum["C12"].number_format = "#,##0"
    ws_sum["D12"] = "Flagged (M5/inserts/long)"
    ws_sum["D12"].font = Font(name=FONT_FAMILY, size=9, italic=True, color=FLAG_FG)
    for rr in (10, 11, 12):
        ws_sum.row_dimensions[rr].height = 20
        for cc in ("B", "C", "D"):
            ws_sum[f"{cc}{rr}"].border = CELL_BORDER
            if cc == "B":
                ws_sum[f"{cc}{rr}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color="1E293B")
            elif cc == "C":
                ws_sum[f"{cc}{rr}"].alignment = Alignment(horizontal="center", vertical="center")
            elif rr == 10:
                ws_sum[f"{cc}{rr}"].font = Font(name=FONT_FAMILY, size=9, italic=True, color="64748B")

    ws_sum.merge_cells("F9:I9")
    ws_sum["F9"] = "SUPPLIERS"
    ws_sum["F9"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_sum["F9"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["F9"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    sup_rows = [
        ("POLT24 (main)", "info@polt24.ee · +372 56203045 · Paepargi tn 47-9, 11417 Tallinn · EE102823509"),
        ("Baltic Bolt (washers)", "balticbolt@balticbolt.ee · Forelli 6, 10621 Tallinn · See 'Tallinn Washer Add-On' tab"),
        ("Washer Add-On Est.", f"=SUM('Tallinn Washer Add-On'!J2:J{last_bb})"),
    ]
    for idx, (lbl, val) in enumerate(sup_rows, start=10):
        ws_sum[f"F{idx}"] = lbl
        ws_sum[f"F{idx}"].font = Font(name=FONT_FAMILY, size=9, bold=True, color="1E293B")
        ws_sum[f"F{idx}"].border = CELL_BORDER
        ws_sum.merge_cells(f"G{idx}:I{idx}")
        c = ws_sum[f"G{idx}"]
        c.value = val
        if idx == 12:
            c.number_format = '"BB Washers (excl. VAT): "€#,##0.00'
            c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=TEAL_HEADER)
        else:
            c.font = Font(name=FONT_FAMILY, size=9, color="1E293B")
        for cc in ("G", "H", "I"):
            ws_sum[f"{cc}{idx}"].border = CELL_BORDER

    ws_sum.row_dimensions[13].height = 12

    # Category Breakdown (rows 14-24)
    ws_sum.merge_cells("B14:G14")
    ws_sum["B14"] = "POLT24 BREAKDOWN BY CATEGORY"
    ws_sum["B14"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_sum["B14"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B14"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for i, h in enumerate(["Category", "SKUs", "Qty (pcs)", "Excl. VAT (€)", "Incl. 24% VAT (€)", "Share (%)"], start=2):
        c = ws_sum.cell(15, i, h)
        c.fill = PatternFill("solid", fgColor=HEADER_BLUE)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
        c.border = CELL_BORDER
    ws_sum.row_dimensions[15].height = 22

    cats = ["Countersunk", "Button Head", "Socket Cap", "Flat Washer", "Hex Nut", "Nyloc Nut", "Square Nut", "Heat-Set Insert"]
    for offset, c_name in enumerate(cats):
        rr = 16 + offset
        ws_sum.cell(rr, 2, c_name).font = Font(name=FONT_FAMILY, size=10, color="1E293B")
        c_sku = ws_sum.cell(rr, 3, f"=COUNTIF('Order List'!$B$2:$B${last_ord},B{rr})")
        c_qty = ws_sum.cell(rr, 4, f"=SUMIF('Order List'!$B$2:$B${last_ord},B{rr},'Order List'!$I$2:$I${last_ord})")
        c_ex = ws_sum.cell(rr, 5, f"=SUMIF('Order List'!$B$2:$B${last_ord},B{rr},'Order List'!$N$2:$N${last_ord})")
        c_in = ws_sum.cell(rr, 6, f"=E{rr}*(1+$C$10)")
        c_sh = ws_sum.cell(rr, 7, f"=IF($E$24>0,E{rr}/$E$24,0)")
        c_sku.number_format = "#,##0"
        c_qty.number_format = "#,##0"
        c_ex.number_format = "€#,##0.00"
        c_in.number_format = "€#,##0.00"
        c_sh.number_format = "0.0%"
        for col_i in range(2, 8):
            cell = ws_sum.cell(rr, col_i)
            cell.border = CELL_BORDER
            if offset % 2 == 1:
                cell.fill = PatternFill("solid", fgColor=ZEBRA)
            if col_i > 2:
                cell.alignment = Alignment(horizontal="right", vertical="center")
        ws_sum.row_dimensions[rr].height = 19

    ws_sum.cell(24, 2, "TOTAL").font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    for col_i, fmt in [(3, "#,##0"), (4, "#,##0"), (5, "€#,##0.00"), (6, "€#,##0.00"), (7, "0.0%")]:
        cl = get_column_letter(col_i)
        c = ws_sum.cell(24, col_i, f"=SUM({cl}16:{cl}23)")
        c.number_format = fmt
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        c.alignment = Alignment(horizontal="right", vertical="center")
    for col_i in range(2, 8):
        ws_sum.cell(24, col_i).fill = PatternFill("solid", fgColor=TOTAL_BG)
        ws_sum.cell(24, col_i).border = TOTAL_BORDER
    ws_sum.row_dimensions[24].height = 22

    # Bulk Discount Scenarios (rows 26-31)
    ws_sum.row_dimensions[25].height = 12
    ws_sum.merge_cells("B26:F26")
    ws_sum["B26"] = "POLT24 BULK DISCOUNT SCENARIOS"
    ws_sum["B26"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_sum["B26"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B26"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for i, h in enumerate(["Scenario", "Discount %", "Excl. VAT (€)", "Incl. 24% VAT (€)", "Savings vs Web (€)"], start=2):
        c = ws_sum.cell(27, i, h)
        c.fill = PatternFill("solid", fgColor=HEADER_BLUE)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
        c.border = CELL_BORDER
    ws_sum.row_dimensions[27].height = 21

    for idx, (lbl, pct) in enumerate([("Web Baseline", 0.0), ("10% Bulk Off", 0.10), ("15% Bulk Off (Est.)", 0.15), ("20% Bulk Off", 0.20)]):
        rr = 28 + idx
        ws_sum.cell(rr, 2, lbl).font = Font(name=FONT_FAMILY, size=10, bold=(pct == 0.15), color="1E293B")
        c_p = ws_sum.cell(rr, 3, pct)
        c_ex = ws_sum.cell(rr, 4, f"=$E$24*(1-C{rr})")
        c_in = ws_sum.cell(rr, 5, f"=D{rr}*(1+$C$10)")
        c_sv = ws_sum.cell(rr, 6, f"=$E$24-D{rr}")
        c_p.number_format = "0%"
        c_ex.number_format = "€#,##0.00"
        c_in.number_format = "€#,##0.00"
        c_sv.number_format = "€#,##0.00"
        for col_i in range(2, 7):
            cell = ws_sum.cell(rr, col_i)
            cell.border = CELL_BORDER
            if pct == 0.15:
                cell.fill = PatternFill("solid", fgColor=OK_BG)
            elif idx % 2 == 1:
                cell.fill = PatternFill("solid", fgColor=ZEBRA)
            if col_i > 2:
                cell.alignment = Alignment(horizontal="right", vertical="center")
        ws_sum.row_dimensions[rr].height = 19

    # Combined sanity box (H14:I24? Put cleanly below as rows 33-41 Breakdown by Thread Size!)
    ws_sum.row_dimensions[32].height = 12
    ws_sum.merge_cells("B33:G33")
    ws_sum["B33"] = "POLT24 BREAKDOWN BY THREAD SIZE"
    ws_sum["B33"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_sum["B33"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B33"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for i, h in enumerate(["Thread Size", "SKUs", "Qty (pcs)", "Excl. VAT (€)", "Incl. 24% VAT (€)", "Quoted Total (€)"], start=2):
        c = ws_sum.cell(34, i, h)
        c.fill = PatternFill("solid", fgColor=HEADER_BLUE)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
        c.border = CELL_BORDER
    ws_sum.row_dimensions[34].height = 21

    for offset, sz in enumerate(["M2", "M2.5", "M3", "M4", "M5", "M6"]):
        rr = 35 + offset
        ws_sum.cell(rr, 2, sz).font = Font(name=FONT_FAMILY, size=10, bold=True, color="1E293B")
        c_sku = ws_sum.cell(rr, 3, f"=COUNTIF('Order List'!$D$2:$D${last_ord},B{rr})")
        c_qty = ws_sum.cell(rr, 4, f"=SUMIF('Order List'!$D$2:$D${last_ord},B{rr},'Order List'!$I$2:$I${last_ord})")
        c_ex = ws_sum.cell(rr, 5, f"=SUMIF('Order List'!$D$2:$D${last_ord},B{rr},'Order List'!$N$2:$N${last_ord})")
        c_in = ws_sum.cell(rr, 6, f"=E{rr}*(1+$C$10)")
        c_qt = ws_sum.cell(rr, 7, f"=SUMIF('Order List'!$D$2:$D${last_ord},B{rr},'Order List'!$P$2:$P${last_ord})")
        c_sku.number_format = "#,##0"
        c_qty.number_format = "#,##0"
        c_ex.number_format = "€#,##0.00"
        c_in.number_format = "€#,##0.00"
        c_qt.number_format = "€#,##0.00"
        for col_i in range(2, 8):
            cell = ws_sum.cell(rr, col_i)
            cell.border = CELL_BORDER
            if offset % 2 == 1:
                cell.fill = PatternFill("solid", fgColor=ZEBRA)
            if col_i > 2:
                cell.alignment = Alignment(horizontal="right", vertical="center")
        ws_sum.row_dimensions[rr].height = 19

    ws_sum.cell(41, 2, "TOTAL").font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    for col_i, fmt in [(3, "#,##0"), (4, "#,##0"), (5, "€#,##0.00"), (6, "€#,##0.00"), (7, "€#,##0.00")]:
        cl = get_column_letter(col_i)
        c = ws_sum.cell(41, col_i, f"=SUM({cl}35:{cl}40)")
        c.number_format = fmt
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        c.alignment = Alignment(horizontal="right", vertical="center")
    for col_i in range(2, 8):
        ws_sum.cell(41, col_i).fill = PatternFill("solid", fgColor=TOTAL_BG)
        ws_sum.cell(41, col_i).border = TOTAL_BORDER
    ws_sum.row_dimensions[41].height = 22

    # Note box (washers gap + combined pickup note)
    ws_sum.row_dimensions[42].height = 10
    ws_sum.merge_cells("B43:I43")
    ws_sum["B43"] = (
        "Washer note: POLT24 stocks ONLY DIN 125 standard-OD flat washers (and M4 is currently OOS). "
        "They do NOT carry DIN 9021 / ISO 7093 wide/fender washers, DIN 127 spring washers, or nylon PCB washers. "
        "See the 'Tallinn Washer Add-On' tab for verified Baltic Bolt (Forelli 6) options if you want those in a separate pickup."
    )
    ws_sum["B43"].font = Font(name=FONT_FAMILY, size=9, italic=True, color="475569")
    ws_sum["B43"].fill = PatternFill("solid", fgColor=WARN_BG)
    ws_sum["B43"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws_sum["B43"].border = CELL_BORDER
    ws_sum.row_dimensions[43].height = 34

    # ============================================================
    # TAB 2: Order List (Strictly POLT24)
    # ============================================================
    ws_ord = wb.create_sheet("Order List")
    setup_print(ws_ord, landscape=True)

    ord_headers = [
        "Item ID", "Category", "Standard", "Size", "Len\n(mm)", "POLT24 SKU",
        "Grade", "Drive", "Order Qty\n(edit)", "Live Stock\n(20 Dec)", "Shortfall",
        "Stock Status", "Web €/100\n(excl.)", "Web Line\n(excl. €)",
        "Quoted €/100\n(reply)", "Quoted Line\n(excl. €)", "Link", "Notes / Backups",
    ]
    ws_ord.append(ord_headers)
    ws_ord.row_dimensions[1].height = 30
    for c_i in range(1, len(ord_headers) + 1):
        c = ws_ord.cell(1, c_i)
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = CELL_BORDER

    for r_i, it in enumerate(main_items, start=2):
        ws_ord.row_dimensions[r_i].height = 20
        row_bg = PatternFill("solid", fgColor=ZEBRA) if r_i % 2 == 1 else PatternFill("solid", fgColor="FFFFFF")
        vals = [
            it["id"], it["cat"], it["std"], it["sz"],
            it["ln"] if it["ln"] is not None else "—",
            it["sku"], it["grade"], it["drive"], it["qty"], it["stock"],
            f"=MAX(0,I{r_i}-J{r_i})",
            f'=IF(J{r_i}>=I{r_i},"OK","LOW STOCK")',
            round(it["unit_100"], 2),
            f"=M{r_i}*(I{r_i}/100)",
            None,
            f'=IF(ISNUMBER(O{r_i}),O{r_i}*(I{r_i}/100),"")',
            "Open",
            it["note"],
        ]
        for c_i, val in enumerate(vals, 1):
            cell = ws_ord.cell(r_i, c_i, val)
            cell.border = CELL_BORDER
            cell.fill = row_bg
            cell.font = Font(name=FONT_FAMILY, size=10, color="1E293B")
            if c_i in (1, 3, 4, 5, 7, 8, 12, 17):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_i in (9, 10, 11, 13, 14, 15, 16):
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=(c_i == 18))

        ws_ord.cell(r_i, 1).font = Font(name=FONT_FAMILY, size=9, bold=True, color=HEADER_BLUE)
        ws_ord.cell(r_i, 2).fill = CAT_TAG_FILL.get(it["cat"], row_bg)
        ws_ord.cell(r_i, 2).font = Font(name=FONT_FAMILY, size=9, bold=True, color="1E293B")
        ws_ord.cell(r_i, 5).number_format = ("0.0" if (it["ln"] is not None and it["ln"] % 1 != 0) else "0") if it["ln"] is not None else "@"
        ws_ord.cell(r_i, 9).fill = PatternFill("solid", fgColor=INPUT_BG)
        ws_ord.cell(r_i, 9).number_format = "#,##0"
        ws_ord.cell(r_i, 10).number_format = "#,##0"
        ws_ord.cell(r_i, 11).number_format = "#,##0"
        ws_ord.cell(r_i, 13).number_format = "€#,##0.00"
        if it["over_ceil"]:
            ws_ord.cell(r_i, 13).fill = PatternFill("solid", fgColor=FLAG_BG)
            ws_ord.cell(r_i, 13).font = Font(name=FONT_FAMILY, size=10, bold=True, color=FLAG_FG)
        ws_ord.cell(r_i, 14).number_format = "€#,##0.00"
        ws_ord.cell(r_i, 15).fill = PatternFill("solid", fgColor=INPUT_BG)
        ws_ord.cell(r_i, 15).number_format = "€#,##0.00"
        ws_ord.cell(r_i, 16).number_format = "€#,##0.00"
        if it["stock"] >= it["qty"]:
            ws_ord.cell(r_i, 12).fill = PatternFill("solid", fgColor=OK_BG)
            ws_ord.cell(r_i, 12).font = Font(name=FONT_FAMILY, size=9, bold=True, color=OK_FG)
        else:
            ws_ord.cell(r_i, 12).fill = PatternFill("solid", fgColor=WARN_BG)
            ws_ord.cell(r_i, 12).font = Font(name=FONT_FAMILY, size=9, bold=True, color=WARN_FG)
        lc = ws_ord.cell(r_i, 17)
        lc.hyperlink = it["url"]
        lc.font = Font(name=FONT_FAMILY, size=9, color="1D4ED8", underline="single")
        ws_ord.cell(r_i, 18).font = Font(name=FONT_FAMILY, size=9, color="475569")

    tr = last_ord + 1
    ws_ord.row_dimensions[tr].height = 24
    ws_ord.cell(tr, 1, "TOTAL")
    ws_ord.cell(tr, 2, f'=COUNTA(A2:A{last_ord})&" SKUs"')
    ws_ord.cell(tr, 9, f"=SUM(I2:I{last_ord})").number_format = "#,##0"
    ws_ord.cell(tr, 11, f"=SUM(K2:K{last_ord})").number_format = "#,##0"
    ws_ord.cell(tr, 12, f'=COUNTIF(L2:L{last_ord},"LOW STOCK")&" low"')
    ws_ord.cell(tr, 14, f"=SUM(N2:N{last_ord})").number_format = "€#,##0.00"
    ws_ord.cell(tr, 16, f"=SUM(P2:P{last_ord})").number_format = "€#,##0.00"
    for c_i in range(1, len(ord_headers) + 1):
        c = ws_ord.cell(tr, c_i)
        c.fill = PatternFill("solid", fgColor=TOTAL_BG)
        c.border = TOTAL_BORDER
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        if c_i in (9, 11, 14, 16):
            c.alignment = Alignment(horizontal="right", vertical="center")
        elif c_i == 12:
            c.alignment = Alignment(horizontal="center", vertical="center")

    vr = tr + 1
    ws_ord.row_dimensions[vr].height = 22
    ws_ord.cell(vr, 13, "Incl. 24% VAT:").alignment = Alignment(horizontal="right", vertical="center")
    ws_ord.cell(vr, 13).font = Font(name=FONT_FAMILY, size=9, bold=True, color=HEADER_BLUE)
    c_nv = ws_ord.cell(vr, 14, f"=N{tr}*(1+Summary!$C$10)")
    c_nv.number_format = "€#,##0.00"
    c_nv.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    c_nv.alignment = Alignment(horizontal="right", vertical="center")
    c_pv = ws_ord.cell(vr, 16, f'=IF(P{tr}>0,P{tr}*(1+Summary!$C$10),"")')
    c_pv.number_format = "€#,##0.00"
    c_pv.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    c_pv.alignment = Alignment(horizontal="right", vertical="center")
    for c_i in (13, 14, 15, 16):
        ws_ord.cell(vr, c_i).fill = PatternFill("solid", fgColor=SUBHEADER)
        ws_ord.cell(vr, c_i).border = CELL_BORDER

    ord_widths = [8, 15, 12, 7, 7, 22, 8, 7, 11, 11, 9, 12, 12, 13, 13, 13, 7, 52]
    for c_i, w in enumerate(ord_widths, 1):
        ws_ord.column_dimensions[get_column_letter(c_i)].width = w
    ws_ord.freeze_panes = "A2"
    ws_ord.auto_filter.ref = f"A1:R{last_ord}"

    # ============================================================
    # TAB 3: Optional Extras (POLT24)
    # ============================================================
    ws_ext = wb.create_sheet("Optional Extras")
    setup_print(ws_ext, landscape=True)

    ext_headers = ["Category", "Standard", "Size", "Len (mm)", "POLT24 SKU", "Grade", "Suggested Qty", "Live Stock", "Web €/100 (excl.)", "Est. Line (€)", "Link", "Why Consider"]
    ws_ext.append(ext_headers)
    ws_ext.row_dimensions[1].height = 26
    for c_i in range(1, len(ext_headers) + 1):
        c = ws_ext.cell(1, c_i)
        c.fill = PatternFill("solid", fgColor=HEADER_BLUE)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = CELL_BORDER

    for r_i, it in enumerate(extras, start=2):
        ws_ext.row_dimensions[r_i].height = 20
        row_bg = PatternFill("solid", fgColor=ZEBRA) if r_i % 2 == 1 else PatternFill("solid", fgColor="FFFFFF")
        vals = [
            it["cat"], it["std"], it["sz"], it["ln"] if it["ln"] is not None else "—",
            it["sku"], it["grade"], it["qty"], it["stock"], round(it["unit_100"], 2),
            f"=I{r_i}*(G{r_i}/100)", "Open", it["why"],
        ]
        for c_i, val in enumerate(vals, 1):
            cell = ws_ext.cell(r_i, c_i, val)
            cell.border = CELL_BORDER
            cell.fill = row_bg
            cell.font = Font(name=FONT_FAMILY, size=10, color="1E293B")
            if c_i in (2, 3, 4, 6, 11):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_i in (7, 8, 9, 10):
                cell.alignment = Alignment(horizontal="right", vertical="center")
        ws_ext.cell(r_i, 7).fill = PatternFill("solid", fgColor=INPUT_BG)
        ws_ext.cell(r_i, 7).number_format = "#,##0"
        ws_ext.cell(r_i, 8).number_format = "#,##0"
        ws_ext.cell(r_i, 9).number_format = "€#,##0.00"
        ws_ext.cell(r_i, 10).number_format = "€#,##0.00"
        lc = ws_ext.cell(r_i, 11)
        lc.hyperlink = it["url"]
        lc.font = Font(name=FONT_FAMILY, size=9, color="1D4ED8", underline="single")

    etr = len(extras) + 2
    ws_ext.row_dimensions[etr].height = 22
    ws_ext.cell(etr, 1, "TOTAL").font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_ext.cell(etr, 7, f"=SUM(G2:G{etr-1})").number_format = "#,##0"
    ws_ext.cell(etr, 10, f"=SUM(J2:J{etr-1})").number_format = "€#,##0.00"
    for c_i in range(1, len(ext_headers) + 1):
        c = ws_ext.cell(etr, c_i)
        c.fill = PatternFill("solid", fgColor=TOTAL_BG)
        c.border = TOTAL_BORDER
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        if c_i in (7, 10):
            c.alignment = Alignment(horizontal="right", vertical="center")

    ext_widths = [14, 12, 7, 9, 22, 8, 13, 10, 14, 12, 7, 52]
    for c_i, w in enumerate(ext_widths, 1):
        ws_ext.column_dimensions[get_column_letter(c_i)].width = w
    ws_ext.freeze_panes = "A2"

    # ============================================================
    # TAB 4: Tallinn Washer Add-On (Baltic Bolt — separate pickup!)
    # ============================================================
    ws_bb = wb.create_sheet("Tallinn Washer Add-On")
    setup_print(ws_bb, landscape=True)

    bb_headers = [
        "Washer Group", "Standard", "Size", "Dimensions (ID×OD×t)",
        "BB SKU", "Grade", "Suggested Qty\n(edit)", "Live Stock\n(20 Dec)",
        "Web €/100\n(excl.)", "Est. Line\n(excl. €)", "PU=S\nBox Size", "Link", "Why / Notes",
    ]
    ws_bb.append(bb_headers)
    ws_bb.row_dimensions[1].height = 30
    for c_i in range(1, len(bb_headers) + 1):
        c = ws_bb.cell(1, c_i)
        c.fill = PatternFill("solid", fgColor=TEAL_HEADER)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = CELL_BORDER

    for r_i, it in enumerate(bb_washers, start=2):
        ws_bb.row_dimensions[r_i].height = 20
        row_bg = PatternFill("solid", fgColor=ZEBRA) if r_i % 2 == 1 else PatternFill("solid", fgColor="FFFFFF")
        dims = DIN_WASHER_DIMS.get((it["std"], it["sz"]), "")
        vals = [
            it["group"], it["std"], it["sz"], dims,
            it["code"], it["grade"], it["qty"], it["stock"],
            round(it["unit_100"], 2), f"=I{r_i}*(G{r_i}/100)",
            it["pack_size"], "Open", it["note"],
        ]
        for c_i, val in enumerate(vals, 1):
            cell = ws_bb.cell(r_i, c_i, val)
            cell.border = CELL_BORDER
            cell.fill = row_bg
            cell.font = Font(name=FONT_FAMILY, size=10, color="1E293B")
            if c_i in (2, 3, 4, 5, 6, 12):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_i in (7, 8, 9, 10, 11):
                cell.alignment = Alignment(horizontal="right", vertical="center")
        ws_bb.cell(r_i, 7).fill = PatternFill("solid", fgColor=INPUT_BG)
        ws_bb.cell(r_i, 7).number_format = "#,##0"
        ws_bb.cell(r_i, 8).number_format = "#,##0"
        ws_bb.cell(r_i, 9).number_format = "€#,##0.00"
        ws_bb.cell(r_i, 10).number_format = "€#,##0.00"
        ws_bb.cell(r_i, 11).number_format = "#,##0"
        lc = ws_bb.cell(r_i, 12)
        lc.hyperlink = it["url"]
        lc.font = Font(name=FONT_FAMILY, size=9, color="1D4ED8", underline="single")
        ws_bb.cell(r_i, 13).font = Font(name=FONT_FAMILY, size=9, color="475569")

    btr = len(bb_washers) + 2
    ws_bb.row_dimensions[btr].height = 22
    ws_bb.cell(btr, 1, "TOTAL (Baltic Bolt)").font = Font(name=FONT_FAMILY, size=10, bold=True, color=TEAL_HEADER)
    ws_bb.cell(btr, 2, f'=COUNTA(E2:E{btr-1})&" SKUs"')
    ws_bb.cell(btr, 7, f"=SUM(G2:G{btr-1})").number_format = "#,##0"
    ws_bb.cell(btr, 10, f"=SUM(J2:J{btr-1})").number_format = "€#,##0.00"
    for c_i in range(1, len(bb_headers) + 1):
        c = ws_bb.cell(btr, c_i)
        c.fill = PatternFill("solid", fgColor=TOTAL_BG)
        c.border = TOTAL_BORDER
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=TEAL_HEADER)
        if c_i in (7, 10):
            c.alignment = Alignment(horizontal="right", vertical="center")

    bvr = btr + 1
    ws_bb.row_dimensions[bvr].height = 20
    ws_bb.cell(bvr, 9, "Incl. 24% VAT:").alignment = Alignment(horizontal="right", vertical="center")
    ws_bb.cell(bvr, 9).font = Font(name=FONT_FAMILY, size=9, bold=True, color=TEAL_HEADER)
    c_bv = ws_bb.cell(bvr, 10, f"=J{btr}*(1+Summary!$C$10)")
    c_bv.number_format = "€#,##0.00"
    c_bv.font = Font(name=FONT_FAMILY, size=10, bold=True, color=TEAL_HEADER)
    c_bv.alignment = Alignment(horizontal="right", vertical="center")
    ws_bb.cell(bvr, 13, "Separate supplier: Forelli 6, 10621 Tallinn (balticbolt@balticbolt.ee). Broken packs allowed online; B2B quotes may enforce PU=S boxes.").font = Font(name=FONT_FAMILY, size=8.5, italic=True, color="475569")

    bb_widths = [18, 10, 6, 18, 11, 7, 12, 11, 11, 12, 9, 7, 50]
    for c_i, w in enumerate(bb_widths, 1):
        ws_bb.column_dimensions[get_column_letter(c_i)].width = w
    ws_bb.freeze_panes = "A2"
    ws_bb.auto_filter.ref = f"A1:M{btr-1}"

    # ============================================================
    # TAB 5: Email Draft (EN + EE — strictly POLT24)
    # ============================================================
    ws_em = wb.create_sheet("Email Draft")
    setup_print(ws_em, landscape=False)
    ws_em.column_dimensions["A"].width = 2
    ws_em.column_dimensions["B"].width = 16
    ws_em.column_dimensions["C"].width = 88
    ws_em.column_dimensions["D"].width = 2

    ws_em.merge_cells("B2:C2")
    ws_em["B2"] = "POLT24 Comprehensive Bulk Discount Email Drafts (English & Estonian)"
    ws_em["B2"].font = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
    ws_em["B2"].fill = PatternFill("solid", fgColor=NAVY)
    ws_em["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_em.row_dimensions[2].height = 32

    n_skus = len(main_items)
    n_pcs = sum(it["qty"] for it in main_items)
    ws_em["B4"] = "To:"
    ws_em["C4"] = "info@polt24.ee"
    ws_em["B5"] = "Attachment:"
    ws_em["C5"] = f"POLT24_Robotics_RFQ_Comprehensive.xlsx  (tab 'Order List' — {n_skus} SKUs / {n_pcs:,} pcs)"
    for rr in (4, 5):
        ws_em[f"B{rr}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        ws_em[f"B{rr}"].fill = PatternFill("solid", fgColor=SUBHEADER)
        ws_em[f"B{rr}"].border = CELL_BORDER
        ws_em[f"C{rr}"].font = Font(name=FONT_FAMILY, size=10, color="1E293B")
        ws_em[f"C{rr}"].border = CELL_BORDER
        ws_em.row_dimensions[rr].height = 20

    en_subject = f"Bulk Discount Request: M2–M5 Fasteners, Square Nuts & Heat-Set Inserts ({n_skus} SKUs / {n_pcs:,} pcs)"
    en_body = (
        "Hello POLT24 team,\n\n"
        f"We are stocking a robotics workshop and would like to request a bulk/bundle quote for the "
        f"{n_skus} SKUs ({n_pcs:,} pcs total, M2–M5 fasteners, DIN 562/557 square nuts, and brass heat-set inserts) "
        "listed in the attached spreadsheet (tab 'Order List').\n\n"
        "A few quick notes:\n"
        "1. Pricing: Please share your best discounted prices (€/100 pcs excl. VAT) in column O.\n"
        "2. Washers: We noticed DIN 125 M4 is currently out of stock and larger/wide-OD washers (DIN 9021 / ISO 7093) "
        "or spring washers (DIN 127) are not listed online — please let us know if you can supply DIN 125 M4 or wide/fender washers on request.\n"
        "3. Low-stock items: A few A2 items currently show less than our target quantity online "
        "(marked 'LOW STOCK' in column L). We are not in a rush, so restock ETAs or the in-stock alternatives in column R are welcome.\n"
        "4. Invoice / delivery: Please confirm VAT invoice availability and shipping/pickup options in Tallinn.\n\n"
        "Thank you in advance!\n"
        "[Your Name]\n"
        "[Phone / Workshop or Company Name]"
    )
    ee_subject = f"Hinnapäring: M2–M5 kinnitusvahendid, nelikantmutrid ja keermesisendid ({n_skus} rida / {n_pcs:,} tk)"
    ee_body = (
        "Tere, POLT24 meeskond!\n\n"
        f"Varustame robootikatöökoda ning soovime küsida komplekttellimuse sooduspakkumist lisatud tabelis "
        f"(leht 'Order List') toodud {n_skus} tootele (kokku {n_pcs:,} tk: M2–M5 poldid-mutrid-seibid, DIN 562/557 nelikantmutrid ja messingist keermesisendid).\n\n"
        "Lisamärkused:\n"
        "1. Hinnad: Palume võimalusel märkida soodushinnad (€/100 tk KM-ta) veergu O.\n"
        "2. Seibid: E-poes on DIN 125 M4 hetkel otsas ning laiu seibe (DIN 9021 / ISO 7093) või vedruseibe (DIN 127) ei leidnud — "
        "palun andke teada, kas saate pakkuda DIN 125 M4 või laiema läbimõõduga seibe eritellimusena.\n"
        "3. Väikese laoseisuga read: Mõnel A2 tootel on e-poes hetkel vähem laos kui soovitud kogus "
        "(märgitud 'LOW STOCK' veerus L). Meil ei ole kiiret — palume märkida tarneaeg või pakkuda veerus R toodud alternatiiv.\n"
        "4. Arve ja tarne: Palume kinnitada käibemaksuga arve ning tarne/järeletulemise tingimused Tallinnas.\n\n"
        "Ette tänades,\n"
        "[Teie nimi]\n"
        "[Telefon / Töökoda või ettevõte]"
    )

    for start_r, header, subj, body, body_h in [
        (7, "ENGLISH DRAFT", en_subject, en_body, 235),
        (11, "ESTONIAN DRAFT (EESTI KEELES)", ee_subject, ee_body, 225),
    ]:
        ws_em.merge_cells(f"B{start_r}:C{start_r}")
        ws_em[f"B{start_r}"] = header
        ws_em[f"B{start_r}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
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

    p24_tot = sum(it["unit_100"] * it["qty"] / 100.0 for it in main_items)
    p24_pcs = sum(it["qty"] for it in main_items)
    p24_low = sum(1 for it in main_items if it["stock"] < it["qty"])
    p24_flag = sum(1 for it in main_items if it["over_ceil"])
    bb_tot = sum(it["unit_100"] * it["qty"] / 100.0 for it in bb_washers)
    bb_pcs = sum(it["qty"] for it in bb_washers)
    print(f"[CACHE] Captured {cache_date} (age={cache_age}d)")
    print(f"Saved {OUT_XLSX}:")
    print(f"  POLT24 Order List: {len(main_items)} SKUs, {p24_pcs:,} pcs, €{p24_tot:.2f} excl. / €{p24_tot*(1+VAT_RATE):.2f} incl. VAT")
    print(f"  Low-stock SKUs: {p24_low} | Flagged >€0.05/pc: {p24_flag}")
    print(f"  Optional Extras (POLT24): {len(extras)} SKUs")
    print(f"  Tallinn Washer Add-On (BB): {len(bb_washers)} SKUs, {bb_pcs:,} pcs, €{bb_tot:.2f} excl. / €{bb_tot*(1+VAT_RATE):.2f} incl. VAT")


if __name__ == "__main__":
    build()
