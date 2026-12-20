"""Build output/POLT24_Robotics_RFQ_Tiers.xlsx — a single workbook containing
three POLT24 robotics workshop RFQ tiers side by side:
  - Lean          (core M2–M4, strictly <= €0.05/pc, zero BTN+CAP overlap)
  - Middle        (sweet spot: fills M2/M2.5/M3/M4 gaps + M5 starter + square nuts)
  - Comprehensive (full high-value M2–M5 + M6 nylocs + square nuts)

Plus:
  - Summary               (live side-by-side comparison across all 3 tiers)
  - Optional Extras       (remaining in-stock POLT24 SKUs)
  - Tallinn Washer Add-On (Baltic Bolt Forelli 6 — wide/fender, spring, PA, & M4 gap)
  - Email Draft           (EN & EE templates for POLT24)

Constraints honored:
  - ZERO heat-set inserts (user already owns them).
  - ZERO BTN+CAP overlap at the same (size, length) unless split 100/100 at
    similar price (<= €1.05/100 apart).
  - Strictly reads from ./cache/. Never overwrites source/ or earlier outputs.
"""

from __future__ import annotations

import argparse
import json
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
OUT_XLSX = OUTPUT_DIR / "POLT24_Robotics_RFQ_Tiers.xlsx"

P24_DETAILS_JSON = CACHE_DIR / "polt24_product_details.json"
P24_EXTRA_JSON = CACHE_DIR / "polt24_extra_categories.json"
BB_CATALOG_JSON = CACHE_DIR / "bb_catalog_items.json"
MANIFEST_JSONL = CACHE_DIR / "manifest.jsonl"

# Centralized Estonia VAT rate (2026)
VAT_RATE = 0.24
UNIT_COST_CEILING_M24 = 0.05  # default €/pc excl. VAT for M2–M4

# Palette
NAVY = "1F3A5F"
HEADER_BLUE = "2C5282"
SLATE_MID = "334155"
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

CAT_LIST = ["Countersunk", "Button Head", "Socket Cap", "Flat Washer", "Hex Nut", "Nyloc Nut", "Square Nut"]
CAT_ORD = {c: i for i, c in enumerate(CAT_LIST)}
SZ_ORD = {"M2": 0, "M2.5": 1, "M3": 2, "M4": 3, "M5": 4, "M6": 5, "M8": 6}
CAT_TAG_FILL = {
    "Countersunk": PatternFill("solid", fgColor="E0F2FE"),
    "Button Head": PatternFill("solid", fgColor="EDE9FE"),
    "Socket Cap": PatternFill("solid", fgColor="DBEAFE"),
    "Flat Washer": PatternFill("solid", fgColor="ECFDF5"),
    "Hex Nut": PatternFill("solid", fgColor="ECFDF5"),
    "Nyloc Nut": PatternFill("solid", fgColor="ECFDF5"),
    "Square Nut": PatternFill("solid", fgColor="FEF9C3"),
}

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
    ("DIN 127", "M2"): "split spring",
    ("DIN 127", "M2.5"): "split spring",
    ("DIN 127", "M3"): "split spring",
    ("DIN 127", "M4"): "split spring",
    ("DIN 127", "M5"): "split spring",
    ("DIN 127", "M6"): "split spring",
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
    return float(m.group(1).replace(",", ".")) if m else None


def safe_int(v: Any) -> int:
    try:
        return int(float(v)) if v not in (None, "") else 0
    except (ValueError, TypeError):
        return 0


def infer_grade(sku: str) -> str:
    s = sku.upper()
    for g in ("A2", "A4", "12.9", "10.9", "8.8"):
        if g in s:
            return g
    return "ZN" if "ZN" in s else ""


def load_p24_catalog() -> dict[str, dict[str, Any]]:
    by_sku: dict[str, dict[str, Any]] = {}
    for src in (P24_DETAILS_JSON, P24_EXTRA_JSON):
        if not src.exists():
            continue
        for p in json.loads(src.read_text(encoding="utf-8")):
            sku = (p.get("sku") or "").strip()
            if not sku:
                continue
            if "THR-INS" in sku.upper() or "threaded-inserts" in (p.get("url") or ""):
                continue  # User already owns heat-set inserts
            gross = parse_gross_100(p.get("unitPriceText"))
            excl = round(gross / (1.0 + VAT_RATE), 2) if gross is not None else None
            by_sku[sku] = {
                "sku": sku,
                "title": p.get("title") or "",
                "url": p.get("url") or "",
                "stock": safe_int(p.get("stockQty")),
                "price_100_gross": gross,
                "price_100_excl": excl,
                "grade": infer_grade(sku),
            }
    return by_sku


def p24_sku_key(sku: str) -> tuple[str, str, float | None] | None:
    """Parse POLT24 SKU into (std_prefix, size, length_or_None) for same-spec grade comparison."""
    m = re.match(
        r"^(ISO7380-1|912|10642|DIN125|934|985|562|557|DIN557)(?:-A)?-M(\d+(?:\.\d+)?)(?:X(\d+(?:\.\d+)?))?-",
        sku.strip().upper(),
    )
    if not m:
        return None
    std = m.group(1).replace("DIN557", "557")
    return std, f"M{m.group(2)}", float(m.group(3)) if m.group(3) else None


def resolve_specs(
    cat: dict[str, dict[str, Any]],
    prefix: str,
    specs: list[tuple[str, str, str, float | None, str, int, str, str]],
) -> list[dict[str, Any]]:
    """Convert raw SKU specs into enriched dicts verified against ./cache/.
    Automatically compares all in-stock grades (including A2, A4, 10.9, 12.9, 8.8)
    for the exact same (standard, size, length) and picks the cheapest option
    (breaking equal-price ties in favor of non-A4, then higher stock).
    """
    by_spec_key: dict[tuple[str, str, float | None], list[dict[str, Any]]] = defaultdict(list)
    for rec in cat.values():
        k = p24_sku_key(rec["sku"])
        if k and rec["price_100_excl"] is not None and rec["stock"] > 0:
            by_spec_key[k].append(rec)

    def grade_tie_rank(g: str) -> int:
        # On equal price, prefer A2 / 10.9 / 8.8 / ZN over A4 and 12.9
        return {"A2": 0, "8.8": 0, "10.9": 0, "ZN": 0, "12.9": 1, "A4": 1}.get(g, 2)

    # Assert no unjustified BTN+CAP overlap on the same (size, length)
    heads_by_sl: dict[tuple[str, float], list[tuple[str, int, float]]] = defaultdict(list)
    items: list[dict[str, Any]] = []
    for idx, (category, std, sz, ln, sku, qty, drive, note) in enumerate(specs, start=1):
        p = cat.get(sku)
        if not p or p["price_100_excl"] is None:
            raise ValueError(f"Missing/unpriced SKU in cache: {sku}")
        if p["stock"] <= 0:
            raise ValueError(f"SKU is OOS in cache: {sku}")
        if "THR-INS" in sku.upper():
            raise ValueError(f"Heat-set inserts excluded per user request: {sku}")

        # Auto-compare all in-stock grades for the exact same (std, size, length)
        orig_p = p
        spec_key = p24_sku_key(sku)
        if spec_key and spec_key in by_spec_key:
            cands = sorted(
                by_spec_key[spec_key],
                key=lambda x: (x["price_100_excl"], grade_tie_rank(x["grade"]), -x["stock"]),
            )
            best = cands[0]
            if best["sku"] != orig_p["sku"] and best["price_100_excl"] < orig_p["price_100_excl"]:
                p = best
                swap_note = f"[Auto-picked cheaper {p['grade']} vs {orig_p['sku']} €{orig_p['price_100_excl']:.2f}]"
                if p["stock"] < qty and orig_p["stock"] >= qty:
                    swap_note += f" Low stock ({p['stock']}); in-stock alt: {orig_p['sku']} ({orig_p['stock']} pcs)"
                # Drop stale warnings tied to the replaced SKU (old low-stock, >€0.05/pc, black oxide)
                if p["price_100_excl"] <= UNIT_COST_CEILING_M24 * 100.0:
                    note = re.sub(r";?\s*>€0\.05/pc\s*(\([^)]*\))?", "", note).strip(" ;")
                note = re.sub(r"Low stock \(\d+\);?\s*", "", note).strip(" ;")
                note = re.sub(r"\s*\(12\.9 black oxide\)", "", note).strip(" ;")
                note = f"{swap_note} {note}".strip()
        if p["grade"] == "A4" and "[A4" not in note and "A4" not in note:
            note = f"[A4 marine-grade] {note}".strip()

        if category in ("Button Head", "Socket Cap") and ln is not None:
            heads_by_sl[(sz, float(ln))].append((category, qty, p["price_100_excl"]))
        items.append({
            "id": f"{prefix}-{idx:02d}",
            "cat": category,
            "std": std,
            "sz": sz,
            "ln": ln,
            "sku": p["sku"],
            "grade": p["grade"],
            "drive": drive,
            "qty": qty,
            "stock": p["stock"],
            "unit_100": p["price_100_excl"],
            "url": p["url"],
            "note": note,
            "over_ceil": p["price_100_excl"] > UNIT_COST_CEILING_M24 * 100.0,
        })

    # Verify BTN+CAP overlap rule: only allowed if split <= 100 pcs each & price diff <= €1.05/100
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


def build_tiers(cat: dict[str, dict[str, Any]]) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    """Build Lean, Middle, and Comprehensive tiers with zero heat-set inserts
    and strict head-overlap discipline.
    """
    # ------------------------------------------------------------
    # TIER 1: LEAN (Core M2–M4, strictly <= €0.05/pc, zero BTN+CAP overlap)
    # ------------------------------------------------------------
    lean_specs = [
        # Countersunk ISO 10642
        ("Countersunk", "ISO 10642", "M2", 6, "10642-M2X6-10.9", 200, "HEX", "Only M2 CSK in stock (10.9 black oxide)"),
        ("Countersunk", "ISO 10642", "M3", 5, "10642-M3X5-A2", 100, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 6, "10642-M3X6-A2", 200, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 8, "10642-M3X8-A2", 250, "HEX", "Low stock (70); alt: 10642-M3X8-10.9 (400 pcs)"),
        ("Countersunk", "ISO 10642", "M3", 10, "10642-M3X10-A2", 250, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 12, "10642-M3X12-A2", 250, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 16, "10642-M3X16-A2", 200, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 20, "10642-M3X20-A2", 200, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 25, "10642-M3X25-A2", 100, "HEX", "Low stock (99); alt: 10642-M3X25-10.9 (500 pcs)"),
        ("Countersunk", "ISO 10642", "M3", 30, "10642-M3X30-A2", 100, "HEX", "Alt: 10642-M3X30-10.9 (500 pcs)"),
        # Cheaper of Button / Socket Cap per (size, length) — zero BTN+CAP overlap
        ("Button Head", "ISO 7380-1", "M3", 5, "ISO7380-1-M3X5-A2", 100, "HEX", "Cheaper than M3x5 Cap (€1.08 vs €2.76)"),
        ("Button Head", "ISO 7380-1", "M3", 6, "ISO7380-1-M3X6-A2", 200, "HEX", "Cheaper than Cap"),
        ("Button Head", "ISO 7380-1", "M3", 8, "ISO7380-1-M3X8-A2", 250, "HEX", "Cheaper than Cap"),
        ("Button Head", "ISO 7380-1", "M3", 10, "ISO7380-1-M3X10-A2", 250, "HEX", "Very low stock (2); in-stock alt: 912-M3X10-A2 (1,526 pcs, €2.88)"),
        ("Button Head", "ISO 7380-1", "M3", 12, "ISO7380-1-M3X12-A2", 250, "HEX", "Low stock (75); in-stock alt: 912-M3X12-A2 (794 pcs, €2.68)"),
        ("Button Head", "ISO 7380-1", "M3", 16, "ISO7380-1-M3X16-A2", 200, "HEX", "Low stock (63); in-stock alt: 912-M3X16-A2 (680 pcs, €3.00)"),
        ("Button Head", "ISO 7380-1", "M3", 20, "ISO7380-1-M3X20-A2", 200, "HEX", "Cheaper than Cap"),
        ("Button Head", "ISO 7380-1", "M3", 25, "ISO7380-1-M3X25-A2", 200, "HEX", "Cheaper than M3x25 Cap (€3.24 vs €4.08)"),
        ("Button Head", "ISO 7380-1", "M4", 6, "ISO7380-1-M4X6-A2", 150, "HEX", "Handy short M4 for thin brackets"),
        ("Button Head", "ISO 7380-1", "M4", 8, "ISO7380-1-M4X8-A2", 200, "HEX", ""),
        ("Button Head", "ISO 7380-1", "M4", 10, "ISO7380-1-M4X10-10.9", 200, "HEX", "10.9 black oxide"),
        ("Button Head", "ISO 7380-1", "M4", 12, "ISO7380-1-M4X12-A2", 200, "HEX", "Low stock (64); alt: ISO7380-1-M4X12-10.9 (390 pcs)"),
        ("Button Head", "ISO 7380-1", "M4", 16, "ISO7380-1-M4X16-10.9", 200, "HEX", "Alt A2: ISO7380-1-M4X16-A2 (300 pcs)"),
        ("Button Head", "ISO 7380-1", "M4", 20, "ISO7380-1-M4X20-10.9", 200, "HEX", "Alt A2: ISO7380-1-M4X20-A2 (100 pcs)"),
        # Socket Cap (sizes/lengths with no Button Head)
        ("Socket Cap", "DIN 912", "M2", 5, "912-M2X5-A2", 100, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2", 6, "912-M2X6-A2", 200, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2", 8, "912-M2X8-A2", 200, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2", 10, "912-M2X10-A2", 200, "HEX", "Low stock (160); alt: 912-M2X10-12.9 (198 pcs)"),
        ("Socket Cap", "DIN 912", "M2.5", 5, "912-M2.5X5-A2", 100, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2.5", 6, "912-M2.5X6-A2", 200, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2.5", 8, "912-M2.5X8-A2", 200, "HEX", "Low stock (98); alt: 912-M2.5X8-12.9 (198 pcs)"),
        ("Socket Cap", "DIN 912", "M2.5", 12, "912-M2.5X12-A2", 200, "HEX", "Low stock (100); alt: 912-M2.5X12-12.9 (398 pcs)"),
        # Washers & Nuts
        ("Flat Washer", "DIN 125", "M2", None, "DIN125-M2-A2", 250, "—", "2.2×5×0.3 mm · Low stock (39)"),
        ("Flat Washer", "DIN 125", "M2.5", None, "DIN125-M2.5-A2", 250, "—", "2.7×6×0.5 mm · Low stock (76)"),
        ("Flat Washer", "DIN 125", "M3", None, "DIN125-M3-A2", 300, "—", "3.2×7×0.5 mm · Deep stock"),
        ("Hex Nut", "DIN 934", "M2", None, "934-M2-A2", 250, "—", ""),
        ("Hex Nut", "DIN 934", "M3", None, "934-M3-A2", 250, "—", "Low stock (62); alt: 934-M3-8.8 (2,340 pcs)"),
        ("Hex Nut", "DIN 934", "M4", None, "934-M4-A2", 200, "—", ""),
        ("Nyloc Nut", "DIN 985", "M3", None, "985-M3-A2", 250, "—", "Nylon softens near hot motors/heaters"),
        ("Nyloc Nut", "DIN 985", "M4", None, "985-M4-A2", 200, "—", "Nylon softens near hot motors/heaters"),
    ]

    # ------------------------------------------------------------
    # TIER 2: MIDDLE (Sweet spot! No BTN+CAP waste, fills length gaps +
    # M5 starter + DIN 125 M5 + DIN 985 M5 + square nuts)
    # ------------------------------------------------------------
    middle_specs = [
        # Countersunk ISO 10642 (adds 4, 14, 18, 35 mm!)
        ("Countersunk", "ISO 10642", "M2", 6, "10642-M2X6-10.9", 200, "HEX", "Only M2 CSK in stock (10.9 black oxide)"),
        ("Countersunk", "ISO 10642", "M3", 4, "10642-M3X4-A2", 100, "HEX", "Added short M3 CSK"),
        ("Countersunk", "ISO 10642", "M3", 5, "10642-M3X5-A2", 100, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 6, "10642-M3X6-A2", 200, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 8, "10642-M3X8-A2", 250, "HEX", "Low stock (70); alt: 10642-M3X8-10.9 (400 pcs)"),
        ("Countersunk", "ISO 10642", "M3", 10, "10642-M3X10-A2", 250, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 12, "10642-M3X12-A2", 250, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 14, "10642-M3X14-A2", 100, "HEX", "Added intermediate 14 mm CSK"),
        ("Countersunk", "ISO 10642", "M3", 16, "10642-M3X16-A2", 200, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 18, "10642-M3X18-A2", 100, "HEX", "Added intermediate 18 mm CSK"),
        ("Countersunk", "ISO 10642", "M3", 20, "10642-M3X20-A2", 200, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 25, "10642-M3X25-A2", 100, "HEX", "Low stock (99); alt: 10642-M3X25-10.9 (500 pcs)"),
        ("Countersunk", "ISO 10642", "M3", 30, "10642-M3X30-A2", 100, "HEX", "Alt: 10642-M3X30-10.9 (500 pcs)"),
        ("Countersunk", "ISO 10642", "M3", 35, "10642-M3X35-A2", 100, "HEX", "Added long 35 mm CSK (great value vs Cap)"),
        # Button / Socket Cap (one head per length — except M3x8 split 100/100 @ €0.42 diff!)
        ("Button Head", "ISO 7380-1", "M3", 5, "ISO7380-1-M3X5-A2", 150, "HEX", "Cheaper than Cap (€1.08 vs €2.76)"),
        ("Button Head", "ISO 7380-1", "M3", 6, "ISO7380-1-M3X6-A2", 200, "HEX", "Cheaper than Cap (€1.29 vs €2.36)"),
        ("Button Head", "ISO 7380-1", "M3", 8, "ISO7380-1-M3X8-A2", 100, "HEX", "[SPLIT 100/100] Paired w/ M3x8 Cap (€1.86 vs €2.28)"),
        ("Socket Cap", "DIN 912", "M3", 8, "912-M3X8-A2", 100, "HEX", "[SPLIT 100/100] Paired w/ M3x8 Button (4,735 stk)"),
        ("Socket Cap", "DIN 912", "M3", 10, "912-M3X10-A2", 250, "HEX", "Chosen over Button (BTN only 2 in stock!)"),
        ("Socket Cap", "DIN 912", "M3", 12, "912-M3X12-A2", 250, "HEX", "Chosen over Button (BTN only 75 in stock!)"),
        ("Socket Cap", "DIN 912", "M3", 16, "912-M3X16-A2", 200, "HEX", "Chosen over Button (BTN only 63 in stock!)"),
        ("Button Head", "ISO 7380-1", "M3", 20, "ISO7380-1-M3X20-A2", 200, "HEX", "Cheaper than Cap (€2.31 vs €3.64)"),
        ("Button Head", "ISO 7380-1", "M3", 25, "ISO7380-1-M3X25-A2", 200, "HEX", "Cheaper than Cap (€3.24 vs €4.08)"),
        ("Socket Cap", "DIN 912", "M3", 30, "912-M3X30-A2", 100, "HEX", "Cheaper than Button 10.9 & stainless A2"),
        # M4 full range (Button Head — only M4 head stocked at POLT24)
        ("Button Head", "ISO 7380-1", "M4", 6, "ISO7380-1-M4X6-A2", 150, "HEX", "Thin bracket / panel M4"),
        ("Button Head", "ISO 7380-1", "M4", 8, "ISO7380-1-M4X8-A2", 200, "HEX", ""),
        ("Button Head", "ISO 7380-1", "M4", 10, "ISO7380-1-M4X10-10.9", 200, "HEX", "10.9 black oxide"),
        ("Button Head", "ISO 7380-1", "M4", 12, "ISO7380-1-M4X12-A2", 200, "HEX", "Low stock (64); alt: ISO7380-1-M4X12-10.9 (390 pcs)"),
        ("Button Head", "ISO 7380-1", "M4", 16, "ISO7380-1-M4X16-10.9", 200, "HEX", "Alt A2: ISO7380-1-M4X16-A2 (300 pcs)"),
        ("Button Head", "ISO 7380-1", "M4", 20, "ISO7380-1-M4X20-10.9", 200, "HEX", "Alt A2: ISO7380-1-M4X20-A2 (100 pcs)"),
        ("Button Head", "ISO 7380-1", "M4", 25, "ISO7380-1-M4X25-10.9", 100, "HEX", "Long M4; >€0.05/pc (flagged)"),
        # M2 expanded
        ("Socket Cap", "DIN 912", "M2", 5, "912-M2X5-A2", 150, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2", 6, "912-M2X6-A2", 200, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2", 8, "912-M2X8-A2", 200, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2", 10, "912-M2X10-A2", 200, "HEX", "Low stock (160); alt: 912-M2X10-12.9 (198 pcs)"),
        ("Socket Cap", "DIN 912", "M2", 16, "912-M2X16-A2", 100, "HEX", "Added long M2; >€0.05/pc (flagged)"),
        # M2.5 expanded (hidden gems 4 & 14 mm!)
        ("Socket Cap", "DIN 912", "M2.5", 4, "912-M2.5X4-A2", 100, "HEX", "Added ultra-short M2.5 (€2.40/100!)"),
        ("Socket Cap", "DIN 912", "M2.5", 5, "912-M2.5X5-A2", 100, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2.5", 6, "912-M2.5X6-A2", 200, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2.5", 8, "912-M2.5X8-A2", 200, "HEX", "Low stock (98); alt: 912-M2.5X8-12.9 (198 pcs)"),
        ("Socket Cap", "DIN 912", "M2.5", 12, "912-M2.5X12-A2", 200, "HEX", "Low stock (100); alt: 912-M2.5X12-12.9 (398 pcs)"),
        ("Socket Cap", "DIN 912", "M2.5", 14, "912-M2.5X14-A2", 100, "HEX", "Added hidden-gem 14 mm M2.5 (€2.97/100!)"),
        # M5 starter (cheaper head per length — ZERO BTN+CAP overlap!)
        ("Button Head", "ISO 7380-1", "M5", 8, "ISO7380-1-M5X8-A2", 100, "HEX", "M5 extrusion/panel starter (cheaper than Cap)"),
        ("Socket Cap", "DIN 912", "M5", 10, "912-M5X10-A2", 100, "HEX", "Cheaper than Button (€4.24 vs €4.80)"),
        ("Button Head", "ISO 7380-1", "M5", 12, "ISO7380-1-M5X12-10.9", 100, "HEX", "Cheaper than Cap (€4.52 vs €5.20)"),
        ("Button Head", "ISO 7380-1", "M5", 16, "ISO7380-1-M5X16-A2", 100, "HEX", "Cheaper than Cap; >€0.05/pc (normal for M5)"),
        ("Button Head", "ISO 7380-1", "M5", 20, "ISO7380-1-M5X20-10.9", 100, "HEX", "Cheaper than Cap; >€0.05/pc (normal for M5)"),
        # Washers (all POLT24 non-A4 DIN 125 in stock)
        ("Flat Washer", "DIN 125", "M2", None, "DIN125-M2-A2", 250, "—", "2.2×5×0.3 mm · Low stock (39)"),
        ("Flat Washer", "DIN 125", "M2.5", None, "DIN125-M2.5-A2", 250, "—", "2.7×6×0.5 mm · Low stock (76)"),
        ("Flat Washer", "DIN 125", "M3", None, "DIN125-M3-A2", 400, "—", "3.2×7×0.5 mm · Deep stock"),
        ("Flat Washer", "DIN 125", "M5", None, "DIN125-M5-A2", 200, "—", "5.3×10×1.0 mm · Added M5 washer (M4 OOS)"),
        # Hex, Nyloc & Square Nuts
        ("Hex Nut", "DIN 934", "M2", None, "934-M2-A2", 250, "—", ""),
        ("Hex Nut", "DIN 934", "M3", None, "934-M3-A2", 250, "—", "Low stock (62); alt: 934-M3-8.8 (2,340 pcs)"),
        ("Hex Nut", "DIN 934", "M4", None, "934-M4-A2", 200, "—", ""),
        ("Nyloc Nut", "DIN 985", "M3", None, "985-M3-A2", 250, "—", "Nylon softens near hot motors/heaters"),
        ("Nyloc Nut", "DIN 985", "M4", None, "985-M4-A2", 200, "—", "Nylon softens near hot motors/heaters"),
        ("Nyloc Nut", "DIN 985", "M5", None, "985-M5-A2", 150, "—", "Added M5 lock nut"),
        ("Square Nut", "DIN 562", "M3", None, "562-M3-A2", 150, "—", "Thin square nut — 3D-printed captive pockets"),
        ("Square Nut", "DIN 562", "M4", None, "562-M4-A2", 100, "—", "Thin square nut — tight slots/rails"),
        ("Square Nut", "DIN 557", "M4", None, "557-M4-A2", 100, "—", "Standard square nut (2020/3030 rail friendly)"),
    ]

    # ------------------------------------------------------------
    # TIER 3: COMPREHENSIVE (Broadest high-value M2–M5 + M6 nylocs,
    # ZERO heat-set inserts, BTN+CAP only split 100/100 where close!)
    # ------------------------------------------------------------
    comp_specs = [
        # Countersunk ISO 10642 (complete M2–M3 range)
        ("Countersunk", "ISO 10642", "M2", 6, "10642-M2X6-10.9", 200, "HEX", "Only M2 CSK in stock (10.9 black oxide)"),
        ("Countersunk", "ISO 10642", "M3", 4, "10642-M3X4-A2", 100, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 5, "10642-M3X5-A2", 100, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 6, "10642-M3X6-A2", 200, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 8, "10642-M3X8-A2", 250, "HEX", "Low stock (70); alt: 10642-M3X8-10.9 (400 pcs)"),
        ("Countersunk", "ISO 10642", "M3", 10, "10642-M3X10-A2", 250, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 12, "10642-M3X12-A2", 250, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 14, "10642-M3X14-A2", 150, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 16, "10642-M3X16-A2", 250, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 18, "10642-M3X18-A2", 150, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 20, "10642-M3X20-A2", 200, "HEX", ""),
        ("Countersunk", "ISO 10642", "M3", 25, "10642-M3X25-A2", 100, "HEX", "Low stock (99); alt: 10642-M3X25-10.9 (500 pcs)"),
        ("Countersunk", "ISO 10642", "M3", 30, "10642-M3X30-A2", 100, "HEX", "Alt: 10642-M3X30-10.9 (500 pcs)"),
        ("Countersunk", "ISO 10642", "M3", 35, "10642-M3X35-A2", 100, "HEX", ""),
        # M3 Button/Cap (only split 100/100 on M3x8 & M3x25 where prices are close!)
        ("Socket Cap", "DIN 912", "M3", 4, "912-M3X4-A2", 100, "HEX", "Ultra-short M3 Cap (no Button exists)"),
        ("Button Head", "ISO 7380-1", "M3", 5, "ISO7380-1-M3X5-A2", 200, "HEX", "2.6× cheaper than Cap"),
        ("Button Head", "ISO 7380-1", "M3", 6, "ISO7380-1-M3X6-A2", 200, "HEX", "1.8× cheaper than Cap"),
        ("Button Head", "ISO 7380-1", "M3", 8, "ISO7380-1-M3X8-A2", 100, "HEX", "[SPLIT 100/100] Paired w/ M3x8 Cap (€1.86 vs €2.28)"),
        ("Socket Cap", "DIN 912", "M3", 8, "912-M3X8-A2", 100, "HEX", "[SPLIT 100/100] Paired w/ M3x8 Button (4,735 stk)"),
        ("Socket Cap", "DIN 912", "M3", 10, "912-M3X10-A2", 250, "HEX", "In-stock pick (BTN only 2 pcs)"),
        ("Socket Cap", "DIN 912", "M3", 12, "912-M3X12-A2", 250, "HEX", "In-stock pick (BTN only 75 pcs)"),
        ("Socket Cap", "DIN 912", "M3", 14, "912-M3X14-12.9", 100, "HEX", "Intermediate length; >€0.05/pc (12.9 black oxide)"),
        ("Socket Cap", "DIN 912", "M3", 16, "912-M3X16-A2", 250, "HEX", "In-stock pick (BTN only 63 pcs)"),
        ("Socket Cap", "DIN 912", "M3", 18, "912-M3X18-A2", 100, "HEX", "Intermediate length for 3D prints"),
        ("Button Head", "ISO 7380-1", "M3", 20, "ISO7380-1-M3X20-A2", 200, "HEX", "Cheaper than Cap (€2.31 vs €3.64)"),
        ("Socket Cap", "DIN 912", "M3", 22, "912-M3X22-A2", 100, "HEX", "Only M3x22 head; >€0.05/pc (flagged)"),
        ("Button Head", "ISO 7380-1", "M3", 25, "ISO7380-1-M3X25-A2", 100, "HEX", "[SPLIT 100/100] Paired w/ M3x25 Cap (€3.24 vs €4.08)"),
        ("Socket Cap", "DIN 912", "M3", 25, "912-M3X25-A2", 100, "HEX", "[SPLIT 100/100] Paired w/ M3x25 Button (1,796 stk)"),
        ("Socket Cap", "DIN 912", "M3", 30, "912-M3X30-A2", 150, "HEX", "Cheaper than Button 10.9 & A2; >€0.05/pc"),
        ("Socket Cap", "DIN 912", "M3", 35, "912-M3X35-A2", 100, "HEX", "A2 stainless (>€0.05/pc — close to 10.9 BTN)"),
        ("Socket Cap", "DIN 912", "M3", 40, "912-M3X40-A2", 50, "HEX", "Exact stock (50 pcs); >€0.05/pc (alt: BTN 10.9)"),
        ("Socket Cap", "DIN 912", "M3", 45, "912-M3X45-A2", 100, "HEX", "Extra-long M3; >€0.05/pc (flagged)"),
        # M4 complete range (Button Head — only M4 head at POLT24)
        ("Button Head", "ISO 7380-1", "M4", 6, "ISO7380-1-M4X6-A2", 200, "HEX", ""),
        ("Button Head", "ISO 7380-1", "M4", 8, "ISO7380-1-M4X8-A2", 200, "HEX", ""),
        ("Button Head", "ISO 7380-1", "M4", 10, "ISO7380-1-M4X10-10.9", 200, "HEX", "10.9 black oxide"),
        ("Button Head", "ISO 7380-1", "M4", 12, "ISO7380-1-M4X12-A2", 200, "HEX", "Low stock (64); alt: ISO7380-1-M4X12-10.9 (390 pcs)"),
        ("Button Head", "ISO 7380-1", "M4", 16, "ISO7380-1-M4X16-10.9", 200, "HEX", "Alt A2: ISO7380-1-M4X16-A2 (300 pcs)"),
        ("Button Head", "ISO 7380-1", "M4", 20, "ISO7380-1-M4X20-10.9", 200, "HEX", "Alt A2: ISO7380-1-M4X20-A2 (100 pcs)"),
        ("Button Head", "ISO 7380-1", "M4", 25, "ISO7380-1-M4X25-10.9", 150, "HEX", "Long M4; >€0.05/pc (flagged)"),
        # M2 complete range (3–20 mm)
        ("Socket Cap", "DIN 912", "M2", 3, "912-M2X3-A2", 100, "HEX", "Ultra-short M2; >€0.05/pc (flagged)"),
        ("Socket Cap", "DIN 912", "M2", 4, "912-M2X4-A2", 100, "HEX", "Low stock (90); >€0.05/pc (flagged)"),
        ("Socket Cap", "DIN 912", "M2", 5, "912-M2X5-A2", 150, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2", 6, "912-M2X6-A2", 200, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2", 8, "912-M2X8-A2", 200, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2", 10, "912-M2X10-A2", 200, "HEX", "Low stock (160); alt: 912-M2X10-12.9 (198 pcs)"),
        ("Socket Cap", "DIN 912", "M2", 12, "912-M2X12-A2", 100, "HEX", "Long M2; >€0.05/pc (flagged)"),
        ("Socket Cap", "DIN 912", "M2", 16, "912-M2X16-A2", 100, "HEX", "Long M2; >€0.05/pc (flagged)"),
        ("Socket Cap", "DIN 912", "M2", 20, "912-M2X20-A2", 100, "HEX", "Long M2; >€0.05/pc (flagged)"),
        # M2.5 full good-value range (skips pricey €14/100 12.9 x10; x16 uses A4 @ €5.70 vs 12.9 €16.05!)
        ("Socket Cap", "DIN 912", "M2.5", 4, "912-M2.5X4-A2", 100, "HEX", "Ultra-short M2.5 (€2.40/100)"),
        ("Socket Cap", "DIN 912", "M2.5", 5, "912-M2.5X5-A2", 150, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2.5", 6, "912-M2.5X6-A2", 200, "HEX", ""),
        ("Socket Cap", "DIN 912", "M2.5", 8, "912-M2.5X8-A2", 200, "HEX", "Low stock (98); alt: 912-M2.5X8-12.9 (198 pcs)"),
        ("Socket Cap", "DIN 912", "M2.5", 12, "912-M2.5X12-A2", 200, "HEX", "Low stock (100); alt: 912-M2.5X12-12.9 (398 pcs)"),
        ("Socket Cap", "DIN 912", "M2.5", 14, "912-M2.5X14-A2", 100, "HEX", "Hidden-gem 14 mm M2.5 (€2.97/100)"),
        ("Socket Cap", "DIN 912", "M2.5", 16, "912-M2.5X16-A4", 100, "HEX", "A4 marine-grade (€5.70 vs 12.9 €16.05); low stock (80)"),
        ("Socket Cap", "DIN 912", "M2.5", 20, "912-M2.5X20-A2", 100, "HEX", "Pi/standoff stack length; >€0.05/pc"),
        ("Socket Cap", "DIN 912", "M2.5", 25, "912-M2.5X25-A2", 50, "HEX", "Exact stock (50 pcs, €4.08/100!)"),
        # M5 comprehensive (split 100/100 on M5x10 & M5x12 where close; cheaper head elsewhere!)
        ("Socket Cap", "DIN 912", "M5", 6, "912-M5X6-A2", 100, "HEX", "Cheaper than BTN (€5.85 vs €6.16)"),
        ("Button Head", "ISO 7380-1", "M5", 8, "ISO7380-1-M5X8-A2", 100, "HEX", "Cheaper than Cap (€4.56 vs €5.40)"),
        ("Button Head", "ISO 7380-1", "M5", 10, "ISO7380-1-M5X10-A2", 100, "HEX", "[SPLIT 100/100] Paired w/ M5x10 Cap (€4.80 vs €4.24)"),
        ("Socket Cap", "DIN 912", "M5", 10, "912-M5X10-A2", 100, "HEX", "[SPLIT 100/100] Paired w/ M5x10 Button (351 stk)"),
        ("Button Head", "ISO 7380-1", "M5", 12, "ISO7380-1-M5X12-10.9", 100, "HEX", "[SPLIT 100/100] Paired w/ M5x12 Cap (€4.52 vs €5.20)"),
        ("Socket Cap", "DIN 912", "M5", 12, "912-M5X12-A2", 100, "HEX", "[SPLIT 100/100] Paired w/ M5x12 Button (298 stk)"),
        ("Socket Cap", "DIN 912", "M5", 14, "912-M5X14-A2", 100, "HEX", "Only M5x14 head; >€0.05/pc"),
        ("Button Head", "ISO 7380-1", "M5", 16, "ISO7380-1-M5X16-A2", 100, "HEX", "Cheaper than Cap (€5.24 vs €6.76)"),
        ("Button Head", "ISO 7380-1", "M5", 20, "ISO7380-1-M5X20-10.9", 100, "HEX", "Cheaper than Cap (€6.68 vs €7.72)"),
        ("Socket Cap", "DIN 912", "M5", 25, "912-M5X25-A2", 100, "HEX", "Structural M5; >€0.05/pc"),
        ("Button Head", "ISO 7380-1", "M5", 30, "ISO7380-1-M5X30-10.9", 100, "HEX", "Long M5; >€0.05/pc"),
        # Washers (all non-A4 DIN 125 in stock at POLT24)
        ("Flat Washer", "DIN 125", "M2", None, "DIN125-M2-A2", 250, "—", "2.2×5×0.3 mm · Low stock (39)"),
        ("Flat Washer", "DIN 125", "M2.5", None, "DIN125-M2.5-A2", 250, "—", "2.7×6×0.5 mm · Low stock (76)"),
        ("Flat Washer", "DIN 125", "M3", None, "DIN125-M3-A2", 500, "—", "3.2×7×0.5 mm · Deep stock"),
        ("Flat Washer", "DIN 125", "M5", None, "DIN125-M5-A2", 300, "—", "5.3×10×1.0 mm · M4 OOS → see BB tab"),
        # Hex, Nyloc & Square Nuts
        ("Hex Nut", "DIN 934", "M2", None, "934-M2-A2", 250, "—", ""),
        ("Hex Nut", "DIN 934", "M3", None, "934-M3-A2", 250, "—", "Low stock (62); alt: 934-M3-8.8 (2,340 pcs)"),
        ("Hex Nut", "DIN 934", "M4", None, "934-M4-A2", 200, "—", ""),
        ("Nyloc Nut", "DIN 985", "M3", None, "985-M3-A2", 250, "—", "Nylon softens near hot motors/heaters"),
        ("Nyloc Nut", "DIN 985", "M4", None, "985-M4-A2", 200, "—", "Nylon softens near hot motors/heaters"),
        ("Nyloc Nut", "DIN 985", "M5", None, "985-M5-A2", 200, "—", ""),
        ("Nyloc Nut", "DIN 985", "M6", None, "985-M6-A2", 100, "—", "Frame / bracket lock nut"),
        ("Square Nut", "DIN 562", "M3", None, "562-M3-A2", 200, "—", "Thin square nut — 3D-printed captive pockets"),
        ("Square Nut", "DIN 562", "M4", None, "562-M4-A2", 150, "—", "Thin square nut — tight slots/rails"),
        ("Square Nut", "DIN 557", "M4", None, "557-M4-A2", 100, "—", "Standard square nut (2020/3030 rail friendly)"),
    ]

    return (
        resolve_specs(cat, "L", lean_specs),
        resolve_specs(cat, "M", middle_specs),
        resolve_specs(cat, "C", comp_specs),
    )


def make_optional_extras(cat: dict[str, dict[str, Any]], used_skus: set[str]) -> list[dict[str, Any]]:
    specs = [
        ("Flat Washer", "DIN 125", "M6", None, "DIN125-M6-A4", 60, "A4 acid-proof (6.4×12×1.6) — only M6 washer at POLT24 (take all 60)"),
        ("Flat Washer", "DIN 125", "M8", None, "DIN125-M8-A4", 21, "A4 acid-proof (8.4×16×1.6) — low stock (21 pcs)"),
        ("Nyloc Nut", "DIN 985", "M2.5", None, "985-M2.5-A2", 100, "Pricey for M2.5 (9¢/pc), handy for drones/RPi mounts"),
        ("Nyloc Nut", "DIN 985", "M8", None, "985-M8-A2", 100, "Heavy frame / wheel hub lock nuts"),
        ("Socket Cap", "DIN 912", "M2.5", 10, "912-M2.5X10-12.9", 100, "12.9 alloy; pricey (14¢/pc) — add only if needed"),
        ("Socket Cap", "DIN 912", "M2.5", 16, "912-M2.5X16-12.9", 100, "High-tensile 12.9 alt (Comprehensive uses cheaper A4 €5.70)"),
        ("Socket Cap", "DIN 912", "M3", 50, "912-M3X50-A2", 100, "Extra-long M3 for tall frames"),
        ("Socket Cap", "DIN 912", "M5", 18, "912-M5X18-A2", 100, "Intermediate M5 length"),
        ("Socket Cap", "DIN 912", "M5", 22, "912-M5X22-A2", 100, "Intermediate M5 length"),
        ("Button Head", "ISO 7380-1", "M5", 35, "ISO7380-1-M5X35-10.9", 100, "Low-profile long M5 (10.9)"),
        ("Socket Cap", "DIN 912", "M5", 40, "912-M5X40-A2", 100, "Long M5 for double-plate clamps"),
        ("Socket Cap", "DIN 912", "M5", 50, "912-M5X50-12.9", 100, "Very long M5 (12.9; pricey 19¢/pc)"),
    ]
    out = []
    for category, std, sz, ln, sku, qty, why in specs:
        if sku in used_skus:
            continue
        p = cat.get(sku)
        if not p or p["price_100_excl"] is None or p["stock"] <= 0:
            continue
        out.append({
            "cat": category, "std": std, "sz": sz, "ln": ln, "sku": sku,
            "grade": p["grade"], "qty": qty, "stock": p["stock"],
            "unit_100": p["price_100_excl"], "url": p["url"], "why": why,
        })
    return out


def make_bb_washer_addon() -> list[dict[str, Any]]:
    bb_list = json.loads(BB_CATALOG_JSON.read_text(encoding="utf-8"))
    by_code = {str(it.get("code")): it for it in bb_list if it.get("active")}
    specs = [
        ("Flat (POLT24 gap)", "DIN 125", "M4", "15004000", 300, "Fills POLT24 OOS M4! A2 stainless (4.3×9×0.8)"),
        ("Flat (POLT24 gap)", "DIN 125", "M4", "26104000", 200, "Cheaper/bulk ZP alt for M4 (4.3×9×0.8)"),
        ("Flat (POLT24 gap)", "DIN 125", "M6", "26106000", 200, "Non-A4 M6 flat washer (6.4×12×1.6) — cheaper than POLT24 A4"),
        ("Flat (POLT24 gap)", "DIN 125", "M6", "15006000", 100, "A2 stainless M6 flat washer (6.4×12×1.6)"),
        ("Flat (POLT24 gap)", "DIN 125", "M8", "26108000", 100, "Non-A4 M8 flat washer (8.4×16×1.6)"),
        ("Wide / Fender", "DIN 9021", "M3", "26503000", 300, "3.2×9×0.8 mm Steel ZP — spreads load on 3D prints"),
        ("Wide / Fender", "DIN 9021", "M3", "15203000", 200, "3.2×9×0.8 mm A2 stainless — rust-free wide M3"),
        ("Wide / Fender", "DIN 9021", "M4", "26504000", 250, "4.3×12×1.0 mm Steel ZP — ideal for 2020/slot brackets"),
        ("Wide / Fender", "DIN 9021", "M4", "15204000", 200, "4.3×12×1.0 mm A2 stainless — rust-free wide M4"),
        ("Wide / Fender", "DIN 9021", "M5", "26505000", 200, "5.3×15×1.2 mm Steel ZP — extrusion panels"),
        ("Wide / Fender", "DIN 9021", "M5", "15205000", 100, "5.3×15×1.2 mm A2 stainless"),
        ("Wide / Fender", "DIN 9021", "M6", "26506000", 200, "6.4×18×1.6 mm Steel ZP — ultra-cheap"),
        ("Wide / Fender", "DIN 9021", "M8", "26508000", 100, "8.4×24×2.0 mm Steel ZP — heavy frame / caster loads"),
        ("Spring / Lock", "DIN 127", "M2", "15102000", 200, "A2 split lock washer (note: DIN 127 withdrawn)"),
        ("Spring / Lock", "DIN 127", "M2.5", "15102500", 200, "A2 split lock washer"),
        ("Spring / Lock", "DIN 127", "M3", "15103000", 300, "A2 split lock washer"),
        ("Spring / Lock", "DIN 127", "M4", "15104000", 250, "A2 split lock washer"),
        ("Spring / Lock", "DIN 127", "M5", "26705000", 200, "Steel ZP split lock washer"),
        ("Spring / Lock", "DIN 127", "M6", "15106000", 100, "A2 split lock washer"),
        ("Nylon / PCB-Safe", "DIN 125", "M2.5", "73802500", 100, "PA nylon insulating washer for Pi/PCBs"),
        ("Nylon / PCB-Safe", "DIN 125", "M3", "73803000", 200, "PA nylon insulating washer — prevents PCB trace shorts"),
        ("Nylon / PCB-Safe", "DIN 125", "M4", "73804000", 150, "PA nylon insulating washer for controller mounts"),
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
        nm = it.get("name") or ""
        grade = "PA" if " PA " in f" {nm} " else ("A2" if "A2" in nm else ("ZP" if "ZP" in nm else "Steel"))
        out.append({
            "group": grp, "std": std, "sz": sz, "code": code, "grade": grade,
            "qty": qty, "stock": safe_int(it.get("availableAmount")),
            "pack_size": safe_int(it.get("itemsPerPack")), "unit_100": excl,
            "url": f"https://www.balticbolt.ee/Products/details/{it.get('productId')}",
            "note": note,
        })
    return out


def write_tier_sheet(
    wb: openpyxl.Workbook,
    sheet_name: str,
    header_color: str,
    items: list[dict[str, Any]],
) -> int:
    """Create a tier sheet and return last_row (row index of last data row)."""
    ws = wb.create_sheet(sheet_name)
    setup_print(ws, landscape=True)

    headers = [
        "Item ID", "Category", "Standard", "Size", "Len\n(mm)", "POLT24 SKU",
        "Grade", "Drive", "Order Qty\n(edit)", "Live Stock\n(20 Dec)", "Shortfall",
        "Stock Status", "Web €/100\n(excl.)", "Web Line\n(excl. €)",
        "Quoted €/100\n(reply)", "Quoted Line\n(excl. €)", "Link", "Notes / Backups",
    ]
    ws.append(headers)
    ws.row_dimensions[1].height = 30
    for c_i in range(1, len(headers) + 1):
        c = ws.cell(1, c_i)
        c.fill = PatternFill("solid", fgColor=header_color)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = CELL_BORDER

    for r_i, it in enumerate(items, start=2):
        ws.row_dimensions[r_i].height = 20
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
            cell = ws.cell(r_i, c_i, val)
            cell.border = CELL_BORDER
            cell.fill = row_bg
            cell.font = Font(name=FONT_FAMILY, size=10, color="1E293B")
            if c_i in (1, 3, 4, 5, 7, 8, 12, 17):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_i in (9, 10, 11, 13, 14, 15, 16):
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=(c_i == 18))

        ws.cell(r_i, 1).font = Font(name=FONT_FAMILY, size=9, bold=True, color=header_color)
        ws.cell(r_i, 2).fill = CAT_TAG_FILL.get(it["cat"], row_bg)
        ws.cell(r_i, 2).font = Font(name=FONT_FAMILY, size=9, bold=True, color="1E293B")
        ws.cell(r_i, 5).number_format = "0" if it["ln"] is not None else "@"
        ws.cell(r_i, 9).fill = PatternFill("solid", fgColor=INPUT_BG)
        ws.cell(r_i, 9).number_format = "#,##0"
        ws.cell(r_i, 10).number_format = "#,##0"
        ws.cell(r_i, 11).number_format = "#,##0"
        ws.cell(r_i, 13).number_format = "€#,##0.00"
        if it["over_ceil"]:
            ws.cell(r_i, 13).fill = PatternFill("solid", fgColor=FLAG_BG)
            ws.cell(r_i, 13).font = Font(name=FONT_FAMILY, size=10, bold=True, color=FLAG_FG)
        ws.cell(r_i, 14).number_format = "€#,##0.00"
        ws.cell(r_i, 15).fill = PatternFill("solid", fgColor=INPUT_BG)
        ws.cell(r_i, 15).number_format = "€#,##0.00"
        ws.cell(r_i, 16).number_format = "€#,##0.00"
        if it["stock"] >= it["qty"]:
            ws.cell(r_i, 12).fill = PatternFill("solid", fgColor=OK_BG)
            ws.cell(r_i, 12).font = Font(name=FONT_FAMILY, size=9, bold=True, color=OK_FG)
        else:
            ws.cell(r_i, 12).fill = PatternFill("solid", fgColor=WARN_BG)
            ws.cell(r_i, 12).font = Font(name=FONT_FAMILY, size=9, bold=True, color=WARN_FG)
        lc = ws.cell(r_i, 17)
        lc.hyperlink = it["url"]
        lc.font = Font(name=FONT_FAMILY, size=9, color="1D4ED8", underline="single")
        ws.cell(r_i, 18).font = Font(name=FONT_FAMILY, size=9, color="475569")

    last_row = 1 + len(items)
    tr = last_row + 1
    ws.row_dimensions[tr].height = 24
    ws.cell(tr, 1, "TOTAL")
    ws.cell(tr, 2, f'=COUNTA(A2:A{last_row})&" SKUs"')
    ws.cell(tr, 9, f"=SUM(I2:I{last_row})").number_format = "#,##0"
    ws.cell(tr, 11, f"=SUM(K2:K{last_row})").number_format = "#,##0"
    ws.cell(tr, 12, f'=COUNTIF(L2:L{last_row},"LOW STOCK")&" low"')
    ws.cell(tr, 14, f"=SUM(N2:N{last_row})").number_format = "€#,##0.00"
    ws.cell(tr, 16, f"=SUM(P2:P{last_row})").number_format = "€#,##0.00"
    for c_i in range(1, len(headers) + 1):
        c = ws.cell(tr, c_i)
        c.fill = PatternFill("solid", fgColor=TOTAL_BG)
        c.border = TOTAL_BORDER
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        if c_i in (9, 11, 14, 16):
            c.alignment = Alignment(horizontal="right", vertical="center")
        elif c_i == 12:
            c.alignment = Alignment(horizontal="center", vertical="center")

    vr = tr + 1
    ws.row_dimensions[vr].height = 22
    ws.cell(vr, 13, "Incl. 24% VAT:").alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(vr, 13).font = Font(name=FONT_FAMILY, size=9, bold=True, color=HEADER_BLUE)
    c_nv = ws.cell(vr, 14, f"=N{tr}*(1+Summary!$C$20)")
    c_nv.number_format = "€#,##0.00"
    c_nv.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    c_nv.alignment = Alignment(horizontal="right", vertical="center")
    c_pv = ws.cell(vr, 16, f'=IF(P{tr}>0,P{tr}*(1+Summary!$C$20),"")')
    c_pv.number_format = "€#,##0.00"
    c_pv.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    c_pv.alignment = Alignment(horizontal="right", vertical="center")
    for c_i in (13, 14, 15, 16):
        ws.cell(vr, c_i).fill = PatternFill("solid", fgColor=SUBHEADER)
        ws.cell(vr, c_i).border = CELL_BORDER

    widths = [8, 13, 11, 7, 7, 22, 8, 7, 11, 11, 9, 12, 12, 13, 13, 13, 7, 52]
    for c_i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c_i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:R{last_row}"
    return last_row


def build(out_path: Path = OUT_XLSX) -> None:
    cache_date, cache_age = get_cache_timestamp()
    p24_cat = load_p24_catalog()
    lean, middle, comp = build_tiers(p24_cat)
    used_all = {it["sku"] for it in (lean + middle + comp)}
    extras = make_optional_extras(p24_cat, used_all)
    bb_washers = make_bb_washer_addon()

    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    setup_print(ws_sum, landscape=True)

    # Create tier tabs first so we know exact last_row for Summary formulas
    l_end = write_tier_sheet(wb, "Lean", TEAL_HEADER, lean)
    m_end = write_tier_sheet(wb, "Middle", HEADER_BLUE, middle)
    c_end = write_tier_sheet(wb, "Comprehensive", NAVY, comp)

    # ============================================================
    # TAB 1: Summary (Side-by-side comparison of all 3 tiers)
    # ============================================================
    sum_widths = {"A": 2, "B": 23, "C": 16, "D": 16, "E": 17, "F": 15, "G": 15, "H": 16, "I": 2}
    for col, w in sum_widths.items():
        ws_sum.column_dimensions[col].width = w

    ws_sum.merge_cells("B2:H2")
    ws_sum["B2"] = "POLT24 Robotics Fastener RFQ — 3 Tiers (No Heat-Set Inserts)"
    ws_sum["B2"].font = Font(name=FONT_FAMILY, size=16, bold=True, color="FFFFFF")
    ws_sum["B2"].fill = PatternFill("solid", fgColor=NAVY)
    ws_sum["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[2].height = 36

    ws_sum.merge_cells("B3:H3")
    stale_tag = "  [STALE >14d!]" if (cache_age is not None and cache_age > 14) else ""
    ws_sum["B3"] = (
        f"Lean vs. Middle vs. Comprehensive  ·  No BTN+CAP overlap unless 100/100 at similar price  ·  "
        f"Cache: {cache_date}{stale_tag}"
    )
    ws_sum["B3"].font = Font(name=FONT_FAMILY, size=10, italic=True, color="E2E8F0")
    ws_sum["B3"].fill = PatternFill("solid", fgColor=HEADER_BLUE)
    ws_sum["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[3].height = 20
    ws_sum.row_dimensions[4].height = 10

    # Side-by-side comparison table (rows 5-13)
    ws_sum.merge_cells("B5:H5")
    ws_sum["B5"] = "TIER COMPARISON (LIVE FORMULAS)"
    ws_sum["B5"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_sum["B5"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B5"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[5].height = 21

    comp_headers = ["Metric", "Lean", "Middle", "Comprehensive", "Δ Mid vs Lean", "Δ Comp vs Mid", "Notes"]
    header_fills = [SLATE_MID, TEAL_HEADER, HEADER_BLUE, NAVY, SLATE_MID, SLATE_MID, SLATE_MID]
    for i, (h, fc) in enumerate(zip(comp_headers, header_fills), start=2):
        c = ws_sum.cell(6, i, h)
        c.fill = PatternFill("solid", fgColor=fc)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
        c.border = CELL_BORDER
    ws_sum.row_dimensions[6].height = 24

    metrics = [
        ("SKUs", f"=COUNTA(Lean!A2:A{l_end})", f"=COUNTA(Middle!A2:A{m_end})", f"=COUNTA(Comprehensive!A2:A{c_end})", "#,##0", "Distinct items"),
        ("Total Pieces", f"=SUM(Lean!I2:I{l_end})", f"=SUM(Middle!I2:I{m_end})", f"=SUM(Comprehensive!I2:I{c_end})", "#,##0", "Editable col I on each tab"),
        ("Web Subtotal (excl. VAT)", f"=SUM(Lean!N2:N{l_end})", f"=SUM(Middle!N2:N{m_end})", f"=SUM(Comprehensive!N2:N{c_end})", "€#,##0.00", "POLT24 web baseline"),
        ("Total (incl. 24% VAT)", "=C9*(1+$C$20)", "=D9*(1+$C$20)", "=E9*(1+$C$20)", "€#,##0.00", "Estonia VAT"),
        ("Avg Price / Piece (excl.)", "=IF(C8>0,C9/C8,0)", "=IF(D8>0,D9/D8,0)", "=IF(E8>0,E9/E8,0)", "€0.000", "Blended unit cost"),
        ("Low-Stock SKUs", f'=COUNTIF(Lean!L2:L{l_end},"LOW STOCK")', f'=COUNTIF(Middle!L2:L{m_end},"LOW STOCK")', f'=COUNTIF(Comprehensive!L2:L{c_end},"LOW STOCK")', "#,##0", "Backups in col R"),
        ("Items > €0.05/pc (flagged)", f'=COUNTIF(Lean!M2:M{l_end},">{UNIT_COST_CEILING_M24*100:.2f}")', f'=COUNTIF(Middle!M2:M{m_end},">{UNIT_COST_CEILING_M24*100:.2f}")', f'=COUNTIF(Comprehensive!M2:M{c_end},">{UNIT_COST_CEILING_M24*100:.2f}")', "#,##0", "M5 & long M2/M2.5/M3/M4"),
    ]
    for idx, (lbl, fl, fm, fc, fmt, note) in enumerate(metrics):
        rr = 7 + idx
        ws_sum.row_dimensions[rr].height = 20
        ws_sum.cell(rr, 2, lbl).font = Font(name=FONT_FAMILY, size=10, bold=(lbl.startswith("Web") or lbl.startswith("Total (incl")), color="1E293B")
        for col_i, fval in [(3, fl), (4, fm), (5, fc)]:
            c = ws_sum.cell(rr, col_i, fval)
            c.number_format = fmt
            c.font = Font(name=FONT_FAMILY, size=10, bold=(idx in (2, 3)), color=NAVY if idx in (2, 3) else "1E293B")
            c.alignment = Alignment(horizontal="right", vertical="center")
        c_dm = ws_sum.cell(rr, 6, f"=D{rr}-C{rr}")
        c_dc = ws_sum.cell(rr, 7, f"=E{rr}-D{rr}")
        c_dm.number_format = fmt
        c_dc.number_format = fmt
        c_dm.alignment = Alignment(horizontal="right", vertical="center")
        c_dc.alignment = Alignment(horizontal="right", vertical="center")
        c_dm.font = Font(name=FONT_FAMILY, size=9, color="475569")
        c_dc.font = Font(name=FONT_FAMILY, size=9, color="475569")
        ws_sum.cell(rr, 8, note).font = Font(name=FONT_FAMILY, size=9, italic=True, color="64748B")
        for col_i in range(2, 9):
            cell = ws_sum.cell(rr, col_i)
            cell.border = CELL_BORDER
            if idx == 2:
                cell.fill = PatternFill("solid", fgColor=OK_BG)
            elif idx % 2 == 1:
                cell.fill = PatternFill("solid", fgColor=ZEBRA)

    # Bulk Discount Scenarios across all 3 tiers (rows 15-18) + VAT parameter (row 20)
    ws_sum.row_dimensions[14].height = 10
    ws_sum.merge_cells("B15:E15")
    ws_sum["B15"] = "POLT24 BULK DISCOUNT SCENARIOS (EXCL. VAT)"
    ws_sum["B15"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_sum["B15"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B15"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[15].height = 20
    for i, h in enumerate(["Discount %", "Lean (€)", "Middle (€)", "Comprehensive (€)"], start=2):
        c = ws_sum.cell(16, i, h)
        c.fill = PatternFill("solid", fgColor=HEADER_BLUE)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
        c.border = CELL_BORDER
    ws_sum.row_dimensions[16].height = 21
    for idx, pct in enumerate([0.10, 0.15, 0.20]):
        rr = 17 + idx
        c_p = ws_sum.cell(rr, 2, pct)
        c_p.number_format = '0%" off"'
        c_p.font = Font(name=FONT_FAMILY, size=10, bold=(pct == 0.15), color="1E293B")
        c_p.border = CELL_BORDER
        for col_i, src_col in [(3, "C"), (4, "D"), (5, "E")]:
            c = ws_sum.cell(rr, col_i, f"={src_col}$9*(1-$B{rr})")
            c.number_format = "€#,##0.00"
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.border = CELL_BORDER
            if pct == 0.15:
                c.fill = PatternFill("solid", fgColor=OK_BG)
        if pct == 0.15:
            c_p.fill = PatternFill("solid", fgColor=OK_BG)
        ws_sum.row_dimensions[rr].height = 19

    # VAT rate cell (C20 — referenced by every tab!)
    last_bb = 1 + len(bb_washers)
    ws_sum.cell(20, 2, "Estonia VAT Rate").font = Font(name=FONT_FAMILY, size=10, bold=True, color="1E293B")
    ws_sum.cell(20, 2).border = CELL_BORDER
    ws_sum.cell(20, 3, VAT_RATE).number_format = "0%"
    ws_sum.cell(20, 3).fill = PatternFill("solid", fgColor=INPUT_BG)
    ws_sum.cell(20, 3).alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.cell(20, 3).border = CELL_BORDER
    ws_sum.cell(20, 4, "Editable").font = Font(name=FONT_FAMILY, size=9, italic=True, color="64748B")
    ws_sum.cell(20, 4).border = CELL_BORDER
    ws_sum.row_dimensions[20].height = 20

    # Baltic Bolt Washer Add-On box right beside discounts (G15:H19)
    ws_sum.merge_cells("G15:H15")
    ws_sum["G15"] = "BALTIC BOLT WASHER ADD-ON"
    ws_sum["G15"].font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
    ws_sum["G15"].fill = PatternFill("solid", fgColor=TEAL_HEADER)
    ws_sum["G15"].alignment = Alignment(horizontal="center", vertical="center")
    ws_sum["G16"] = "SKUs"
    ws_sum["H16"] = f"=COUNTA('Tallinn Washer Add-On'!E2:E{last_bb})"
    ws_sum["H16"].number_format = "#,##0"
    ws_sum["G17"] = "Excl. VAT"
    ws_sum["H17"] = f"=SUM('Tallinn Washer Add-On'!J2:J{last_bb})"
    ws_sum["H17"].number_format = "€#,##0.00"
    ws_sum["G18"] = "Incl. 24% VAT"
    ws_sum["H18"] = "=H17*(1+$C$20)"
    ws_sum["H18"].number_format = "€#,##0.00"
    ws_sum["G19"] = "Location"
    ws_sum["H19"] = "Forelli 6, Tallinn"
    for rr in range(16, 20):
        for cc in ("G", "H"):
            cell = ws_sum[f"{cc}{rr}"]
            cell.border = CELL_BORDER
            cell.font = Font(name=FONT_FAMILY, size=9, bold=(cc == "H" and rr in (17, 18)), color=TEAL_HEADER if rr in (17, 18) else "1E293B")
            if cc == "H":
                cell.alignment = Alignment(horizontal="right", vertical="center")

    # Category Breakdown across all 3 tiers (rows 22-31)
    ws_sum.row_dimensions[21].height = 12
    ws_sum.merge_cells("B22:H22")
    ws_sum["B22"] = "CATEGORY BREAKDOWN BY TIER (EXCL. VAT €)"
    ws_sum["B22"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_sum["B22"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B22"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[22].height = 20
    for i, h in enumerate(["Category", "Lean SKUs", "Lean €", "Middle SKUs", "Middle €", "Comp SKUs", "Comp €"], start=2):
        c = ws_sum.cell(23, i, h)
        c.fill = PatternFill("solid", fgColor=HEADER_BLUE)
        c.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
        c.border = CELL_BORDER
    ws_sum.row_dimensions[23].height = 21

    for offset, cname in enumerate(CAT_LIST):
        rr = 24 + offset
        ws_sum.cell(rr, 2, cname).font = Font(name=FONT_FAMILY, size=10, color="1E293B")
        specs_f = [
            (3, f"=COUNTIF(Lean!$B$2:$B${l_end},$B{rr})", "#,##0"),
            (4, f"=SUMIF(Lean!$B$2:$B${l_end},$B{rr},Lean!$N$2:$N${l_end})", "€#,##0.00"),
            (5, f"=COUNTIF(Middle!$B$2:$B${m_end},$B{rr})", "#,##0"),
            (6, f"=SUMIF(Middle!$B$2:$B${m_end},$B{rr},Middle!$N$2:$N${m_end})", "€#,##0.00"),
            (7, f"=COUNTIF(Comprehensive!$B$2:$B${c_end},$B{rr})", "#,##0"),
            (8, f"=SUMIF(Comprehensive!$B$2:$B${c_end},$B{rr},Comprehensive!$N$2:$N${c_end})", "€#,##0.00"),
        ]
        for col_i, fval, fmt in specs_f:
            c = ws_sum.cell(rr, col_i, fval)
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right", vertical="center")
        for col_i in range(2, 9):
            cell = ws_sum.cell(rr, col_i)
            cell.border = CELL_BORDER
            if offset % 2 == 1:
                cell.fill = PatternFill("solid", fgColor=ZEBRA)
        ws_sum.row_dimensions[rr].height = 19

    tr = 31
    ws_sum.cell(tr, 2, "TOTAL").font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    for col_i, fmt in [(3, "#,##0"), (4, "€#,##0.00"), (5, "#,##0"), (6, "€#,##0.00"), (7, "#,##0"), (8, "€#,##0.00")]:
        cl = get_column_letter(col_i)
        c = ws_sum.cell(tr, col_i, f"=SUM({cl}24:{cl}30)")
        c.number_format = fmt
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        c.alignment = Alignment(horizontal="right", vertical="center")
    for col_i in range(2, 9):
        ws_sum.cell(tr, col_i).fill = PatternFill("solid", fgColor=TOTAL_BG)
        ws_sum.cell(tr, col_i).border = TOTAL_BORDER
    ws_sum.row_dimensions[tr].height = 22

    # Key notes box
    ws_sum.row_dimensions[32].height = 10
    ws_sum.merge_cells("B33:H33")
    ws_sum["B33"] = (
        "Notes: (1) Heat-set inserts excluded from all tabs (already owned). "
        "(2) Button vs. Socket Cap overlap rule: only split 100/100 where prices are within €1.05/100 "
        "(Middle: M3×8; Comprehensive: M3×8, M3×25, M5×10, M5×12). "
        "(3) Grade selection: compares all in-stock grades (A2, A4, 10.9, 12.9, 8.8) per exact (std, size, length) and auto-picks the cheapest (non-A4 preferred on equal-price ties; A4 tagged in col R). "
        "(4) Washer gap: POLT24 stocks ONLY standard-OD DIN 125 flat washers and M4 is currently OOS — "
        "see 'Tallinn Washer Add-On' tab for Baltic Bolt (Forelli 6) M4/M6/M8 flat, DIN 9021 wide/fender, DIN 127 spring, and PA nylon PCB-safe washers."
    )
    ws_sum["B33"].font = Font(name=FONT_FAMILY, size=9, italic=True, color="475569")
    ws_sum["B33"].fill = PatternFill("solid", fgColor=WARN_BG)
    ws_sum["B33"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws_sum["B33"].border = CELL_BORDER
    ws_sum.row_dimensions[33].height = 46

    # Reorder tabs nicely: Summary, Lean, Middle, Comprehensive, Optional Extras, Tallinn Washer Add-On, Email Draft
    # (Optional Extras, BB, Email Draft added below right after Comprehensive)

    # ============================================================
    # TAB 5: Optional Extras (POLT24)
    # ============================================================
    ws_ext = wb.create_sheet("Optional Extras")
    setup_print(ws_ext, landscape=True)

    ext_headers = ["Category", "Standard", "Size", "Len (mm)", "POLT24 SKU", "Grade", "Suggested Qty", "Live Stock", "Web €/100 (excl.)", "Est. Line (€)", "Link", "Why Consider"]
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
    for c_i, w in enumerate([14, 12, 7, 9, 22, 8, 13, 10, 14, 12, 7, 52], 1):
        ws_ext.column_dimensions[get_column_letter(c_i)].width = w
    ws_ext.freeze_panes = "A2"

    # ============================================================
    # TAB 6: Tallinn Washer Add-On (Baltic Bolt — Forelli 6)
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
        vals = [
            it["group"], it["std"], it["sz"], DIN_WASHER_DIMS.get((it["std"], it["sz"]), ""),
            it["code"], it["grade"], it["qty"], it["stock"], round(it["unit_100"], 2),
            f"=I{r_i}*(G{r_i}/100)", it["pack_size"], "Open", it["note"],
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
    c_bv = ws_bb.cell(bvr, 10, f"=J{btr}*(1+Summary!$C$20)")
    c_bv.number_format = "€#,##0.00"
    c_bv.font = Font(name=FONT_FAMILY, size=10, bold=True, color=TEAL_HEADER)
    c_bv.alignment = Alignment(horizontal="right", vertical="center")
    ws_bb.cell(bvr, 13, "Separate supplier: Forelli 6, 10621 Tallinn (balticbolt@balticbolt.ee). Broken packs allowed online; B2B quotes may enforce PU=S boxes.").font = Font(name=FONT_FAMILY, size=8.5, italic=True, color="475569")

    for c_i, w in enumerate([18, 10, 6, 18, 11, 7, 12, 11, 11, 12, 9, 7, 50], 1):
        ws_bb.column_dimensions[get_column_letter(c_i)].width = w
    ws_bb.freeze_panes = "A2"
    ws_bb.auto_filter.ref = f"A1:M{btr-1}"

    # ============================================================
    # TAB 7: Email Draft (EN & EE for POLT24)
    # ============================================================
    ws_em = wb.create_sheet("Email Draft")
    setup_print(ws_em, landscape=False)
    ws_em.column_dimensions["A"].width = 2
    ws_em.column_dimensions["B"].width = 16
    ws_em.column_dimensions["C"].width = 88
    ws_em.column_dimensions["D"].width = 2

    ws_em.merge_cells("B2:C2")
    ws_em["B2"] = "POLT24 Bulk Discount Email Drafts (English & Estonian)"
    ws_em["B2"].font = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
    ws_em["B2"].fill = PatternFill("solid", fgColor=NAVY)
    ws_em["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_em.row_dimensions[2].height = 32

    ws_em["B4"] = "To:"
    ws_em["C4"] = "info@polt24.ee"
    ws_em["B5"] = "Note:"
    ws_em["C5"] = "Replace [Middle] with whichever tier tab you decide to order (Lean / Middle / Comprehensive) and delete the unused tabs before sending."
    for rr in (4, 5):
        ws_em[f"B{rr}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        ws_em[f"B{rr}"].fill = PatternFill("solid", fgColor=SUBHEADER)
        ws_em[f"B{rr}"].border = CELL_BORDER
        ws_em[f"C{rr}"].font = Font(name=FONT_FAMILY, size=10, color="1E293B")
        ws_em[f"C{rr}"].border = CELL_BORDER
        ws_em.row_dimensions[rr].height = 22

    en_subject = f"Bulk Discount Request: Robotics Workshop Fastener Bundle — [Middle] ({len(middle)} SKUs / {sum(i['qty'] for i in middle):,} pcs)"
    en_body = (
        "Hello POLT24 team,\n\n"
        f"We are stocking a robotics workshop and would like to request a bulk/bundle quote for the "
        f"[Middle: {len(middle)} SKUs / {sum(i['qty'] for i in middle):,} pcs] listed in the attached spreadsheet "
        "(POLT24_Robotics_RFQ_Tiers.xlsx, tab '[Middle]').\n\n"
        "A few quick notes:\n"
        "1. Pricing: Please share your best discounted prices (€/100 pcs excl. VAT) in column O.\n"
        "2. Washers: We noticed DIN 125 M4 is currently out of stock and wider/fender washers (DIN 9021 / ISO 7093) "
        "or spring washers (DIN 127) are not listed online — please let us know if you can supply DIN 125 M4 or wide washers on request.\n"
        "3. Low-stock items: A few A2 items currently show less than our target quantity online "
        "(marked 'LOW STOCK' in column L). Restock ETAs or the in-stock alternatives noted in column R are welcome.\n"
        "4. Invoice / delivery: Please confirm VAT invoice availability and shipping/pickup options in Tallinn.\n\n"
        "Thank you in advance!\n"
        "[Your Name]\n"
        "[Phone / Workshop or Company Name]"
    )
    ee_subject = f"Hinnapäring: Robootikatöökoja kinnitusvahendite komplekttellimus — [Middle] ({len(middle)} rida / {sum(i['qty'] for i in middle):,} tk)"
    ee_body = (
        "Tere, POLT24 meeskond!\n\n"
        f"Varustame robootikatöökoda ning soovime küsida komplekttellimuse sooduspakkumist lisatud tabelis "
        f"(POLT24_Robotics_RFQ_Tiers.xlsx, leht '[Middle]') toodud [{len(middle)} tootele / kokku {sum(i['qty'] for i in middle):,} tk].\n\n"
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
        (7, "ENGLISH DRAFT", en_subject, en_body, 225),
        (11, "ESTONIAN DRAFT (EESTI KEELES)", ee_subject, ee_body, 215),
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

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)

    print(f"[CACHE] Captured {cache_date} (age={cache_age}d)")
    for name, items in [("Lean", lean), ("Middle", middle), ("Comprehensive", comp)]:
        tot = sum(Decimal(str(it["unit_100"])) * Decimal(it["qty"]) / Decimal(100) for it in items)
        pcs = sum(it["qty"] for it in items)
        low = sum(1 for it in items if it["stock"] < it["qty"])
        flg = sum(1 for it in items if it["over_ceil"])
        a4c = sum(1 for it in items if it["grade"] == "A4")
        print(f"  {name:14s}: {len(items):>2} SKUs | {pcs:>6,} pcs | €{tot:>6.2f} excl. / €{(tot*Decimal('1.24')).quantize(Decimal('0.01')):>6.2f} incl. | avg €{tot/pcs:.4f}/pc | A4={a4c} | low={low:>2} | >€0.05={flg:>2}")
    bb_tot = sum(Decimal(str(it["unit_100"])) * Decimal(it["qty"]) / Decimal(100) for it in bb_washers)
    print(f"  {'BB Washers':14s}: {len(bb_washers):>2} SKUs | {sum(i['qty'] for i in bb_washers):>6,} pcs | €{bb_tot:>6.2f} excl. / €{(bb_tot*Decimal('1.24')).quantize(Decimal('0.01')):>6.2f} incl.")
    print(f"Saved {out_path}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Build 3-tier POLT24 robotics RFQ workbook from ./cache/.")
    ap.add_argument("--out", default=str(OUT_XLSX.name), help="Output xlsx filename/path (bare names go under output/)")
    args = ap.parse_args()
    p = Path(args.out)
    if not p.is_absolute():
        p = OUTPUT_DIR / p if p.parent == Path(".") else ROOT / p
    build(p)
