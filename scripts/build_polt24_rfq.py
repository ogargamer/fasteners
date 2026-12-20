"""Build POLT24_Robotics_RFQ.xlsx — a clean, nicely formatted RFQ workbook
for the POLT24 Option C robotics workshop order (39 SKUs, 7,900 pcs).

Reads strictly from Metric_Fastener_RFQ_Verified.xlsx and ./cache/parsed_matches.json.
Never modifies existing workbooks.
"""

from __future__ import annotations

import argparse
import json
from collections import defaultdict
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

ROOT = Path(__file__).resolve().parent.parent
OUTPUT_DIR = ROOT / "output"
SRC_XLSX = OUTPUT_DIR / "Metric_Fastener_RFQ_Verified.xlsx"
DEFAULT_OUT_XLSX = OUTPUT_DIR / "POLT24_Robotics_RFQ.xlsx"
PM_JSON = ROOT / "cache" / "parsed_matches.json"
MANIFEST_JSONL = ROOT / "cache" / "manifest.jsonl"

# Centralized Estonia VAT rate (2026)
VAT_RATE = 0.24

# Palette (modern slate-navy)
NAVY = "1F3A5F"
HEADER_BLUE = "2C5282"
SUBHEADER = "EBF1F8"
ZEBRA = "F7FAFC"
TOTAL_BG = "E2E8F0"
INPUT_BG = "E8F0FE"
OK_BG = "E6F4EA"
OK_FG = "137333"
WARN_BG = "FFF4E5"
WARN_FG = "B06000"
CARD_BG = "F8FAFC"
BORDER_COLOR = "CBD5E1"

thin_side = Side(style="thin", color=BORDER_COLOR)
med_navy = Side(style="medium", color=NAVY)
CELL_BORDER = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
TOTAL_BORDER = Border(top=Side(style="thin", color=NAVY), bottom=med_navy, left=thin_side, right=thin_side)
CARD_BORDER = Border(left=med_navy, right=thin_side, top=thin_side, bottom=thin_side)

FONT_FAMILY = "Calibri"

SZ_ORD = {"M2": 0, "M2.5": 1, "M3": 2, "M4": 3, "M5": 4, "M6": 5}
CAT_ORD = {
    "Countersunk": 0,
    "Button Head": 1,
    "Socket Cap": 2,
    "Flat Washer": 3,
    "Hex Nut": 4,
    "Nyloc Nut": 5,
}
CAT_TAG_FILL = {
    "Countersunk": PatternFill("solid", fgColor="E0F2FE"),
    "Button Head": PatternFill("solid", fgColor="EDE9FE"),
    "Socket Cap": PatternFill("solid", fgColor="DBEAFE"),
    "Flat Washer": PatternFill("solid", fgColor="ECFDF5"),
    "Hex Nut": PatternFill("solid", fgColor="ECFDF5"),
    "Nyloc Nut": PatternFill("solid", fgColor="ECFDF5"),
}


def setup_print(ws: openpyxl.worksheet.worksheet.Worksheet, landscape: bool = True, fit_width: int = 1) -> None:
    ws.views.sheetView[0].showGridLines = False
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = fit_width
    ws.page_setup.fitToHeight = 0
    ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.5, bottom=0.5, header=0.25, footer=0.25)


def get_cache_timestamp() -> tuple[str, int | None]:
    """Return (latest_iso_date, age_in_days) from cache/manifest.jsonl."""
    if not MANIFEST_JSONL.exists():
        return "unknown", None
    timestamps: list[str] = []
    for line in MANIFEST_JSONL.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            obj = json.loads(line)
            if obj.get("ts"):
                timestamps.append(str(obj["ts"]))
        except json.JSONDecodeError:
            continue
    if not timestamps:
        return "unknown", None
    latest_str = max(timestamps)
    try:
        dt = datetime.fromisoformat(latest_str.replace("Z", "+00:00"))
        age_days = max(0, (datetime.now(timezone.utc) - dt).days)
        return dt.strftime("%Y-%m-%d"), age_days
    except ValueError:
        return latest_str[:10], None


def grade_matches(grade: str, grade_mode: str, allow_a2: bool, allow_a4: bool = True) -> bool:
    g = grade.upper()
    if g == "A2":
        return allow_a2 and grade_mode in ("any", "a2")
    if g == "A4":
        return allow_a4 and grade_mode in ("any", "a2")
    if grade_mode == "a2":
        return False
    if grade_mode == "zp":
        return "ZP" in g
    if grade_mode == "alloy":
        return any(k in g for k in ("8.8", "10.9", "12.9", "CLASS8", "CLASS10", "04", "STEEL"))
    return True


def load_bundle(args: argparse.Namespace) -> tuple[list[dict[str, Any]], list[dict[str, Any]], dict[str, list[dict[str, Any]]], list[str]]:
    wb_src = openpyxl.load_workbook(SRC_XLSX, data_only=False)
    pm = json.loads(PM_JSON.read_text(encoding="utf-8"))
    p24_meta = {r["item_id"]: r for r in pm["scrape_log"] if r["supplier"] == "POLT24"}
    bb_meta = {r["item_id"]: r for r in pm["scrape_log"] if r["supplier"] == "Baltic Bolt"}
    all_vars = pm["all_variants"]

    # Build lookup of eligible in-stock variants per (item_id, supplier)
    vars_by_id: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for v in all_vars:
        if v["in_stock"] and v["eligible"] and grade_matches(v["grade"], args.grade, args.allow_a2, args.allow_a4):
            vars_by_id[v["item_id"]].append(v)
    for k in vars_by_id:
        vars_by_id[k].sort(key=lambda x: x["price_100_excl"])

    rows = []
    for tab, max_r in [("Bolts", 134), ("Washers & Nuts", 44)]:
        ws = wb_src[tab]
        for r in range(2, max_r + 1):
            iid, cat, std, sz, ln, qty, bb, p24 = [ws.cell(r, c).value for c in (1, 2, 3, 5, 6, 10, 13, 15)]
            ln_num = float(ln) if isinstance(ln, (int, float)) else None
            rows.append(dict(
                tab=tab, id=iid, cat=cat, std=std, sz=sz, ln=ln_num,
                orig_qty=int(qty), bb=float(bb) if isinstance(bb, (int, float)) else None,
                p24=float(p24) if isinstance(p24, (int, float)) else None,
            ))

    allowed_sz = {"M2", "M2.5", "M3", "M4"} | ({"M5"} if args.include_m5 else set())
    core_len = {
        "M2": {4, 5, 6, 8, 10, 12, 16},
        "M2.5": {5, 6, 8, 10, 12, 16},
        "M3": {5, 6, 8, 10, 12, 16, 20, 25, 30},
        "M4": {6, 8, 10, 12, 16, 20, 25, 30},
        "M5": {8, 10, 12, 16, 20, 25, 30},
    }

    def sz_cap_100(sz: str) -> float:
        return (args.max_pc_m5 if sz == "M5" else args.max_pc) * 100.0

    def sz_qty(r: dict[str, Any]) -> int:
        if r["sz"] == "M5":
            return min(r["orig_qty"], args.m5_cap)
        if r["sz"] == "M4":
            return min(r["orig_qty"], args.m4_cap)
        return min(r["orig_qty"], args.m23_cap)

    def pick_supplier(r: dict[str, Any]) -> tuple[str | None, float | None, dict[str, Any] | None]:
        candidates = []
        p_m = p24_meta.get(r["id"])
        if r["p24"] is not None and p_m and p_m["status"] == "OK" and grade_matches(p_m["grade"], args.grade, args.allow_a2, args.allow_a4):
            candidates.append(("POLT24", r["p24"], p_m))
        if args.include_bb:
            b_m = bb_meta.get(r["id"])
            if r["bb"] is not None and b_m and b_m["status"] == "OK" and grade_matches(b_m["grade"], args.grade, args.allow_a2, args.allow_a4):
                candidates.append(("Baltic Bolt", r["bb"], b_m))
        if not candidates:
            return None, None, None
        return min(candidates, key=lambda x: x[1])

    selected: list[tuple[dict[str, Any], int, str, float, dict[str, Any]]] = []
    sel_ids: set[str] = set()
    flagged_over_cap: list[str] = []

    # 1. Countersunk
    for r in rows:
        if r["cat"] == "Countersunk" and r["sz"] in allowed_sz and r["ln"] in core_len[r["sz"]]:
            sup, pr, meta = pick_supplier(r)
            if pr is None or sup is None or meta is None:
                continue
            if pr <= sz_cap_100(r["sz"]):
                selected.append((r, sz_qty(r), sup, pr, meta))
                sel_ids.add(r["id"])
            elif r["sz"] == "M5":
                flagged_over_cap.append(f"{r['id']} {r['sz']}x{r['ln']:g} CSK (€{pr:.2f}/100 > €{sz_cap_100('M5'):.2f})")

    # 2. Cheaper of Button vs Socket per (sz, ln)
    bs = defaultdict(list)
    for r in rows:
        if r["cat"] in ("Button Head", "Socket Cap") and r["sz"] in allowed_sz and r["ln"] in core_len[r["sz"]]:
            sup, pr, meta = pick_supplier(r)
            if pr is not None and sup is not None and meta is not None:
                if pr <= sz_cap_100(r["sz"]):
                    bs[(r["sz"], r["ln"])].append((pr, sup, r, meta))
                elif r["sz"] == "M5":
                    flagged_over_cap.append(f"{r['id']} {r['sz']}x{r['ln']:g} {r['cat']} (€{pr:.2f}/100 > €{sz_cap_100('M5'):.2f})")
    for (sz, ln), cands in sorted(bs.items()):
        pr, sup, r, meta = min(cands, key=lambda x: (x[0], 0 if x[2]["cat"] == "Socket Cap" else 1))
        selected.append((r, sz_qty(r), sup, pr, meta))
        sel_ids.add(r["id"])

    # 3. Washers & Nuts
    for r in rows:
        if r["tab"] != "Bolts" and r["sz"] in allowed_sz:
            sup, pr, meta = pick_supplier(r)
            if pr is not None and sup is not None and meta is not None and pr <= sz_cap_100(r["sz"]):
                selected.append((r, sz_qty(r), sup, pr, meta))
                sel_ids.add(r["id"])

    selected.sort(key=lambda x: (CAT_ORD.get(x[0]["cat"], 99), SZ_ORD.get(x[0]["sz"], 99), x[0]["ln"] or 0))

    socket_cap_backup = {
        "B-115": "Alt in stock: 912-M3X10-A2 Cap (1,526 pcs, €2.88) or ISO7380-1-M3X10-10.9 (201 pcs, €3.24)",
        "B-116": "Alt in stock: 912-M3X12-A2 Cap (794 pcs, €2.68)",
        "B-117": "Alt in stock: 912-M3X16-A2 Cap (680 pcs, €3.00) or ISO7380-1-M3X16-10.9 (882 pcs, €5.25)",
        "B-121": "Alt in stock: ISO7380-1-M4X12-10.9 (390 pcs, €3.75)",
        "B-079": "Alt in stock: 10642-M3X8-10.9 (400 pcs, €4.80)",
        "B-084": "Alt in stock: 10642-M3X25-10.9 (500 pcs, €7.40)",
        "B-005": "Alt in stock: 912-M2X10-12.9 (198 pcs, €8.16) — or take 160 A2",
        "B-010": "Alt in stock: 912-M2.5X8-12.9 (198 pcs, €9.12) — or take 98 A2",
        "B-012": "Alt in stock: 912-M2.5X12-12.9 (398 pcs, €11.97) — or take 100 A2",
        "WN-001": "Ask restock ETA (39 pcs in stock right now)",
        "WN-002": "Ask restock ETA (76 pcs in stock right now)",
        "WN-022": "Alt in stock: 934-M3-8.8 (2,340 pcs, €1.28)",
    }

    main_items = []
    for r, q, sup, pr, m in selected:
        stk = int(float(m["avail_qty"])) if m["avail_qty"] != "" else 0
        note = socket_cap_backup.get(r["id"], "") if sup == "POLT24" else ""
        if sup == "Baltic Bolt":
            pk = m.get("pack_size") or ""
            note = f"BB PU=S {pk}" + (" [TX]" if m.get("drive") == "TX" else "")
        if m.get("grade") == "A4" and "[A4]" not in note:
            note = f"[A4 marine-grade] {note}".strip()
        main_items.append({
            **r,
            "supplier": sup,
            "qty": q,
            "unit_100": pr,
            "p24": pr,
            "sku": m["matched_sku"],
            "matched_std": m["matched_std"],
            "grade": m["grade"],
            "drive": m["drive"],
            "stock": stk,
            "url": m["url"],
            "raw_price": m["raw_price_str"],
            "backup_note": note,
        })

    extras = []
    for r in rows:
        if r["p24"] is not None and r["p24"] <= args.max_pc * 100.0 and r["id"] not in sel_ids:
            if r["cat"] in ("Button Head", "Socket Cap") and r["sz"] in allowed_sz and r["ln"] in core_len[r["sz"]]:
                continue
            m = p24_meta[r["id"]]
            extras.append({
                **r,
                "qty": 100 if r["sz"] in ("M5", "M6") else 200,
                "sku": m["matched_sku"],
                "matched_std": m["matched_std"],
                "grade": m["grade"],
                "drive": m["drive"],
                "stock": int(float(m["avail_qty"])) if m["avail_qty"] != "" else 0,
                "url": m["url"],
            })
    extras.sort(key=lambda x: (SZ_ORD.get(x["sz"], 99), CAT_ORD.get(x["cat"], 99), x["ln"] or 0))
    return main_items, extras, vars_by_id, flagged_over_cap


def build_workbook(args: argparse.Namespace) -> None:
    cache_date, cache_age = get_cache_timestamp()
    stale_warn = cache_age is not None and cache_age > args.max_cache_age_days
    if stale_warn:
        print(f"[STALE_CACHE_WARNING] Cache captured {cache_date} ({cache_age} days old > {args.max_cache_age_days} days). Re-run scrape_fasteners.py before sending a real RFQ.")
    else:
        print(f"[CACHE] Captured {cache_date} (age={cache_age}d, max={args.max_cache_age_days}d)")

    main_items, extras, _, flagged_over_cap = load_bundle(args)
    if flagged_over_cap:
        print(f"[FLAGGED_M5_OVER_CAP] {len(flagged_over_cap)} items over €{args.max_pc_m5:.2f}/pc: " + "; ".join(flagged_over_cap[:8]))
    wb = openpyxl.Workbook()

    # ============================================================
    # TAB 1: Summary
    # ============================================================
    ws_sum = wb.active
    ws_sum.title = "Summary"
    setup_print(ws_sum, landscape=True)

    # Column widths
    sum_widths = {"A": 2, "B": 24, "C": 13, "D": 13, "E": 16, "F": 16, "G": 16, "H": 16, "I": 18, "J": 2}
    for col, w in sum_widths.items():
        ws_sum.column_dimensions[col].width = w

    # Title banner
    ws_sum.merge_cells("B2:I2")
    ws_sum["B2"] = "POLT24 Robotics Workshop Fastener RFQ (M2–M4)"
    ws_sum["B2"].font = Font(name=FONT_FAMILY, size=18, bold=True, color="FFFFFF")
    ws_sum["B2"].fill = PatternFill("solid", fgColor=NAVY)
    ws_sum["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[2].height = 38

    ws_sum.merge_cells("B3:I3")
    stale_tag = f"  [STALE >{args.max_cache_age_days}d!]" if stale_warn else ""
    ws_sum["B3"] = (
        f"Countersunk + Cheaper(Button / Socket Cap) + Washers & Nuts  ·  Max €{args.max_pc:.2f}/pc excl. VAT  ·  "
        f"Cache: {cache_date}{stale_tag}"
    )
    ws_sum["B3"].font = Font(name=FONT_FAMILY, size=10, italic=True, color="E2E8F0")
    ws_sum["B3"].fill = PatternFill("solid", fgColor=HEADER_BLUE)
    ws_sum["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[3].height = 20
    ws_sum.row_dimensions[4].height = 12

    last_row = 1 + len(main_items)  # row 40 on Order List

    # KPI Cards (rows 5-7)
    kpis = [
        ("B", "C", "TOTAL SKUs", f"=COUNTA('Order List'!A2:A{last_row})", "#,##0", "Distinct items"),
        ("D", "E", "TOTAL PIECES", f"=SUM('Order List'!I2:I{last_row})", "#,##0", "M2–M3 ≤250, M4 ≤200"),
        ("F", "G", "SUBTOTAL (EXCL. VAT)", f"=SUM('Order List'!M2:M{last_row})", "€#,##0.00", "Web baseline (20 Dec 2026)"),
        ("H", "I", "TOTAL (INCL. 24% VAT)", "=F6*(1+$C$10)", "€#,##0.00", "Estonia standard VAT"),
    ]
    ws_sum.row_dimensions[5].height = 18
    ws_sum.row_dimensions[6].height = 30
    ws_sum.row_dimensions[7].height = 16
    for c1, c2, lbl, formula, numfmt, sub in kpis:
        ws_sum.merge_cells(f"{c1}5:{c2}5")
        ws_sum.merge_cells(f"{c1}6:{c2}6")
        ws_sum.merge_cells(f"{c1}7:{c2}7")
        ws_sum[f"{c1}5"] = lbl
        ws_sum[f"{c1}5"].font = Font(name=FONT_FAMILY, size=9, bold=True, color=HEADER_BLUE)
        ws_sum[f"{c1}5"].alignment = Alignment(horizontal="center", vertical="center")
        ws_sum[f"{c1}6"] = formula
        ws_sum[f"{c1}6"].font = Font(name=FONT_FAMILY, size=18, bold=True, color=NAVY)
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

    ws_sum.row_dimensions[8].height = 12

    # Parameters & Supplier Card (rows 9-12)
    ws_sum.merge_cells("B9:D9")
    ws_sum["B9"] = "PARAMETERS"
    ws_sum["B9"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_sum["B9"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B9"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum["B10"] = "Estonia VAT Rate"
    ws_sum["C10"] = VAT_RATE
    ws_sum["C10"].number_format = "0%"
    ws_sum["C10"].fill = PatternFill("solid", fgColor=INPUT_BG)
    ws_sum["D10"] = "Editable"
    ws_sum["D10"].font = Font(name=FONT_FAMILY, size=9, italic=True, color="64748B")
    ws_sum["B11"] = "Low-Stock SKUs"
    ws_sum["C11"] = f'=COUNTIF(\'Order List\'!L2:L{last_row},"LOW STOCK")'
    ws_sum["C11"].number_format = "#,##0"
    ws_sum["D11"] = "See backup notes"
    ws_sum["D11"].font = Font(name=FONT_FAMILY, size=9, italic=True, color=WARN_FG)
    ws_sum["B12"] = "Unit Cost Ceiling"
    ws_sum["C12"] = args.max_pc
    ws_sum["C12"].number_format = "€#,##0.00"
    ws_sum["D12"] = "excl. VAT / pc"
    ws_sum["D12"].font = Font(name=FONT_FAMILY, size=9, italic=True, color="64748B")
    for rr in (10, 11, 12):
        for cc in ("B", "C", "D"):
            ws_sum[f"{cc}{rr}"].border = CELL_BORDER
            if cc == "B":
                ws_sum[f"{cc}{rr}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color="1E293B")
            if cc == "C":
                ws_sum[f"{cc}{rr}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_sum.row_dimensions[rr].height = 20

    ws_sum.merge_cells("F9:I9")
    ws_sum["F9"] = "SUPPLIER DETAILS"
    ws_sum["F9"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_sum["F9"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["F9"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    sup_rows = [
        ("Company", "POLT24X7 OÜ  (polt24.ee)  ·  Reg: 14113110  ·  VAT: EE102823509"),
        ("Contact", "info@polt24.ee  ·  +372 56203045"),
        ("Address", "Paepargi tn 47-9, 11417 Tallinn  (online webstore)"),
    ]
    for idx, (lbl, val) in enumerate(sup_rows, start=10):
        ws_sum[f"F{idx}"] = lbl
        ws_sum[f"F{idx}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color="1E293B")
        ws_sum[f"F{idx}"].border = CELL_BORDER
        ws_sum.merge_cells(f"G{idx}:I{idx}")
        ws_sum[f"G{idx}"] = val
        ws_sum[f"G{idx}"].font = Font(name=FONT_FAMILY, size=10, color="1E293B")
        for cc in ("G", "H", "I"):
            ws_sum[f"{cc}{idx}"].border = CELL_BORDER

    ws_sum.row_dimensions[13].height = 14

    # Table 1: Breakdown by Category (rows 14-22)
    ws_sum.merge_cells("B14:G14")
    ws_sum["B14"] = "BREAKDOWN BY CATEGORY"
    ws_sum["B14"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_sum["B14"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B14"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    cat_headers = ["Category", "SKUs", "Qty (pcs)", "Excl. VAT (€)", "Incl. 24% VAT (€)", "Share (%)"]
    for i, h in enumerate(cat_headers, start=2):
        c = ws_sum.cell(15, i, h)
        c.fill = PatternFill("solid", fgColor=HEADER_BLUE)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
        c.border = CELL_BORDER
    ws_sum.row_dimensions[15].height = 22

    cats = ["Countersunk", "Button Head", "Socket Cap", "Flat Washer", "Hex Nut", "Nyloc Nut"]
    for offset, cat in enumerate(cats):
        rr = 16 + offset
        ws_sum.cell(rr, 2, cat).font = Font(name=FONT_FAMILY, size=10, color="1E293B")
        c_sku = ws_sum.cell(rr, 3, f"=COUNTIF('Order List'!$B$2:$B${last_row},B{rr})")
        c_qty = ws_sum.cell(rr, 4, f"=SUMIF('Order List'!$B$2:$B${last_row},B{rr},'Order List'!$I$2:$I${last_row})")
        c_ex = ws_sum.cell(rr, 5, f"=SUMIF('Order List'!$B$2:$B${last_row},B{rr},'Order List'!$M$2:$M${last_row})")
        c_in = ws_sum.cell(rr, 6, f"=E{rr}*(1+$C$10)")
        c_sh = ws_sum.cell(rr, 7, f"=IF($E$22>0,E{rr}/$E$22,0)")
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
        ws_sum.row_dimensions[rr].height = 20

    # Category Total Row (22)
    ws_sum.cell(22, 2, "TOTAL").font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    for col_i, fmt in [(3, "#,##0"), (4, "#,##0"), (5, "€#,##0.00"), (6, "€#,##0.00"), (7, "0.0%")]:
        cl = get_column_letter(col_i)
        c = ws_sum.cell(22, col_i, f"=SUM({cl}16:{cl}21)")
        c.number_format = fmt
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        c.alignment = Alignment(horizontal="right", vertical="center")
    for col_i in range(2, 8):
        ws_sum.cell(22, col_i).fill = PatternFill("solid", fgColor=TOTAL_BG)
        ws_sum.cell(22, col_i).border = TOTAL_BORDER
    ws_sum.row_dimensions[22].height = 22

    # Table 2: Discount Scenarios (rows 24-29)
    ws_sum.row_dimensions[23].height = 14
    ws_sum.merge_cells("B24:F24")
    ws_sum["B24"] = "BULK DISCOUNT SCENARIOS"
    ws_sum["B24"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_sum["B24"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B24"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for i, h in enumerate(["Scenario", "Discount %", "Excl. VAT (€)", "Incl. 24% VAT (€)", "Savings vs Web (€)"], start=2):
        c = ws_sum.cell(25, i, h)
        c.fill = PatternFill("solid", fgColor=HEADER_BLUE)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
        c.border = CELL_BORDER
    ws_sum.row_dimensions[25].height = 22

    for idx, (lbl, pct) in enumerate([("Web Baseline", 0.0), ("10% Bulk Off", 0.10), ("15% Bulk Off (Est.)", 0.15), ("20% Bulk Off", 0.20)]):
        rr = 26 + idx
        ws_sum.cell(rr, 2, lbl).font = Font(name=FONT_FAMILY, size=10, bold=(pct == 0.15), color="1E293B")
        c_p = ws_sum.cell(rr, 3, pct)
        c_ex = ws_sum.cell(rr, 4, f"=$E$22*(1-C{rr})")
        c_in = ws_sum.cell(rr, 5, f"=D{rr}*(1+$C$10)")
        c_sv = ws_sum.cell(rr, 6, f"=$E$22-D{rr}")
        c_p.number_format = "0%"
        c_ex.number_format = "€#,##0.00"
        c_in.number_format = "€#,##0.00"
        c_sv.number_format = "€#,##0.00"
        for col_i in range(2, 7):
            cell = ws_sum.cell(rr, col_i)
            cell.border = CELL_BORDER
            if pct == 0.15:
                cell.fill = PatternFill("solid", fgColor="E6F4EA")
            elif idx % 2 == 1:
                cell.fill = PatternFill("solid", fgColor=ZEBRA)
            if col_i > 2:
                cell.alignment = Alignment(horizontal="right", vertical="center")
        ws_sum.row_dimensions[rr].height = 20

    # Breakdown by Thread Size (side table H14:I22? No, place cleanly rows 24-29 cols H:I -> actually rows 14-20 cols H:I? Keep neat: rows 31-36!)
    ws_sum.row_dimensions[30].height = 14
    ws_sum.merge_cells("B31:G31")
    ws_sum["B31"] = "BREAKDOWN BY THREAD SIZE"
    ws_sum["B31"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_sum["B31"].fill = PatternFill("solid", fgColor=SUBHEADER)
    ws_sum["B31"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for i, h in enumerate(["Thread Size", "SKUs", "Qty (pcs)", "Excl. VAT (€)", "Incl. 24% VAT (€)", "Quoted Total (€)"], start=2):
        c = ws_sum.cell(32, i, h)
        c.fill = PatternFill("solid", fgColor=HEADER_BLUE)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if i > 2 else "left", vertical="center")
        c.border = CELL_BORDER
    ws_sum.row_dimensions[32].height = 22
    for offset, sz in enumerate(["M2", "M2.5", "M3", "M4"]):
        rr = 33 + offset
        ws_sum.cell(rr, 2, sz).font = Font(name=FONT_FAMILY, size=10, bold=True, color="1E293B")
        c_sku = ws_sum.cell(rr, 3, f"=COUNTIF('Order List'!$D$2:$D${last_row},B{rr})")
        c_qty = ws_sum.cell(rr, 4, f"=SUMIF('Order List'!$D$2:$D${last_row},B{rr},'Order List'!$I$2:$I${last_row})")
        c_ex = ws_sum.cell(rr, 5, f"=SUMIF('Order List'!$D$2:$D${last_row},B{rr},'Order List'!$M$2:$M${last_row})")
        c_in = ws_sum.cell(rr, 6, f"=E{rr}*(1+$C$10)")
        c_qt = ws_sum.cell(rr, 7, f"=SUMIF('Order List'!$D$2:$D${last_row},B{rr},'Order List'!$O$2:$O${last_row})")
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
        ws_sum.row_dimensions[rr].height = 20

    # Size Total row 37
    ws_sum.cell(37, 2, "TOTAL").font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    for col_i, fmt in [(3, "#,##0"), (4, "#,##0"), (5, "€#,##0.00"), (6, "€#,##0.00"), (7, "€#,##0.00")]:
        cl = get_column_letter(col_i)
        c = ws_sum.cell(37, col_i, f"=SUM({cl}33:{cl}36)")
        c.number_format = fmt
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        c.alignment = Alignment(horizontal="right", vertical="center")
    for col_i in range(2, 8):
        ws_sum.cell(37, col_i).fill = PatternFill("solid", fgColor=TOTAL_BG)
        ws_sum.cell(37, col_i).border = TOTAL_BORDER
    ws_sum.row_dimensions[37].height = 22

    # Note box (row 39)
    ws_sum.row_dimensions[38].height = 10
    ws_sum.merge_cells("B39:I39")
    ws_sum["B39"] = (
        "Benchmark note: On the 38 overlapping SKUs also stocked by Baltic Bolt, POLT24 is cheaper on 36 of 38 "
        "(median 0.43× BB, saving €212.30 excl. VAT overall). Blue cells on 'Order List' are editable (Qty & POLT24 Quoted €/100)."
    )
    ws_sum["B39"].font = Font(name=FONT_FAMILY, size=9, italic=True, color="475569")
    ws_sum["B39"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws_sum.row_dimensions[39].height = 28

    # ============================================================
    # TAB 2: Order List (39 SKUs)
    # ============================================================
    ws_ord = wb.create_sheet("Order List")
    setup_print(ws_ord, landscape=True)

    ord_headers = [
        "Item ID", "Category", "Standard", "Size", "Len (mm)", "POLT24 SKU",
        "Grade", "Drive", "Order Qty\n(editable)", "Live Stock\n(20 Dec)", "Shortfall\n(pcs)",
        "Stock Status", "Web €/100\n(excl. VAT)", "Web Line\n(excl. VAT)", "Quoted €/100\n(fill reply)",
        "Quoted Line\n(excl. VAT)", "Link", "Backup / Notes",
    ]
    # Wait — align columns cleanly with Summary references!
    # Summary referenced: A=ID, B=Category, D=Size, I=Qty, L=Status, M=Web Line, O=Quoted Line!
    # Let's place columns in exact match to Summary references:
    ord_headers = [
        "Item ID",        # A
        "Category",       # B
        "Standard",       # C
        "Size",           # D
        "Len (mm)",       # E
        "POLT24 SKU",     # F
        "Grade",          # G
        "Drive",          # H
        "Order Qty",      # I  (editable)
        "Live Stock",     # J
        "Shortfall",      # K
        "Stock Status",   # L
        "Web Line (€)",   # M  (excl. VAT) -> wait, put Unit Price before Line? Better: fix Summary ref!
    ]
    # Actually better column order for humans: Unit Price (M) THEN Line Total (N), Quoted Unit (O), Quoted Line (P)!
    # Let's update Summary formulas to N (Web Line) & P (Quoted Line) right here cleanly!
    ord_headers = [
        "Item ID",            # A
        "Category",           # B
        "Standard",           # C
        "Size",               # D
        "Len\n(mm)",          # E
        "POLT24 SKU",         # F
        "Grade",              # G
        "Drive",              # H
        "Order Qty\n(edit)",  # I
        "Live Stock\n(20 Dec)", # J
        "Shortfall",          # K
        "Stock Status",       # L
        "Web €/100\n(excl.)", # M
        "Web Line\n(excl. €)", # N
        "Quoted €/100\n(reply)", # O
        "Quoted Line\n(excl. €)", # P
        "Link",               # Q
        "Backup / Notes",     # R
    ]
    # Update Summary cells that summed Web Line (M -> N) and Quoted Line (O -> P)!
    ws_sum["F6"] = f"=SUM('Order List'!N2:N{last_row})"
    for rr in range(16, 22):
        ws_sum.cell(rr, 5, f"=SUMIF('Order List'!$B$2:$B${last_row},B{rr},'Order List'!$N$2:$N${last_row})")
    for rr in range(33, 37):
        ws_sum.cell(rr, 5, f"=SUMIF('Order List'!$D$2:$D${last_row},B{rr},'Order List'!$N$2:$N${last_row})")
        ws_sum.cell(rr, 7, f"=SUMIF('Order List'!$D$2:$D${last_row},B{rr},'Order List'!$P$2:$P${last_row})")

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
            it["id"],
            it["cat"],
            it["matched_std"],
            it["sz"],
            it["ln"] if it["ln"] is not None else "—",
            it["sku"],
            it["grade"],
            it["drive"],
            it["qty"],
            it["stock"],
            f"=MAX(0,I{r_i}-J{r_i})",
            f'=IF(J{r_i}>=I{r_i},"OK","LOW STOCK")',
            round(it["p24"], 2),
            f"=M{r_i}*(I{r_i}/100)",
            None,
            f'=IF(ISNUMBER(O{r_i}),O{r_i}*(I{r_i}/100),"")',
            "Open",
            it["backup_note"],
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

        # Styling accents
        ws_ord.cell(r_i, 1).font = Font(name=FONT_FAMILY, size=9, bold=True, color=HEADER_BLUE)
        ws_ord.cell(r_i, 2).fill = CAT_TAG_FILL.get(it["cat"], row_bg)
        ws_ord.cell(r_i, 2).font = Font(name=FONT_FAMILY, size=9, bold=True, color="1E293B")
        ws_ord.cell(r_i, 5).number_format = "0" if it["ln"] is not None else "@"
        ws_ord.cell(r_i, 9).fill = PatternFill("solid", fgColor=INPUT_BG)
        ws_ord.cell(r_i, 9).number_format = "#,##0"
        ws_ord.cell(r_i, 10).number_format = "#,##0"
        ws_ord.cell(r_i, 11).number_format = "#,##0"
        ws_ord.cell(r_i, 13).number_format = "€#,##0.00"
        ws_ord.cell(r_i, 14).number_format = "€#,##0.00"
        ws_ord.cell(r_i, 15).fill = PatternFill("solid", fgColor=INPUT_BG)
        ws_ord.cell(r_i, 15).number_format = "€#,##0.00"
        ws_ord.cell(r_i, 16).number_format = "€#,##0.00"
        # Static visual fill matching dynamic formula outcome
        if it["stock"] >= it["qty"]:
            ws_ord.cell(r_i, 12).fill = PatternFill("solid", fgColor=OK_BG)
            ws_ord.cell(r_i, 12).font = Font(name=FONT_FAMILY, size=9, bold=True, color=OK_FG)
        else:
            ws_ord.cell(r_i, 12).fill = PatternFill("solid", fgColor=WARN_BG)
            ws_ord.cell(r_i, 12).font = Font(name=FONT_FAMILY, size=9, bold=True, color=WARN_FG)
        # Hyperlink
        link_cell = ws_ord.cell(r_i, 17)
        link_cell.hyperlink = it["url"]
        link_cell.font = Font(name=FONT_FAMILY, size=9, color="1D4ED8", underline="single")
        ws_ord.cell(r_i, 18).font = Font(name=FONT_FAMILY, size=9, color="475569")

    # Totals Row
    tr = last_row + 1
    ws_ord.row_dimensions[tr].height = 24
    ws_ord.cell(tr, 1, "TOTAL")
    ws_ord.cell(tr, 2, f'=COUNTA(A2:A{last_row})&" SKUs"')
    ws_ord.cell(tr, 9, f"=SUM(I2:I{last_row})").number_format = "#,##0"
    ws_ord.cell(tr, 11, f"=SUM(K2:K{last_row})").number_format = "#,##0"
    ws_ord.cell(tr, 12, f'=COUNTIF(L2:L{last_row},"LOW STOCK")&" low"')
    ws_ord.cell(tr, 14, f"=SUM(N2:N{last_row})").number_format = "€#,##0.00"
    ws_ord.cell(tr, 16, f"=SUM(P2:P{last_row})").number_format = "€#,##0.00"
    for c_i in range(1, len(ord_headers) + 1):
        c = ws_ord.cell(tr, c_i)
        c.fill = PatternFill("solid", fgColor=TOTAL_BG)
        c.border = TOTAL_BORDER
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        if c_i in (9, 11, 14, 16):
            c.alignment = Alignment(horizontal="right", vertical="center")
        elif c_i in (12,):
            c.alignment = Alignment(horizontal="center", vertical="center")

    # Incl. VAT row right below total
    vr = tr + 1
    ws_ord.row_dimensions[vr].height = 22
    ws_ord.cell(vr, 13, "Incl. 24% VAT:").alignment = Alignment(horizontal="right", vertical="center")
    ws_ord.cell(vr, 13).font = Font(name=FONT_FAMILY, size=9, bold=True, color=HEADER_BLUE)
    c_nv = ws_ord.cell(vr, 14, f"=N{tr}*(1+Summary!$C$10)")
    c_nv.number_format = "€#,##0.00"
    c_nv.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    c_nv.alignment = Alignment(horizontal="right", vertical="center")
    c_pv = ws_ord.cell(vr, 16, f"=IF(P{tr}>0,P{tr}*(1+Summary!$C$10),\"\")")
    c_pv.number_format = "€#,##0.00"
    c_pv.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    c_pv.alignment = Alignment(horizontal="right", vertical="center")
    for c_i in (13, 14, 15, 16):
        ws_ord.cell(vr, c_i).fill = PatternFill("solid", fgColor=SUBHEADER)
        ws_ord.cell(vr, c_i).border = CELL_BORDER

    ord_widths = [9, 14, 12, 7, 7, 22, 8, 7, 11, 11, 10, 13, 12, 13, 13, 13, 8, 44]
    for c_i, w in enumerate(ord_widths, 1):
        ws_ord.column_dimensions[get_column_letter(c_i)].width = w
    ws_ord.freeze_panes = "A2"
    ws_ord.auto_filter.ref = f"A1:R{last_row}"

    # ============================================================
    # TAB 3: Optional Extras (8 cheap SKUs <= €0.05/pc)
    # ============================================================
    ws_ext = wb.create_sheet("Optional Extras")
    setup_print(ws_ext, landscape=True)

    ext_headers = ["Item ID", "Category", "Standard", "Size", "Len (mm)", "POLT24 SKU", "Grade", "Suggested Qty", "Live Stock", "Web €/100 (excl.)", "Est. Line (€)", "Link", "Why Consider"]
    ws_ext.append(ext_headers)
    ws_ext.row_dimensions[1].height = 26
    for c_i in range(1, len(ext_headers) + 1):
        c = ws_ext.cell(1, c_i)
        c.fill = PatternFill("solid", fgColor=HEADER_BLUE)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = CELL_BORDER

    why_map = {
        "B-015": "Very short M3 for thin PCBs / brackets",
        "B-023": "Intermediate M3 length between 16 & 20 mm",
        "B-042": "Common M5 motor / extrusion mount length",
        "B-125": "Low-profile M5 for aluminum extrusion panels",
        "B-126": "Cheap 10.9 M5 low-profile button head",
        "WN-005": "Ultra-cheap M5 A2 washer (0.65¢/pc)",
        "WN-031": "Cheap M5 Nyloc nut for vibration-prone joints",
        "WN-032": "Cheap M6 Nyloc nut for frames (no bolts needed yet)",
    }
    for r_i, it in enumerate(extras, start=2):
        ws_ext.row_dimensions[r_i].height = 20
        row_bg = PatternFill("solid", fgColor=ZEBRA) if r_i % 2 == 1 else PatternFill("solid", fgColor="FFFFFF")
        vals = [
            it["id"], it["cat"], it["matched_std"], it["sz"],
            it["ln"] if it["ln"] is not None else "—",
            it["sku"], it["grade"], it["qty"], it["stock"],
            round(it["p24"], 2), f"=J{r_i}*(H{r_i}/100)", "Open", why_map.get(it["id"], ""),
        ]
        for c_i, val in enumerate(vals, 1):
            cell = ws_ext.cell(r_i, c_i, val)
            cell.border = CELL_BORDER
            cell.fill = row_bg
            cell.font = Font(name=FONT_FAMILY, size=10, color="1E293B")
            if c_i in (1, 3, 4, 5, 7, 12):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_i in (8, 9, 10, 11):
                cell.alignment = Alignment(horizontal="right", vertical="center")
        ws_ext.cell(r_i, 8).fill = PatternFill("solid", fgColor=INPUT_BG)
        ws_ext.cell(r_i, 8).number_format = "#,##0"
        ws_ext.cell(r_i, 9).number_format = "#,##0"
        ws_ext.cell(r_i, 10).number_format = "€#,##0.00"
        ws_ext.cell(r_i, 11).number_format = "€#,##0.00"
        lc = ws_ext.cell(r_i, 12)
        lc.hyperlink = it["url"]
        lc.font = Font(name=FONT_FAMILY, size=9, color="1D4ED8", underline="single")

    etr = len(extras) + 2
    ws_ext.row_dimensions[etr].height = 22
    ws_ext.cell(etr, 1, "TOTAL").font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
    ws_ext.cell(etr, 8, f"=SUM(H2:H{etr-1})").number_format = "#,##0"
    ws_ext.cell(etr, 11, f"=SUM(K2:K{etr-1})").number_format = "€#,##0.00"
    for c_i in range(1, len(ext_headers) + 1):
        c = ws_ext.cell(etr, c_i)
        c.fill = PatternFill("solid", fgColor=TOTAL_BG)
        c.border = TOTAL_BORDER
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        if c_i in (8, 11):
            c.alignment = Alignment(horizontal="right", vertical="center")

    ext_widths = [9, 14, 12, 7, 9, 22, 8, 13, 10, 14, 12, 8, 42]
    for c_i, w in enumerate(ext_widths, 1):
        ws_ext.column_dimensions[get_column_letter(c_i)].width = w
    ws_ext.freeze_panes = "A2"

    # ============================================================
    # TAB 4: Email Draft (EN + EE)
    # ============================================================
    ws_em = wb.create_sheet("Email Draft")
    setup_print(ws_em, landscape=False)
    ws_em.column_dimensions["A"].width = 2
    ws_em.column_dimensions["B"].width = 16
    ws_em.column_dimensions["C"].width = 88
    ws_em.column_dimensions["D"].width = 2

    ws_em.merge_cells("B2:C2")
    ws_em["B2"] = "POLT24 Bulk Discount Email Drafts (English & Estonian)"
    ws_em["B2"].font = Font(name=FONT_FAMILY, size=15, bold=True, color="FFFFFF")
    ws_em["B2"].fill = PatternFill("solid", fgColor=NAVY)
    ws_em["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_em.row_dimensions[2].height = 32

    ws_em["B4"] = "To:"
    ws_em["C4"] = "info@polt24.ee"
    ws_em["B5"] = "Attachment:"
    ws_em["C5"] = "POLT24_Robotics_RFQ.xlsx  (tab 'Order List' — 39 SKUs / 7,900 pcs)"
    for rr in (4, 5):
        ws_em[f"B{rr}"].font = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY)
        ws_em[f"B{rr}"].fill = PatternFill("solid", fgColor=SUBHEADER)
        ws_em[f"B{rr}"].border = CELL_BORDER
        ws_em[f"C{rr}"].font = Font(name=FONT_FAMILY, size=10, color="1E293B")
        ws_em[f"C{rr}"].border = CELL_BORDER
        ws_em.row_dimensions[rr].height = 20

    en_subject = "Bulk Discount Request: M2–M4 Fastener Bundle for Robotics Workshop (39 SKUs / 7,900 pcs)"
    en_body = (
        "Hello POLT24 team,\n\n"
        "We are stocking a robotics workshop and would like to request a bulk/bundle quote for the "
        "39 SKUs (7,900 pcs total, M2–M4) listed in the attached spreadsheet (POLT24_Robotics_RFQ.xlsx, 'Order List' tab).\n\n"
        "A few quick notes:\n"
        "1. Pricing: Please share your best discounted prices (€/100 pcs excl. VAT) in column O.\n"
        "2. Low-stock items: A handful of A2 items currently show less than our target quantity online "
        "(e.g., ISO7380-1-M3X10-A2, M3X12-A2, M3X16-A2, M4X12-A2, 10642-M3X8-A2, 934-M3-A2). "
        "We are not in a rush, so please let us know restock ETAs — or quote the in-stock alternatives noted in column R.\n"
        "3. Material flexibility: Equivalent 8.8 / 10.9 / A2 stainless in hex or Torx drive is fine where cheaper or in stock.\n"
        "4. Invoice / delivery: Please confirm VAT invoice availability and shipping/pickup options in Tallinn.\n\n"
        "Thank you in advance!\n"
        "[Your Name]\n"
        "[Phone / Workshop or Company Name]"
    )
    ee_subject = "Hinnapäring: M2–M4 kinnitusvahendite komplekttellimus robootikatöökotta (39 rida / 7 900 tk)"
    ee_body = (
        "Tere, POLT24 meeskond!\n\n"
        "Varustame robootikatöökoda ning soovime küsida komplekttellimuse sooduspakkumist lisatud tabelis "
        "(POLT24_Robotics_RFQ.xlsx, leht 'Order List') toodud 39 tootele (kokku 7 900 tk, suurused M2–M4).\n\n"
        "Lisamärkused:\n"
        "1. Hinnad: Palume võimalusel märkida soodushinnad (€/100 tk KM-ta) veergu O.\n"
        "2. Väikese laoseisuga read: Mõnel A2 tootel on e-poes hetkel vähem laos kui soovitud kogus "
        "(nt ISO7380-1-M3X10-A2, M3X12-A2, M3X16-A2, M4X12-A2, 10642-M3X8-A2, 934-M3-A2). "
        "Meil ei ole tarnega kiiret — palume märkida eeldatav tarneaeg või pakkuda veerus R toodud laosolevat alternatiivi.\n"
        "3. Asendused: Sisekuuskant- (Hex) või Torx-peaga 8.8 / 10.9 / A2 roostevaba alternatiivid sobivad, kui need on soodsamad või kohe laos.\n"
        "4. Arve ja tarne: Palume kinnitada käibemaksuga arve ning tarne/järeletulemise tingimused Tallinnas.\n\n"
        "Ette tänades,\n"
        "[Teie nimi]\n"
        "[Telefon / Töökoda või ettevõte]"
    )

    sections = [
        (7, "ENGLISH DRAFT", en_subject, en_body, 225),
        (11, "ESTONIAN DRAFT (EESTI KEELES)", ee_subject, ee_body, 215),
    ]
    for start_r, header, subj, body, body_h in sections:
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

    out_path = Path(args.out)
    if not out_path.is_absolute():
        out_path = OUTPUT_DIR / out_path if out_path.parent == Path(".") else ROOT / out_path
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    tot = sum(it["unit_100"] * it["qty"] / 100.0 for it in main_items)
    pcs = sum(it["qty"] for it in main_items)
    sup_counts = defaultdict(int)
    sup_tots = defaultdict(float)
    for it in main_items:
        sup_counts[it["supplier"]] += 1
        sup_tots[it["supplier"]] += it["unit_100"] * it["qty"] / 100.0
    print(f"Saved {out_path.name}: {len(main_items)} SKUs, {pcs:,} pcs, €{tot:.2f} excl. / €{tot*(1+VAT_RATE):.2f} incl. VAT | extras={len(extras)}")
    if len(sup_counts) > 1:
        print("  Split:", ", ".join(f"{k}: {sup_counts[k]} SKUs (€{sup_tots[k]:.2f})" for k in sorted(sup_counts)))
        if min(sup_tots.values()) < 10.0:
            print("  [SPLIT_WARNING] One supplier subtotal is < €10 excl. VAT — verify extra pickup/courier cost doesn't erase savings!")


def parse_args() -> argparse.Namespace:
    ap = argparse.ArgumentParser(description="Build a trimmed robotics fastener RFQ workbook from ./cache/.")
    ap.add_argument("--max-pc", type=float, default=0.05, help="Max €/pc excl. VAT for M2–M4 (default: 0.05)")
    ap.add_argument("--max-pc-m5", type=float, default=0.10, help="Max €/pc excl. VAT for M5 when --include-m5 is set (default: 0.10)")
    ap.add_argument("--m23-cap", type=int, default=250, help="Max qty per M2/M2.5/M3 SKU (default: 250)")
    ap.add_argument("--m4-cap", type=int, default=200, help="Max qty per M4 SKU (default: 200)")
    ap.add_argument("--m5-cap", type=int, default=100, help="Max qty per M5 SKU (default: 100)")
    ap.add_argument("--include-m5", action="store_true", help="Include M5 fasteners")
    ap.add_argument("--include-bb", action="store_true", help="Allow Baltic Bolt SKUs alongside POLT24")
    ap.add_argument("--grade", choices=["any", "zp", "a2", "alloy"], default="any", help="Grade filter (default: any)")
    ap.add_argument("--allow-a2", action=argparse.BooleanOptionalAction, default=True, help="Allow A2 stainless (default: True)")
    ap.add_argument("--allow-a4", action=argparse.BooleanOptionalAction, default=True, help="Allow A4 stainless to compete on price (default: True)")
    ap.add_argument("--max-cache-age-days", type=int, default=14, help="Warn if cache is older than N days (default: 14)")
    ap.add_argument("--out", default=str(DEFAULT_OUT_XLSX.name), help="Output xlsx path (default: POLT24_Robotics_RFQ.xlsx)")
    return ap.parse_args()


if __name__ == "__main__":
    build_workbook(parse_args())
