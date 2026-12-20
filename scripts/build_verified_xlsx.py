"""Build Metric_Fastener_RFQ_Verified.xlsx from cached parse + enrichment outputs.

Never modifies the original workbook. Copies it first, opens with
openpyxl.load_workbook(..., data_only=False), strictly preserves every formula,
updates cols K/M/O/V + Summary status text G17/G18/G20, and appends Scrape_Log
and All_Variants tabs.
"""

from __future__ import annotations

import json
import shutil
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
WORKBOOK_SRC = ROOT / "source" / "Metric Fastener Bulk RFQ Bundle (M2\u2013M8).xlsx"
OUTPUT_DIR = ROOT / "output"
WORKBOOK_OUT = OUTPUT_DIR / "Metric_Fastener_RFQ_Verified.xlsx"
CACHE_DIR = ROOT / "cache"

HEADER_FILL = PatternFill("solid", fgColor="FF3C5E8F")
HEADER_FONT = Font(color="FFFFFFFF", bold=True, size=10)
ALT_FILL = PatternFill("solid", fgColor="FFF8F8FF")
WARN_FILL = PatternFill("solid", fgColor="FFFFF2CC")
ERR_FILL = PatternFill("solid", fgColor="FFFCE4D6")
OK_FILL = PatternFill("solid", fgColor="FFE2EFDA")


def fmt_bb_note(r: dict[str, Any], enrich: dict[str, Any]) -> str:
    st = r["status"]
    sku = r["matched_sku"]
    if st == "NOT_FOUND":
        return f"BB: NOT_FOUND ({r['ts'][:10]})"
    en = enrich.get(sku, {})
    tallinn = en.get("tallinn_stock", "")
    parts = [f"BB {sku}"]
    if r.get("grade"):
        parts.append(r["grade"])
    if r.get("drive") == "TX":
        parts.append("TX Pan" if "14583" in r.get("matched_std", "") else "TX")
    if r.get("form_note"):
        parts.append(r["form_note"])
    if r.get("pack_size"):
        parts.append(f"PU=S {r['pack_size']}")
    if st == "OK":
        stock_txt = f"TLN:{tallinn}" if tallinn else ""
        tot_txt = f"tot:{int(r['avail_qty'])}" if r.get("avail_qty") != "" else ""
        st_join = "/".join(x for x in (stock_txt, tot_txt) if x)
        if st_join:
            parts.append(st_join)
        if en.get("vat_check") == "DISCREPANCY":
            parts.append("VAT_DIFF!")
    else:
        parts.append(st)
    if r.get("unit_flag"):
        parts.append(r["unit_flag"])
    parts.append(r["ts"][:10])
    return " | ".join(parts)


def fmt_p24_note(r: dict[str, Any]) -> str:
    st = r["status"]
    sku = r["matched_sku"]
    if st == "NOT_FOUND":
        return f"P24: NOT_FOUND ({r['ts'][:10]})"
    parts = [f"P24 {sku}"]
    if r.get("grade"):
        parts.append(r["grade"])
    if r.get("drive") == "TX":
        parts.append("TX")
    if r.get("form_note"):
        parts.append(r["form_note"])
    if st == "OK":
        parts.append(f"stk:{int(r['avail_qty'])}")
    else:
        parts.append(st)
    if r.get("unit_flag"):
        parts.append(r["unit_flag"])
    parts.append(r["ts"][:10])
    return " | ".join(parts)


def build_k_note(bb_r: dict[str, Any], p24_r: dict[str, Any], orig_k: str) -> str:
    segs = []
    if bb_r["status"] == "OK":
        s = f"BB: {bb_r['matched_sku']} ({bb_r['grade']}"
        if bb_r["drive"] == "TX":
            s += " TX"
        s += f", €{bb_r['price_100_excl']:.2f})"
        if bb_r.get("alt_summary"):
            s += f" [alts: {bb_r['alt_summary']}]"
        segs.append(s)
    elif bb_r["status"] in ("ON_REQUEST", "GRADE_ONLY_A4", "NEEDS_REVIEW") and bb_r.get("matched_sku"):
        segs.append(f"BB {bb_r['status']}: {bb_r['matched_sku']} ({bb_r['grade']}, €{bb_r['ref_price_100_excl']:.2f})")

    if p24_r["status"] == "OK":
        s = f"P24: {p24_r['matched_sku']} ({p24_r['grade']}, €{p24_r['price_100_excl']:.2f})"
        if p24_r.get("alt_summary"):
            s += f" [alts: {p24_r['alt_summary']}]"
        segs.append(s)
    elif p24_r["status"] in ("OOS", "GRADE_ONLY_A4", "NEEDS_REVIEW") and p24_r.get("matched_sku"):
        segs.append(f"P24 {p24_r['status']}: {p24_r['matched_sku']} ({p24_r['grade']}, €{p24_r['ref_price_100_excl']:.2f})")

    if not segs:
        return orig_k or ""
    return " || ".join(segs)


def add_styled_sheet(wb: openpyxl.Workbook, title: str, headers: list[str], rows: list[list[Any]], widths: list[int], status_col: int | None = None) -> None:
    if title in wb.sheetnames:
        del wb[title]
    ws = wb.create_sheet(title=title)
    ws.append(headers)
    for col_i, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_i)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28

    for r_i, row in enumerate(rows, start=2):
        ws.append(row)
        if r_i % 2 == 0:
            for c_i in range(1, len(headers) + 1):
                ws.cell(row=r_i, column=c_i).fill = ALT_FILL
        if status_col is not None:
            sc = ws.cell(row=r_i, column=status_col)
            val = str(sc.value or "")
            if val == "OK":
                sc.fill = OK_FILL
            elif val in ("ON_REQUEST", "OOS", "GRADE_ONLY_A4", "NEEDS_REVIEW"):
                sc.fill = WARN_FILL
            elif val in ("BLOCKED",):
                sc.fill = ERR_FILL

    for c_i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c_i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(2, len(rows)+1)}"


def main() -> int:
    pm = json.loads((CACHE_DIR / "parsed_matches.json").read_text(encoding="utf-8"))
    enrich_path = CACHE_DIR / "bb_enriched.json"
    enrich = json.loads(enrich_path.read_text(encoding="utf-8")) if enrich_path.exists() else {}

    # Copy original workbook untouched -> WORKBOOK_OUT
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    shutil.copy2(WORKBOOK_SRC, WORKBOOK_OUT)
    wb = openpyxl.load_workbook(WORKBOOK_OUT, data_only=False)

    # Index scrape_log by (item_id, supplier)
    log_map: dict[tuple[str, str], dict[str, Any]] = {}
    for r in pm["scrape_log"]:
        # Apply enriched direct excl. VAT price & Tallinn stock for BB OK rows
        if r["supplier"] == "Baltic Bolt" and r["matched_sku"] in enrich:
            en = enrich[r["matched_sku"]]
            r["tallinn_stock"] = en.get("tallinn_stock", "")
            r["vat_check"] = en.get("vat_check", "")
            r["vat_diff"] = en.get("vat_diff")
            if en.get("api_excl_100") is not None and r["status"] == "OK":
                # Direct Hind KM-ta per prompt rule!
                r["price_100_excl"] = en["api_excl_100"]
                r["vat_basis"] = f"BB API Hind KM-ta direct (check={en.get('vat_check')}, diff={en.get('vat_diff')})"
            elif r["status"] == "OK":
                r["vat_basis"] = "by-group priceWithVat / 1.24"
        else:
            r["tallinn_stock"] = ""
            r["vat_check"] = ""
            r["vat_diff"] = None
        log_map[(r["item_id"], r["supplier"])] = r

    # Update Bolts and Washers & Nuts — STRICTLY cols K (11), M (13), O (15), V (22) only!
    bb_ok_count = 0
    p24_ok_count = 0
    mix_ok_count = 0

    for item in pm["rfq_items"]:
        ws = wb[item["tab"]]
        r_idx = item["row"]
        item_id = str(ws.cell(row=r_idx, column=1).value or "").strip()
        assert item_id == item["id"], f"Row ID mismatch: {item['tab']} row {r_idx}: {item_id} != {item['id']}"

        bb_r = log_map[(item_id, "Baltic Bolt")]
        p24_r = log_map[(item_id, "POLT24")]

        # Col K: Known Ref. Note / SKU
        ws.cell(row=r_idx, column=11).value = build_k_note(bb_r, p24_r, item["orig_k"])

        # Col M: Baltic Bolt (€/100 excl. VAT) — number or blank
        m_cell = ws.cell(row=r_idx, column=13)
        if bb_r["status"] == "OK" and isinstance(bb_r["price_100_excl"], (int, float)):
            m_cell.value = round(float(bb_r["price_100_excl"]), 2)
            m_cell.number_format = "€#,##0.00"
            bb_ok_count += 1
        else:
            m_cell.value = None

        # Col O: POLT24 (€/100 excl. VAT) — number or blank
        o_cell = ws.cell(row=r_idx, column=15)
        if p24_r["status"] == "OK" and isinstance(p24_r["price_100_excl"], (int, float)):
            o_cell.value = round(float(p24_r["price_100_excl"]), 2)
            o_cell.number_format = "€#,##0.00"
            p24_ok_count += 1
        else:
            o_cell.value = None

        if bb_r["status"] == "OK" or p24_r["status"] == "OK":
            mix_ok_count += 1

        # Col V: Supplier Notes / PU=S Pack
        v_note = fmt_bb_note(bb_r, enrich) + " ;; " + fmt_p24_note(p24_r)
        ws.cell(row=r_idx, column=22).value = v_note

    # Update Summary & Suppliers static status text (G17, G18, G20 only; G19 is a formula — leave intact!)
    ws_sum = wb["Summary & Suppliers"]
    total_skus = len(pm["rfq_items"])
    ws_sum["G17"].value = f"Public Web Baseline ({bb_ok_count} of {total_skus} SKUs)"
    ws_sum["G18"].value = f"Public Web Baseline ({p24_ok_count} of {total_skus} SKUs)"
    ws_sum["G20"].value = f"Public Web Baseline ({mix_ok_count} of {total_skus} SKUs)"
    # Update explanatory note in B21
    ws_sum["B21"].value = (
        f"Note: Live public web baseline scraped 2026-12-20, normalized to €/100 pcs excl. 24% VAT. "
        f"BB: {bb_ok_count}/{total_skus}, POLT24: {p24_ok_count}/{total_skus}, Combined: {mix_ok_count}/{total_skus}. "
        f"See AUDIT_REPORT.md for common-SKU comparison & flags."
    )

    # Add Scrape_Log tab
    log_headers = [
        "Tab", "Item ID", "Supplier", "Status", "Matched SKU", "Matched Standard",
        "Grade/Finish", "Drive", "PU=S Pack", "Stock Info", "Raw Price String",
        "VAT Basis", "Parsed €/100 excl. VAT", "Anchor/Outlier Flag", "Source URL", "Timestamp",
    ]
    log_rows = []
    for r in pm["scrape_log"]:
        stock_info = ""
        if r["supplier"] == "Baltic Bolt" and r["matched_sku"]:
            tln = r.get("tallinn_stock", "")
            tot = r.get("avail_qty", "")
            oav = r.get("order_avail_qty", "")
            stock_info = f"Tallinn: {tln} | Avail: {tot} | OrderAvail: {oav}" if tln else f"Avail: {tot} | OrderAvail: {oav}"
        elif r["supplier"] == "POLT24" and r["matched_sku"]:
            stock_info = f"Stock: {r.get('avail_qty', '')} pcs"
        flags = []
        if r.get("unit_flag"):
            flags.append(r["unit_flag"])
        if r.get("vat_check") == "DISCREPANCY":
            flags.append(f"VAT_DIFF({r.get('vat_diff')})")
        if r.get("form_note"):
            flags.append(r["form_note"])
        if r.get("only_reasons") and r["status"] in ("GRADE_ONLY_A4", "NEEDS_REVIEW"):
            flags.append(",".join(r["only_reasons"]))
        log_rows.append([
            r["tab"], r["item_id"], r["supplier"], r["status"], r["matched_sku"], r["matched_std"],
            r["grade"], r["drive"], r["pack_size"], stock_info, r["raw_price_str"],
            r["vat_basis"], r["price_100_excl"], "; ".join(flags), r["url"], r["ts"],
        ])
    add_styled_sheet(
        wb, "Scrape_Log", log_headers, log_rows,
        [15, 9, 13, 14, 18, 13, 12, 7, 10, 28, 30, 32, 16, 22, 46, 21],
        status_col=4,
    )

    # Add All_Variants tab
    var_headers = [
        "Tab", "Item ID", "Supplier", "SKU", "Standard", "Product Name", "Grade/Finish",
        "Drive", "Form", "PU=S Pack", "Avail Qty", "In Stock", "Eligible (M/O)",
        "Exclusion Reason", "Raw Price String", "€/100 excl. VAT", "Source URL",
    ]
    var_rows = []
    for v in pm["all_variants"]:
        var_rows.append([
            v["tab"], v["item_id"], v["supplier"], v["sku"], v["standard"], v["name"],
            v["grade"], v["drive"], v["form_note"], v["pack_size"], v["avail_qty"],
            "Yes" if v["in_stock"] else "No", "Yes" if v["eligible"] else "No",
            v["excl_reason"], v["raw_price_str"], v["price_100_excl"], v["url"],
        ])
    add_styled_sheet(
        wb, "All_Variants", var_headers, var_rows,
        [15, 9, 13, 18, 12, 34, 12, 7, 9, 10, 10, 9, 12, 18, 28, 14, 46],
    )

    wb.save(WORKBOOK_OUT)
    print(f"Saved {WORKBOOK_OUT.name}: BB={bb_ok_count}/{total_skus}, POLT24={p24_ok_count}/{total_skus}, Mix={mix_ok_count}/{total_skus}, Log={len(log_rows)}, Variants={len(var_rows)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
