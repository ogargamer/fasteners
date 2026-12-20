"""Polite enrichment pass for winning Baltic Bolt SKUs & anchors.

Fetches:
  1. /api/ProductsAPI/{productId} -> exact Tallinn store stock & warehouse breakdown
  2. /api/ProductsAPI/search?searchString={code} -> direct Hind KM-ta (excl. VAT)
     to assert abs(round(priceWithVat / 1.24, 2) - excl_vat) <= 0.02.

Saves raw responses to ./cache/balticbolt/ and summary to ./cache/bb_enriched.json.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

from scrape_fasteners import BB_CACHE, CACHE_DIR, PoliteFetcher

ANCHOR_SKUS = {"23403010", "01303006", "01303008", "22703010", "22203010", "11403010", "23403008", "23403008M"}


def main() -> int:
    pm = json.loads((CACHE_DIR / "parsed_matches.json").read_text(encoding="utf-8"))
    item_qty = {it["id"]: int(it.get("qty") or 0) for it in pm.get("rfq_items", [])}
    # Unique winning OK SKUs, anchors, AND runner-up backups for low-stock winners (avail_qty < qty)
    targets: dict[str, dict[str, Any]] = {}
    low_stock_ids: set[str] = set()
    for row in pm["scrape_log"]:
        if row["supplier"] == "Baltic Bolt" and row["status"] == "OK" and row.get("productId"):
            targets[row["matched_sku"]] = {"sku": row["matched_sku"], "productId": row["productId"], "price_100_incl": row["price_100_incl"]}
            avail = float(row["avail_qty"]) if row.get("avail_qty") != "" else 0.0
            if avail < item_qty.get(row["item_id"], 0):
                low_stock_ids.add(row["item_id"])
    # Enrich runner-up eligible in-stock BB backups for any low-stock winning row
    if low_stock_ids:
        from collections import defaultdict
        backups_by_id: dict[str, list[dict[str, Any]]] = defaultdict(list)
        for v in pm["all_variants"]:
            if v["supplier"] == "Baltic Bolt" and v["item_id"] in low_stock_ids and v["in_stock"] and v["eligible"] and v.get("productId"):
                backups_by_id[v["item_id"]].append(v)
        for iid, vs in backups_by_id.items():
            vs.sort(key=lambda x: x["price_100_excl"])
            for v in vs[1:3]:  # up to 2 runner-ups per low-stock row
                if v["sku"] not in targets:
                    targets[v["sku"]] = {"sku": v["sku"], "productId": v["productId"], "price_100_incl": None}
    for v in pm["all_variants"]:
        if v["supplier"] == "Baltic Bolt" and v["sku"] in ANCHOR_SKUS and v.get("productId"):
            targets.setdefault(v["sku"], {"sku": v["sku"], "productId": v["productId"], "price_100_incl": None})

    print(f"Enriching {len(targets)} unique Baltic Bolt SKUs (incl. {len(low_stock_ids)} low-stock rows' backups, Tallinn stock + direct excl. VAT cross-check)...")
    fetcher = PoliteFetcher(BB_CACHE, min_delay=0.5, max_delay=0.9)
    enriched: dict[str, dict[str, Any]] = {}
    vat_mismatches = 0
    try:
        for idx, sku in enumerate(sorted(targets), 1):
            t = targets[sku]
            pid = t["productId"]
            rec: dict[str, Any] = {"sku": sku, "productId": pid, "tallinn_stock": "", "total_avail": None, "api_excl_100": None, "api_basis": None, "vat_check": "SKIPPED", "vat_diff": None}

            # 1. Warehouse detail (Tallinn store stock)
            st, txt, _ = fetcher.get(f"https://www.balticbolt.ee/api/ProductsAPI/{pid}", ext="json")
            if st == 200:
                d = json.loads(txt)
                rec["total_avail"] = d.get("availableAmount")
                rec["vat_rate"] = d.get("vat")
                for w in d.get("amounts") or []:
                    wname = str(w.get("localizedName") or "").lower()
                    if "tallinn" in wname:
                        rec["tallinn_stock"] = str(w.get("amount") or "")
                        break

            # 2. Direct search for exact SKU -> excl. VAT price (Hind KM-ta)
            st2, txt2, _ = fetcher.get(
                "https://www.balticbolt.ee/api/ProductsAPI/search",
                params={"searchString": sku, "pageNo": 1},
                ext="json",
            )
            if st2 == 200:
                sd = json.loads(txt2)
                for it in sd.get("items") or []:
                    if str(it.get("code") or "") == sku:
                        basis = int(it.get("priceBasis") or 100)
                        raw_p = float(it.get("price") or 0)
                        excl_100 = round(raw_p * (100.0 / basis), 2)
                        rec["api_excl_100"] = excl_100
                        rec["api_basis"] = basis
                        rec["api_raw_excl"] = raw_p
                        if t["price_100_incl"] is not None:
                            calc = round(t["price_100_incl"] / 1.24, 2)
                            diff = round(abs(calc - excl_100), 4)
                            rec["vat_diff"] = diff
                            if diff <= 0.02:
                                rec["vat_check"] = "OK"
                            else:
                                rec["vat_check"] = "DISCREPANCY"
                                vat_mismatches += 1
                                print(f"  [VAT_DIFF] {sku}: incl={t['price_100_incl']} /1.24={calc} vs api_excl={excl_100} (diff={diff})")
                        break

            enriched[sku] = rec
            if idx % 25 == 0 or idx == len(targets):
                print(f"  BB enrich progress: {idx}/{len(targets)} (vat_mismatches={vat_mismatches})")
    except RuntimeError as e:
        print(f"STOPPED: {e}", file=sys.stderr)
        (CACHE_DIR / "bb_enriched.json").write_text(json.dumps(enriched, ensure_ascii=False, indent=2), encoding="utf-8")
        return 2
    finally:
        fetcher.close()

    (CACHE_DIR / "bb_enriched.json").write_text(json.dumps(enriched, ensure_ascii=False, indent=2), encoding="utf-8")
    ok_cnt = sum(1 for v in enriched.values() if v["vat_check"] == "OK")
    print(f"Saved bb_enriched.json: {len(enriched)} SKUs, VAT check OK={ok_cnt}, discrepancies={vat_mismatches}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
