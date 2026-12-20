---
name: fastener-rfq-bundle
description: >-
  Scrapes, matches, audits, and builds robotics-workshop metric fastener RFQ
  spreadsheets from Estonian suppliers (balticbolt.ee and polt24.ee). Use when
  refreshing fastener prices/stock, comparing suppliers, or generating a trimmed
  RFQ bundle and email draft.
---

# Fastener RFQ Bundle Workflow

All 6 scripts live in `scripts/` and resolve the workspace root via `Path(__file__).resolve().parent.parent` (no hardcoded Windows paths). Required Python packages: `openpyxl`, `httpx`, `beautifulsoup4` (Playwright is **not** needed).

Centralized VAT constant: **`VAT_RATE = 0.24`** (Estonia standard VAT rate as of 2026). Keep it defined in one constant per script (`parse_and_match.py`, `verify_rfq.py`, `build_polt24_rfq.py`) and double-check if Estonia's VAT rate changes.

## Pipeline Commands

1. **Refresh live catalogs (polite `0.5–1.2 s` delay, saved under `./cache/` + `manifest.jsonl`):**
   ```powershell
   python scripts/scrape_fasteners.py --bb-catalog-only   # Baltic Bolt: 273 leaf subgroups
   python scripts/scrape_fasteners.py --polt24-only       # POLT24: 6 English categories + product pages
   ```
   *(Skip when `./cache/` is fresh — check capture timestamp in `cache/manifest.jsonl` and warn if `> 14` days old.)*
2. **Parse & match variants offline:**
   ```powershell
   python scripts/parse_and_match.py
   ```
   Outputs `./cache/parsed_matches.json` (winners, `All_Variants`, and `PARSE_ERROR` counts).
3. **Enrich winning *and* low-stock backup Baltic Bolt SKUs:**
   ```powershell
   python scripts/enrich_bb_winners.py
   ```
   Fetches exact **Tallinn store stock** and direct **`Hind KM-ta` (excl. VAT)** cross-check (`±€0.02` on `priceBasis=100` figures) for winning SKUs, anchors, and any runner-up BB backup when `avail_qty < qty`.
4. **Build full comparison workbook & verify:**
   ```powershell
   python scripts/build_verified_xlsx.py
   python scripts/verify_rfq.py
   ```
   **Scope of `verify_rfq.py`:** Audits **`output/Metric_Fastener_RFQ_Verified.xlsx`** (OOXML integrity, formula preservation vs `source/`, 7 anchors, outliers, length monotonicity, `PARSE_ERROR` spike check, `PU=S` mismatches, common-SKU totals, updates `output/AUDIT_REPORT.md`). **Does not** audit `output/POLT24_Robotics_RFQ.xlsx` — run an XML + formula/sum smoke check on generated lean bundles.
5. **Build trimmed ready-to-send RFQ bundle:**
   ```powershell
   python scripts/build_polt24_rfq.py --max-pc 0.05 --m23-cap 250 --m4-cap 200 --out POLT24_Robotics_RFQ.xlsx
   ```
   *(Bare filenames for `--out` are saved under `output/`.)*
   Supported flags: `--max-pc` (default `0.05`, scoped to `M2–M4`), `--max-pc-m5` (default `0.10`, keeps `M5` from being wiped out when enabled), `--m23-cap` (`250`), `--m4-cap` (`200`), `--m5-cap` (`100`), `--include-m5`, `--include-bb`, `--allow-a2` / `--no-a2`, `--allow-a4` / `--no-a4`, `--grade` (`any|zp|a2|alloy`), `--max-cache-age-days` (`14`), `--out`.

*(Note: If `Bolts/` is ever placed under Git, add `./cache/`, `./output/`, and `__pycache__/` to `.gitignore`.)*

## Verified Site & API Cheatsheet

### Baltic Bolt (`balticbolt.ee`)
- **Do NOT use `/en/` prefix** on catalog URLs (returns `404`); use root URLs (`https://www.balticbolt.ee/...`).
- **Category tree:** `GET /api/CategoriesApi/GetProductGroupsTree?selectedCatId={58|64|65|...}`
- **Leaf group items:** `GET /api/ProductsAPI/by-group?groupId={id}&page={p}&pageSize=200`
  - **Pagination:** **`page` is 1-indexed** (`page=1, 2, ...`). Terminate when `page * 200 >= total` or `items` is empty. (16 of the 273 leaf subgroups exceed 200 items.)
  - **Normalization (`priceBasis`):** Observed values are **`100`** (`14,953` rows → price is already per 100 pcs) and **`1`** (`12` rows → per piece, must multiply by `100`). General formula: `price_100 = price * (100.0 / priceBasis)`. Flag any `priceBasis != 100` row.
  - **Pack-size fields (`PU=S`):** `itemsPerPack` is the factory box size (`PU=S`, e.g., `100/500/1000/5000/10000`). `orderedAmountOnlyByBoxAmount` is `False` across current public API rows (broken packs allowed online), **but** B2B bulk-discount quotes often enforce full `PU=S` boxes — always report the rounding delta.
- **Tallinn store stock:** `GET /api/ProductsAPI/{productId}` (`amounts[]` entry where `"tallinn"` in `localizedName.lower()`).
- **Direct excl. VAT (`Hind KM-ta`):** `GET /api/ProductsAPI/search?searchString={sku}&pageNo=1` (`price`, `priceBasis`). Assert `abs(round(priceWithVat / (1 + VAT_RATE), 2) - excl_100) <= 0.02`.
- **Auth quirk:** `/api/ProductGroupsAPI/GetProductGroupById` and `GetProductSubGroup` return `401` — do not call them.
- **Washer inner-hole mapping:** `DIN 125` and `DIN 9021` use hole diameters (`2.2`→M2, `2.7`→M2.5, `3.2`→M3, `4.3`→M4, `5.3`→M5, `6.4`→M6, `8.4`→M8); `ISO 7089`, `ISO 7093`, and `DIN 127` use nominal sizes.
- **Contact:** `balticbolt@balticbolt.ee`, Forelli 6, 10621 Tallinn, `+372 650 8960 / 650 8967`.

### POLT24 (`polt24.ee`)
- `/sitemap.xml` returns `404` and `robots.txt` has no `Sitemap:` directive (170 PrestaShop `Disallow:` rules — respect them).
- **English category URLs:** `26-cap-head-screws`, `27-button-head-screws`, `28-countersunk-screws`, `11-hexagonal-nuts`, `12-lock-nuts`, `16-flat-washers`.
- **Fetch scope:** Category listing pages are used only to collect `.html` product URLs via **`.product-miniature a[href$=".html"]`**, following pagination links matching `?page=N` (titles use Unicode `×`, e.g., `M2×8 mm`). Exact SKU, stock count, unit price, and specs are fetched from each individual product `.html` page (cached under `./cache/polt24/`).
- **Price parsing:** `.product-unit-price` shows `"€X per 100 pcs"` with `"Tax included"` (`gross / (1 + VAT_RATE)`). Only fall back to `.current-price-value * 100` if no `per 100` label exists (and flag `FALLBACK_PCS_X100`).
- **Stock parsing (`OOS` vs `PARSE_ERROR`):**
  - `stockQty` integer > 0 + `InStock` → `OK` (`in_stock=True`).
  - `stockQty is None` **AND** explicit `"out of stock"` in `stockText` or `"OutOfStock"` in JSON-LD `ldAvailability` → **`OOS`**.
  - `stockQty is None` **WITHOUT** explicit out-of-stock confirmation (missing DOM/JSON-LD) → **`PARSE_ERROR`** (never silently mark as `OOS`!). `verify_rfq.py` fails/flags if `PARSE_ERROR > 0`.
- **Not stocked:** `DIN 9021` (fender), `DIN 127` (spring), `DIN 439` (thin nut), `DIN 6923` (flange nut).
- **Contact:** `info@polt24.ee`, `+372 56203045`, Paepargi tn 47-9, 11417 Tallinn, Reg `14113110`, VAT `EE102823509`.

### Other Supplier Notes
- **Janere OÜ:** Use `janere@janere.eu` (verified for Janere Trade OÜ); `janek@janere.ee` is a board member email.
- **Knoke OÜ:** Verify before emailing — live `knoke.ee` shows `pood@knoke.ee` / `rein@knoke.ee` (older records show `tallinn@knoke.ee` / `kaubandus@knoke.ee`).

## Matching & `TX` Rules (`parse_and_match.py`)
- **Hard exclusions from quote cols (`M`/`O`):** fine-pitch (`fine`/`peen`), left-hand (`LH`), inch (`UNF`/`UNC`), `ISO 7380` **type 2** (flanged button head), exotic metals (`MS`, `AL`, `Cu`, `Ti`, `bronze`, `A5`, `Bumax`), specialty coatings (`HDG`, `flZn`, `8 TLP`), and **`4.8` mild steel**. All still recorded in `All_Variants` with `excl_reason`.
- **`A4` stainless rule:** `A4` competes directly on price alongside `A2` (and fills otherwise-OOS/missing rows) whenever stainless is allowed; on equal price, `A2` / `ZP` / `8.8` / `10.9` wins (`+1` tie-break penalty on `A4`). Tag `A4` clearly in notes (and pass `--no-a4` to `build_polt24_rfq.py` if you want to opt out).
- **`TX` (Torx) rule:** Allowed **only** when the template's `Substitute OK?` column (`I`) permits `TX` (currently `M2–M6` bolts; **not** `M8` Socket Cap `B-061`–`B-066`). On equal price, **`HEX` wins over `TX`** (`+50` tie-break penalty on `TX`). Always label `TX` (and `ISO 14583 Pan Head`) explicitly in col `V`.

## Template-Specific Map: `Metric Fastener Bulk RFQ Bundle (M2–M8).xlsx`
- `Bolts`: rows `2:134` (`B-001`–`B-133`, `25,600` pcs). Protected formula cols: `G, N, P, R, S, T, U` (shared formulas) + row `135` (`B135, J135, N135, P135, R135, T135`). Editable target cols: `K, M, O, V` (`L` unchanged unless discrepancy; `Q` blank for manual Supplier 3 quotes).
- `Washers & Nuts`: rows `2:44` (`WN-001`–`WN-043`, `11,000` pcs). Protected formula cols: `N, P, R, S, T, U` (shared formulas) + row `45` (`J45, N45, P45, R45, T45`; `B45` blank in source).
- `Summary & Suppliers`: `G17, G18, G20` are static strings updated with live coverage; **`G19` is a formula** (`=IF(E19>0,"Quoted ("&COUNT(Bolts!Q2:Q134)&" bolts)","Pending Quote")`) that ignores `'Washers & Nuts'!Q2:Q44` — **intentionally preserved** in `Metric_Fastener_RFQ_Verified.xlsx` to mirror source; report combined counts separately.
- Pre-existing OOXML quirks: 4 `table*.xml` ranges with `headerRowCount="0"` and 4 empty `drawing*.xml` files.

## Known DIN/ISO Caveats
- `ISO 7380-1` (domed button head, hex, `10.9/12.9`) is **not** dimensionally equivalent to `ISO 14583` (flat pan head, Torx, `4.8/8.8`).
- `ISO 10642` and `ISO 7380-1` officially start at **M3** — `M2`/`M2.5` are non-standard/low availability.
- `DIN 934` vs `ISO 4032` differ in nut height on `M5/M6/M8`; `DIN 127` is withdrawn (Form A vs B); `DIN 6923`/`EN 1661` serration is unspecified; `DIN 985` nylon inserts soften near hot motors/heaters.
