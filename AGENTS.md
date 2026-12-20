# Metric Fastener RFQ Workspace Rules

## Workbook, Data & Formula Safety
- **Never overwrite source workbooks** (e.g., `Metric Fastener Bulk RFQ Bundle (M2–M8).xlsx`). Always write to a new `.xlsx`.
- **Script-only, cached data:** Never type prices, SKUs, or stock numbers from memory. Parse strictly from `./cache/` and write via `openpyxl`. Leave price cells blank on miss (`NOT_FOUND`, `OOS`, `ON_REQUEST`, `PARSE_ERROR`).
- **Dynamic formula preservation:** Open existing workbooks with `openpyxl.load_workbook(..., data_only=False)`. Before editing, detect all `=...` formulas and OOXML shared-formula cells (`t="shared"`) and verify none are overwritten. Do **not** hardcode cell coordinates across templates — see `fastener-rfq-bundle` skill for the current `(M2–M8)` template map.
- **Known formula bugs in output copies:** Preserve source-template formulas intentionally by default so diffs stay clean; report any known bug (such as `Summary & Suppliers!G19` omitting `Washers & Nuts`) explicitly in the audit report and compute the true value separately. Only patch a formula in the output copy when the user asks.
- **Estonia VAT & units:** Normalize all quote columns to `€/100 pcs` **excluding Estonia VAT** (`VAT_RATE = 0.24` as of 2026 — keep as one centralized constant). Never mix per-piece or full-pack prices into comparison columns. Cross-check Baltic Bolt direct `Hind KM-ta` against `priceWithVat / (1 + VAT_RATE)` within `±€0.02` (applies to `priceBasis=100` figures).
- **Cache freshness:** Always print the `./cache/` capture timestamp (from `cache/manifest.jsonl`) in chat and write it into the generated workbook's `Summary` tab. Warn (without blocking) if the cache is older than **14 days** before sending a real RFQ. Prefer `--refresh` / dated snapshot folders over deleting `./cache/` when you want price-change history.
- **Apples-to-apples comparisons:** Whenever suppliers cover different SKU sets, always report **common-SKU** subtotals alongside raw totals.
- **Split-order sanity check:** Both Baltic Bolt (`Forelli 6`) and POLT24 (`Paepargi tn 47-9`) are in Tallinn. Flag when cross-supplier savings are small (roughly `< €5–€10` excl. VAT) so an extra pickup trip or courier fee doesn't wipe out the savings.
- **Local recalculation (machine-specific):** LibreOffice (`soffice.exe`) is not installed on this PC — remind the user to open generated `.xlsx` files once in Excel or Google Sheets to refresh cached formula display values.

## Default Robotics Workshop Preferences
Apply these defaults when building or trimming a fastener bundle unless the user overrides:
- **Drive:** Prefer **hex socket** for driver consistency; accept **Torx (`TX`)** as a fallback only when hex is missing, out of stock, or materially pricier (and tag `TX` clearly in notes).
- **Grade / finish & nuts:**
  - Bolts: prefer **`8.8` / `10.9` zinc-plated steel** or **`A2` stainless** (`A2-70`); **`12.9`** alloy acceptable when cheaper or required (note black oxide rusts easily in damp workshops); **`A4` stainless** (`A4-70/80`) competes directly on price alongside `A2` (and may fill otherwise-missing/OOS rows) — break equal-price ties in favor of `A2` / `8.8` / `10.9` / `ZP`, and tag `A4` clearly in notes. Exclude **`4.8` mild steel** (unless user opts in).
  - Washers & nuts: **`A2` stainless**, **`A4` stainless** (when cheaper or only in-stock option), or **zinc-plated Class 8 / 04 steel**; prefer standard **`DIN 934` hex** + **`DIN 985` nyloc** mix (note nylon inserts soften near hot motors/heaters).
- **Sizes & quantity caps:** Focus on **`M2–M4`** (bigger bolts `M5–M8` optional / buy exact sizes as needed). Default caps: `M2–M3 ≤ 500` (`200–250` for lean bundles), `M4 ≤ 200`, `M5+ ≤ 100`.
- **Head selection:** Keep affordable **Countersunk (`ISO 10642`)**, and pick whichever is **cheaper** between **Button Head (`ISO 7380-1`)** and **Socket Cap (`DIN 912`)** per `(size, length)`.
- **Unit-cost ceiling:** Default **`≤ €0.05/pc` (`€5.00/100 pcs`) excl. VAT for `M2–M4`**. When the user explicitly requests `M5–M8` or specialty fasteners, **flag** items above the ceiling rather than silently dropping them.
- **Stock & pack sizes:** Always flag low-stock lines (`stock < qty`) with verified in-stock backups, and flag Baltic Bolt `PU=S` full-pack rounding costs.
- **Deliverable format:** Ready-to-send RFQ workbooks use live formulas with `Summary`, `Order List`, `Optional Extras`, and `Email Draft` (EN & EE) tabs plus clickable product URLs.
