# Metric Fastener RFQ Workspace

Toolkit for scraping, verifying, comparing, and generating robotics-workshop metric fastener RFQ bundles from Estonian suppliers (**POLT24** & **Baltic Bolt**).

## Folder Layout
```text
Bolts/
├── AGENTS.md      # Workspace guardrails & buying defaults
├── README.md      # This overview
├── .agents/       # On-demand skill (fastener-rfq-bundle/SKILL.md)
├── source/        # Untouched original template workbook
├── output/        # Generated RFQ workbooks & AUDIT_REPORT.md
├── scripts/       # All 6 Python pipeline scripts
└── cache/         # Cached raw JSON/HTML responses + manifest.jsonl
```

## Quick Commands

**Build a lean bundle instantly from `./cache/`:**
```powershell
python scripts/build_polt24_rfq.py --max-pc 0.05 --m23-cap 250 --m4-cap 200 --out POLT24_Robotics_RFQ.xlsx
```
Other flags: `--include-m5`, `--max-pc-m5 0.10`, `--m5-cap 100`, `--include-bb`, `--grade any|zp|a2|alloy`, `--allow-a2` / `--no-a2`, `--max-cache-age-days 14`.

**Refresh live prices & stock (polite `0.5–1.2 s` delay):**
```powershell
python scripts/scrape_fasteners.py --bb-catalog-only
python scripts/scrape_fasteners.py --polt24-only
python scripts/parse_and_match.py
python scripts/enrich_bb_winners.py
python scripts/build_verified_xlsx.py
python scripts/verify_rfq.py
python scripts/build_polt24_rfq.py
```

> Open generated `.xlsx` files once in Excel or Google Sheets to recalculate cached formula display values (LibreOffice is not installed locally).
