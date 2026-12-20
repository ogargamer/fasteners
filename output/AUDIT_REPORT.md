# Metric Fastener RFQ Audit Report

---

## 7. Live Verification & Scraping Results (2026-12-20)

**Output Workbook:** `Metric_Fastener_RFQ_Verified.xlsx`  
**OOXML Zip/XML Check:** PASS (0 corrupt entries, 0 parse errors)  
**Formula Preservation Check:** PASS

| Sheet | Original Formulas | Verified Formulas | Missing | Added |
|---|---:|---:|---:|---:|
| `Summary & Suppliers` | 71 | 71 | 0  | 0 |
| `Bolts` | 937 | 937 | 0  | 0 |
| `Washers & Nuts` | 263 | 263 | 0  | 0 |

> **LibreOffice Note:** `soffice.exe` is not installed on this PC. Open `Metric_Fastener_RFQ_Verified.xlsx` once in Excel or Google Sheets to recalculate cached formula values and verify zero `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, or `#N/A` errors (and no Excel repair warnings around the 4 pre-existing `table*.xml` ranges).

### 7.1 Coverage Summary
| Supplier | `OK` (in col M/O) | `ON_REQUEST` / `OOS` | `NOT_FOUND` | `GRADE_ONLY_A4` | `PARSE_ERROR` | `NEEDS_REVIEW` |
|---|---:|---:|---:|---:|---:|---:|
| **Baltic Bolt** | **162 / 176** | 12 | 2 | 0 | 0 | 0 |
| **POLT24** | **80 / 176** | 1 | 95 | 0 | 0 | 0 |
| **Combined (at least 1)** | **163 / 176** | — | 13 | — | — |

- **Baltic Bolt VAT Cross-Check (`Hind KM-ta` direct vs `priceWithVat / 1.24`):** `157` OK, `0` discrepancies (tolerance `±€0.02`).
- **POLT24 Unit Basis:** All `296` fetched pages had explicit `per 100 pcs` + `Tax included` (0 fallback `×100` conversions).
- **`All_Variants` tab:** `3280` discovered variants across both suppliers.
- **Supplier 3 (col `Q`):** Confirmed 100% blank.

### 7.2 Recomputed Totals (Python Independent Calculation)
| Scenario | Bolts (excl. VAT) | Washers & Nuts (excl. VAT) | Combined (excl. VAT) | Combined (incl. 24% VAT) | Coverage |
|---|---:|---:|---:|---:|---|
| **Baltic Bolt** | €1,697.53 | €246.56 | €1,944.09 | €2,410.67 | 162 / 176 |
| **POLT24** | €555.19 | €94.84 | €650.03 | €806.04 | 80 / 176 |
| **Mix & Match (Best)** | €1,357.12 | €222.94 | €1,580.06 | €1,959.27 | 163 / 176 |

**Apples-to-Apples Common-SKU Comparison (79 SKUs priced & in stock at BOTH suppliers):**
- **Baltic Bolt:** €957.17 excl. / €1,186.89 incl. VAT (`18` cheaper)
- **POLT24:** €648.03 excl. / €803.56 incl. VAT (`61` cheaper)
- **Mix & Match on Common SKUs:** €591.14 excl. / €733.01 incl. VAT (`0` exact ties — awarded to Baltic Bolt by formula `U`)

### 7.3 Anchor Verification (7 SKUs vs Dec 20, 2026 Baseline)
| Item ID | Supplier | Anchor SKU | Anchor €/100 excl. | Live Anchor €/100 excl. | Placed in M/O | Result |
|---|---|---|---:|---:|---:|---|
| `B-080` | Baltic Bolt | `23403010` | €5.00 | €5.00 | €5.00 | PASS (exact in M/O) |
| `B-079` | Baltic Bolt | `23403008` | €4.93 | €4.93 | €4.93 | PASS (exact in M/O) |
| `B-078` | Baltic Bolt | `01303006` | €25.99 | €25.99 | €6.38 | PASS (cheaper 8.8 ZP €6.38 beat A4 €25.99) |
| `B-019` | POLT24 | `912-M3X10-A2` | €2.88 | €2.88 | €2.88 | PASS (exact in M/O) |
| `B-002` | POLT24 | `912-M2X5-A2` | €2.88 | €2.88 | €2.88 | PASS (exact in M/O) |
| `B-008` | POLT24 | `912-M2.5X5-12.9` | €13.62 | €13.62 | €2.88 | PASS (anchor live €13.62; cheaper eligible €2.88 placed in M/O) |
| `B-012` | POLT24 | `912-M2.5X12-12.9` | €11.97 | €11.97 | €3.30 | PASS (anchor live €11.97; cheaper eligible €3.30 placed in M/O) |

### 7.4 Flagged Outliers (`>5×` or `<0.1×` Category+Size Median)
Found **0** outlier observation(s):
- None.

### 7.5 Length Monotonicity Flags (Longer Bolt `>30%` Cheaper, Same Grade/Drive)
Found **4** pair(s) (common due to bulk pack turnover / clearances — flagged, not removed):
| Supplier / Group | Shorter | Longer | Drop |
|---|---|---|---:|
| Baltic Bolt Button Head M2.5 A4 (HEX) | `B-109` 6mm €48.10 | `B-111` 10mm €29.00 | -39.7% |
| Baltic Bolt Socket Cap M5 A2 (HEX) | `B-041` 8mm €10.08 | `B-042` 10mm €6.72 | -33.3% |
| POLT24 Socket Cap M3 A2 (HEX) | `B-015` 4mm €3.60 | `B-017` 6mm €2.36 | -34.4% |
| POLT24 Socket Cap M3 A2 (HEX) | `B-015` 4mm €3.60 | `B-018` 8mm €2.28 | -36.7% |

### 7.6 Baltic Bolt Non-`OK` Items
| Item ID | Status | Category | Spec | Ref SKU (if any) | Note |
|---|---|---|---|---|---|
| `B-067` | `ON_REQUEST` | Countersunk | M2×4 | `014581920000020004` | A2 |
| `B-068` | `ON_REQUEST` | Countersunk | M2×6 | `014581920000020006` | A2 |
| `B-069` | `ON_REQUEST` | Countersunk | M2×8 | `014581920000020008` | A2 |
| `B-070` | `ON_REQUEST` | Countersunk | M2×10 | `014581920000020010` | A2 |
| `B-071` | `ON_REQUEST` | Countersunk | M2×12 | `014581920000020012` | A2 |
| `B-073` | `ON_REQUEST` | Countersunk | M2.5×8 | `014581920000025008` | A2 |
| `B-074` | `ON_REQUEST` | Countersunk | M2.5×10 | `13402510T` | A2 |
| `B-075` | `ON_REQUEST` | Countersunk | M2.5×12 | `13402512T` | A2 |
| `B-076` | `ON_REQUEST` | Countersunk | M2.5×16 | `014581920000025016` | A2 |
| `B-105` | `ON_REQUEST` | Button Head | M2×4 | `738014T2  4` | A4 |
| `B-110` | `ON_REQUEST` | Button Head | M2.5×8 | `014583920000025008` | A2 |
| `B-112` | `ON_REQUEST` | Button Head | M2.5×12 | `014583920000025012` | A2 |
| `WN-027` | `NOT_FOUND` | Nyloc Nut | M2 | `None` | — |
| `WN-039` | `NOT_FOUND` | Flange Nut | M3 | `None` | — |

### 7.7 Pack-Size (`PU=S`) Mismatch Notes (Baltic Bolt: `118` SKUs)
Requested quantities are all multiples of `100`, whereas Baltic Bolt factory packs (`PU=S`) are often `200`, `500`, `1,000`, `5,000`, or `10,000` pcs. Full list of mismatches:
| Item ID | Category | Spec | Req Qty | BB `PU=S` | SKU |
|---|---|---|---:|---:|---|
| `B-021` | Socket Cap | M3×14 | 200 | 500 | `21603014` |
| `B-030` | Socket Cap | M4×8 | 200 | 500 | `11104008` |
| `B-033` | Socket Cap | M4×14 | 100 | 500 | `11104014` |
| `B-036` | Socket Cap | M4×25 | 200 | 500 | `11104025` |
| `B-037` | Socket Cap | M4×30 | 200 | 500 | `21604030` |
| `B-038` | Socket Cap | M4×35 | 100 | 500 | `11104035` |
| `B-039` | Socket Cap | M4×40 | 100 | 500 | `11104040` |
| `B-040` | Socket Cap | M4×45 | 100 | 200 | `11104045` |
| `B-042` | Socket Cap | M5×10 | 200 | 500 | `11105010` |
| `B-043` | Socket Cap | M5×12 | 200 | 500 | `11105012` |
| `B-044` | Socket Cap | M5×16 | 200 | 500 | `11105016` |
| `B-045` | Socket Cap | M5×20 | 200 | 500 | `21605020` |
| `B-046` | Socket Cap | M5×25 | 200 | 500 | `21605025` |
| `B-047` | Socket Cap | M5×30 | 200 | 500 | `21605030` |
| `B-048` | Socket Cap | M5×35 | 100 | 200 | `21605035` |
| `B-049` | Socket Cap | M5×40 | 100 | 200 | `21605040` |
| `B-051` | Socket Cap | M6×10 | 100 | 500 | `2210601010` |
| `B-052` | Socket Cap | M6×12 | 200 | 500 | `21606012` |
| `B-053` | Socket Cap | M6×16 | 200 | 500 | `21606016` |
| `B-054` | Socket Cap | M6×20 | 200 | 500 | `21606020M` |
| `B-055` | Socket Cap | M6×25 | 200 | 500 | `21606025` |
| `B-056` | Socket Cap | M6×30 | 200 | 500 | `21606030` |
| `B-057` | Socket Cap | M6×35 | 100 | 200 | `21606035M` |
| `B-058` | Socket Cap | M6×40 | 100 | 200 | `21606040` |
| `B-059` | Socket Cap | M6×50 | 100 | 200 | `21606050M` |
| `B-060` | Socket Cap | M6×60 | 100 | 200 | `21606060` |
| `B-061` | Socket Cap | M8×16 | 100 | 200 | `21608016` |
| `B-062` | Socket Cap | M8×20 | 100 | 200 | `2210802010` |
| `B-063` | Socket Cap | M8×25 | 100 | 200 | `21608025` |
| `B-064` | Socket Cap | M8×30 | 100 | 200 | `21608030` |
| `B-065` | Socket Cap | M8×40 | 100 | 200 | `21608040` |
| `B-066` | Socket Cap | M8×50 | 100 | 200 | `21608050` |
| `B-072` | Countersunk | M2.5×6 | 100 | 1,000 | `13402506T` |
| `B-078` | Countersunk | M3×6 | 200 | 500 | `23403006` |
| `B-082` | Countersunk | M3×16 | 200 | 500 | `23403016` |
| `B-083` | Countersunk | M3×20 | 200 | 500 | `23403020` |
| `B-084` | Countersunk | M3×25 | 100 | 500 | `23403025` |
| `B-085` | Countersunk | M3×30 | 100 | 500 | `23403030` |
| `B-086` | Countersunk | M4×8 | 200 | 500 | `23404008` |
| `B-089` | Countersunk | M4×16 | 200 | 500 | `23404016` |
| `B-090` | Countersunk | M4×20 | 200 | 500 | `23404020` |
| `B-091` | Countersunk | M4×25 | 100 | 500 | `23404025` |
| `B-092` | Countersunk | M4×30 | 100 | 500 | `23404030` |
| `B-093` | Countersunk | M5×10 | 100 | 500 | `23405010` |
| `B-094` | Countersunk | M5×12 | 200 | 500 | `22705012` |
| `B-095` | Countersunk | M5×16 | 200 | 500 | `23405016` |
| `B-096` | Countersunk | M5×20 | 200 | 500 | `23405020` |
| `B-097` | Countersunk | M5×25 | 100 | 500 | `22705025` |
| `B-098` | Countersunk | M5×30 | 100 | 500 | `23405030` |
| `B-099` | Countersunk | M6×12 | 100 | 500 | `23406012` |
| ... | *68 additional mismatches — see `Scrape_Log` col `I`* | | | | |
