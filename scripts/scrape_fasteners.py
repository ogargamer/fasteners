"""Polite, cached catalog scraper for balticbolt.ee and polt24.ee.

Saves every raw HTTP response under ./cache/ and records provenance in
./cache/manifest.jsonl. Never writes to Excel directly; outputs
./cache/raw_catalog_bb.json and ./cache/raw_catalog_polt24.json for
deterministic offline parsing and workbook building.

Usage:
    python scrape_fasteners.py --discover-only
    python scrape_fasteners.py
    python scrape_fasteners.py --bb-details-only
    python scrape_fasteners.py --polt24-only
"""

from __future__ import annotations

import argparse
import hashlib
import json
import random
import re
import sys
import time
import urllib.robotparser
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from urllib.parse import urljoin, urlparse

import httpx
import openpyxl
from bs4 import BeautifulSoup

ROOT = Path(__file__).resolve().parent.parent
WORKBOOK_SRC = ROOT / "source" / "Metric Fastener Bulk RFQ Bundle (M2\u2013M8).xlsx"
CACHE_DIR = ROOT / "cache"
BB_CACHE = CACHE_DIR / "balticbolt"
P24_CACHE = CACHE_DIR / "polt24"
MANIFEST_PATH = CACHE_DIR / "manifest.jsonl"

UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"

# Target parent product group IDs discovered from balticbolt.ee tree API
BB_PARENT_GROUPS: list[tuple[int, str]] = [
    # Socket Cap
    (6, "DIN 912"),
    (37, "ISO 4762"),
    (2657, "ISO 14579"),
    # Countersunk
    (52, "ISO 10642"),
    (3165, "ISO 14581"),
    # Button Head / Pan Head TX
    (43, "ISO 7380"),
    (2649, "ISO 14583"),
    # Washers
    (1284, "DIN 125"),
    (1367, "ISO 7089"),
    (1355, "DIN 9021"),
    (1429, "DIN 127"),
    # Nuts
    (885, "DIN 934"),
    (987, "ISO 4032"),
    (1107, "DIN 985"),
    (2895, "ISO 10511"),
    (855, "DIN 439"),
    (1029, "ISO 4035"),
    (980, "DIN 6923"),
    (2848, "EN 1661"),
]

# Also resolve ISO 7093 (and check DIN 7991 / DIN 127 alt) dynamically from tree API
BB_TREE_SUBCATS = [59, 25, 48, 79, 46, 39]
BB_EXTRA_SEARCH_KEYWORDS = ["7093", "7991", "10642", "14579", "14581", "14583", "6923", "1661", "7380"]

P24_CATEGORY_URLS = [
    "https://polt24.ee/en/26-cap-head-screws",
    "https://polt24.ee/en/27-button-head-screws",
    "https://polt24.ee/en/28-countersunk-screws",
    "https://polt24.ee/en/11-hexagonal-nuts",
    "https://polt24.ee/en/12-lock-nuts",
    "https://polt24.ee/en/16-flat-washers",
]


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def log_manifest(entry: dict[str, Any]) -> None:
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    with MANIFEST_PATH.open("a", encoding="utf-8") as f:
        f.write(json.dumps(entry, ensure_ascii=False) + "\n")


class PoliteFetcher:
    def __init__(self, cache_dir: Path, min_delay: float = 0.5, max_delay: float = 1.2):
        self.cache_dir = cache_dir
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.min_delay = min_delay
        self.max_delay = max_delay
        self._last_req = 0.0
        self.blocked: list[dict[str, Any]] = []
        self.client = httpx.Client(
            headers={
                "User-Agent": UA,
                "Accept-Language": "en-US,en;q=0.9,et;q=0.8",
            },
            timeout=25.0,
            follow_redirects=True,
        )
        self._robots: dict[str, urllib.robotparser.RobotFileParser] = {}

    def close(self) -> None:
        self.client.close()

    def _cache_key(self, url: str, params: dict[str, Any] | None = None, ext: str = "bin") -> Path:
        full = url
        if params:
            qs = "&".join(f"{k}={params[k]}" for k in sorted(params))
            full = f"{url}?{qs}"
        h = hashlib.sha256(full.encode("utf-8")).hexdigest()[:20]
        slug = re.sub(r"[^a-zA-Z0-9]+", "_", urlparse(url).path.strip("/"))[:50] or "root"
        return self.cache_dir / f"{slug}_{h}.{ext}"

    def _allowed_by_robots(self, url: str) -> bool:
        parsed = urlparse(url)
        origin = f"{parsed.scheme}://{parsed.netloc}"
        if origin not in self._robots:
            rp = urllib.robotparser.RobotFileParser()
            rurl = f"{origin}/robots.txt"
            try:
                resp = self.client.get(rurl)
                if resp.status_code == 200:
                    rp.parse(resp.text.splitlines())
                else:
                    rp.allow_all = True
            except Exception:
                rp.allow_all = True
            self._robots[origin] = rp
        return self._robots[origin].can_fetch("*", url)

    def get(
        self,
        url: str,
        params: dict[str, Any] | None = None,
        ext: str = "html",
        check_robots: bool = False,
        force: bool = False,
    ) -> tuple[int, str, str]:
        """Return (status_code, text, final_url). Uses disk cache when present."""
        cache_path = self._cache_key(url, params, ext)
        meta_path = cache_path.with_suffix(cache_path.suffix + ".meta.json")
        if cache_path.exists() and meta_path.exists() and not force:
            meta = json.loads(meta_path.read_text(encoding="utf-8"))
            if meta.get("status") == 200:
                return 200, cache_path.read_text(encoding="utf-8", errors="replace"), meta.get("final_url", url)

        if check_robots and not self._allowed_by_robots(url):
            print(f"[ROBOTS_DISALLOW] {url}")
            log_manifest({"url": url, "params": params, "status": "ROBOTS_DISALLOW", "ts": utc_now()})
            return 0, "", url

        # Polite jittered wait
        elapsed = time.monotonic() - self._last_req
        wait = random.uniform(self.min_delay, self.max_delay) - elapsed
        if wait > 0:
            time.sleep(wait)

        backoff = 2.0
        for attempt in range(3):
            self._last_req = time.monotonic()
            try:
                resp = self.client.get(url, params=params)
            except httpx.HTTPError as e:
                print(f"[NET_ERR] attempt {attempt+1} {url}: {e}")
                if attempt == 2:
                    log_manifest({"url": url, "params": params, "status": f"ERR:{e}", "ts": utc_now()})
                    return -1, "", url
                time.sleep(backoff)
                backoff *= 2
                continue

            status = resp.status_code
            text = resp.text
            final_url = str(resp.url)

            # Check anti-bot / block conditions
            low = text[:4000].lower()
            is_captcha = ("cf-challenge" in low or "g-recaptcha" in low or "hcaptcha" in low or "verify you are human" in low)
            if status in (403, 429) or is_captcha:
                msg = {"url": url, "params": params, "status": status, "captcha": is_captcha, "ts": utc_now()}
                self.blocked.append(msg)
                log_manifest({**msg, "event": "BLOCKED"})
                print(f"[BLOCKED] status={status} captcha={is_captcha} url={url}")
                raise RuntimeError(f"BLOCKED by remote host ({status}, captcha={is_captcha}): {url}")

            if status in (500, 502, 503, 504) and attempt < 2:
                print(f"[RETRY] status={status} attempt={attempt+1} {url}")
                time.sleep(backoff)
                backoff *= 2
                continue

            if status == 200:
                cache_path.write_text(text, encoding="utf-8")
                sha = hashlib.sha256(text.encode("utf-8")).hexdigest()
                meta = {"url": url, "params": params, "final_url": final_url, "status": status, "sha256": sha, "ts": utc_now()}
                meta_path.write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
                log_manifest({"url": url, "params": params, "status": status, "cache": str(cache_path.relative_to(ROOT)), "sha256": sha, "ts": meta["ts"]})
            else:
                log_manifest({"url": url, "params": params, "status": status, "ts": utc_now()})
            return status, text, final_url

        return -1, "", url


def discover_bb_parents(fetcher: PoliteFetcher) -> list[tuple[int, str]]:
    found: dict[int, str] = {gid: label for gid, label in BB_PARENT_GROUPS}
    for sid in BB_TREE_SUBCATS:
        st, txt, _ = fetcher.get(
            "https://www.balticbolt.ee/api/CategoriesApi/GetProductGroupsTree",
            params={"selectedCatId": sid},
            ext="json",
        )
        if st != 200:
            continue
        data = json.loads(txt)

        def walk(nodes: list[dict[str, Any]]) -> None:
            for n in nodes:
                name = str(n.get("text") or "").strip()
                nid = n.get("id")
                if isinstance(nid, int) and any(
                    re.search(rf"\b{kw}\b", name, re.I) for kw in BB_EXTRA_SEARCH_KEYWORDS
                ):
                    if nid not in found:
                        print(f"  [BB tree extra] {nid}: {name}")
                        found[nid] = name
                walk(n.get("nodes") or [])

        walk(data.get("records") or [])
    return sorted(found.items(), key=lambda x: x[0])


def discover_bb_subgroups(fetcher: PoliteFetcher, parents: list[tuple[int, str]]) -> list[dict[str, Any]]:
    subgroups: dict[int, dict[str, Any]] = {}
    for pid, plabel in parents:
        url = f"https://www.balticbolt.ee/ProductGroups/Details/{pid}"
        st, html, _ = fetcher.get(url, ext="html")
        if st != 200:
            print(f"  [BB parent {pid} {plabel}] HTTP {st}")
            continue
        soup = BeautifulSoup(html, "html.parser")
        links = soup.select('a[href*="IndexByGroup?groupId="]')
        page_title = soup.title.get_text(strip=True) if soup.title else plabel
        for a in links:
            href = a["href"]
            m = re.search(r"groupId=(\d+)", href)
            if not m:
                continue
            gid = int(m.group(1))
            label = " ".join(a.get_text(" ").split())
            if gid not in subgroups:
                subgroups[gid] = {
                    "groupId": gid,
                    "parentId": pid,
                    "parentLabel": plabel,
                    "parentTitle": page_title,
                    "groupName": label,
                    "url": urljoin("https://www.balticbolt.ee", href),
                }
        print(f"  [BB parent {pid:4d} {plabel:12s}] -> {len(links)} subgroup links")
    return sorted(subgroups.values(), key=lambda x: (x["parentId"], x["groupId"]))


def fetch_bb_catalog(fetcher: PoliteFetcher, subgroups: list[dict[str, Any]]) -> list[dict[str, Any]]:
    all_items: list[dict[str, Any]] = []
    seen_codes_by_group: set[tuple[int, str]] = set()
    for sg in subgroups:
        gid = sg["groupId"]
        page = 1
        fetched = 0
        total = None
        while True:
            st, txt, _ = fetcher.get(
                "https://www.balticbolt.ee/api/ProductsAPI/by-group",
                params={"groupId": gid, "page": page, "pageSize": 200},
                ext="json",
            )
            if st != 200:
                print(f"  [BB group {gid}] page {page} HTTP {st}")
                break
            data = json.loads(txt)
            total = data.get("total", 0)
            items = data.get("items") or []
            if not items:
                break
            for it in items:
                code = str(it.get("code") or "")
                key = (gid, code)
                if key in seen_codes_by_group:
                    continue
                seen_codes_by_group.add(key)
                all_items.append({
                    **it,
                    "groupId": gid,
                    "parentId": sg["parentId"],
                    "parentLabel": sg["parentLabel"],
                    "groupName": sg["groupName"],
                    "groupUrl": sg["url"],
                })
                fetched += 1
            if page * 200 >= total:
                break
            page += 1
        print(f"  [BB group {gid:4d}] {sg['groupName'][:38]:38s} -> {fetched}/{total} items")
    return all_items


def load_needed_sizes() -> tuple[set[tuple[str, str]], set[str]]:
    """Return needed bolt (size, length) pairs and washer/nut sizes from source workbook."""
    wb = openpyxl.load_workbook(WORKBOOK_SRC, data_only=True, read_only=True)
    bolt_sl: set[tuple[str, str]] = set()
    wn_s: set[str] = set()
    ws_b = wb["Bolts"]
    for row in ws_b.iter_rows(min_row=2, max_row=134, values_only=True):
        if row[0] and row[4] and row[5] is not None:
            size = str(row[4]).strip().upper()
            length = str(int(row[5])) if isinstance(row[5], (int, float)) else str(row[5]).strip()
            bolt_sl.add((size, length))
    ws_wn = wb["Washers & Nuts"]
    for row in ws_wn.iter_rows(min_row=2, max_row=44, values_only=True):
        if row[0] and row[4]:
            wn_s.add(str(row[4]).strip().upper())
    wb.close()
    return bolt_sl, wn_s


def _is_candidate_bb_item(item: dict[str, Any], bolt_sl: set[tuple[str, str]], wn_s: set[str]) -> bool:
    name = str(item.get("name") or "")
    # Match M?d(.d)? x len
    m = re.search(r"\bM?\s*(2[.,]5|2|3|4|5|6|8)\s*[xX\u00d7]\s*([\d,.]+)\b", name)
    if m:
        sz = "M" + m.group(1).replace(",", ".")
        ln = m.group(2).replace(",", ".").rstrip("0").rstrip(".") if "." in m.group(2) else m.group(2)
        if (sz, ln) in bolt_sl:
            return True
    # Washer / nut (no length) — only check trailing size token after standard/material
    pl = str(item.get("parentLabel") or "")
    if any(k in pl for k in ("125", "7089", "9021", "7093", "127", "934", "4032", "985", "10511", "439", "4035", "6923", "1661")):
        m2 = re.search(r"(?:^|\s)M?\s*(2[.,]5|2|3|4|5|6|8)(?:\s*(?:mm|tüüp.*|form.*)?)$", name.strip(), re.I)
        if m2 and ("M" + m2.group(1).replace(",", ".")) in wn_s:
            return True
    return False


def fetch_bb_details(fetcher: PoliteFetcher, items: list[dict[str, Any]]) -> dict[int, dict[str, Any]]:
    bolt_sl, wn_s = load_needed_sizes()
    # Deduplicate by productId — only fetch full warehouse details for in-stock candidates!
    by_pid: dict[int, dict[str, Any]] = {}
    for it in items:
        pid = it.get("productId")
        avail = float(it.get("availableAmount") or 0)
        if avail <= 0:
            continue
        if isinstance(pid, int) and pid not in by_pid and _is_candidate_bb_item(it, bolt_sl, wn_s):
            by_pid[pid] = it
    print(f"BB candidate detail fetches needed: {len(by_pid)} unique productIds (of {len(items)} catalog rows)")
    details: dict[int, dict[str, Any]] = {}
    for idx, pid in enumerate(sorted(by_pid), 1):
        st, txt, _ = fetcher.get(f"https://www.balticbolt.ee/api/ProductsAPI/{pid}", ext="json")
        if st == 200:
            try:
                details[pid] = json.loads(txt)
            except json.JSONDecodeError:
                print(f"  [BB detail {pid}] bad JSON")
        if idx % 50 == 0 or idx == len(by_pid):
            print(f"  BB details progress: {idx}/{len(by_pid)}")
    return details


def crawl_polt24_listings(fetcher: PoliteFetcher) -> list[dict[str, Any]]:
    """Crawl PrestaShop English category listing pages + pagination."""
    products: dict[str, dict[str, Any]] = {}
    for start_url in P24_CATEGORY_URLS:
        queue = [start_url]
        visited: set[str] = set()
        cat_count = 0
        while queue:
            url = queue.pop(0)
            if url in visited:
                continue
            visited.add(url)
            st, html, final_url = fetcher.get(url, ext="html", check_robots=True)
            if st != 200:
                print(f"  [P24 cat] HTTP {st} {url}")
                continue
            soup = BeautifulSoup(html, "html.parser")
            for card in soup.select(".product-miniature"):
                links = [a for a in card.select('a[href$=".html"]') if "/en/" in a.get("href", "")]
                if not links:
                    continue
                # Prefer a link with text, fallback to img alt
                a = next((x for x in links if " ".join(x.get_text(" ").split())), links[0])
                purl = a["href"].split("#")[0]
                title = " ".join(a.get_text(" ").split())
                if not title:
                    img = card.select_one("img[alt]")
                    title = img.attrs.get("alt", "").strip() if img else ""
                price_el = card.select_one(".product-price-and-shipping, .product-card__price, .price")
                card_price = " ".join(price_el.get_text(" ").split()) if price_el else ""
                if purl not in products:
                    products[purl] = {
                        "url": purl,
                        "title": title,
                        "categoryUrl": start_url,
                        "cardPrice": card_price,
                    }
                    cat_count += 1
            # Follow pagination links (page=N)
            for pa in soup.select(".pagination a[href]"):
                href = pa["href"].split("#")[0]
                if "page=" in href and href.startswith("https://polt24.ee/en/") and href not in visited and href not in queue:
                    if start_url.split("?")[0] in href:
                        queue.append(href)
        print(f"  [P24 cat] {start_url} -> {cat_count} unique products ({len(visited)} pages)")

    # Extra quick check via search for DIN 127 / DIN 6923 / ISO 14583 / EN 1661
    for q in ["127", "6923", "1661", "14583", "14581", "14579", "7093", "9021", "4035", "439"]:
        st, html, _ = fetcher.get("https://polt24.ee/en/search", params={"s": q}, ext="html", check_robots=True)
        if st != 200:
            continue
        soup = BeautifulSoup(html, "html.parser")
        added = 0
        for card in soup.select(".product-miniature"):
            links = [a for a in card.select('a[href$=".html"]') if "/en/" in a.get("href", "")]
            if not links:
                continue
            a = next((x for x in links if " ".join(x.get_text(" ").split())), links[0])
            purl = a["href"].split("#")[0]
            if purl not in products and ".html" in purl:
                title = " ".join(a.get_text(" ").split())
                if not title:
                    img = card.select_one("img[alt]")
                    title = img.attrs.get("alt", "").strip() if img else ""
                price_el = card.select_one(".product-price-and-shipping, .product-card__price, .price")
                card_price = " ".join(price_el.get_text(" ").split()) if price_el else ""
                products[purl] = {"url": purl, "title": title, "categoryUrl": f"search:{q}", "cardPrice": card_price}
                added += 1
        print(f"  [P24 search {q:5s}] added {added} new products")
    return sorted(products.values(), key=lambda x: x["url"])


def parse_polt24_product_page(url: str, html: str, fallback_title: str) -> dict[str, Any]:
    soup = BeautifulSoup(html, "html.parser")
    h1 = soup.select_one("h1")
    title = " ".join(h1.get_text(" ").split()) if h1 else fallback_title

    # Extract product reference / SKU
    sku = ""
    ref_el = soup.select_one('[itemprop="sku"], .product-reference span')
    if ref_el:
        sku = ref_el.get_text(strip=True)

    # Extract main price, unit price (per 100 / per piece), and tax label
    body_text = " ".join(soup.get_text(" ").split())
    price_container = soup.select_one(".product-prices")
    price_text = " ".join(price_container.get_text(" ").split()) if price_container else ""

    # Look for PrestaShop JSON data-product or embedded JSON-LD
    ld_price = None
    ld_avail = ""
    for sc in soup.select('script[type="application/ld+json"]'):
        try:
            obj = json.loads(sc.get_text(strip=True))
            if isinstance(obj, dict) and obj.get("@type") == "Product":
                if not sku and obj.get("sku"):
                    sku = str(obj["sku"])
                offers = obj.get("offers")
                if isinstance(offers, dict):
                    ld_price = offers.get("price")
                    ld_avail = str(offers.get("availability") or "")
        except Exception:
            pass

    # Unit price (e.g. "€3.57 per 100")
    unit_price_el = soup.select_one(".product-unit-price")
    unit_price_text = " ".join(unit_price_el.get_text(" ").split()) if unit_price_el else ""
    cur_price_el = soup.select_one(".current-price-value, [itemprop='price']")
    cur_price_text = " ".join(cur_price_el.get_text(" ").split()) if cur_price_el else ""
    tax_label = ""
    tax_el = soup.select_one(".tax-shipping-delivery-label, .product-tax")
    if tax_el:
        tax_label = " ".join(tax_el.get_text(" ").split())
    elif "tax included" in body_text.lower():
        tax_label = "Tax included"
    elif "tax excluded" in body_text.lower():
        tax_label = "Tax excluded"

    # Stock info
    stock_el = soup.select_one("#product-availability, .product-quantities span[data-stock], .product-quantities")
    stock_text = " ".join(stock_el.get_text(" ").split()) if stock_el else ""
    qty_span = soup.select_one(".product-quantities span[data-stock]")
    stock_qty = qty_span.attrs.get("data-stock") if qty_span else None

    # Specs block (description / data-sheet)
    specs_el = soup.select_one(".product-features, #product-details, .product-description")
    specs_text = " ".join(specs_el.get_text(" ").split())[:800] if specs_el else ""

    return {
        "url": url,
        "title": title,
        "sku": sku,
        "priceText": price_text,
        "curPriceText": cur_price_text,
        "unitPriceText": unit_price_text,
        "taxLabel": tax_label,
        "ldPrice": ld_price,
        "ldAvailability": ld_avail,
        "stockText": stock_text,
        "stockQty": stock_qty,
        "specsSnippet": specs_text,
    }


def fetch_polt24_details(fetcher: PoliteFetcher, listings: list[dict[str, Any]]) -> list[dict[str, Any]]:
    bolt_sl, wn_s = load_needed_sizes()
    results: list[dict[str, Any]] = []
    # Filter to likely relevant fasteners (or all if count is small)
    targets = []
    for it in listings:
        t = (it["title"] + " " + it["url"]).upper()
        if any(k in t for k in ["912", "4762", "14579", "10642", "7991", "14581", "7380", "14583", "125", "7089", "9021", "7093", "127", "934", "4032", "985", "10511", "439", "4035", "6923", "1661"]):
            # Also skip clearly out-of-range diameters (M10/M12/etc.) to stay polite!
            m_bolt = re.search(r"\b(M\d+(?:[.,]\d+)?)\s*[xX\u00d7]\s*(\d+(?:[.,]\d+)?)", t)
            if m_bolt:
                sz = m_bolt.group(1).replace(",", ".")
                ln = m_bolt.group(2).replace(",", ".")
                if (sz, ln) in bolt_sl:
                    targets.append(it)
                    continue
                # Keep M2-M8 lengths up to 60 just in case title formats differ slightly
                if sz not in ("M2", "M2.5", "M3", "M4", "M5", "M6", "M8"):
                    continue
            else:
                m_wn = re.search(r"\bM(2(?:[.,]5)?|3|4|5|6|8|10|12|14|16)\b", t)
                if m_wn and ("M" + m_wn.group(1).replace(",", ".")) not in wn_s:
                    continue
            targets.append(it)
    print(f"POLT24 product detail fetches needed: {len(targets)} (of {len(listings)} listed)")
    for idx, it in enumerate(targets, 1):
        st, html, final_url = fetcher.get(it["url"], ext="html", check_robots=True)
        if st != 200:
            print(f"  [P24 prod] HTTP {st} {it['url']}")
            continue
        parsed = parse_polt24_product_page(final_url, html, it["title"])
        parsed["categoryUrl"] = it["categoryUrl"]
        parsed["cardPrice"] = it["cardPrice"]
        results.append(parsed)
        if idx % 25 == 0 or idx == len(targets):
            print(f"  P24 details progress: {idx}/{len(targets)}")
    return results


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--discover-only", action="store_true")
    ap.add_argument("--bb-only", action="store_true")
    ap.add_argument("--bb-catalog-only", action="store_true")
    ap.add_argument("--polt24-only", action="store_true")
    ap.add_argument("--min-delay", type=float, default=0.5)
    ap.add_argument("--max-delay", type=float, default=1.2)
    args = ap.parse_args()

    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    bb_fetcher = PoliteFetcher(BB_CACHE, args.min_delay, args.max_delay)
    p24_fetcher = PoliteFetcher(P24_CACHE, args.min_delay, args.max_delay)

    try:
        if not args.polt24_only:
            print("=== BALTIC BOLT: Discovering parent & sub-groups ===")
            parents = discover_bb_parents(bb_fetcher)
            subgroups = discover_bb_subgroups(bb_fetcher, parents)
            (CACHE_DIR / "bb_subgroups.json").write_text(json.dumps(subgroups, ensure_ascii=False, indent=2), encoding="utf-8")
            print(f"Total BB leaf subgroups discovered: {len(subgroups)}")

            if args.discover_only:
                print("=== BALTIC BOLT: Sample by-group(56) & detail(64036) ===")
                st, txt, _ = bb_fetcher.get("https://www.balticbolt.ee/api/ProductsAPI/by-group", params={"groupId": 56, "page": 1, "pageSize": 5}, ext="json")
                print("  by-group(56):", st, txt[:500])
                st2, txt2, _ = bb_fetcher.get("https://www.balticbolt.ee/api/ProductsAPI/64036", ext="json")
                print("  detail(64036):", st2, txt2[:700])
                # Also check search endpoint price (excl. VAT) for 23403010
                st3, txt3, _ = bb_fetcher.get("https://www.balticbolt.ee/api/ProductsAPI/search", params={"searchString": "23403010", "pageNo": 1}, ext="json")
                print("  search(23403010):", st3, txt3[:500])
            else:
                print("=== BALTIC BOLT: Fetching all leaf subgroups ===")
                bb_items = fetch_bb_catalog(bb_fetcher, subgroups)
                (CACHE_DIR / "bb_catalog_items.json").write_text(json.dumps(bb_items, ensure_ascii=False), encoding="utf-8")
                print(f"Saved {len(bb_items)} BB catalog rows.")
                if not args.bb_catalog_only:
                    print("=== BALTIC BOLT: Fetching candidate product details (Tallinn stock) ===")
                    bb_details = fetch_bb_details(bb_fetcher, bb_items)
                    (CACHE_DIR / "bb_product_details.json").write_text(json.dumps(bb_details, ensure_ascii=False), encoding="utf-8")
                    print(f"Saved {len(bb_details)} BB product details.")

        if not args.bb_only:
            print("\n=== POLT24: Crawling English category listings ===")
            p24_listings = crawl_polt24_listings(p24_fetcher)
            (CACHE_DIR / "polt24_listings.json").write_text(json.dumps(p24_listings, ensure_ascii=False, indent=2), encoding="utf-8")
            print(f"Total POLT24 unique listings discovered: {len(p24_listings)}")

            if args.discover_only:
                st, html, final_url = p24_fetcher.get(
                    "https://polt24.ee/en/cap-head-screws/21-din912-m3x10mm-a2-70.html",
                    ext="html",
                    check_robots=True,
                )
                sample = parse_polt24_product_page(final_url, html, "")
                print("  P24 anchor sample:", json.dumps(sample, ensure_ascii=False, indent=2))
            else:
                print("=== POLT24: Fetching matched product pages ===")
                p24_details = fetch_polt24_details(p24_fetcher, p24_listings)
                (CACHE_DIR / "polt24_product_details.json").write_text(json.dumps(p24_details, ensure_ascii=False), encoding="utf-8")
                print(f"Saved {len(p24_details)} POLT24 product details.")

        print("\nDONE.")
        return 0
    except RuntimeError as e:
        print(f"STOPPED: {e}", file=sys.stderr)
        return 2
    finally:
        bb_fetcher.close()
        p24_fetcher.close()


if __name__ == "__main__":
    raise SystemExit(main())
