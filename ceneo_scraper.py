# -*- coding: utf-8 -*-
"""
ceneo_scraper.py
================
Retrieves the lowest COMPETITOR price on Ceneo.pl for a given EAN barcode,
paired with an explicit diagnostic status code (`CeneoResult.status`).

Execution flow:
  1. `GET /;szukaj-<EAN>` -> Check whether the product exists in Ceneo's catalog.
                             (If Ceneo redirects straight to `/<product_id>`, parse it directly.)
  2. `GET /<product_id>`   -> Parse the product card's merchant offer list (shop + price).
  3. Filter out Castorama's own offers and select the cheapest remaining competitor.
  4. Return a structured `CeneoResult` (price + status + diagnostic notes) rather than bare `None`.

Why explicit statuses:
  Returning bare `None` conflates five distinct business/technical states (not in catalog,
  HTTP block/CAPTCHA, network timeout, HTML layout change, or own-offer-only listing).

Marketplace fallback (`Partials/GetMarketplacesOffers` — Allegro, etc.) is disabled by default:
  It relies on keyword search rather than strict EAN matching and can return unrelated items,
  which is riskier in a margin-optimization tool than reporting no price. Enable via
  `use_marketplace_fallback=True` only after verifying live responses.
"""
from __future__ import annotations

import json
import random
import re
import time
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import List, Optional, Tuple

import requests
from bs4 import BeautifulSoup

BASE_URL = "https://www.ceneo.pl"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
    "Accept-Language": "pl-PL,pl;q=0.9",
}

# =============================================================================
# 1. RESULT STATUS CONSTANTS & DOMAIN RULES
# =============================================================================
OK = "OK"
NOT_IN_CATALOG = "NOT_IN_CATALOG"        # Ceneo returned 0 matching catalog products
MARKETPLACE_ONLY = "MARKETPLACE_ONLY"    # Only third-party marketplace offers found (low confidence)
ONLY_OWN_OFFER = "ONLY_OWN_OFFER"        # Product card exists, but only Castorama sells it
BLOCKED = "BLOCKED"                      # HTTP 403/429/503 or unexpected CAPTCHA/anti-bot HTML
HTTP_ERROR = "HTTP_ERROR"                # Non-200 HTTP status outside block codes
NETWORK_ERROR = "NETWORK_ERROR"          # Connection error, DNS failure, or read timeout
PARSE_ERROR = "PARSE_ERROR"              # Valid Ceneo HTML received, but selectors found no prices
INVALID_EAN = "INVALID_EAN"              # Empty, non-numeric, or >14 digit barcode input

# Human-readable Polish labels for UI display.
STATUS_PL = {
    OK: "ok",
    NOT_IN_CATALOG: "brak w katalogu Ceneo",
    MARKETPLACE_ONLY: "tylko partnerzy (niepewne)",
    ONLY_OWN_OFFER: "na Ceneo tylko Castorama",
    BLOCKED: "Ceneo odrzuciło zapytanie",
    HTTP_ERROR: "błąd HTTP",
    NETWORK_ERROR: "błąd sieci / timeout",
    PARSE_ERROR: "nie rozpoznano strony",
    INVALID_EAN: "niepoprawny EAN",
}

# Deterministic outcomes safe to store in the local TTL cache (transient errors are excluded).
CACHEABLE = {OK, NOT_IN_CATALOG, ONLY_OWN_OFFER, MARKETPLACE_ONLY}

# Hypothesis to verify against your catalog: GS1 prefixes frequently associated with
# Castorama/Kingfisher private labels, which competing retailers do not stock.
LIKELY_OWN_BRAND_PREFIXES = ("5059340", "5063022", "3663602")

# Matches canonical Ceneo product URLs (e.g., `https://www.ceneo.pl/12345678;0280-0.htm`).
PRODUCT_URL_RE = re.compile(r"^https?://(?:www\.)?ceneo\.pl/(\d{4,})(?:[;/?#].*)?$")


# =============================================================================
# 2. DATA MODELS
# =============================================================================
@dataclass
class Offer:
    """Single merchant offer scraped from a Ceneo product card."""

    shop: str
    price: float
    shop_id: Optional[str] = None
    offer_type: Optional[str] = None


@dataclass
class CeneoResult:
    """Structured outcome of a Ceneo competitor price lookup for a single EAN."""

    ean: str
    status: str
    price: Optional[float] = None            # Lowest non-Castorama offer price (PLN)
    shop: Optional[str] = None               # Merchant name offering `price`
    product_id: Optional[str] = None         # Ceneo numeric catalog ID
    product_url: Optional[str] = None        # Canonical Ceneo product URL
    product_title: Optional[str] = None      # Product title extracted from OpenGraph metadata
    ean_on_page: Optional[bool] = None       # Sanity check: whether the queried EAN appears in page HTML
    products_no: Optional[int] = None        # Total catalog matches reported by Ceneo search page
    offers: List[Offer] = field(default_factory=list)
    marketplace_prices: List[float] = field(default_factory=list)
    note: str = ""

    @property
    def status_pl(self) -> str:
        """Return the localized Polish label corresponding to `self.status`."""
        return STATUS_PL.get(self.status, self.status)


# =============================================================================
# 3. EAN NORMALIZATION & GS1 VALIDATION
# =============================================================================
def normalize_ean(raw) -> Optional[str]:
    """
    Clean raw EAN inputs and restore leading zeros stripped by Excel numeric formatting.

    Examples:
      `'5905400358414.0'` -> `'5905400358414'`
      `11-digit int`      -> zero-padded to 13 digits (`EAN-13`)
    """
    s = re.sub(r"\.0+$", "", str(raw).strip())
    s = re.sub(r"\D", "", s)
    if not s or len(s) > 14:
        return None
    if len(s) <= 8:
        return s.zfill(8)
    if len(s) < 13:
        return s.zfill(13)
    return s


def gtin_ok(ean: str) -> bool:
    """Validate the GS1 check digit for EAN-8, UPC-12, EAN-13, or GTIN-14 barcodes."""
    if not ean or not ean.isdigit() or len(ean) not in (8, 12, 13, 14):
        return False
    digits = [int(c) for c in ean]
    check = digits.pop()
    total = sum(d * (3 if i % 2 == 0 else 1) for i, d in enumerate(reversed(digits)))
    return (10 - total % 10) % 10 == check


def is_likely_private_label(ean: str) -> bool:
    """Return True if `ean` begins with a known Castorama/Kingfisher GS1 company prefix."""
    return bool(ean) and ean.startswith(LIKELY_OWN_BRAND_PREFIXES)


# =============================================================================
# 4. PRICE PARSING HELPERS
# =============================================================================
def parse_pl_price(text) -> Optional[float]:
    """
    Convert Polish or international price strings/numbers to a positive `float`.

    Handles `'84,00 zł'`, `'1 299,90'`, `'89,9000'`, `84.0`, and `'84.00'`.
    """
    if text is None:
        return None
    m = re.search(r"\d[\d\s\u00a0\u202f.,]*", str(text))
    if not m:
        return None
    num = re.sub(r"[\s\u00a0\u202f]", "", m.group(0)).rstrip(".,")
    if "," in num and "." in num:
        # When both separators exist, treat the rightmost one as the decimal mark.
        if num.rfind(",") > num.rfind("."):
            num = num.replace(".", "").replace(",", ".")
        else:
            num = num.replace(",", "")
    elif "," in num:
        num = num.replace(",", ".")
    try:
        value = float(num)
    except ValueError:
        return None
    return value if value > 0 else None


def _price_from_tag(tag) -> Optional[float]:
    """Parse Ceneo split price markup: `<span class="price"><span class="value">1 299</span><span class="penny">,90</span></span>`."""
    if tag is None:
        return None
    value = tag.select_one(".value")
    if value is None:
        return parse_pl_price(tag.get_text(" ", strip=True))
    penny = tag.select_one(".penny")
    return parse_pl_price(value.get_text(strip=True) + (penny.get_text(strip=True) if penny else ""))


def _jsonld_price(soup) -> Optional[float]:
    """Extract the lowest `offers.price` or `offers.lowPrice` from embedded JSON-LD schemas."""
    found: List[float] = []

    def walk(node):
        if isinstance(node, list):
            for x in node:
                walk(x)
        elif isinstance(node, dict):
            for key in ("lowPrice", "price"):
                if key in node:
                    p = parse_pl_price(node[key])
                    if p:
                        found.append(p)
            for v in node.values():
                if isinstance(v, (dict, list)):
                    walk(v)

    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or script.get_text(), strict=False)
        except Exception:
            continue
        for node in (data if isinstance(data, list) else [data]):
            if isinstance(node, dict) and "offers" in node:
                walk(node["offers"])
    return min(found) if found else None


# =============================================================================
# 5. HTML PAGE PARSERS & OFFER FILTERING
# =============================================================================
@dataclass
class ProductPage:
    """Intermediate representation of a parsed Ceneo product card."""

    product_id: Optional[str]
    title: Optional[str]
    offers: List[Offer]
    jsonld_price: Optional[float]
    meta_price: Optional[float]
    ean_on_page: Optional[bool]


def parse_product_page(html: str, ean: Optional[str] = None) -> ProductPage:
    """Extract product metadata and deduplicated merchant offers from a Ceneo product page."""
    soup = BeautifulSoup(html, "html.parser")

    def meta(prop):
        el = soup.find("meta", attrs={"property": prop})
        return el.get("content") if el is not None else None

    pid = None
    m = PRODUCT_URL_RE.match(meta("og:url") or "")
    if m:
        pid = m.group(1)
    elif meta("product:retailer_item_id"):
        pid = meta("product:retailer_item_id")

    title = re.sub(r"\s*-\s*Opinie i ceny na Ceneo\.pl\s*$", "", meta("og:title") or "") or None

    offers: List[Offer] = []
    seen = set()
    for box in soup.select("div.product-offer__container[data-offer]"):
        offer_id = box.get("data-offer")
        if offer_id in seen:
            continue
        seen.add(offer_id)
        price = _price_from_tag(box.select_one(".product-offer__product__price .price")
                                or box.select_one(".price"))
        if price is None:
            continue
        shop_id = box.get("data-shop")
        logo = box.select_one(".product-offer__logo img[alt]") or box.select_one("img[alt]")
        shop = (logo.get("alt") or "").strip() if logo is not None else ""
        offers.append(Offer(shop=shop or f"sklep#{shop_id}", price=price, shop_id=shop_id,
                            offer_type=box.get("data-offertype")))

    return ProductPage(
        product_id=pid,
        title=title,
        offers=offers,
        jsonld_price=_jsonld_price(soup),
        meta_price=parse_pl_price(meta("product:price:amount")),
        ean_on_page=(ean in html) if ean else None,
    )


def parse_search_page(html: str) -> dict:
    """
    Parse a Ceneo search results page (`/szukaj-<EAN>`) to extract catalog match count
    (`productsNo` ad-targeting variable), candidate product IDs, and marketplace widget presence.
    """
    soup = BeautifulSoup(html, "html.parser")
    m = re.search(r'setTargeting\("productsNo"\s*,\s*"(\d+)"\)', html)
    products_no = int(m.group(1)) if m else None

    ids: List[str] = []
    for el in soup.select(".category-list-body .js_category-list-item, .category-list-body [data-pid]"):
        pid = el.get("data-pid") or (el.parent.get("data-pid") if el.parent is not None else None)
        if pid and pid.isdigit() and pid not in ids:
            ids.append(pid)
    if not ids:
        # Fallback: extract `/<product_id>` anchors inside the category listing container.
        for a in soup.select(".category-list-body a[href]"):
            mm = re.match(r"^/(\d{4,})(?:[;/?#].*)?$", a["href"])
            if mm and mm.group(1) not in ids:
                ids.append(mm.group(1))

    return {
        "products_no": products_no,
        "product_ids": ids,
        "marketplace_block": soup.select_one(".js_marketplace-for-search") is not None,
    }


def looks_like_ceneo(html: str) -> bool:
    """Verify the HTML `<title>` contains 'Ceneo' to detect anti-bot interstitials or CAPTCHAs."""
    return bool(re.search(r"<title>[^<]*Ceneo", html[:20000], flags=re.I))


def pick_competitor_offer(offers: List[Offer], exclude_shops=("castorama",),
                          exclude_shop_ids=()) -> Tuple[Optional[Offer], int]:
    """
    Select the cheapest merchant offer after excluding Castorama (by shop name or shop ID).

    Returns `(cheapest_competitor_offer, number_of_excluded_own_offers)`.
    """
    ex = tuple(s.lower() for s in exclude_shops)
    competitors = [
        o for o in offers
        if not any(x in o.shop.lower() for x in ex) and (o.shop_id not in exclude_shop_ids)
    ]
    best = min(competitors, key=lambda o: o.price) if competitors else None
    return best, len(offers) - len(competitors)


# =============================================================================
# 6. RATE-LIMITED HTTP CLIENT & CIRCUIT BREAKER
# =============================================================================
class CeneoBlocked(RuntimeError):
    """Raised when consecutive requests fail with 403/429/503 to abort batch loops early."""


def _retry_after_seconds(resp) -> int:
    """Parse integer `Retry-After` response header if present, returning 0 otherwise."""
    try:
        return max(0, int(resp.headers.get("Retry-After", "")))
    except (TypeError, ValueError):
        return 0


class CeneoClient:
    """
    Stateful HTTP client maintaining a single `requests.Session`, randomized request pacing,
    transient retry logic, HTML debug dumps, and an anti-ban circuit breaker.
    """

    def __init__(self, min_delay=1.5, max_delay=3.0, timeout=15, retries=2,
                 debug_dir: Optional[str] = None, dump_all=False, max_block_streak=3):
        self.session = requests.Session()
        self.session.headers.update(HEADERS)
        self.min_delay, self.max_delay = min_delay, max_delay
        self.timeout, self.retries = timeout, retries
        self.debug_dir = Path(debug_dir) if debug_dir else None
        self.dump_all = dump_all
        self.max_block_streak = max_block_streak
        self._last_request = 0.0
        self._block_streak = 0
        if self.debug_dir:
            self.debug_dir.mkdir(parents=True, exist_ok=True)

    def _wait(self):
        """Sleep for a randomized interval `[min_delay, max_delay]` since the previous request."""
        gap = random.uniform(self.min_delay, self.max_delay)
        left = self._last_request + gap - time.monotonic()
        if left > 0:
            time.sleep(left)

    def dump(self, tag: str, text: str):
        """Save raw HTML to `debug_dir/<tag>.html` for offline selector troubleshooting."""
        if self.debug_dir:
            (self.debug_dir / f"{tag}.html").write_text(text, encoding="utf-8")

    def get(self, url: str, tag: str, headers: Optional[dict] = None):
        """
        Execute a paced GET request with retries and block-streak tracking.

        Returns `(response | None, error_status | None, error_message)`.
        When `error_status is None`, the request succeeded with HTTP 200.
        """
        for attempt in range(self.retries + 1):
            self._wait()
            try:
                resp = self.session.get(url, headers=headers, timeout=self.timeout, allow_redirects=True)
            except requests.RequestException as exc:
                self._last_request = time.monotonic()
                if attempt < self.retries:
                    time.sleep(2 * (attempt + 1))
                    continue
                return None, NETWORK_ERROR, str(exc)[:200]
            self._last_request = time.monotonic()
            if self.dump_all:
                self.dump(tag, resp.text)

            if resp.status_code == 200:
                self._block_streak = 0
                return resp, None, ""
            if resp.status_code in (429, 503) and attempt < self.retries:
                time.sleep(min(_retry_after_seconds(resp) or 5 * (attempt + 1), 60))
                continue
            if resp.status_code in (403, 429, 503):
                self._block_streak += 1
                if self._block_streak >= self.max_block_streak:
                    raise CeneoBlocked(
                        f"Ceneo odrzuciło {self._block_streak} zapytania z rzędu (HTTP {resp.status_code}). "
                        "Zrób przerwę i zmniejsz tempo zamiast ponawiać."
                    )
                return resp, BLOCKED, f"HTTP {resp.status_code}"
            return resp, HTTP_ERROR, f"HTTP {resp.status_code}"
        return None, NETWORK_ERROR, "brak odpowiedzi"


_default_client: Optional[CeneoClient] = None


def get_client() -> CeneoClient:
    """Return a module-level singleton `CeneoClient` preserving cookies and pacing across Streamlit reruns."""
    global _default_client
    if _default_client is None:
        # Dumps HTML only when a page fails to parse (`UNPARSED` / `UNEXPECTED`).
        _default_client = CeneoClient(debug_dir="debug_ceneo")
    return _default_client


# =============================================================================
# 7. LOCAL JSON TTL CACHE
# =============================================================================
CACHE_PATH = Path(__file__).with_name("ceneo_cache.json")


def _cache_load() -> dict:
    """Load the on-disk JSON cache dictionary, returning `{}` if missing or corrupt."""
    try:
        return json.loads(CACHE_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {}


def _cache_get(ean: str, ttl_hours: float) -> Optional[CeneoResult]:
    """Return a cached `CeneoResult` if present and younger than `ttl_hours`, else `None`."""
    entry = _cache_load().get(ean)
    if not entry or time.time() - entry["ts"] > ttl_hours * 3600:
        return None
    d = dict(entry["result"])
    d["offers"] = [Offer(**o) for o in d.get("offers", [])]
    res = CeneoResult(**d)
    res.note = (res.note + " | z cache").strip(" |")
    return res


def _cache_put(ean: str, res: CeneoResult):
    """Persist a cacheable `CeneoResult` to `ceneo_cache.json` with a Unix timestamp."""
    data = _cache_load()
    data[ean] = {"ts": time.time(), "result": asdict(res)}
    try:
        CACHE_PATH.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass


# =============================================================================
# 8. CORE SCRAPING PIPELINE & PUBLIC ENTRY POINTS
# =============================================================================
def _result_from_product_html(ean, html, url, client, exclude_shops, exclude_shop_ids,
                              products_no=None, note="") -> CeneoResult:
    """Build a `CeneoResult` from a product card's HTML, falling back to JSON-LD/meta if no offer list is rendered."""
    page = parse_product_page(html, ean)
    res = CeneoResult(ean=ean, status=PARSE_ERROR, product_id=page.product_id, product_url=url,
                      product_title=page.title, ean_on_page=page.ean_on_page,
                      products_no=products_no, offers=page.offers, note=note)
    if page.offers:
        best, own = pick_competitor_offer(page.offers, exclude_shops, exclude_shop_ids)
        if own:
            res.note = f"{res.note} pominięto ofert Castoramy: {own}".strip()
        if best:
            res.status, res.price, res.shop = OK, best.price, best.shop
        else:
            res.status = ONLY_OWN_OFFER
        return res

    # Fallback when merchant offer boxes are absent in static HTML (note: cannot exclude Castorama here).
    fallback = page.jsonld_price or page.meta_price
    if fallback:
        res.status, res.price = OK, fallback
        res.note = f"{res.note} cena z JSON-LD/meta bez listy sklepów (nie da się pominąć Castoramy)".strip()
        return res

    client.dump(f"{ean}_product_UNPARSED", html)
    res.note = f"{res.note} karta produktu bez rozpoznanych cen".strip()
    return res


def _fetch(ean, client, use_marketplace_fallback, exclude_shops, exclude_shop_ids) -> CeneoResult:
    """Execute the two-step Ceneo search -> product page scraping workflow for a normalized EAN."""
    search_url = f"{BASE_URL}/;szukaj-{ean}"
    resp, err, msg = client.get(search_url, tag=f"{ean}_search")
    if err:
        return CeneoResult(ean=ean, status=err, note=msg)
    if not looks_like_ceneo(resp.text):
        client.dump(f"{ean}_search_UNEXPECTED", resp.text)
        return CeneoResult(ean=ean, status=BLOCKED, note="HTTP 200, ale to nie wygląda na stronę Ceneo (captcha?)")

    # Case 1: Exact EAN match caused Ceneo to redirect straight to the product card.
    if PRODUCT_URL_RE.match(resp.url):
        return _result_from_product_html(ean, resp.text, resp.url, client, exclude_shops,
                                         exclude_shop_ids, note="przekierowanie na kartę produktu")

    sp = parse_search_page(resp.text)

    # Case 2: Search results page lists one or more catalog product IDs -> fetch the top hit.
    if sp["product_ids"]:
        ids = sp["product_ids"]
        note = f"w wynikach {len(ids)} prod. - wzięto pierwszy" if len(ids) > 1 else ""
        product_url = f"{BASE_URL}/{ids[0]}"
        presp, perr, pmsg = client.get(product_url, tag=f"{ean}_product_{ids[0]}")
        if perr:
            return CeneoResult(ean=ean, status=perr, product_id=ids[0], product_url=product_url,
                               products_no=sp["products_no"], note=pmsg)
        return _result_from_product_html(ean, presp.text, product_url, client, exclude_shops,
                                         exclude_shop_ids, products_no=sp["products_no"], note=note)

    # Case 3: Search reports positive `productsNo` count, but product IDs could not be parsed.
    if sp["products_no"]:
        client.dump(f"{ean}_search_UNPARSED", resp.text)
        return CeneoResult(ean=ean, status=PARSE_ERROR, products_no=sp["products_no"],
                           note="Ceneo pokazuje produkty, ale nie rozpoznałem listy (zapisano HTML w debug_ceneo/)")

    # Case 4: Zero catalog hits -> optionally query third-party marketplace partial if enabled.
    res = CeneoResult(ean=ean, status=NOT_IN_CATALOG, products_no=sp["products_no"],
                      note="Ceneo: brak produktu w katalogu dla tego EAN")
    if use_marketplace_fallback and sp["marketplace_block"]:
        prices, merr = fetch_marketplace_prices(client, ean, referer=search_url)
        res.marketplace_prices = prices
        if prices:
            res.status, res.price = MARKETPLACE_ONLY, min(prices)
            res.note = "tylko oferty partnerów (wyszukiwanie tekstowe - zweryfikuj, czy to ten sam produkt)"
        elif merr:
            res.note += f"; partnerzy: {merr}"
    return res


def fetch_marketplace_prices(client: CeneoClient, ean: str, referer: str) -> Tuple[List[float], Optional[str]]:
    """
    UNVERIFIED: Query Ceneo's AJAX marketplace partial (`GetMarketplacesOffers`) using text search.
    Returns `(list_of_prices, error_message_or_None)`.
    """
    url = f"{BASE_URL}/Partials/GetMarketplacesOffers?searchPhrase={ean}"
    resp, err, msg = client.get(url, tag=f"{ean}_marketplace",
                                headers={"X-Requested-With": "XMLHttpRequest", "Referer": referer})
    if err:
        return [], f"{err} {msg}".strip()
    soup = BeautifulSoup(resp.text, "html.parser")
    prices = [p for p in (_price_from_tag(t) for t in soup.select(".price")) if p]
    if not prices:
        client.dump(f"{ean}_marketplace_UNPARSED", resp.text)
    return prices, None


def get_ceneo_result(ean, *, client: Optional[CeneoClient] = None, use_marketplace_fallback=False,
                     exclude_shops=("castorama",), exclude_shop_ids=(),
                     use_cache=True, cache_ttl_hours=12) -> CeneoResult:
    """
    Main public API: normalize `ean`, check the TTL cache, and return a full `CeneoResult`
    containing the lowest competitor price and diagnostic status.
    """
    norm = normalize_ean(ean)
    if not norm:
        return CeneoResult(ean=str(ean), status=INVALID_EAN, note="EAN pusty albo za długi")
    if use_cache:
        hit = _cache_get(norm, cache_ttl_hours)
        if hit:
            return hit
    result = _fetch(norm, client or get_client(), use_marketplace_fallback, exclude_shops, exclude_shop_ids)
    if use_cache and result.status in CACHEABLE:
        _cache_put(norm, result)
    return result


def get_ceneo_price(ean) -> Optional[float]:
    """Drop-in replacement for the legacy `app.py` helper, returning only `float | None`."""
    return get_ceneo_result(ean).price