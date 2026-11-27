"""
Castorama Price Monitor & Market Positioning Dashboard (`app.py`).

Main Streamlit application that compares Castorama retail prices against key DIY
competitors (Bricomarché, Leroy Merlin, and PSB Mrówka) using EAN barcodes.

Core workflow:
1. Loads an Excel sales/assortment sheet (or built-in synthetic demo data) and
   filters out Castorama/Kingfisher private-label brands.
2. Excludes EANs previously marked as permanently skipped (no competitor offers)
   stored in `../data/top100_pominiete.json`.
3. Fetches live prices concurrently via a thread pool with per-host rate limiting,
   combining an external scanner API (Budopromki) with direct HTML scraping fallbacks.
4. Renders interactive Plotly dashboards, price-index KPIs, and CSV/JSON exports,
   plus a single-EAN quick lookup widget at the bottom of the page.
"""

import streamlit as st
import pandas as pd
import os
import json
import requests
from bs4 import BeautifulSoup
import time
import re
import plotly.express as px
import unicodedata
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urlparse
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# =============================================================================
# 1. CONFIGURATION & LOCAL OVERRIDES
# =============================================================================
# Default public configuration used when `config_local.py` is absent (e.g., on GitHub/Cloud).
STORE_ID = None
UPLOAD_LABEL = "Wgraj arkusz produktów (.xlsx)"
UPLOAD_WARNING = "⚠️ Wgraj plik arkusza (.xlsx) w panelu bocznym po lewej stronie, aby rozpocząć analizę."

# Logical-to-Excel column name mapping so internal BI reports can be swapped cleanly.
COLUMNS = {
    "code": "Kod produktu",
    "ean": "EAN",
    "status": "Status dostępności",
    "sales_qty": "Sprzedaż [ilość]",
    "sales_val": "Sprzedaż [wartość]",
    "margin": "Marża [%]",
}

# Override defaults with store-specific IDs and internal BI column headers if available locally.
try:
    from config_local import STORE_ID, UPLOAD_LABEL, UPLOAD_WARNING, COLUMNS
except ImportError:
    pass

st.set_page_config(page_title="Analizator Cen Castorama", layout="wide")
st.title("📊 Monitor Cen i Pozycjonowanie Cenowe Castoramy")

# =============================================================================
# 2. HTTP CLIENT, RATE LIMITING & CONCURRENCY INFRASTRUCTURE
# =============================================================================
MAX_WORKERS = 6              # Max concurrent threads during batch EAN scanning
REQUEST_TIMEOUT = (5, 12)    # (connect_timeout_sec, read_timeout_sec)
MIN_INTERVAL_API = 0.05      # Minimum delay (sec) between requests to the JSON API
MIN_INTERVAL_HTML = 0.25     # Minimum delay (sec) between direct HTML page scrapes

# Prefer the faster C-based `lxml` parser when installed; fall back to stdlib `html.parser`.
try:
    import lxml

    HTML_PARSER = "lxml"
except ImportError:
    HTML_PARSER = "html.parser"

# Sentinel object distinguishing "argument not passed" from an explicit `None` API response.
_UNSET = object()

# Thread-local storage holding a dedicated `requests.Session` and error counter per worker thread.
_tls = threading.local()

# Registry mapping domain hostnames -> `_RateLimiter` instances across all threads.
_limiters = {}
_limiters_lock = threading.Lock()


class _RateLimiter:
    """Thread-safe slot-reservation rate limiter enforcing a minimum gap between requests."""

    def __init__(self, min_interval):
        self.min_interval = min_interval
        self._lock = threading.Lock()
        self._next_slot = 0.0

    def wait(self):
        """Reserve the next available timestamp slot and sleep outside the lock if needed."""
        with self._lock:
            now = time.monotonic()
            start = max(now, self._next_slot)
            self._next_slot = start + self.min_interval
        if start > now:
            time.sleep(start - now)


def _limiter_for(url):
    """Return (or lazily create) the domain-specific `_RateLimiter` for a given URL."""
    host = urlparse(url).netloc
    with _limiters_lock:
        if host not in _limiters:
            interval = MIN_INTERVAL_API if "budopromki" in host else MIN_INTERVAL_HTML
            _limiters[host] = _RateLimiter(interval)
        return _limiters[host]


def _get_session():
    """Return a thread-local `requests.Session` configured with connection pooling and retries."""
    session = getattr(_tls, "session", None)
    if session is None:
        session = requests.Session()
        # Retry transient connection errors and 5xx/429 responses with exponential backoff.
        retry = Retry(
            total=2,
            connect=2,
            read=0,
            backoff_factor=0.7,
            status_forcelist=(429, 500, 502, 503, 504),
            respect_retry_after_header=False,
        )
        adapter = HTTPAdapter(max_retries=retry)
        session.mount("https://", adapter)
        session.mount("http://", adapter)
        _tls.session = session
    return session


def http_get(url, **kwargs):
    """
    Perform a rate-limited HTTP GET using the current thread's session.

    Increments `_tls.errors` on network exceptions or HTTP >= 400 (excluding 404,
    which legitimately indicates a missing product rather than a transport failure).
    """
    _limiter_for(url).wait()
    kwargs.setdefault("timeout", REQUEST_TIMEOUT)
    try:
        response = _get_session().get(url, **kwargs)
    except requests.RequestException:
        _tls.errors = getattr(_tls, "errors", 0) + 1
        raise
    if response.status_code >= 400 and response.status_code != 404:
        _tls.errors = getattr(_tls, "errors", 0) + 1
    return response


# =============================================================================
# 3. PRICE FETCHERS & SCRAPERS (API + DIRECT HTML FALLBACKS)
# =============================================================================
def fetch_budopromki_data(ean):
    """Query the Budopromki scanner API for all retailer offers matching `ean`."""
    ean = str(ean).strip()
    url = f"https://ext.budopromki.pl/api/scanner/compare/{ean}"
    try:
        response = http_get(
            url,
            headers={"Accept": "application/json", "User-Agent": "Mozilla/5.0"},
        )
        response.raise_for_status()
        data = response.json()
    except (requests.RequestException, ValueError) as e:
        print(f"Budopromki: błąd pobierania EAN {ean}: {e}")
        return None
    return data if isinstance(data, dict) else None


def get_budopromki_offer(ean, source, store_id=None, data=_UNSET):
    """
    Extract the lowest offer price and product title for a specific retailer (`source`)
    from Budopromki API payload.

    Optionally filters by `store_id` (used for local Castorama store pricing) and
    reuses pre-fetched `data` when provided to avoid duplicate API calls.
    """
    if data is _UNSET:
        data = fetch_budopromki_data(ean)
    if not data:
        return None, None

    offers = [
        offer
        for offer in data.get("offers", [])
        if offer.get("source", "").lower() == source.lower()
        and str(offer.get("ean", ean)) == str(ean)
        and isinstance(offer.get("price"), (int, float))
    ]

    # Restrict offers to a specific physical store ID if configured (e.g., STORE_ID = "1690").
    if store_id is not None:
        available_stores = [
            offer for offer in offers if str(offer.get("storeId")) == str(store_id)
        ]
        if not available_stores:
            stores = ", ".join(
                f"{o.get('storeId')} ({o.get('storeName')})" for o in offers
            )
            print(
                f"Budopromki: brak {source} dla storeId={store_id}, "
                f"EAN {ean}. Dostępne sklepy: {stores or 'brak'}"
            )
            return None, None
        offers = available_stores

    if not offers:
        return None, None

    offer = min(offers, key=lambda item: item["price"])
    return float(offer["price"]), (offer.get("name") or data.get("productName"))


# Regex patterns for extracting embedded JSON price fields from Castorama product HTML.
_PRICE_PATTERNS = [
    re.compile(r'"price"\s*:\s*"?(\d+(?:\.\d{1,2})?)"?'),
    re.compile(r'"priceValue"\s*:\s*"?(\d+(?:\.\d{1,2})?)"?'),
    re.compile(r'"amount"\s*:\s*"?(\d+(?:\.\d{1,2})?)"?'),
]
_TITLE_SUFFIX = re.compile(r"\s*[|–-]\s*Castorama(?:\.pl)?.*$", re.IGNORECASE)


def get_castorama_data_direct(ean):
    """
    Scrape Castorama.pl product page directly (`https://www.castorama.pl/p/<ean>_CAPL.prd`)
    as a fallback when the API lacks a Castorama offer.
    """
    url = f"https://www.castorama.pl/p/{ean}_CAPL.prd"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
        "Accept-Language": "pl-PL,pl;q=0.9",
    }
    try:
        response = http_get(url, headers=headers, allow_redirects=True)
        if response.status_code != 200:
            print(f"Castorama: HTTP {response.status_code} dla EAN {ean}")
            return None, None

        text = response.text
        soup = BeautifulSoup(text, HTML_PARSER)

        # Extract product title from OpenGraph/Twitter metadata, falling back to <h1>.
        product_name = None
        for selector in (
            'meta[property="og:title"]',
            'meta[name="twitter:title"]',
        ):
            tag = soup.select_one(selector)
            if tag and tag.get("content"):
                product_name = tag["content"].strip()
                break

        if not product_name:
            h1 = soup.select_one("h1")
            if h1:
                product_name = h1.get_text(" ", strip=True)

        if product_name:
            product_name = _TITLE_SUFFIX.sub("", product_name).strip()

        # Scan raw HTML/inline JSON scripts for the first valid positive price.
        for pattern in _PRICE_PATTERNS:
            for match in pattern.finditer(text):
                try:
                    price = float(match.group(1))
                except ValueError:
                    continue
                if price > 0.01:
                    return price, product_name

        return None, product_name

    except requests.RequestException as e:
        print(f"Błąd pobierania danych Castoramy dla EAN {ean}: {e}")
        return None, None


def get_castorama_price(ean):
    """Convenience wrapper returning only Castorama's numeric price."""
    price, _ = get_castorama_data(ean)
    return price


def get_castorama_data(ean, data=_UNSET):
    """Retrieve Castorama `(price, product_name)` via API first, falling back to direct HTML."""
    price, product_name = get_budopromki_offer(
        ean,
        source="castorama",
        store_id=STORE_ID,
        data=data,
    )
    if price is not None:
        return price, product_name

    return get_castorama_data_direct(ean)


def get_brico_price(ean, data=_UNSET):
    """Retrieve Bricomarché price for `ean` from the Budopromki payload."""
    ean = str(ean).strip()
    if not ean:
        return None

    if data is _UNSET:
        data = fetch_budopromki_data(ean)
    if not data:
        return None

    # Verify top-level EAN matches to guard against mismatched API responses.
    if str(data.get("ean", "")) != ean:
        print(f"Budopromki: niezgodny EAN dla {ean}")
        return None

    for offer in data.get("offers", []):
        if offer.get("source") != "bricomarche":
            continue

        offer_ean = offer.get("ean")
        if offer_ean and str(offer_ean) != ean:
            continue

        try:
            price = float(offer.get("price"))
        except (TypeError, ValueError):
            continue

        if price > 0:
            print(f"Bricomarché: {offer.get('name')} | {price:.2f} zł")
            return price

    print(f"Budopromki: brak oferty Bricomarché dla EAN {ean}")
    return None


def get_leroy_price(ean, data=_UNSET):
    """Retrieve Leroy Merlin price, checking multiple possible source slug variants."""
    ean = str(ean).strip()
    if not ean:
        return None

    if data is _UNSET:
        data = fetch_budopromki_data(ean)

    for source in ("leroymerlin", "leroy_merlin", "leroy-merlin"):
        price, product_name = get_budopromki_offer(ean, source=source, data=data)
        if price is not None:
            print(f"Leroy Merlin: {product_name or ean} | {price:.2f} zł")
            return price

    print(f"Budopromki: brak oferty Leroy Merlin dla EAN {ean}")
    return None


def get_mrowka_price(query_term):
    """
    Scrape PSB Mrówka search results for an available product matching `query_term` (EAN).

    When `query_term` is an 8+ digit EAN, enforces that the product's URL slug contains
    the exact EAN so fuzzy text search matches are discarded.
    """
    query = str(query_term).strip()
    url = "https://mrowka.com.pl/wyszukiwanie"
    params = {"_Search": query, "_Feature": "Available"}
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/130.0.0.0 Safari/537.36"
        ),
        "Accept-Language": "pl-PL,pl;q=0.9",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    }
    try:
        response = http_get(url, params=params, headers=headers)
        if response.status_code != 200:
            print(f"Mrówka: HTTP {response.status_code} | URL: {response.url}")
            return None

        soup = BeautifulSoup(response.text, HTML_PARSER)
        products = soup.select(".product-item")
        if not products:
            print(f"Mrówka: brak wyników dla: {query}")
            return None

        # Require exact EAN presence in the product href when searching by barcode.
        if query.isdigit() and len(query) >= 8:
            exact_products = []
            for product in products:
                link = product.select_one("a[href]")
                if link and query in link.get("href", ""):
                    exact_products.append(product)
            if not exact_products:
                print(f"Mrówka: nie znaleziono dokładnego dopasowania EAN {query}")
                return None
            products = exact_products

        # Parse Polish price formatting (non-breaking space thousand separators, comma decimals).
        for product in products:
            price_element = product.select_one(".product-price .price")
            if not price_element:
                continue
            price_text = price_element.get_text(" ", strip=True)
            match = re.search(
                r"\d+(?:[\s\u00a0]\d{3})*(?:[,.]\d{2})?",
                price_text,
            )
            if match:
                price_string = re.sub(r"[\s\u00a0]", "", match.group()).replace(
                    ",", "."
                )
                price = float(price_string)
                if price > 0:
                    return price

        print(f"Mrówka: nie odczytano ceny dla: {query}")
        return None

    except (requests.RequestException, ValueError) as e:
        print(f"Błąd pobierania ceny Mrówki: {e}")
        return None


def fetch_product_prices(ean):
    """
    Worker task executed in `ThreadPoolExecutor` to gather prices across all 4 retailers
    for a single EAN, sharing a single Budopromki API call across Castorama, Brico, and Leroy.
    """
    ean = str(ean).strip()
    _tls.errors = 0
    result = {
        "ean": ean,
        "casto_p": None,
        "casto_name": None,
        "brico_p": None,
        "leroy_p": None,
        "mrowka_p": None,
        "errors": 0,
    }
    try:
        data = fetch_budopromki_data(ean)
        result["casto_p"], result["casto_name"] = get_castorama_data(ean, data=data)
        result["brico_p"] = get_brico_price(ean, data=data)
        result["leroy_p"] = get_leroy_price(ean, data=data)
        result["mrowka_p"] = get_mrowka_price(ean)
    except Exception as error:
        print(f"Błąd przetwarzania EAN {ean}: {error}")
        _tls.errors += 1
    result["errors"] = _tls.errors
    return result


# =============================================================================
# 4. DATA LOADING, CATEGORIZATION & DEMO DATASET
# =============================================================================
@st.cache_data
def classify_product_category(product_name):
    """Assign a high-level DIY department category using keyword matching on product name."""
    name = str(product_name or "").upper()
    rules = [
        (
            "Kleje, zaprawy i fugi",
            [
                "KLEJ",
                "ZAPRAWA",
                "FUGA",
                "GEOFLEX",
                "CEMENT",
                "GIPS",
                "GŁADŹ",
                "GLADZ",
                "SILIKON",
                "PIANA",
            ],
        ),
        (
            "Farby i impregnaty",
            [
                "FARBA",
                "EMALIA",
                "LAKIER",
                "IMPREGNAT",
                "GRUNT",
                "PODKŁAD",
                "PODKLAD",
                "BEJCA",
            ],
        ),
        (
            "Narzędzia i osprzęt",
            [
                "WIERTŁO",
                "WIERTLO",
                "WKRĘTAK",
                "WKRETAK",
                "WKRĘT",
                "WKRET",
                "MŁOTEK",
                "MLOTEK",
                "TARCZA",
                "SZLIFIER",
                "PIŁA",
                "PILA",
                "KLUCZ",
                "BIT ",
                "POZIOMICA",
                "WIERTARKO",
                "TAŚMA",
                "TASMA",
                "WD-40",
            ],
        ),
        (
            "Materiały budowlane",
            [
                "PŁYTA",
                "PLYTA",
                "CEGŁA",
                "CEGLA",
                "BLOCZEK",
                "WEŁNA",
                "WELNA",
                "STYROPIAN",
                "FOLIA",
                "PAPA",
                "PŁYTKI",
                "PLYTKI",
                "PANEL",
                "PANELE",
            ],
        ),
        (
            "Instalacje i hydraulika",
            [
                "RURA",
                "ZAWÓR",
                "ZAWOR",
                "SYFON",
                "BATERIA",
                "KRAN",
                "WĄŻ",
                "WAZ ",
                "KANALIZ",
                "KOLANKO",
                "ZŁĄCZKA",
                "ZLACZKA",
            ],
        ),
        (
            "Elektryka i oświetlenie",
            [
                "KABEL",
                "PRZEWÓD",
                "PRZEWOD",
                "GNIAZDO",
                "WŁĄCZNIK",
                "WLACZNIK",
                "ŻARÓWKA",
                "ZAROWKA",
                "LED",
                "OPRAWA",
                "LAMPA",
            ],
        ),
        (
            "Ogród i zewnętrzne",
            [
                "OGROD",
                "OGRÓD",
                "TRAWA",
                "NASIONA",
                "DONICA",
                "WĄŻ OGRODOWY",
                "WAZ OGRODOWY",
                "KOSIARKA",
                "PODKASZARKA",
            ],
        ),
        (
            "Przechowywanie i organizacja",
            ["REGAŁ", "REGAL", "POJEMNIK", "SKRZYNKA", "WIESZAK", "ORGANIZER"],
        ),
        (
            "Ochrona i BHP",
            [
                "RĘKAWICE",
                "REKAWICE",
                "OKULARY OCHRONNE",
                "MASKA",
                "KASK",
                "ODZIEŻ ROBOCZA",
                "ODZIEZ ROBOCZA",
            ],
        ),
        (
            "Wyposażenie wnętrz",
            [
                "UCHWYT",
                "KLAMKA",
                "ZAMEK",
                "LISTWA",
                "ROLET",
                "ZASŁONA",
                "ZASLONA",
                "DYWAN",
                "LUSTRO",
                "PÓŁKA",
                "POLKA",
            ],
        ),
    ]
    for category, keywords in rules:
        if any(keyword in name for keyword in keywords):
            return category
    return "Pozostałe / do przypisania"


@st.cache_data
def load_top_100_from_file(uploaded_file):
    """
    Parse an uploaded Excel report, normalize EAN strings, strip Castorama/Kingfisher
    private-label brands (which competitors do not carry), and sort by unit sales volume.
    """
    df = pd.read_excel(uploaded_file)

    col_code = COLUMNS["code"]
    col_ean = COLUMNS["ean"]
    col_status = COLUMNS["status"]
    col_sales_qty = COLUMNS["sales_qty"]
    col_sales_val = COLUMNS["sales_val"]
    col_margin = COLUMNS["margin"]

    df = df.dropna(subset=[col_code, col_ean]).copy()
    df["Kod produktu"] = df[col_code].astype(str).str.strip()
    # Strip trailing ".0" caused by Excel reading numeric EAN columns as floats.
    df["EAN"] = df[col_ean].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()

    # Exclusive Castorama / Kingfisher private labels to exclude from competitor benchmarking.
    own_brands = [
        "CASTORAMA",
        "OPP",
        "KLIKSTROM",
        "MAGNUSSON",
        "MYKO",
        "SITE",
        "SMITH & LOCKE",
        "VERVE",
        "VOLDEN",
        "MAC ALLISTER",
        "MACALLISTER",
        "ERBAUER",
        "FORGE STEEL",
        "GOODHOME",
        "DIALL",
        "FORTIA",
        "FORTRESS",
        "JACOBSEN",
    ]
    brand_pattern = (
        r"\b(?:" + "|".join(re.escape(brand) for brand in own_brands) + r")\b"
    )

    own_brand_mask = df["Kod produktu"].str.contains(
        brand_pattern, case=False, na=False, regex=True
    )
    df = df.loc[~own_brand_mask].copy()

    if col_status in df.columns:
        df["Status"] = df[col_status]
    else:
        df["Status"] = "Brak danych"

    df["Kategoria"] = df["Kod produktu"].apply(classify_product_category)
    df["Sprzedaż [ilość]"] = pd.to_numeric(df.get(col_sales_qty), errors="coerce")
    df["Sprzedaż [wartość]"] = pd.to_numeric(df.get(col_sales_val), errors="coerce")
    df["Marża [%]"] = pd.to_numeric(df.get(col_margin), errors="coerce")

    return df.sort_values(by="Sprzedaż [ilość]", ascending=False, na_position="last")


@st.cache_data
def generate_demo_dataframe():
    """Return a 25-item synthetic DIY dataset with real EANs for testing without an Excel file."""
    demo_items = [
        (
            "KLEJ ŻELOWY ATLAS GEOFLEX 25KG",
            "5905400358414",
            "Aktywny",
            420,
            31500.0,
            18.5,
        ),
        (
            "GRUNT GŁĘBOKO PENETRUJĄCY CERESIT CT17 10L",
            "5900089117487",
            "Aktywny",
            315,
            22050.0,
            22.0,
        ),
        (
            "GŁADŹ SZPACHLOWA ACRYL-PUTZ ST10 START 20KG",
            "5903973100232",
            "Aktywny",
            290,
            17400.0,
            19.4,
        ),
        (
            "SILIKON SANITARNY SOUDAL BIAŁY 280ML",
            "5411183006744",
            "Aktywny",
            260,
            7280.0,
            28.1,
        ),
        (
            "PIANA MONTAŻOWA TYTAN PROFESSIONAL 750ML",
            "5903518041563",
            "Aktywny",
            240,
            6960.0,
            24.5,
        ),
        (
            "FARBA LATEKSOWA DULUX EASYCARE BIAŁA 10L",
            "5904078201244",
            "Aktywny",
            210,
            35700.0,
            16.8,
        ),
        ("FARBA ŚNIEŻKA EKO BIAŁA 10L", "5903973001676", "Aktywny", 195, 19500.0, 15.2),
        (
            "KLEJ MONTAŻOWY MAMUT GLUE BOSTIK 290ML",
            "8711595096652",
            "Aktywny",
            185,
            6475.0,
            26.0,
        ),
        (
            "IMPREGNAT OCHRONNY VIDARON DĄB 4.5L",
            "5903973164203",
            "Aktywny",
            160,
            14400.0,
            21.3,
        ),
        (
            "PREPARAT WIELOFUNKCYJNY WD-40 400ML",
            "5032227480568",
            "Aktywny",
            150,
            4200.0,
            31.0,
        ),
        (
            "FUGA CEKOL C-01 JASNOSZARA 2KG",
            "5906474010024",
            "Aktywny",
            140,
            2520.0,
            29.5,
        ),
        ("ZAPRAWA TYNKARSKA ATLAS 25KG", "5905400105063", "Aktywny", 135, 3375.0, 14.0),
        (
            "FOLIA W PŁYNIE ATLAS WODER E 5KG",
            "5905400174359",
            "Aktywny",
            125,
            9375.0,
            23.4,
        ),
        (
            "SZLIFIERKA KĄTOWA BOSCH GWS 750-125",
            "3165140832267",
            "Tymczasowy brak",
            115,
            29900.0,
            12.5,
        ),
        (
            "WIERTARKO-WKRĘTARKA MAKITA DF333DWAE",
            "0088381872928",
            "Aktywny",
            105,
            52500.0,
            11.8,
        ),
        (
            "TARCZA DO CIĘCIA METALU NORTON 125X1.0MM",
            "3157629368183",
            "Aktywny",
            380,
            1900.0,
            38.0,
        ),
        (
            "TAŚMA MALARSKA BLUE DOLPHIN 48MM X 50M",
            "5907758507537",
            "Aktywny",
            340,
            4760.0,
            34.2,
        ),
        (
            "SYFON UMYWALKOWY BUTELKOWY McALPINE BIAŁY",
            "5012044000019",
            "Aktywny",
            95,
            2850.0,
            32.0,
        ),
        (
            "ZAWÓR KULOWY WODNY FERRO 1/2 CALA",
            "5901095510113",
            "Aktywny",
            90,
            2160.0,
            35.5,
        ),
        (
            "ŻARÓWKA LED PHILIPS E27 13W CIEPŁA BIEL",
            "8718699763596",
            "Aktywny",
            220,
            3960.0,
            27.8,
        ),
        (
            "PRZEWÓD INSTALACYJNY YDYp 3X2.5 100M",
            "5901854400154",
            "Aktywny",
            80,
            36000.0,
            10.5,
        ),
        (
            "GNIAZDO PODWÓJNE Z UZIEMIENIEM OSPEL AS BIAŁE",
            "5907577451851",
            "Aktywny",
            175,
            3150.0,
            33.1,
        ),
        (
            "RĘKAWICE ROBOCZE POWLEKANE OX-LATEKS ROZM. 10",
            "5907522911034",
            "Aktywny",
            450,
            2250.0,
            42.0,
        ),
        (
            "POZIOMICA ALUMINIOWA STANLEY CLASSIC 100CM",
            "3253561431036",
            "Aktywny",
            65,
            5850.0,
            25.0,
        ),
        (
            "SKRZYNKA NARZĘDZIOWA KETER PRO GEAR 22",
            "7290106931527",
            "Tymczasowy brak",
            55,
            11550.0,
            20.5,
        ),
    ]
    df = pd.DataFrame(
        demo_items,
        columns=[
            "Kod produktu",
            "EAN",
            "Status",
            "Sprzedaż [ilość]",
            "Sprzedaż [wartość]",
            "Marża [%]",
        ],
    )
    df["Kategoria"] = df["Kod produktu"].apply(classify_product_category)
    return df.sort_values(by="Sprzedaż [ilość]", ascending=False, na_position="last")


# =============================================================================
# 5. PERSISTENT STATE MANAGEMENT (SKIPPED EANS & SCAN PROGRESS)
# =============================================================================
def get_skipped_products_path():
    """Resolve `../data/top100_pominiete.json` relative to this script, creating `../data` if needed."""
    current_dir = os.path.dirname(os.path.abspath(__file__))
    data_dir = os.path.abspath(os.path.join(current_dir, "..", "data"))
    os.makedirs(data_dir, exist_ok=True)
    return os.path.join(data_dir, "top100_pominiete.json")


def load_skipped_products():
    """Load the dictionary of permanently skipped EANs (`{ean: {product, reason}}`)."""
    path = get_skipped_products_path()
    try:
        with open(path, "r", encoding="utf-8") as file:
            data = json.load(file)
        return data if isinstance(data, dict) else {}
    except FileNotFoundError:
        return {}
    except (json.JSONDecodeError, OSError) as error:
        print(f"Nie udało się wczytać listy pominiętych produktów: {error}")
        return {}


def save_skipped_products(products):
    """Atomically write `products` to `top100_pominiete.json` via a temporary file + `os.replace`."""
    path = get_skipped_products_path()
    temp_path = path + ".tmp"
    try:
        with open(temp_path, "w", encoding="utf-8") as file:
            json.dump(products, file, ensure_ascii=False, indent=2)
        os.replace(temp_path, path)
    except OSError as error:
        print(f"Nie udało się zapisać listy pominiętych produktów: {error}")


def get_scan_state_path():
    """Resolve `../data/top100_scan_state.json` tracking whether the initial 100-item sweep finished."""
    current_dir = os.path.dirname(os.path.abspath(__file__))
    data_dir = os.path.abspath(os.path.join(current_dir, "..", "data"))
    os.makedirs(data_dir, exist_ok=True)
    return os.path.join(data_dir, "top100_scan_state.json")


def load_scan_state():
    """Load scan state flags from disk, defaulting to `initial_scan_completed=False`."""
    try:
        with open(get_scan_state_path(), "r", encoding="utf-8") as file:
            state = json.load(file)
        return state if isinstance(state, dict) else {"initial_scan_completed": False}
    except FileNotFoundError:
        return {"initial_scan_completed": False}
    except (json.JSONDecodeError, OSError) as error:
        print(f"Nie udało się wczytać stanu skanowania TOP 100: {error}")
        return {"initial_scan_completed": False}


def save_scan_state(state):
    """Atomically persist scan state metadata to `top100_scan_state.json`."""
    path = get_scan_state_path()
    temp_path = path + ".tmp"
    try:
        with open(temp_path, "w", encoding="utf-8") as file:
            json.dump(state, file, ensure_ascii=False, indent=2)
        os.replace(temp_path, path)
    except OSError as error:
        print(f"Nie udało się zapisać stanu skanowania TOP 100: {error}")


# =============================================================================
# 6. STREAMLIT SIDEBAR (FILE UPLOADS & SKIP-LIST IMPORT/EXPORT)
# =============================================================================
st.sidebar.header("📁 Dane Wejściowe")
uploaded_excel = st.sidebar.file_uploader(UPLOAD_LABEL, type=["xlsx", "xls"])
use_demo_data = st.sidebar.checkbox(
    "🧪 Użyj danych demonstracyjnych (25 produktów DIY)",
    value=False,
    help="Wczytuje syntetyczny arkusz 25 popularnych produktów budowlanych (z prawdziwymi kodami EAN i przykładową sprzedażą/marżą), aby przetestować aplikację bez pliku Excel.",
)

uploaded_json = st.sidebar.file_uploader(
    "Wgraj top100_pominiete.json (opcjonalnie)", type=["json"]
)

# Initialize session-scoped skip database from disk on first render.
if "skipped_products" not in st.session_state:
    st.session_state["skipped_products"] = load_skipped_products()

# If user uploads a JSON skip list, load it once per unique `(name, size)` signature.
if uploaded_json is not None:
    file_sig = (uploaded_json.name, uploaded_json.size)
    if st.session_state.get("loaded_json_sig") != file_sig:
        try:
            uploaded_json.seek(0)
            loaded_data = json.load(uploaded_json)
            if isinstance(loaded_data, dict):
                st.session_state["skipped_products"] = loaded_data
                st.session_state["loaded_json_sig"] = file_sig
                save_skipped_products(loaded_data)
                st.sidebar.success(
                    f"✅ Wczytano bazę pominięć ({len(loaded_data)} EAN-ów). Nowe braki będą do niej dopisywane."
                )
        except Exception as e:
            st.sidebar.error(f"Błąd wczytywania pliku JSON: {e}")

skipped_products = st.session_state["skipped_products"]

st.sidebar.divider()
# Placeholder container populated at the bottom so export reflects newly skipped EANs from the current run.
sidebar_export_box = st.sidebar.container()


# =============================================================================
# 7. MAIN WORKSPACE: BATCH PRODUCT SCANNER & ANALYTICS DASHBOARD
# =============================================================================
st.header("🏆 Monitor produktów (Analiza Live)")
st.markdown(
    "Porównujemy ceny Castoramy z ofertami Bricomarché, Leroy Merlin i PSB Mrówka."
)

if uploaded_excel is None and not use_demo_data:
    st.warning(
        f"{UPLOAD_WARNING} Możesz też zaznaczyć opcję **🧪 Użyj danych demonstracyjnych** w panelu bocznym."
    )
else:
    try:
        # Step 7.1: Load source assortment and filter out permanently skipped EANs.
        if uploaded_excel is not None:
            df_top100_source = load_top_100_from_file(uploaded_excel)
        else:
            df_top100_source = generate_demo_dataframe()
            st.info(
                "🧪 **Tryb demonstracyjny:** Wczytano 25 przykładowych produktów DIY z syntetycznymi danymi sprzedażowymi i prawdziwymi kodami EAN."
            )

        scan_state = load_scan_state()
        initial_scan_completed = (
            bool(scan_state.get("initial_scan_completed", False))
            and scan_state.get("scan_logic_version") == 2
        )
        skipped_eans = {str(ean).strip() for ean in skipped_products}

        df_top100 = df_top100_source.loc[
            ~df_top100_source["EAN"].astype(str).str.strip().isin(skipped_eans)
        ].copy()
        removed_from_current_top = len(df_top100_source) - len(df_top100)

        st.caption(
            f"Aktywne produkty do analizy: {len(df_top100)} z {len(df_top100_source)} "
            f"produktów z pliku po odfiltrowaniu marek własnych. "
            f"Trwale pominięte po wcześniejszym skanowaniu: {removed_from_current_top}. "
            "Produkty bez jakiejkolwiek ceny u konkurencji nie będą ponownie sprawdzane."
        )

        # Step 7.2: Configure batch size (default 100 on initial sweep, 25 on subsequent runs).
        if initial_scan_completed:
            st.info(
                "Pierwsza partia 100 produktów została już sprawdzona. Wybierz, ile "
                "produktów sprawdzić teraz — domyślnie 25, ale możesz ustawić do 500. "
                "Lista jest pobierana z całego arkusza po odrzuceniu pominiętych EAN-ów."
            )
            default_scan_count = 25
            slider_key = "scan_count_regular"
        else:
            st.info(
                "Pierwszy skan domyślnie obejmuje 100 pierwszych aktywnych produktów "
                "z całego arkusza, a nie tylko pierwsze 100 wierszy. Po odrzuceniu "
                "produktów bez ofert konkurencji aplikacja dobierze kolejne pozycje "
                "z dalszej części tabeli. Możesz też ustawić mniejszą lub większą partię (do 500)."
            )
            default_scan_count = 100
            slider_key = "scan_count_initial"

        scan_count = st.slider(
            "Ile produktów sprawdzić w tym uruchomieniu?",
            min_value=1,
            max_value=500,
            value=min(default_scan_count, max(1, len(df_top100))),
            step=1,
            key=slider_key,
            help=(
                "Liczba dotyczy aktywnych produktów z całego arkusza. EAN-y, dla których "
                "nie zostanie znaleziona żadna cena u konkurencji, są zapisywane "
                "na stałe na liście pominięć."
            ),
        )
        actual_scan_count = min(scan_count, len(df_top100))
        st.caption(
            f"Aktywne produkty: {len(df_top100)}. W tym uruchomieniu zostanie "
            f"sprawdzonych maksymalnie {actual_scan_count}."
        )
        initial_target_count = min(100, len(df_top100))
        if not initial_scan_completed and actual_scan_count >= initial_target_count:
            scan_button_label = f"🔎 Pierwszy skan — {actual_scan_count} produktów"
        else:
            scan_button_label = f"🔄 Sprawdź {actual_scan_count} produktów"

        # Reset button clears the permanent skip list, scan state, and cached results.
        reset_col, _ = st.columns([1, 3])
        with reset_col:
            if st.button("♻️ Przywróć pominięte produkty"):
                st.session_state["skipped_products"] = {}
                st.session_state.pop("loaded_json_sig", None)
                save_skipped_products({})
                save_scan_state(
                    {"initial_scan_completed": False, "scan_logic_version": 2}
                )
                st.cache_data.clear()
                st.session_state.pop("last_scan", None)
                st.rerun()

        columns_to_show = ["Kod produktu", "EAN", "Status", "Sprzedaż [ilość]"]

        with st.expander("📋 Pokaż aktywną listę produktów", expanded=False):
            st.caption(
                "Lista jest sortowana według sprzedaży i pochodzi z wgranego arkusza lub danych demo. "
                "Poniżej widać pierwsze 100 aktywnych pozycji po odrzuceniu EAN-ów "
                "bez ofert konkurencji. Lista pominięć jest zapisana w pliku "
                "data/top100_pominiete.json."
            )
            st.dataframe(df_top100[columns_to_show].head(100), use_container_width=True)

        scan_clicked = st.button(scan_button_label)

        # Step 7.3: Execute concurrent price fetching when the user triggers a scan.
        if scan_clicked:
            is_initial_scan = not initial_scan_completed
            products_to_scan = df_top100.head(scan_count).copy()
            if is_initial_scan and len(products_to_scan) >= min(100, len(df_top100)):
                progress_text = f"Pierwszy skan: pobieranie cen dla {len(products_to_scan)} aktywnych produktów..."
                scan_mode_label = f"pierwsza partia ({len(products_to_scan)} produktów)"
            elif is_initial_scan:
                progress_text = f"Pierwszy skan: pobieranie cen dla {len(products_to_scan)} produktów..."
                scan_mode_label = (
                    f"częściowy skan początkowy ({len(products_to_scan)} produktów)"
                )
            else:
                progress_text = (
                    f"Pobieranie cen dla {len(products_to_scan)} produktów..."
                )
                scan_mode_label = (
                    f"standardowy skan ({len(products_to_scan)} produktów)"
                )

            my_bar = st.progress(0, text=progress_text)
            scan_started = time.perf_counter()

            rows = [row for _, row in products_to_scan.iterrows()]
            total_rows = len(rows)
            # Pre-allocate outcome list to preserve original sales-volume ordering.
            outcomes = [None] * total_rows
            skipped_count = 0
            error_count = 0
            done = 0

            executor = ThreadPoolExecutor(
                max_workers=max(1, min(MAX_WORKERS, total_rows))
            )
            try:
                future_to_pos = {
                    executor.submit(fetch_product_prices, str(row["EAN"])): pos
                    for pos, row in enumerate(rows)
                }

                for future in as_completed(future_to_pos):
                    pos = future_to_pos[future]
                    row = rows[pos]
                    ean = str(row["EAN"])
                    kod_art = str(row["Kod produktu"])
                    prices = future.result()

                    casto_p = prices["casto_p"]
                    casto_name = prices["casto_name"]
                    brico_p = prices["brico_p"]
                    mrowka_p = prices["mrowka_p"]
                    leroy_p = prices["leroy_p"]

                    search_query = casto_name if casto_name else ean

                    market_prices = [
                        p for p in [brico_p, mrowka_p, leroy_p] if p is not None
                    ]
                    best_market_price = min(market_prices) if market_prices else None

                    # Only permanently skip an EAN if NO competitor had a price AND there were
                    # zero HTTP/network errors (prevents false skips during transient outages).
                    if best_market_price is None:
                        if prices["errors"] == 0:
                            skipped_products[ean] = {
                                "product": kod_art,
                                "reason": "Brak ceny u konkurencji",
                            }
                            save_skipped_products(skipped_products)
                        else:
                            error_count += 1

                    if casto_p is None or best_market_price is None:
                        skipped_count += 1
                    else:
                        diff = round(casto_p - best_market_price, 2)

                        outcomes[pos] = {
                            "Kod produktu": kod_art,
                            "EAN": ean,
                            "Zeskanowana nazwa z Casto": search_query,
                            "Castorama.pl (zł)": casto_p if casto_p else None,
                            "Bricomarché (zł)": brico_p if brico_p else None,
                            "Leroy Merlin (zł)": leroy_p if leroy_p else None,
                            "Mrówka (zł)": mrowka_p if mrowka_p else None,
                            "Status": row.get("Status", "Brak danych"),
                            "Kategoria": row.get(
                                "Kategoria", "Pozostałe / do przypisania"
                            ),
                            "Sprzedaż [ilość]": pd.to_numeric(
                                row.get("Sprzedaż [ilość]"), errors="coerce"
                            ),
                            "Sprzedaż [wartość]": pd.to_numeric(
                                row.get("Sprzedaż [wartość]"), errors="coerce"
                            ),
                            "Marża [%]": pd.to_numeric(
                                row.get("Marża [%]"), errors="coerce"
                            ),
                            "Najtańszy rynek (zł)": (
                                best_market_price if best_market_price else None
                            ),
                            "Różnica (zł)": diff if diff is not None else None,
                        }

                    done += 1
                    my_bar.progress(
                        done / max(total_rows, 1),
                        text=f"Sprawdzono {done}/{total_rows}: {kod_art}",
                    )
            finally:
                executor.shutdown(wait=False, cancel_futures=True)

            results = [item for item in outcomes if item is not None]
            my_bar.empty()

            # Mark the initial sweep completed once at least 100 items (or the full dataset) ran.
            initial_batch_completed = len(products_to_scan) >= min(100, len(df_top100))
            if is_initial_scan and initial_batch_completed:
                save_scan_state(
                    {
                        "initial_scan_completed": True,
                        "initial_scan_completed_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                        "initial_batch_size": 100,
                        "scan_logic_version": 2,
                    }
                )

            # Persist scan summary in `session_state` so UI reruns do not wipe the report.
            st.session_state["last_scan"] = {
                "results": results,
                "scan_mode_label": scan_mode_label,
                "scanned_count": len(products_to_scan),
                "skipped_count": skipped_count,
                "error_count": error_count,
                "elapsed": time.perf_counter() - scan_started,
            }

        # Step 7.4: Render comparison table, KPIs, and Plotly visualizations from `last_scan`.
        last_scan = st.session_state.get("last_scan")

        if last_scan:
            results = last_scan["results"]

            st.success(
                f"✅ Analiza zakończona ({last_scan['scan_mode_label']}) w {last_scan['elapsed']:.0f} s. "
                f"Sprawdzone produkty: {last_scan['scanned_count']}. "
                f"Porównywalne produkty w raporcie: {len(results)}. "
                f"Pominięte w tym raporcie (brak ceny Castoramy lub konkurenta): {last_scan['skipped_count']}. "
                f"Zapisane na stałe do pomijania z powodu braku ofert konkurencji: "
                f"{len(skipped_products)} EAN-ów."
            )
            if last_scan["error_count"]:
                st.warning(
                    f"Dla {last_scan['error_count']} produktów wystąpiły błędy pobierania "
                    "(timeout, blokada lub błąd serwera), więc nie zapisano ich na stałe jako "
                    "pominiętych. Sprawdź je ponownie przy kolejnym skanie."
                )

            result_columns = [
                "Kod produktu",
                "EAN",
                "Zeskanowana nazwa z Casto",
                "Castorama.pl (zł)",
                "Bricomarché (zł)",
                "Leroy Merlin (zł)",
                "Mrówka (zł)",
                "Status",
                "Kategoria",
                "Sprzedaż [ilość]",
                "Sprzedaż [wartość]",
                "Marża [%]",
                "Najtańszy rynek (zł)",
                "Różnica (zł)",
            ]
            results_df = pd.DataFrame(results, columns=result_columns)

            if results_df.empty:
                st.warning(
                    "Nie znaleziono produktów z ceną Castoramy i przynajmniej jednego "
                    "konkurenta. Lista wejściowa jest dostępna w rozwijanej sekcji produktów."
                )
            else:
                # Format numeric price columns as strings for display and highlight price gaps.
                display_df = results_df.copy()

                for col in [
                    "Castorama.pl (zł)",
                    "Bricomarché (zł)",
                    "Mrówka (zł)",
                    "Leroy Merlin (zł)",
                    "Najtańszy rynek (zł)",
                    "Różnica (zł)",
                ]:
                    display_df[col] = display_df[col].apply(
                        lambda x: f"{x:.2f}" if pd.notnull(x) else "-"
                    )

                def color_diff(val):
                    """Highlight positive price gaps (Castorama more expensive) in red and negative in green."""
                    if val == "-":
                        return ""
                    try:
                        numeric_val = float(val)
                        if numeric_val > 0:
                            return "color: #ff4b4b; font-weight: bold"
                        elif numeric_val < 0:
                            return "color: #00c853; font-weight: bold"
                        return "color: gray"
                    except ValueError:
                        return ""

                styled_df = display_df.style.map(color_diff, subset=["Różnica (zł)"])
                st.dataframe(styled_df, use_container_width=True)

                # --- MARKET POSITIONING & PRICE INDEX ANALYTICS ---
                st.divider()
                st.header("📊 Świadomość cenowa — przegląd rynku")
                st.caption(
                    f"Wizualizacje bazują na {len(results_df)} produktach, dla których udało się uzyskać "
                    "cenę Castoramy i co najmniej jednego konkurenta. Analiza obejmuje aktywne produkty "
                    "z arkusza, z pominięciem EAN-ów zapisanych na liście trwałych wykluczeń."
                )

                competitor_cols = [
                    "Bricomarché (zł)",
                    "Leroy Merlin (zł)",
                    "Mrówka (zł)",
                ]
                for col in [
                    "Castorama.pl (zł)",
                    *competitor_cols,
                    "Najtańszy rynek (zł)",
                    "Różnica (zł)",
                ]:
                    results_df[col] = pd.to_numeric(results_df[col], errors="coerce")

                # Compute relative price indices (100 = parity with competitor average).
                results_df["Średnia konkurencji (zł)"] = results_df[
                    competitor_cols
                ].mean(axis=1, skipna=True)
                results_df["Różnica do najtańszego (%)"] = (
                    results_df["Castorama.pl (zł)"] / results_df["Najtańszy rynek (zł)"]
                    - 1
                ) * 100
                results_df["Indeks vs średnia konkurencji"] = (
                    results_df["Castorama.pl (zł)"]
                    / results_df["Średnia konkurencji (zł)"]
                    * 100
                )

                index_values = (
                    results_df["Indeks vs średnia konkurencji"]
                    .replace([float("inf"), -float("inf")], pd.NA)
                    .dropna()
                )
                index_value = index_values.mean() if not index_values.empty else None
                mean_gap = (
                    results_df["Różnica do najtańszego (%)"]
                    .replace([float("inf"), -float("inf")], pd.NA)
                    .dropna()
                )
                mean_gap_value = mean_gap.mean() if not mean_gap.empty else None
                cheaper_count = int(
                    (results_df["Różnica do najtańszego (%)"] < 0).sum()
                )
                over10_count = int(
                    (results_df["Różnica do najtańszego (%)"] > 10).sum()
                )

                # Top-level KPI cards.
                k1, k2, k3, k4 = st.columns(4)
                k1.metric(
                    "Indeks Castoramy vs średnia konkurencji",
                    (
                        f"{index_value:.1f}"
                        if index_value is not None and pd.notna(index_value)
                        else "Brak danych"
                    ),
                    help="100 = średnio na poziomie średniej ceny konkurentów dla tych samych produktów. Powyżej 100 oznacza drożej.",
                )
                k2.metric(
                    "Średnio vs najtańsza oferta",
                    (
                        f"{mean_gap_value:+.1f}%"
                        if mean_gap_value is not None and pd.notna(mean_gap_value)
                        else "Brak danych"
                    ),
                    help="Średnia różnica procentowa między ceną Castoramy a najtańszą znalezioną ofertą dla danego produktu.",
                )
                k3.metric(
                    "Produkty tańsze niż najtańsza oferta",
                    f"{cheaper_count}/{len(results_df)}",
                )
                k4.metric(
                    "Produkty droższe o ponad 10%", f"{over10_count}/{len(results_df)}"
                )

                # Chart 1: Pairwise price index per competitor (Castorama = 100).
                st.subheader("🏪 Jak wypada każdy konkurent?")
                comparison_rows = []
                for col in competitor_cols:
                    matched = results_df[["Castorama.pl (zł)", col]].dropna()
                    matched = matched[
                        (matched["Castorama.pl (zł)"] > 0) & (matched[col] > 0)
                    ]
                    if not matched.empty:
                        relative_index = (
                            matched[col] / matched["Castorama.pl (zł)"]
                        ).mean() * 100
                        comparison_rows.append(
                            {
                                "Sklep": col.replace(" (zł)", ""),
                                "Indeks ceny vs Castorama": relative_index,
                                "Liczba wspólnych produktów": len(matched),
                            }
                        )
                if comparison_rows:
                    competitor_df = pd.DataFrame(comparison_rows).sort_values(
                        "Indeks ceny vs Castorama"
                    )
                    fig_comp = px.bar(
                        competitor_df,
                        x="Sklep",
                        y="Indeks ceny vs Castorama",
                        text=competitor_df["Indeks ceny vs Castorama"].map(
                            lambda x: f"{x:.1f}"
                        ),
                        hover_data=["Liczba wspólnych produktów"],
                        title="Indeks cen konkurentów (Castorama = 100)",
                        labels={
                            "Indeks ceny vs Castorama": "Indeks cenowy",
                            "Sklep": "Konkurent",
                        },
                    )
                    fig_comp.add_hline(
                        y=100,
                        line_dash="dash",
                        line_color="gray",
                        annotation_text="Poziom Castoramy = 100",
                    )
                    fig_comp.update_layout(
                        yaxis_title="Indeks cenowy (100 = cena Castoramy)",
                        xaxis_title="",
                    )
                    st.plotly_chart(fig_comp, use_container_width=True)
                    st.caption(
                        "Indeks powyżej 100 oznacza, że konkurent ma wyższą średnią cenę na wspólnych produktów; poniżej 100 — niższą. Liczba porównań różni się zależnie od dostępności ofert."
                    )
                else:
                    st.info("Za mało wspólnych cen, aby porównać indeksy sklepów.")

                # Chart 2 & 3: Side-by-side Top 10 overpriced vs Top 10 best-priced SKUs.
                left, right = st.columns(2)
                with left:
                    st.subheader("🔺 Gdzie jesteśmy najdrożsi?")
                    most_expensive = results_df.nlargest(
                        10, "Różnica do najtańszego (%)"
                    ).sort_values("Różnica do najtańszego (%)")
                    if not most_expensive.empty:
                        fig_exp = px.bar(
                            most_expensive,
                            x="Różnica do najtańszego (%)",
                            y="Kod produktu",
                            orientation="h",
                            color="Różnica do najtańszego (%)",
                            hover_data=[
                                "EAN",
                                "Zeskanowana nazwa z Casto",
                                "Castorama.pl (zł)",
                                "Najtańszy rynek (zł)",
                                "Kategoria",
                            ],
                            title="Największa nadwyżka względem najtańszej oferty",
                            labels={
                                "Różnica do najtańszego (%)": "Drożej (%)",
                                "Kod produktu": "Kod produktu",
                            },
                        )
                        st.plotly_chart(fig_exp, use_container_width=True)
                with right:
                    st.subheader("🟢 Gdzie mamy przewagę?")
                    cheapest = results_df.nsmallest(
                        10, "Różnica do najtańszego (%)"
                    ).sort_values("Różnica do najtańszego (%)", ascending=False)
                    if not cheapest.empty:
                        fig_low = px.bar(
                            cheapest,
                            x="Różnica do najtańszego (%)",
                            y="Kod produktu",
                            orientation="h",
                            color="Różnica do najtańszego (%)",
                            hover_data=[
                                "EAN",
                                "Zeskanowana nazwa z Casto",
                                "Castorama.pl (zł)",
                                "Najtańszy rynek (zł)",
                                "Kategoria",
                            ],
                            title="Największa przewaga cenowa względem rynku",
                            labels={
                                "Różnica do najtańszego (%)": "Różnica (%)",
                                "Kod produktu": "Kod produktu",
                            },
                        )
                        st.plotly_chart(fig_low, use_container_width=True)

                # Chart 4: Revenue vs Price Gap scatter plot (top-right quadrant = highest repricing priority).
                st.subheader("🎯 Priorytety: różnica cenowa kontra sprzedaż")
                sales_plot = results_df.dropna(
                    subset=["Sprzedaż [wartość]", "Różnica do najtańszego (%)"]
                ).copy()
                if not sales_plot.empty:
                    fig_sales = px.scatter(
                        sales_plot,
                        x="Różnica do najtańszego (%)",
                        y="Sprzedaż [wartość]",
                        size="Sprzedaż [ilość]",
                        color="Kategoria",
                        hover_name="Zeskanowana nazwa z Casto",
                        hover_data=[
                            "Kod produktu",
                            "EAN",
                            "Castorama.pl (zł)",
                            "Najtańszy rynek (zł)",
                            "Marża [%]",
                            "Status",
                        ],
                        title="Sprzedaż wartościowa a pozycja cenowa",
                        labels={
                            "Różnica do najtańszego (%)": "Castorama drożej/taniej (%)",
                            "Sprzedaż [wartość]": "Sprzedaż netto (zł)",
                        },
                    )
                    fig_sales.add_vline(x=0, line_dash="dash", line_color="gray")
                    fig_sales.update_layout(legend_title_text="Kategoria")
                    st.plotly_chart(fig_sales, use_container_width=True)
                    st.info(
                        "**Jak czytać wykres:** po prawej od zera Castorama jest droższa "
                        "od najtańszej znalezionej oferty, a po lewej — tańsza. Im wyżej "
                        "leży punkt, tym większa sprzedaż wartościowa; większe kółko oznacza "
                        "więcej sprzedanych sztuk. W pierwszej kolejności sprawdzaj produkty "
                        "w prawej górnej części wykresu."
                    )
                else:
                    st.info("Brak danych sprzedażowych dla produktów porównywalnych.")

                # Chart 5: Histogram of percentage price gaps across scanned SKUs.
                st.subheader("📉 Rozkład różnic cenowych")
                gap_values = results_df["Różnica do najtańszego (%)"].dropna()
                if not gap_values.empty:
                    fig_hist = px.histogram(
                        results_df.dropna(subset=["Różnica do najtańszego (%)"]),
                        x="Różnica do najtańszego (%)",
                        nbins=12,
                        title="Ile produktów jest tańszych lub droższych od najtańszej oferty?",
                        labels={
                            "Różnica do najtańszego (%)": "Różnica ceny Castoramy do najtańszej oferty (%)"
                        },
                    )
                    fig_hist.add_vline(x=0, line_dash="dash", line_color="gray")
                    st.plotly_chart(fig_hist, use_container_width=True)

                # Chart 6: Department-level price positioning breakdown.
                st.subheader("🧱 Pozycjonowanie według kategorii (wstępne)")
                category_df = (
                    results_df.dropna(subset=["Indeks vs średnia konkurencji"])
                    .groupby("Kategoria", as_index=False)
                    .agg(
                        **{
                            "Indeks cenowy Castoramy": (
                                "Indeks vs średnia konkurencji",
                                "mean",
                            ),
                            "Liczba produktów": ("Kod produktu", "count"),
                            "Średnia różnica do najtańszego (%)": (
                                "Różnica do najtańszego (%)",
                                "mean",
                            ),
                        }
                    )
                    .sort_values("Indeks cenowy Castoramy", ascending=False)
                )
                if not category_df.empty:
                    fig_cat = px.bar(
                        category_df,
                        x="Indeks cenowy Castoramy",
                        y="Kategoria",
                        orientation="h",
                        text=category_df["Indeks cenowy Castoramy"].map(
                            lambda x: f"{x:.1f}"
                        ),
                        hover_data=[
                            "Liczba produktów",
                            "Średnia różnica do najtańszego (%)",
                        ],
                        title="Indeks Castoramy względem średniej konkurencji według kategorii",
                        labels={
                            "Indeks cenowy Castoramy": "Indeks (100 = średnia konkurencji)",
                            "Kategoria": "Kategoria",
                        },
                    )
                    fig_cat.add_vline(x=100, line_dash="dash", line_color="gray")
                    st.plotly_chart(fig_cat, use_container_width=True)
                    st.caption(
                        "Kategorie są przypisywane automatycznie na podstawie słów w nazwie produktu. Przed decyzjami biznesowymi warto zweryfikować kategorię i rozszerzyć reguły."
                    )

                # Actionable review table sorted by largest percentage price disadvantage first.
                st.subheader("📌 Lista produktów do sprawdzenia")
                priority_cols = [
                    "Kod produktu",
                    "EAN",
                    "Zeskanowana nazwa z Casto",
                    "Kategoria",
                    "Status",
                    "Castorama.pl (zł)",
                    "Najtańszy rynek (zł)",
                    "Różnica (zł)",
                    "Różnica do najtańszego (%)",
                    "Sprzedaż [wartość]",
                    "Marża [%]",
                ]
                priority_df = (
                    results_df[priority_cols]
                    .sort_values(
                        by=["Różnica do najtańszego (%)", "Sprzedaż [wartość]"],
                        ascending=[False, False],
                    )
                    .copy()
                )
                st.dataframe(priority_df, use_container_width=True, hide_index=True)

                # Bottom download buttons for CSV analysis report and updated JSON skip list.
                dl_col1, dl_col2 = st.columns(2)
                with dl_col1:
                    st.download_button(
                        "⬇️ Pobierz wyniki analizy CSV",
                        data=results_df.to_csv(index=False).encode("utf-8-sig"),
                        file_name="analiza_cen_castorama.csv",
                        mime="text/csv",
                        use_container_width=True,
                        key="download_csv_bottom",
                    )
                with dl_col2:
                    st.download_button(
                        f"⬇️ Pobierz zaktualizowany top100_pominiete.json ({len(skipped_products)} EAN)",
                        data=json.dumps(
                            skipped_products, ensure_ascii=False, indent=2
                        ).encode("utf-8"),
                        file_name="top100_pominiete.json",
                        mime="application/json",
                        use_container_width=True,
                        key="download_json_bottom",
                    )

    except (FileNotFoundError, ValueError, OSError) as error:
        st.error(f"Nie udało się wczytać pliku Excel: {error}")

# Populate the sidebar export container with the latest skip-list count.
with sidebar_export_box:
    st.subheader("💾 Eksport pominiętych")
    st.caption(f"Aktualnie w bazie pominięć: **{len(skipped_products)}** EAN-ów.")
    st.download_button(
        label="⬇️ Pobierz top100_pominiete.json",
        data=json.dumps(skipped_products, ensure_ascii=False, indent=2).encode("utf-8"),
        file_name="top100_pominiete.json",
        mime="application/json",
        use_container_width=True,
        key="download_json_sidebar",
    )

st.divider()

# =============================================================================
# 8. SINGLE-EAN QUICK PRICE LOOKUP WIDGET
# =============================================================================
st.header("🔎 Szybki Monitor Cen (Pojedynczy EAN)")

search_ean = st.text_input(
    "Zeskanuj kod EAN:", placeholder="Np. 5905400358414", key="search_ean"
)

if search_ean:
    if not search_ean.isdigit():
        st.error("Kod EAN powinien składać się wyłącznie z cyfr.")
    else:
        with st.spinner("Szybkie szukanie w sklepach..."):
            # Cache the single-EAN lookup in `session_state` for 10 minutes (600s) if error-free.
            quick = st.session_state.get("quick_lookup")
            if not (
                quick
                and quick["ean"] == search_ean
                and quick["errors"] == 0
                and time.time() - quick["fetched_at"] < 600
            ):
                quick = fetch_product_prices(search_ean)
                quick["fetched_at"] = time.time()
                st.session_state["quick_lookup"] = quick

            casto_price, casto_name = quick["casto_p"], quick["casto_name"]
            brico_price = quick["brico_p"]
            mrowka_price = quick["mrowka_p"]
            leroy_price = quick["leroy_p"]

            st.success("✅ Pobieranie ofert zakończone!")

            col0, col1, col2, col3 = st.columns(4)

            with col0:
                st.metric(
                    label="Castorama.pl",
                    value=f"{casto_price:.2f} zł" if casto_price else "Brak",
                )
                st.markdown(
                    f"[🔗 Castorama](https://www.castorama.pl/p/{search_ean}_CAPL.prd)"
                )

            with col1:
                st.metric(
                    label="Bricomarché",
                    value=f"{brico_price:.2f} zł" if brico_price else "Brak",
                )
                st.markdown(
                    f"[🔗 Bricomarché](https://www.bricomarche.pl/wyszukiwanie?query={search_ean})"
                )

            with col2:
                st.metric(
                    label="PSB Mrówka",
                    value=f"{mrowka_price:.2f} zł" if mrowka_price else "Brak",
                )
                st.markdown(
                    f"[🔗 Mrówka](https://mrowka.com.pl/wyszukiwanie?_Search={search_ean})"
                )

            with col3:
                st.metric(
                    label="Leroy Merlin",
                    value=f"{leroy_price:.2f} zł" if leroy_price else "Brak",
                )
                st.markdown(
                    f"[🔗 Leroy Merlin](https://www.leroymerlin.pl/search/?q={search_ean})"
                )