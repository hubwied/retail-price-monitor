# 📊 Retail Price Intelligence & Market Positioning Pipeline

An end-to-end competitive pricing analytics web application built with **Python** and **Streamlit**. The tool automates real-time price monitoring and market positioning analysis for **Castorama** against key DIY retail competitors in Poland (**Leroy Merlin**, **Bricomarché**, and **PSB Mrówka**).

By combining a multi-threaded data ingestion engine (REST APIs + Web Scraping) with sales volume and margin metrics, the dashboard enables data-driven pricing decisions and margin protection.

---

## 🏗️ Key Engineering & Analytical Features

* **Hybrid Data Ingestion Engine:**
  * **API Aggregation:** Fetches structured JSON pricing data via an external comparison API (`ext.budopromki.pl`) for Castorama, Leroy Merlin, and Bricomarché in a single request per EAN.
  * **Automated HTML Fallback:** Falls back to direct web scraping (`BeautifulSoup4` + `lxml` + Regex pattern matching) on `castorama.pl` whenever API data is unavailable.
  * **Custom Competitor Scraper:** Includes a dedicated HTML scraper for **PSB Mrówka**, verifying exact EAN matches within product URLs and parsing localized price formats, plus a diagnostic-status Ceneo scraper module (`ceneo_scraper.py`).
* **Concurrency & Network Resilience:**
  * **Multi-threading:** Parallelizes I/O-bound HTTP requests using `ThreadPoolExecutor` (`MAX_WORKERS = 6`), cutting batch scan times by ~80%.
  * **Thread-Local Sessions & Retries:** Isolates `requests.Session()` instances per thread using `threading.local()` and configures `urllib3.util.retry.Retry` with exponential backoff for HTTP `429, 500, 502, 503, 504` status codes.
  * **Per-Host Rate Limiting:** Implements a thread-safe custom `_RateLimiter` class (`threading.Lock` + `time.monotonic`) enforcing separate request intervals for API endpoints (`0.05s`) and HTML targets (`0.25s`) to prevent IP bans.
* **Smart Data Filtering, Demo Mode & State Persistence:**
  * **Built-in Demo Mode (25 DIY SKUs):** Includes a synthetic 25-product dataset with real barcodes and simulated sales/margin figures so the full dashboard can be tested immediately without external spreadsheets.
  * **Private Label Exclusion:** Automatically filters out 18 in-house/exclusive Kingfisher brands (e.g., *MacAllister, Erbauer, Magnusson, GoodHome, Diall, Verve, Site*) using compiled regex word-boundary patterns.
  * **Configurable Schema Mapping:** Decouples store IDs and proprietary spreadsheet headers via an optional local override file (`config_local.py`, excluded from version control).
  * **Fault-Tolerant Exclusion Cache:** Persists EANs with no competitor offers into `top100_pominiete.json` so subsequent runs automatically pull the next highest-selling items. Network timeouts/errors (`errors > 0`) are tracked per thread and excluded from permanent blacklisting.
* **Business Intelligence Dashboard (Plotly):**
  * **Executive KPIs:** Computes Castorama Price Index vs. market average (`100 = market parity`), average price gap to the cheapest competitor (`%`), count of market-leading prices, and count of items overpriced by `>10%`.
  * **Price vs. Revenue Matrix:** Interactive scatter plot mapping price gap (`%`) against net sales value (`PLN`), unit volume (bubble size), and realized margin (`%`) to highlight high-priority revenue risks.
  * **Automated Rule-Based Categorization:** Classifies products into 10 DIY departments based on product name keywords and computes category-level and competitor-level price indices.
* **Single EAN Quick-Scanner:**
  * On-demand lookup module at the bottom of the dashboard with a 10-minute session cache (`600s`) and direct deep links to product pages across all 4 retailers.

---

## 🛠️ Tech Stack

* **Language:** Python 3.10+
* **Frontend / UI:** Streamlit
* **Data Manipulation:** Pandas, OpenPyXL
* **Data Visualization:** Plotly Express
* **HTTP & Web Scraping:** Requests, Urllib3, BeautifulSoup4, Lxml, Regex (`re`)
* **Concurrency:** `concurrent.futures` (`ThreadPoolExecutor`), `threading`

---

## 📁 Input Data Schema

Users can either toggle the **built-in 25-item demo dataset** in the sidebar or upload a custom `.xlsx` assortment report with the following default columns (customizable via `config_local.py`):

* `Kod produktu` *(string)* – Product name/identifier (used for private-label filtering and keyword categorization)
* `EAN` *(string/numeric)* – Barcode used as the primary lookup key across APIs and scrapers
* `Sprzedaż [ilość]` *(numeric)* – Net sales volume in units (used to rank top-selling products)
* `Sprzedaż [wartość]` *(numeric, optional)* – Net sales value in PLN (used in the priority scatter matrix)
* `Marża [%]` *(numeric, optional)* – Realized margin percentage
* `Status dostępności` *(string, optional)* – Supplier availability status

---

## 💻 Local Installation & Setup

1. **Clone the repository:**
   ```bash
   git clone [https://github.com/hubwied/retail-price-monitor.git](https://github.com/hubwied/retail-price-monitor.git)
   cd retail-price-monitor