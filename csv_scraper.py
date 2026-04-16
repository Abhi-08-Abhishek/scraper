"""
CSV Price Scraper — 3-Phase Pipeline
======================================
Reads output.csv, fetches price + product details from EVERY link.

Phase 1 — Shopify .json API   : instant, no browser (Shopify stores)
Phase 2 — Batch HTTP          : parallel JSON-LD/meta/CSS (boutiques, faire etc.)
Phase 3 — Chrome (undetected) : real browser for Amazon/Walmart/Belk/Dillards/eBay

Self-contained — no external project dependencies.

Usage:
    cd "D:\\interview\\New folder\\New folder"
    python csv_scraper.py
"""

import os, sys, re, csv, json, time, random, logging, subprocess, atexit
from typing import Optional, List, Dict, Tuple
from urllib.parse import urlparse, urljoin
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import datetime
from dotenv import load_dotenv

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
from bs4 import BeautifulSoup
import urllib3
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import undetected_chromedriver as uc
from undetected_chromedriver.patcher import Patcher
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, WebDriverException

os.chdir(os.path.dirname(os.path.abspath(__file__)))

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("csv_scraper")

# ── Config ────────────────────────────────────────────────────────────────────
load_dotenv()

INPUT_CSV    = "output.csv"
OUTPUT_EXCEL = "output/maggy_london_report.xlsx"
BRAND        = "Maggy London"
MAX_WORKERS  = 6
CHROME_WORKERS = 6
TIMEOUT      = 15
PRICE_MIN    = 5.0
SERPER_API_KEY = os.getenv("SERPER_API_KEY", "")
PRICE_MAX    = 2000.0

SCRAPER_API_KEY = os.getenv("SCRAPER_API_KEY")

# Auto-detect Chrome version
def _detect_chrome() -> int:
    import subprocess
    paths = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expanduser(r"~\AppData\Local\Google\Chrome\Application\chrome.exe"),
    ]
    for p in paths:
        if os.path.exists(p):
            try:
                r = subprocess.run([p, "--version"], capture_output=True, text=True, timeout=5)
                m = re.search(r"(\d+)\.", r.stdout)
                if m: return int(m.group(1))
            except Exception: continue
    try:
        import winreg
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Google\Chrome\BLBeacon")
        v, _ = winreg.QueryValueEx(key, "version")
        return int(v.split(".")[0])
    except Exception:
        return 144

CHROME_VERSION = _detect_chrome()

# Pre-patch Chrome binary to avoid race conditions in parallel runs
try:
    # Kill any stale chromedriver holding the file lock
    try:
        subprocess.run(["taskkill", "/F", "/IM", "chromedriver.exe"], capture_output=True, timeout=5)
        time.sleep(1)
    except Exception:
        pass
    Patcher().patch()
except Exception as e:
    log.warning(f"ChromeDriver patching note: {e} (safe to ignore)")

# Global list to track started drivers for cleanup
_ACTIVE_DRIVERS = []

def _kill_all_chrome():
    """Cleanup all active drivers on exit."""
    global _ACTIVE_DRIVERS
    for d in _ACTIVE_DRIVERS:
        try: d.quit()
        except Exception: pass
    _ACTIVE_DRIVERS = []
    _kill_stale_chromedriver()

atexit.register(_kill_all_chrome)

# ── Domain categories ─────────────────────────────────────────────────────────
SKIP_DOMAINS = {
    "vimeo.com", "pinterest.com", "in.pinterest.com", "tr.pinterest.com",
    "ca.pinterest.com",
    "mercari.com", "rapidinhocomprei.com.br", "volza.com", "exportgenius.in",
    "poshmark.com", "shop.tiktok.com", "shop.app", "facebook.com",
    "whatnot.com", "upcindex.com", "algopix.com", "realry.com",
    "kalilekalil.adv.br", "karkasiniunamumeistrai.lt", "vanagkalns.lv",
    "fustansahra.com", "illustrape.com",
    # New skip domains (Still skipped: Social media, ads, or secondary marketplaces)
    "instagram.com", "stock.adobe.com", "inheritco.com",
    "iniciativafiscal.com", "saukupa.lt",
    "thredup.com", "therealreal.com", "tiktok.com",
}

# ── URL Quality Filter ─────────────────────────────────────────────────────────
# These patterns indicate the URL is a category/search/listing page, NOT a product.
# Scraping these is a waste of time — they NEVER contain a single product's price.
_JUNK_URL_PATTERNS = [
    # Category / browse / catalog pages
    "/catalog/", "/collections/", "/browse/",
    "filterByBrand=", "filterByColor=", "originalFilterState=",
    "filterBy", "Pageindex",
    # Search / faceted navigation
    "/s?rh=", "/search?", "search?k=",
    "?CN=",                       # Kohls faceted nav
    # Brand listing / store pages (not product pages)
    "/stores/",                   # Amazon storefronts
    "/brand/",                    # Poshmark brand pages
    # Macy's category pages (contain Brand,Color filters in URL)
    # But NOT individual product pages (those have /shop/product/ with ?ID=)
    # Non-product content
    "stock.adobe.com",
]

# Macy's URLs: /shop/product/...?ID= are real products.
# /shop/womens/clothing/...?id= are category pages (lowercase id, no 'product' in path)
def _is_junk_url(url: str) -> bool:
    """Return True if the URL is a category/search/listing page that won't have a price."""
    # Quick pattern check
    for pat in _JUNK_URL_PATTERNS:
        if pat in url:
            return True
    
    # Macy's special handling: category pages vs product pages
    if "macys.com" in url:
        # Real product: /shop/product/some-name?ID=12345
        if "/shop/product/" in url:
            return False  # This is a real product page
        # Category: /shop/womens/clothing/... with filters
        if "/shop/" in url and "/product/" not in url:
            return True
    
    # Kohls catalog pages
    if "kohls.com" in url and "/catalog/" in url:
        return True
    
    # eBay category pages (/b/ with /bn_)
    if "ebay.com" in url and "/b/" in url:
        return True
    
    # Nordstrom browse/brand pages (not /s/ product pages)
    if "nordstrom.com" in url and "/browse/" in url:
        return True
    
    # TJMaxx/Marshalls store shop pages
    if ("tjmaxx.tjx.com" in url or "marshalls.com" in url) and "/shop/" in url:
        return True
    
    # Nordstrom Rack /shop/ pages (different from /s/ product pages)
    if "nordstromrack.com" in url and "/shop/" in url:
        return True
    
    # Laura.ca collection pages  
    if "laura.ca" in url and "/collections/" in url:
        return True
        
    # Amazon search results pages
    if "amazon" in url and ("/s?" in url or "/b/" in url):
        return True
    
    return False

# Non-US Amazon domains — these will be converted to amazon.com via ASIN
NON_US_AMAZON = {
    "amazon.sg", "amazon.ae", "amazon.sa", "amazon.co.jp",
    "amazon.co.uk", "amazon.ca", "amazon.com.au", "amazon.com.br",
    "amazon.de", "amazon.fr", "amazon.in", "amazon.ie",
    "amazon.co", "us.amazon.com", "amazon.com.mx", "amazon.com.tr",
}

SHOPIFY_DOMAINS = {
    # Maggy London
    "maggylondon.com", "newyorkersapparel.com", "couturecandy.com",
    "adasa.com", "thedressoutlet.com", "curatedbrands.co",
    "rippes.com", "yacoubians.com", "dannanicole.com",
    "sofiasboutique.us", "immediateapparel.com", "maggylondonshop.us",
    "trendytwistboutique.com", "osteopathymasters.com",
    "visitliberal.com", "favolistyle.com", "rosary.college",
    # Donna Morgan / London Times shared
    "sixthandbroadway.com", "tiendasanthonys.com", "stellarsavers.com",
    "unseenasylum.com", "foxliquidation.com",
    "wholesaledressoutlet.com", "onlypromdresses.com",
    "biggybargains.com", "curtsyapp.com",
    "maggylondon.us",
    # Betsy & Adam
    "betsyandadam.com", "terrycosta.com", "promgirl.com",
    "estellesdressydresses.com", "vonmaur.com", "shopydbn.com",
}

CHROME_DOMAINS = {
    "amazon.com", "us.amazon.com", "ebay.com",
    "business.walmart.com", "walmart.com",
    "belk.com", "dillards.com",
    "overstock.com", "bedbathandbeyond.com",
    "faire.com", "brandsforless.com",
    "kmart.com", "thefamilyflips.com",
    # JS-heavy retailers (Chrome handles these)
    "macys.com", "nordstromrack.com",
    "kohls.com", "target.com", "tjmaxx.tjx.com", "m.tjmaxx.tjx.com",
    "marshalls.com", "jcpenney.com", "anthropologie.com",
    "lillypulitzer.com", "bluefly.com", "hm.com", "www2.hm.com",
    "editorialist.com", "shopmainplacemall.com", "plazalasamericas.com",
    "pinecentre.com", "beyondstyle.us",
}

# Hard bot-blockers — use ScraperAPI residential proxies instead of Chrome
SCRAPERAPI_DOMAINS = {
    "nordstrom.com", "bloomingdales.com", "saksfifthavenue.com",
    "revolve.com", "fwrd.com", "farfetch.com",
    "ssense.com", "emiliawickstead.com", "littleblackdress.co.uk",
}

# ── User agents ───────────────────────────────────────────────────────────────
_UAS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:124.0) "
    "Gecko/20100101 Firefox/124.0",
]


# ─────────────────────────────────────────────────────────────────────────────
# Data model
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class Row:
    sku:          str
    brand:        str
    retailer:     str
    product_name: str  = ""
    url:          str  = ""
    price_usd:    Optional[float] = None
    price_raw:    str  = ""
    image_url:    str  = ""
    phase:        str  = ""
    colors:       str  = ""   # available colors (comma-separated)
    sizes:        str  = ""   # available sizes (comma-separated)
    in_stock:     str  = ""   # "Yes" / "No" / ""

@dataclass
class Summary:
    sku:               str
    brand:             str
    product_name:      str = ""
    total_retailers:   int = 0
    priced_count:      int = 0
    min_price:         Optional[float] = None
    max_price:         Optional[float] = None
    cheapest_retailer: str = ""
    priciest_retailer: str = ""
    best_url:          str = ""
    best_image:        str = ""
    rows:              List[Row] = field(default_factory=list)


# ─────────────────────────────────────────────────────────────────────────────
# Price cleaner (copied from enriched_scraper_lens.py)
# ─────────────────────────────────────────────────────────────────────────────

class PriceCleaner:
    MIN = PRICE_MIN
    MAX = PRICE_MAX
    FX  = {
        "£": 1.27, "€": 1.08, "GBP": 1.27, "EUR": 1.08,
        "CAD": 0.74, "AUD": 0.65, "NZD": 0.60,
        "AED": 0.27, "SAR": 0.27, "SGD": 0.74, "S$": 0.74,
        "INR": 0.012, "MXN": 0.059, "JPY": 0.0066, "BRL": 0.20,
        "₹": 0.012, "¥": 0.0066, "R$": 0.20
    }

    @classmethod
    def clean(cls, v) -> Optional[float]:
        if v is None: return None
        v = float(v)
        if v > cls.MAX * 100:
            v2 = v / 100
            if cls.MIN <= v2 <= cls.MAX: return round(v2, 2)
        if cls.MIN <= v <= cls.MAX: return round(v, 2)
        return None

    @classmethod
    def parse(cls, s) -> Optional[float]:
        if not s: return None
        s = str(s)
        mult = 1.0
        for sym, rate in cls.FX.items():
            if sym in s: mult = rate; break
        cleaned = re.sub(r'[^\d.,]', '', s).strip()
        if not cleaned: return None
        if re.match(r'^\d{1,3}(\.\d{3})+(,\d{2})?$', cleaned):
            cleaned = cleaned.replace('.', '').replace(',', '.')
        else:
            cleaned = cleaned.replace(',', '')
        try:
            return cls.clean(float(cleaned) * mult)
        except ValueError:
            return None


# ─────────────────────────────────────────────────────────────────────────────
# HTTP helpers
# ─────────────────────────────────────────────────────────────────────────────

def _session() -> requests.Session:
    s = requests.Session()
    retry = Retry(total=2, backoff_factor=0.5,
                  status_forcelist=[429, 500, 502, 503, 504],
                  allowed_methods=["GET"])
    adapter = HTTPAdapter(max_retries=retry)
    s.mount("http://", adapter)
    s.mount("https://", adapter)
    return s

def _headers() -> dict:
    return {
        "User-Agent": random.choice(_UAS),
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.9",
        "Accept-Encoding": "gzip, deflate, br",
        "DNT": "1",
        "Connection": "keep-alive",
        "Upgrade-Insecure-Requests": "1",
        "Sec-Fetch-Dest": "document",
        "Sec-Fetch-Mode": "navigate",
        "Sec-Fetch-Site": "none",
        "Sec-Fetch-User": "?1",
    }

def get_domain(url: str) -> str:
    return urlparse(url).netloc.replace("www.", "")

def retailer(url: str) -> str:
    return get_domain(url).split(".")[0].capitalize()

def normalize_amazon_url(url: str) -> str:
    """
    Convert any non-US Amazon URL to amazon.com using the embedded ASIN.
    e.g. amazon.sg/dp/B0B786ZBB6  ->  amazon.com/dp/B0B786ZBB6
    Returns original URL unchanged if no ASIN found or not a foreign Amazon.
    """
    d = get_domain(url)
    if d not in NON_US_AMAZON:
        return url
    m = re.search(r'/dp/([A-Z0-9]{10})', url)
    if m:
        return f"https://www.amazon.com/dp/{m.group(1)}"
    return url   # fallback: keep original if ASIN not found

# Domain-specific extra headers
_DOMAIN_HEADERS = {
    "ubuy.com":        {"Referer": "https://www.google.com/", "Accept-Language": "en-US,en;q=0.9"},
    "desertcart.com":  {"Referer": "https://www.google.com/", "Accept-Language": "en-US,en;q=0.9"},
    "seekfab.com":     {"Referer": "https://www.google.com/"},
    "belk.com":        {"Referer": "https://www.google.com/", "Accept": "text/html,application/xhtml+xml,*/*"},
    "dillards.com":    {"Referer": "https://www.google.com/"},
    "overstock.com":   {"Referer": "https://www.overstock.com/"},
    "faire.com":       {"Referer": "https://www.faire.com/"},
    "brandsforless.com": {"Referer": "https://www.google.com/"},
    "amazon.com":      {"Referer": "https://www.google.com/", "DNT": "1"},
}

def get_html(url: str, extra_headers: dict = None, use_scraper: bool = False) -> Optional[str]:
    domain = get_domain(url)
    
    # Priority domains that often fail without heavy proxies/rendering
    difficult_domains = {"revolve.com", "farfetch.com", "mytheresa.com"}
    if (use_scraper or domain in difficult_domains) and SCRAPER_API_KEY:
        log.debug(f"Using ScraperAPI for difficult domain: {domain}")
        params = {'api_key': SCRAPER_API_KEY, 'url': url, 'country_code': 'us'}
        try:
            r = requests.get('http://api.scraperapi.com', params=params, timeout=30)
            if r.status_code == 200: return r.text
        except Exception: pass

    h = {**_headers(), **_DOMAIN_HEADERS.get(domain, {}), **(extra_headers or {})}
    # Some sites have bad SSL certs — try with verify=True first, then False
    for verify in (True, False):
        try:
            r = _session().get(url, headers=h, timeout=TIMEOUT,
                                allow_redirects=True, stream=True, verify=verify)
            if r.status_code == 403 and verify:
                # Rotate UA and retry once
                h["User-Agent"] = random.choice(_UAS)
                r = _session().get(url, headers=h, timeout=TIMEOUT,
                                   allow_redirects=True, stream=True, verify=verify)
            if r.status_code != 200:
                if not verify: break
                continue
            raw = b""
            for chunk in r.iter_content(8192):
                raw += chunk
                if len(raw) >= 500_000: break # Increased limit for better JS-heavy matching
            enc = r.encoding or r.apparent_encoding or "utf-8"
            return raw.decode(enc, errors="replace")
        except Exception as e:
            if not verify:
                log.debug(f"get_html {url[:60]}: {e}")
            continue
    return None

def _looks_like_image(src: str) -> bool:
    bad = ["logo","icon","sprite","tracking","pixel","avatar","banner",
           ".svg","1x1","blank","placeholder","spacer","loading"]
    return src.startswith("http") and not any(b in src.lower() for b in bad)

def scraper_api_fetch(url: str, sku: str) -> Row:
    """Fetch HTML via ScraperAPI (proxies + rendering) and parse."""
    if not SCRAPER_API_KEY:
        log.warning("ScraperAPI key missing — skipping fetch")
        return Row(sku=sku, brand=BRAND, retailer=retailer(url), url=url, phase="scraper_api_failed")

    log.info(f"  [SCRAPER_API] Fetching {url[:50]}...")
    params = {
        'api_key': SCRAPER_API_KEY,
        'url': url,
        'render': 'true',  # Bypasses complex JS bot protection
        'country_code': 'us'
    }
    try:
        r = requests.get('http://api.scraperapi.com', params=params, timeout=30)
        if r.status_code == 200:
            price, price_raw, image, name = extract_from_html(r.text, url)
            return Row(sku=sku, brand=BRAND, retailer=retailer(url),
                       product_name=name, url=url,
                       price_usd=price, price_raw=price_raw,
                       image_url=image, phase="scraper_api")
        else:
            log.warning(f"  [SCRAPER_API] Failed with status {r.status_code}")
    except Exception as e:
        log.warning(f"  [SCRAPER_API] Error: {e}")

    return Row(sku=sku, brand=BRAND, retailer=retailer(url), url=url, phase="scraper_api_failed")


# ─────────────────────────────────────────────────────────────────────────────
# Universal HTML extractor (JSON-LD → og:meta → itemprop → CSS → JS patterns)
# ─────────────────────────────────────────────────────────────────────────────

# ── Domain-specific BS4 extractors ─────────────────────────────────────────

def _extract_ubuy(soup: BeautifulSoup) -> Tuple[Optional[float], str, str, str]:
    price, price_raw, image, name = None, "", "", ""
    for sel in [".product-price", "[class*='price']", "#product-price",
                ".sale-price", ".final-price", "[data-price]"]:
        tag = soup.select_one(sel)
        if tag:
            raw = tag.get("data-price") or tag.get_text(strip=True)
            p = PriceCleaner.parse(raw)
            if p: price = p; price_raw = str(raw)[:40]; break
    tag = soup.select_one("h1, .product-title, [class*='product-name']")
    if tag: name = tag.get_text(strip=True)[:120]
    tag = soup.select_one("[property='og:image'], img.product-image, .product-image img")
    if tag: image = tag.get("content") or tag.get("src","")
    return price, price_raw, image, name

def _extract_belk(soup: BeautifulSoup) -> Tuple[Optional[float], str, str, str]:
    price, price_raw, image, name = None, "", "", ""
    for sel in [".sale-price", ".product-price", "[class*='sale']",
                "[class*='price']", ".priceInfo", "#price"]:
        tag = soup.select_one(sel)
        if tag:
            raw = tag.get_text(strip=True)
            p = PriceCleaner.parse(raw)
            if p: price = p; price_raw = raw[:40]; break
    tag = soup.select_one("h1.product-name, h1, .pdp-name")
    if tag: name = tag.get_text(strip=True)[:120]
    tag = soup.select_one("[property='og:image']")
    if tag: image = tag.get("content","")
    return price, price_raw, image, name

def _extract_dillards(soup: BeautifulSoup) -> Tuple[Optional[float], str, str, str]:
    price, price_raw, image, name = None, "", "", ""
    for sel in [".ProductSku-finalPrice", ".sale-price", "[class*='finalPrice']",
                "[class*='sale']", "[class*='price']"]:
        tag = soup.select_one(sel)
        if tag:
            raw = tag.get_text(strip=True)
            p = PriceCleaner.parse(raw)
            if p: price = p; price_raw = raw[:40]; break
    tag = soup.select_one("h1, .ProductSku-name, [class*='product-name']")
    if tag: name = tag.get_text(strip=True)[:120]
    tag = soup.select_one("[property='og:image']")
    if tag: image = tag.get("content","")
    return price, price_raw, image, name

def _extract_desertcart(soup: BeautifulSoup) -> Tuple[Optional[float], str, str, str]:
    price, price_raw, image, name = None, "", "", ""
    # desertcart uses data attributes and specific classes
    for sel in ["[data-price]", ".product-page-price", ".now-price",
                "[class*='price']", "#product-detail-price"]:
        tag = soup.select_one(sel)
        if tag:
            raw = tag.get("data-price") or tag.get_text(strip=True)
            p = PriceCleaner.parse(raw)
            if p: price = p; price_raw = str(raw)[:40]; break
    tag = soup.select_one("h1, .product-title")
    if tag: name = tag.get_text(strip=True)[:120]
    tag = soup.select_one("[property='og:image'], .product-image img")
    if tag: image = tag.get("content") or tag.get("src","")
    return price, price_raw, image, name

def _extract_overstock(soup: BeautifulSoup) -> Tuple[Optional[float], str, str, str]:
    price, price_raw, image, name = None, "", "", ""
    for sel in [".monetary-price", ".product-main-price", "[class*='price']",
                "[itemprop='price']", ".sale-price"]:
        tag = soup.select_one(sel)
        if tag:
            raw = tag.get("content") or tag.get_text(strip=True)
            p = PriceCleaner.parse(raw)
            if p: price = p; price_raw = str(raw)[:40]; break
    tag = soup.select_one("h1, [itemprop='name'], .product-title")
    if tag: name = tag.get_text(strip=True)[:120]
    tag = soup.select_one("[property='og:image']")
    if tag: image = tag.get("content","")
    return price, price_raw, image, name

def _extract_macys(soup: BeautifulSoup) -> Tuple[Optional[float], str, str, str]:
    price, price_raw, image, name = None, "", "", ""
    # Macy's: price in JSON-LD or specific selectors
    for sel in ["[data-auto='sale-price']", "[data-auto='regular-price']",
                ".price-container .price", "[class*='pricing']",
                "[class*='Price']", "#priceId", ".price-range"]:
        tag = soup.select_one(sel)
        if tag:
            raw = tag.get("content") or tag.get_text(strip=True)
            p = PriceCleaner.parse(raw)
            if p: price = p; price_raw = raw[:40]; break
    tag = soup.select_one("h1, [class*='product-title'], [class*='productName']")
    if tag: name = tag.get_text(strip=True)[:120]
    tag = soup.select_one("[property='og:image']")
    if tag: image = tag.get("content","")
    # Colors
    colors = [t.get("aria-label","") for t in soup.select("[aria-label][class*='color']")]
    # Sizes
    sizes = [t.get_text(strip=True) for t in soup.select("[data-auto='size-panel'] button, [class*='size'] button")]
    return price, price_raw, image, name

def _extract_kohls(soup: BeautifulSoup) -> Tuple[Optional[float], str, str, str]:
    price, price_raw, image, name = None, "", "", ""
    for sel in ["[data-testid='regular-price']", "[data-testid='sale-price']",
                ".product-price", "[class*='Price']", "[class*='price']",
                "#priceDiv", ".finalPrice"]:
        tag = soup.select_one(sel)
        if tag:
            raw = tag.get("content") or tag.get_text(strip=True)
            p = PriceCleaner.parse(raw)
            if p: price = p; price_raw = raw[:40]; break
    tag = soup.select_one("h1, [class*='product-title']")
    if tag: name = tag.get_text(strip=True)[:120]
    tag = soup.select_one("[property='og:image']")
    if tag: image = tag.get("content","")
    return price, price_raw, image, name

def _extract_target(soup: BeautifulSoup) -> Tuple[Optional[float], str, str, str]:
    price, price_raw, image, name = None, "", "", ""
    for sel in ["[data-test='product-price']", "[class*='Price__StyledCurrentPrice']",
                "[class*='price']", "[data-test='strikethru-price']"]:
        tag = soup.select_one(sel)
        if tag:
            raw = tag.get("content") or tag.get_text(strip=True)
            p = PriceCleaner.parse(raw)
            if p: price = p; price_raw = raw[:40]; break
    tag = soup.select_one("h1, [data-test='product-title']")
    if tag: name = tag.get_text(strip=True)[:120]
    tag = soup.select_one("[property='og:image']")
    if tag: image = tag.get("content","")
    return price, price_raw, image, name

def _extract_nordstromrack(soup: BeautifulSoup) -> Tuple[Optional[float], str, str, str]:
    price, price_raw, image, name = None, "", "", ""
    for sel in ["[class*='sale-price']", "[class*='Price']", "[data-id='price']",
                "[class*='price']", "[itemprop='price']"]:
        tag = soup.select_one(sel)
        if tag:
            raw = tag.get("content") or tag.get_text(strip=True)
            p = PriceCleaner.parse(raw)
            if p: price = p; price_raw = raw[:40]; break
    tag = soup.select_one("h1, [class*='product-title'], [itemprop='name']")
    if tag: name = tag.get_text(strip=True)[:120]
    tag = soup.select_one("[property='og:image']")
    if tag: image = tag.get("content","")
    return price, price_raw, image, name

def _extract_walmart(soup: BeautifulSoup) -> Tuple[Optional[float], str, str, str]:
    price, price_raw, image, name = None, "", "", ""
    for sel in ["[itemprop='price']", "[class*='price-characteristic']",
                "[data-automation='buybox-price']", "[class*='Price']"]:
        tag = soup.select_one(sel)
        if tag:
            raw = tag.get("content") or tag.get("value") or tag.get_text(strip=True)
            p = PriceCleaner.parse(raw)
            if p: price = p; price_raw = raw[:40]; break
    tag = soup.select_one("h1, [itemprop='name'], [class*='product-title']")
    if tag: name = tag.get_text(strip=True)[:120]
    tag = soup.select_one("[property='og:image']")
    if tag: image = tag.get("content","")
    return price, price_raw, image, name

def _extract_amazon(soup: BeautifulSoup) -> Tuple[Optional[float], str, str, str]:
    price, price_raw, image, name = None, "", "", ""
    for sel in ["span.a-price span.a-offscreen", "#priceblock_ourprice",
                "#priceblock_dealprice", "#price_inside_buybox",
                "#corePrice_desktop .a-price span.a-offscreen",
                ".apexPriceToPay span.a-offscreen"]:
        tag = soup.select_one(sel)
        if tag:
            raw = tag.get("content") or tag.get_text(strip=True)
            p = PriceCleaner.parse(raw)
            if p: price = p; price_raw = raw[:40]; break
    tag = soup.select_one("#productTitle, h1")
    if tag: name = tag.get_text(strip=True)[:120]
    # Amazon image
    for sel in ["#landingImage", "#imgBlkFront", ".a-dynamic-image"]:
        tag = soup.select_one(sel)
        if tag:
            img = tag.get("src","") or tag.get("data-old-hires","")
            if img and img.startswith("http"):
                return price, price_raw, img, name
    return price, price_raw, "", name


_DOMAIN_EXTRACTORS = {
    "ubuy.com":         _extract_ubuy,
    "desertcart.com":   _extract_desertcart,
    "belk.com":         _extract_belk,
    "dillards.com":     _extract_dillards,
    "overstock.com":    _extract_overstock,
    "macys.com":        _extract_macys,
    "kohls.com":        _extract_kohls,
    "target.com":       _extract_target,
    "nordstromrack.com":_extract_nordstromrack,
    "walmart.com":      _extract_walmart,
    "business.walmart.com": _extract_walmart,
    "amazon.com":       _extract_amazon,
    "us.amazon.com":    _extract_amazon,
}


def _validate_sku_match(sku: str, brand: str, name: str, url: str) -> bool:
    """
    Returns True if the scraped product seems to match the SKU/brand.
    Rejects clearly wrong products (different brand, no SKU digits in name/url).
    """
    if not name and not url:
        return True  # can't validate, allow through
    
    sku_digits = re.sub(r"[^0-9]", "", sku)
    name_lower = name.lower()
    url_lower  = url.lower()
    brand_lower = brand.lower().split()[0]  # e.g. "maggy" from "Maggy London"
    
    # If brand name not in title/url at all, likely wrong product
    # (but only reject if name is long enough to be meaningful)
    if len(name) > 20 and brand_lower not in name_lower and brand_lower not in url_lower:
        return False
    
    return True


def extract_from_html(html: str, url: str = "", sku: str = "", brand: str = "") -> Tuple[Optional[float], str, str, str]:
    """Returns (price, price_raw, image_url, product_name)."""
    price, price_raw, image, name = None, "", "", ""
    # Try lxml first for speed, fall back to html.parser
    try:
        soup = BeautifulSoup(html, "lxml")
    except Exception:
        soup = BeautifulSoup(html, "html.parser")

    # Domain-specific extractor first
    domain = get_domain(url) if url else ""
    if domain in _DOMAIN_EXTRACTORS:
        price, price_raw, image, name = _DOMAIN_EXTRACTORS[domain](soup)
        # Validate SKU match — reject wrong products
        if price and sku and brand:
            if not _validate_sku_match(sku, brand, name, url):
                log.debug(f"[SKU-REJECT] {sku} price ${price} rejected — wrong product: {name[:50]}")
                price, price_raw = None, ""

    # 1. JSON-LD
    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            data  = json.loads(tag.string or "{}")
            nodes = data if isinstance(data, list) else [data]
            for node in nodes:
                if not isinstance(node, dict): continue
                for sub in node.get("@graph", [node]):
                    if not isinstance(sub, dict): continue
                    if not name: name = sub.get("name", "")
                    img = sub.get("image", "")
                    if isinstance(img, list): img = img[0] if img else ""
                    if isinstance(img, dict): img = img.get("url", "")
                    if img and str(img).startswith("http") and not image:
                        if _looks_like_image(str(img)): image = str(img)
                    offers = sub.get("offers", {})
                    if isinstance(offers, list): offers = offers[0] if offers else {}
                    if isinstance(offers, dict):
                        raw = offers.get("price") or offers.get("lowPrice")
                        p   = PriceCleaner.parse(str(raw)) if raw else None
                        if p: price = p; price_raw = str(raw)
        except Exception: continue
        if price and image: break

    # 2. og:price meta
    if not price:
        for prop in ("product:price:amount", "og:price:amount", "twitter:data1"):
            tag = (soup.find("meta", property=prop)
                   or soup.find("meta", attrs={"name": prop}))
            if tag and tag.get("content"):
                p = PriceCleaner.parse(tag["content"])
                if p: price = p; price_raw = tag["content"]; break

    # 3. itemprop=price
    if not price:
        tag = soup.find(attrs={"itemprop": "price"})
        if tag:
            raw = tag.get("content") or tag.get_text(strip=True)
            p = PriceCleaner.parse(raw)
            if p: price = p; price_raw = str(raw)

    # 4. og:image / og:title
    if not image:
        tag = soup.find("meta", property="og:image")
        if tag and tag.get("content","").startswith("http"): image = tag["content"]
    if not name:
        tag = soup.find("meta", property="og:title")
        if tag: name = tag.get("content","")
        if not name and soup.title: name = soup.title.get_text(strip=True)

    # 5. CSS price selectors
    if not price:
        for sel in [
            "[itemprop='price']","[class*='price'][class*='current']",
            "[class*='price'][class*='sale']","[class*='product'][class*='price']",
            ".price--highlight",".ProductPrice",".product__price",".product-price",
            "[id*='price']",".sale-price",".our-price",
            "#priceblock_ourprice","#priceblock_dealprice","#price_inside_buybox",
            "span.a-price span.a-offscreen",".x-price-primary span[itemprop='price']",
            "[data-automation-id='buybox-price']",
        ]:
            tag = soup.select_one(sel)
            if tag:
                raw = tag.get("content") or tag.get_text(strip=True)
                p = PriceCleaner.parse(raw)
                if p: price = p; price_raw = str(raw)[:40]; break

    # 6. JS patterns in script blocks
    if not price:
        scripts = " ".join(
            s.string for s in soup.find_all("script")
            if s.string and "price" in s.string.lower()
        )[:150_000]
        for pat in [
            r'"priceAmount"\s*:\s*([\d.]+)',
            r'"price"\s*:\s*"?([\d.]+)"?',
            r'"current_price"\s*:\s*"?([\d.]+)"?',
            r'"salePrice"\s*:\s*"?([\d.]+)"?',
            r'"buyingPrice"\s*:\s*([\d.]+)',
            r'\$\s*(\d{1,5}(?:\.\d{2})?)',
        ]:
            m = re.search(pat, scripts, re.IGNORECASE)
            if m:
                p = PriceCleaner.parse(m.group(1))
                if p: price = p; price_raw = m.group(0)[:40]; break

    # 7. CDN image fallback
    if not image:
        for pat in [
            r'(https://cdn\.shopify[^\s"\']+\.(?:jpg|jpeg|png|webp)[^\s"\']*)',
            r'(https://[^\s"\']+/product[^\s"\']+\.(?:jpg|jpeg|png|webp)[^\s"\']*)',
            r'(https://m\.media-amazon[^\s"\']+\.(?:jpg|jpeg|png|webp)[^\s"\']*)',
        ]:
            m = re.search(pat, html, re.IGNORECASE)
            if m and _looks_like_image(m.group(1)):
                image = m.group(1); break

    # 8. All-text price scan as last resort (finds any dollar amounts in visible text)
    if not price:
        all_text = soup.get_text(" ", strip=True)
        for m in re.finditer(r'\$\s*(\d{1,4}(?:\.\d{2})?)', all_text):
            p = PriceCleaner.parse(m.group(1))
            if p: price = p; price_raw = m.group(0); break

    return price, price_raw, image, name[:120] if name else ""


# ─────────────────────────────────────────────────────────────────────────────
# Phase 1 — Shopify .json API
# ─────────────────────────────────────────────────────────────────────────────

def shopify_fetch(url: str, sku: str) -> Row:
    json_url = url.split("?")[0].rstrip("/")
    if "/products/" not in json_url:
        # Not a product page — try HTTP instead
        return http_fetch(url, sku, phase="shopify")
    if not json_url.endswith(".json"):
        json_url += ".json"
    try:
        r = requests.get(json_url,
                         headers={"User-Agent": random.choice(_UAS),
                                  "Accept": "application/json"},
                         timeout=TIMEOUT)
        if r.status_code != 200:
            return http_fetch(url, sku, phase="shopify")

        product  = r.json().get("product", {})
        variants = product.get("variants", [])
        prices   = [PriceCleaner.parse(str(v.get("price",""))) for v in variants]
        prices   = [p for p in prices if p]
        price    = min(prices) if prices else None
        name     = product.get("title", "")
        imgs     = product.get("images", [])
        image    = ""
        if imgs:
            src = imgs[0].get("src","") if isinstance(imgs[0], dict) else str(imgs[0])
            image = ("https:" + src) if src.startswith("//") else src

        return Row(sku=sku, brand=BRAND, retailer=retailer(url),
                   product_name=name, url=url,
                   price_usd=price, price_raw=f"${price}" if price else "",
                   image_url=image, phase="shopify")
    except Exception as e:
        log.debug(f"[Shopify] {url[:60]}: {e}")
        return http_fetch(url, sku, phase="shopify")


# ─────────────────────────────────────────────────────────────────────────────
# Phase 2 — Batch HTTP
# ─────────────────────────────────────────────────────────────────────────────

def http_fetch(url: str, sku: str, phase: str = "http") -> Row:
    html = get_html(url)
    if not html:
        return Row(sku=sku, brand=BRAND, retailer=retailer(url), url=url, phase=phase)
    price, price_raw, image, name = extract_from_html(html, url, sku, BRAND)
    return Row(sku=sku, brand=BRAND, retailer=retailer(url),
               product_name=name, url=url,
               price_usd=price, price_raw=price_raw,
               image_url=image, phase=phase)


def run_batch(tasks: List[Tuple[str, str]], phase: str) -> List[Row]:
    results = []
    total   = len(tasks)
    done    = 0
    fetch_fn = shopify_fetch if phase == "shopify" else http_fetch

    def _t(url, sku):
        time.sleep(random.uniform(0.2, 0.5))
        return fetch_fn(url, sku)

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(_t, url, sku): (url, sku) for url, sku in tasks}
        for fut in as_completed(futures):
            url, sku = futures[fut]
            done += 1
            try:
                r = fut.result()
                results.append(r)
                p = f"${r.price_usd:.2f}" if r.price_usd else "—"
                log.info(f"  [{phase.upper()} {done:>3}/{total}] {r.retailer:<24} {p:<10} {r.product_name[:35]}")
            except Exception as e:
                log.warning(f"  [{phase.upper()}] {url[:50]}: {e}")

    priced = sum(1 for r in results if r.price_usd)
    log.info(f"  Phase {phase} done — {priced}/{len(results)} priced")
    return results


# ─────────────────────────────────────────────────────────────────────────────
# Phase 3 — undetected_chromedriver (bypasses Amazon/Walmart/Belk/Dillards)
# ─────────────────────────────────────────────────────────────────────────────

def _kill_stale_chromedriver():
    """Kill any leftover chromedriver.exe processes that block profile lock."""
    try:
        subprocess.run(
            ["taskkill", "/F", "/IM", "chromedriver.exe"],
            capture_output=True, timeout=5
        )
        time.sleep(1)
    except Exception:
        pass


def _start_chrome(worker_id: str = "main") -> uc.Chrome:
    """Start a Chrome instance with a unique profile and auto-assigned port."""
    global _ACTIVE_DRIVERS
    
    # Ensure worker-specific profile directory
    profile_dir = os.path.abspath(f"ALL_DATA/chrome_profiles/worker_{worker_id}")
    os.makedirs(profile_dir, exist_ok=True)

    common_args = [
        "--window-size=1280,1024",
        "--disable-blink-features=AutomationControlled",
        "--disable-gpu",
        "--no-sandbox",
        "--lang=en-US,en",
        "--disable-dev-shm-usage",
        "--disable-extensions",
        "--disable-infobars",
    ]

    # Attempt 1: Persistent profile
    # Attempt 2: Temp profile
    for attempt, use_profile in enumerate([(True, profile_dir), (False, None)], 1):
        use_p, p_dir = use_profile
        try:
            opts = uc.ChromeOptions()
            for arg in common_args:
                opts.add_argument(arg)
            if use_p and p_dir:
                opts.add_argument(f"--user-data-dir={p_dir}")

            # Crucial for parallel runs: user_multi_procs=True skips re-patching the binary
            driver = uc.Chrome(
                options=opts,
                version_main=CHROME_VERSION,
                use_subprocess=True,
                user_multi_procs=True, 
            )
            driver.set_page_load_timeout(35)
            
            # Anti-detection overrides
            try:
                driver.execute_cdp_cmd("Network.setUserAgentOverride", {
                    "userAgent": (
                        f"Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                        f"AppleWebKit/537.36 (KHTML, like Gecko) "
                        f"Chrome/{CHROME_VERSION}.0.0.0 Safari/537.36"
                    )
                })
                driver.execute_script(
                    "Object.defineProperty(navigator,'webdriver',{get:()=>undefined})")
            except Exception:
                pass

            _ACTIVE_DRIVERS.append(driver)
            log.debug(f"  [Chrome-{worker_id}] Started (attempt {attempt})")
            return driver
        except Exception as e:
            log.warning(f"  [Chrome-{worker_id}] Attempt {attempt} failed: {e}")
            _kill_stale_chromedriver()
            time.sleep(3)

    raise RuntimeError(f"Chrome-{worker_id} could not start after 2 attempts")


def _chrome_page_extract(driver) -> Tuple[Optional[float], str, str, str]:
    """Extract price/image/name from a loaded Chrome page."""
    try:
        html = driver.page_source
    except Exception:
        return None, "", "", ""

    # Use the same universal extractor
    price, price_raw, image, name = extract_from_html(html)

    # Extra Selenium-level extraction for JS-rendered prices
    if not price:
        sels = [
            "span.a-price span.a-offscreen",      # Amazon
            "#priceblock_ourprice",
            "#priceblock_dealprice",
            "#price_inside_buybox",
            "[itemprop='price']",
            "[data-automation-id='buybox-price']", # Walmart
            ".price-characteristic",
            ".x-price-primary span[itemprop='price']",  # eBay
            "#prcIsum",
            ".product-price .sale-price",          # Belk
            ".ProductSku-finalPrice",              # Dillards
        ]
        for sel in sels:
            try:
                els = driver.find_elements(By.CSS_SELECTOR, sel)
                for el in els:
                    raw = el.get_attribute("content") or el.text or ""
                    p   = PriceCleaner.parse(raw)
                    if p: price = p; price_raw = str(raw)[:40]; break
                if price: break
            except Exception: continue

    # Product name fallback
    if not name:
        for sel in ["#productTitle", "h1[itemprop='name']",
                    "[data-automation-id='product-title']",
                    ".pdp-header-title", "h1"]:
            try:
                el = driver.find_element(By.CSS_SELECTOR, sel)
                t  = el.text.strip()
                if t and len(t) > 3: name = t[:120]; break
            except Exception: continue
        if not name:
            try: name = driver.title
            except Exception: pass

    # Image fallback
    if not image:
        for sel in ["#landingImage", "#imgBlkFront",
                    ".a-dynamic-image", "[data-component-type='s-product-image'] img"]:
            try:
                el = driver.find_element(By.CSS_SELECTOR, sel)
                src = el.get_attribute("src") or el.get_attribute("data-old-hires") or ""
                if src.startswith("http"): image = src; break
            except Exception: continue

    return price, price_raw, image, name


def _extract_colors_sizes_stock(driver) -> Tuple[str, str, str]:
    """Extract available colors, sizes and stock status from a loaded Chrome page."""
    colors, sizes, in_stock = "", "", ""
    try:
        html = driver.page_source
        soup = BeautifulSoup(html, "lxml")

        # Colors — common patterns across Amazon/Macy's/Kohl's/Target
        color_els = soup.select(
            "[class*='color'] img[alt], [class*='color'] [aria-label], "
            "[data-color], [class*='swatch'] [alt], "
            "li[aria-label][class*='color']"
        )
        color_list = []
        for el in color_els[:10]:
            c = el.get("alt","") or el.get("aria-label","") or el.get("data-color","")
            if c and len(c) < 30 and c not in color_list:
                color_list.append(c.strip())
        colors = ", ".join(color_list[:8])

        # Sizes — common patterns
        size_els = soup.select(
            "[class*='size'] button:not([disabled]), "
            "[data-auto='size-panel'] button, "
            "[class*='SizeChooser'] button, "
            "select[id*='size'] option, "
            "[aria-label*='size']"
        )
        size_list = []
        for el in size_els[:20]:
            s = el.get_text(strip=True) or el.get("value","") or el.get("aria-label","")
            if s and len(s) < 15 and s.upper() not in ("SELECT SIZE","SIZE","") and s not in size_list:
                size_list.append(s)
        sizes = ", ".join(size_list[:12])

        # Stock status
        page_text = soup.get_text(" ", strip=True).lower()
        if any(x in page_text for x in ["out of stock","sold out","unavailable","currently unavailable"]):
            in_stock = "No"
        elif any(x in page_text for x in ["add to cart","add to bag","in stock","buy now"]):
            in_stock = "Yes"

    except Exception:
        pass
    return colors, sizes, in_stock


def run_chrome_phase(tasks: List[Tuple[str, str]]) -> List[Row]:
    """Phase 3: Parallel undetected_chromedriver (6 workers)."""
    results: List[Row] = []
    total = len(tasks)
    if total == 0:
        return results

    log.info(f"  [Chrome] Starting {CHROME_WORKERS} parallel workers for {total} tasks...")

    # Fix 3: Shared queue so fast workers pick up slack from slow ones
    import queue as _queue
    task_queue = _queue.Queue()
    for t in tasks:
        task_queue.put(t)

    # Fix 5: Per-retailer CSS selectors to wait for price element
    _PRICE_WAIT_SELECTORS = {
        "amazon.com":        "span.a-price span.a-offscreen",
        "walmart.com":       "[itemprop='price']",
        "business.walmart.com": "[itemprop='price']",
        "macys.com":         "[class*='price']",
        "nordstromrack.com": "[class*='price']",
        "nordstrom.com":     "[class*='price']",
        "kohls.com":         "[class*='price']",
        "belk.com":          ".sale-price,.product-price",
        "dillards.com":      ".ProductSku-finalPrice",
        "target.com":        "[data-test='product-price']",
        "ebay.com":          ".x-price-primary",
        "overstock.com":     ".monetary-price",
        "tjmaxx.tjx.com":    "[class*='price']",
    }

    done_count = [0]  # mutable for thread access
    lock = __import__("threading").Lock()

    def _worker(worker_id: int):
        thread_results = []
        driver = None
        w_name = f"{worker_id+1:02}"
        try:
            driver = _start_chrome(w_name)
        except Exception as e:
            log.error(f"  [Chrome-{w_name}] Startup failed: {e}")
            # Fallback: drain remaining tasks via HTTP
            while True:
                try:
                    url, sku = task_queue.get_nowait()
                    thread_results.append(http_fetch(url, sku, phase="chrome_fallback"))
                    task_queue.task_done()
                except Exception:
                    break
            return thread_results

        while True:
            try:
                url, sku = task_queue.get_nowait()
            except Exception:
                break  # queue empty

            price, price_raw, image, name = None, "", "", ""
            d = get_domain(url)

            try:
                # Fix 4: Set page load timeout, catch it gracefully
                driver.set_page_load_timeout(30)
                try:
                    driver.get(url)
                except TimeoutException:
                    # Page too slow — stop loading and extract what loaded
                    try: driver.execute_script("window.stop()")
                    except Exception: pass
                    log.debug(f"  [Chrome-{w_name}] Page load timeout, extracting partial: {url[:50]}")

                # Fix 2: Wait for document ready first
                try:
                    WebDriverWait(driver, 8).until(
                        lambda d: d.execute_script("return document.readyState") == "complete"
                    )
                except Exception:
                    pass  # proceed anyway

                # Fix 2: Wait for price selector OR timeout (whichever first)
                price_sel = _PRICE_WAIT_SELECTORS.get(d, "[class*='price']")
                try:
                    WebDriverWait(driver, 6).until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, price_sel))
                    )
                except Exception:
                    # Price element not found in time — small extra wait for JS
                    time.sleep(1.5)

                price, price_raw, image, name = _chrome_page_extract(driver)

                # Fix 4: If still no price, do one more short wait and retry extraction
                if not price:
                    time.sleep(2.0)
                    price, price_raw, image, name = _chrome_page_extract(driver)

            except WebDriverException as e:
                log.warning(f"  [Chrome-{w_name}] Driver error on {url[:40]}: {e}")
                # Try to recover driver
                try:
                    driver.get("about:blank")
                    time.sleep(1)
                except Exception:
                    # Driver dead — restart it
                    try: driver.quit()
                    except Exception: pass
                    try:
                        driver = _start_chrome(w_name + "r")
                        log.info(f"  [Chrome-{w_name}] Restarted driver")
                    except Exception:
                        task_queue.task_done()
                        break
            except Exception as e:
                log.debug(f"  [Chrome-{w_name}] {url[:40]}: {e}")

            with lock:
                done_count[0] += 1
                p_str = f"${price:.2f}" if price else "—"
                log.info(f"  [CHROME-{w_name} {done_count[0]:>3}/{total}] {retailer(url):<22} {p_str:<10} {name[:30]}")

            # Extract colors/sizes/stock if we have a driver
            colors, sizes, in_stock = "", "", ""
            try:
                if driver and price:  # only extract extras when price found
                    colors, sizes, in_stock = _extract_colors_sizes_stock(driver)
            except Exception:
                pass

            thread_results.append(Row(
                sku=sku, brand=BRAND, retailer=retailer(url),
                product_name=name, url=url,
                price_usd=price, price_raw=price_raw,
                image_url=image, phase="chrome",
                colors=colors, sizes=sizes, in_stock=in_stock,
            ))
            task_queue.task_done()

            # Fix 6: Longer anti-bot jitter between requests
            time.sleep(random.uniform(2.0, 4.0))

        if driver:
            try: driver.quit()
            except Exception: pass
        return thread_results

    # Fix 3: Launch workers — they all pull from shared queue
    actual_workers = min(CHROME_WORKERS, total)
    with ThreadPoolExecutor(max_workers=actual_workers) as pool:
        futures = [pool.submit(_worker, i) for i in range(actual_workers)]
        for fut in as_completed(futures):
            try:
                results.extend(fut.result())
            except Exception as e:
                log.error(f"  [Chrome] Worker thread failed: {e}")

    priced = sum(1 for r in results if r.price_usd)
    log.info(f"  [Chrome] Done — {priced}/{len(results)} priced across {actual_workers} workers")
    return results



# ─────────────────────────────────────────────────────────────────────────────
# Phase 3b — ScraperAPI (residential proxies for hard-blocked domains)
# ─────────────────────────────────────────────────────────────────────────────

def run_scraperapi_phase(tasks: List[Tuple[str, str]]) -> List[Row]:
    """Phase 3b: Parallel ScraperAPI fetch for hard bot-blocked domains."""
    results: List[Row] = []
    if not tasks:
        return results
    if not SCRAPER_API_KEY:
        log.warning("  [SCRAPERAPI] No key — falling back to HTTP")
        return run_batch(tasks, "http_fallback")

    total = len(tasks)
    done  = [0]
    import threading
    lock  = threading.Lock()

    def _fetch(url: str, sku: str) -> Row:
        domain = get_domain(url)

        # HEAD pre-check — skip dead URLs before burning API credits
        try:
            head = requests.head(url, headers=_headers(), timeout=8,
                                 allow_redirects=True, verify=False)
            if head.status_code in (404, 410, 403, 451):
                log.debug(f"  [SCRAPERAPI] Pre-check {head.status_code} — skip: {url[:50]}")
                return Row(sku=sku, brand=BRAND, retailer=retailer(url), url=url, phase="scraperapi_dead")
        except Exception:
            pass

        needs_render = domain in {
            "nordstrom.com", "bloomingdales.com", "saksfifthavenue.com",
            "revolve.com", "fwrd.com",
        }
        params = {
            "api_key":      SCRAPER_API_KEY,
            "url":          url,
            "render":       "true" if needs_render else "false",
            "country_code": "us",
            "premium":      "true",
        }
        try:
            r = requests.get("http://api.scraperapi.com", params=params, timeout=60)
            if r.status_code == 200:
                price, price_raw, image, name = extract_from_html(r.text, url, sku, BRAND)
                if price and not _validate_sku_match(sku, BRAND, name, url):
                    log.debug(f"  [SCRAPERAPI] SKU mismatch rejected: {name[:40]}")
                    price, price_raw = None, ""
                return Row(sku=sku, brand=BRAND, retailer=retailer(url),
                           product_name=name, url=url,
                           price_usd=price, price_raw=price_raw,
                           image_url=image, phase="scraperapi")
        except Exception as e:
            log.debug(f"  [SCRAPERAPI] {url[:50]}: {e}")
        return Row(sku=sku, brand=BRAND, retailer=retailer(url), url=url, phase="scraperapi")

    with ThreadPoolExecutor(max_workers=20) as pool:
        futures = {pool.submit(_fetch, url, sku): (url, sku) for url, sku in tasks}
        for fut in as_completed(futures):
            url, sku = futures[fut]
            with lock:
                done[0] += 1
            try:
                row = fut.result()
                results.append(row)
                p = f"${row.price_usd:.2f}" if row.price_usd else "—"
                log.info(f"  [SCRAPERAPI {done[0]:>3}/{total}] {row.retailer:<24} {p:<10} {row.product_name[:35]}")
            except Exception as e:
                log.warning(f"  [SCRAPERAPI] {url[:50]}: {e}")

    priced = sum(1 for r in results if r.price_usd)
    log.info(f"  [SCRAPERAPI] Done — {priced}/{len(results)} priced")
    return results


# ─────────────────────────────────────────────────────────────────────────────
# Phase 5 — Serper Google Shopping (fast fallback for unpriced SKUs)
# ─────────────────────────────────────────────────────────────────────────────

def _serper_shopping(sku: str, brand: str) -> Optional[dict]:
    """
    Query Serper Google Shopping for a SKU.
    Returns best result dict with keys: price, retailer, url, image, name
    or None if nothing found.
    """
    if not SERPER_API_KEY:
        return None
    # More specific query improves accuracy
    query = f'"{brand}" "{sku}" dress price'
    try:
        resp = requests.post(
            "https://google.serper.dev/shopping",
            headers={"X-API-KEY": SERPER_API_KEY, "Content-Type": "application/json"},
            json={"q": query, "num": 10, "gl": "us", "hl": "en"},
            timeout=10,
        )
        if resp.status_code != 200:
            return None
        items = resp.json().get("shopping", [])
        if not items:
            return None

        best = None
        for item in items:
            raw_price = item.get("price", "")
            # Price may come as "$39.00" or "39.00" or number
            p = PriceCleaner.parse(str(raw_price)) if raw_price else None
            if not p:
                continue
            # Prefer results whose title/source contains the SKU number
            sku_digits = re.sub(r"[^0-9]", "", sku)
            title      = item.get("title", "")
            source     = item.get("source", "")
            if sku_digits and sku_digits not in title and sku_digits not in source:
                if best is None:
                    # Keep as fallback but keep looking for SKU match
                    best = {"price": p, "price_raw": str(raw_price),
                            "retailer": source, "url": item.get("link",""),
                            "image": item.get("imageUrl",""), "name": title}
                continue
            # SKU matched — this is a strong hit
            return {"price": p, "price_raw": str(raw_price),
                    "retailer": source, "url": item.get("link",""),
                    "image": item.get("imageUrl",""), "name": title}
        return best
    except Exception as e:
        log.debug(f"[Serper] {sku}: {e}")
        return None


def run_serper_phase(results: List[Row], ordered_skus: List[str]) -> int:
    """
    Phase 5: For every SKU that has ZERO priced rows,
    query Serper Shopping and inject a new Row with the result.
    Returns count of newly priced SKUs.
    """
    if not SERPER_API_KEY:
        log.warning("  [SERPER] No API key set — skipping")
        return 0

    from collections import defaultdict
    sku_rows: Dict[str, List[Row]] = defaultdict(list)
    for r in results:
        sku_rows[r.sku].append(r)

    unpriced_skus = [s for s in ordered_skus if not any(r.price_usd for r in sku_rows.get(s, []))]
    if not unpriced_skus:
        log.info("  [SERPER] All SKUs already priced — skipping")
        return 0

    log.info(f"  [SERPER] Querying {len(unpriced_skus)} unpriced SKUs via Google Shopping...")
    recovered = 0

    def _query(sku):
        time.sleep(random.uniform(0.2, 0.5))  # gentle rate limiting
        return sku, _serper_shopping(sku, BRAND)

    with ThreadPoolExecutor(max_workers=10) as pool:
        futures = {pool.submit(_query, sku): sku for sku in unpriced_skus}
        done = 0
        for fut in as_completed(futures):
            done += 1
            sku = futures[fut]
            try:
                sku, hit = fut.result()
                if hit and hit["price"]:
                    new_row = Row(
                        sku=sku, brand=BRAND,
                        retailer=hit["retailer"][:30] if hit["retailer"] else "Google Shopping",
                        product_name=hit["name"][:120] if hit["name"] else "",
                        url=hit["url"],
                        price_usd=hit["price"],
                        price_raw=hit["price_raw"],
                        image_url=hit["image"],
                        phase="serper",
                    )
                    results.append(new_row)
                    recovered += 1
                    log.info(f"  [SERPER {done:>3}/{len(unpriced_skus)}] {sku:<14} ${hit['price']:.2f}  {hit['retailer']} - {hit['name'][:40]}")
                else:
                    log.info(f"  [SERPER {done:>3}/{len(unpriced_skus)}] {sku:<14} —  no result")
            except Exception as e:
                log.warning(f"  [SERPER] {sku}: {e}")

    log.info(f"  [SERPER] Done — recovered {recovered}/{len(unpriced_skus)} unpriced SKUs")
    return recovered

# ─────────────────────────────────────────────────────────────────────────────
# Build summaries
# ─────────────────────────────────────────────────────────────────────────────

def build_summaries(results: List[Row], ordered_skus: List[str]) -> List[Summary]:
    from collections import defaultdict
    grouped: Dict[str, List[Row]] = defaultdict(list)
    for r in results: grouped[r.sku].append(r)

    summaries = []
    for sku in ordered_skus:
        rows   = grouped.get(sku, [])
        priced = [r for r in rows if r.price_usd]
        prices = [r.price_usd for r in priced]
        min_p  = min(prices) if prices else None
        max_p  = max(prices) if prices else None
        cheapest = next((r.retailer for r in priced if r.price_usd == min_p), "") if min_p else ""
        priciest = next((r.retailer for r in priced if r.price_usd == max_p), "") if max_p else ""
        best  = min(priced, key=lambda r: r.price_usd) if priced else (rows[0] if rows else None)
        name  = ""
        for r in ([best] if best else []) + rows:
            if r and r.product_name: name = r.product_name; break

        summaries.append(Summary(
            sku=sku, brand=BRAND, product_name=name,
            total_retailers=len(rows), priced_count=len(priced),
            min_price=min_p, max_price=max_p,
            cheapest_retailer=cheapest, priciest_retailer=priciest,
            best_url=best.url if best else "",
            best_image=best.image_url if best else "",
            rows=rows,
        ))
    return summaries


# ─────────────────────────────────────────────────────────────────────────────
# Phase 4 — Retry unpriced URLs (alternate strategy)
# ─────────────────────────────────────────────────────────────────────────────

def _shopify_json_try(url: str, sku: str) -> Row:
    """Try Shopify .json endpoint even for domains not in SHOPIFY_DOMAINS."""
    parsed = urlparse(url)
    # Build /products/<handle>.json URL
    path = parsed.path.rstrip("/")
    if "/products/" in path:
        json_url = f"{parsed.scheme}://{parsed.netloc}{path}.json"
        try:
            r = _session().get(json_url, headers=_headers(), timeout=TIMEOUT)
            if r.status_code == 200:
                data = r.json()
                product = data.get("product", {})
                if product:
                    variants = product.get("variants", [])
                    price    = None
                    for v in variants:
                        p = PriceCleaner.parse(v.get("price",""))
                        if p: price = p; break
                    imgs  = product.get("images", [])
                    image = ""
                    if imgs:
                        src = imgs[0].get("src","") if isinstance(imgs[0], dict) else str(imgs[0])
                        image = ("https:" + src) if src.startswith("//") else src
                    return Row(sku=sku, brand=BRAND, retailer=retailer(url),
                               product_name=product.get("title",""), url=url,
                               price_usd=price, price_raw=f"${price}" if price else "",
                               image_url=image, phase="retry_shopify")
        except Exception:
            pass
    return Row(sku=sku, brand=BRAND, retailer=retailer(url), url=url, phase="retry_shopify")


def _retry_http(url: str, sku: str) -> Row:
    """HTTP retry with longer timeout, different UA, extra headers, and html5lib fallback."""
    domain = get_domain(url)
    extra = {
        "User-Agent": (
            "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36"
        ),
        "Referer": "https://www.google.com/",
        "Cache-Control": "no-cache",
        **_DOMAIN_HEADERS.get(domain, {}),
    }
    try:
        h = {**_headers(), **extra}
        # Try with and without SSL verify
        html = None
        for verify in (True, False):
            try:
                r = requests.get(url, headers=h, timeout=TIMEOUT * 2,
                                 allow_redirects=True, stream=True, verify=verify)
                if r.status_code == 200:
                    raw = b""
                    for chunk in r.iter_content(8192):
                        raw += chunk
                        if len(raw) >= 500_000: break
                    html = raw.decode(r.encoding or r.apparent_encoding or "utf-8", errors="replace")
                    break
            except Exception:
                continue

        if not html:
            return Row(sku=sku, brand=BRAND, retailer=retailer(url), url=url, phase="retry_http")

        # Try lxml first, then html5lib for JS-heavy pages
        price, price_raw, image, name = extract_from_html(html, url)
        if not price:
            try:
                soup2 = BeautifulSoup(html, "html5lib")
                # Re-run all-text price scan with html5lib tree
                all_text = soup2.get_text(" ", strip=True)
                for m in re.finditer(r'\$\s*(\d{1,4}(?:\.\d{2})?)', all_text):
                    p = PriceCleaner.parse(m.group(1))
                    if p: price = p; price_raw = m.group(0); break
                if not image:
                    tag = soup2.select_one("[property='og:image']")
                    if tag: image = tag.get("content","")
                if not name:
                    tag = soup2.select_one("h1")
                    if tag: name = tag.get_text(strip=True)[:120]
            except Exception:
                pass

        return Row(sku=sku, brand=BRAND, retailer=retailer(url),
                   product_name=name, url=url,
                   price_usd=price, price_raw=price_raw,
                   image_url=image, phase="retry_http")
    except Exception as e:
        log.debug(f"[retry_http] {url[:60]}: {e}")
        return Row(sku=sku, brand=BRAND, retailer=retailer(url), url=url, phase="retry_http")


def run_retry_phase(results: List[Row]) -> List[Row]:
    """
    Phase 4: For every row that came back without a price,
    attempt a second fetch using:
      - Shopify .json API probe (works even on unlisted Shopify stores)
      - HTTP retry with longer timeout + different User-Agent
    Updates the existing Row in-place if a price is found.
    Returns the list of rows that were retried.
    """
    unpriced = [r for r in results if not r.price_usd and r.phase not in ("skipped", "junk_url")]
    if not unpriced:
        log.info("  [RETRY] All rows already priced — skipping")
        return []

    log.info(f"  [RETRY] {len(unpriced)} unpriced rows — retrying...")
    retried  = 0
    improved = 0

    def _retry_one(row: Row) -> Row:
        # Strategy A: Shopify JSON (fastest)
        r2 = _shopify_json_try(row.url, row.sku)
        if r2.price_usd:
            return r2
        
        # Strategy B: Hardened HTTP retry
        time.sleep(random.uniform(0.5, 1.2))
        r3 = _retry_http(row.url, row.sku)
        if r3.price_usd:
            return r3
            
        # Strategy C: ScraperAPI (ultimate fallback for bot-protected sites)
        if SCRAPER_API_KEY:
            r4 = scraper_api_fetch(row.url, row.sku)
            if r4.price_usd:
                return r4
                
        return r3 # Return the best effort even if no price

    with ThreadPoolExecutor(max_workers=max(2, MAX_WORKERS // 2)) as pool:
        futures = {pool.submit(_retry_one, row): row for row in unpriced}
        for fut in as_completed(futures):
            orig_row = futures[fut]
            retried += 1
            try:
                new_row = fut.result()
                p_str   = f"${new_row.price_usd:.2f}" if new_row.price_usd else "—"
                origin  = new_row.phase.split("_")[-1].upper()
                log.info(
                    f"  [RETRY {retried:>3}/{len(unpriced)}] "
                    f"{new_row.retailer:<24} {p_str:<10} "
                    f"({origin}) {new_row.product_name[:30]}"
                )
                if new_row.price_usd:
                    # Update the original row in-place
                    orig_row.price_usd    = new_row.price_usd
                    orig_row.price_raw    = new_row.price_raw
                    orig_row.phase        = new_row.phase
                    if new_row.image_url and not orig_row.image_url:
                        orig_row.image_url = new_row.image_url
                    if new_row.product_name and not orig_row.product_name:
                        orig_row.product_name = new_row.product_name
                    improved += 1
            except Exception as e:
                log.warning(f"  [RETRY] {orig_row.url[:40]}: {e}")

    log.info(f"  [RETRY] Done — recovered {improved}/{len(unpriced)} rows")
    return [r for r in results if r.price_usd]


# ─────────────────────────────────────────────────────────────────────────────
# Excel output
# ─────────────────────────────────────────────────────────────────────────────

C = {"hdr":"1F4E79","fw":"FFFFFF","alt":"D6E4F0","norm":"FFFFFF",
     "grn":"E2EFDA","org":"FCE4D6","red":"FFD7D7","gry":"F2F2F2",
     "lnk":"0563C1","bdr":"BDD7EE"}

def _b():
    s = Side(style="thin", color=C["bdr"])
    return Border(left=s, right=s, top=s, bottom=s)

def _hdr(ws, row, headers):
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.font      = Font(bold=True, color=C["fw"], size=11, name="Calibri")
        cell.fill      = PatternFill(fill_type="solid", fgColor=C["hdr"])
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = _b()
    ws.row_dimensions[row].height = 30

def _drow(ws, row, data, fill):
    for c, val in enumerate(data, 1):
        cell = ws.cell(row=row, column=c, value=val)
        cell.fill      = PatternFill(fill_type="solid", fgColor=fill)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        cell.border    = _b()
        cell.font      = Font(size=10, name="Calibri")
    ws.row_dimensions[row].height = 20

def _lnk(ws, row, col):
    cell = ws.cell(row=row, column=col)
    if cell.value and str(cell.value).startswith("http"):
        cell.hyperlink = cell.value
        cell.font = Font(size=10, name="Calibri", color=C["lnk"], underline="single")

def save_excel(summaries: List[Summary], path: str):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: Summary (shown first when Excel opens)
    ws1 = wb.create_sheet("Summary")
    _hdr(ws1, 1, ["SKU", "Description", "Min Price (USD)", "Max Price (USD)", "Best Image"])
    row = 2
    for s in summaries:
        if not s.total_retailers:  fill = C["red"]
        elif not s.priced_count:   fill = C["gry"]
        else:                      fill = C["alt"] if row%2==0 else C["norm"]
        _drow(ws1, row, [
            s.sku,
            s.product_name or "Not Found",
            s.min_price or "",
            s.max_price or "",
            s.best_image,
        ], fill)
        cell_min = ws1.cell(row=row, column=3)
        cell_max = ws1.cell(row=row, column=4)
        for cell in (cell_min, cell_max):
            if isinstance(cell.value, (int, float)):
                cell.number_format = "$#,##0.00"
        if s.min_price and s.max_price and s.min_price != s.max_price:
            cell_min.fill = PatternFill(fill_type="solid", fgColor=C["grn"])
            cell_max.fill = PatternFill(fill_type="solid", fgColor=C["org"])
        _lnk(ws1, row, 5)
        row += 1

    for col, w in {1: 14, 2: 50, 3: 16, 4: 16, 5: 60}.items():
        ws1.column_dimensions[get_column_letter(col)].width = w
    ws1.freeze_panes = "A2"; ws1.auto_filter.ref = ws1.dimensions

    # Sheet 2: Price Detail
    ws2 = wb.create_sheet("Price Detail")
    _hdr(ws2, 1, ["SKU", "Product Name", "Product URL", "Price (USD)", "Price Raw", "Colors", "Sizes", "In Stock", "Image URL"])
    row = 2
    for s in summaries:
        if not s.rows:
            _drow(ws2, row, [s.sku, "Not Found", "", "", "", ""], C["red"])
            row += 1; continue
        for r in s.rows:
            fill = C["alt"] if row%2==0 else C["norm"]
            _drow(ws2, row, [
                r.sku, r.product_name or "—",
                r.url, r.price_usd or "", r.price_raw,
                r.colors, r.sizes, r.in_stock, r.image_url,
            ], fill)
            cell = ws2.cell(row=row, column=4)
            if isinstance(cell.value, (int, float)): cell.number_format = "$#,##0.00"
            _lnk(ws2, row, 3); _lnk(ws2, row, 9)
            row += 1

    for col, w in {1:14, 2:45, 3:55, 4:14, 5:14, 6:25, 7:20, 8:10, 9:55}.items():
        ws2.column_dimensions[get_column_letter(col)].width = w
    ws2.freeze_panes = "A2"; ws2.auto_filter.ref = ws2.dimensions

    # Save with retry — handles the case where the file is open in Excel
    for attempt in range(3):
        try:
            wb.save(path)
            log.info(f"Excel saved -> {path}")
            return
        except PermissionError:
            if attempt < 2:
                # Try alternate filename
                base, ext = os.path.splitext(path)
                alt_path = f"{base}_{int(time.time())}{ext}"
                log.warning(f"  [Excel] File locked (open in Excel?). Saving as: {alt_path}")
                try:
                    wb.save(alt_path)
                    log.info(f"Excel saved -> {alt_path}")
                    return
                except Exception:
                    time.sleep(2)
            else:
                log.error(f"  [Excel] Cannot save {path} — close it in Excel first!")
                raise
        except Exception as e:
            log.error(f"  [Excel] Save failed: {e}")
            if attempt < 2:
                base, ext = os.path.splitext(path)
                alt_path = f"{base}_{int(time.time())}{ext}"
                try:
                    wb.save(alt_path)
                    log.info(f"Excel saved -> {alt_path}")
                    return
                except Exception:
                    pass
            raise


# ─────────────────────────────────────────────────────────────────────────────
# Main
# ─────────────────────────────────────────────────────────────────────────────

def load_csv(path):
    sku_urls: Dict[str, List[str]] = {}
    ordered:  List[str]            = []
    with open(path, encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            sku = r["sku"].strip()
            url = normalize_amazon_url(r["link"].strip())  # convert non-US Amazon -> amazon.com
            if not sku or not url: continue
            if sku not in sku_urls: sku_urls[sku] = []; ordered.append(sku)
            if url not in sku_urls[sku]: sku_urls[sku].append(url)  # dedup after normalization
    return ordered, sku_urls


if __name__ == "__main__":
    log.info("=" * 60)
    log.info(f"  CSV SCRAPER — {BRAND}")
    log.info(f"  Input : {INPUT_CSV}")
    log.info(f"  Output: {OUTPUT_EXCEL}")
    log.info("=" * 60)
    start = datetime.now()

    ordered_skus, sku_urls = load_csv(INPUT_CSV)
    total_urls = sum(len(v) for v in sku_urls.values())
    log.info(f"Loaded {total_urls} unique URLs for {len(ordered_skus)} SKUs")

    all_results: List[Row] = []
    shopify_tasks:    List[Tuple[str,str]] = []
    http_tasks:       List[Tuple[str,str]] = []
    scraperapi_tasks: List[Tuple[str,str]] = []
    chrome_tasks:     List[Tuple[str,str]] = []
    skip_count = 0
    junk_count = 0

    for sku in ordered_skus:
        for url in sku_urls[sku]:
            d = get_domain(url)
            if d in SKIP_DOMAINS:
                skip_count += 1
                all_results.append(Row(sku=sku, brand=BRAND, retailer=retailer(url), url=url, phase="skipped"))
            elif _is_junk_url(url):
                junk_count += 1
                all_results.append(Row(sku=sku, brand=BRAND, retailer=retailer(url), url=url, phase="junk_url"))
            elif d in SHOPIFY_DOMAINS:    shopify_tasks.append((url, sku))
            elif d in SCRAPERAPI_DOMAINS: scraperapi_tasks.append((url, sku))
            elif d in CHROME_DOMAINS:     chrome_tasks.append((url, sku))
            else:                         http_tasks.append((url, sku))

    log.info(f"Skip      : {skip_count}")
    log.info(f"Junk      : {junk_count} (category/search pages — no product price)")
    log.info(f"Shopify   : {len(shopify_tasks)}")
    log.info(f"HTTP      : {len(http_tasks)}")
    log.info(f"ScraperAPI: {len(scraperapi_tasks)}")
    log.info(f"Chrome    : {len(chrome_tasks)}")
    log.info(f"Total fetchable: {len(shopify_tasks)+len(http_tasks)+len(scraperapi_tasks)+len(chrome_tasks)}")

    log.info(f"\n{'='*60}\n[PHASE 1] Shopify API — {len(shopify_tasks)} URLs\n{'='*60}")
    all_results.extend(run_batch(shopify_tasks, "shopify"))
    p1 = sum(1 for r in all_results if r.price_usd)
    log.info(f"After Phase 1: {p1} rows priced")

    log.info(f"\n{'='*60}\n[PHASE 2] HTTP fetch — {len(http_tasks)} URLs\n{'='*60}")
    all_results.extend(run_batch(http_tasks, "http"))
    p2 = sum(1 for r in all_results if r.price_usd)
    log.info(f"After Phase 2: {p2} rows priced (gained {p2-p1})")

    log.info(f"\n{'='*60}\n[PHASE 3b] ScraperAPI — {len(scraperapi_tasks)} URLs\n{'='*60}")
    all_results.extend(run_scraperapi_phase(scraperapi_tasks))
    p3b = sum(1 for r in all_results if r.price_usd)
    log.info(f"After Phase 3b: {p3b} rows priced (gained {p3b-p2})")

    log.info(f"\n{'='*60}\n[PHASE 3] Chrome — {len(chrome_tasks)} URLs\n{'='*60}")
    all_results.extend(run_chrome_phase(chrome_tasks))
    p3 = sum(1 for r in all_results if r.price_usd)
    log.info(f"After Phase 3: {p3} rows priced (gained {p3-p3b})")

    log.info(f"\n{'='*60}\n[PHASE 4] Retry unpriced — {sum(1 for r in all_results if not r.price_usd)} URLs\n{'='*60}")
    run_retry_phase(all_results)   # updates rows in-place
    p4 = sum(1 for r in all_results if r.price_usd)
    log.info(f"After Phase 4: {p4} rows priced (gained {p4-p3})")


    log.info(f"\n{'='*60}\n[PHASE 5] Serper Shopping — unpriced SKUs\n{'='*60}")
    run_serper_phase(all_results, ordered_skus)
    p5 = sum(1 for r in all_results if r.price_usd)
    log.info(f"After Phase 5: {p5} rows priced")

    summaries   = build_summaries(all_results, ordered_skus)
    priced_skus = sum(1 for s in summaries if s.priced_count > 0)

    log.info(f"\n{'='*60}")
    log.info(f"  FINAL RESULTS")
    log.info(f"  Rows priced    : {p3} / {len(all_results)}")
    log.info(f"  SKUs priced    : {priced_skus} / {len(ordered_skus)}")
    log.info(f"{'='*60}")

    save_excel(summaries, OUTPUT_EXCEL)


    elapsed = (datetime.now() - start).seconds
    log.info(f"\nDone in {elapsed}s -> {OUTPUT_EXCEL}")
