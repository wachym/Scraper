"""
CADdetails Website Scraper
Scrapes construction specifications and company/manufacturer details from caddetails.com/specifications

Includes:
  - undetected-chromedriver to bypass Cloudflare bot protection
  - Internet search enrichment via DuckDuckGo (no API key required) for company contact details
  - Company website contact page scraping for additional enrichment
  - Checkpoint/resume functionality for long-running scrapes
  - Excel export matching the structure of arcat_scraper and sweets_scraper

Navigation path:
  1. https://www.caddetails.com/specifications          (main listing with CSI division sidebar)
  2. → /specifications/mf/{division-slug}               (e.g., "03 - Concrete")
  3. → /specifications/mf/{sub-section-slug}            (e.g., "03 01 00 - Maintenance of Concrete")
  4. → /Main/Company/ViewListing?listingID=X&companyID=Y (spec detail page)
  5. → /Main/Company/ViewCompanyContent?companyID=Y     (company page: phone, website)
  6. → DuckDuckGo enrichment                            (if address / email still missing)

NOTES:
  - caddetails.com is behind Cloudflare — undetected-chromedriver is required.
    Install with: pip install undetected-chromedriver setuptools
  - The browser must run in VISIBLE (non-headless) mode to pass the Cloudflare JS challenge.
  - Phone is stored in data-phone="..." attribute on the company page.
  - Website is stored in onclick="redirectToExternalLink('URL', 'Website', ...)" on the company page.
  - Address / email are not on the site; DuckDuckGo enrichment fills them in.
  - Use --no-enrichment to skip DuckDuckGo (faster but less complete).
"""

import requests
from bs4 import BeautifulSoup
import time
import re
import json
import os
import signal
import sys
import atexit
import urllib.parse
from openpyxl import Workbook
from openpyxl.styles import Font, Border, Side
from dataclasses import dataclass, field
from typing import Optional, List, Dict
import logging
from datetime import datetime

# undetected-chromedriver — required to bypass Cloudflare on caddetails.com
# Install: pip install undetected-chromedriver setuptools
try:
    import undetected_chromedriver as uc
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.common.exceptions import TimeoutException, NoSuchElementException, WebDriverException
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False

# ── Logging ────────────────────────────────────────────────────────────────────
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# ── Constants ──────────────────────────────────────────────────────────────────
BASE_URL   = "https://www.caddetails.com"
SPECS_URL  = f"{BASE_URL}/specifications"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.5",
}

# Timing
REQUEST_DELAY        = 2.0   # seconds between caddetails page loads
SEARCH_DELAY         = 3.5   # seconds between DuckDuckGo / external site requests
PAGE_LOAD_WAIT       = 12    # seconds to wait for page to render
CLOUDFLARE_WAIT_MAX  = 80    # max seconds to wait for Cloudflare challenge to clear
CHROME_VERSION       = 146   # match installed Chrome version
MAX_RETRIES     = 3
RETRY_DELAY_BASE = 5
REQUEST_TIMEOUT  = 30

# Checkpoint
CHECKPOINT_DIR  = "C:/Users/IMMIGRATION/Documents/Scraper/checkpoints"
CHECKPOINT_FILE = os.path.join(CHECKPOINT_DIR, "caddetails_checkpoint.json")
CHECKPOINT_INTERVAL = 10

# Output
OUTPUT_FILE      = "C:/Users/IMMIGRATION/Documents/Scraper/CADDETAILS_Scraped_Data.xlsx"
PARTIAL_SAVE_FILE = "C:/Users/IMMIGRATION/Documents/Scraper/CADDETAILS_Scraped_Data_Partial.xlsx"

# Domains to skip when looking for a company's own website
EXCLUDED_DOMAINS = {
    'caddetails.com', 'arcat.com', 'construction.com', 'sweets.construction.com',
    'facebook.com', 'linkedin.com', 'twitter.com', 'x.com', 'instagram.com',
    'youtube.com', 'pinterest.com', 'tiktok.com', 'google.com', 'bing.com',
    'duckduckgo.com', 'amazon.com', 'ebay.com', 'wikipedia.org', 'yelp.com',
    'yellowpages.com', 'houzz.com', 'angieslist.com', 'homeadvisor.com',
    'bbb.org', 'glassdoor.com', 'indeed.com', 'crunchbase.com', 'bloomberg.com',
    'amazonaws.com', 'cloudfront.net', 'cloudflare.com', 'googleapis.com',
    'gstatic.com', 'bootstrapcdn.com', 'jquery.com', 'fontawesome.com',
    'microsoft.com', 'w3.org', 'schema.org', 'doubleclick.net',
    'googlesyndication.com', 'googletagmanager.com',
}

# State / province abbreviations → full names
STATE_ABBREV_TO_FULL = {
    'AL': 'Alabama', 'AK': 'Alaska', 'AZ': 'Arizona', 'AR': 'Arkansas',
    'CA': 'California', 'CO': 'Colorado', 'CT': 'Connecticut', 'DE': 'Delaware',
    'FL': 'Florida', 'GA': 'Georgia', 'HI': 'Hawaii', 'ID': 'Idaho',
    'IL': 'Illinois', 'IN': 'Indiana', 'IA': 'Iowa', 'KS': 'Kansas',
    'KY': 'Kentucky', 'LA': 'Louisiana', 'ME': 'Maine', 'MD': 'Maryland',
    'MA': 'Massachusetts', 'MI': 'Michigan', 'MN': 'Minnesota', 'MS': 'Mississippi',
    'MO': 'Missouri', 'MT': 'Montana', 'NE': 'Nebraska', 'NV': 'Nevada',
    'NH': 'New Hampshire', 'NJ': 'New Jersey', 'NM': 'New Mexico', 'NY': 'New York',
    'NC': 'North Carolina', 'ND': 'North Dakota', 'OH': 'Ohio', 'OK': 'Oklahoma',
    'OR': 'Oregon', 'PA': 'Pennsylvania', 'RI': 'Rhode Island', 'SC': 'South Carolina',
    'SD': 'South Dakota', 'TN': 'Tennessee', 'TX': 'Texas', 'UT': 'Utah',
    'VT': 'Vermont', 'VA': 'Virginia', 'WA': 'Washington', 'WV': 'West Virginia',
    'WI': 'Wisconsin', 'WY': 'Wyoming', 'DC': 'District of Columbia',
    # Canadian provinces
    'AB': 'Alberta', 'BC': 'British Columbia', 'MB': 'Manitoba', 'NB': 'New Brunswick',
    'NL': 'Newfoundland and Labrador', 'NS': 'Nova Scotia', 'NT': 'Northwest Territories',
    'NU': 'Nunavut', 'ON': 'Ontario', 'PE': 'Prince Edward Island', 'QC': 'Quebec',
    'SK': 'Saskatchewan', 'YT': 'Yukon',
}


# ── Data classes ───────────────────────────────────────────────────────────────

@dataclass
class Spec:
    """Represents a single specification / product listing on CADdetails"""
    name: str
    url: str
    company_name: str = ""
    company_id: str = ""        # Slug from URL
    address: str = ""
    city: str = ""
    state: str = ""
    zip_code: str = ""
    phone: str = ""
    fax: str = ""
    email: str = ""
    website: str = ""
    division_code: str = ""
    division_name: str = ""
    csi_code: str = ""
    category: str = ""
    description: str = ""
    # Available download types
    has_spec_doc: bool = False   # Any downloadable spec document
    has_cad: bool = False        # CAD files (.dwg / .dxf)
    has_bim: bool = False        # BIM/Revit files (.rfa / .rvt)
    has_pdf: bool = False        # PDF spec
    has_doc: bool = False        # Word/DOC spec
    spec_doc_type: str = ""      # "PDF", "DOC", "PDF + DOC", …
    # Enrichment tracking
    search_enriched: bool = False


@dataclass
class Division:
    """Represents a CSI/MasterFormat division"""
    code: str
    name: str
    url: str
    item_count: int = 0
    specs: List[Spec] = field(default_factory=list)


# ── Progress tracker ───────────────────────────────────────────────────────────

class ProgressTracker:
    """Tracks scraping progress and calculates ETA"""

    def __init__(self):
        self.start_time = None
        self.total_items = 0
        self.scraped_items = 0
        self.scrape_times: List[float] = []
        self.last_update_time = None

    def start(self, total_items: int = 0):
        self.start_time = time.time()
        self.total_items = total_items
        self.scraped_items = 0
        self.scrape_times = []
        self.last_update_time = time.time()

    def set_total(self, total: int):
        self.total_items = total

    def update(self, count: int = 1):
        now = time.time()
        if self.last_update_time:
            self.scrape_times.append(now - self.last_update_time)
            if len(self.scrape_times) > 100:
                self.scrape_times = self.scrape_times[-100:]
        self.last_update_time = now
        self.scraped_items += count

    def get_percentage(self) -> float:
        return (self.scraped_items / self.total_items * 100) if self.total_items else 0.0

    def get_eta_seconds(self) -> float:
        if not self.scrape_times or not self.scraped_items:
            return 0
        avg = sum(self.scrape_times) / len(self.scrape_times)
        return avg * (self.total_items - self.scraped_items)

    def get_eta_formatted(self) -> str:
        s = self.get_eta_seconds()
        if s <= 0:
            return "Calculating..."
        h, rem = divmod(int(s), 3600)
        m, sec = divmod(rem, 60)
        if h:
            return f"{h}h {m}m {sec}s"
        if m:
            return f"{m}m {sec}s"
        return f"{sec}s"

    def get_elapsed_formatted(self) -> str:
        if not self.start_time:
            return "0s"
        s = time.time() - self.start_time
        h, rem = divmod(int(s), 3600)
        m, sec = divmod(rem, 60)
        if h:
            return f"{h}h {m}m {sec}s"
        if m:
            return f"{m}m {sec}s"
        return f"{sec}s"

    def get_speed(self) -> float:
        if not self.scrape_times:
            return 0.0
        avg = sum(self.scrape_times) / len(self.scrape_times)
        return (60.0 / avg) if avg else 0.0

    def get_progress_bar(self, width: int = 30) -> str:
        pct = self.get_percentage()
        filled = int(width * pct / 100)
        bar = "█" * filled + "░" * (width - filled)
        return f"[{bar}] {pct:.1f}%"

    def get_status_line(self) -> str:
        return (
            f"{self.get_progress_bar()} | "
            f"{self.scraped_items:,}/{self.total_items:,} specs | "
            f"Speed: {self.get_speed():.1f}/min | "
            f"ETA: {self.get_eta_formatted()} | "
            f"Elapsed: {self.get_elapsed_formatted()}"
        )


# ── Main scraper ───────────────────────────────────────────────────────────────

class CADDetailsScraper:
    """
    Scraper for https://www.caddetails.com/specifications

    Selenium is the primary browser engine.
    For company details not found on CADdetails, DuckDuckGo search and direct
    company-website scraping are used as enrichment layers.
    """

    def __init__(self, use_search_enrichment: bool = True, reprocess_missing_location: bool = False):
        """
        Args:
            use_search_enrichment: Search DuckDuckGo for company contact data
                                   when it cannot be found on caddetails.com directly.
        NOTE: caddetails.com is behind Cloudflare. The browser MUST run in visible
        (non-headless) mode so the JS challenge can complete automatically.
        """
        if not SELENIUM_AVAILABLE:
            raise ImportError(
                "undetected-chromedriver is required.\n"
                "Install with: pip install undetected-chromedriver setuptools"
            )

        self.use_search_enrichment = use_search_enrichment
        self.reprocess_missing_location = reprocess_missing_location
        self.driver = None

        self.divisions: List[Division] = []
        self.specs_scraped_count = 0
        self.interrupted = False
        self.progress = ProgressTracker()

        # Requests session used for DuckDuckGo and external company websites
        self.search_session = requests.Session()
        self.search_session.headers.update(HEADERS)

        # Caches to avoid redundant network calls
        self._company_search_cache: Dict[str, Dict] = {}
        self._company_website_cache: Dict[str, Dict] = {}
        self.location_stats = {
            "processed_specs": 0,
            "with_address": 0,
            "with_city": 0,
            "with_state": 0,
            "with_zip": 0,
            "enrichment_attempts": 0,
            "enrichment_recovered_location": 0,
            "retry_attempts": 0,
            "retry_recovered_location": 0,
        }

        self._setup_checkpoint_dir()
        self._setup_signal_handlers()
        self._init_selenium()

    # ── Setup ──────────────────────────────────────────────────────────────────

    def _setup_checkpoint_dir(self):
        os.makedirs(CHECKPOINT_DIR, exist_ok=True)

    def _setup_signal_handlers(self):
        def _handler(signum, frame):
            logger.warning(f"\nInterrupt received (signal {signum}). Saving checkpoint...")
            self.interrupted = True
            self._save_checkpoint()
            self._save_partial_excel()
            logger.info("Saved. Resume with --resume flag.")
            self.close()
            sys.exit(0)

        signal.signal(signal.SIGINT, _handler)
        signal.signal(signal.SIGTERM, _handler)
        atexit.register(self._emergency_save)

    def _emergency_save(self):
        if self.specs_scraped_count > 0 and not self.interrupted:
            logger.warning("Emergency checkpoint save triggered")
            self._save_checkpoint()
            self._save_partial_excel()

    def _init_selenium(self):
        """Initialise undetected-chromedriver (bypasses Cloudflare bot protection).

        MUST run in visible (non-headless) mode — Cloudflare's JS challenge requires
        a real browser environment that headless mode cannot provide reliably.
        """
        logger.info("Initialising undetected-chromedriver (Cloudflare bypass)...")
        opts = uc.ChromeOptions()
        opts.add_argument("--no-sandbox")
        opts.add_argument("--window-size=1920,1080")
        opts.add_argument("--disable-dev-shm-usage")
        # NOTE: headless=True is intentionally NOT set here — Cloudflare blocks it.
        self.driver = uc.Chrome(options=opts, headless=False, version_main=CHROME_VERSION)
        logger.info("undetected-chromedriver ready.")

    def _wait_for_cloudflare(self, timeout: int = CLOUDFLARE_WAIT_MAX):
        """Poll until Cloudflare challenge clears (title changes from 'Just a moment...')."""
        deadline = time.time() + timeout
        reported = False
        while time.time() < deadline:
            title = self.driver.title.lower()
            if "just a moment" not in title and "attention required" not in title and title:
                logger.info(f"Cloudflare cleared — page title: {self.driver.title!r}")
                return True
            if not reported:
                logger.info("Waiting for Cloudflare challenge to clear (Chrome window must stay open)…")
                reported = True
            time.sleep(2)

        # Timeout — check if it's a CAPTCHA that needs manual solving
        title = self.driver.title.lower()
        if "attention required" in title or "just a moment" in title:
            logger.warning(
                "Cloudflare challenge still active after timeout. "
                "If a CAPTCHA appeared in the browser window, solve it manually. "
                "Waiting an extra 60 seconds…"
            )
            extra_deadline = time.time() + 60
            while time.time() < extra_deadline:
                title = self.driver.title.lower()
                if "just a moment" not in title and "attention required" not in title and title:
                    logger.info(f"Cloudflare cleared after manual solve — title: {self.driver.title!r}")
                    return True
                time.sleep(3)
        logger.warning(f"Cloudflare did not clear — proceeding anyway (title={self.driver.title!r})")

    def close(self):
        """Release undetected-chromedriver resources."""
        if self.driver:
            try:
                self.driver.quit()
            except Exception:
                pass
            self.driver = None
        # Suppress the harmless WinError 6 from uc's __del__ on Windows
        try:
            import undetected_chromedriver as _uc
            _uc.Chrome.__del__ = lambda self: None
        except Exception:
            pass

    # ── HTTP helpers ───────────────────────────────────────────────────────────

    def _get_page_selenium(self, url: str, wait_selector: str = None,
                            wait_timeout: int = PAGE_LOAD_WAIT) -> Optional[str]:
        """Navigate to *url* with undetected-chromedriver and return the rendered HTML.

        Automatically handles the Cloudflare JS challenge by waiting for the title
        to change away from 'Just a moment…'.
        """
        for attempt in range(MAX_RETRIES):
            try:
                time.sleep(REQUEST_DELAY)
                self.driver.get(url)

                # Wait for Cloudflare challenge to clear first
                self._wait_for_cloudflare()

                if wait_selector:
                    try:
                        WebDriverWait(self.driver, wait_timeout).until(
                            EC.presence_of_element_located((By.CSS_SELECTOR, wait_selector))
                        )
                    except TimeoutException:
                        logger.warning(f"Timeout waiting for '{wait_selector}' on {url}")
                else:
                    WebDriverWait(self.driver, wait_timeout).until(
                        EC.presence_of_element_located((By.TAG_NAME, "body"))
                    )
                    time.sleep(1.5)

                return self.driver.page_source

            except WebDriverException as exc:
                delay = RETRY_DELAY_BASE * (2 ** attempt)
                logger.warning(
                    f"WebDriver error on {url} "
                    f"(attempt {attempt + 1}/{MAX_RETRIES}): {exc}. "
                    f"Retrying in {delay}s…"
                )
                if attempt < MAX_RETRIES - 1:
                    time.sleep(delay)
                else:
                    logger.error(f"Failed to load {url} after {MAX_RETRIES} attempts")
                    return None
        return None

    def _scroll_to_load_all(self, pause: float = 2.0):
        """Scroll to the bottom repeatedly to trigger lazy-loading."""
        last_h = self.driver.execute_script("return document.body.scrollHeight")
        while True:
            self.driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
            time.sleep(pause)
            new_h = self.driver.execute_script("return document.body.scrollHeight")
            if new_h == last_h:
                break
            last_h = new_h

    def _click_load_more(self, max_clicks: int = 500) -> int:
        """Click every visible 'Load More' / 'Next' button until none remain.

        Returns number of clicks performed.
        """
        selectors = [
            "button.load-more", "a.load-more", ".load-more-btn",
            "button[data-action='load-more']", ".btn-load-more",
            ".pagination .next", "a[rel='next']",
            "button.show-more", ".show-more-btn",
            # Text-content fallbacks handled via XPath below
        ]
        xpath_phrases = [
            "//button[contains(translate(text(),'LOADMRE','loadmre'),'load more')]",
            "//a[contains(translate(text(),'LOADMRE','loadmre'),'load more')]",
            "//button[contains(translate(text(),'SHOWMRE','showmre'),'show more')]",
        ]

        clicks = 0
        for _ in range(max_clicks):
            found = False
            for sel in selectors:
                try:
                    btn = self.driver.find_element(By.CSS_SELECTOR, sel)
                    if btn.is_displayed() and btn.is_enabled():
                        self.driver.execute_script("arguments[0].scrollIntoView(true);", btn)
                        time.sleep(0.5)
                        btn.click()
                        time.sleep(2.0)
                        clicks += 1
                        found = True
                        break
                except (NoSuchElementException, WebDriverException):
                    continue

            if not found:
                for xpath in xpath_phrases:
                    try:
                        btn = self.driver.find_element(By.XPATH, xpath)
                        if btn.is_displayed() and btn.is_enabled():
                            self.driver.execute_script("arguments[0].scrollIntoView(true);", btn)
                            time.sleep(0.5)
                            btn.click()
                            time.sleep(2.0)
                            clicks += 1
                            found = True
                            break
                    except (NoSuchElementException, WebDriverException):
                        continue

            if not found:
                break

        return clicks

    def _make_request(self, url: str, extra_delay: float = 0.0) -> Optional[BeautifulSoup]:
        """Plain HTTP GET via requests (used for DuckDuckGo search and company websites)."""
        if extra_delay:
            time.sleep(extra_delay)
        for attempt in range(MAX_RETRIES):
            try:
                resp = self.search_session.get(url, timeout=REQUEST_TIMEOUT)
                resp.raise_for_status()
                return BeautifulSoup(resp.text, 'html.parser')
            except requests.exceptions.Timeout:
                delay = RETRY_DELAY_BASE * (2 ** attempt)
                if attempt < MAX_RETRIES - 1:
                    logger.debug(f"Timeout on {url}, retrying in {delay}s…")
                    time.sleep(delay)
                else:
                    logger.debug(f"Timeout on {url} after {MAX_RETRIES} attempts")
                    return None
            except requests.RequestException as exc:
                logger.debug(f"Request error on {url}: {exc}")
                return None
        return None

    # ── Division scraping ──────────────────────────────────────────────────────

    def scrape_divisions(self) -> List[Division]:
        """Load the specs listing page and extract CSI divisions from the sidebar."""
        logger.info(f"Loading {SPECS_URL}")
        html = self._get_page_selenium(SPECS_URL, wait_selector="body")
        if not html:
            logger.error("Failed to load specifications page")
            return []

        soup = BeautifulSoup(html, 'html.parser')
        divisions = self._extract_divisions_primary(soup)

        if not divisions:
            logger.warning("Primary division extraction found nothing — trying fallbacks")
            divisions = self._extract_divisions_fallback(soup, html)

        self.divisions = divisions
        logger.info(f"Found {len(divisions)} divisions")
        return divisions

    def _extract_divisions_primary(self, soup: BeautifulSoup) -> List[Division]:
        """Extract top-level CSI division links from the specifications page.

        Real URL pattern confirmed:  /specifications/mf/{division-slug}
        Real text pattern confirmed: "03 - Concrete", "04 - Masonry", etc.
        """
        divisions: List[Division] = []
        seen: set = set()

        # Match only top-level division links: /specifications/mf/{one-segment-slug}
        # Sub-sections have text like "03 01 00 - Maintenance of Concrete" (three number groups)
        top_level_re = re.compile(r'^(\d{2})\s*[-–—]\s*(.+)$')          # "03 - Concrete"
        sub_section_re = re.compile(r'^\d{2}\s+\d{2}')                   # "03 01 ..." → skip

        for link in soup.find_all('a', href=re.compile(r'^/specifications/mf/')):
            href  = link.get('href', '').strip()
            text  = link.get_text(strip=True)
            if not href or href in seen:
                continue

            # Skip sub-section links (they have 3 number groups in the text)
            if sub_section_re.match(text):
                continue

            m = top_level_re.match(text)
            if not m:
                continue

            code     = m.group(1).zfill(2)
            name     = m.group(2).strip()
            full_url = f"{BASE_URL}{href}"

            seen.add(href)
            divisions.append(Division(code=code, name=name, url=full_url))
            logger.info(f"  Division: {code} - {name}")

        return divisions

    def _extract_divisions_fallback(self, soup: BeautifulSoup, html: str) -> List[Division]:
        """Fallback: scan all /specifications/mf/ links if primary found nothing."""
        divisions: List[Division] = []
        seen: set = set()
        top_re = re.compile(r'^(\d{2})\s*[-–—]\s*(.+)$')

        for link in soup.find_all('a', href=re.compile(r'/specifications/mf/')):
            href = link.get('href', '').strip()
            text = link.get_text(strip=True)
            if not href or href in seen:
                continue
            m = top_re.match(text)
            if m:
                seen.add(href)
                divisions.append(Division(
                    code=m.group(1).zfill(2),
                    name=m.group(2).strip(),
                    url=f"{BASE_URL}{href}" if href.startswith('/') else href,
                ))
        return divisions

    # ── Spec-card scraping ─────────────────────────────────────────────────────

    def scrape_division_specs(self, division: Division) -> Division:
        """Collect all spec cards for a division, walking through sub-sections + pagination.

        Site hierarchy (confirmed):
          /specifications/mf/{division}     → lists sub-sections
          /specifications/mf/{sub-section}  → lists spec cards (ViewListing links)
        """
        logger.info(f"Collecting specs: {division.code} - {division.name}")

        # Step 1 — load the division page to get sub-section links (retry on failure)
        html = None
        for attempt in range(3):
            html = self._get_page_selenium(division.url, wait_selector="body")
            if html:
                break
            wait = 15 * (attempt + 1)
            logger.warning(f"  Division page failed (attempt {attempt+1}/3) — retrying in {wait}s…")
            time.sleep(wait)
        if not html:
            logger.error(f"  Could not load division {division.code} after 3 attempts — skipping")
            return division

        soup = BeautifulSoup(html, 'html.parser')
        sub_section_re = re.compile(r'^/specifications/mf/[^/]+$')
        sub_section_text_re = re.compile(r'^\d{2}\s+\d{2}')  # "03 01 ..."

        sub_urls: List[str] = []
        seen_sub: set = set()
        for a in soup.find_all('a', href=sub_section_re):
            href = a.get('href', '')
            text = a.get_text(strip=True)
            if href and href not in seen_sub and sub_section_text_re.match(text):
                seen_sub.add(href)
                sub_urls.append(f"{BASE_URL}{href}")

        # If no sub-sections found, the division page itself may show spec cards
        pages_to_scrape = sub_urls if sub_urls else [division.url]
        logger.info(f"  {len(pages_to_scrape)} sub-section(s) to process")

        seen_spec_urls: set = set()
        all_specs: List[Spec] = []

        for page_url in pages_to_scrape:
            # Derive sub-section code/name from URL slug
            slug = page_url.rstrip('/').split('/')[-1]
            sub_name = slug.replace('-', ' ').title()

            # Paginate through each sub-section
            page_num = 1
            while page_num <= 200:
                if page_num == 1:
                    paged_url = page_url
                else:
                    paged_url = f"{page_url}?page={page_num}"

                page_html = None
                for attempt in range(2):
                    page_html = self._get_page_selenium(paged_url, wait_selector="body")
                    if page_html:
                        break
                    time.sleep(10 * (attempt + 1))
                if not page_html:
                    break

                page_soup = BeautifulSoup(page_html, 'html.parser')
                new_specs = self._extract_spec_cards(page_soup, division, sub_name)
                if not new_specs:
                    break

                added = 0
                for spec in new_specs:
                    if spec.url not in seen_spec_urls:
                        seen_spec_urls.add(spec.url)
                        all_specs.append(spec)
                        added += 1

                logger.info(f"    {paged_url.split('/')[-1]} p{page_num}: {added} new specs")

                # Stop if this page added nothing new (duplicate page or end of list)
                if added == 0:
                    break
                page_num += 1

        division.specs = all_specs
        division.item_count = len(all_specs)
        logger.info(f"  Total: {len(all_specs)} specs in division {division.code}")
        return division

    def _extract_spec_cards(self, soup: BeautifulSoup, division: Division,
                             sub_section_name: str = "") -> List[Spec]:
        """Extract spec cards from a listing page.

        Confirmed URL patterns:
          Company page : /Main/Company/ViewCompanyContent?companyID=XXXX&...
          Spec listing : /Main/Company/ViewListing?listingID=XXXX&companyID=YYYY&...

        Cards appear as paired links:
          Company link → company name text
          Listing link → spec/product name text
        """
        specs: List[Spec] = []

        # Index all company-content links by companyID
        company_links: Dict[str, str] = {}   # companyID → company name
        for a in soup.find_all('a', href=re.compile(r'ViewCompanyContent', re.I)):
            href = a.get('href', '')
            cm = re.search(r'companyID=(\d+)', href, re.IGNORECASE)
            if cm:
                cid = cm.group(1)
                name = a.get_text(strip=True)
                if name and cid not in company_links:
                    company_links[cid] = name

        # Extract listing links
        seen_listing_ids: set = set()
        for a in soup.find_all('a', href=re.compile(r'ViewListing', re.I)):
            href = a.get('href', '')
            lm = re.search(r'listingID=(\d+)', href, re.IGNORECASE)
            cm = re.search(r'companyID=(\d+)', href, re.IGNORECASE)
            if not lm or not cm:
                continue

            listing_id  = lm.group(1)
            company_id  = cm.group(1)
            if listing_id in seen_listing_ids:
                continue
            seen_listing_ids.add(listing_id)

            spec_name    = a.get_text(strip=True) or f"Spec {listing_id}"
            company_name = company_links.get(company_id, "")
            full_url     = (href if href.startswith('http')
                            else f"{BASE_URL}{href}")

            # Detect download types from surrounding card HTML
            card = (
                a.find_parent(attrs={'class': re.compile(r'card|item|product|spec|result|listing', re.I)})
                or a.find_parent('article')
                or a.find_parent('li')
            )
            card_html = str(card).lower() if card else ""
            has_cad = bool(re.search(r'has\s*cad|cad\s*drawing|\.dwg|\.dxf', card_html))
            has_bim = bool(re.search(r'has\s*bim|bim\s*model|\.rfa|\.rvt|revit', card_html))
            has_pdf = bool(re.search(r'\.pdf\b', card_html))
            has_doc = bool(re.search(r'\.doc\b|\.docx\b', card_html))
            # CADdetails spec cards say "Has Specifications" for spec docs
            has_spec_doc = bool(re.search(r'has\s*spec|specifications?', card_html)) or has_pdf or has_doc

            spec_doc_type = ""
            if has_pdf and has_doc:
                spec_doc_type = "PDF + DOC"
            elif has_pdf:
                spec_doc_type = "PDF"
            elif has_doc:
                spec_doc_type = "DOC"
            elif has_spec_doc:
                spec_doc_type = "Spec"

            specs.append(Spec(
                name=spec_name,
                url=full_url,
                company_name=company_name,
                company_id=company_id,
                division_code=division.code,
                division_name=division.name,
                category=sub_section_name,
                has_spec_doc=has_spec_doc,
                has_doc=has_doc,
                has_pdf=has_pdf,
                has_cad=has_cad,
                has_bim=has_bim,
                spec_doc_type=spec_doc_type,
            ))

        return specs

    # ── Spec detail scraping ───────────────────────────────────────────────────

    def scrape_spec_details(self, spec: Spec) -> Spec:
        """Visit the spec detail page and the company content page to extract contact info.

        CADdetails contact data is on the company content page, not the spec page:
          Phone   → <a data-phone="888-571-1080">
          Website → onclick="redirectToExternalLink('https://...', 'Website', ...)"
          Address → not on caddetails.com; obtained via internet search enrichment
        """
        logger.debug(f"Detail: {spec.company_name} — {spec.name}")

        # ── Primary: company content page (has phone + website) ──────────────
        if spec.company_id:
            company_url = (
                f"{BASE_URL}/Main/Company/ViewCompanyContent"
                f"?companyID={spec.company_id}"
                f"&viewSource=3-Part+Specifications&isFeatured=false"
            )
            company_html = self._get_page_selenium(company_url, wait_selector="body")
            if company_html:
                self._extract_from_company_page(spec, company_html)

        # ── Secondary: spec listing page for additional metadata ──────────────
        spec_html = self._get_page_selenium(spec.url, wait_selector="body")
        if spec_html:
            soup = BeautifulSoup(spec_html, 'html.parser')
            self._extract_company_name(spec, soup)
            self._extract_spec_metadata(spec, soup, spec_html)
            self._extract_location_from_text(spec, soup.get_text(' ', strip=True))
            self._extract_download_types(spec, spec_html)

        # Internet search enrichment when key fields are still blank
        if self.use_search_enrichment and self._needs_enrichment(spec):
            self.location_stats["enrichment_attempts"] += 1
            had_location_before = self._has_location_data(spec)
            self._enrich_from_internet(spec)
            if not had_location_before and self._has_location_data(spec):
                self.location_stats["enrichment_recovered_location"] += 1

        # If still partial location, run one additional targeted pass.
        if self._has_partial_location_data(spec):
            self._attempt_location_recovery(spec)

        self._normalize_location_fields(spec)
        self._update_location_stats(spec)

        logger.info(
            f"Scraped: {spec.company_name} | "
            f"{spec.city}, {spec.state} | "
            f"Phone: {spec.phone or 'N/A'} | "
            f"Web: {spec.website[:40] if spec.website else 'N/A'}"
        )
        return spec

    def _needs_enrichment(self, spec: Spec) -> bool:
        """Return True when address is missing.

        Phone and website are extracted from the caddetails company page, but address
        is never on caddetails.com — enrichment must always run when address is blank.
        If we already have spec.website, enrichment will scrape that site for the address
        before falling back to DuckDuckGo search.
        """
        return not spec.address

    def _extract_from_company_page(self, spec: Spec, html: str):
        """Extract phone and website from the CADdetails company content page.

        Confirmed patterns (from live HTML inspection):
          Phone   : <a data-phone="888-571-1080">
          Website : onclick="redirectToExternalLink('https://www.flexground.com/', 'Website', ...)"
          Name    : page <title> starts with company name, OR visible heading text
        """
        soup = BeautifulSoup(html, 'html.parser')

        # ── Company name from page title "CompanyName CAD, BIM ... - CADdetails" ──
        if not spec.company_name:
            title_el = soup.find('title')
            if title_el:
                title_text = title_el.get_text(strip=True)
                # Strip " CAD, BIM and SPECS - CADdetails" or " - CADdetails" suffix
                clean = re.sub(r'\s*[-|]\s*CADdetails.*$', '', title_text, flags=re.IGNORECASE)
                clean = re.sub(r'\s+CAD,?\s+BIM.*$', '', clean, flags=re.IGNORECASE)
                if clean:
                    spec.company_name = clean.strip()

        # ── Phone from data-phone attribute ──────────────────────────────────────
        if not spec.phone:
            phone_el = soup.find(attrs={'data-phone': True})
            if phone_el:
                spec.phone = self._normalize_phone(phone_el.get('data-phone', ''))

        # ── Website from redirectToExternalLink onclick ───────────────────────────
        if not spec.website:
            for el in soup.find_all(onclick=re.compile(r'redirectToExternalLink', re.I)):
                onclick = el.get('onclick', '')
                # Pattern: redirectToExternalLink('https://...', 'Website', ...)
                m = re.search(
                    r"redirectToExternalLink\s*\(\s*['\"]([^'\"]+)['\"].*?['\"]Website['\"]",
                    onclick, re.IGNORECASE
                )
                if m:
                    website = m.group(1).strip().rstrip('/')
                    domain  = re.search(r'https?://(?:www\.)?([a-zA-Z0-9.-]+)', website)
                    if domain and domain.group(1).lower() not in EXCLUDED_DOMAINS:
                        spec.website = website
                        break

        # Best-effort location extraction from visible company profile content.
        page_text = soup.get_text(' ', strip=True)
        self._extract_location_from_text(spec, page_text)

    def _extract_company_name(self, spec: Spec, soup: BeautifulSoup):
        """Extract company / manufacturer name if not already set."""
        if spec.company_name:
            return

        for sel in [
            '.company-name', '.manufacturer-name', '.brand-name',
            '.company h1', '.company h2', '#company-name',
            '[itemprop="name"]', '.card-title', '.product-company',
        ]:
            el = soup.select_one(sel)
            if el:
                spec.company_name = el.get_text(strip=True)
                return

        # schema.org Organisation
        org_el = soup.find(attrs={'itemtype': re.compile(r'Organization|LocalBusiness')})
        if org_el:
            name_el = org_el.find(attrs={'itemprop': 'name'})
            if name_el:
                spec.company_name = name_el.get_text(strip=True)
                return

        # Page title: "Spec Name by Company | CADdetails"
        title = soup.find('title')
        if title:
            m = re.search(r'\bby\s+(.+?)(?:\s*[|—-]|\s*$)', title.get_text(strip=True), re.IGNORECASE)
            if m:
                spec.company_name = m.group(1).strip()

    def _extract_contact_details(self, spec: Spec, soup: BeautifulSoup, html: str):
        """Extract address, phone, fax, email, website from the detail page."""

        # Primary: structured contact block
        contact_block = None
        for sel in [
            '.company-info', '.manufacturer-info', '.contact-info',
            '.company-contact', '.company-details', '.mfr-info',
            'address', '[itemtype*="PostalAddress"]',
            '.contact-block', '.company-address', '.company-card',
        ]:
            el = soup.select_one(sel)
            if el:
                contact_block = el
                break

        if contact_block:
            self._parse_contact_block(spec, contact_block)

        # Secondary: JSON-LD / microdata schema
        if not spec.address:
            self._extract_schema_contact(spec, soup)

        # Tertiary: raw regex scan of HTML
        self._extract_contact_regex_fallback(spec, html)

    def _extract_location_from_text(self, spec: Spec, text: str):
        """Extract city/state/zip and street from free text blocks."""
        if not text:
            return

        # US pattern: Street, City, ST ZIP
        us_match = re.search(
            r'(\d+\s+[A-Za-z0-9#.,\-\s]{4,80}?),\s*([A-Za-z][A-Za-z.\-\s]{1,40}),\s*([A-Z]{2})\s+(\d{5}(?:-\d{4})?)'
            , text
        )
        if us_match:
            if not spec.address:
                spec.address = us_match.group(1).strip()
            if not spec.city:
                spec.city = us_match.group(2).strip()
            if not spec.state:
                abbr = us_match.group(3).strip().upper()
                spec.state = STATE_ABBREV_TO_FULL.get(abbr, abbr)
            if not spec.zip_code:
                spec.zip_code = us_match.group(4).strip()
            return

        # Canadian pattern: Street, City, PR A1A 1A1
        ca_match = re.search(
            r'(\d+\s+[A-Za-z0-9#.,\-\s]{4,80}?),\s*([A-Za-z][A-Za-z.\-\s]{1,40}),\s*([A-Z]{2})\s+([A-Z]\d[A-Z]\s*\d[A-Z]\d)'
            , text
        )
        if ca_match:
            if not spec.address:
                spec.address = ca_match.group(1).strip()
            if not spec.city:
                spec.city = ca_match.group(2).strip()
            if not spec.state:
                abbr = ca_match.group(3).strip().upper()
                spec.state = STATE_ABBREV_TO_FULL.get(abbr, abbr)
            if not spec.zip_code:
                spec.zip_code = ca_match.group(4).strip().upper()

    def _normalize_location_fields(self, spec: Spec):
        """Normalize and validate address/city/state/zip fields."""
        spec.address = re.sub(r'\s+', ' ', (spec.address or '')).strip(' ,;')
        spec.city = re.sub(r'\s+', ' ', (spec.city or '')).strip(' ,;')
        spec.state = re.sub(r'\s+', ' ', (spec.state or '')).strip(' ,;')
        spec.zip_code = re.sub(r'\s+', ' ', (spec.zip_code or '')).strip(' ,;').upper()

        if len(spec.state) == 2:
            spec.state = STATE_ABBREV_TO_FULL.get(spec.state.upper(), spec.state.upper())

        if spec.zip_code:
            us_ok = bool(re.match(r'^\d{5}(?:-\d{4})?$', spec.zip_code))
            ca_ok = bool(re.match(r'^[A-Z]\d[A-Z]\s?\d[A-Z]\d$', spec.zip_code))
            if not us_ok and not ca_ok:
                spec.zip_code = ""

    def _has_location_data(self, spec: Spec) -> bool:
        return bool(spec.address or spec.city or spec.state or spec.zip_code)

    def _has_complete_location_data(self, spec: Spec) -> bool:
        return bool(spec.address and spec.city and spec.state and spec.zip_code)

    def _has_partial_location_data(self, spec: Spec) -> bool:
        location_fields = [bool(spec.address), bool(spec.city), bool(spec.state), bool(spec.zip_code)]
        return any(location_fields) and not all(location_fields)

    def _attempt_location_recovery(self, spec: Spec):
        """Attempt one targeted recovery pass for missing location fields."""
        if spec.website:
            website_contact = self._fetch_company_website_contact(spec.website, spec.company_name)
            self._apply_enrichment(spec, website_contact)
            self._normalize_location_fields(spec)

        if self.use_search_enrichment and self._has_partial_location_data(spec):
            search_contact = self._search_duckduckgo(spec.company_name, spec.division_name)
            self._apply_enrichment(spec, search_contact)
            self._normalize_location_fields(spec)

    def _update_location_stats(self, spec: Spec):
        self.location_stats["processed_specs"] += 1
        if spec.address:
            self.location_stats["with_address"] += 1
        if spec.city:
            self.location_stats["with_city"] += 1
        if spec.state:
            self.location_stats["with_state"] += 1
        if spec.zip_code:
            self.location_stats["with_zip"] += 1

    def _parse_contact_block(self, spec: Spec, block):
        """Parse a contact/address HTML block into spec fields."""
        html_str = re.sub(r'<br\s*/?>', '\n', str(block), flags=re.IGNORECASE)
        plain    = re.sub(r'<[^>]+>', ' ', html_str)
        plain    = re.sub(r'[ \t]+', ' ', plain)

        # Email from mailto
        mailto = block.find('a', href=re.compile(r'^mailto:', re.IGNORECASE))
        if mailto and not spec.email:
            email = re.sub(r'^mailto:', '', mailto.get('href', ''), flags=re.IGNORECASE).strip()
            if email and '@' in email and not any(
                d in email.lower() for d in ['caddetails', 'noreply', 'donotreply']
            ):
                spec.email = email

        # Website from links
        if not spec.website:
            for a in block.find_all('a', href=re.compile(r'^https?://')):
                href = a.get('href', '')
                dm = re.search(r'https?://(?:www\.)?([a-zA-Z0-9.-]+)', href)
                if dm and dm.group(1).lower() not in EXCLUDED_DOMAINS:
                    if not any(ext in href.lower() for ext in ['.js', '.css', '.png', '.jpg', '.gif']):
                        spec.website = href.rstrip('/')
                        break

        address_lines: List[str] = []
        city_found = False

        for line in (l.strip() for l in plain.split('\n') if l.strip()):
            # Phone
            if not spec.phone:
                pm = re.search(
                    r'(?:tel|phone|ph)[^:]{0,10}:\s*'
                    r'(?:\+?1[-.\s]?)?\(?(\d{3})\)?[-.\s](\d{3})[-.\s](\d{4})',
                    line, re.IGNORECASE
                ) or re.search(r'\(?(\d{3})\)?[-.\s](\d{3})[-.\s](\d{4})', line)
                if pm:
                    spec.phone = f"({pm.group(1)}) {pm.group(2)}-{pm.group(3)}"
                    continue

            # Fax
            if not spec.fax:
                fm = re.search(
                    r'fax[^:]{0,5}:\s*(?:\+?1[-.\s]?)?\(?(\d{3})\)?[-.\s](\d{3})[-.\s](\d{4})',
                    line, re.IGNORECASE
                )
                if fm:
                    spec.fax = f"({fm.group(1)}) {fm.group(2)}-{fm.group(3)}"
                    continue

            # US City, ST XXXXX
            if not city_found:
                csz = re.match(
                    r'^([A-Za-z][A-Za-z\s.]+?),\s*([A-Z]{2})\s+(\d{5}(?:-\d{4})?)$', line
                )
                if csz:
                    spec.city     = csz.group(1).strip()
                    spec.state    = STATE_ABBREV_TO_FULL.get(csz.group(2), csz.group(2))
                    spec.zip_code = csz.group(3)
                    city_found    = True
                    continue

                # Canadian postal code
                csz_ca = re.match(
                    r'^([A-Za-z][A-Za-z\s.]+?),\s*([A-Z]{2})\s+([A-Z]\d[A-Z]\s*\d[A-Z]\d)$', line
                )
                if csz_ca:
                    spec.city     = csz_ca.group(1).strip()
                    spec.state    = STATE_ABBREV_TO_FULL.get(csz_ca.group(2), csz_ca.group(2))
                    spec.zip_code = csz_ca.group(3)
                    city_found    = True
                    continue

            # Skip noise
            if any(kw in line.lower() for kw in [
                'download', 'view spec', 'request', 'contact us', 'visit website',
                'caddetails', 'back to', 'share', 'print',
            ]):
                continue

            if not city_found and 3 < len(line) < 120:
                address_lines.append(line)

        if address_lines:
            # Drop first line if it duplicates the company name
            if (spec.company_name
                    and address_lines
                    and address_lines[0].lower().strip('.,') == spec.company_name.lower().strip('.,')
            ):
                address_lines = address_lines[1:]
            spec.address = ', '.join(address_lines)

    def _extract_schema_contact(self, spec: Spec, soup: BeautifulSoup):
        """Extract contact info from JSON-LD structured data or itemprop microdata."""

        # JSON-LD
        for script in soup.find_all('script', type='application/ld+json'):
            try:
                data = json.loads(script.string or '{}')
                # Unwrap @graph arrays
                if isinstance(data, dict) and '@graph' in data:
                    for item in data['@graph']:
                        if item.get('@type') in (
                            'Organization', 'LocalBusiness', 'Corporation', 'Company'
                        ):
                            data = item
                            break
                if isinstance(data, list):
                    data = next(
                        (x for x in data if x.get('@type') in (
                            'Organization', 'LocalBusiness', 'Corporation'
                        )), data[0] if data else {}
                    )

                t = data.get('@type', '')
                if t not in ('Organization', 'LocalBusiness', 'Corporation', 'Company'):
                    continue

                if not spec.company_name:
                    spec.company_name = data.get('name', spec.company_name)
                if not spec.website:
                    spec.website = data.get('url', '').rstrip('/')
                if not spec.phone:
                    spec.phone = self._normalize_phone(data.get('telephone', ''))
                if not spec.email:
                    spec.email = data.get('email', '')

                addr = data.get('address', {})
                if isinstance(addr, dict):
                    if not spec.address:
                        spec.address = addr.get('streetAddress', '')
                    if not spec.city:
                        spec.city = addr.get('addressLocality', '')
                    if not spec.state:
                        raw = addr.get('addressRegion', '')
                        spec.state = STATE_ABBREV_TO_FULL.get(raw, raw)
                    if not spec.zip_code:
                        spec.zip_code = addr.get('postalCode', '')
                break
            except (json.JSONDecodeError, AttributeError, TypeError):
                continue

        # itemprop microdata
        _itemprop_map = [
            ('streetAddress',   'address'),
            ('addressLocality', 'city'),
            ('addressRegion',   'state'),
            ('postalCode',      'zip_code'),
            ('telephone',       'phone'),
            ('email',           'email'),
        ]
        for prop, attr in _itemprop_map:
            if not getattr(spec, attr):
                el = soup.find(attrs={'itemprop': prop})
                if el:
                    val = el.get_text(strip=True)
                    if attr == 'phone':
                        val = self._normalize_phone(val)
                    elif attr == 'state':
                        val = STATE_ABBREV_TO_FULL.get(val, val)
                    setattr(spec, attr, val)

    def _extract_contact_regex_fallback(self, spec: Spec, html: str):
        """Regex-based last-resort extraction from raw HTML."""
        # Phone
        if not spec.phone:
            pm = re.search(
                r'(?:phone|tel|call)[^:]{0,15}:\s*'
                r'(?:\+?1[-.\s]?)?\(?(\d{3})\)?[-.\s](\d{3})[-.\s](\d{4})',
                html, re.IGNORECASE
            ) or re.search(r'\(?(\d{3})\)?[-.\s](\d{3})[-.\s](\d{4})', html)
            if pm:
                spec.phone = f"({pm.group(1)}) {pm.group(2)}-{pm.group(3)}"

        # Fax
        if not spec.fax:
            fm = re.search(
                r'fax[^:]{0,10}:\s*(?:\+?1[-.\s]?)?\(?(\d{3})\)?[-.\s](\d{3})[-.\s](\d{4})',
                html, re.IGNORECASE
            )
            if fm:
                spec.fax = f"({fm.group(1)}) {fm.group(2)}-{fm.group(3)}"

        # Email
        if not spec.email:
            for email in re.findall(r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}', html):
                if not any(d in email.lower() for d in ['caddetails', 'noreply', 'donotreply', 'example']):
                    spec.email = email
                    break

        # Website
        if not spec.website:
            for href in re.findall(r'href="(https?://[^"]+)"', html):
                dm = re.search(r'https?://(?:www\.)?([a-zA-Z0-9.-]+)', href)
                if dm and dm.group(1).lower() not in EXCLUDED_DOMAINS:
                    if not any(ext in href.lower() for ext in ['.js', '.css', '.png', '.jpg', '.gif', '.ico']):
                        spec.website = href.rstrip('/')
                        break

        # Address (US pattern: "123 Main St, City, ST XXXXX")
        if not spec.address:
            am = re.search(
                r'(\d+\s+[A-Za-z][^,\n]{3,60}?),\s*'
                r'([A-Za-z][A-Za-z\s.]+?),\s*([A-Z]{2})\s+(\d{5}(?:-\d{4})?)',
                html
            )
            if am:
                spec.address  = am.group(1).strip()
                spec.city     = am.group(2).strip()
                spec.state    = STATE_ABBREV_TO_FULL.get(am.group(3), am.group(3))
                spec.zip_code = am.group(4)

    def _extract_spec_metadata(self, spec: Spec, soup: BeautifulSoup, html: str):
        """Extract CSI code, category, and description from the detail page."""
        if not spec.csi_code:
            cm = re.search(
                r'(?:csi|masterformat|section)[^:]{0,15}:\s*'
                r'(\d{2}\s+\d{2}\s+\d{2}(?:\.\d+)?)',
                html, re.IGNORECASE
            )
            if cm:
                spec.csi_code = cm.group(1).strip()

        if not spec.category:
            cat = re.search(r'category["\s:]+([^"<\n,]{3,60})', html, re.IGNORECASE)
            if cat:
                spec.category = cat.group(1).strip().rstrip('.,;')

        if not spec.description:
            for attr_name, attr_val in [('name', 'description'), ('property', 'og:description')]:
                el = soup.find('meta', attrs={attr_name: attr_val})
                if el:
                    spec.description = el.get('content', '')[:500]
                    break

    def _extract_download_types(self, spec: Spec, html: str):
        """Detect available download file types from the detail page HTML."""
        hl = html.lower()
        if not spec.has_cad:
            spec.has_cad = bool(re.search(r'\.dwg|\.dxf|autocad|\bcad\s*drawing|\bcad\s*detail', hl))
        if not spec.has_bim:
            spec.has_bim = bool(re.search(r'\.rfa|\.rvt|revit|\bbim\s*object|\bbim\s*model', hl))
        if not spec.has_pdf:
            spec.has_pdf = bool(re.search(r'\.pdf\b|pdf\s*download|download.*\.pdf', hl))
        if not spec.has_doc:
            spec.has_doc = bool(re.search(r'\.doc\b|\.docx\b|word\s*document', hl))

        spec.has_spec_doc = spec.has_pdf or spec.has_doc
        if not spec.spec_doc_type:
            if spec.has_pdf and spec.has_doc:
                spec.spec_doc_type = "PDF + DOC"
            elif spec.has_pdf:
                spec.spec_doc_type = "PDF"
            elif spec.has_doc:
                spec.spec_doc_type = "DOC"

    # ── Internet search enrichment ─────────────────────────────────────────────

    def _enrich_from_internet(self, spec: Spec):
        """Use DuckDuckGo + company website to fill in missing contact fields."""
        name = spec.company_name
        if not name or len(name) < 3:
            return

        # Check in-memory cache
        if name in self._company_search_cache:
            self._apply_enrichment(spec, self._company_search_cache[name])
            return

        logger.debug(f"  Internet enrichment for: {name}")
        contact: Dict = {}

        # Layer 1: scrape the company's own website (if we already have it)
        if spec.website:
            wc = self._fetch_company_website_contact(spec.website, name)
            contact.update({k: v for k, v in wc.items() if v})

        # Layer 2: DuckDuckGo search to find or confirm the website
        if not contact.get('address') or not contact.get('email'):
            ddg_contact = self._search_duckduckgo(name, spec.division_name)
            for k, v in ddg_contact.items():
                if v and not contact.get(k):
                    contact[k] = v

        self._company_search_cache[name] = contact
        self._apply_enrichment(spec, contact)

        if contact:
            spec.search_enriched = True
            filled = [k for k, v in contact.items() if v]
            logger.debug(f"  Enriched fields: {filled}")

    def _apply_enrichment(self, spec: Spec, contact: Dict):
        """Merge enrichment data into spec — only fills blank fields."""
        for field_name in ('address', 'city', 'state', 'zip_code', 'phone', 'fax', 'email', 'website'):
            if not getattr(spec, field_name) and contact.get(field_name):
                setattr(spec, field_name, contact[field_name])
        self._normalize_location_fields(spec)

    def _search_duckduckgo(self, company_name: str, context: str = "") -> Dict:
        """POST a query to DuckDuckGo HTML search and parse company contact info.

        DuckDuckGo's html.duckduckgo.com endpoint requires no API key and
        returns standard HTML results.
        """
        query_parts = [f'"{company_name}"']
        if context:
            query_parts.append(context)
        query_parts.extend(['manufacturer', 'contact', 'address'])
        query = ' '.join(query_parts)

        contact: Dict = {}
        result_urls: List[str] = []

        # ── DuckDuckGo ────────────────────────────────────────────────────────
        try:
            time.sleep(SEARCH_DELAY)
            resp = self.search_session.post(
                "https://html.duckduckgo.com/html/",
                data={'q': query, 'b': '', 'kl': ''},
                headers={**HEADERS, 'Referer': 'https://duckduckgo.com/'},
                timeout=REQUEST_TIMEOUT,
            )
            resp.raise_for_status()
            search_soup = BeautifulSoup(resp.text, 'html.parser')

            for a in search_soup.find_all('a', href=re.compile(r'^https?://')):
                href = a.get('href', '')
                dm = re.search(r'https?://(?:www\.)?([a-zA-Z0-9.-]+)', href)
                if dm and dm.group(1).lower() not in EXCLUDED_DOMAINS:
                    result_urls.append(href)
                    if len(result_urls) >= 15:
                        break

            for a in search_soup.find_all('a', href=re.compile(r'/l/\?uddg=')):
                raw = a.get('href', '')
                decoded = urllib.parse.unquote(raw.split('uddg=')[-1].split('&')[0])
                dm = re.search(r'https?://(?:www\.)?([a-zA-Z0-9.-]+)', decoded)
                if dm and dm.group(1).lower() not in EXCLUDED_DOMAINS:
                    if decoded not in result_urls:
                        result_urls.append(decoded)
                    if len(result_urls) >= 15:
                        break

        except Exception as exc:
            logger.debug(f"DuckDuckGo search failed for '{company_name}': {exc}")

        # ── Bing fallback (if DDG returned nothing) ───────────────────────────
        if not result_urls:
            try:
                time.sleep(SEARCH_DELAY)
                bing_resp = self.search_session.get(
                    "https://www.bing.com/search",
                    params={'q': query},
                    headers={**HEADERS, 'Referer': 'https://www.bing.com/'},
                    timeout=REQUEST_TIMEOUT,
                )
                bing_soup = BeautifulSoup(bing_resp.text, 'html.parser')
                for a in bing_soup.find_all('a', href=re.compile(r'^https?://')):
                    href = a.get('href', '')
                    dm = re.search(r'https?://(?:www\.)?([a-zA-Z0-9.-]+)', href)
                    if dm and dm.group(1).lower() not in EXCLUDED_DOMAINS:
                        if href not in result_urls:
                            result_urls.append(href)
                        if len(result_urls) >= 15:
                            break
            except Exception as exc:
                logger.debug(f"Bing search failed for '{company_name}': {exc}")

        company_site = self._identify_company_website(result_urls, company_name)
        if company_site:
            contact['website'] = company_site
            wc = self._fetch_company_website_contact(company_site, company_name)
            for k, v in wc.items():
                if v and not contact.get(k):
                    contact[k] = v

        return contact

    def _identify_company_website(self, urls: List[str], company_name: str) -> Optional[str]:
        """Score a list of URLs and return the most likely official company website."""
        if not urls:
            return None

        company_words = set(re.findall(r'[a-z]+', company_name.lower()))
        company_words -= {'inc', 'llc', 'ltd', 'corp', 'company', 'co', 'the', 'and', 'of', 'group'}
        if not company_words:
            company_words = set(re.findall(r'[a-z]+', company_name.lower()))

        best_url, best_score = None, -1
        for url in urls[:10]:
            dm = re.search(r'https?://(?:www\.)?([a-zA-Z0-9.-]+)', url)
            if not dm:
                continue
            domain = dm.group(1).lower()
            if any(ex in domain for ex in EXCLUDED_DOMAINS):
                continue

            domain_stem = domain.split('.')[0]
            overlap = len(company_words & set(re.findall(r'[a-z]+', domain_stem)))
            path = urllib.parse.urlparse(url).path.lower()
            aggregator_penalty = -2 if any(
                bad in path for bad in ['/directory', '/companies', '/listing', '/profiles']
            ) else 0
            query_penalty = -1 if urllib.parse.urlparse(url).query else 0
            tld_bonus = 0.5 if domain.endswith('.com') else 0.0
            exact_stem_bonus = 1.5 if any(word == domain_stem for word in company_words) else 0
            score = overlap + tld_bonus + exact_stem_bonus + aggregator_penalty + query_penalty

            if score > best_score:
                best_score = score
                best_url = url.split('?')[0].rstrip('/')

        return best_url if best_score >= 1 else None

    def _fetch_company_website_contact(self, website: str, company_name: str = "") -> Dict:
        """Scrape the company website for contact info.

        Extraction order per page:
          1. JSON-LD schema.org (Organisation / LocalBusiness) — most reliable
          2. itemprop microdata
          3. <address> HTML tag parsing
          4. Footer extraction
          5. mailto link for email
          6. Regex phone
          7. Regex fax
          8. Regex address
        """
        if website in self._company_website_cache:
            return self._company_website_cache[website]

        result: Dict = {}
        base = website.rstrip('/')
        pages = [
            f"{base}/contact",
            f"{base}/contact-us",
            f"{base}/locations",
            f"{base}/our-locations",
            f"{base}/find-us",
            base,
            f"{base}/about",
            f"{base}/about-us",
            f"{base}/company",
        ]

        for page_url in pages:
            try:
                time.sleep(1.0)
                soup = self._make_request(page_url)
                if not soup:
                    continue

                # ── 1. JSON-LD schema.org ─────────────────────────────────────
                for script in soup.find_all('script', type='application/ld+json'):
                    try:
                        data = json.loads(script.string or '{}')
                        # Unwrap @graph arrays
                        if isinstance(data, dict) and '@graph' in data:
                            items = data['@graph']
                        elif isinstance(data, list):
                            items = data
                        else:
                            items = [data]

                        for item in items:
                            if not isinstance(item, dict):
                                continue
                            t = item.get('@type', '')
                            if t not in ('Organization', 'LocalBusiness', 'Corporation',
                                         'Store', 'Company', 'ProfessionalService'):
                                continue

                            if not result.get('phone'):
                                raw_phone = item.get('telephone', '')
                                if raw_phone:
                                    result['phone'] = self._normalize_phone(raw_phone)

                            if not result.get('fax'):
                                raw_fax = item.get('faxNumber', '')
                                if raw_fax:
                                    result['fax'] = self._normalize_phone(raw_fax)

                            if not result.get('email'):
                                result['email'] = item.get('email', '')

                            addr = item.get('address', {})
                            if isinstance(addr, dict) and not result.get('address'):
                                result['address']  = addr.get('streetAddress', '')
                                result['city']     = addr.get('addressLocality', '')
                                raw_region = addr.get('addressRegion', '')
                                result['state']    = STATE_ABBREV_TO_FULL.get(raw_region, raw_region)
                                result['zip_code'] = addr.get('postalCode', '')
                    except (json.JSONDecodeError, AttributeError):
                        continue

                # ── 2. itemprop microdata ─────────────────────────────────────
                if not result.get('address'):
                    for prop, key in [
                        ('streetAddress',   'address'),
                        ('addressLocality', 'city'),
                        ('addressRegion',   'state'),
                        ('postalCode',      'zip_code'),
                        ('telephone',       'phone'),
                        ('faxNumber',       'fax'),
                        ('email',           'email'),
                    ]:
                        if not result.get(key):
                            el = soup.find(attrs={'itemprop': prop})
                            if el:
                                val = el.get_text(strip=True)
                                if key == 'phone':
                                    val = self._normalize_phone(val)
                                elif key == 'state':
                                    val = STATE_ABBREV_TO_FULL.get(val, val)
                                result[key] = val

                page_text = soup.get_text(' ', strip=True)

                # ── 3. <address> HTML tag (common on contact/about pages) ─────
                if not result.get('address'):
                    for addr_tag in soup.find_all('address'):
                        addr_html = str(addr_tag)
                        addr_html = re.sub(r'<br\s*/?\s*>', '\n', addr_html, flags=re.IGNORECASE)
                        addr_text = re.sub(r'<[^>]+>', ' ', addr_html)
                        lines = [l.strip() for l in addr_text.splitlines() if l.strip()]

                        for line in lines:
                            if not result.get('phone'):
                                pm = re.search(r'(?:tel|ph|phone)?[:\s]*'
                                               r'(?:\+?1[-.\s]?)?\(?(\d{3})\)?[-.\s](\d{3})[-.\s](\d{4})',
                                               line, re.IGNORECASE)
                                if pm:
                                    result['phone'] = f"({pm.group(1)}) {pm.group(2)}-{pm.group(3)}"
                            if not result.get('fax'):
                                fm = re.search(r'fax[^:]{0,10}:\s*'
                                               r'(?:\+?1[-.\s]?)?\(?(\d{3})\)?[-.\s](\d{3})[-.\s](\d{4})',
                                               line, re.IGNORECASE)
                                if fm:
                                    result['fax'] = f"({fm.group(1)}) {fm.group(2)}-{fm.group(3)}"
                            if not result.get('email') and '@' in line:
                                em = re.search(r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}', line)
                                if em and not any(d in em.group().lower()
                                                  for d in ['noreply', 'donotreply', 'example']):
                                    result['email'] = em.group()

                        # Try city/state/zip from the last address-like line
                        if not result.get('address'):
                            am = re.search(
                                r'(\d+\s+[A-Za-z][^,\n]{3,60}?),\s*'
                                r'([A-Za-z][A-Za-z\s.]{1,40}?),?\s*([A-Z]{2})\s+(\d{5}(?:-\d{4})?)',
                                addr_text
                            )
                            if am:
                                result['address']  = am.group(1).strip()
                                result['city']     = am.group(2).strip()
                                result['state']    = STATE_ABBREV_TO_FULL.get(am.group(3), am.group(3))
                                result['zip_code'] = am.group(4)
                        if result.get('address'):
                            break

                # ── 4. Footer extraction (addresses very commonly in footers) ─
                if not result.get('address'):
                    footer = soup.find('footer') or soup.find(
                        attrs={'class': re.compile(r'footer', re.I)}
                    )
                    if footer:
                        for tag in footer.find_all(['script', 'style', 'nav']):
                            tag.decompose()
                        footer_text = footer.get_text(' ', strip=True)
                        am = re.search(
                            r'(\d+\s+[A-Za-z][^,\n]{3,60}?),\s*'
                            r'([A-Za-z][A-Za-z\s.]{1,40}?),?\s*([A-Z]{2})\s+(\d{5}(?:-\d{4})?)',
                            footer_text
                        )
                        if am:
                            result['address']  = am.group(1).strip()
                            result['city']     = am.group(2).strip()
                            result['state']    = STATE_ABBREV_TO_FULL.get(am.group(3), am.group(3))
                            result['zip_code'] = am.group(4)
                        if not result.get('email'):
                            em = re.search(
                                r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}', footer_text
                            )
                            if em and not any(d in em.group().lower()
                                              for d in ['noreply', 'donotreply', 'example']):
                                result['email'] = em.group()

                # ── 5. mailto link ────────────────────────────────────────────
                if not result.get('email'):
                    ml = soup.find('a', href=re.compile(r'^mailto:', re.IGNORECASE))
                    if ml:
                        email = re.sub(r'^mailto:', '', ml.get('href', ''), flags=re.IGNORECASE).strip()
                        if email and '@' in email and not any(
                            d in email.lower() for d in ['noreply', 'donotreply', 'example']
                        ):
                            result['email'] = email

                # ── 6. Regex phone ────────────────────────────────────────────
                if not result.get('phone'):
                    pm = re.search(
                        r'(?:phone|tel|call)[^:]{0,15}:\s*'
                        r'(?:\+?1[-.\s]?)?\(?(\d{3})\)?[-.\s](\d{3})[-.\s](\d{4})',
                        page_text, re.IGNORECASE
                    ) or re.search(r'\(?(\d{3})\)?[-.\s](\d{3})[-.\s](\d{4})', page_text)
                    if pm:
                        result['phone'] = f"({pm.group(1)}) {pm.group(2)}-{pm.group(3)}"

                # ── 7. Regex fax ──────────────────────────────────────────────
                if not result.get('fax'):
                    fm = re.search(
                        r'fax[^:]{0,15}:\s*(?:\+?1[-.\s]?)?\(?(\d{3})\)?[-.\s](\d{3})[-.\s](\d{4})',
                        page_text, re.IGNORECASE
                    )
                    if fm:
                        result['fax'] = f"({fm.group(1)}) {fm.group(2)}-{fm.group(3)}"

                # ── 8. Regex address (City, ST XXXXX pattern) ─────────────────
                if not result.get('address'):
                    am = re.search(
                        r'(\d+\s+[A-Za-z][^,\n]{3,60}?),\s*'
                        r'([A-Za-z][A-Za-z\s.]+?),\s*([A-Z]{2})\s+(\d{5}(?:-\d{4})?)',
                        page_text
                    )
                    if am:
                        result['address']  = am.group(1).strip()
                        result['city']     = am.group(2).strip()
                        result['state']    = STATE_ABBREV_TO_FULL.get(am.group(3), am.group(3))
                        result['zip_code'] = am.group(4)

                # Stop early if we have all key fields
                if result.get('address') and result.get('phone') and result.get('email'):
                    break

            except Exception as exc:
                logger.debug(f"Error fetching {page_url}: {exc}")
                continue

        self._company_website_cache[website] = result
        return result

    def _record_needs_reprocess(self, spec: Spec) -> bool:
        """True when a record should be revisited for location completeness."""
        return not self._has_complete_location_data(spec)

    def _run_missing_location_retry(self, divisions_to_process: List[Division]):
        """Retry location enrichment for specs still missing location fields."""
        retry_targets: List[Spec] = []
        for div in divisions_to_process:
            for spec in div.specs:
                if self._record_needs_reprocess(spec):
                    retry_targets.append(spec)

        if not retry_targets:
            return

        logger.info(f"Retrying missing location fields for {len(retry_targets):,} specs...")
        for spec in retry_targets:
            before = self._has_complete_location_data(spec)
            self.location_stats["retry_attempts"] += 1
            self._attempt_location_recovery(spec)
            self._normalize_location_fields(spec)
            if not before and self._has_complete_location_data(spec):
                self.location_stats["retry_recovered_location"] += 1

    def _log_location_quality_summary(self):
        total = self.location_stats["processed_specs"]
        if total <= 0:
            return

        def pct(count: int) -> float:
            return (count / total) * 100

        logger.info("=" * 62)
        logger.info("LOCATION DATA QUALITY SUMMARY")
        logger.info(f"Processed specs        : {total:,}")
        logger.info(f"With address           : {self.location_stats['with_address']:,} ({pct(self.location_stats['with_address']):.1f}%)")
        logger.info(f"With city              : {self.location_stats['with_city']:,} ({pct(self.location_stats['with_city']):.1f}%)")
        logger.info(f"With state             : {self.location_stats['with_state']:,} ({pct(self.location_stats['with_state']):.1f}%)")
        logger.info(f"With ZIP/postal        : {self.location_stats['with_zip']:,} ({pct(self.location_stats['with_zip']):.1f}%)")
        logger.info(f"Enrichment attempts    : {self.location_stats['enrichment_attempts']:,}")
        logger.info(f"Recovered by enrichment: {self.location_stats['enrichment_recovered_location']:,}")
        logger.info(f"Retry attempts         : {self.location_stats['retry_attempts']:,}")
        logger.info(f"Recovered by retry     : {self.location_stats['retry_recovered_location']:,}")
        logger.info("=" * 62)

    # ── Utilities ──────────────────────────────────────────────────────────────

    def _normalize_phone(self, raw: str) -> str:
        """Normalise a phone string to (XXX) XXX-XXXX."""
        if not raw:
            return ""
        digits = re.sub(r'\D', '', raw)
        if len(digits) == 11 and digits.startswith('1'):
            digits = digits[1:]
        return f"({digits[:3]}) {digits[3:6]}-{digits[6:]}" if len(digits) == 10 else raw.strip()

    # ── Checkpoint / resume ────────────────────────────────────────────────────

    def _save_checkpoint(self):
        """Serialise current progress to JSON."""
        data = {
            "timestamp":      datetime.now().isoformat(),
            "specs_scraped":  self.specs_scraped_count,
            "divisions":      [],
        }
        for div in self.divisions:
            div_entry = {
                "code": div.code, "name": div.name,
                "url": div.url, "item_count": div.item_count,
                "specs": [],
            }
            for s in div.specs:
                div_entry["specs"].append({
                    "name": s.name, "url": s.url,
                    "company_name": s.company_name, "company_id": s.company_id,
                    "address": s.address, "city": s.city, "state": s.state,
                    "zip_code": s.zip_code, "phone": s.phone, "fax": s.fax,
                    "email": s.email, "website": s.website,
                    "division_code": s.division_code, "division_name": s.division_name,
                    "csi_code": s.csi_code, "category": s.category,
                    "description": s.description,
                    "has_spec_doc": s.has_spec_doc, "has_cad": s.has_cad,
                    "has_bim": s.has_bim, "has_pdf": s.has_pdf, "has_doc": s.has_doc,
                    "spec_doc_type": s.spec_doc_type, "search_enriched": s.search_enriched,
                })
            data["divisions"].append(div_entry)

        try:
            with open(CHECKPOINT_FILE, 'w', encoding='utf-8') as f:
                json.dump(data, f, indent=2, ensure_ascii=False)
            logger.info(f"Checkpoint saved: {self.specs_scraped_count} specs")
        except Exception as exc:
            logger.error(f"Failed to save checkpoint: {exc}")

    def _load_checkpoint(self) -> Optional[dict]:
        if not os.path.exists(CHECKPOINT_FILE):
            return None
        try:
            with open(CHECKPOINT_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
            logger.info(
                f"Loaded checkpoint ({data['timestamp']}): "
                f"{data['specs_scraped']} specs previously scraped"
            )
            return data
        except Exception as exc:
            logger.error(f"Failed to load checkpoint: {exc}")
            return None

    def _restore_from_checkpoint(self, ckpt: dict):
        self.specs_scraped_count = ckpt.get('specs_scraped', 0)
        self.divisions = []
        for dd in ckpt.get('divisions', []):
            div = Division(code=dd['code'], name=dd['name'],
                           url=dd['url'], item_count=dd.get('item_count', 0))
            for sd in dd.get('specs', []):
                div.specs.append(Spec(
                    name=sd['name'], url=sd['url'],
                    company_name=sd.get('company_name', ''),
                    company_id=sd.get('company_id', ''),
                    address=sd.get('address', ''), city=sd.get('city', ''),
                    state=sd.get('state', ''), zip_code=sd.get('zip_code', ''),
                    phone=sd.get('phone', ''), fax=sd.get('fax', ''),
                    email=sd.get('email', ''), website=sd.get('website', ''),
                    division_code=sd.get('division_code', div.code),
                    division_name=sd.get('division_name', div.name),
                    csi_code=sd.get('csi_code', ''), category=sd.get('category', ''),
                    description=sd.get('description', ''),
                    has_spec_doc=sd.get('has_spec_doc', False),
                    has_cad=sd.get('has_cad', False), has_bim=sd.get('has_bim', False),
                    has_pdf=sd.get('has_pdf', False), has_doc=sd.get('has_doc', False),
                    spec_doc_type=sd.get('spec_doc_type', ''),
                    search_enriched=sd.get('search_enriched', False),
                ))
            self.divisions.append(div)
        logger.info(f"Restored {len(self.divisions)} divisions from checkpoint")

    def _maybe_save_checkpoint(self):
        if self.specs_scraped_count % CHECKPOINT_INTERVAL == 0:
            self._save_checkpoint()

    def clear_checkpoint(self):
        if os.path.exists(CHECKPOINT_FILE):
            os.remove(CHECKPOINT_FILE)
            logger.info("Checkpoint cleared")

    def _save_partial_excel(self):
        try:
            self.export_to_excel(PARTIAL_SAVE_FILE)
            logger.info(f"Partial data saved to {PARTIAL_SAVE_FILE}")
        except Exception as exc:
            logger.error(f"Failed to save partial Excel: {exc}")

    # ── Excel export ───────────────────────────────────────────────────────────

    def export_to_excel(self, filename: str = OUTPUT_FILE) -> str:
        """Export all scraped data to an Excel workbook."""
        logger.info(f"Exporting data to {filename}")

        wb = Workbook()
        ws = wb.active
        ws.title = "CADdetails Data"

        headers = [
            "Division Code", "Division Name", "CSI Code", "Category",
            "Company Name", "Spec / Product Name",
            "Address", "City", "State", "ZIP",
            "Phone", "Fax", "Email", "Website",
            "Has Spec Doc", "Has CAD", "Has BIM", "Has PDF", "Has DOC",
            "Spec Doc Type", "Search Enriched",
            "Description", "Spec URL", "Source",
        ]

        hdr_font   = Font(bold=True)
        thin_border = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'),  bottom=Side(style='thin'),
        )

        for col, hdr in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=hdr)
            cell.font   = hdr_font
            cell.border = thin_border

        row = 2
        for div in self.divisions:
            for spec in div.specs:
                values = [
                    spec.division_code, spec.division_name, spec.csi_code, spec.category,
                    spec.company_name, spec.name,
                    spec.address, spec.city, spec.state, spec.zip_code,
                    spec.phone, spec.fax, spec.email, spec.website,
                    "Yes" if spec.has_spec_doc else "No",
                    "Yes" if spec.has_cad      else "No",
                    "Yes" if spec.has_bim      else "No",
                    "Yes" if spec.has_pdf      else "No",
                    "Yes" if spec.has_doc      else "No",
                    spec.spec_doc_type,
                    "Yes" if spec.search_enriched else "No",
                    spec.description[:200] if spec.description else "",
                    spec.url, "CADdetails",
                ]
                for col, val in enumerate(values, 1):
                    ws.cell(row=row, column=col, value=val)
                row += 1

        col_widths = {
            'A': 15, 'B': 40, 'C': 15, 'D': 35,
            'E': 40, 'F': 55, 'G': 40, 'H': 22,
            'I': 22, 'J': 12, 'K': 18, 'L': 18,
            'M': 32, 'N': 42, 'O': 14, 'P': 12,
            'Q': 12, 'R': 12, 'S': 12, 'T': 16,
            'U': 16, 'V': 55, 'W': 60, 'X': 12,
        }
        for col_letter, width in col_widths.items():
            ws.column_dimensions[col_letter].width = width

        try:
            wb.save(filename)
            logger.info(f"Saved: {filename}")
        except PermissionError:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            base, ext = filename.rsplit('.', 1)
            filename = f"{base}_{ts}.{ext}"
            wb.save(filename)
            logger.info(f"File was locked — saved to {filename}")

        return filename

    # ── Orchestration ──────────────────────────────────────────────────────────

    def scrape_all(self, max_divisions: int = None,
                   max_specs_per_division: int = None,
                   resume: bool = False):
        """
        Full scrape pipeline:
          1. Collect CSI divisions from sidebar
          2. For each division, collect spec cards (with pagination)
          3. Visit each spec detail page and extract company contact info
          4. Optionally enrich via DuckDuckGo + company website
        """
        logger.info("=" * 62)
        logger.info("STARTING CADDETAILS SCRAPER")
        logger.info(f"Source     : {SPECS_URL}")
        logger.info(f"Enrichment : {'ON (DuckDuckGo)' if self.use_search_enrichment else 'OFF'}")
        logger.info("=" * 62)

        scraped_urls: set = set()

        if resume:
            ckpt = self._load_checkpoint()
            if ckpt:
                self._restore_from_checkpoint(ckpt)
                for div in self.divisions:
                    for spec in div.specs:
                        complete_contact = bool(spec.phone and spec.website and spec.address and spec.city and spec.state and spec.zip_code)
                        if complete_contact and not (self.reprocess_missing_location and self._record_needs_reprocess(spec)):
                            scraped_urls.add(spec.url)
                logger.info(f"Resuming — {len(scraped_urls)} specs already done")

        try:
            # ── Step 1: divisions ──────────────────────────────────────────────
            if not self.divisions:
                self.scrape_divisions()

            if not self.divisions:
                logger.error("No divisions found — aborting.")
                return self.divisions

            divisions_to_process = self.divisions[:max_divisions] if max_divisions else self.divisions

            # ── Step 2: spec cards ─────────────────────────────────────────────
            logger.info(f"Collecting spec cards from {len(divisions_to_process)} division(s)…")
            for i, div in enumerate(divisions_to_process, 1):
                if self.interrupted:
                    break
                if not div.specs:
                    logger.info(f"[{i}/{len(divisions_to_process)}] {div.code} - {div.name}")
                    self.scrape_division_specs(div)

            total_to_scrape = sum(
                len(d.specs[:max_specs_per_division] if max_specs_per_division else d.specs)
                for d in divisions_to_process
            ) - len(scraped_urls)

            logger.info(f"Total spec detail pages to scrape: {total_to_scrape:,}")
            self.progress.start(total_to_scrape)

            # ── Step 3: detail pages ───────────────────────────────────────────
            for div_idx, div in enumerate(divisions_to_process):
                if self.interrupted:
                    break

                specs_to_do = (
                    div.specs[:max_specs_per_division]
                    if max_specs_per_division else div.specs
                )
                logger.info(
                    f"\n[{div_idx+1}/{len(divisions_to_process)}] "
                    f"{div.code} - {div.name}  ({len(specs_to_do)} specs)"
                )

                for spec in specs_to_do:
                    if spec.url in scraped_urls or self.interrupted:
                        continue

                    self.scrape_spec_details(spec)
                    self.specs_scraped_count += 1
                    self.progress.update()
                    self._maybe_save_checkpoint()

                    if self.specs_scraped_count % 10 == 0:
                        logger.info(f"  {self.progress.get_status_line()}")

            self._run_missing_location_retry(divisions_to_process)
            self._log_location_quality_summary()

            if not self.interrupted:
                logger.info(f"\nScraping complete! {self.progress.get_status_line()}")
                self._save_checkpoint()

            return self.divisions

        except Exception as exc:
            logger.error(f"Error during scraping: {exc}")
            self._save_checkpoint()
            raise


# ── Entry point ────────────────────────────────────────────────────────────────

def main():
    import argparse

    parser = argparse.ArgumentParser(
        description="CADdetails Website Scraper — caddetails.com/specifications",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
NOTES:
  Selenium Chrome is REQUIRED — caddetails.com returns 403 for plain HTTP requests.
  Internet enrichment (DuckDuckGo + company websites) fills in contact details that
  are not present on the caddetails spec pages.  Disable with --no-enrichment.

EXAMPLES:
  python caddetails_scraper.py
  python caddetails_scraper.py --max-divisions 5
  python caddetails_scraper.py --resume
  python caddetails_scraper.py --resume --reprocess-missing-location
  python caddetails_scraper.py --output CADDETAILS_Data.xlsx --clear-checkpoint
        """,
    )
    parser.add_argument("--max-divisions",  type=int, default=None,
                        help="Limit number of CSI divisions to scrape")
    parser.add_argument("--max-specs",      type=int, default=None,
                        help="Limit number of spec detail pages per division")
    parser.add_argument("--output",         type=str, default=OUTPUT_FILE,
                        help=f"Output Excel file path (default: {OUTPUT_FILE})")
    parser.add_argument("--resume",         action="store_true",
                        help="Resume from the last checkpoint")
    parser.add_argument("--clear-checkpoint", action="store_true",
                        help="Delete existing checkpoint before starting")
    parser.add_argument("--no-enrichment",  action="store_true",
                        help="Skip DuckDuckGo / company-website enrichment (faster)")
    parser.add_argument("--reprocess-missing-location", action="store_true",
                        help="Reprocess rows missing any of address/city/state/zip when resuming")

    args = parser.parse_args()

    scraper = CADDetailsScraper(
        use_search_enrichment=not args.no_enrichment,
        reprocess_missing_location=args.reprocess_missing_location,
    )

    if args.clear_checkpoint:
        scraper.clear_checkpoint()
        print("Checkpoint cleared.")

    print("Starting CADdetails Scraper…")
    print("=" * 58)
    print(f"Source     : {SPECS_URL}")
    print(f"Browser    : undetected-chromedriver (visible — required for Cloudflare bypass)")
    print(f"Enrichment : {'Enabled — DuckDuckGo + company websites' if not args.no_enrichment else 'Disabled'}")
    print(f"Output     : {args.output}")
    if args.resume:
        print("Resume     : Yes")
    print("=" * 58)

    try:
        scraper.scrape_all(
            max_divisions=args.max_divisions,
            max_specs_per_division=args.max_specs,
            resume=args.resume,
        )

        output_path = scraper.export_to_excel(args.output)
        scraper.clear_checkpoint()
        scraper.close()

        total_specs = sum(len(d.specs) for d in scraper.divisions)
        enriched    = sum(1 for d in scraper.divisions for s in d.specs if s.search_enriched)

        print("\n" + "=" * 58)
        print(f"Done! Data saved to : {output_path}")
        print(f"Total divisions     : {len(scraper.divisions)}")
        print(f"Total specs         : {total_specs:,}")
        if not args.no_enrichment and total_specs:
            print(f"Enriched via search : {enriched:,} ({enriched / total_specs * 100:.1f}%)")

    except KeyboardInterrupt:
        print("\n\nInterrupted — progress saved.")
        print("Resume with: python caddetails_scraper.py --resume")
        try:
            scraper.export_to_excel(args.output)
            print(f"Partial data saved to: {args.output}")
        except Exception:
            pass
        scraper.close()

    except Exception as exc:
        print(f"\nFatal error: {exc}")
        print("Progress saved. Resume with: python caddetails_scraper.py --resume")
        try:
            scraper.export_to_excel(args.output)
            print(f"Partial data saved to: {args.output}")
        except Exception:
            pass
        scraper.close()
        raise


if __name__ == "__main__":
    main()
