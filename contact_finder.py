import json
import re
import time
import urllib.parse
import urllib.request
from typing import Callable, Dict, List, Optional, Tuple

import primp
from ddgs import DDGS
from PyQt6.QtCore import QThread, pyqtSignal
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

from database import GSTDatabase

# 10-digit Indian mobile number (starts with 6-9, optional +91 or 0 prefix)
INDIAN_MOBILE_REGEX = re.compile(r"(?<!\d)(?:\+91[\-\s]?|0)?([6-9]\d{9})(?!\d)")
# Virtual / landline numbers commonly shown on IndiaMART / Justdial (e.g. 08044010047, 8044010047)
LANDLINE_REGEX = re.compile(r"(?<!\d)(?:0)?(80\d{8}|[1-9]\d{2,4}[\-\s]?\d{6,8})(?!\d)")
EMAIL_REGEX = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")

DUMMY_NUMBERS = {
    "9999999999",
    "9876543210",
    "8888888888",
    "7777777777",
    "6666666666",
    "1234567890",
}


def extract_indian_phones(text: str) -> List[str]:
    """Extract unique valid 10-digit Indian mobile numbers from text."""
    if not text:
        return []
    cleaned: List[str] = []
    for num in INDIAN_MOBILE_REGEX.findall(text):
        if num in DUMMY_NUMBERS:
            continue
        # Reject numbers with all identical digits
        if len(set(num)) <= 2:
            continue
        cleaned.append(num)
    return list(dict.fromkeys(cleaned))


def extract_emails(text: str) -> List[str]:
    """Extract unique business email addresses from text."""
    if not text:
        return []
    ignored_domains = ("example.com", "sentry.io", "wixpress.com", "indiamart.com", "justdial.com")
    found = []
    for e in EMAIL_REGEX.findall(text):
        low = e.lower()
        if any(low.endswith(dom) for dom in ignored_domains):
            continue
        if low.endswith((".png", ".jpg", ".jpeg", ".webp", ".svg")):
            continue
        found.append(low)
    return list(dict.fromkeys(found))


def search_google_places_api(query: str, api_key: str) -> List[str]:
    """Optional: Query Google Places Text Search + Place Details API."""
    if not api_key or not query:
        return []
    try:
        q = urllib.parse.quote(query)
        url = f"https://maps.googleapis.com/maps/api/place/textsearch/json?query={q}&key={api_key}"
        with urllib.request.urlopen(url, timeout=8) as resp:
            data = json.loads(resp.read().decode("utf-8", errors="replace"))
        results = data.get("results") or []
        if not results:
            return []
        place_id = results[0].get("place_id")
        if not place_id:
            return []
        d_url = (
            f"https://maps.googleapis.com/maps/api/place/details/json"
            f"?place_id={place_id}&fields=formatted_phone_number,international_phone_number&key={api_key}"
        )
        with urllib.request.urlopen(d_url, timeout=8) as resp:
            d_data = json.loads(resp.read().decode("utf-8", errors="replace"))
        res = d_data.get("result") or {}
        phones = []
        for k in ("formatted_phone_number", "international_phone_number"):
            val = res.get(k) or ""
            phones.extend(extract_indian_phones(val))
            if not phones and val.strip():
                phones.append(val.strip())
        return list(dict.fromkeys(phones))
    except Exception:
        return []


def _fetch_page_contacts(url: str) -> Tuple[List[str], List[str]]:
    """Fetch a webpage (e.g. IndiaMART / business site) using primp and extract phones/emails."""
    if not url:
        return [], []
    # Skip domains that aggressively block non-browser scraping
    low_url = url.lower()
    if any(skip in low_url for skip in ("justdial.com", "facebook.com", "instagram.com", "youtube.com")):
        return [], []
    try:
        client = primp.Client(impersonate="chrome_131", timeout=6)
        resp = client.get(url)
        if resp.status_code != 200 or not resp.text:
            return [], []
        html_text = resp.text

        phones: List[str] = []
        # Prioritize explicit tel: links and JSON-LD telephone fields
        tel_matches = re.findall(r'tel:([+\d\-\s]{8,16})', html_text, re.IGNORECASE)
        for tm in tel_matches:
            phones.extend(extract_indian_phones(tm))

        json_tel = re.findall(r'"telephone"\s*:\s*"([^"]+)"', html_text, re.IGNORECASE)
        for jt in json_tel:
            phones.extend(extract_indian_phones(jt))

        if not phones:
            # Strip HTML tags for cleaner regex scan
            visible = re.sub(r"<[^>]+>", " ", html_text)
            phones.extend(extract_indian_phones(visible))

        emails = extract_emails(html_text)
        return list(dict.fromkeys(phones))[:3], emails[:2]
    except Exception:
        return [], []


def search_b2b_and_web(
    trade_name: str,
    legal_name: str,
    city: str,
    pincode: str,
    use_b2b: bool = True,
    use_general: bool = True,
    log_cb: Optional[Callable[[str], None]] = None,
) -> Tuple[List[str], List[str], str]:
    """
    Search IndiaMART, Justdial, TradeIndia, and general web via DDGS + page scan.
    Returns (phones, emails, source_label).
    """
    names_to_try = [trade_name]
    if legal_name and legal_name.upper() != "N/A" and legal_name.lower() != trade_name.lower():
        names_to_try.append(legal_name)

    queries: List[Tuple[str, str]] = []
    primary_name = names_to_try[0]

    if use_b2b:
        if city:
            queries.append((f"{primary_name} {city} site:indiamart.com", "IndiaMART"))
            queries.append((f"{primary_name} {city} site:justdial.com", "Justdial"))
        else:
            queries.append((f"{primary_name} site:indiamart.com", "IndiaMART"))
            queries.append((f"{primary_name} site:justdial.com", "Justdial"))
        queries.append((f"{primary_name} {city} {pincode} indiamart OR justdial OR tradeindia".strip(), "B2B Directory"))

    if use_general:
        if city:
            queries.append((f"{primary_name} {city} mobile number contact", "Web Search"))
        if pincode:
            queries.append((f"{primary_name} {pincode} phone contact", "Web Search"))
        if len(names_to_try) > 1 and city:
            queries.append((f"{names_to_try[1]} {city} mobile number", "Web Search"))

    all_phones: List[str] = []
    all_emails: List[str] = []
    found_source = ""

    try:
        ddgs = DDGS()
    except Exception as exc:
        if log_cb:
            log_cb(f"   ⚠️ Search engine init error: {exc}")
        return [], [], ""

    for q, src_label in queries:
        try:
            results = list(ddgs.text(q, region="in-en", max_results=5))
        except Exception:
            # ddgs raises DDGSException("No results found.") when a query has 0 hits — continue to next query!
            continue

        if not results:
            continue

        combined = " ".join(
            f"{r.get('title', '')} {r.get('body', '')} {r.get('href', '')}"
            for r in results
        )
        phones = extract_indian_phones(combined)
        emails = extract_emails(combined)

        # If snippet didn't contain the full 10-digit mobile number, scan top 2 result pages (e.g. IndiaMART)
        if not phones:
            for r in results[:2]:
                href = r.get("href") or ""
                p_page, e_page = _fetch_page_contacts(href)
                phones.extend(p_page)
                emails.extend(e_page)
                if phones:
                    break

        all_phones.extend(phones)
        all_emails.extend(emails)
        if all_phones:
            found_source = src_label
            break

    return list(dict.fromkeys(all_phones)), list(dict.fromkeys(all_emails)), found_source


class ContactFinderWorker(QThread):
    """
    Multi-source B2B Contact Finder:
    1) Optional Google Places API
    2) Google Business / Google Maps Scraper (Headless Chrome)
    3) IndiaMART + Justdial + TradeIndia + Web Search (DDGS + page scan + 10-digit RegEx)
    """

    log_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(int, int)
    record_updated_signal = pyqtSignal()
    finished_signal = pyqtSignal(int, int)  # updated_count, total_count

    def __init__(
        self,
        records: List[Dict],
        db_path: str,
        use_google_maps: bool = True,
        use_b2b: bool = True,
        use_duckduckgo: bool = True,
        google_api_key: str = "",
    ):
        super().__init__()
        self.records = records
        self.db_path = db_path
        self.use_google_maps = use_google_maps
        self.use_b2b = use_b2b
        self.use_duckduckgo = use_duckduckgo
        self.google_api_key = google_api_key.strip()
        self._stop = False
        self.driver: Optional[webdriver.Chrome] = None

    def stop(self) -> None:
        self._stop = True
        self.log_signal.emit("🛑 Stopping Contact Finder...")

    def _init_headless_driver(self) -> bool:
        if self.driver is not None:
            return True
        try:
            self.log_signal.emit("🌐 Starting headless Chrome for Google Business / Maps...")
            options = webdriver.ChromeOptions()
            options.add_argument("--headless=new")
            options.add_argument("--disable-gpu")
            options.add_argument("--no-sandbox")
            options.add_argument("--disable-dev-shm-usage")
            options.add_argument("--window-size=1280,900")
            options.add_argument("--lang=en-IN")
            self.driver = webdriver.Chrome(options=options)
            return True
        except Exception as exc:
            self.log_signal.emit(f"   ⚠️ Chrome headless start failed (skipping Maps): {exc}")
            self.use_google_maps = False
            return False

    def _scrape_google_maps(self, query: str) -> List[str]:
        if not self._init_headless_driver():
            return []
        try:
            url = f"https://www.google.com/maps/search/{urllib.parse.quote(query)}"
            self.driver.get(url)
            wait = WebDriverWait(self.driver, 6)

            # Wait briefly for either a phone button or a list of results
            try:
                wait.until(
                    EC.presence_of_element_located(
                        (By.CSS_SELECTOR, 'button[data-item-id^="phone:tel:"], a.hfpxzc')
                    )
                )
            except Exception:
                pass

            phones = self._extract_phones_from_maps_page()
            if phones:
                return phones

            # If list view, click first result card
            cards = self.driver.find_elements(By.CSS_SELECTOR, "a.hfpxzc")
            if cards:
                cards[0].click()
                time.sleep(2.0)
                phones = self._extract_phones_from_maps_page()
            return phones
        except Exception as exc:
            self.log_signal.emit(f"   ⚠️ Google Maps lookup error: {exc}")
            return []

    def _extract_phones_from_maps_page(self) -> List[str]:
        phones: List[str] = []
        try:
            elems = self.driver.find_elements(
                By.CSS_SELECTOR,
                'button[data-item-id^="phone:tel:"], a[href^="tel:"], button[aria-label*="Phone:"], button[data-tooltip*="phone" i]',
            )
            for el in elems:
                text = (
                    (el.get_attribute("aria-label") or "")
                    + " "
                    + (el.text or "")
                    + " "
                    + (el.get_attribute("data-item-id") or "")
                )
                phones.extend(extract_indian_phones(text))
        except Exception:
            pass
        return list(dict.fromkeys(phones))

    def run(self) -> None:
        db = GSTDatabase(self.db_path)
        total = len(self.records)
        updated_count = 0

        try:
            for idx, rec in enumerate(self.records, 1):
                if self._stop:
                    break

                self.progress_signal.emit(idx - 1, total)
                trade_name = (rec.get("trade_name") or "").strip()
                legal_name = (rec.get("legal_name") or "").strip()
                if not trade_name or trade_name.upper() == "N/A":
                    trade_name = legal_name

                if not trade_name or trade_name.upper() == "N/A":
                    self.log_signal.emit(f"⏭️ [{idx}/{total}] Skipped (No Trade/Legal Name)")
                    continue

                city = (rec.get("district") or rec.get("state") or "").strip()
                pincode = (rec.get("pincode") or "").strip()
                query = " ".join(p for p in [trade_name, city, pincode] if p)

                self.log_signal.emit(f"🔍 [{idx}/{total}] Searching: {query}")

                phones: List[str] = []
                emails: List[str] = []

                # 1. Google Places API (if key provided)
                if self.google_api_key:
                    phones = search_google_places_api(query, self.google_api_key)
                    if phones:
                        self.log_signal.emit(f"   ✅ Google Places API: {', '.join(phones)}")

                # 2. Google Business / Maps Scraper (headless Chrome)
                if not phones and self.use_google_maps:
                    phones = self._scrape_google_maps(query)
                    if phones:
                        self.log_signal.emit(f"   ✅ Google Business/Maps: {', '.join(phones)}")

                # 3. IndiaMART + Justdial + Web Search (DDGS + Page Scan)
                if not phones and (self.use_b2b or self.use_duckduckgo):
                    phones, emails, src = search_b2b_and_web(
                        trade_name=trade_name,
                        legal_name=legal_name,
                        city=city,
                        pincode=pincode,
                        use_b2b=self.use_b2b,
                        use_general=self.use_duckduckgo,
                        log_cb=self.log_signal.emit,
                    )
                    if phones:
                        self.log_signal.emit(f"   ✅ {src}: {', '.join(phones)}")

                if phones or emails:
                    phone_str = ", ".join(phones[:3])
                    email_str = emails[0] if emails else ""
                    db.update_contact_fields(rec["id"], phone_str, email_str)
                    updated_count += 1
                    self.record_updated_signal.emit()
                else:
                    self.log_signal.emit("   ⚠️ No contact number found.")

                self.progress_signal.emit(idx, total)

        finally:
            if self.driver:
                try:
                    self.driver.quit()
                except Exception:
                    pass
            self.finished_signal.emit(updated_count, total)
