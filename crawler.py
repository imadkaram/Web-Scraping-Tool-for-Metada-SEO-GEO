#!/usr/bin/env python3
"""
URL Crawler — extracts SEO/content metadata from a list of URLs
and exports results to a timestamped Excel file.
"""

import sys
import re
import json
import time
import random
import argparse
import warnings
from datetime import datetime
from urllib.parse import urlparse

import requests
import cloudscraper
import tldextract
from bs4 import BeautifulSoup
from fake_useragent import UserAgent
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from rich.console import Console
from rich.table import Table
from rich.progress import Progress, SpinnerColumn, TextColumn
from rich import box

# ── constants ──────────────────────────────────────────────────────────────────

MAX_RETRIES = 3
DELAY_MIN = 1.0
DELAY_MAX = 3.0
REQUEST_TIMEOUT = 20

CREDENTIAL_PATTERN = re.compile(
    r'\b(MD|DO|RN|PhD|PharmD|NP|PA|MBBS'
    r'|RDN?|LDN?|CDN|CSSD'
    r'|[Dd]ietitians?|[Dd]ieticians?'
    r'|[Rr]egistered\s+[Dd]ietitian'
    r'|[Nn]utritionist)\b'
)

DATE_TEXT_PATTERN = re.compile(
    r'(?:updated\s+on|last\s+(?:updated|reviewed|modified))[^\d]*'
    r'(\w+ \d{1,2},?\s+\d{4}|\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4})',
    re.IGNORECASE,
)

# Detects explicit medical/editorial review disclosures in visible text.
# Targets the reviewer line, not the author line, so it fires only when a
# second qualified person has signed off on the content.
MEDICAL_REVIEW_PATTERN = re.compile(
    r'(?:medically|clinically|pharmacist|dietitian)\s+reviewed\s+by'
    r'|fact[\s\-]checked\s+by'
    r'|reviewed\s+by\s+(?:a\s+)?(?:licensed|registered|board[\s\-]certified)'
    r'|reviewed\s+for\s+(?:medical\s+)?accuracy',
    re.IGNORECASE,
)

# Authoritative external domains counted toward cite_count.
# Covers government health agencies, academic publishers, and major
# peer-reviewed journals — all strong EEAT trust signals.
AUTHORITATIVE_DOMAINS: tuple[str, ...] = (
    # Government / intergovernmental
    ".gov", ".gov.uk", ".gov.au", ".gc.ca",
    "who.int", "euro.who.int",
    # Academic (any .edu subdomain)
    ".edu",
    # Major biomedical databases & publishers
    "pubmed.ncbi.nlm.nih.gov", "ncbi.nlm.nih.gov",
    "cochrane.org", "cochranelibrary.com",
    "bmj.com", "nejm.org", "jamanetwork.com",
    "thelancet.com", "nature.com", "cell.com",
    "springer.com", "wiley.com", "tandfonline.com",
    "sciencedirect.com", "journals.plos.org",
    "academic.oup.com", "karger.com",
    # Clinical reference
    "mayoclinic.org", "clevelandclinic.org",
    "medlineplus.gov", "nhs.uk",
)

BROWSER_HEADERS_BASE = {
    "Accept":          "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection":      "keep-alive",
    "Upgrade-Insecure-Requests": "1",
    "Sec-Fetch-Dest":  "document",
    "Sec-Fetch-Mode":  "navigate",
    "Sec-Fetch-Site":  "none",
    "Sec-Fetch-User":  "?1",
    "Cache-Control":   "max-age=0",
}

# ── cookie-consent bypass ──────────────────────────────────────────────────────
# Sending these pre-accepted values with every request tells the server that
# the visitor has already consented, so it serves the full page instead of a
# gated consent overlay.  Covers the most widely deployed frameworks.

_CONSENT_STAMP = datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%S.000Z")

CONSENT_COOKIES: dict[str, str] = {
    # OneTrust  (WebMD, Healthline, NHS, most large publishers)
    "OptanonAlertBoxClosed": _CONSENT_STAMP,
    "OptanonConsent": (
        "isGpcEnabled=0&datestamp=" + _CONSENT_STAMP
        + "&version=202401.2.0&isIABGlobal=false&hosts=&consentId=bypass"
          "&interactionCount=1&landingPath=NotLandingPage"
          "&groups=C0001%3A1%2CC0002%3A1%2CC0003%3A1%2CC0004%3A1"
    ),
    # Cookiebot  (common across EU-facing sites)
    "CookieConsent": (
        "{stamp:'bypass',necessary:true,preferences:true,"
        "statistics:true,marketing:true,method:'explicit',"
        "ver:1,utc:1704067200,region:'gb'}"
    ),
    # TrustArc / TRUSTe
    "notice_gdpr_prefs":    "0,1,2:",
    "notice_preferences":   "2:",
    "cmapi_gtm_bl":         "",
    "cmapi_cookie_privacy": "permit 1,2,3",
    # Complianz  (popular WordPress plugin)
    "cmplz_marketing":      "allow",
    "cmplz_statistics":     "allow",
    "cmplz_functional":     "allow",
    "cmplz_preferences":    "allow",
    "cmplz_banner-status":  "dismissed",
    # Osano / Silktide Cookie Consent
    "cookieconsent_status": "allow",
    # Cookie Notice & Compliance for GDPR (WordPress)
    "cookie_notice_accepted": "true",
    "cn_cookies_accepted":    "1",
    # Borlabs Cookie  (WordPress)
    "borlabs-cookie": (
        '{"consents":{"statistics":true,"marketing":true},'
        '"expires":"2026-01-01"}'
    ),
    # Civic Cookie Control
    "CookieControl": (
        '{"necessaryCookies":true,'
        '"optionalCookies":{"analytics":"on","marketing":"on"}}'
    ),
    # Generic catch-alls used by many bespoke implementations
    "cookie_consent":              "1",
    "gdpr_cookie_notice_accepted": "true",
    "gdpr_consent":                "1",
    "cookies_accepted":            "true",
    "cookie-agreed":               "2",
    "eu_cookie_law_consent":       "1",
    "viewed_cookie_policy":        "yes",
    "cookie_accepted":             "true",
    "accept_cookies":              "1",
    "cookies_policy_accepted":     "1",
}

# Byte-level signatures present in the raw HTML of common cookie walls.
# Checked before parsing so we don't pay the BeautifulSoup cost twice.
_COOKIE_WALL_SIGS: list[bytes] = [
    b"onetrust-banner-sdk", b"OptanonWrapper",          # OneTrust
    b"CybotCookiebotDialog", b"cookiebot.com",           # Cookiebot
    b"truste-consent-track", b"trustarc.com",            # TrustArc
    b"cmplz-cookiebanner", b"complianz-gdpr",            # Complianz
    b"borlabs-cookie",                                   # Borlabs
    b"cookie-notice-container", b"cookie_notice_accepted",  # WP Cookie Notice
    b"CookieControl", b"cookiecontrol",                  # Civic
    b"didomi-notice", b"sdk.privacy-center.org",         # Didomi
    b"qcCmpUi", b"quantcast.com/cmp",                    # Quantcast
    b"usercentrics",                                     # Usercentrics
    b"cookie-consent-overlay", b"cookie-wall",           # generic overlays
    b"gdpr-overlay",
]


# Byte signatures that appear in Cloudflare challenge pages returned with
# a 200 status code.  When detected we must retry via cloudscraper rather
# than treating the response as a successful page fetch.
_CF_CHALLENGE_SIGS: list[bytes] = [
    b"cf-browser-verification",
    b"cf_chl_prog",
    b"__cf_chl_",
    b"jschl_vc",
    b"chk_jschl",
    b"Checking your browser",
    b"DDoS protection by Cloudflare",
    b"Please enable Cookies and reload the page",
    b"cf-spinner",
]


def _is_cf_challenge(resp: requests.Response) -> bool:
    """Return True if the response is a Cloudflare browser-check challenge."""
    raw = resp.content
    return any(sig in raw for sig in _CF_CHALLENGE_SIGS)


def _has_cookie_wall(resp: requests.Response) -> bool:
    """Return True if the response body contains a known cookie-consent gate."""
    raw = resp.content
    return any(sig in raw for sig in _COOKIE_WALL_SIGS)


def _cloudscraper_get(url: str, headers: dict, verify: bool = True) -> requests.Response:
    """
    Fetch url via cloudscraper using an explicit Chrome/Windows profile,
    which has a much higher bypass rate against strict Cloudflare configs
    than the default generic browser emulation.
    """
    scraper = cloudscraper.create_scraper(
        browser={"browser": "chrome", "platform": "windows", "mobile": False},
        delay=5,
    )
    scraper.headers.update(headers)
    scraper.cookies.update(CONSENT_COOKIES)
    return scraper.get(url, timeout=REQUEST_TIMEOUT, allow_redirects=True, verify=verify)


def _bypass_via_session(url: str, headers: dict, verify: bool = True) -> requests.Response:
    """
    Simulate a user accepting the cookie banner via a persistent Session:
      1. Initial GET  → lets the server set its own session / CSRF cookies.
      2. Merge our pre-accepted consent cookies on top.
      3. Second GET   → server sees the accepted cookies and returns the full page.
    """
    session = requests.Session()
    session.headers.update(headers)
    try:
        session.get(url, timeout=REQUEST_TIMEOUT, allow_redirects=True, verify=verify)
    except Exception:
        pass  # even if step 1 fails, proceed with the merge
    session.cookies.update(CONSENT_COOKIES)
    return session.get(url, timeout=REQUEST_TIMEOUT, allow_redirects=True, verify=verify)

# ── headless-browser fallback (Playwright) ─────────────────────────────────────
# Used when cloudscraper / plain requests fail (403, Cloudflare JS challenge,
# empty React shells, etc.).  A real Chromium instance solves CF challenges,
# executes JS, clicks cookie-consent buttons, and returns the rendered DOM.


class _BrowserResponse:
    """Lightweight wrapper so Playwright results expose the same interface as
    requests.Response (.content, .status_code, .ok)."""
    def __init__(self, content: bytes, status_code: int, url: str):
        self.content = content
        self.status_code = status_code
        self.url = url
        self.ok = 200 <= status_code < 400


# CSS selectors for the "Accept" / "Allow all" button on common consent
# overlays.  Ordered from framework-specific IDs to generic text matches.
_COOKIE_ACCEPT_SELECTORS: list[str] = [
    "#onetrust-accept-btn-handler",                             # OneTrust
    "#CybotCookiebotDialogBodyLevelOptinAllowAll",              # Cookiebot
    "#CybotCookiebotDialogBodyButtonAccept",                    # Cookiebot alt
    ".trustarc-agree-btn",                                      # TrustArc
    ".cmplz-accept",                                            # Complianz
    "#didomi-notice-agree-button",                              # Didomi
    ".qc-cmp2-summary-buttons button[mode='primary']",          # Quantcast
    "[data-testid='uc-accept-all-button']",                     # Usercentrics
    "button[id*='accept'][id*='cookie']",
    "button[id*='accept-all']",
    "button[class*='accept-all']",
    "button[class*='cookie-accept']",
    "button[data-action='accept']",
    "button:has-text('Accept all')",
    "button:has-text('Accept All')",
    "button:has-text('Accept cookies')",
    "button:has-text('Accept Cookies')",
    "button:has-text('I agree')",
    "button:has-text('I Accept')",
    "button:has-text('Allow all')",
    "button:has-text('Allow All')",
    "button:has-text('Agree')",
    "button:has-text('Got it')",
    "button:has-text('OK')",
    "a:has-text('Accept all')",
    "a:has-text('Accept All')",
    "a:has-text('I agree')",
]


_playwright_available: bool | None = None  # checked lazily once


def _fetch_with_playwright(url: str) -> _BrowserResponse | None:
    """
    Fetch *url* using a headless Chromium browser via Playwright.

    Handles Cloudflare JS challenges, full client-side rendering (React,
    Vue, etc.), and cookie-consent popups (by clicking the Accept button).

    Returns None if Playwright is not installed, Chromium hasn't been
    downloaded, or the page fails to load entirely.
    """
    global _playwright_available

    # Fast-exit if we already know Playwright is unavailable
    if _playwright_available is False:
        return None

    try:
        from playwright.sync_api import sync_playwright
        _playwright_available = True
    except ImportError:
        _playwright_available = False
        console.print(
            "[dim]playwright not installed — headless-browser fallback "
            "unavailable.  Run: pip install playwright && "
            "playwright install chromium[/dim]"
        )
        return None

    try:
        with sync_playwright() as p:
            try:
                browser = p.chromium.launch(
                    headless=True,
                    args=[
                        # Prevent Cloudflare / bot-detection from seeing the
                        # "AutomationControlled" Blink feature flag that
                        # headless Chromium normally exposes.
                        "--disable-blink-features=AutomationControlled",
                    ],
                )
            except Exception:
                console.print(
                    "[yellow]Chromium binary not found. Run:[/yellow] "
                    "[bold]playwright install chromium[/bold]"
                )
                _playwright_available = False
                return None

            context = browser.new_context(
                user_agent=random_ua(),
                viewport={"width": 1920, "height": 1080},
                locale="en-US",
            )
            page = context.new_page()

            # Remove the navigator.webdriver flag so Cloudflare's JS checks
            # cannot distinguish this session from a real user browser.
            page.add_init_script(
                'Object.defineProperty(navigator, "webdriver", '
                '{get: () => undefined})'
            )

            # ── navigate ─────────────────────────────────────────────────
            status_code = 200
            try:
                response = page.goto(
                    url, wait_until="networkidle", timeout=30000,
                )
                if response:
                    status_code = response.status
            except Exception:
                # networkidle can time-out on long-polling pages; fall back
                # to a weaker readiness signal.
                try:
                    response = page.goto(
                        url, wait_until="domcontentloaded", timeout=30000,
                    )
                    if response:
                        status_code = response.status
                except Exception:
                    browser.close()
                    return None

            # Let JS frameworks finish rendering
            page.wait_for_timeout(3000)

            # ── dismiss cookie-consent popup ─────────────────────────────
            for selector in _COOKIE_ACCEPT_SELECTORS:
                try:
                    btn = page.locator(selector).first
                    if btn.is_visible(timeout=500):
                        btn.click(timeout=2000)
                        page.wait_for_timeout(1000)
                        break
                except Exception:
                    continue

            # ── capture rendered HTML ────────────────────────────────────
            content = page.content().encode("utf-8")
            browser.close()

            return _BrowserResponse(content, status_code, url)

    except Exception as exc:
        warnings.warn(f"Playwright failed for {url}: {exc}")
        return None


COLUMNS = [
    "url",
    "domain_type",
    "h2_count",
    "h3_count",
    "last_updated",
    "author_schema_present",
    "medical_credentials_detected",
    "medically_reviewed",
    "organization_schema_present",
    "medical_org_schema",
    "li_count",
    "cite_count",
    "word_count",
    "status",
]

console = Console()

# ── user-agent pool ─────────────────────────────────────────────────────────────

try:
    _ua = UserAgent(fallback="Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                             "AppleWebKit/537.36 (KHTML, like Gecko) "
                             "Chrome/124.0.0.0 Safari/537.36")
    def random_ua() -> str:
        return _ua.random
except Exception:
    _FALLBACK_UAS = [
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.4 Safari/605.1.15",
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:125.0) Gecko/20100101 Firefox/125.0",
    ]
    def random_ua() -> str:
        return random.choice(_FALLBACK_UAS)

# ── HTTP fetch with retries ────────────────────────────────────────────────────

def _normalize_url(url: str) -> str:
    """
    Apply site-specific URL transformations to obtain a crawlable equivalent.
    Reddit: www.reddit.com serves a near-empty React shell; old.reddit.com
    returns the same content as fully server-side-rendered HTML.
    """
    parsed = urlparse(url)
    host = parsed.netloc.lower()
    if host in ("www.reddit.com", "reddit.com"):
        return parsed._replace(netloc="old.reddit.com").geturl()
    return url


def _try_fetch(url: str, headers: dict) -> requests.Response | None:
    """
    Single fetch attempt: tries cloudscraper (Chrome/Windows profile) first,
    falls back to plain requests if cloudscraper itself raises an exception.
    Returns None if both strategies raise.
    """
    # ── Primary: cloudscraper ────────────────────────────────────────────────
    try:
        resp = _cloudscraper_get(url, headers)
        # If cloudscraper returns a CF challenge, try plain requests instead —
        # some CF configs recognise and block scraper TLS fingerprints while
        # allowing standard browser TLS.
        if resp.ok and _is_cf_challenge(resp):
            raise RuntimeError("CF challenge despite cloudscraper")
        return resp
    except requests.exceptions.SSLError:
        try:
            warnings.warn(f"SSL error for {url} — retrying without verification")
            return _cloudscraper_get(url, headers, verify=False)
        except Exception:
            pass
    except Exception:
        pass  # fall through to plain requests

    # ── Fallback: plain requests ─────────────────────────────────────────────
    try:
        return requests.get(
            url, headers=headers, cookies=CONSENT_COOKIES,
            timeout=REQUEST_TIMEOUT, allow_redirects=True,
        )
    except requests.exceptions.SSLError:
        try:
            warnings.warn(f"SSL error for {url} — retrying without verification")
            return requests.get(
                url, headers=headers, cookies=CONSENT_COOKIES,
                timeout=REQUEST_TIMEOUT, allow_redirects=True, verify=False,
            )
        except Exception:
            return None
    except Exception:
        return None


def fetch(url: str) -> tuple:
    """
    Attempt to fetch *url* up to MAX_RETRIES times.

    Strategy:
      1. _normalize_url()         — rewrites known JS-heavy domains
                                     (e.g. Reddit → old.reddit.com).
      2. _fetch_with_playwright() — PRIMARY: headless Chromium renders JS,
                                     solves Cloudflare challenges, and clicks
                                     cookie-consent buttons.  This ensures H2/H3
                                     and word counts match what SEO browser
                                     plugins see (fully rendered DOM).
      3. _try_fetch()             — FALLBACK: cloudscraper → plain requests.
                                     Used when Playwright is unavailable or
                                     blocked (e.g. Reddit blocks headless
                                     browsers entirely).

    Returns (response_like_object | None, status_string).
    """
    url = _normalize_url(url)

    headers = {**BROWSER_HEADERS_BASE, "User-Agent": random_ua()}
    parsed = urlparse(url)
    if parsed.scheme and parsed.netloc:
        headers["Referer"] = f"{parsed.scheme}://{parsed.netloc}/"

    last_error = ""
    for attempt in range(1, MAX_RETRIES + 1):

        # ── Step 1: Playwright (primary — renders JS, matches SEO plugins)
        pw_resp = _fetch_with_playwright(url)
        if pw_resp is not None and pw_resp.ok:
            return pw_resp, str(pw_resp.status_code)

        # ── Step 2: fast path fallback (cloudscraper → plain requests) ───
        resp = _try_fetch(url, headers)

        if resp is None:
            last_error = "Fetch failed (connection/SSL error)"
        elif resp.ok and _is_cf_challenge(resp):
            last_error = "Cloudflare challenge not bypassed"
            resp = None
        elif resp.status_code in (403, 429):
            last_error = f"HTTP {resp.status_code}"
            resp = None
        else:
            # Cookie-wall bypass — only replace if the session result is
            # also successful (never downgrade a good 200).
            if resp.ok and _has_cookie_wall(resp):
                try:
                    session_resp = _bypass_via_session(url, headers)
                    if session_resp.ok:
                        resp = session_resp
                except Exception:
                    pass
            return resp, str(resp.status_code)

        # Both paths failed — back off and retry
        if attempt < MAX_RETRIES:
            time.sleep(2 ** attempt + random.uniform(0, 1))
            headers["User-Agent"] = random_ua()

    return None, last_error

# ── data extraction helpers ────────────────────────────────────────────────────

def extract_domain_type(url: str) -> str:
    ext = tldextract.extract(url)
    return f".{ext.suffix}" if ext.suffix else ""


def extract_last_updated(soup: BeautifulSoup) -> str:
    # 1. JSON-LD dateModified
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or "")
            items = data if isinstance(data, list) else [data]
            for item in items:
                val = item.get("dateModified") or item.get("datePublished")
                if val:
                    return str(val)[:10]
        except (json.JSONDecodeError, AttributeError):
            pass

    # 2. <meta> tags
    for name in ("article:modified_time", "lastmod", "article:published_time",
                 "og:updated_time", "date"):
        tag = soup.find("meta", property=name) or soup.find("meta", attrs={"name": name})
        if tag and tag.get("content"):
            return str(tag["content"])[:10]

    # 3. <time> elements
    for time_tag in soup.find_all("time"):
        dt = time_tag.get("datetime") or time_tag.get_text(strip=True)
        if dt:
            return str(dt)[:10]

    # 4. visible text pattern
    text = soup.get_text(" ", strip=True)
    m = DATE_TEXT_PATTERN.search(text)
    if m:
        return m.group(1).strip()

    return ""


def extract_json_ld_flags(soup: BeautifulSoup) -> tuple[int, int, int]:
    """Returns (author_present, organization_present, medical_org_present)."""
    author_present = 0
    org_present = 0
    medical_org_present = 0
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or "")
            raw = json.dumps(data)
            if '"author"' in raw:
                author_present = 1
            if '"Organization"' in raw or '"organization"' in raw:
                org_present = 1
            if '"MedicalOrganization"' in raw:
                medical_org_present = 1
        except (json.JSONDecodeError, AttributeError):
            pass
    return author_present, org_present, medical_org_present


def detect_medical_credentials(soup: BeautifulSoup) -> int:
    text = soup.get_text(" ", strip=True)
    return 1 if CREDENTIAL_PATTERN.search(text) else 0


def detect_medical_review(soup: BeautifulSoup) -> int:
    """
    Returns 1 if the page contains an explicit medical/editorial review
    disclosure (e.g. 'Medically reviewed by', 'Fact-checked by',
    'Reviewed for accuracy').  Also checks JSON-LD for a reviewedBy field
    or a MedicalWebPage @type, which many health publishers emit.
    """
    # 1. Visible text pattern
    text = soup.get_text(" ", strip=True)
    if MEDICAL_REVIEW_PATTERN.search(text):
        return 1

    # 2. JSON-LD reviewedBy / MedicalWebPage
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or "")
            raw = json.dumps(data)
            if '"reviewedBy"' in raw or "MedicalWebPage" in raw:
                return 1
        except (json.JSONDecodeError, AttributeError):
            pass

    return 0


def count_authoritative_citations(soup: BeautifulSoup, page_url: str) -> int:
    """
    Counts outbound <a href> links that point to authoritative external
    domains (government agencies, .edu institutions, major peer-reviewed
    journals, etc.).  Internal links to the same domain are excluded.
    """
    page_host = urlparse(page_url).netloc.lower()
    seen: set[str] = set()
    count = 0

    for tag in soup.find_all("a", href=True):
        href = tag["href"].strip()
        # Skip anchors, relative paths, and mailto/tel links
        if not href.startswith("http"):
            continue
        parsed = urlparse(href)
        host = parsed.netloc.lower()
        # Skip internal links and duplicates
        if host == page_host or host in seen:
            continue
        seen.add(host)
        if any(host == d or host.endswith("." + d.lstrip("."))
               for d in AUTHORITATIVE_DOMAINS):
            count += 1

    return count


def count_words(content_root) -> int:
    """
    Returns the word count of the scoped content area (main / article /
    best-match div), excluding text inside <script>, <style>, and <noscript>
    tags so that JS source code and CSS rules don't inflate the count.

    IMPORTANT: does NOT use copy() or decompose() — BeautifulSoup's shallow
    copy shares child references with the original tree, so decompose() on the
    "copy" would silently destroy the live soup and corrupt every extraction
    that runs afterwards.  Instead we walk the tree's NavigableStrings and
    simply skip any whose parent tag is one we want to exclude.
    """
    from bs4 import NavigableString, Comment
    SKIP_TAGS = {"script", "style", "noscript", "head"}
    total = 0
    for node in content_root.descendants:
        if isinstance(node, NavigableString) and not isinstance(node, Comment):
            if node.parent and node.parent.name not in SKIP_TAGS:
                total += len(str(node).split())
    return total


def scrape_url(url: str) -> dict:
    result = {col: "" for col in COLUMNS}
    result["url"] = url
    result["domain_type"] = extract_domain_type(url)

    resp, status = fetch(url)
    result["status"] = status

    if resp is None or not resp.ok:
        return result

    try:
        # Prefer lxml — it handles malformed HTML far better than html.parser
        # and produces a DOM structure much closer to what a real browser sees,
        # which is why SEO plugins and this crawler can otherwise disagree.
        try:
            soup = BeautifulSoup(resp.content, "lxml")
        except Exception:
            soup = BeautifulSoup(resp.content, "html.parser")

        # Search the FULL document rather than only soup.body.
        # Some sites place headings inside <template> blocks, before the
        # closing </body>, or in wrappers that confuse html.parser's body
        # detection — causing legitimate tags to be silently skipped.
        # lxml always synthesises a proper <body>, so soup.body is reliable,
        # but we still fall back to the full tree just in case.
        search_root = soup.body if soup.body else soup

        # NOTE: Tags injected purely by client-side JavaScript after page
        # load will NOT be counted here (no headless-browser rendering).
        # If a page relies heavily on JS to build its DOM, counts may be
        # lower than what a browser-based SEO plugin reports.
        result["h2_count"] = len(search_root.find_all("h2"))
        result["h3_count"] = len(search_root.find_all("h3"))

        # For li_count, restrict to the main content area so that nav menus,
        # footers, and sidebars (all built with <li> tags) don't inflate the
        # count.  We try semantic/common content containers in priority order
        # and fall back to the full body only if none are found.
        # Word boundaries (\b) prevent false matches on compound IDs/classes
        # like "jumpToContent" or "nav-mainlinks".
        _ID_RE   = re.compile(r"\b(content|main|article|post|body)\b", re.I)
        _CLS_RE  = re.compile(r"\b(content|main|article|post|entry|body)\b", re.I)
        content_root = (
            soup.find("main")
            or soup.find("article")
            or soup.find(id=_ID_RE)
            or soup.find(class_=_CLS_RE)
            or search_root  # full body fallback
        )
        result["li_count"]   = len(content_root.find_all("li"))
        result["cite_count"] = count_authoritative_citations(soup, url)
        # Word count uses the full body (search_root), NOT the narrow
        # content_root.  content_root is intentionally scoped to exclude
        # nav/footer for LI counting, but word count should reflect ALL
        # visible text on the page — the same total you'd get if you
        # selected-all and pasted into a Word document.
        result["word_count"] = count_words(search_root)
        result["last_updated"] = extract_last_updated(soup)
        result["author_schema_present"], result["organization_schema_present"], result["medical_org_schema"] = extract_json_ld_flags(soup)
        result["medical_credentials_detected"] = detect_medical_credentials(soup)
        result["medically_reviewed"]           = detect_medical_review(soup)

    except Exception as exc:
        result["status"] = f"{status} (parse error: {exc})"

    return result

# ── terminal display ────────────────────────────────────────────────────────────

def make_rich_table() -> Table:
    tbl = Table(
        box=box.ROUNDED,
        show_header=True,
        header_style="bold cyan",
        border_style="dim",
        expand=False,
    )
    tbl.add_column("URL",          max_width=40, no_wrap=False, overflow="fold")
    tbl.add_column("TLD",          justify="center", width=7)
    tbl.add_column("H2",           justify="right",  width=4)
    tbl.add_column("H3",           justify="right",  width=4)
    tbl.add_column("Last Updated",                   width=12)
    tbl.add_column("Author",       justify="center", width=7)
    tbl.add_column("Creds",        justify="center", width=6)
    tbl.add_column("Med.Rev",      justify="center", width=8)
    tbl.add_column("Org",          justify="center", width=4)
    tbl.add_column("Med.Org",      justify="center", width=8)
    tbl.add_column("LI",           justify="right",  width=5)
    tbl.add_column("Citations",    justify="right",  width=9)
    tbl.add_column("Words",        justify="right",  width=7)
    tbl.add_column("Status",                         width=10)
    return tbl


def result_row(r: dict) -> tuple:
    def flag(v):
        return "[green]✓[/green]" if v == 1 else "[dim]–[/dim]"

    status_str = str(r["status"])
    status_styled = (
        f"[green]{status_str}[/green]" if status_str == "200"
        else f"[yellow]{status_str}[/yellow]" if status_str.startswith("3")
        else f"[red]{status_str}[/red]"
    )
    return (
        r["url"],
        r["domain_type"],
        str(r["h2_count"])   if r["h2_count"]   != "" else "–",
        str(r["h3_count"])   if r["h3_count"]   != "" else "–",
        str(r["last_updated"]) or "–",
        flag(r["author_schema_present"]),
        flag(r["medical_credentials_detected"]),
        flag(r["medically_reviewed"]),
        flag(r["organization_schema_present"]),
        flag(r["medical_org_schema"]),
        str(r["li_count"])   if r["li_count"]   != "" else "–",
        str(r["cite_count"]) if r["cite_count"] != "" else "–",
        str(r["word_count"]) if r["word_count"] != "" else "–",
        status_styled,
    )

# ── Excel export ────────────────────────────────────────────────────────────────

HEADER_FILL  = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT  = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
CELL_FONT    = Font(name="Calibri", size=10)
ALT_FILL     = PatternFill("solid", fgColor="EBF3FB")

HUMAN_HEADERS = [
    "URL", "Domain Type", "H2 Count", "H3 Count",
    "Last Updated", "Author Schema", "Medical Credentials",
    "Medically Reviewed", "Org Schema", "Medical Org Schema",
    "LI Count", "Cite Count", "Word Count", "Status",
]


def save_excel(results: list[dict], path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Crawl Results"

    # header row
    ws.append(HUMAN_HEADERS)
    for col_idx, _ in enumerate(HUMAN_HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font   = HEADER_FONT
        cell.fill   = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 22

    # data rows
    for row_idx, r in enumerate(results, start=2):
        row_data = [r[col] for col in COLUMNS]
        ws.append(row_data)
        fill = ALT_FILL if row_idx % 2 == 0 else None
        for col_idx in range(1, len(COLUMNS) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = CELL_FONT
            cell.alignment = Alignment(vertical="top", wrap_text=(col_idx == 1))
            if fill:
                cell.fill = fill

    # auto-size columns (cap URL column)
    for col_idx, col_cells in enumerate(ws.columns, start=1):
        max_len = max((len(str(c.value or "")) for c in col_cells), default=10)
        if col_idx == 1:
            max_len = min(max_len, 60)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 80)

    # freeze header
    ws.freeze_panes = "A2"

    wb.save(path)

# ── URL input helpers ───────────────────────────────────────────────────────────

def read_urls_interactive() -> list[str]:
    console.print(
        "\n[bold cyan]Paste URLs below[/bold cyan] (one per line).\n"
        "Press [bold]Enter[/bold] on a blank line [bold]or[/bold] send EOF (Ctrl+D / Ctrl+Z) to start crawling.\n"
    )
    urls = []
    try:
        while True:
            line = input()
            if line.strip() == "":
                break
            urls.append(line.strip())
    except EOFError:
        pass
    return [u for u in urls if u]


def read_urls_from_file(path: str) -> list[str]:
    with open(path, "r", encoding="utf-8") as fh:
        return [line.strip() for line in fh if line.strip()]

# ── main ────────────────────────────────────────────────────────────────────────

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Crawl URLs and export SEO metadata to Excel.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "url_file",
        nargs="?",
        help="Optional path to a .txt file containing one URL per line.",
    )
    args = parser.parse_args()

    if args.url_file:
        try:
            urls = read_urls_from_file(args.url_file)
            console.print(f"[green]Loaded {len(urls)} URLs from[/green] [bold]{args.url_file}[/bold]")
        except FileNotFoundError:
            console.print(f"[red]File not found:[/red] {args.url_file}")
            sys.exit(1)
    else:
        urls = read_urls_interactive()

    if not urls:
        console.print("[yellow]No URLs provided. Exiting.[/yellow]")
        sys.exit(0)

    console.print(f"\n[bold]Starting crawl of [cyan]{len(urls)}[/cyan] URL(s)...[/bold]\n")

    results   = []
    table     = make_rich_table()
    live_rows = 0

    # We print the table incrementally — redraw after each row
    with Progress(
        SpinnerColumn(),
        TextColumn("[progress.description]{task.description}"),
        transient=True,
        console=console,
    ) as progress:
        task = progress.add_task("Crawling…", total=len(urls))

        for i, url in enumerate(urls, start=1):
            progress.update(task, description=f"[{i}/{len(urls)}] {url[:60]}")
            result = scrape_url(url)
            results.append(result)
            table.add_row(*result_row(result))
            live_rows += 1
            progress.update(task, advance=1)

            if i < len(urls):
                time.sleep(random.uniform(DELAY_MIN, DELAY_MAX))

    console.print(table)

    # save Excel
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path  = f"crawl_results_{timestamp}.xlsx"
    save_excel(results, out_path)

    console.print(f"\n[bold green]Done![/bold green] Results saved to [bold]{out_path}[/bold]")


if __name__ == "__main__":
    main()
