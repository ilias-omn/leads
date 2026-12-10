#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Casablanca business scraper
===========================
Collects the public contact details (name, phone, email, website, address) of
ONE type of business in Casablanca from the kerix.net business directory and
saves them into a clean Excel file (.xlsx).

HOW TO RUN (full instructions are in README.md)
    python <this file>            full run
    python <this file> --quick    short trial: first page only, 5 businesses
    python <this file> --test     self-check with 3 test cases, no internet needed

Everything you may want to change is in the CONFIG section just below.
"""
from __future__ import annotations

# =============================================================================
#  CONFIG  -  the only part you normally need to touch
# =============================================================================

# --- What to collect ----------------------------------------------------------
BUSINESS_LABEL = "Security and guarding companies" # name shown on screen
CATEGORY_SLUG = "surveillance-gardiennage-et-securite-services" # category name inside the kerix.net address
OUTPUT_NAME = "security_companies"          # beginning of the Excel / log file names

# --- Where --------------------------------------------------------------------
CITY_NAME = "Casablanca"                    # businesses located elsewhere are skipped
CITY_SLUG = "casablanca"                    # city name as written in kerix.net addresses
REGION_SLUG = "casablanca"                  # region name as written in kerix.net addresses

# --- How much -----------------------------------------------------------------
MAX_PAGES = 15                              # result pages to read (20 businesses per page)
MAX_COMPANIES = 0                           # stop after this many businesses (0 = no limit)

# --- Politeness towards the websites ------------------------------------------
DELAY_MIN_SECONDS = 2.0                     # wait between two requests to the same site: a
DELAY_MAX_SECONDS = 3.0                     # random time between these two values
REQUEST_TIMEOUT_SECONDS = 25                # give up on a page that takes longer than this
MAX_RETRIES = 3                             # tries per page when the site is busy

# --- Emails -------------------------------------------------------------------
# kerix.net does not publish email addresses. When this is True and a business
# lists its own website, the script opens that website's home page (and its
# "contact" page if needed) to look for a public email address.
# Set to False to visit kerix.net only (the Email column will then stay empty).
FIND_EMAIL_ON_COMPANY_WEBSITE = True

# --- Files (folders are created next to this script) --------------------------
OUTPUT_FOLDER = "output"
LOG_FOLDER = "logs"
ALSO_SAVE_CSV = True                        # also save a plain-text copy (.csv) readable without Excel

# --- Technical settings (no need to change) -----------------------------------
BASE_URL = "https://www.kerix.net"
MAX_PAGE_BYTES = 3_000_000                  # never download more than this for one page
MAX_FAILURES_IN_A_ROW = 5                   # stop early if the directory stops answering
USER_AGENTS = [                             # one is picked at random for every request
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/141.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/141.0.0.0 Safari/537.36 Edg/141.0.0.0",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:143.0) Gecko/20100101 Firefox/143.0",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/141.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/18.6 Safari/605.1.15",
]

# =============================================================================
#  END OF CONFIG
# =============================================================================

import sys

if sys.version_info < (3, 11):
    print("This script needs Python 3.11 or newer. Please install it from https://www.python.org/downloads/")
    sys.exit(1)

import argparse
import logging
import random
import re
import time
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from urllib.parse import unquote, urljoin, urlsplit

try:
    import openpyxl  # noqa: F401  (pandas needs it to write .xlsx files)
    import pandas as pd
    import requests
    from bs4 import BeautifulSoup, Tag
    from openpyxl.utils import get_column_letter
except ImportError as missing:
    print(f"A required package is missing ({missing.name}).")
    print("Open a terminal in this folder and run:   pip install -r requirements.txt")
    sys.exit(1)


SCRIPT_FOLDER = Path(__file__).resolve().parent
FILE_STEM = f"{OUTPUT_NAME}_{CITY_SLUG}"                      # e.g. cleaning_companies_casablanca
COLUMNS = ["Name", "Phone", "Email", "Website", "Address", "Source"]
DIRECTORY_DOMAIN = urlsplit(BASE_URL).netloc.lower().removeprefix("www.")
RETRY_STATUSES = {429, 500, 502, 503, 504}                    # "busy, try again later" answers

log = logging.getLogger("scraper")


# =============================================================================
#  Small helpers: screen output, logging, text clean-up
# =============================================================================

def make_console_safe() -> None:
    """Stop accented characters from crashing the print() calls on Windows."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def setup_logging() -> Path | None:
    """Send every log message to a file in LOG_FOLDER. Returns the file path."""
    log.setLevel(logging.INFO)
    log.propagate = False
    try:
        folder = SCRIPT_FOLDER / LOG_FOLDER
        folder.mkdir(parents=True, exist_ok=True)
        path = folder / f"{FILE_STEM}_{datetime.now():%Y-%m-%d}.log"
        handler = logging.FileHandler(path, encoding="utf-8")
        handler.setFormatter(logging.Formatter("%(asctime)s  %(levelname)-7s  %(message)s"))
        log.addHandler(handler)
        return path
    except OSError as problem:
        print(f"Note: the log file could not be created ({problem}). Continuing without it.")
        log.addHandler(logging.NullHandler())
        return None


def say(message: str) -> None:
    """Show a progress message in the terminal and copy it to the log file."""
    print(message, flush=True)
    if message.strip():
        log.info(message.strip())


def clean_text(text: str | None) -> str:
    """Collapse line breaks / repeated spaces into single spaces."""
    return re.sub(r"\s+", " ", text or "").strip()


def plain_key(text: str | None) -> str:
    """Lower-case, accent-free, punctuation-free version of a text, used to
    compare names and cities ("Société  ABC" == "SOCIETE ABC")."""
    decomposed = unicodedata.normalize("NFKD", text or "")
    without_accents = "".join(ch for ch in decomposed if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", " ", without_accents.casefold()).strip()


def shorten(text: str, width: int = 48) -> str:
    """Cut long names so every progress line fits on one terminal line."""
    return text if len(text) <= width else text[: width - 3] + "..."


def yes_no(value: str) -> str:
    return "yes" if value else "no"


# =============================================================================
#  Phone numbers
# =============================================================================

def normalize_phone(raw: str | None) -> str:
    """Turn any Moroccan phone spelling into the international form +212XXXXXXXXX.

    "05 22 86 08 88", "+212-522860888", "00212 522 86 08 88", "212522860888"
    all become "+212522860888". Numbers that are not Moroccan (or look wrong)
    are kept as digits so no information is lost.
    """
    text = (raw or "").strip()
    digits = re.sub(r"\D", "", text)
    if not digits:
        return ""
    international = text.startswith("+") or digits.startswith("00")
    if digits.startswith("00"):
        digits = digits[2:]

    national = ""
    if digits.startswith("212"):
        national = digits[3:].lstrip("0")           # "+212 (0)5 22..." -> "522..."
    elif digits.startswith("0") and len(digits) == 10:
        national = digits[1:]                       # "0522..." -> "522..."
    elif len(digits) == 9:
        national = digits                           # "522..." (no prefix at all)

    # A Moroccan number is 9 digits after the country code and starts with 5, 6, 7 or 8.
    if len(national) == 9 and national[0] in "5678":
        return "+212" + national
    return ("+" if international else "") + digits


def split_phones(raw: str | None) -> list[str]:
    """A field may hold several numbers ("0522.. / 0661.."): normalise each one."""
    numbers: list[str] = []
    for piece in re.split(r"\s*(?:/|;|,|\||\bou\b|\bet\b)\s*", raw or ""):
        number = normalize_phone(piece)
        if number and number not in numbers:
            numbers.append(number)
    return numbers


# =============================================================================
#  robots.txt rules (which pages a site allows programs to read)
# =============================================================================

class RobotsRules:
    """The rules of one website's robots.txt that apply to every visitor ("*").

    Understands the "*" wildcard and the "$" end-of-address marker. As in the
    official standard, the longest matching rule wins and "Allow" wins a tie.
    """

    def __init__(self, rules: list[tuple[bool, str]] | None = None,
                 crawl_delay: float = 0.0, deny_everything: bool = False) -> None:
        self.crawl_delay = crawl_delay
        self.deny_everything = deny_everything
        self._rules = [(is_allow, pattern, self._to_regex(pattern)) for is_allow, pattern in (rules or [])]

    @staticmethod
    def _to_regex(pattern: str) -> re.Pattern[str]:
        anchored = pattern.endswith("$")
        if anchored:
            pattern = pattern[:-1]
        body = "".join(".*" if ch == "*" else re.escape(ch) for ch in pattern)
        return re.compile(body + ("$" if anchored else ""))

    @classmethod
    def parse(cls, text: str) -> "RobotsRules":
        rules: list[tuple[bool, str]] = []
        crawl_delay = 0.0
        group_agents: list[str] = []      # the "User-agent" names of the block being read
        reading_agents = False            # True while we are on consecutive User-agent lines
        for raw_line in text.splitlines():
            line = raw_line.split("#", 1)[0].strip()
            if ":" not in line:
                continue
            key, value = (part.strip() for part in line.split(":", 1))
            key = key.lower()
            if key == "user-agent":
                if not reading_agents:
                    group_agents = []     # a new block starts here
                group_agents.append(value.lower())
                reading_agents = True
            elif key in ("allow", "disallow"):
                reading_agents = False
                if "*" in group_agents and value:
                    rules.append((key == "allow", value))
            elif key == "crawl-delay":
                reading_agents = False
                if "*" in group_agents:
                    try:
                        crawl_delay = max(0.0, float(value))
                    except ValueError:
                        pass
        return cls(rules, crawl_delay)

    def allows(self, url: str) -> bool:
        if self.deny_everything:
            return False
        parts = urlsplit(url)
        target = (parts.path or "/") + ("?" + parts.query if parts.query else "")
        best_length, verdict = -1, True               # no matching rule = allowed
        for is_allow, pattern, regex in self._rules:
            if regex.match(target):
                if len(pattern) > best_length or (len(pattern) == best_length and is_allow):
                    best_length, verdict = len(pattern), is_allow
        return verdict


# =============================================================================
#  Polite downloading: delay, rotating User-Agent, retries, robots.txt
# =============================================================================

@dataclass
class Page:
    status: int      # HTTP status code (200 = OK); 0 = the site could not be reached
    body: bytes      # raw page content (empty unless status is 200)
    url: str         # final address after any redirection


class PoliteHttp:
    """Downloads pages without ever raising an error to the caller."""

    def __init__(self) -> None:
        self._session = requests.Session()
        self._last_hit: dict[str, float] = {}         # host -> time of our last request
        self._robots: dict[str, RobotsRules] = {}     # "https://host" -> its rules
        self._crawl_delay: dict[str, float] = {}      # host -> delay asked by its robots.txt

    def _pause_before(self, host: str) -> None:
        """Wait so that two requests to the same site are 2-3 seconds apart."""
        last = self._last_hit.get(host)
        if last is None:
            return
        wanted = random.uniform(DELAY_MIN_SECONDS, DELAY_MAX_SECONDS)
        wanted = max(wanted, min(self._crawl_delay.get(host, 0.0), 30.0))
        remaining = wanted - (time.monotonic() - last)
        if remaining > 0:
            time.sleep(remaining)

    @staticmethod
    def _read_limited(response: requests.Response) -> bytes:
        """Read the page but never more than MAX_PAGE_BYTES."""
        content_type = response.headers.get("Content-Type", "").lower()
        if content_type and not any(kind in content_type for kind in ("html", "text", "xml")):
            return b""                                # a PDF, an image... nothing to read
        chunks, size = [], 0
        for chunk in response.iter_content(chunk_size=65536):
            chunks.append(chunk)
            size += len(chunk)
            if size >= MAX_PAGE_BYTES:
                break
        return b"".join(chunks)

    def fetch(self, url: str, retries: int | None = None) -> Page:
        """Download one page. Never raises: problems come back as a status code."""
        attempts = max(1, MAX_RETRIES if retries is None else retries)
        host = urlsplit(url).netloc.lower()
        status, final_url = 0, url
        for attempt in range(1, attempts + 1):
            self._pause_before(host)
            headers = {
                "User-Agent": random.choice(USER_AGENTS),
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
                "Accept-Language": "fr-FR,fr;q=0.9,en;q=0.8",
            }
            status, body, retry_after = 0, b"", ""
            try:
                with self._session.get(url, headers=headers, stream=True,
                                       timeout=(10, REQUEST_TIMEOUT_SECONDS)) as response:
                    status = response.status_code
                    final_url = response.url
                    retry_after = response.headers.get("Retry-After", "")
                    if status == 200:
                        body = self._read_limited(response)
            except (requests.RequestException, ValueError, OSError) as problem:
                status = 0
                log.warning("Network problem (try %d/%d) for %s: %s", attempt, attempts, url, problem)
            finally:
                self._last_hit[host] = time.monotonic()

            if status == 200:
                return Page(200, body, final_url)
            if status != 0 and status not in RETRY_STATUSES:
                log.warning("HTTP %d for %s", status, url)       # e.g. 403 / 404: retrying is useless
                return Page(status, b"", final_url)
            if attempt < attempts:
                wait = min(60, int(retry_after)) if retry_after.isdigit() else 5 * attempt
                log.warning("HTTP %d for %s - new try in %d s", status, url, wait)
                time.sleep(wait)
        log.warning("Gave up on %s after %d tries (last status %d)", url, attempts, status)
        return Page(status, b"", final_url)

    def allowed(self, url: str) -> bool:
        """True when the site's robots.txt lets us read this address."""
        parts = urlsplit(url)
        if parts.scheme not in ("http", "https") or not parts.netloc:
            return False
        root = f"{parts.scheme}://{parts.netloc}"
        rules = self._robots.get(root)
        if rules is None:
            rules = self._load_robots(root)
            self._robots[root] = rules
            self._crawl_delay[parts.netloc.lower()] = rules.crawl_delay
        return rules.allows(url)

    def _load_robots(self, root: str) -> RobotsRules:
        is_directory = urlsplit(root).netloc.lower().removeprefix("www.") == DIRECTORY_DOMAIN
        page = self.fetch(root + "/robots.txt", retries=2 if is_directory else 1)
        if page.status == 200:
            return RobotsRules.parse(page.body.decode("utf-8", errors="replace"))
        if page.status in (0, 401, 403) or page.status >= 500:
            # Site unreachable or refusing us: the careful choice is to stay away.
            log.warning("robots.txt of %s unavailable (status %d): site treated as off-limits", root, page.status)
            return RobotsRules(deny_everything=True)
        return RobotsRules()                           # 404 etc.: no robots.txt = no restriction


# =============================================================================
#  Reading the pages
# =============================================================================

def make_soup(body: bytes | str) -> BeautifulSoup:
    """Parse HTML; a broken page gives an empty document instead of an error."""
    try:
        return BeautifulSoup(body, "html.parser")
    except Exception:
        log.exception("A page could not be parsed")
        return BeautifulSoup("", "html.parser")


def listing_url(page_number: int) -> str:
    """Address of one result page: the category, filtered on the city."""
    url = (f"{BASE_URL}/fr/annuaire-entreprise/filtre/{CATEGORY_SLUG}.html"
           f"?region={REGION_SLUG}&ville%5B0%5D={CITY_SLUG}")
    return url if page_number <= 1 else f"{url}&page={page_number}"


def has_class(element: Tag, name: str) -> bool:
    return name in (element.get("class") or [])


def parse_listing(body: bytes | str) -> tuple[list[dict[str, str]], bool]:
    """Read one result page.

    Returns the businesses shown on it (name, city, address of their profile
    page) and whether a "next page" link exists.
    """
    soup = make_soup(body)
    cards: list[dict[str, str]] = []
    for title in soup.select("h5.card-title-md"):
        link = title.find("a", href=True)
        if link is None:
            continue
        href = link["href"].strip()
        # Company profiles look like /fr/annuaire-entreprise/<name> (categories end in .html).
        if not re.fullmatch(r"/fr/annuaire-entreprise/[^/?#.]+/?", href):
            continue
        # The city ("Casablanca - MAROC") is the first small paragraph after the title.
        city = ""
        for element in title.next_elements:
            if not isinstance(element, Tag):
                continue
            if element.name == "h5" and has_class(element, "card-title-md"):
                break                                  # reached the next business
            if element.name == "p" and has_class(element, "card-text"):
                match = re.match(r"^(.*?)\s*-\s*MAROC$", clean_text(element.get_text(" ")), re.IGNORECASE)
                city = match.group(1).strip() if match else ""
                break
        cards.append({"name": clean_text(link.get_text(" ")), "city": city, "url": urljoin(BASE_URL, href)})
    has_next = soup.select_one('a[rel~="next"][href]') is not None
    return cards, has_next


def format_address(raw: str) -> str:
    """ "street / 20190 / Casablanca / - / Maroc" (one item per line on the site)
    becomes "street, 20190 Casablanca, Maroc"."""
    parts: list[str] = []
    for line in raw.splitlines():
        line = re.sub(r"\s+,", ",", clean_text(line)).strip(" ,-")
        if line:
            parts.append(line)
    merged: list[str] = []
    index = 0
    while index < len(parts):
        if re.fullmatch(r"\d{5}", parts[index]) and index + 1 < len(parts):
            merged.append(f"{parts[index]} {parts[index + 1]}")      # postcode + city
            index += 2
        else:
            merged.append(parts[index])
            index += 1
    return ", ".join(merged)


def clean_website(href: str | None) -> str:
    url = (href or "").strip()
    if not url or url.startswith("#") or url.lower().startswith(("javascript:", "mailto:", "tel:")):
        return ""
    if url.startswith("//"):
        return "https:" + url
    if not re.match(r"^https?://", url, re.IGNORECASE):
        return "http://" + url
    return url


# --- Emails -------------------------------------------------------------------

EMAIL_PATTERN = re.compile(r"[A-Za-z0-9][A-Za-z0-9._%+-]*@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}")
NOT_AN_EMAIL_ENDINGS = (".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp", ".css", ".js")
PLACEHOLDER_DOMAINS = {"example.com", "exemple.com", "domain.com", "domaine.com", "email.com",
                       "yourdomain.com", "sentry.io", "wixpress.com"}
SOCIAL_HOSTS = {"facebook.com", "fb.com", "instagram.com", "linkedin.com", "twitter.com", "x.com",
                "youtube.com", "tiktok.com", "whatsapp.com", "wa.me", "google.com", "linktr.ee"}


def clean_email(candidate: str) -> str:
    """Return a tidy email address, or "" when the text is not a real one."""
    email = candidate.strip().strip(".,;:<>()[]\"'").lower()
    if not EMAIL_PATTERN.fullmatch(email) or email.endswith(NOT_AN_EMAIL_ENDINGS):
        return ""
    domain = email.rsplit("@", 1)[1]
    if any(domain == bad or domain.endswith("." + bad) for bad in PLACEHOLDER_DOMAINS):
        return ""
    return email


def extract_emails(soup: BeautifulSoup) -> list[str]:
    """Every email address visible on a page (links first, then plain text).
    Note: removes the <script>/<style> parts of the document it is given."""
    found: list[str] = []

    def add(candidate: str) -> None:
        email = clean_email(candidate)
        if email and email not in found:
            found.append(email)

    for link in soup.find_all("a", href=True):
        href = link["href"].strip()
        if href.lower().startswith("mailto:"):
            for piece in re.split(r"[,;]", unquote(href[7:].split("?", 1)[0])):
                add(piece)
    for hidden in soup(["script", "style", "noscript"]):
        hidden.decompose()
    for match in EMAIL_PATTERN.findall(soup.get_text(" ")):
        add(match)
    return found


def pick_best_email(emails: list[str], website: str) -> str:
    """Prefer the address on the company's own domain (contact@company.ma)."""
    if not emails:
        return ""
    site = urlsplit(website).netloc.lower().removeprefix("www.")
    for email in emails:
        domain = email.rsplit("@", 1)[1]
        if site and (domain == site or site.endswith("." + domain) or domain.endswith("." + site)):
            return email
    return emails[0]


def find_contact_link(soup: BeautifulSoup, page_url: str) -> str:
    """Address of the site's own "contact" page, or "" if there is none."""
    host = urlsplit(page_url).netloc.lower()
    for link in soup.find_all("a", href=True):
        href = link["href"].strip()
        if "contact" not in f"{href} {link.get_text(' ')}".lower():
            continue
        if href.startswith("#") or href.lower().startswith(("mailto:", "tel:", "javascript:")):
            continue
        full = urljoin(page_url, href).split("#", 1)[0]
        parts = urlsplit(full)
        same_page = full.rstrip("/") == page_url.split("#", 1)[0].rstrip("/")
        if parts.scheme in ("http", "https") and parts.netloc.lower() == host and not same_page:
            return full
    return ""


def find_email_on_website(http: PoliteHttp, website: str) -> str:
    """Look for a public email on the company's own site (home page, then its
    contact page). At most two pages are opened, and only if that site's
    robots.txt allows it."""
    host = urlsplit(website).netloc.lower().removeprefix("www.")
    if not host or any(host == social or host.endswith("." + social) for social in SOCIAL_HOSTS):
        return ""
    if not http.allowed(website):
        log.info("Email search skipped (robots.txt or site unreachable): %s", website)
        return ""
    home = http.fetch(website, retries=1)
    if home.status != 200 or not home.body:
        return ""
    soup = make_soup(home.body)
    contact_url = find_contact_link(soup, home.url)       # must run before extract_emails()
    emails = extract_emails(soup)
    if not emails and contact_url and http.allowed(contact_url):
        contact = http.fetch(contact_url, retries=1)
        if contact.status == 200 and contact.body:
            emails = extract_emails(make_soup(contact.body))
    return pick_best_email(emails, home.url)


def parse_company(body: bytes | str) -> dict[str, str]:
    """Read one company profile page of the directory."""
    soup = make_soup(body)

    title = soup.find("h1", attrs={"itemprop": "name"}) or soup.find("h1")
    name = clean_text(title.get_text(" ")) if title else ""

    address = ""
    if title is not None:
        paragraph = title.find_next("p", class_="card-text")     # the address follows the name
        if paragraph is not None:
            address = format_address(paragraph.get_text("\n"))

    phones: list[str] = []
    for paragraph in soup.select("p.label-tel"):
        for number in split_phones(paragraph.get_text(" ")):
            if number not in phones:
                phones.append(number)

    website_link = soup.select_one("a.website[href]")
    website = clean_website(website_link["href"]) if website_link else ""

    # The directory normally shows no email; keep one if it ever does (never its own).
    emails = [email for email in extract_emails(soup)
              if not email.rsplit("@", 1)[1].endswith(DIRECTORY_DOMAIN)]

    return {"name": name, "phone": " / ".join(phones), "email": emails[0] if emails else "",
            "website": website, "address": address}


# =============================================================================
#  The scraping run
# =============================================================================

def scrape_company(http: PoliteHttp, card: dict[str, str]) -> tuple[dict[str, str] | None, str]:
    """Collect one business. Returns (row, "") or (None, reason) where reason
    is "robots", "download" or "city"."""
    url = card["url"]
    if not http.allowed(url):
        return None, "robots"
    page = http.fetch(url)
    if page.status != 200 or not page.body:
        return None, "download"
    details = parse_company(page.body)

    # The result page did not say where the business is: check its address.
    if not card["city"] and details["address"] and plain_key(CITY_NAME) not in plain_key(details["address"]):
        return None, "city"

    email = details["email"]
    if not email and details["website"] and FIND_EMAIL_ON_COMPANY_WEBSITE:
        try:
            email = find_email_on_website(http, details["website"])
        except Exception:
            log.exception("Email search failed for %s", details["website"])
            email = ""

    row = {
        "Name": card["name"] or details["name"],
        "Phone": details["phone"],
        "Email": email,
        "Website": details["website"],
        "Address": details["address"],
        "Source": url,
    }
    return row, ""


def scrape(http: PoliteHttp, rows: list[dict[str, str]], stats: dict[str, int],
           max_pages: int, max_companies: int) -> None:
    """Walk through the result pages and fill `rows` (so that everything
    collected so far survives if the run is interrupted)."""
    say("Checking the directory's robots.txt rules ...")
    if not http.allowed(listing_url(1)):
        say("STOPPED: the directory's robots.txt does not allow these pages to be read "
            "automatically (or the site is unreachable). Nothing was downloaded.")
        return
    say("OK - reading these pages is allowed.")

    seen_urls: set[str] = set()
    failures_in_a_row = 0
    target_city = plain_key(CITY_NAME)

    for page_number in range(1, max_pages + 1):
        page = http.fetch(listing_url(page_number))
        if page.status != 200:
            reason = "site unreachable" if page.status == 0 else f"HTTP error {page.status}"
            say(f"\nPage {page_number} could not be loaded ({reason}). Stopping here.")
            break

        cards, has_next = parse_listing(page.body)
        fresh: list[dict[str, str]] = []
        for card in cards:
            if card["url"] not in seen_urls:              # sponsored listings repeat on every page
                seen_urls.add(card["url"])
                fresh.append(card)
        if not fresh:
            if page_number == 1:
                say(f"\nNo business was found for this category in {CITY_NAME}. If you changed the CONFIG "
                    "section, check that CATEGORY_SLUG is spelled exactly as in the kerix.net address.")
            else:
                say(f"\nPage {page_number}: no new listings - the end of the list was reached.")
            break
        say(f"\nPage {page_number} - {len(fresh)} listings")

        for card in fresh:
            if max_companies and len(rows) >= max_companies:
                say(f"\nReached the limit of {max_companies} businesses.")
                return
            stats["listings"] += 1
            label = shorten(card["name"])

            if card["city"] and plain_key(card["city"]) != target_city:
                stats["other_city"] += 1
                say(f"  [skip] {label} - located in {card['city']}, not {CITY_NAME}")
                continue

            try:
                row, problem = scrape_company(http, card)
            except Exception:
                log.exception("Unexpected problem with %s", card["url"])
                row, problem = None, "download"

            if problem == "download":
                stats["failed"] += 1
                failures_in_a_row += 1
                say(f"  [fail] {label} - its page could not be read (details in the log file)")
                if failures_in_a_row >= MAX_FAILURES_IN_A_ROW:
                    say(f"\nSTOPPED: {MAX_FAILURES_IN_A_ROW} pages in a row failed. The directory may be "
                        "down or may be limiting access - please try again later.")
                    return
                continue
            failures_in_a_row = 0
            if problem == "robots":
                stats["failed"] += 1
                say(f"  [skip] {label} - robots.txt does not allow reading its page")
                continue
            if problem == "city" or row is None:
                stats["other_city"] += 1
                say(f"  [skip] {label} - not located in {CITY_NAME}")
                continue

            rows.append(row)
            say(f"  [{len(rows):>3}] {label} | phone: {yes_no(row['Phone'])} | "
                f"email: {yes_no(row['Email'])} | website: {yes_no(row['Website'])}")

        if not has_next:
            say("\nNo further page - the whole list has been read.")
            break
    else:
        say(f"\nStopped after {max_pages} page(s), as configured (MAX_PAGES).")


# =============================================================================
#  Cleaning the data and writing the Excel file
# =============================================================================

def excel_safe(value: str) -> str:
    """A text starting with "=" would be run as a formula by Excel: neutralise it."""
    return "'" + value if value.startswith("=") else value


def build_dataframe(rows: list[dict[str, str]]) -> tuple[pd.DataFrame, int, int]:
    """Turn the collected rows into a clean table.

    Returns (table, number of empty rows removed, number of duplicates removed).
    """
    table = pd.DataFrame(rows, columns=COLUMNS).fillna("")
    for column in COLUMNS:
        table[column] = table[column].astype(str).str.strip().map(excel_safe)

    # 1) Skip empty rows: no name, or a name with no contact detail at all.
    collected = len(table)
    has_name = table["Name"] != ""
    has_contact = (table[["Phone", "Email", "Website", "Address"]] != "").any(axis=1)
    table = table[has_name & has_contact]
    empty_removed = collected - len(table)

    # 2) Remove duplicates: the same profile page twice, or the same name with
    #    the same phone number (or the same address when there is no phone).
    before = len(table)
    table = table[~table["Source"].duplicated() | (table["Source"] == "")]
    name_key = table["Name"].map(plain_key)
    contact_key = table["Phone"].where(table["Phone"] != "", table["Address"].map(plain_key))
    is_duplicate = pd.DataFrame({"name": name_key, "contact": contact_key}).duplicated(keep="first")
    table = table[~is_duplicate]

    return table.reset_index(drop=True), empty_removed, before - len(table)


def write_excel(table: pd.DataFrame, path: Path) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        table.to_excel(writer, index=False, sheet_name="Businesses")
        sheet = writer.sheets["Businesses"]
        sheet.freeze_panes = "A2"                      # header stays visible while scrolling
        sheet.auto_filter.ref = sheet.dimensions       # filter arrows on the header
        for index, column in enumerate(table.columns, start=1):
            longest = max([len(str(column))] + [len(str(value)) for value in table[column]])
            sheet.column_dimensions[get_column_letter(index)].width = min(60, longest + 2)


def save_excel(table: pd.DataFrame, suffix: str = "") -> Path:
    """Write the .xlsx file and return where it was saved. `suffix` keeps a
    --quick trial from replacing the file of a full run made the same day."""
    folder = SCRIPT_FOLDER / OUTPUT_FOLDER
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f"{FILE_STEM}_{datetime.now():%Y-%m-%d}{suffix}.xlsx"
    try:
        write_excel(table, path)
        return path
    except PermissionError:
        # The file is probably open in Excel: save under another name instead of failing.
        spare = folder / f"{FILE_STEM}_{datetime.now():%Y-%m-%d_%H%M%S}{suffix}.xlsx"
        log.warning("%s is locked (open in Excel?) - saving as %s", path.name, spare.name)
        write_excel(table, spare)
        return spare


def save_csv(table: pd.DataFrame, excel_path: Path) -> Path | None:
    """Save the same list as plain text next to the Excel file, so it can be
    read on a computer without Excel (Notepad, any editor, Google Sheets)."""
    path = excel_path.with_suffix(".csv")
    try:
        table.to_csv(path, index=False, encoding="utf-8-sig")
        return path
    except OSError as problem:
        log.warning("The .csv copy could not be written: %s", problem)
        return None


# =============================================================================
#  The 3 built-in test cases  (run with:  python <this file> --test)
# =============================================================================

SAMPLE_RESULT_PAGE = """
<div class="card mt-2"><div class="card-body">
  <h5 class="card-title card-title-md">
    <a href="/fr/annuaire-entreprise/atlas-clean">ATLAS CLEAN <span>(atlas   nettoyage)</span></a></h5>
  <p class="card-text"><img alt="" src="/assets/img/country/morocco.png">
     Casablanca
     - MAROC</p>
  <p class="card-text">Nettoyage industriel</p>
  <a href="/fr/annuaire-entreprise/atlas-clean" class="btn">Voir plus</a>
</div></div>
<div class="card mt-2"><div class="card-body">
  <h5 class="card-title card-title-md"><a href="/fr/annuaire-entreprise/doukkala-net">DOUKKALA NET</a></h5>
  <p class="card-text"> El Jadida
     -
     MAROC</p>
</div></div>
<h5 class="card-title card-title-md"><a href="/fr/annuaire-entreprise/nettoyage-industriel.html">A category, not a company</a></h5>
<ul class="pagination"><li><a class="page-link" rel="next" href="/fr/annuaire-entreprise/filtre/x.html?page=2">suivant</a></li></ul>
"""

SAMPLE_COMPANY_PAGE = """
<h1 itemprop="name" class="card-title card-title-md mt-2">Atlas Clean
   <span> (Atlas Nettoyage) </span></h1>
<div><img alt="" src="/assets/img/country/morocco.png"/>
  <p class="card-text">
     bd Zerktouni , imm. 12, 3° étg.
     20100
     Casablanca
     -
     Maroc </p></div>
<div class="collapse"><p class="label-tel">
     +212-522000001 / 06 61 00 00 02
  </p></div>
<a class="btn btn-down website" href="https://www.atlasclean.example.ma" target="_blank">Site Web</a>
<script>var library = "tool@1.7.1";</script>
"""


def expect(actual: object, expected: object, what: str) -> None:
    if actual != expected:
        raise AssertionError(f"{what}: expected {expected!r} but got {actual!r}")


def test_phone_numbers() -> None:
    cases = {
        "05 22 86 08 88": "+212522860888",         # local spelling with spaces
        "+212-600251169": "+212600251169",         # the directory's own spelling
        "00212 661 12 34 56": "+212661123456",     # 00 instead of +
        "2120630991830": "+212630991830",          # country code followed by a 0
        "(+212) 05.22.50.38.00": "+212522503800",  # brackets and dots
        "+33 1 23 45 67 89": "+33123456789",       # foreign number: kept, not forced to +212
        "": "",                                    # nothing in, nothing out
    }
    for raw, wanted in cases.items():
        expect(normalize_phone(raw), wanted, f"normalize_phone({raw!r})")
    expect(split_phones("0522 00 00 01 / 0661000002"), ["+212522000001", "+212661000002"], "two numbers in one field")


def test_page_reading() -> None:
    cards, has_next = parse_listing(SAMPLE_RESULT_PAGE)
    expect(len(cards), 2, "businesses found on the result page (the category link must be ignored)")
    expect(cards[0], {"name": "ATLAS CLEAN (atlas nettoyage)", "city": "Casablanca",
                      "url": BASE_URL + "/fr/annuaire-entreprise/atlas-clean"}, "first business")
    expect(cards[1]["city"], "El Jadida", "city of the second business")
    expect(has_next, True, "next-page link detected")

    details = parse_company(SAMPLE_COMPANY_PAGE)
    expect(details["name"], "Atlas Clean (Atlas Nettoyage)", "company name")
    expect(details["address"], "bd Zerktouni, imm. 12, 3° étg., 20100 Casablanca, Maroc", "address")
    expect(details["phone"], "+212522000001 / +212661000002", "phones")
    expect(details["website"], "https://www.atlasclean.example.ma", "website")
    expect(details["email"], "", "no email on the page (text inside <script> must be ignored)")

    contact_page = make_soup('<a href="mailto:Contact@Atlas.ma?subject=Devis">Email</a> <img src="logo@2x.png"> '
                             "ou info@atlas.ma. <script>x='bot@tracker.io'</script>")
    expect(extract_emails(contact_page), ["contact@atlas.ma", "info@atlas.ma"], "emails on a contact page")


def test_cleaning() -> None:
    def row(name: str, phone: str = "", address: str = "", source: str = "") -> dict[str, str]:
        return {"Name": name, "Phone": phone, "Email": "", "Website": "", "Address": address, "Source": source}

    rows = [
        row("Atlas Clean", "+212522000001", "bd Zerktouni, Casablanca"),
        row("ATLAS  CLÉAN", "+212522000001", "Bd Zerktouni"),       # duplicate: same name + phone
        row("Atlas Clean", "+212522000099", "Ain Sebaa"),           # other phone = other branch: kept
        row("", "+212522000002", "rue 1"),                          # empty row: no name
        row("Ghost Company"),                                       # empty row: no contact detail
        row("Sud Net", "", "12 rue Ibn Sina, Casablanca"),
        row("Sud Net", "", "12, Rue IBN SINA - Casablanca"),        # duplicate: same name + address
        row("=CMD()", "+212522000003", "rue 2"),                    # must not become an Excel formula
    ]
    table, empty_removed, duplicates_removed = build_dataframe(rows)
    expect(list(table["Name"]), ["Atlas Clean", "Atlas Clean", "Sud Net", "'=CMD()"], "names kept, in order")
    expect(empty_removed, 2, "empty rows removed")
    expect(duplicates_removed, 2, "duplicates removed")
    expect(list(table.columns), COLUMNS, "column order")


def run_self_tests() -> int:
    tests = [
        ("Test 1 - phone numbers are normalised", test_phone_numbers),
        ("Test 2 - directory pages are read correctly", test_page_reading),
        ("Test 3 - duplicates and empty rows are removed", test_cleaning),
    ]
    failed = 0
    for title, test in tests:
        try:
            test()
            say(f"PASS   {title}")
        except AssertionError as problem:
            failed += 1
            say(f"FAIL   {title}\n       {problem}")
        except Exception as problem:
            failed += 1
            log.exception("Test crashed: %s", title)
            say(f"ERROR  {title}\n       {problem!r}")
    say("\nALL 3 TESTS PASSED" if not failed else f"\n{failed} TEST(S) FAILED")
    return 1 if failed else 0


# =============================================================================
#  Main program
# =============================================================================

def main() -> int:
    make_console_safe()
    parser = argparse.ArgumentParser(description=f"Collect {BUSINESS_LABEL} in {CITY_NAME} into an Excel file.")
    parser.add_argument("--quick", action="store_true", help="short trial: first page only, 5 businesses")
    parser.add_argument("--test", action="store_true", help="run the 3 built-in test cases (no internet needed)")
    options = parser.parse_args()

    log_path = setup_logging()
    if options.test:
        return run_self_tests()

    max_pages = 1 if options.quick else max(1, int(MAX_PAGES))
    max_companies = 5 if options.quick else max(0, int(MAX_COMPANIES))
    started = time.monotonic()

    say("=" * 70)
    say(f" {BUSINESS_LABEL} in {CITY_NAME}  -  source: {DIRECTORY_DOMAIN}")
    say(f" Up to {max_pages} page(s)" + (f", {max_companies} businesses max" if max_companies else "")
        + f"  |  {DELAY_MIN_SECONDS:g}-{DELAY_MAX_SECONDS:g} s pause between requests")
    say(" Press Ctrl+C at any time to stop: what was collected is still saved.")
    say("=" * 70)

    rows: list[dict[str, str]] = []
    stats = {"listings": 0, "other_city": 0, "failed": 0}
    try:
        scrape(PoliteHttp(), rows, stats, max_pages, max_companies)
    except KeyboardInterrupt:
        say("\nStopped by you (Ctrl+C). Saving what was collected so far ...")
    except Exception:
        log.exception("Unexpected error during the run")
        say("\nSomething unexpected went wrong (details are in the log file). "
            "Saving what was collected so far ...")

    exit_code = 0
    saved_path: Path | None = None
    csv_path: Path | None = None
    table, empty_removed, duplicates_removed = None, 0, 0
    try:
        table, empty_removed, duplicates_removed = build_dataframe(rows)
        if len(table):
            saved_path = save_excel(table, "_quick" if options.quick else "")
            if ALSO_SAVE_CSV:
                csv_path = save_csv(table, saved_path)
    except Exception:
        log.exception("The Excel file could not be written")
        say("\nThe Excel file could not be written (details are in the log file).")
        exit_code = 1

    minutes, seconds = divmod(int(time.monotonic() - started), 60)
    say("\n" + "-" * 70)
    say(f" Listings looked at      : {stats['listings']}")
    say(f" Not in {CITY_NAME:<16} : {stats['other_city']}")
    say(f" Pages that failed       : {stats['failed']}")
    say(f" Empty rows removed      : {empty_removed}")
    say(f" Duplicates removed      : {duplicates_removed}")
    if table is not None:
        say(f" Businesses saved        : {len(table)}"
            f"  (with phone: {(table['Phone'] != '').sum()}, with email: {(table['Email'] != '').sum()},"
            f" with website: {(table['Website'] != '').sum()})")
    say(f" Time taken              : {minutes} min {seconds} s")
    if saved_path:
        say(f" Excel file              : {saved_path}")
        if csv_path:
            say(f" Text copy (.csv)        : {csv_path}")
    elif exit_code == 0:
        say(" Excel file              : not created (no business was collected)")
    if log_path:
        say(f" Log file                : {log_path}")
    say("-" * 70)
    return exit_code


if __name__ == "__main__":
    try:
        code = main()
    except KeyboardInterrupt:
        print("\nStopped.")
        code = 130
    except Exception as problem:                       # last safety net: never show a raw crash
        log.exception("Fatal error")
        print(f"\nThe program had to stop: {problem!r}. Details are in the log file.")
        code = 1
    sys.exit(code)
