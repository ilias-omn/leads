#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Business Finder - a small website that runs on your own computer
================================================================
Search businesses of one type in any city of the world and download the list
as Excel (.xlsx) or text (.csv): name, phone, email, website, address.

Two sources:
  * Worldwide - OpenStreetMap, the free world map (data (c) OpenStreetMap
    contributors, free to use under the ODbL licence). Read through its
    official API, no scraping.
  * Morocco   - kerix.net, a Moroccan business directory (more complete for
    Morocco). Uses the scrape_..._casablanca.py files in this folder.

HOW TO RUN (details in README.md)
    Double-click start_app.bat        (Windows)
    or:  python app.py                then your browser opens the site
    python app.py --test              3 test cases, no internet needed

Everything you may want to change is in the CONFIG section below.
"""
from __future__ import annotations

# =============================================================================
#  CONFIG
# =============================================================================

# --- The local website --------------------------------------------------------
HOST = "127.0.0.1"                 # 127.0.0.1 = only this computer can open the site
PORT = 8765                        # if busy, the next free port is used
OPEN_BROWSER = True                # open the site in the browser automatically

# --- Searches -----------------------------------------------------------------
DEFAULT_MAX_RESULTS = 300          # value pre-filled in the form
MAX_RESULTS_LIMIT = 3000           # highest value accepted
EMAIL_LOOKUP_LIMIT = 150           # max company websites visited per search to find emails
SEARCH_RADIUS_METERS = 10000       # used when a place has no boundary on the map (a village...)

# --- OpenStreetMap servers (free, public; please keep usage reasonable) -------
NOMINATIM_URL = "https://nominatim.openstreetmap.org/search"      # finds the city
OVERPASS_ENDPOINTS = [                                            # finds the businesses; if one
    "https://overpass-api.de/api/interpreter",                    # is busy the next one is tried
    "https://maps.mail.ru/osm/tools/overpass/api/interpreter",
    "https://overpass.kumi.systems/api/interpreter",
    "https://overpass.private.coffee/api/interpreter",
]
OVERPASS_TIMEOUT_SECONDS = 180
REQUEST_TIMEOUT_SECONDS = 30
APP_USER_AGENT = "BusinessFinder/1.0 (local desktop app; python-requests)"

# --- Files (folders are created next to this file) ----------------------------
OUTPUT_FOLDER = "output"
LOG_FOLDER = "logs"
KEEP_LAST_SEARCHES = 20            # older searches are forgotten by the site (files stay)

# --- Business types -----------------------------------------------------------
# label: shown in the list
# osm:   OpenStreetMap tags (see https://wiki.openstreetmap.org/wiki/Map_features)
# kerix: category name in kerix.net addresses (Morocco source), or None
BUSINESS_TYPES = [
    {"label": "Accountants", "osm": ["office=accountant"], "kerix": "experts-comptables-dnec-dec"},
    {"label": "Air conditioning", "osm": ["craft=hvac"], "kerix": "climatisation-conditionnement-dair"},
    {"label": "Aluminium / PVC joinery", "osm": ["craft=window_construction"], "kerix": "menuiserie-aluminium-acier-pvc"},
    {"label": "Architects", "osm": ["office=architect"], "kerix": "architectes"},
    {"label": "Bakeries", "osm": ["shop=bakery"], "kerix": None},
    {"label": "Banks", "osm": ["amenity=bank"], "kerix": None},
    {"label": "Bars and pubs", "osm": ["amenity=bar", "amenity=pub"], "kerix": None},
    {"label": "Beauty salons", "osm": ["shop=beauty"], "kerix": "instituts-de-beaute"},
    {"label": "Cafes", "osm": ["amenity=cafe"], "kerix": None},
    {"label": "Car dealers", "osm": ["shop=car"], "kerix": "automobiles"},
    {"label": "Car rental", "osm": ["amenity=car_rental"], "kerix": "location-de-voitures"},
    {"label": "Car repair / garages", "osm": ["shop=car_repair"], "kerix": None},
    {"label": "Carpenters", "osm": ["craft=carpenter"], "kerix": None},
    {"label": "Cleaning companies", "osm": ["craft=cleaning", "office=cleaning"], "kerix": "nettoyage-entreprises"},
    {"label": "Clinics", "osm": ["amenity=clinic"], "kerix": "cliniques-privees"},
    {"label": "Clothes shops", "osm": ["shop=clothes"], "kerix": None},
    {"label": "Communication / advertising agencies", "osm": ["office=advertising_agency"], "kerix": "agences-de-communication"},
    {"label": "Dentists", "osm": ["amenity=dentist", "healthcare=dentist"], "kerix": None},
    {"label": "Doctors", "osm": ["amenity=doctors"], "kerix": None},
    {"label": "Driving schools", "osm": ["amenity=driving_school"], "kerix": None},
    {"label": "Electricians", "osm": ["craft=electrician"], "kerix": "electricite-installations"},
    {"label": "Electronics shops", "osm": ["shop=electronics"], "kerix": None},
    {"label": "Event organisers", "osm": [], "kerix": "evenementiel-organisateurs"},
    {"label": "Fast food", "osm": ["amenity=fast_food"], "kerix": None},
    {"label": "Florists", "osm": ["shop=florist"], "kerix": None},
    {"label": "Furniture shops", "osm": ["shop=furniture"], "kerix": "meubles-de-bureau"},
    {"label": "Gyms", "osm": ["leisure=fitness_centre"], "kerix": None},
    {"label": "Hairdressers", "osm": ["shop=hairdresser"], "kerix": None},
    {"label": "Hardware stores", "osm": ["shop=hardware", "shop=doityourself"], "kerix": None},
    {"label": "Hotels", "osm": ["tourism=hotel"], "kerix": "hotels-4-et-5"},
    {"label": "Insurance", "osm": ["office=insurance"], "kerix": "assurances-courtiers"},
    {"label": "Interior architects", "osm": [], "kerix": "architectes-dinterieur"},
    {"label": "IT companies", "osm": ["office=it"], "kerix": None},
    {"label": "Language schools", "osm": ["amenity=language_school"], "kerix": None},
    {"label": "Lawyers", "osm": ["office=lawyer"], "kerix": "avocats-daffaires-juristes-daffaires"},
    {"label": "Moving companies", "osm": ["office=moving_company"], "kerix": "demenagements"},
    {"label": "Notaries", "osm": ["office=notary"], "kerix": "notaires"},
    {"label": "Opticians", "osm": ["shop=optician"], "kerix": None},
    {"label": "Painters", "osm": ["craft=painter"], "kerix": None},
    {"label": "Pharmacies", "osm": ["amenity=pharmacy"], "kerix": None},
    {"label": "Photographers", "osm": ["craft=photographer", "shop=photo"], "kerix": None},
    {"label": "Plumbers", "osm": ["craft=plumber"], "kerix": "plomberie-installateurs"},
    {"label": "Real estate agencies", "osm": ["office=estate_agent"], "kerix": "agences-immobilieres-conseils"},
    {"label": "Restaurants", "osm": ["amenity=restaurant"], "kerix": "restaurants-et-traiteurs"},
    {"label": "Security companies", "osm": [], "kerix": "surveillance-gardiennage-et-securite-services"},
    {"label": "Supermarkets", "osm": ["shop=supermarket"], "kerix": None},
    {"label": "Temp / recruitment agencies", "osm": ["office=employment_agency"], "kerix": "interim-agences-generalistes"},
    {"label": "Travel agencies", "osm": ["shop=travel_agency", "office=travel_agent"], "kerix": "agences-de-voyage"},
    {"label": "Veterinarians", "osm": ["amenity=veterinary"], "kerix": None},
    {"label": "Web development agencies", "osm": [], "kerix": "web-developpement"},
]

# --- Moroccan cities available with the kerix.net source ----------------------
# city shown -> (city name in kerix.net addresses, region name in kerix.net addresses)
KERIX_CITIES = {
    "Casablanca": ("casablanca", "casablanca"),
    "Mohammedia": ("mohammedia", "casablanca"),
    "Bouskoura": ("bouskoura", "casablanca"),
    "Rabat": ("rabat", "rabat-sale-zemmour-zaer"),
    "Salé": ("sale", "rabat-sale-zemmour-zaer"),
    "Témara": ("temara", "rabat-sale-zemmour-zaer"),
    "Marrakech": ("marrakech", "marrakech-tensift-al-haouz"),
    "Essaouira": ("essaouira", "marrakech-tensift-al-haouz"),
    "Tanger": ("tanger", "tanger-tetouan"),
    "Agadir": ("agadir", "souss-massa-draa"),
    "Inezgane": ("inezgane", "souss-massa-draa"),
    "El Jadida": ("el-jadida", "doukkala-abda"),
    "Safi": ("safi", "doukkala-abda"),
    "Fès": ("fes", "fes-boulemane"),
    "Oujda": ("oujda", "loriental"),
    "Nador": ("nador", "loriental"),
    "Kénitra": ("kenitra", "gharb-chrarda-beni-hssen"),
    "Berrechid": ("berrechid", "chaouia-ouardigha"),
    "Khouribga": ("khouribga", "chaouia-ouardigha"),
    "Laayoune": ("laayoune", "laayoune-boujdour-sakia-el-hamra"),
}

# =============================================================================
#  END OF CONFIG
# =============================================================================

import sys

if sys.version_info < (3, 11):
    print("This program needs Python 3.11 or newer: https://www.python.org/downloads/")
    sys.exit(1)

import argparse
import importlib.util
import json
import logging
import re
import socket
import tempfile
import threading
import time
import unicodedata
import uuid
import webbrowser
from datetime import datetime
from pathlib import Path

try:
    import openpyxl  # noqa: F401  (pandas needs it for .xlsx)
    import pandas as pd
    import phonenumbers
    import requests
    from flask import Flask, abort, jsonify, request, send_from_directory
    from openpyxl.utils import get_column_letter
except ImportError as missing:
    print(f"A required package is missing ({missing.name}).")
    print("Open a terminal in this folder and run:   pip install -r requirements.txt")
    sys.exit(1)

SCRIPT_FOLDER = Path(__file__).resolve().parent
COLUMNS = ["Name", "Category", "Phone", "Email", "Website", "Address", "Source"]   # saved in the files
ROW_FIELDS = COLUMNS + ["Lat", "Lon"]           # also kept for the map on the page (not saved)
CONTACT_KEYS = ["phone", "contact:phone", "mobile", "contact:mobile",
                "email", "contact:email", "website", "contact:website"]
TYPES_BY_LABEL = {item["label"]: item for item in BUSINESS_TYPES}
CUSTOM_TYPE = "__custom__"
# Countries that write the house number after the street name ("Hauptstr. 5").
NUMBER_AFTER_STREET = {"de", "at", "ch", "nl", "be", "it", "es", "pt", "pl", "cz", "sk", "se", "no",
                       "dk", "fi", "is", "hr", "si", "rs", "ba", "hu", "ro", "bg", "gr", "tr", "ru",
                       "ua", "ar", "br", "cl", "mx", "co", "pe"}

log = logging.getLogger("finder")


class FinderError(Exception):
    """A problem to explain to the user in plain words."""


class JobStopped(BaseException):
    """Raised inside a search when the user presses Stop. Derived from
    BaseException so the Morocco engine's 'except Exception' does not swallow it."""


# =============================================================================
#  Logging and small helpers
# =============================================================================

def make_console_safe() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def setup_logging() -> Path | None:
    """Log to logs/app_YYYY-MM-DD.log (also catches the Morocco engine's log)."""
    logging.getLogger("werkzeug").setLevel(logging.ERROR)      # hide one line per page request
    try:
        folder = SCRIPT_FOLDER / LOG_FOLDER
        folder.mkdir(parents=True, exist_ok=True)
        path = folder / f"app_{datetime.now():%Y-%m-%d}.log"
        handler = logging.FileHandler(path, encoding="utf-8")
        handler.setFormatter(logging.Formatter("%(asctime)s  %(levelname)-7s  %(message)s"))
        for name in ("finder", "scraper"):
            logger = logging.getLogger(name)
            logger.setLevel(logging.INFO)
            logger.propagate = False
            logger.addHandler(handler)
        return path
    except OSError as problem:
        print(f"Note: the log file could not be created ({problem}).")
        return None


def clean_text(text: object) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip()


def plain_key(text: str | None) -> str:
    """Accent-free, lower-case, punctuation-free text used to spot duplicates."""
    decomposed = unicodedata.normalize("NFKD", text or "")
    without_accents = "".join(ch for ch in decomposed if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", " ", without_accents.casefold()).strip()


def safe_filename(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", plain_key(text)).strip("_")[:60] or "results"


# =============================================================================
#  Turning OpenStreetMap data into clean rows
# =============================================================================

EMAIL_PATTERN = re.compile(r"[A-Za-z0-9][A-Za-z0-9._%+-]*@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}")


def normalize_phone_intl(raw: str, country_code: str = "") -> str:
    """Any spelling of a phone number -> international form (+33612345678).
    Numbers that cannot be understood are kept with their digits only."""
    text = (raw or "").strip()
    if not re.search(r"\d", text):
        return ""
    try:
        number = phonenumbers.parse(text, (country_code or "").upper() or None)
        if phonenumbers.is_possible_number(number):
            return phonenumbers.format_number(number, phonenumbers.PhoneNumberFormat.E164)
    except phonenumbers.NumberParseException:
        pass
    digits = re.sub(r"\D", "", text)
    return ("+" if text.startswith("+") else "") + digits


def split_phone_field(raw: str, country_code: str) -> list[str]:
    numbers: list[str] = []
    for piece in re.split(r"\s*[;,/|]\s*|\s+(?:or|ou|oder|o)\s+", raw or ""):
        number = normalize_phone_intl(piece, country_code)
        if number and number not in numbers:
            numbers.append(number)
    return numbers


def first_email(*fields: str) -> str:
    for field in fields:
        for match in EMAIL_PATTERN.findall(field or ""):
            return match.lower()
    return ""


def clean_website(url: str) -> str:
    url = (url or "").strip().split(";")[0].strip()
    if not url:
        return ""
    if url.startswith("//"):
        return "https:" + url
    if not re.match(r"^https?://", url, re.IGNORECASE):
        return "http://" + url
    return url


def build_address(tags: dict[str, str], country_code: str = "") -> str:
    """Address from OpenStreetMap 'addr:*' tags, written the local way."""
    if tags.get("addr:full"):
        return clean_text(tags["addr:full"])
    number = clean_text(tags.get("addr:housenumber"))
    street = clean_text(tags.get("addr:street") or tags.get("addr:place"))
    if number and street:
        street_line = f"{street} {number}" if country_code.lower() in NUMBER_AFTER_STREET else f"{number} {street}"
    else:
        street_line = street
    city_line = " ".join(x for x in (clean_text(tags.get("addr:postcode")),
                                      clean_text(tags.get("addr:city"))) if x)
    parts = [street_line, clean_text(tags.get("addr:suburb")) if not street_line else "", city_line]
    return ", ".join(p for p in parts if p)


def element_to_row(element: dict, category: str, country_code: str) -> dict[str, str]:
    tags = element.get("tags") or {}
    name = next((clean_text(tags[k]) for k in ("name", "brand", "operator", "name:en", "name:fr")
                 if tags.get(k)), "")
    phones: list[str] = []
    for key in ("phone", "contact:phone", "mobile", "contact:mobile"):
        for number in split_phone_field(tags.get(key, ""), country_code):
            if number not in phones:
                phones.append(number)
    return {
        "Name": name,
        "Category": category,
        "Phone": " / ".join(phones),
        "Email": first_email(tags.get("email", ""), tags.get("contact:email", "")),
        "Website": clean_website(tags.get("website") or tags.get("contact:website") or tags.get("url") or ""),
        "Address": build_address(tags, country_code),
        "Source": f"https://www.openstreetmap.org/{element.get('type', 'node')}/{element.get('id', '')}",
        "Lat": str(element.get("lat", (element.get("center") or {}).get("lat", ""))),
        "Lon": str(element.get("lon", (element.get("center") or {}).get("lon", ""))),
    }


# =============================================================================
#  Talking to OpenStreetMap
# =============================================================================

HTTP = requests.Session()
HTTP.headers.update({"User-Agent": APP_USER_AGENT, "Accept-Language": "en,fr;q=0.8"})
_nominatim_lock = threading.Lock()
_nominatim_last = 0.0


def find_place(city: str) -> dict:
    """Ask OpenStreetMap where the city is (max 1 request per second, as its rules ask)."""
    global _nominatim_last
    with _nominatim_lock:
        wait = 1.1 - (time.monotonic() - _nominatim_last)
        if wait > 0:
            time.sleep(wait)
        try:
            response = HTTP.get(NOMINATIM_URL, timeout=REQUEST_TIMEOUT_SECONDS,
                                params={"q": city, "format": "jsonv2", "limit": 5, "addressdetails": 1})
            results = response.json() if response.ok else None
        except (requests.RequestException, ValueError) as problem:
            log.warning("Place search failed: %s", problem)
            results = None
        finally:
            _nominatim_last = time.monotonic()
    if results is None:
        raise FinderError("The map server could not be reached. Check your internet connection and try again.")
    if not results:
        raise FinderError(f'"{city}" was not found on the map. Check the spelling, or add the country '
                          '(for example "Lyon, France").')
    return choose_place(results)


def choose_place(results: list[dict]) -> dict:
    """Prefer a result with a boundary (a real city area) over a single point."""
    with_boundary = [r for r in results if r.get("osm_type") == "relation"]
    return with_boundary[0] if with_boundary else results[0]


def tag_filter(tag: str) -> str:
    """'shop=bakery' -> '"shop"="bakery"' ; 'shop' -> '"shop"'."""
    key, _, value = tag.partition("=")
    return f'"{key.strip()}"="{value.strip()}"' if value.strip() else f'"{key.strip()}"'


def build_overpass_query(tags: list[str], place: dict, limit: int, only_with_contact: bool) -> str:
    osm_type, osm_id = place.get("osm_type"), int(place.get("osm_id", 0))
    if osm_type in ("relation", "way"):
        area_id = (3600000000 if osm_type == "relation" else 2400000000) + osm_id
        head, scope = f"area(id:{area_id})->.a;", "(area.a)"
    else:
        head, scope = "", f"(around:{SEARCH_RADIUS_METERS},{float(place['lat'])},{float(place['lon'])})"
    statements = []
    for tag in tags:
        if only_with_contact:      # one line per contact field: the server keeps only those that have one
            statements += [f'nwr[{tag_filter(tag)}]["{key}"]{scope};' for key in CONTACT_KEYS]
        else:
            statements.append(f"nwr[{tag_filter(tag)}]{scope};")
    return f"[out:json][timeout:{OVERPASS_TIMEOUT_SECONDS}];{head}({''.join(statements)});out center tags {limit};"


def run_overpass(query: str, job: "Job") -> list[dict]:
    last_problem = ""
    for endpoint in OVERPASS_ENDPOINTS:
        job.check_stop()
        try:
            response = HTTP.post(endpoint, data={"data": query}, timeout=OVERPASS_TIMEOUT_SECONDS + 30)
        except requests.RequestException as problem:
            last_problem = "no answer"
            log.warning("Overpass %s failed: %s", endpoint, problem)
            job.log("  Map server did not answer, trying another one ...")
            continue
        if response.status_code == 200:
            try:
                data = response.json()
            except ValueError:
                last_problem = "unreadable answer"
                continue
            remark = str(data.get("remark", ""))
            if "error" in remark.lower() and not data.get("elements"):
                log.warning("Overpass remark: %s", remark)
                raise FinderError("The map server needed too long for this search. Try a lower "
                                  "'Max results' or a smaller city.")
            return data.get("elements", [])
        last_problem = f"HTTP {response.status_code}"
        log.warning("Overpass %s answered %s", endpoint, last_problem)
        if response.status_code == 400:
            raise FinderError("The map server did not understand this search. If you typed your own "
                              "type, check it looks like  shop=bicycle")
        job.log(f"  Map server busy ({last_problem}), trying again ...")
        job.sleep(5)
    raise FinderError(f"The map servers are not answering right now ({last_problem}). "
                      "Please try again in a few minutes.")


# =============================================================================
#  The Morocco engine (the kerix.net scraper scripts in this folder)
# =============================================================================

def load_engine():
    """Load one of the scrape_*_casablanca.py files to reuse its code."""
    candidates = sorted(SCRIPT_FOLDER.glob("scrape_*_casablanca.py"))
    candidates.sort(key=lambda p: p.name != "scrape_cleaning_companies_casablanca.py")
    for path in candidates:
        try:
            spec = importlib.util.spec_from_file_location("kerix_engine", path)
            module = importlib.util.module_from_spec(spec)
            sys.modules["kerix_engine"] = module      # must be registered first (dataclasses need it)
            spec.loader.exec_module(module)
            return module
        except Exception:
            sys.modules.pop("kerix_engine", None)
            log.exception("Could not load %s", path.name)
    return None


ENGINE = None
KERIX_LOCK = threading.Lock()       # the engine uses shared settings: one Morocco search at a time


def stoppable_http(job: "Job"):
    """The engine's polite downloader (robots.txt, 2-3 s pauses), plus the Stop button."""
    class StoppableHttp(ENGINE.PoliteHttp):
        def fetch(self, url, retries=None):
            job.check_stop()
            return super().fetch(url, retries)
    return StoppableHttp()


# =============================================================================
#  Searches run in the background ("jobs")
# =============================================================================

class Job:
    def __init__(self, params: dict) -> None:
        self.id = uuid.uuid4().hex[:12]
        self.params = params
        self.status = "running"            # running / done / stopped / error
        self.messages: list[str] = []
        self.rows: list[dict] = []
        self.final_rows: list[dict] | None = None
        self.summary: dict = {}
        self.downloads: dict[str, str] = {}
        self.place = ""
        self.phase = "start"               # step shown on the page: place/search/emails/directory/save
        self.started = time.time()
        self.stop_event = threading.Event()

    def log(self, message: str) -> None:
        print(message, flush=True)
        if message.strip():
            log.info("[%s] %s", self.id, message.strip())
        self.messages.append(message)

    def check_stop(self) -> None:
        if self.stop_event.is_set():
            raise JobStopped()

    def sleep(self, seconds: float) -> None:
        if self.stop_event.wait(seconds):
            raise JobStopped()


JOBS: dict[str, Job] = {}
JOBS_LOCK = threading.Lock()


def run_osm(job: Job) -> None:
    p = job.params
    job.phase = "place"
    job.log(f'Finding "{p["city"]}" on the map ...')
    place = find_place(p["city"])
    country = (place.get("address") or {}).get("country_code", "")
    job.place = place.get("display_name", p["city"])
    job.log(f"Found: {job.place}")
    job.check_stop()

    job.phase = "search"
    job.log(f"Asking OpenStreetMap for {p['label'].lower()} (this can take up to a minute) ...")
    query = build_overpass_query(p["tags"], place, p["max_results"], p["only_with_contact"])
    elements = run_overpass(query, job)
    job.log(f"{len(elements)} places received.")
    for element in elements:
        job.rows.append(element_to_row(element, p["label"], country))
    job.check_stop()

    if p["find_emails"]:
        targets = [r for r in job.rows if r["Website"] and not r["Email"]][:EMAIL_LOOKUP_LIMIT]
        if targets and ENGINE is None:
            job.log("Email search skipped: it needs the scrape_..._casablanca.py files next to app.py.")
        elif targets:
            job.phase = "emails"
            job.log(f"Looking for emails on {len(targets)} company websites (2-3 s each, press Stop to skip) ...")
            http = stoppable_http(job)
            for index, row in enumerate(targets, 1):
                try:
                    email = ENGINE.find_email_on_website(http, row["Website"])
                except Exception:
                    log.exception("Email search failed for %s", row["Website"])
                    email = ""
                if email:
                    row["Email"] = email
                job.log(f"  [{index}/{len(targets)}] {row['Name'][:45]} - email: {email or 'not found'}")


def run_kerix(job: Job) -> None:
    if ENGINE is None:
        raise FinderError("The Morocco source needs the scrape_..._casablanca.py files in the same folder as app.py.")
    if not KERIX_LOCK.acquire(blocking=False):
        raise FinderError("Another Morocco search is already running. Wait for it to finish, or stop it first.")
    try:
        p = job.params
        job.phase = "directory"
        city_slug, region_slug = KERIX_CITIES[p["city"]]
        ENGINE.BUSINESS_LABEL = p["label"]
        ENGINE.CATEGORY_SLUG = p["kerix"]
        ENGINE.CITY_NAME, ENGINE.CITY_SLUG, ENGINE.REGION_SLUG = p["city"], city_slug, region_slug
        ENGINE.FIND_EMAIL_ON_COMPANY_WEBSITE = p["find_emails"]
        ENGINE.say = job.log                         # the engine's progress lines go to the site
        job.place = f"{p['city']}, Morocco (kerix.net)"
        max_pages = min(50, p["max_results"] // 20 + 2)
        stats = {"listings": 0, "other_city": 0, "failed": 0}
        ENGINE.scrape(stoppable_http(job), job.rows, stats, max_pages, p["max_results"])
        job.summary["skipped_other_city"] = stats["other_city"]
        job.summary["failed_pages"] = stats["failed"]
    finally:
        KERIX_LOCK.release()


def run_job(job: Job) -> None:
    status = "done"
    try:
        (run_kerix if job.params["source"] == "kerix" else run_osm)(job)
    except JobStopped:
        status = "stopped"
        job.log("Stopped. Keeping what was found so far.")
    except FinderError as problem:
        status = "error"
        job.log(str(problem))
    except Exception:
        status = "error"
        log.exception("Search %s crashed", job.id)
        job.log("Something unexpected went wrong (details are in the log file).")
    try:
        finalize(job, quiet=(status == "error"))
    except Exception:
        log.exception("Could not finish search %s", job.id)
        job.log("The result files could not be saved (details are in the log file).")
        job.final_rows = job.final_rows or []
    job.status = status


# =============================================================================
#  Cleaning and saving
# =============================================================================

def excel_safe(value: str) -> str:
    return "'" + value if value.startswith("=") else value


def clean_rows(rows: list[dict], category: str = "") -> tuple[pd.DataFrame, int, int]:
    """-> (table, empty rows removed, duplicates removed)."""
    prepared = [{c: clean_text(r.get(c)) for c in ROW_FIELDS} for r in rows]
    for row in prepared:
        row["Category"] = row["Category"] or category
    table = pd.DataFrame(prepared, columns=ROW_FIELDS).fillna("")
    for column in COLUMNS:
        table[column] = table[column].astype(str).map(excel_safe)

    collected = len(table)
    has_name = table["Name"] != ""
    has_contact = (table[["Phone", "Email", "Website", "Address"]] != "").any(axis=1)
    table = table[has_name & has_contact]
    empty_removed = collected - len(table)

    before = len(table)
    table = table[~table["Source"].duplicated() | (table["Source"] == "")]
    contact_key = table["Phone"].where(table["Phone"] != "", table["Address"].map(plain_key))
    keys = pd.DataFrame({"name": table["Name"].map(plain_key), "contact": contact_key})
    table = table[~keys.duplicated(keep="first")]
    return table.reset_index(drop=True), empty_removed, before - len(table)


def write_files(table: pd.DataFrame, stem: str, folder: Path) -> dict[str, str]:
    table = table[COLUMNS]                               # map positions are not saved
    folder.mkdir(parents=True, exist_ok=True)
    xlsx = folder / f"{stem}.xlsx"
    if xlsx.exists():
        try:
            xlsx.open("ab").close()                      # still writable? (not open in Excel)
        except PermissionError:
            stem = f"{stem}_{datetime.now():%H%M%S}"
            xlsx = folder / f"{stem}.xlsx"
    with pd.ExcelWriter(xlsx, engine="openpyxl") as writer:
        table.to_excel(writer, index=False, sheet_name="Businesses")
        sheet = writer.sheets["Businesses"]
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for index, column in enumerate(table.columns, start=1):
            longest = max([len(column)] + [len(str(v)) for v in table[column]])
            sheet.column_dimensions[get_column_letter(index)].width = min(60, longest + 2)
    csv = folder / f"{stem}.csv"
    table.to_csv(csv, index=False, encoding="utf-8-sig")
    return {"xlsx": xlsx.name, "csv": csv.name}


def finalize(job: Job, quiet: bool = False) -> None:
    """Clean the rows and save the files. `quiet`: after an error, so the error
    stays the last message shown."""
    p = job.params
    job.phase = "save"
    table, empty_removed, duplicates_removed = clean_rows(job.rows, p["label"])
    job.final_rows = table.to_dict("records")
    if len(table):
        stem = f"{safe_filename(p['label'])}_{safe_filename(p['city'])}_{datetime.now():%Y-%m-%d}"
        job.downloads = write_files(table, stem, SCRIPT_FOLDER / OUTPUT_FOLDER)
        job.log(f"Saved {len(table)} businesses to {SCRIPT_FOLDER / OUTPUT_FOLDER / job.downloads['xlsx']}")
    elif not quiet:
        job.log("No business with contact details was found, so no file was created.")
    job.summary.update({
        "saved": len(table),
        "with_phone": int((table["Phone"] != "").sum()),
        "with_email": int((table["Email"] != "").sum()),
        "with_website": int((table["Website"] != "").sum()),
        "empty_removed": empty_removed,
        "duplicates_removed": duplicates_removed,
        "seconds": int(time.time() - job.started),
    })


# =============================================================================
#  The website
# =============================================================================

app = Flask(__name__)


def bad_request(message: str):
    return jsonify({"error": message}), 400


@app.get("/")
def home():
    config = {
        "types": [{"label": t["label"], "osm": bool(t["osm"]), "kerix": bool(t["kerix"])} for t in BUSINESS_TYPES],
        "kerixCities": list(KERIX_CITIES),
        "defaultMax": DEFAULT_MAX_RESULTS,
        "maxLimit": MAX_RESULTS_LIMIT,
        "engine": ENGINE is not None,
        "outputFolder": str(SCRIPT_FOLDER / OUTPUT_FOLDER),
    }
    blob = json.dumps(config, ensure_ascii=False).replace("</", "<\\/")
    return PAGE_HTML.replace("/*CONFIG*/null", blob)


FAVICON_SVG = ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32"><rect width="32" height="32" rx="8" '
               'fill="#4f46e5"/><circle cx="14.5" cy="14.5" r="7" fill="none" stroke="#fff" stroke-width="3"/>'
               '<path d="m20 20 5 5" stroke="#fff" stroke-width="3" stroke-linecap="round"/></svg>')


@app.get("/favicon.ico")
def favicon():
    return app.response_class(FAVICON_SVG, mimetype="image/svg+xml")


@app.post("/api/search")
def start_search():
    data = request.get_json(silent=True) or {}
    source = "kerix" if data.get("source") == "kerix" else "osm"
    city = clean_text(data.get("city"))[:120]
    type_label = clean_text(data.get("type"))
    custom = clean_text(data.get("custom"))[:80]
    try:
        max_results = max(1, min(MAX_RESULTS_LIMIT, int(data.get("max_results") or DEFAULT_MAX_RESULTS)))
    except (TypeError, ValueError):
        return bad_request("'Max results' must be a number.")

    if not city:
        return bad_request("Please enter a city.")
    if source == "kerix" and city not in KERIX_CITIES:
        return bad_request("Please choose a city from the list.")

    params = {"source": source, "city": city, "max_results": max_results,
              "only_with_contact": bool(data.get("only_with_contact")),
              "find_emails": bool(data.get("find_emails"))}
    if type_label == CUSTOM_TYPE:
        if source == "osm":
            if not re.fullmatch(r"[A-Za-z0-9_:\-]+(=[A-Za-z0-9_:\-;. ]+)?", custom):
                return bad_request("Your own type must look like  shop=bicycle  (an OpenStreetMap tag).")
            params.update(tags=[custom], label=custom)
        else:
            if not re.fullmatch(r"[a-z0-9\-]+", custom):
                return bad_request("Your own type must be a kerix.net category name, like  notaires")
            params.update(kerix=custom, label=custom.replace("-", " ").capitalize())
    else:
        item = TYPES_BY_LABEL.get(type_label)
        if item is None:
            return bad_request("Please choose a type of business.")
        if source == "osm" and not item["osm"]:
            return bad_request("This type is only available with the Morocco source.")
        if source == "kerix" and not item["kerix"]:
            return bad_request("This type is only available with the Worldwide source.")
        params.update(label=item["label"], tags=item["osm"], kerix=item["kerix"])

    if source == "kerix" and KERIX_LOCK.locked():
        return bad_request("A Morocco search is already running. Wait for it to finish, or stop it first.")

    job = Job(params)
    with JOBS_LOCK:
        JOBS[job.id] = job
        for old in sorted(JOBS.values(), key=lambda j: j.started)[:-KEEP_LAST_SEARCHES]:
            if old.status != "running":
                JOBS.pop(old.id, None)
    print("\n" + "=" * 70, flush=True)
    job.log(f"New search: {params['label']} in {city} "
            f"({'kerix.net' if source == 'kerix' else 'OpenStreetMap'}, max {max_results})")
    threading.Thread(target=run_job, args=(job,), daemon=True).start()
    return jsonify({"job": job.id})


def get_job(job_id: str) -> Job:
    job = JOBS.get(job_id)
    if job is None:
        abort(404)
    return job


@app.get("/api/jobs/<job_id>")
def job_status(job_id: str):
    job = get_job(job_id)
    log_since = max(0, request.args.get("log", 0, type=int))
    rows_since = max(0, request.args.get("rows", 0, type=int))
    running = job.status == "running"
    messages = job.messages[log_since:]
    rows = job.rows[rows_since:] if running else []
    return jsonify({
        "status": job.status,
        "phase": job.phase,
        "place": job.place,
        "messages": messages,
        "log_total": log_since + len(messages),
        "rows": [{c: r.get(c, "") for c in ROW_FIELDS} for r in rows],
        "rows_total": rows_since + len(rows),
        "seconds": int(time.time() - job.started),
        "final": None if running else {"rows": job.final_rows or [], "summary": job.summary,
                                       "downloads": job.downloads},
    })


@app.post("/api/jobs/<job_id>/stop")
def stop_job(job_id: str):
    get_job(job_id).stop_event.set()
    return jsonify({"ok": True})


@app.get("/download/<job_id>/<kind>")
def download(job_id: str, kind: str):
    name = get_job(job_id).downloads.get(kind)
    if not name:
        abort(404)
    return send_from_directory(SCRIPT_FOLDER / OUTPUT_FOLDER, name, as_attachment=True)


PAGE_HTML = r"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Business Finder</title>
<link rel="icon" href="/favicon.ico" type="image/svg+xml">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">
<style>
:root{
  --bg:#f5f6fa; --bg2:#eceef5; --card:#ffffff; --text:#151a2d; --muted:#626b82; --faint:#9aa1b4;
  --line:#e3e6ef; --accent:#4f46e5; --accent2:#7c3aed; --accent-soft:#eef0ff; --accent-text:#fff;
  --ok:#0f9f6e; --ok-soft:#e5f7f0; --warn:#b7791f; --bad:#dc2626; --bad-soft:#fdecec;
  --log:#0e1324; --log-text:#cfd6e6; --shadow:0 1px 2px rgba(20,26,45,.05),0 8px 24px rgba(20,26,45,.06);
  --hero:linear-gradient(135deg,#eef0ff 0%,#f6efff 50%,#eefaf6 100%);
}
@media (prefers-color-scheme:dark){:root:not([data-theme=light]){
  --bg:#0c0f1a; --bg2:#141a2b; --card:#131829; --text:#e8ebf4; --muted:#9ba3ba; --faint:#6b7390;
  --line:#242b42; --accent:#818cf8; --accent2:#a78bfa; --accent-soft:#1d2245; --accent-text:#0c0f1a;
  --ok:#34d399; --ok-soft:#0f2a24; --warn:#fbbf24; --bad:#f87171; --bad-soft:#2d1518;
  --log:#070a12; --log-text:#c4cce0; --shadow:0 1px 2px rgba(0,0,0,.3),0 8px 24px rgba(0,0,0,.25);
  --hero:linear-gradient(135deg,#161b3a 0%,#1d1736 50%,#0f2129 100%);
}}
:root[data-theme=dark]{
  --bg:#0c0f1a; --bg2:#141a2b; --card:#131829; --text:#e8ebf4; --muted:#9ba3ba; --faint:#6b7390;
  --line:#242b42; --accent:#818cf8; --accent2:#a78bfa; --accent-soft:#1d2245; --accent-text:#0c0f1a;
  --ok:#34d399; --ok-soft:#0f2a24; --warn:#fbbf24; --bad:#f87171; --bad-soft:#2d1518;
  --log:#070a12; --log-text:#c4cce0; --shadow:0 1px 2px rgba(0,0,0,.3),0 8px 24px rgba(0,0,0,.25);
  --hero:linear-gradient(135deg,#161b3a 0%,#1d1736 50%,#0f2129 100%);
}
*{box-sizing:border-box}
html{color-scheme:light dark}
body{margin:0;background:var(--bg);color:var(--text);
  font:15px/1.5 Inter,system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;-webkit-font-smoothing:antialiased}
.wrap{max-width:1200px;margin:0 auto;padding:0 20px}
.hidden{display:none !important}
button{font:inherit;color:inherit}
a{color:var(--accent)}
:focus-visible{outline:2px solid var(--accent);outline-offset:2px}

/* top bar */
.top{display:flex;align-items:center;justify-content:space-between;padding:16px 0}
.brand{display:flex;align-items:center;gap:10px;font-weight:800;font-size:17px;letter-spacing:-.01em}
.logo{width:34px;height:34px;border-radius:10px;display:grid;place-items:center;color:#fff;
  background:linear-gradient(135deg,var(--accent),var(--accent2));box-shadow:0 4px 12px rgba(79,70,229,.35)}
.top-right{display:flex;align-items:center;gap:12px;color:var(--muted);font-size:13px}
.local{display:flex;align-items:center;gap:6px}
.dot{width:8px;height:8px;border-radius:50%;background:var(--ok);box-shadow:0 0 0 3px var(--ok-soft)}
.icon-btn{border:1px solid var(--line);background:var(--card);border-radius:10px;width:36px;height:36px;
  display:grid;place-items:center;cursor:pointer}
.icon-btn:hover{border-color:var(--accent)}

/* hero + search */
.hero{background:var(--hero);border:1px solid var(--line);border-radius:22px;padding:34px 30px 26px;margin:6px 0 22px}
.hero h1{font-size:clamp(26px,4vw,38px);line-height:1.15;margin:0 0 8px;letter-spacing:-.025em;font-weight:800}
.hero h1 span{background:linear-gradient(90deg,var(--accent),var(--accent2));-webkit-background-clip:text;background-clip:text;color:transparent}
.hero p.lead{margin:0 0 22px;color:var(--muted);font-size:16px}
.tabs{display:inline-flex;gap:4px;padding:4px;background:var(--card);border:1px solid var(--line);border-radius:12px;margin-bottom:14px}
.tabs label{display:flex;align-items:center;gap:7px;padding:8px 14px;border-radius:9px;cursor:pointer;font-weight:600;font-size:14px;color:var(--muted)}
.tabs input{position:absolute;opacity:0;pointer-events:none}
.tabs label:has(input:checked){background:var(--accent-soft);color:var(--accent)}
.tabs label:has(input:focus-visible){outline:2px solid var(--accent)}
.bar{display:flex;align-items:stretch;background:var(--card);border:1px solid var(--line);border-radius:16px;
  box-shadow:var(--shadow);padding:6px;gap:6px}
.field{flex:1;display:flex;flex-direction:column;justify-content:center;padding:6px 14px;border-radius:11px;min-width:0}
.field:focus-within{background:var(--bg)}
.field small{font-size:11.5px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:var(--faint)}
.field input,.field select{border:0;background:transparent;font:inherit;font-size:16px;font-weight:500;color:var(--text);
  padding:3px 0;width:100%;outline:none;min-width:0}
.field select{cursor:pointer;appearance:none;background-image:linear-gradient(45deg,transparent 50%,var(--muted) 50%),linear-gradient(135deg,var(--muted) 50%,transparent 50%);
  background-position:calc(100% - 10px) 55%,calc(100% - 5px) 55%;background-size:5px 5px;background-repeat:no-repeat;padding-right:22px}
.field select option{background:var(--card);color:var(--text)}
.sep{width:1px;background:var(--line);margin:8px 0}
.go{border:0;border-radius:12px;padding:0 26px;font-weight:700;font-size:15.5px;cursor:pointer;color:#fff;
  background:linear-gradient(135deg,#4f46e5,#7c3aed);display:flex;align-items:center;gap:8px;white-space:nowrap;
  box-shadow:0 6px 16px rgba(79,70,229,.3);transition:transform .12s,filter .12s}
.go:hover{filter:brightness(1.07)} .go:active{transform:translateY(1px)}
.go:disabled{opacity:.55;cursor:default;filter:none}
.custom-row{margin-top:10px}
.custom-row input{width:100%;max-width:420px;border:1px solid var(--line);background:var(--card);color:var(--text);
  border-radius:10px;padding:10px 12px;font:inherit}
.below{display:flex;flex-wrap:wrap;align-items:center;gap:8px;margin-top:14px}
.below .lbl{font-size:13px;color:var(--muted);margin-right:2px}
.chip{border:1px solid var(--line);background:var(--card);border-radius:999px;padding:5px 12px;font-size:13px;
  cursor:pointer;color:var(--text);display:inline-flex;align-items:center;gap:6px}
.chip:hover{border-color:var(--accent);color:var(--accent)}
.chip.on{background:var(--accent-soft);border-color:var(--accent);color:var(--accent);font-weight:600}
.more{margin-top:14px}
.more summary{cursor:pointer;color:var(--muted);font-size:13.5px;font-weight:600;list-style:none;display:inline-flex;align-items:center;gap:6px}
.more summary::-webkit-details-marker{display:none}
.more summary::before{content:"▸";transition:transform .15s}
.more[open] summary::before{transform:rotate(90deg)}
.opts{display:flex;flex-wrap:wrap;gap:12px 26px;margin-top:12px;padding:14px 16px;background:var(--card);border:1px solid var(--line);border-radius:12px}
.opts label{display:flex;align-items:center;gap:9px;font-size:14px;cursor:pointer}
.opts input[type=number]{width:96px;border:1px solid var(--line);background:var(--bg);color:var(--text);border-radius:8px;padding:6px 8px;font:inherit}
.opts input[type=checkbox]{width:17px;height:17px;accent-color:var(--accent)}
.opt-hint{font-size:12.5px;color:var(--faint)}
.hint{font-size:13px;color:var(--muted);margin-top:12px}
.error{margin-top:12px;padding:10px 14px;border-radius:10px;background:var(--bad-soft);color:var(--bad);font-weight:600;font-size:14px}

/* cards */
.card{background:var(--card);border:1px solid var(--line);border-radius:18px;padding:22px;margin-bottom:20px;box-shadow:var(--shadow)}

/* empty state */
.empty-state{text-align:center;padding:40px 20px}
.empty-state .big{font-size:40px}
.empty-state h2{margin:8px 0 6px;font-size:20px}
.empty-state p{color:var(--muted);margin:0 0 16px}
.examples{display:flex;flex-wrap:wrap;justify-content:center;gap:10px}
.example{border:1px solid var(--line);background:var(--bg);border-radius:12px;padding:10px 14px;cursor:pointer;text-align:left;font-size:14px}
.example b{display:block}
.example span{color:var(--muted);font-size:12.5px}
.example:hover{border-color:var(--accent)}

/* progress */
.prog-head{display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap}
.prog-title{font-weight:700;font-size:17px}
.prog-place{color:var(--muted);font-size:13.5px;margin-top:2px}
.btn{border:1px solid var(--line);background:var(--card);border-radius:10px;padding:8px 14px;font-weight:600;font-size:14px;
  cursor:pointer;text-decoration:none;color:var(--text);display:inline-flex;align-items:center;gap:7px;white-space:nowrap}
.btn:hover{border-color:var(--accent)}
.btn.primary{background:var(--accent);border-color:var(--accent);color:var(--accent-text)}
.btn.primary:hover{filter:brightness(1.07)}
.btn.danger{color:var(--bad)}
.btn:disabled{opacity:.5;cursor:default}
.steps{display:flex;gap:6px;margin:18px 0 12px;flex-wrap:wrap}
.step{flex:1;min-width:120px;display:flex;align-items:center;gap:8px;font-size:13.5px;color:var(--faint);font-weight:500}
.step .n{width:24px;height:24px;border-radius:50%;display:grid;place-items:center;font-size:12px;font-weight:700;
  border:2px solid var(--line);background:var(--card);flex:none}
.step.active{color:var(--text);font-weight:600}
.step.active .n{border-color:var(--accent);color:var(--accent)}
.step.done{color:var(--muted)}
.step.done .n{background:var(--ok);border-color:var(--ok);color:#fff}
.step.halt .n{border-color:var(--bad);color:var(--bad)}
.track{height:6px;background:var(--bg2);border-radius:99px;overflow:hidden;position:relative}
.fill{height:100%;width:0;background:linear-gradient(90deg,var(--accent),var(--accent2));border-radius:99px;transition:width .4s}
.track.indet .fill{width:35%;position:absolute;animation:slide 1.3s ease-in-out infinite}
@keyframes slide{0%{left:-35%}100%{left:100%}}
.prog-msg{margin-top:10px;font-size:13.5px;color:var(--muted);min-height:20px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.prog-msg.bad{color:var(--bad);font-weight:600;white-space:normal}
details.log{margin-top:8px}
details.log summary{cursor:pointer;font-size:13px;color:var(--faint)}
pre{background:var(--log);color:var(--log-text);border-radius:10px;padding:12px 14px;max-height:240px;overflow:auto;
  font:12.5px/1.5 ui-monospace,Consolas,monospace;white-space:pre-wrap;margin:8px 0 0}

/* results */
.res-head{display:flex;align-items:flex-start;justify-content:space-between;gap:14px;flex-wrap:wrap;margin-bottom:16px}
.res-head h2{margin:0;font-size:22px;letter-spacing:-.015em}
.res-head .sub{color:var(--muted);font-size:13.5px;margin-top:2px}
.dl{display:flex;gap:8px;flex-wrap:wrap}
.stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px;margin-bottom:16px}
.stat{border:1px solid var(--line);border-radius:14px;padding:12px 14px;background:var(--bg);cursor:pointer;text-align:left;
  transition:border-color .12s,background .12s}
.stat:hover{border-color:var(--accent)}
.stat.on{border-color:var(--accent);background:var(--accent-soft)}
.stat .v{font-size:24px;font-weight:800;letter-spacing:-.02em}
.stat .k{font-size:13px;color:var(--muted);display:flex;align-items:center;gap:6px}
.stat .pct{font-size:12px;color:var(--faint);font-weight:600;margin-left:4px}
.tools{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-bottom:12px}
.search-in{position:relative;flex:1;min-width:200px;max-width:340px}
.search-in input{width:100%;border:1px solid var(--line);background:var(--bg);color:var(--text);border-radius:10px;padding:9px 12px 9px 34px;font:inherit;font-size:14px}
.search-in svg{position:absolute;left:11px;top:50%;transform:translateY(-50%);color:var(--faint)}
.seg{display:inline-flex;border:1px solid var(--line);border-radius:10px;padding:3px;background:var(--bg)}
.seg button{border:0;background:transparent;padding:6px 12px;border-radius:7px;cursor:pointer;font-weight:600;font-size:13.5px;color:var(--muted)}
.seg button.on{background:var(--card);color:var(--text);box-shadow:var(--shadow)}
.spacer{flex:1}
.count{font-size:13px;color:var(--muted)}
.tablewrap{border:1px solid var(--line);border-radius:14px;overflow:auto;max-height:72vh}
table{border-collapse:separate;border-spacing:0;width:100%;font-size:14px}
th,td{text-align:left;padding:11px 14px;border-bottom:1px solid var(--line);vertical-align:top}
tr:last-child td{border-bottom:0}
th{position:sticky;top:0;background:var(--card);z-index:2;font-size:12px;text-transform:uppercase;letter-spacing:.05em;color:var(--faint);font-weight:700;white-space:nowrap}
th button{border:0;background:none;padding:0;cursor:pointer;font:inherit;color:inherit;text-transform:inherit;letter-spacing:inherit;display:inline-flex;gap:4px;align-items:center}
th button:hover{color:var(--text)}
tbody tr:hover td{background:var(--bg)}
td.num{color:var(--faint);font-variant-numeric:tabular-nums;width:1%}
td[data-label=Link] a{white-space:nowrap;text-decoration:none;font-weight:500}
.nm{font-weight:600}
.addr{color:var(--muted);font-size:13px;margin-top:2px}
.pill-row{display:flex;flex-direction:column;gap:3px}
.val{display:inline-flex;align-items:center;gap:6px;max-width:100%}
.val a{text-decoration:none;color:var(--accent);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:240px}
.val a:hover{text-decoration:underline}
.cp{border:0;background:transparent;cursor:pointer;color:var(--faint);padding:2px;border-radius:5px;display:grid;place-items:center;opacity:0;transition:opacity .1s}
tr:hover .cp,.cp:focus-visible{opacity:1}
.cp:hover{color:var(--accent);background:var(--accent-soft)}
.none{color:var(--faint)}
.empty-row{text-align:center;color:var(--muted);padding:34px}
#map{height:560px;border-radius:14px;border:1px solid var(--line);z-index:0}
.map-note{color:var(--muted);font-size:13.5px;padding:30px;text-align:center;border:1px dashed var(--line);border-radius:14px}
.leaflet-popup-content{font:13.5px/1.45 Inter,system-ui,sans-serif}
.leaflet-popup-content b{display:block;margin-bottom:3px}

footer{color:var(--faint);font-size:12.5px;padding:10px 0 34px;text-align:center}
footer a{color:var(--muted)}
.toast{position:fixed;left:50%;bottom:26px;transform:translateX(-50%) translateY(20px);background:var(--text);color:var(--bg);
  padding:10px 16px;border-radius:10px;font-size:14px;font-weight:600;opacity:0;transition:.2s;pointer-events:none;z-index:1000}
.toast.show{opacity:1;transform:translateX(-50%) translateY(0)}
.spin{width:15px;height:15px;border:2px solid rgba(255,255,255,.4);border-top-color:#fff;border-radius:50%;animation:r .8s linear infinite}
@keyframes r{to{transform:rotate(360deg)}}

@media (max-width:760px){
  .wrap{padding:0 16px}
  .hero{padding:24px 16px 20px;border-radius:18px}
  .bar{flex-direction:column;padding:8px}
  .sep{width:auto;height:1px;margin:0 8px}
  .go{padding:13px;justify-content:center}
  .top-right .local span{display:none}
  .tablewrap{border:0;max-height:none;overflow:visible}
  table,tbody,tr,td{display:block;width:100%}
  thead{display:none}
  tbody tr{border:1px solid var(--line);border-radius:14px;margin-bottom:10px;padding:6px 0;background:var(--card)}
  td{border:0;padding:6px 14px}
  td.num{display:none}
  td[data-label]:not([data-label=""])::before{content:attr(data-label);display:block;font-size:11px;text-transform:uppercase;letter-spacing:.05em;color:var(--faint);font-weight:700}
  .cp{opacity:1}
  .val a{max-width:70vw}
  #map{height:420px}
}
</style>
</head>
<body>
<div class="wrap">
  <header class="top">
    <div class="brand"><div class="logo" aria-hidden="true">
      <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
    </div>Business Finder</div>
    <div class="top-right">
      <div class="local" title="This site runs on your computer only"><i class="dot"></i><span>Running on your computer</span></div>
      <button class="icon-btn" id="theme" aria-label="Switch light / dark mode" title="Light / dark mode">
        <svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z"/></svg>
      </button>
    </div>
  </header>

  <form class="hero" id="form" autocomplete="off">
    <h1>Find <span>business contacts</span> in any city</h1>
    <p class="lead">Phone numbers, emails, websites and addresses, ready to download as Excel.</p>

    <div class="tabs" role="radiogroup" aria-label="Where to search">
      <label><input type="radio" name="source" value="osm" checked>🌍 Worldwide</label>
      <label><input type="radio" name="source" value="kerix">📍 Morocco <span style="font-weight:500;opacity:.7">· kerix.net</span></label>
    </div>

    <div class="bar">
      <label class="field"><small>Looking for</small>
        <select id="type" aria-label="Type of business"></select>
      </label>
      <div class="sep"></div>
      <label class="field" id="cityBox"><small>In</small>
        <input type="text" id="city" placeholder="City, e.g. New York, USA" maxlength="120" aria-label="City">
      </label>
      <label class="field hidden" id="kcityBox"><small>In</small>
        <select id="kcity" aria-label="Moroccan city"></select>
      </label>
      <button type="submit" class="go" id="go">
        <svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
        <span id="goText">Search</span>
      </button>
    </div>

    <div class="custom-row hidden" id="customBox">
      <input type="text" id="custom" maxlength="80" aria-label="Your own type of business">
    </div>

    <div class="below" id="popular"></div>
    <div class="below hidden" id="recentBox"><span class="lbl">Recent:</span><span id="recent" style="display:contents"></span></div>

    <details class="more" id="more">
      <summary>Search options</summary>
      <div class="opts">
        <label>Max results <input type="number" id="max" min="1"></label>
        <label id="contactBox"><input type="checkbox" id="onlyContact" checked> Only businesses I can contact <span class="opt-hint">(phone, email or website)</span></label>
        <label id="emailBox"><input type="checkbox" id="findEmails"> Look for emails on their websites <span class="opt-hint">(slower)</span></label>
      </div>
    </details>
    <div class="hint" id="sourceHint"></div>
    <div class="error hidden" id="formError" role="alert"></div>
  </form>

  <section class="card empty-state" id="welcome">
    <div class="big" aria-hidden="true">🔎</div>
    <h2>Start with a search</h2>
    <p>Choose a type of business and a city above, or try one of these:</p>
    <div class="examples" id="examples"></div>
  </section>

  <section class="card hidden" id="progress" aria-live="polite">
    <div class="prog-head">
      <div>
        <div class="prog-title" id="progTitle">Searching...</div>
        <div class="prog-place" id="place"></div>
      </div>
      <button type="button" class="btn danger" id="stop">
        <svg width="12" height="12" viewBox="0 0 24 24" fill="currentColor"><rect x="4" y="4" width="16" height="16" rx="3"/></svg>Stop
      </button>
    </div>
    <div class="steps" id="steps"></div>
    <div class="track indet" id="track"><div class="fill" id="fill"></div></div>
    <div class="prog-msg" id="progMsg"></div>
    <details class="log"><summary>Show details</summary><pre id="log"></pre></details>
  </section>

  <section class="card hidden" id="results">
    <div class="res-head">
      <div>
        <h2 id="resTitle">Results</h2>
        <div class="sub" id="resSub"></div>
      </div>
      <div class="dl">
        <a class="btn primary hidden" id="dlx">
          <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><path d="M12 4v11m0 0-4-4m4 4 4-4M5 20h14"/></svg>Download Excel</a>
        <a class="btn hidden" id="dlc">CSV</a>
      </div>
    </div>
    <div class="stats" id="stats"></div>
    <div class="tools">
      <div class="search-in">
        <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>
        <input type="text" id="filter" placeholder="Filter by name, street, phone..." aria-label="Filter results">
      </div>
      <div class="seg" role="tablist" aria-label="View">
        <button type="button" class="on" id="vTable" role="tab">Table</button>
        <button type="button" id="vMap" role="tab">Map</button>
      </div>
      <span class="spacer"></span>
      <span class="count" id="count"></span>
      <button type="button" class="btn" id="cpEmails">Copy emails</button>
      <button type="button" class="btn" id="cpPhones">Copy phones</button>
    </div>
    <div class="tablewrap" id="tableView">
      <table>
        <thead><tr>
          <th>#</th>
          <th><button type="button" data-sort="Name">Business <span></span></button></th>
          <th><button type="button" data-sort="Phone">Phone <span></span></button></th>
          <th><button type="button" data-sort="Email">Email <span></span></button></th>
          <th><button type="button" data-sort="Website">Website <span></span></button></th>
          <th>Link</th>
        </tr></thead>
        <tbody id="tbody"></tbody>
      </table>
    </div>
    <div class="hidden" id="mapView"><div id="map"></div><div class="map-note hidden" id="mapNote"></div></div>
  </section>

  <footer>
    Worldwide data &copy; <a href="https://www.openstreetmap.org/copyright" target="_blank" rel="noopener">OpenStreetMap contributors</a> (ODbL) ·
    Morocco data from kerix.net, for your own prospecting · Files are also saved in <span id="outFolder"></span>
  </footer>
</div>
<div class="toast" id="toast" role="status"></div>

<script>
const C = /*CONFIG*/null;
const $ = id => document.getElementById(id);
const S = {job: null, logSince: 0, rowsSince: 0, rows: [], busy: false, timer: null, params: null,
           filters: {Phone: false, Email: false, Website: false}, sort: {key: null, dir: 1},
           view: 'table', map: null, layer: null, leaflet: null, final: false};
const POPULAR = ['New York, USA', 'London, UK', 'Paris, France', 'Dubai', 'Toronto, Canada', 'Los Angeles, USA', 'Sydney, Australia'];
const EXAMPLES = [['Dentists', 'New York, USA'], ['Car rental', 'Dubai'], ['Restaurants', 'Toronto, Canada'], ['Real estate agencies', 'Miami, USA']];
const ICON_COPY = '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><rect x="9" y="9" width="12" height="12" rx="2"/><path d="M5 15V5a2 2 0 0 1 2-2h10"/></svg>';

/* ---------- small helpers ---------- */
const store = {
  get(k, d){ try { const v = localStorage.getItem(k); return v === null ? d : JSON.parse(v); } catch(e){ return d; } },
  set(k, v){ try { localStorage.setItem(k, JSON.stringify(v)); } catch(e){} },
};
function el(tag, props = {}, ...kids){
  const n = document.createElement(tag);
  for (const [k, v] of Object.entries(props)){
    if (k === 'class') n.className = v; else if (k === 'text') n.textContent = v;
    else if (k.startsWith('on')) n.addEventListener(k.slice(2), v); else n.setAttribute(k, v);
  }
  for (const kid of kids) if (kid != null) n.append(kid);
  return n;
}
function toast(msg){
  const t = $('toast'); t.textContent = msg; t.classList.add('show');
  clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.remove('show'), 1800);
}
async function copy(text, what){
  if (!text){ toast('Nothing to copy'); return; }
  try { await navigator.clipboard.writeText(text); }
  catch(e){ const a = el('textarea'); a.value = text; document.body.append(a); a.select(); document.execCommand('copy'); a.remove(); }
  toast(what + ' copied');
}
function copyBtn(text, what){
  const b = el('button', {type: 'button', class: 'cp', title: 'Copy', 'aria-label': 'Copy ' + what});
  b.innerHTML = ICON_COPY;
  b.addEventListener('click', e => { e.stopPropagation(); copy(text, what); });
  return b;
}
function safeLink(href, text){
  return el('a', {href, target: '_blank', rel: 'noopener noreferrer', title: text, text});
}
function source(){ return document.querySelector('input[name=source]:checked').value; }
function plural(n, word){ return `${n.toLocaleString()} ${n === 1 ? word : (/(s|x|ch|sh)$/.test(word) ? word + 'es' : word + 's')}`; }

/* ---------- theme ---------- */
function applyTheme(t){ if (t) document.documentElement.dataset.theme = t; else delete document.documentElement.dataset.theme; }
applyTheme(store.get('bf-theme', null));
$('theme').addEventListener('click', () => {
  const dark = document.documentElement.dataset.theme
    ? document.documentElement.dataset.theme === 'dark'
    : matchMedia('(prefers-color-scheme: dark)').matches;
  const next = dark ? 'light' : 'dark'; applyTheme(next); store.set('bf-theme', next);
});

/* ---------- form ---------- */
function fillTypes(){
  const src = source(), sel = $('type'), keep = sel.value;
  sel.textContent = '';
  for (const t of C.types){ if (src === 'osm' ? t.osm : t.kerix) sel.add(new Option(t.label, t.label)); }
  sel.add(new Option('Other (type your own)...', '__custom__'));
  if ([...sel.options].some(o => o.value === keep)) sel.value = keep;
  updateCustom();
}
function updateCustom(){
  const custom = $('type').value === '__custom__';
  $('customBox').classList.toggle('hidden', !custom);
  $('custom').placeholder = source() === 'osm'
    ? 'OpenStreetMap tag, e.g. shop=bicycle  (list: wiki.openstreetmap.org/wiki/Map_features)'
    : 'kerix.net category, e.g. notaires';
}
function updateSource(){
  const k = source() === 'kerix';
  $('cityBox').classList.toggle('hidden', k);
  $('kcityBox').classList.toggle('hidden', !k);
  $('contactBox').classList.toggle('hidden', k);
  $('popular').classList.toggle('hidden', k);
  $('sourceHint').textContent = k
    ? 'Best for Morocco: phone and address for almost every company. Reads pages slowly on purpose (about 5 seconds per business).'
      + (C.engine ? '' : ' Not available right now: the scrape_..._casablanca.py files are missing.')
    : 'Any city in the world, from OpenStreetMap. Add the state or country if the name is common (e.g. "Paris, France").';
  fillTypes();
}
function renderPopular(){
  const box = $('popular'); box.textContent = '';
  box.append(el('span', {class: 'lbl', text: 'Popular:'}));
  for (const city of POPULAR){
    box.append(el('button', {type: 'button', class: 'chip', text: city.split(',')[0],
      onclick: () => { $('city').value = city; $('city').focus(); }}));
  }
}
function renderRecent(){
  const list = store.get('bf-recent', []), box = $('recent');
  box.textContent = '';
  $('recentBox').classList.toggle('hidden', !list.length);
  for (const r of list){
    const label = (r.type === '__custom__' ? r.custom : r.type) + ' · ' + r.city.split(',')[0];
    box.append(el('button', {type: 'button', class: 'chip', title: 'Search again', text: (r.source === 'kerix' ? 'Morocco: ' : '') + label,
      onclick: () => { setForm(r); $('form').requestSubmit(); }}));
  }
}
function saveRecent(b){
  const item = {source: b.source, city: b.city, type: b.type, custom: b.custom};
  const key = JSON.stringify(item);
  const list = store.get('bf-recent', []).filter(r => JSON.stringify(r) !== key);
  list.unshift(item); store.set('bf-recent', list.slice(0, 6)); renderRecent();
}
function setForm(r){
  document.querySelector(`input[name=source][value=${r.source === 'kerix' ? 'kerix' : 'osm'}]`).checked = true;
  updateSource();
  if (r.source === 'kerix') $('kcity').value = r.city; else $('city').value = r.city;
  if ([...$('type').options].some(o => o.value === r.type)) $('type').value = r.type;
  $('custom').value = r.custom || ''; updateCustom();
}
function renderExamples(){
  const box = $('examples');
  for (const [type, city] of EXAMPLES){
    box.append(el('button', {type: 'button', class: 'example',
      onclick: () => { setForm({source: 'osm', city, type}); $('form').requestSubmit(); }},
      el('b', {text: type}), el('span', {text: 'in ' + city})));
  }
}
function showError(msg){ $('formError').textContent = msg; $('formError').classList.toggle('hidden', !msg); }

/* ---------- progress ---------- */
function stepsFor(p){
  if (p.source === 'kerix') return [['directory', 'Read kerix.net listings'], ['save', 'Save files']];
  const s = [['place', 'Find the city'], ['search', 'Search the map']];
  if (p.find_emails) s.push(['emails', 'Find emails']);
  s.push(['save', 'Save files']);
  return s;
}
function renderSteps(phase, status){
  const steps = stepsFor(S.params), box = $('steps');
  let cur = steps.findIndex(s => s[0] === phase); if (cur < 0) cur = 0;
  box.textContent = '';
  steps.forEach(([key, label], i) => {
    let cls = 'step';
    if (status === 'done' || i < cur) cls += ' done';
    else if (i === cur) cls += status === 'running' ? ' active' : ' halt';
    const n = el('span', {class: 'n', text: cls.includes('done') ? '✓' : String(i + 1)});
    box.append(el('div', {class: cls}, n, label));
  });
}
function setBusy(b){
  S.busy = b;
  $('go').disabled = b;
  $('goText').textContent = b ? 'Searching' : 'Search';
  $('go').querySelector('svg').classList.toggle('hidden', b);
  const sp = $('go').querySelector('.spin');
  if (b && !sp) $('go').prepend(el('span', {class: 'spin'})); if (!b && sp) sp.remove();
  $('stop').classList.toggle('hidden', !b); $('stop').disabled = false;
}

/* ---------- results ---------- */
function visibleRows(){
  const q = $('filter').value.trim().toLowerCase();
  let list = S.rows.map((r, i) => ({r, i}));
  for (const k of ['Phone', 'Email', 'Website']) if (S.filters[k]) list = list.filter(x => x.r[k]);
  if (q) list = list.filter(x => [x.r.Name, x.r.Phone, x.r.Email, x.r.Website, x.r.Address].join(' ').toLowerCase().includes(q));
  if (S.sort.key){
    const k = S.sort.key, d = S.sort.dir;
    list.sort((a, b) => {
      const A = (a.r[k] || '').toLowerCase(), B = (b.r[k] || '').toLowerCase();
      if (!A !== !B) return A ? -1 : 1;          // empty cells always last
      return A < B ? -d : A > B ? d : 0;
    });
  }
  return list;
}
function renderStats(){
  const box = $('stats'), n = S.rows.length;
  const count = k => S.rows.filter(r => r[k]).length;
  const pct = v => n ? Math.round(100 * v / n) + '%' : '';
  box.textContent = '';
  const total = el('button', {type: 'button', class: 'stat' + (!S.filters.Phone && !S.filters.Email && !S.filters.Website ? ' on' : ''),
    title: 'Show all', onclick: () => { S.filters = {Phone: false, Email: false, Website: false}; refresh(); }},
    el('div', {class: 'v', text: n.toLocaleString()}), el('div', {class: 'k', text: S.final ? 'Businesses' : 'Found so far'}));
  box.append(total);
  for (const [k, label, icon] of [['Phone', 'With phone', '📞'], ['Email', 'With email', '✉️'], ['Website', 'With website', '🌐']]){
    const v = count(k);
    box.append(el('button', {type: 'button', class: 'stat' + (S.filters[k] ? ' on' : ''), title: 'Show only businesses ' + label.toLowerCase(),
      onclick: () => { S.filters[k] = !S.filters[k]; refresh(); }},
      el('div', {class: 'v'}, v.toLocaleString(), el('span', {class: 'pct', text: pct(v)})),
      el('div', {class: 'k', text: icon + ' ' + label})));
  }
}
function valueCell(label, items){
  const td = el('td', {'data-label': label});
  if (!items.length){ td.append(el('span', {class: 'none', text: '-'})); return td; }
  const box = el('div', {class: 'pill-row'});
  for (const [node, raw, what] of items) box.append(el('span', {class: 'val'}, node, copyBtn(raw, what)));
  td.append(box); return td;
}
function renderTable(){
  const body = $('tbody'), list = visibleRows();
  body.textContent = '';
  const frag = document.createDocumentFragment();
  for (const {r, i} of list){
    const tr = el('tr');
    tr.append(el('td', {class: 'num', text: String(i + 1)}));
    tr.append(el('td', {'data-label': ''}, el('div', {class: 'nm', text: r.Name}), r.Address ? el('div', {class: 'addr', text: r.Address}) : null));
    tr.append(valueCell('Phone', (r.Phone || '').split(' / ').filter(Boolean).map(p => [safeLink('tel:' + p.replace(/[^\d+]/g, ''), p), p, 'Phone'])));
    tr.append(valueCell('Email', r.Email ? [[safeLink('mailto:' + r.Email, r.Email), r.Email, 'Email']] : []));
    const web = /^https?:\/\//i.test(r.Website || '');
    tr.append(valueCell('Website', web ? [[safeLink(r.Website, r.Website.replace(/^https?:\/\/(www\.)?/i, '').replace(/\/$/, '')), r.Website, 'Website']] : []));
    const src = /^https:\/\//.test(r.Source || '');
    tr.append(el('td', {'data-label': 'Link'}, src ? safeLink(r.Source, r.Source.includes('openstreetmap') ? 'Map ↗' : 'Page ↗') : ''));
    frag.append(tr);
  }
  body.append(frag);
  if (!list.length){
    body.append(el('tr', {}, el('td', {colspan: '6', class: 'empty-row',
      text: S.rows.length ? 'No business matches these filters.' : (S.busy ? 'Results will appear here...' : 'No business found.')})));
  }
  $('count').textContent = list.length === S.rows.length ? '' : `Showing ${list.length.toLocaleString()} of ${S.rows.length.toLocaleString()}`;
  document.querySelectorAll('th button[data-sort]').forEach(b => {
    b.querySelector('span').textContent = S.sort.key === b.dataset.sort ? (S.sort.dir > 0 ? '▲' : '▼') : '';
  });
}
function refresh(){ renderStats(); renderTable(); if (S.view === 'map') renderMap(); }

/* ---------- map ---------- */
function loadLeaflet(){
  if (S.leaflet) return S.leaflet;
  S.leaflet = new Promise((ok, fail) => {
    const css = el('link', {rel: 'stylesheet', href: 'https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css'});
    const js = el('script', {src: 'https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js'});
    js.onload = ok; js.onerror = () => { S.leaflet = null; fail(); };
    document.head.append(css, js);
  });
  return S.leaflet;
}
async function renderMap(){
  const list = visibleRows().filter(x => x.r.Lat && x.r.Lon);
  const note = $('mapNote');
  if (!list.length){
    $('map').classList.add('hidden'); note.classList.remove('hidden');
    note.textContent = S.rows.length && !S.rows.some(r => r.Lat)
      ? 'No map positions for these results (the Morocco source does not provide them).'
      : 'Nothing to show on the map yet.';
    return;
  }
  note.classList.add('hidden'); $('map').classList.remove('hidden');
  try { await loadLeaflet(); }
  catch(e){ note.classList.remove('hidden'); $('map').classList.add('hidden'); note.textContent = 'The map could not be loaded (no internet?).'; return; }
  if (!S.map){
    S.map = L.map('map', {scrollWheelZoom: true});
    L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png',
      {maxZoom: 19, attribution: '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a>'}).addTo(S.map);
    S.layer = L.featureGroup().addTo(S.map);
  }
  S.map.invalidateSize();
  S.layer.clearLayers();
  const color = getComputedStyle(document.documentElement).getPropertyValue('--accent').trim() || '#4f46e5';
  for (const {r} of list){
    const pop = el('div', {}, el('b', {text: r.Name}));
    if (r.Address) pop.append(el('div', {text: r.Address}));
    if (r.Phone) pop.append(el('div', {}, safeLink('tel:' + r.Phone.split(' / ')[0].replace(/[^\d+]/g, ''), r.Phone.split(' / ')[0])));
    if (r.Email) pop.append(el('div', {}, safeLink('mailto:' + r.Email, r.Email)));
    if (/^https?:\/\//i.test(r.Website || '')) pop.append(el('div', {}, safeLink(r.Website, 'Website')));
    L.circleMarker([+r.Lat, +r.Lon], {radius: 7, color: '#fff', weight: 2, fillColor: color, fillOpacity: .95})
      .bindPopup(pop).addTo(S.layer);
  }
  const b = S.layer.getBounds(); if (b.isValid()) S.map.fitBounds(b.pad(0.08), {maxZoom: 16});
}
function setView(v){
  S.view = v;
  $('vTable').classList.toggle('on', v === 'table'); $('vMap').classList.toggle('on', v === 'map');
  $('tableView').classList.toggle('hidden', v !== 'table'); $('mapView').classList.toggle('hidden', v !== 'map');
  if (v === 'map') renderMap();
}

/* ---------- search ---------- */
async function poll(){
  let d;
  try {
    const r = await fetch(`/api/jobs/${S.job}?log=${S.logSince}&rows=${S.rowsSince}`);
    if (!r.ok) throw new Error();
    d = await r.json();
  } catch(e){ $('progMsg').textContent = 'Lost contact with the program. Is the black window still open?'; return; }
  if (d.messages.length){
    $('log').textContent += d.messages.join('\n') + '\n';
    $('log').scrollTop = $('log').scrollHeight;
  }
  S.logSince = d.log_total;
  const last = ($('log').textContent.trim().split('\n').pop() || '').trim();
  $('place').textContent = d.place ? '📍 ' + d.place : '';
  if (d.rows.length){ S.rows.push(...d.rows); S.rowsSince = d.rows_total; refresh(); }

  if (d.status === 'running'){
    renderSteps(d.phase, 'running');
    const m = last.match(/\[(\d+)\/(\d+)\]/);
    if (m && d.phase === 'emails'){ $('track').classList.remove('indet'); $('fill').style.width = (100 * m[1] / m[2]) + '%'; }
    else { $('track').classList.add('indet'); $('fill').style.width = ''; }
    $('progMsg').className = 'prog-msg';
    $('progMsg').textContent = `${last}  ·  ${d.seconds}s`;
    return;
  }
  clearInterval(S.timer); S.timer = null; setBusy(false);
  finish(d, last);
}
function finish(d, last){
  const f = d.final, s = f.summary;
  S.final = true; S.rows = f.rows;
  renderSteps(d.phase, d.status);
  $('track').classList.remove('indet'); $('fill').style.width = d.status === 'done' ? '100%' : $('fill').style.width || '0';
  const titles = {done: 'Search finished', stopped: 'Search stopped', error: 'Search could not finish'};
  $('progTitle').textContent = titles[d.status];
  $('progMsg').className = 'prog-msg' + (d.status === 'error' ? ' bad' : '');
  $('progMsg').textContent = d.status === 'error' ? last
    : `${plural(s.saved, 'business')} kept · ${s.duplicates_removed + s.empty_removed} duplicates or empty rows removed · ${s.seconds}s`;
  $('resTitle').textContent = `${plural(s.saved, 'business')} · ${S.params.label}`;
  $('resSub').textContent = d.place || S.params.city;
  for (const [id, kind] of [['dlx', 'xlsx'], ['dlc', 'csv']]){
    const has = !!f.downloads[kind];
    $(id).classList.toggle('hidden', !has);
    if (has) $(id).href = `/download/${S.job}/${kind}`;
  }
  if (d.status === 'error' && !S.rows.length) $('results').classList.add('hidden');
  if (d.status === 'done' && s.saved) toast(`${plural(s.saved, 'business')} found`);
  refresh();
}
$('form').addEventListener('submit', async e => {
  e.preventDefault();
  if (S.busy) return;
  showError('');
  const src = source();
  const body = {source: src, city: (src === 'osm' ? $('city').value : $('kcity').value).trim(),
    type: $('type').value, custom: $('custom').value.trim(), max_results: $('max').value,
    only_with_contact: $('onlyContact').checked, find_emails: $('findEmails').checked};
  if (!body.city){ showError('Please type a city.'); $('city').focus(); return; }
  let d;
  try {
    const r = await fetch('/api/search', {method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(body)});
    d = await r.json();
  } catch(err){ showError('The program is not answering. Is the black window still open? If not, double-click start_app.bat.'); return; }
  if (d.error){ showError(d.error); return; }
  saveRecent(body);
  const label = body.type === '__custom__' ? body.custom : body.type;
  Object.assign(S, {job: d.job, logSince: 0, rowsSince: 0, rows: [], final: false,
    params: {...body, label}, filters: {Phone: false, Email: false, Website: false}, sort: {key: null, dir: 1}});
  $('log').textContent = ''; $('place').textContent = ''; $('filter').value = '';
  $('progTitle').textContent = `Searching ${label.toLowerCase()} in ${body.city.split(',')[0]}...`;
  $('progMsg').className = 'prog-msg'; $('progMsg').textContent = 'Starting...';
  $('resTitle').textContent = `${label} · ${body.city}`; $('resSub').textContent = 'Results appear here as they arrive';
  $('dlx').classList.add('hidden'); $('dlc').classList.add('hidden');
  $('welcome').classList.add('hidden'); $('progress').classList.remove('hidden'); $('results').classList.remove('hidden');
  setBusy(true); renderSteps('start', 'running'); refresh();
  $('progress').scrollIntoView({behavior: 'smooth', block: 'start'});
  S.timer = setInterval(poll, 1000); poll();
});
$('stop').addEventListener('click', async () => {
  if (!S.job) return;
  $('stop').disabled = true; $('progMsg').textContent = 'Stopping... (finishing the current step)';
  try { await fetch(`/api/jobs/${S.job}/stop`, {method: 'POST'}); } catch(e){}
});

/* ---------- wiring ---------- */
document.querySelectorAll('input[name=source]').forEach(r => r.addEventListener('change', updateSource));
$('type').addEventListener('change', updateCustom);
$('filter').addEventListener('input', () => { renderTable(); if (S.view === 'map') renderMap(); });
document.querySelectorAll('th button[data-sort]').forEach(b => b.addEventListener('click', () => {
  const k = b.dataset.sort;
  S.sort = S.sort.key === k ? {key: k, dir: -S.sort.dir} : {key: k, dir: 1};
  renderTable();
}));
$('vTable').addEventListener('click', () => setView('table'));
$('vMap').addEventListener('click', () => setView('map'));
$('cpEmails').addEventListener('click', () => copy([...new Set(visibleRows().map(x => x.r.Email).filter(Boolean))].join('\n'), 'Emails'));
$('cpPhones').addEventListener('click', () => copy(visibleRows().map(x => (x.r.Phone || '').split(' / ')[0]).filter(Boolean).join('\n'), 'Phone numbers'));

C.kerixCities.forEach(c => $('kcity').add(new Option(c, c)));
$('max').value = C.defaultMax; $('max').max = C.maxLimit;
$('outFolder').textContent = C.outputFolder;
const lastCity = store.get('bf-city', '');
if (lastCity) $('city').value = lastCity;
$('city').addEventListener('change', () => store.set('bf-city', $('city').value));
renderPopular(); renderExamples(); renderRecent(); updateSource();
</script>
</body>
</html>
"""


# =============================================================================
#  The 3 built-in test cases  (python app.py --test)
# =============================================================================

def expect(actual: object, expected: object, what: str) -> None:
    if actual != expected:
        raise AssertionError(f"{what}: expected {expected!r} but got {actual!r}")


def test_osm_rows() -> None:
    element = {"type": "node", "id": 42, "lat": 48.85, "lon": 2.35, "tags": {
        "name": "Boulangerie  Dupont", "phone": "01 42 33 44 55; +33 6 12 34 56 78",
        "contact:email": "Contact@Dupont.fr", "website": "www.dupont.fr",
        "addr:housenumber": "12", "addr:street": "Rue de Rivoli", "addr:postcode": "75004", "addr:city": "Paris"}}
    row = element_to_row(element, "Bakeries", "fr")
    expect(row, {"Name": "Boulangerie Dupont", "Category": "Bakeries", "Phone": "+33142334455 / +33612345678",
                 "Email": "contact@dupont.fr", "Website": "http://www.dupont.fr",
                 "Address": "12 Rue de Rivoli, 75004 Paris", "Source": "https://www.openstreetmap.org/node/42",
                 "Lat": "48.85", "Lon": "2.35"},
           "French bakery row")
    german = element_to_row({"type": "way", "id": 7, "center": {"lat": 52.5, "lon": 13.4}, "tags": {"name": "Bäckerei", "contact:phone": "030 1234567",
                             "addr:street": "Hauptstraße", "addr:housenumber": "5"}}, "Bakeries", "de")
    expect((german["Phone"], german["Address"], german["Lat"]), ("+49301234567", "Hauptstraße 5", "52.5"),
           "German row (map position taken from the building's centre)")
    expect(normalize_phone_intl("05 22 86 08 88", "ma"), "+212522860888", "Moroccan phone")
    expect(normalize_phone_intl("(212) 555-0147", "us"), "+12125550147", "US phone")
    expect(normalize_phone_intl("", "fr"), "", "empty phone")


def test_queries() -> None:
    city = {"osm_type": "relation", "osm_id": "120965", "lat": "45.75", "lon": "4.83"}
    query = build_overpass_query(["amenity=dentist", "healthcare=dentist"], city, 300, False)
    expect(query, '[out:json][timeout:%d];area(id:3600120965)->.a;(nwr["amenity"="dentist"](area.a);'
                  'nwr["healthcare"="dentist"](area.a););out center tags 300;' % OVERPASS_TIMEOUT_SECONDS,
           "query for a city with a boundary")
    village = {"osm_type": "node", "osm_id": "5", "lat": "31.6", "lon": "-8.0"}
    expect(f"(around:{SEARCH_RADIUS_METERS},31.6,-8.0)" in build_overpass_query(["shop=bakery"], village, 10, False),
           True, "query around a point")
    with_contact = build_overpass_query(["shop=bakery"], city, 10, True)
    expect(with_contact.count('nwr["shop"="bakery"]'), len(CONTACT_KEYS), "one line per contact field")
    expect(tag_filter("craft"), '"craft"', "tag without value")
    picked = choose_place([{"osm_type": "node", "osm_id": 1}, {"osm_type": "relation", "osm_id": 2}])
    expect(picked["osm_id"], 2, "a city boundary is preferred over a point")


def test_cleaning_and_files() -> None:
    def row(name, phone="", address="", source=""):
        return {"Name": name, "Phone": phone, "Email": "", "Website": "", "Address": address, "Source": source}
    rows = [row("Café Lumière", "+33100000001", "1 rue A", "https://www.openstreetmap.org/node/1"),
            row("Café Lumière", "+33100000001", "1 rue A", "https://www.openstreetmap.org/node/1"),  # same place
            row("CAFE  LUMIERE", "+33100000001", "1 Rue A"),           # same name + phone
            row("Café Lumière", "+33100000099", "9 rue B"),            # other branch: kept
            row("", "+33100000002"),                                   # no name
            row("Nameless Contact"),                                   # no contact detail
            row("=HYPERLINK()", "+33100000003")]                       # must not run in Excel
    table, empty_removed, duplicates_removed = clean_rows(rows, "Cafes")
    expect(list(table["Name"]), ["Café Lumière", "Café Lumière", "'=HYPERLINK()"], "rows kept")
    expect((empty_removed, duplicates_removed), (2, 2), "empty rows / duplicates removed")
    expect(set(table["Category"]), {"Cafes"}, "category filled in")
    with tempfile.TemporaryDirectory() as folder:
        files = write_files(table, "test_cafes", Path(folder))
        back = pd.read_excel(Path(folder) / files["xlsx"], dtype=str).fillna("")
        expect(list(back.columns), COLUMNS, "Excel columns")
        expect(back["Phone"].tolist()[0], "+33100000001", "phone stays text in Excel")
        expect(len(pd.read_csv(Path(folder) / files["csv"], dtype=str)), 3, "CSV rows")


def run_self_tests() -> int:
    tests = [("Test 1 - map data becomes clean rows (phones, emails, addresses)", test_osm_rows),
             ("Test 2 - searches are built for any city", test_queries),
             ("Test 3 - duplicates/empty rows removed, Excel and CSV written", test_cleaning_and_files)]
    failed = 0
    for title, test in tests:
        try:
            test()
            print(f"PASS   {title}")
        except AssertionError as problem:
            failed += 1
            print(f"FAIL   {title}\n       {problem}")
        except Exception as problem:
            failed += 1
            log.exception("Test crashed: %s", title)
            print(f"ERROR  {title}\n       {problem!r}")
    print("\nALL 3 TESTS PASSED" if not failed else f"\n{failed} TEST(S) FAILED")
    return 1 if failed else 0


# =============================================================================
#  Start
# =============================================================================

def free_port(start: int) -> int | None:
    for port in range(start, start + 20):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as probe:
            try:
                probe.bind((HOST, port))
                return port
            except OSError:
                continue
    return None


def main() -> int:
    global ENGINE
    make_console_safe()
    parser = argparse.ArgumentParser(description="Business Finder - local website")
    parser.add_argument("--test", action="store_true", help="run the 3 built-in test cases")
    parser.add_argument("--no-browser", action="store_true", help="do not open the browser")
    options = parser.parse_args()
    log_path = setup_logging()
    if options.test:
        return run_self_tests()

    ENGINE = load_engine()
    port = free_port(PORT)
    if port is None:
        print(f"No free port found between {PORT} and {PORT + 19}. Close other programs and try again.")
        return 1
    url = f"http://{HOST}:{port}"
    print("=" * 70)
    print(" Business Finder is running.")
    print(f" Open this address in your browser:  {url}")
    print(" Keep this window open while you use the site. Close it to stop.")
    if ENGINE is None:
        print(" Note: Morocco (kerix.net) source unavailable - the scrape_..._casablanca.py files "
              "are missing or could not be loaded (see the log file).")
    if log_path:
        print(f" Log file: {log_path}")
    print("=" * 70, flush=True)
    log.info("Started on %s", url)
    if OPEN_BROWSER and not options.no_browser:
        threading.Timer(1.2, lambda: webbrowser.open(url)).start()
    app.run(host=HOST, port=port, debug=False, threaded=True, use_reloader=False)
    return 0


if __name__ == "__main__":
    try:
        code = main()
    except KeyboardInterrupt:
        print("\nStopped.")
        code = 0
    except Exception as problem:
        log.exception("Fatal error")
        print(f"\nThe program had to stop: {problem!r}. Details are in the log file.")
        code = 1
    sys.exit(code)
