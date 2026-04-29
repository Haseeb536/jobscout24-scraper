#!/usr/bin/env python3
"""
JobScout24.ch Daily Scraper – incremental save, multi-category job coverage
"""

import os
import sys
import json
import re
import time
import hashlib
from html import unescape
from datetime import datetime
from typing import List, Dict, Callable, Optional, Tuple
from concurrent.futures import ThreadPoolExecutor
from urllib.parse import urlparse, urlunparse

import requests

# Windows consoles often default to cp1252 and cannot print emoji.
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

import pandas as pd
from bs4 import BeautifulSoup

# ==================== CONFIGURATION ====================
KEYWORD_FILE = "keyword.txt"      # Search filter — which jobs to scrape (see keyword.txt)
DEFAULT_KEYWORD = "IT"
KEYWORD = DEFAULT_KEYWORD
SEARCH_SLUG = "it"                # Derived from KEYWORD → /en/jobs/{slug}/
MAX_JOBS = 0                      # 0 = scrape all listings for the keyword
REQUEST_DELAY = 0.4               # Seconds between search pages
DETAIL_WORKERS = 8                # Parallel job-detail fetches
DATE_FETCH_WORKERS = 3            # Slower parallel fetch for dates (avoids 403 rate limits)
SAVE_EVERY = 25                   # Save Excel/CSV after every N detail pages
REPROCESS_CACHE_ONLY = False      # True = fix cached data + re-export (no new scraping)
SCRAPE_SUBCATEGORIES = True       # Also scrape IT subcategory search URLs (merged + deduped)
ENABLE_LOCATION_GEOCODE = False   # True = OpenStreetMap lookup by company name (last resort, slow)
REQUEST_TIMEOUT = 25
BASE_URL = "https://www.jobscout24.ch"

OUTPUT_DIR = "output"
EXCEL_FILE = "job_postings.xlsx"
CSV_FILE = "job_postings.csv"
QUALITY_REPORT_FILE = "quality_report.csv"
NEEDS_REVIEW_FILE = "needs_review.csv"
STATE_FILE = "scraper_state.json"
PROGRESS_FILE = "scrape_progress.json"
ITEMS_CACHE_FILE = "scrape_items_cache.json"
SOURCE = "jobscout24"
TRACKING_QUERY_PARAMS = {
    "utm_source", "utm_medium", "utm_campaign", "utm_term", "utm_content",
    "ref", "source", "tracking", "fbclid", "gclid", "mc_cid", "mc_eid",
}

KNOWN_RECRUITERS = {
    "adecco", "randstad", "manpower", "yellowshark", "universal-job",
    "universal job", "careerplus", "joker personal", "work selection",
    "umano", "personal service", "hays", "michael page", "robert half",
    "spring professional", "avant-garde", "coopers", "professionals",
}

SWISS_CANTONS = {
    "AG", "AI", "AR", "BE", "BL", "BS", "FR", "GE", "GL", "GR", "JU", "LU",
    "NE", "NW", "OW", "SG", "SH", "SO", "SZ", "TG", "TI", "UR", "VD", "VS",
    "ZG", "ZH",
}

CITY_TO_CANTON = {
    "zürich": "ZH", "zurich": "ZH", "zuerich": "ZH", "winterthur": "ZH", "uster": "ZH", "dübendorf": "ZH",
    "wallisellen": "ZH", "kloten": "ZH", "bülach": "ZH", "wädenswil": "ZH", "horgen": "ZH",
    "bern": "BE", "biel": "BE", "bienne": "BE", "thun": "BE", "köniz": "BE", "burgdorf": "BE",
    "basel": "BS", "basel-stadt": "BS", "basel-landschaft": "BL", "allschwil": "BL", "liestal": "BL",
    "genf": "GE", "geneva": "GE", "genève": "GE", "carouge": "GE", "lancy": "GE",
    "lausanne": "VD", "montreux": "VD", "nyon": "VD", "morges": "VD", "yverdon": "VD",
    "luzern": "LU", "lucerne": "LU", "emmen": "LU", "kriens": "LU",
    "st. gallen": "SG", "st gallen": "SG", "rapperswil": "SG", "wil": "SG",
    "lugano": "TI", "locarno": "TI", "bellinzona": "TI", "mendrisio": "TI",
    "olten": "SO", "neuendorf": "SO", "grenchen": "SO", "solothurn": "SO",
    "aarau": "AG", "baden": "AG", "wettingen": "AG", "brugg": "AG", "oftringen": "AG",
    "chur": "GR", "davos": "GR", "st. moritz": "GR",
    "schaffhausen": "SH", "neuchâtel": "NE", "neuchatel": "NE",
    "fribourg": "FR", "freiburg": "FR", "sion": "VS", "sierre": "VS",
    "zug": "ZG", "baar": "ZG", "frauenfeld": "TG", "kreuzlingen": "TG",
    "delémont": "JU", "delemont": "JU", "sarnen": "OW", "stans": "NW",
    "altdorf": "UR", "glarus": "GL", "appenzell": "AI", "herisau": "AR",
}

STREET_INDICATORS = re.compile(
    r"(strasse|str\.|\bweg\b|platz|gasse|allee|\brue\b|\bvia\b|chemin|\broute\b|"
    r"graben|ufer|ring|güterstrasse|industriestrasse|postfach|\d{1,4}\s*$)",
    re.I,
)

SUBCATEGORY_RULES = [
    # --- IT & Technology ---
    ("Cyber Security", (
        r"cyber\s*security", r"informationssicherheit", r"security engineer",
        r"soc analyst", r"penetration test", r"cybersecurity",
    )),
    ("DevOps", (r"devops", r"dev-ops", r"site reliability", r"\bsre\b", r"platform engineer")),
    ("Cloud", (r"cloud engineer", r"cloud architect", r"\baws\b", r"\bazure\b", r"google cloud", r"\bgcp\b")),
    ("ERP / SAP", (r"\bsap\b", r"\berp\b", r"\babap\b", r"s/4hana", r"sap consultant")),
    ("Data / BI", (
        r"data engineer", r"data analyst", r"business intelligence", r"\bbi developer\b",
        r"power bi", r"\betl\b", r"data warehouse", r"datenanalyst",
    )),
    ("Software Development", (
        r"software developer", r"software engineer", r"software entwickler",
        r"fullstack", r"full-stack", r"backend developer", r"frontend developer",
        r"programmier", r"java developer", r"\.net developer", r"python developer",
    )),
    ("System Engineering", (
        r"system engineer", r"systems engineer", r"systemadministrator",
        r"system administrator", r"sysadmin", r"infrastructure engineer",
    )),
    ("Network Engineering", (
        r"network engineer", r"netzwerk", r"network administrator", r"network admin",
    )),
    ("IT Support", (
        r"it support", r"it-supporter", r"technical support", r"service desk",
        r"user support", r"it supporter", r"ict system",
    )),
    ("Helpdesk", (r"helpdesk", r"help desk", r"1st level", r"first level support")),
    ("IT Consulting", (r"it consultant", r"it consulting", r"it berater", r"it-berater")),
    # --- Healthcare & Pharma ---
    ("Pharmacy", (r"pharmacien", r"pharmazeut", r"pharmacist", r"apotheker", r"offizin")),
    ("Nursing / Care", (
        r"\bpflege\b", r"pflegefach", r"nurse", r"krankenpflege", r"gesundheits- und krankenpfleger",
        r"fachfrau gesundheit", r"spitex",
    )),
    ("Medicine / Physician", (
        r"arzt", r"ärztin", r"physician", r"medizin", r"facharzt", r"oberarzt",
    )),
    ("Medical Technology", (r"medtech", r"medical device", r"medizintechnik", r"biomed")),
    ("Laboratory", (r"laborant", r"laboratory", r"labor", r"lab technician", r"analytik")),
    # --- Finance & Accounting ---
    ("Accounting", (
        r"accountant", r"buchhalter", r"buchhaltung", r"finanzbuchhalter", r"group accountant",
    )),
    ("Controlling", (r"controller", r"controlling", r"financial controller")),
    ("Banking", (r"bank", r"banking", r"private banking", r"relationship manager")),
    ("Audit / Tax", (r"auditor", r"revision", r"steuer", r"tax consultant", r"treuhänder")),
    ("Finance Management", (r"finanzleiter", r"cfo", r"finance manager", r"head of finance")),
    # --- Sales & Marketing ---
    ("Sales", (
        r"\bsales\b", r"verkauf", r"verkäufer", r"key account", r"account manager",
        r"business development", r"vertrieb",
    )),
    ("Marketing", (r"marketing", r"brand manager", r"content marketing", r"seo\b", r"social media")),
    ("Customer Service", (
        r"customer service", r"kundenberater", r"kundendienst", r"client consulting",
        r"customer support",
    )),
    # --- Engineering (non-IT) ---
    ("Mechanical Engineering", (
        r"mechanical engineer", r"maschinenbau", r"mechatronik", r"produktionsingenieur",
    )),
    ("Electrical Engineering", (
        r"elektroingenieur", r"electrical engineer", r"elektroplaner", r"elektro projektleiter",
    )),
    ("Civil Engineering", (r"bauingenieur", r"civil engineer", r"tiefbau", r"hochbau")),
    ("Project Engineering", (
        r"projektingenieur", r"project engineer", r"projektleiter technik",
    )),
    # --- Design & Creative ---
    ("Graphic Design", (r"graphic design", r"grafiker", r"grafikdesign")),
    ("UX / UI Design", (r"ux design", r"ui design", r"product design", r"interaction design")),
    ("Architecture", (r"architekt", r"architect", r"architektur")),
    # --- HR & Administration ---
    ("Human Resources", (r"human resources", r"\bhr\b", r"personalwesen", r"recruiter", r"personalberater")),
    ("Administration", (
        r"administration", r"sachbearbeiter", r"backoffice", r"office manager",
        r"assistentin", r"assistant",
    )),
    ("Secretarial", (r"sekretär", r"secretary", r"executive assistant", r"pa\b")),
    # --- Logistics & Transport ---
    ("Logistics", (r"logistik", r"logistics", r"supply chain", r"lager", r"warehouse")),
    ("Transport / Driving", (
        r"chauffeur", r"fahrer", r"driver", r"transport", r"speditions",
    )),
    # --- Construction & Trades ---
    ("Construction", (r"bauleiter", r"construction", r"baustelle", r"polier", r"maurer")),
    ("Electrical Trade", (r"elektroinstallateur", r"elektriker", r"electrician")),
    ("HVAC / Climate", (r"hlk", r"heizung", r"kälte", r"wärmepumpe", r"sanitär", r"hvac")),
    # --- Hospitality & Gastronomy ---
    ("Gastronomy", (r"koch", r"chef de cuisine", r"gastronomie", r"restaurant", r"service gastronomie")),
    ("Hotel / Hospitality", (r"hotel", r"receptionist", r"hotellerie", r"gastro")),
    # --- Education & Social ---
    ("Teaching / Education", (r"lehrer", r"teacher", r"dozent", r"ausbilder", r"pädagog")),
    ("Social Work", (r"sozialarbeiter", r"social work", r"sozialpädagog", r"case manager")),
    ("Coaching", (r"coach", r"job coach", r"berufsberater")),
    # --- Legal ---
    ("Legal", (r"jurist", r"lawyer", r"rechtsanwalt", r"legal counsel", r"paralegal")),
    # --- Production & Manufacturing ---
    ("Production", (r"produktion", r"production", r"maschinenbediener", r"produktionsmitarbeiter")),
    ("Quality Assurance", (r"quality assurance", r"qualitätssicherung", r"qs\b", r"qm\b")),
    # --- Management (generic) ---
    ("Project Management", (
        r"project manager", r"projektleiter", r"program manager", r"projektmanager",
    )),
    ("General Management", (
        r"geschäftsführer", r"ceo", r"managing director", r"teamleiter", r"bereichsleiter",
        r"department head", r"head of",
    )),
]

REVIEW_REASONS = [
    ("job_title", "missing job title"),
    ("company", "missing company"),
    ("city", "missing location"),
    ("workload_min", "missing workload"),
    ("full_description_raw", "missing description"),
    ("main_category", "missing category"),
]

CITY_ALIASES = {
    "berne": "Bern", "bern": "Bern", "region bern": "Bern",
    "zurich": "Zürich", "zuerich": "Zürich", "zürich": "Zürich",
    "region zürich": "Zürich", "region zurich": "Zürich", "region zuerich": "Zürich",
    "geneva": "Genève", "genf": "Genève", "genève": "Genève",
    "lucerne": "Luzern", "luzern": "Luzern",
    "basel": "Basel", "biel": "Biel", "bienne": "Biel",
    "st. gallen": "St. Gallen", "st gallen": "St. Gallen",
    "winterthur": "Winterthur", "lausanne": "Lausanne",
    "solothurn": "Solothurn", "olten": "Olten",
}

SKILL_PATTERNS = [
    ("Python", r"\bpython\b"),
    ("SQL", r"\bsql\b"),
    ("Java", r"\bjava\b(?!\s*script)"),
    ("JavaScript", r"\bjavascript\b|\bjs\b"),
    ("TypeScript", r"\btypescript\b"),
    ("C# / .NET", r"\bc#\b|\.net\b|\bdotnet\b|\basp\.net\b"),
    ("SAP", r"\bsap\b|\babap\b|\bs/4hana\b"),
    ("Azure", r"\bazure\b"),
    ("AWS", r"\baws\b|amazon web services"),
    ("Google Cloud", r"\bgoogle cloud\b|\bgcp\b"),
    ("Docker", r"\bdocker\b"),
    ("Kubernetes", r"\bkubernetes\b|\bk8s\b"),
    ("Linux", r"\blinux\b|\bubuntu\b|\bdebian\b|\bcentos\b|\bred hat\b"),
    ("Windows", r"\bwindows\b|\bwindows server\b"),
    ("Microsoft 365", r"\bmicrosoft 365\b|\boffice 365\b|\bm365\b|\bo365\b"),
    ("Network", r"\bnetwork\b|\bnetzwerk\b|\blan\b|\bwlan\b|\bvpn\b"),
    ("Security", r"\bsecurity\b|\bsicherheit\b|\bcyber\s*security\b|\bsoc\b"),
    ("DevOps", r"\bdevops\b|\bsre\b|site reliability"),
    ("Power BI", r"\bpower\s*bi\b"),
    ("Business Analysis", r"\bbusiness analyst\b|\bbusiness analysis\b"),
    ("Service Desk", r"\bservice desk\b|\bhelpdesk\b|\b1st level\b|\b2nd level\b"),
    ("Project Management", r"\bproject management\b|\bprojektleitung\b|\bprojektmanagement\b"),
]

REMOTE_TERMS = (
    "100% remote", "fully remote", "remote work", "remote job", "remote position",
    "work from home", "work-from-home", "home office", "home-office", "homeoffice",
    "homeoffice möglich", "homeoffice moeglich", "mobiles arbeiten", "mobile working",
    "flexible workplace", "telework", "teleworking", "remote-first", "remote first",
)
HYBRID_TERMS = (
    "hybrid", "hybrid work", "hybrid model", "teilweise remote", "partly remote",
    "mix of office and remote", "office and home",
)
ONSITE_TERMS = (
    "on-site", "onsite", "on site", "office-based", "office based", "vor ort",
    "am standort", "präsenz", "praesenz",
)
EXPIRED_PAGE_MARKERS = (
    "ad has expired",
    "listing has expired",
    "inserat abgelaufen",
    "anzeige abgelaufen",
    "inserat ist abgelaufen",
    "n'est plus disponible",
    "non è più disponibile",
    "nicht mehr verfügbar",
    "nicht mehr verfuegbar",
    "not available anymore",
    "the ad you are looking for is not available",
)
INACTIVE_PAGE_STATUSES = {"expired", "not_found"}


def _coerce_is_expired(val) -> bool:
    return val in (True, "yes", "Yes", "TRUE", "true", 1, "1")


def is_inactive_listing(job: Dict) -> bool:
    if job.get("page_status") in INACTIVE_PAGE_STATUSES:
        return True
    return _coerce_is_expired(job.get("is_expired"))


def _item_has_review_gaps(item: Dict) -> bool:
    """True when required fields are missing on a listing that is not yet marked inactive."""
    if is_inactive_listing(item):
        return False
    if is_missing(item.get("job_title") or item.get("title")):
        return True
    if is_missing(item.get("company")):
        return True
    if is_missing(item.get("city")):
        return True
    if is_missing(item.get("workload_min")):
        return True
    if is_missing(item.get("full_description_raw") or item.get("description_full")):
        return True
    if is_missing(item.get("main_category")):
        return True
    return False


def _needs_listing_status_refresh(item: Dict) -> bool:
    """Re-fetch detail page when status unknown or job would otherwise land in Needs Review."""
    if is_inactive_listing(item):
        return False
    page_status = item.get("page_status")
    if is_missing(page_status) or page_status == "unknown":
        return True
    return _item_has_review_gaps(item)


def detect_page_status(html: str, http_status: int) -> Dict[str, object]:
    """Classify job detail page availability (active / expired / not_found / error / unknown)."""
    if http_status == 410:
        return _page_status_fields("expired", True, f"HTTP {http_status}")
    if http_status == 404:
        return _page_status_fields("not_found", True, f"HTTP {http_status}")
    if http_status in (403, 429, 500, 502, 503):
        return _page_status_fields("error", False, f"HTTP {http_status}")
    if http_status and http_status >= 400:
        return _page_status_fields("error", False, f"HTTP {http_status}")

    if not html:
        return _page_status_fields("unknown", False, "empty response")

    lower = html.lower()
    for marker in EXPIRED_PAGE_MARKERS:
        if marker in lower:
            return _page_status_fields("expired", True, marker)

    soup = BeautifulSoup(html, "html.parser")
    page_text = soup.get_text(" ", strip=True).lower()
    if "ad has expired" in page_text or soup.select_one("[class*='expir']"):
        if any(marker in page_text for marker in EXPIRED_PAGE_MARKERS) or "ad has expired" in page_text:
            return _page_status_fields("expired", True, "ad has expired")

    if soup.select_one(".job-description, .job-details-top"):
        return _page_status_fields("active", False, "")

    if any(marker in lower for marker in EXPIRED_PAGE_MARKERS):
        return _page_status_fields("expired", True, "expired page content")

    return _page_status_fields("unknown", False, "")


def _page_status_fields(page_status: str, is_expired: bool, reason: str) -> Dict[str, object]:
    return {
        "page_status": page_status,
        "listing_status": page_status,
        "is_expired": bool(is_expired),
        "expired_reason": reason or "",
    }


def _fetch_job_page(url: str) -> Tuple[str, int, Dict[str, str]]:
    """Fetch a single job detail page without aborting the whole scraper on 410/404."""
    try:
        response = http.get(url, timeout=REQUEST_TIMEOUT)
        html = response.text or ""
        page_info = detect_page_status(html, response.status_code)
        return html, response.status_code, page_info
    except requests.RequestException as exc:
        return "", 0, _page_status_fields("error", False, str(exc)[:120])


def _slug_to_subcategory_label(slug: str) -> str:
    return re.sub(r"\s+", " ", slug.replace("-", " ").strip()).title()


def _discover_subcategory_slugs(main_slug: str) -> List[str]:
    """Discover related subcategory search slugs from the main category page."""
    url = f"{BASE_URL}/en/jobs/{main_slug}/"
    try:
        html = _fetch_html(url)
    except requests.RequestException:
        return []

    soup = BeautifulSoup(html, "html.parser")
    discovered = []
    main_lower = main_slug.lower()
    for link in soup.select("a[href*='/en/jobs/']"):
        href = link.get("href", "")
        match = re.search(r"/en/jobs/([^/?#]+)/?", href)
        if not match:
            continue
        slug = match.group(1).replace("%20", " ").lower()
        if slug in (main_lower, "advanced-search", ""):
            continue
        if slug.startswith(main_lower) or slug.startswith("it ") or slug in (
            "software engineer", "database administrator", "security", "network engineer",
            "system engineer", "web developer", "data analyst",
        ):
            discovered.append(slug)
    return sorted(set(discovered))


def _build_search_slugs(main_slug: str) -> List[Tuple[str, str]]:
    """Return (slug, subcategory_label) pairs for main + optional subcategory searches."""
    slugs: List[Tuple[str, str]] = [(main_slug, "")]
    use_subcategories = SCRAPE_SUBCATEGORIES or "--subcategories" in sys.argv
    if use_subcategories:
        for slug in _discover_subcategory_slugs(main_slug):
            slugs.append((slug, _slug_to_subcategory_label(slug)))
    return slugs


def _parse_expired_listing(listing: Dict, page_info: Dict[str, str]) -> Dict:
    """Build a cache item for listings that are no longer available online."""
    url = canonicalize_url(listing.get("url", ""))
    uuid = extract_uuid_from_url(url)
    item = {
        "source": SOURCE,
        "source_job_uuid": uuid or "",
        "internal_job_id": build_internal_job_id(SOURCE, uuid) if uuid else "",
        "source_url": url,
        "canonical_job_url": url,
        "title": listing.get("title", ""),
        "company": listing.get("company", ""),
        "location": listing.get("location", ""),
        "tags": listing.get("tags", ""),
        "search_subcategory": listing.get("search_subcategory", ""),
        "source_category": listing.get("source_category", KEYWORD),
        "source_sub_category": listing.get("source_sub_category", ""),
        **page_info,
        "workload_raw": "",
        "workload_min": "",
        "workload_max": "",
        "employment_type": "",
        "full_description_raw": "",
        "description_full": "",
        "page_checked_at": datetime.now().isoformat(),
    }
    return item


def is_missing(val) -> bool:
    return val in (None, "", "unknown")


CATEGORICAL_UNKNOWN_FIELDS = {"remote_type", "employment_type"}
BOOLEAN_EXPORT_COLUMNS = {"is_expired"}


def clean_export_value(val, column: str = ""):
    if column in BOOLEAN_EXPORT_COLUMNS:
        return _coerce_is_expired(val)
    if isinstance(val, float) and pd.isna(val):
        val = ""
    if column in CATEGORICAL_UNKNOWN_FIELDS:
        return val if val not in (None, "") else "unknown"
    if val in (None, "unknown"):
        return ""
    return val


def normalize_city_display(city: str) -> str:
    if is_missing(city):
        return ""
    cleaned = city.strip().rstrip(",").strip()
    key = cleaned.lower()
    if key.startswith("region "):
        key = key[7:].strip()
    if key in CITY_ALIASES:
        return CITY_ALIASES[key]
    if key.endswith(" ag") or key.endswith(" sz"):
        cleaned = re.sub(r"\s+(AG|SZ|ZH|BE|SG|LU|SO|TG|BL|BS|VD|GE|TI|FR|VS|NE|JU|GL|SH|AR|AI|OW|NW|UR|ZG)$", "", cleaned, flags=re.I)
        key = cleaned.lower()
        if key in CITY_ALIASES:
            return CITY_ALIASES[key]
    return _normalize_city_name(cleaned) or cleaned


def validate_canton(city: str, postal_code: str, canton: str) -> str:
    """Keep existing canton when valid; fill or correct only when missing or invalid."""
    existing = (canton or "").strip().upper()
    if existing in SWISS_CANTONS:
        return existing
    inferred = ""
    if not is_missing(postal_code):
        inferred = _canton_from_postal(str(postal_code))
    if inferred in SWISS_CANTONS and inferred != "unknown":
        return inferred
    city_norm = normalize_city_display(city)
    if city_norm:
        city_canton = CITY_TO_CANTON.get(city_norm.lower())
        if city_canton:
            return city_canton
    return "" if is_missing(existing) or existing == "UNKNOWN" else existing


def extract_skills(text: str) -> str:
    if not text or is_missing(text):
        return ""
    found = []
    for label, pattern in SKILL_PATTERNS:
        if re.search(pattern, text, re.I):
            found.append(label)
    return ", ".join(found)


def compute_expiry_check(publication_date: str, status: str) -> str:
    if status != "active" or is_missing(publication_date):
        return ""
    parsed = _parse_date_flexible(publication_date)
    if not parsed:
        return ""
    days = (datetime.now() - parsed).days
    if days > 180:
        return "probably_expired"
    if days > 90:
        return "check"
    return ""


def _parse_date_flexible(value: str) -> Optional[datetime]:
    if is_missing(value):
        return None
    value = str(value).strip()
    formats = (
        "%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y",
        "%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M:%SZ",
    )
    for fmt in formats:
        try:
            return datetime.strptime(value[: len("2006-01-02T15:04:05")], fmt)
        except ValueError:
            continue
    match = re.match(r"(\d{4})-(\d{2})-(\d{2})", value)
    if match:
        try:
            return datetime(int(match.group(1)), int(match.group(2)), int(match.group(3)))
        except ValueError:
            pass
    match = re.match(r"(\d{2})[./](\d{2})[./](\d{4})", value)
    if match:
        try:
            return datetime(int(match.group(3)), int(match.group(2)), int(match.group(1)))
        except ValueError:
            pass
    return None


def _extract_jsonld_employment_types(soup: BeautifulSoup) -> List[str]:
    types: List[str] = []
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or "")
        except (json.JSONDecodeError, TypeError):
            continue
        for obj in (data if isinstance(data, list) else [data]):
            if not isinstance(obj, dict) or obj.get("@type") != "JobPosting":
                continue
            raw = obj.get("employmentType") or []
            if isinstance(raw, str):
                raw = [raw]
            types.extend(str(t).strip().upper() for t in raw if t)
            return types
    return types


def _employment_type_from_jsonld(types: List[str]) -> str:
    if not types:
        return ""
    normalized = {t.upper() for t in types}
    if "TEMPORARY" in normalized:
        return "temporary"
    if "INTERN" in normalized:
        return "internship"
    if "CONTRACTOR" in normalized:
        return "freelance"
    if "PART_TIME" in normalized and "FULL_TIME" not in normalized:
        return "part-time"
    if "FULL_TIME" in normalized and "PART_TIME" not in normalized:
        return "full-time"
    return ""


def extract_workload_from_page(
    soup: Optional[BeautifulSoup] = None,
    title: str = "",
    tags: str = "",
    description: str = "",
) -> Dict:
    """Prefer structured detail-page workload tag, then title, listing tags, description."""
    if soup is not None:
        top = soup.select_one(".job-details-top")
        if top:
            for el in top.select("span.tag, span.tag-readonly"):
                text = el.get_text(strip=True)
                if re.search(r"\d\s*%", text):
                    result = parse_workload_fields(title=text)
                    if not is_missing(result.get("workload_min")):
                        return result
    if title:
        result = parse_workload_fields(title=title)
        if not is_missing(result.get("workload_min")):
            return result
    if tags:
        result = parse_workload_fields(tags=tags)
        if not is_missing(result.get("workload_min")):
            return result
    if description:
        result = parse_workload_fields(description=description)
        if not is_missing(result.get("workload_min")):
            return result
    return {"workload_raw": "", "workload_min": "", "workload_max": ""}


def _employment_type_from_detail_header(soup: BeautifulSoup) -> str:
    top = soup.select_one(".job-details-top")
    if not top:
        return ""
    text = top.get_text(" ", strip=True).lower()
    if "apprenticeship" in text or "lehrstelle" in text:
        return "apprenticeship"
    if "internship" in text or "praktikum" in text:
        return "internship"
    if "freelance" in text or "freiberuflich" in text:
        return "freelance"
    if "temporary" in text or "temporär" in text or "befristet" in text:
        return "temporary"
    if "permanent position" in text or "permanent" in text or "festanstellung" in text:
        return "permanent"
    if "part-time" in text or "teilzeit" in text:
        return "part-time"
    if "full-time" in text or "vollzeit" in text:
        return "full-time"
    return ""

_pgeocode_nomi = None
_company_address_cache: Dict[str, Dict] = {}
_geocode_cache: Dict[str, Dict] = {}


def _get_pgeocode():
    global _pgeocode_nomi
    if _pgeocode_nomi is None:
        import pgeocode
        _pgeocode_nomi = pgeocode.Nominatim("ch")
    return _pgeocode_nomi

PLZ_CANTON_RANGES = [
    (1000, 1299, "VD"), (1200, 1299, "GE"), (1700, 1799, "FR"), (1800, 1899, "VD"),
    (1900, 1999, "VS"), (2000, 2999, "NE"), (3000, 3999, "BE"), (4000, 4999, "BL"),
    (5000, 5999, "AG"), (6000, 6499, "LU"), (6500, 6999, "TI"), (7000, 7999, "GR"),
    (8000, 8999, "ZH"), (9000, 9499, "SG"), (9500, 9658, "TG"),
]

IMPORTANT_FIELDS = [
    "job_title", "company", "city", "workload_min", "workload_max",
    "employment_type", "full_description_raw",
]

HTTP_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
    "Accept-Language": "en-CH,en;q=0.9,de;q=0.8",
}

http = requests.Session()
http.headers.update(HTTP_HEADERS)


def _keyword_to_slug(keyword: str) -> str:
    slug = keyword.strip().lower()
    slug = re.sub(r"[^\w\s-]", "", slug, flags=re.UNICODE)
    slug = re.sub(r"[-\s]+", "-", slug).strip("-")
    return slug or "it"


def load_search_config() -> tuple:
    """Read search keyword from KEYWORD_FILE; return (keyword, url_slug)."""
    keyword = DEFAULT_KEYWORD
    if os.path.exists(KEYWORD_FILE):
        with open(KEYWORD_FILE, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith("#"):
                    keyword = line
                    break
    else:
        with open(KEYWORD_FILE, "w", encoding="utf-8") as f:
            f.write(f"# JobScout24 search keyword (first non-comment line is used)\n{DEFAULT_KEYWORD}\n")
        print(f"Created {KEYWORD_FILE} with default keyword '{DEFAULT_KEYWORD}'.")
    return keyword, _keyword_to_slug(keyword)


# ==================== IDENTIFICATION & NORMALIZATION ====================
def extract_uuid_from_url(url: str) -> str:
    """Extract JobScout24 job UUID from URL path (/en/job/{uuid}/)."""
    if not url:
        return ""
    match = re.search(r"/en/job/([a-f0-9-]{8,})/?", url, re.I)
    return match.group(1).lower() if match else ""


def canonicalize_url(url: str) -> str:
    """Return clean job URL without tracking query parameters."""
    if not url:
        return ""
    parsed = urlparse(url.strip())
    path = parsed.path or ""
    if not path.endswith("/"):
        path = path + "/"
    return urlunparse((parsed.scheme or "https", parsed.netloc, path, "", "", ""))


def build_internal_job_id(source: str, source_job_uuid: str) -> str:
    if source_job_uuid:
        return f"{source}_{source_job_uuid}"
    return ""


def _fallback_dedupe_key(title: str, company: str, city: str) -> str:
    parts = [
        re.sub(r"\s+", " ", (title or "").strip().lower()),
        re.sub(r"\s+", " ", (company or "").strip().lower()),
        re.sub(r"\s+", " ", (city or "").strip().lower()),
    ]
    return "|".join(parts)


def _merge_item_fields(keep: Dict, incoming: Dict) -> None:
    """Merge metadata from a duplicate hit without overwriting existing values."""
    scalar_fields = (
        "source_sub_category", "search_subcategory", "source_category",
        "jsonld_industry", "jsonld_occupational_category", "tags",
        "source_job_uuid", "internal_job_id", "canonical_job_url", "source_url",
        "title", "job_title", "company", "location", "location_raw", "city",
        "workload_min", "workload_max", "workload_raw", "employment_type",
        "full_description_raw", "description_full", "page_status", "posted_at",
    )
    for field in scalar_fields:
        if is_missing(keep.get(field)) and not is_missing(incoming.get(field)):
            keep[field] = incoming[field]

    for field in ("source_sub_category", "search_subcategory"):
        left = str(keep.get(field) or "").strip()
        right = str(incoming.get(field) or "").strip()
        if left and right and left.lower() != right.lower():
            merged = " | ".join(dict.fromkeys([left, right]))
            keep[field] = merged
        elif not left and right:
            keep[field] = right


def item_dedupe_keys(item: Dict) -> List[str]:
    """Return dedupe keys in priority order: internal id, uuid, url, content hash, fallback."""
    keys: List[str] = []
    url = item.get("canonical_job_url") or item.get("source_url") or item.get("url") or item.get("job_url") or ""
    uuid = item.get("source_job_uuid") or extract_uuid_from_url(url)
    internal_job_id = item.get("internal_job_id") or (build_internal_job_id(SOURCE, uuid) if uuid else "")
    if internal_job_id:
        keys.append(f"iid:{internal_job_id}")
    if uuid:
        keys.append(f"uuid:{SOURCE}:{uuid.lower()}")
    canon = canonicalize_url(url)
    if canon:
        keys.append(f"url:{canon}")
    content_hash = item.get("content_hash")
    if content_hash:
        keys.append(f"hash:{content_hash}")
    title = item.get("title") or item.get("job_title") or ""
    company = item.get("company") or item.get("company_name") or ""
    city = item.get("city") or item.get("location") or ""
    fb = _fallback_dedupe_key(title, company, city)
    if fb.replace("|", ""):
        keys.append(f"fallback:{fb}")
    return keys


def dedupe_jobs(items: List[Dict], merge_metadata: bool = True) -> List[Dict]:
    """Keep exactly one row per job — used after every scrape, cache, and export step."""
    if not items:
        return []

    key_to_item: Dict[str, Dict] = {}
    result: List[Dict] = []
    seen_markers: set = set()

    for item in items:
        keys = item_dedupe_keys(item)
        canonical = None
        for key in keys:
            if key in key_to_item:
                canonical = key_to_item[key]
                break

        if canonical is not None:
            if merge_metadata and canonical is not item:
                _merge_item_fields(canonical, item)
        else:
            canonical = item
            for key in keys:
                key_to_item[key] = canonical

        marker = id(canonical)
        if marker in seen_markers:
            continue
        seen_markers.add(marker)
        result.append(canonical)

    return result


def dedupe_listings(listings: List[Dict]) -> List[Dict]:
    return dedupe_jobs(listings, merge_metadata=True)


def dedupe_items(items: List[Dict]) -> List[Dict]:
    return dedupe_jobs(items, merge_metadata=True)


def count_duplicate_jobs(items: List[Dict]) -> int:
    """Return how many duplicate rows would exist without deduplication."""
    seen: set = set()
    duplicates = 0
    for item in items:
        keys = item_dedupe_keys(item)
        if any(k in seen for k in keys):
            duplicates += 1
            continue
        for k in keys:
            seen.add(k)
    return duplicates


def _canton_from_postal(postal_code: str) -> str:
    if not postal_code or not re.fullmatch(r"\d{4}", postal_code):
        return "unknown"
    plz = int(postal_code)
    for start, end, canton in PLZ_CANTON_RANGES:
        if start <= plz <= end:
            return canton
    return "unknown"


def _looks_like_street(text: str) -> bool:
    if not text or len(text.strip()) < 2:
        return False
    cleaned = text.strip()
    if STREET_INDICATORS.search(cleaned):
        return True
    if re.search(r"\d{1,4}\s*$", cleaned):
        return True
    if re.search(r"^\d{1,4}\s+\S", cleaned):
        return True
    return False


def _normalize_city_name(name: str) -> str:
    name = name.strip().rstrip(",").strip()
    if not name:
        return ""
    key = name.lower()
    if key.startswith("region "):
        key = key[7:].strip()
    if key in CITY_ALIASES:
        return CITY_ALIASES[key]
    aliases = {"zuerich": "Zürich", "zurich": "Zürich", "geneva": "Genève", "lucerne": "Luzern"}
    if key in aliases:
        return aliases[key]
    for city_key in CITY_TO_CANTON:
        if city_key.lower() == key:
            if city_key in ("zürich", "genève", "neuchâtel", "delémont"):
                return city_key[0].upper() + city_key[1:]
            return city_key.title() if city_key.isascii() else city_key
    return name


def _find_known_city_in_text(text: str) -> str:
    if not text:
        return ""
    lower = text.lower()
    for city_key in sorted(CITY_TO_CANTON.keys(), key=len, reverse=True):
        if re.search(r"\b" + re.escape(city_key) + r"\b", lower, re.I):
            return _normalize_city_name(city_key)
    return ""


def _city_canton_from_plz(postal_code: str) -> Tuple[str, str]:
    if not postal_code or postal_code == "unknown" or not re.fullmatch(r"\d{4}", postal_code):
        return "", ""
    try:
        result = _get_pgeocode().query_postal_code(postal_code)
        place = str(getattr(result, "place_name", "") or "")
        state = str(getattr(result, "state_code", "") or "")
        if place in ("", "nan"):
            return "", state if state in SWISS_CANTONS else ""
        city = place.split(",")[0].strip()
        if _looks_like_street(city):
            return "", state if state in SWISS_CANTONS else ""
        return _normalize_city_name(city), state if state in SWISS_CANTONS else ""
    except Exception:
        return "", ""


def _parse_postal_address(addr: Dict) -> Dict[str, str]:
    """Parse schema.org PostalAddress into city/canton/postal_code."""
    result = {"city": "", "canton": "", "postal_code": "", "location_raw": ""}
    if not isinstance(addr, dict):
        return result

    locality = (addr.get("addressLocality") or "").strip()
    region = (addr.get("addressRegion") or "").strip()
    plz = str(addr.get("postalCode") or "").strip()
    if plz:
        result["postal_code"] = plz
    if locality:
        canton_suffix = re.match(
            r"^(.+?)\s+(" + "|".join(SWISS_CANTONS) + r")$", locality
        )
        if canton_suffix:
            result["city"] = _normalize_city_name(canton_suffix.group(1).strip())
            result["canton"] = canton_suffix.group(2)
        else:
            first = locality.split("/")[0].strip()
            if first and not _looks_like_street(first):
                result["city"] = _normalize_city_name(first)
            elif not _looks_like_street(locality):
                result["city"] = _normalize_city_name(locality)
    if region in SWISS_CANTONS:
        result["canton"] = region
    if plz and result["city"]:
        result["location_raw"] = f"{plz} {result['city']}"
    elif locality:
        result["location_raw"] = locality.split("/")[0].strip()
    return result


def _extract_jsonld_address(soup: BeautifulSoup, schema_type: str = "JobPosting") -> Dict[str, str]:
    """Read city/canton/PLZ from JSON-LD JobPosting or Organization blocks."""
    empty = {"city": "", "canton": "", "postal_code": "", "location_raw": ""}
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or "")
        except (json.JSONDecodeError, TypeError):
            continue
        for obj in (data if isinstance(data, list) else [data]):
            if not isinstance(obj, dict) or obj.get("@type") != schema_type:
                continue
            if schema_type == "JobPosting":
                jl = obj.get("jobLocation") or {}
                if isinstance(jl, list):
                    jl = jl[0] if jl else {}
                addr = jl.get("address", {}) if isinstance(jl, dict) else {}
            else:
                addr = obj.get("address", {})
            parsed = _parse_postal_address(addr)
            if parsed.get("city") or parsed.get("postal_code"):
                return parsed
    return empty


def _fetch_company_address(company_url: str) -> Dict[str, str]:
    if not company_url:
        return {}
    if company_url in _company_address_cache:
        return _company_address_cache[company_url]
    result: Dict[str, str] = {}
    try:
        response = http.get(company_url, timeout=REQUEST_TIMEOUT)
        if response.status_code == 200:
            result = _extract_jsonld_address(
                BeautifulSoup(response.text, "html.parser"), "Organization"
            )
    except requests.RequestException:
        pass
    _company_address_cache[company_url] = result
    return result


def geocode_company_location(company: str, postal_code: str = "") -> Dict[str, str]:
    """
    Last-resort city lookup via OpenStreetMap Nominatim (free, no Google API key).
    Rate-limited to 1 request/second per Nominatim policy.
    """
    if not ENABLE_LOCATION_GEOCODE or not company:
        return {}
    cache_key = f"{company.lower()}|{postal_code}"
    if cache_key in _geocode_cache:
        return _geocode_cache[cache_key]

    query = f"{company}, {postal_code}, Switzerland" if postal_code and postal_code != "unknown" else f"{company}, Switzerland"
    result: Dict[str, str] = {}
    try:
        time.sleep(1.1)
        response = http.get(
            "https://nominatim.openstreetmap.org/search",
            params={"q": query, "format": "json", "addressdetails": 1, "countrycodes": "ch", "limit": 1},
            headers={"User-Agent": "JobScout24Scraper/1.0 (job-matching; contact: local)"},
            timeout=REQUEST_TIMEOUT,
        )
        response.raise_for_status()
        hits = response.json()
        if hits:
            addr = hits[0].get("address") or {}
            city = (
                addr.get("city") or addr.get("town") or addr.get("village")
                or addr.get("municipality") or addr.get("county") or ""
            )
            plz = str(addr.get("postcode") or "").strip()
            canton = str(addr.get("state") or "").strip()
            if len(canton) > 3:
                canton = ""
            if city:
                result = {
                    "city": _normalize_city_name(city),
                    "postal_code": plz,
                    "canton": canton if canton in SWISS_CANTONS else "",
                    "location_raw": f"{plz} {city}".strip() if plz else city,
                }
    except (requests.RequestException, ValueError, KeyError):
        pass

    _geocode_cache[cache_key] = result
    return result


def merge_location_sources(text_location: str, structured: Dict[str, str]) -> Dict[str, str]:
    """Merge visible text location with structured JSON-LD / geocode data."""
    fields = parse_location_fields(text_location)
    existing_canton = fields.get("canton", "")
    for key in ("city", "canton", "postal_code"):
        val = (structured or {}).get(key, "")
        if not val:
            continue
        if key == "city":
            fields["city"] = _normalize_city_name(val)
        elif key == "canton":
            if not is_missing(existing_canton) and existing_canton.upper() in SWISS_CANTONS:
                continue
            canton_val = str(val).strip().upper()
            if canton_val in SWISS_CANTONS:
                fields["canton"] = canton_val
        else:
            fields[key] = val
    if structured.get("location_raw") and fields["location_raw"] in ("unknown", ""):
        fields["location_raw"] = structured["location_raw"]
    if is_missing(fields["canton"]) and not is_missing(fields["city"]):
        fields["canton"] = CITY_TO_CANTON.get(fields["city"].lower(), fields["canton"])
    if is_missing(fields["canton"]) and not is_missing(fields["postal_code"]):
        _, plz_canton = _city_canton_from_plz(fields["postal_code"])
        if plz_canton:
            fields["canton"] = plz_canton
    return fields


def resolve_location_fields(
    text_location: str,
    listing_location: str = "",
    soup: Optional[BeautifulSoup] = None,
    company_url: str = "",
    company: str = "",
) -> Dict[str, str]:
    """
    Resolve location using (in order):
    1. JSON-LD JobPosting address on the job page
    2. Visible text / listing location
    3. JSON-LD Organization address on the company page
    4. Optional OpenStreetMap geocode by company name
    """
    jsonld = _extract_jsonld_address(soup, "JobPosting") if soup else {}
    primary_text = text_location or listing_location or jsonld.get("location_raw", "")
    fields = merge_location_sources(primary_text, jsonld)

    if fields["city"] == "unknown" and listing_location and listing_location != text_location:
        fields = merge_location_sources(listing_location, jsonld)

    if fields["city"] == "unknown" and company_url:
        fields = merge_location_sources(primary_text, _fetch_company_address(company_url))

    if fields["city"] == "unknown" and company:
        fields = merge_location_sources(primary_text, geocode_company_location(company, fields.get("postal_code", "")))

    if fields["location_raw"] == "unknown" and text_location:
        fields["location_raw"] = _clean_location(text_location)
    elif fields["location_raw"] == "unknown" and listing_location:
        fields["location_raw"] = _clean_location(listing_location)

    return fields


def parse_location_fields(location_raw: str) -> Dict[str, str]:
    location_raw = _clean_location(location_raw or "")
    glued = re.match(r"^(\d{4})([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ\s\-']+)$", location_raw)
    if glued:
        location_raw = f"{glued.group(1)} {glued.group(2).strip()}"
    city = postal_code = canton = "unknown"
    remote_type = "unknown"

    if not location_raw:
        return {
            "location_raw": "unknown",
            "city": city,
            "canton": canton,
            "postal_code": postal_code,
            "remote_type": remote_type,
        }

    lower = location_raw.lower()
    if any(w in lower for w in REMOTE_TERMS):
        remote_type = "remote"
    elif any(w in lower for w in HYBRID_TERMS):
        remote_type = "hybrid"
    elif any(w in lower for w in ONSITE_TERMS):
        remote_type = "on-site"

    plz_match = re.search(r"\b(\d{4})\b", location_raw)
    if plz_match:
        postal_code = plz_match.group(1)
        canton = _canton_from_postal(postal_code)

    canton_match = re.search(r"\b(" + "|".join(SWISS_CANTONS) + r")\b", location_raw)
    if canton_match:
        canton = canton_match.group(1)

    city = ""
    if "," in location_raw:
        for part in reversed([p.strip() for p in location_raw.split(",")]):
            part = re.sub(r"^\d{4}\s*", "", part).strip()
            if part and not _looks_like_street(part):
                city = _normalize_city_name(part)
                break

    if not city:
        city = _find_known_city_in_text(location_raw)

    if not city and plz_match:
        after_plz = location_raw[plz_match.end():].strip(" ,-")
        after_plz = re.sub(r"^\d{4}\s*", "", after_plz).strip()
        if after_plz and not _looks_like_street(after_plz):
            city = _normalize_city_name(after_plz)

    if (not city or _looks_like_street(city)) and postal_code != "unknown":
        plz_city, plz_canton = _city_canton_from_plz(postal_code)
        if plz_city:
            city = plz_city
        if plz_canton and canton == "unknown":
            canton = plz_canton

    if city and _looks_like_street(city):
        city = "unknown"

    if city and city != "unknown":
        city_canton = CITY_TO_CANTON.get(city.lower())
        if city_canton and canton == "unknown":
            canton = city_canton
    elif city == "unknown" and canton == "unknown" and postal_code != "unknown":
        _, plz_canton = _city_canton_from_plz(postal_code)
        if plz_canton:
            canton = plz_canton

    return {
        "location_raw": location_raw,
        "city": city or "unknown",
        "canton": canton or "unknown",
        "postal_code": postal_code or "unknown",
        "remote_type": remote_type or "unknown",
    }


def parse_workload_fields(title: str = "", tags: str = "", description: str = "") -> Dict:
    wmin = wmax = None
    workload_raw = ""

    for source in (title or "", tags or "", description or ""):
        if not source:
            continue
        range_patterns = [
            r"(\d{1,3})\s*%\s*[-–—]\s*(\d{1,3})\s*%",
            r"(\d{1,3})\s*[-–—]\s*(\d{1,3})\s*%",
            r"(\d{1,3})\s*%\s*[-–—]\s*(\d{1,3})",
        ]
        for pattern in range_patterns:
            range_match = re.search(pattern, source)
            if range_match:
                wmin, wmax = int(range_match.group(1)), int(range_match.group(2))
                workload_raw = f"{wmin}-{wmax}%"
                break
        if wmin is not None:
            break
        single_match = re.search(r"(\d{1,3})\s*%", source)
        if single_match and wmin is None:
            val = int(single_match.group(1))
            wmin = wmax = val
            workload_raw = f"{val}%"

    if wmin is not None and wmax is not None and "-" not in workload_raw and wmin != wmax:
        workload_raw = f"{wmin}-{wmax}%"

    return {
        "workload_raw": workload_raw if wmin is not None else "",
        "workload_min": wmin if wmin is not None else "",
        "workload_max": wmax if wmax is not None else "",
    }


def normalize_employment_type(
    tags: str,
    title: str = "",
    description: str = "",
    jsonld_types: Optional[List[str]] = None,
    soup: Optional[BeautifulSoup] = None,
) -> str:
    if soup is not None:
        header_type = _employment_type_from_detail_header(soup)
        if header_type:
            return header_type
    blob = f"{tags} {title} {description}"
    rules = [
        ("apprenticeship", (r"\blehrstelle\b", r"\blehre\b", r"\bapprenticeship\b", r"\bapprenti")),
        ("internship", (r"\bpraktikum\b", r"\bpraktikant\b", r"\binternship\b", r"\bintern\b")),
        ("freelance", (r"\bfreelance\b", r"\bfreiberuflich\b", r"\bcontractor\b", r"\bfreelancer\b")),
        ("contract", (r"\bvertrag\b", r"\bcontract role\b", r"\bproject contract\b", r"\bauftragsbasis\b")),
        ("temporary", (r"\bbefristet\b", r"\bfixed-term\b", r"\bzeitlich befristet\b", r"\btemporary contract\b", r"\btemporär\b", r"\btemporary\b", r"\btemp\b", r"\binterim\b")),
        ("part-time", (r"\bteilzeit\b", r"\bpart-time\b", r"\bpart time\b")),
        ("full-time", (r"\bvollzeit\b", r"\bfull-time\b", r"\bfull time\b", r"\b100\s*%\s*stelle\b")),
        ("permanent", (
            r"\bunbefristet\b", r"\bfestanstellung\b", r"\bpermanent\b",
            r"\bpermanent position\b", r"\bunlimited contract\b", r"\bdauerstelle\b",
        )),
    ]
    lower = blob.lower()
    for value, patterns in rules:
        if any(re.search(p, lower, re.I) for p in patterns):
            return value
    if re.search(r"\b100\s*%\b", title or ""):
        return "full-time"
    jsonld_value = _employment_type_from_jsonld(jsonld_types or [])
    if jsonld_value:
        return jsonld_value
    return ""


def _extract_jsonld_categories(soup: BeautifulSoup) -> Dict[str, str]:
    """Read industry and occupational category from JSON-LD JobPosting."""
    result = {"industry": "", "occupational_category": ""}
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or "")
        except (json.JSONDecodeError, TypeError):
            continue
        for obj in (data if isinstance(data, list) else [data]):
            if not isinstance(obj, dict) or obj.get("@type") != "JobPosting":
                continue
            result["industry"] = str(obj.get("industry") or "").strip()
            result["occupational_category"] = str(obj.get("occupationalCategory") or "").strip()
            return result
    return result


def _format_search_category(keyword: str) -> str:
    if not keyword or not keyword.strip():
        return ""
    return keyword.strip().title()


def _is_generic_category(value: str) -> bool:
    generic = {"it", "unknown", "jobs", "job", "all", "other", "general"}
    return value.strip().lower() in generic


def _match_subcategory_from_text(title: str, description: str, tags: str) -> str:
    blob = f"{title} {description} {tags}"
    for label, patterns in SUBCATEGORY_RULES:
        if any(re.search(p, blob, re.I) for p in patterns):
            return label
    return "unknown"


def _subcategory_from_tags(tags: str) -> str:
    skip = {
        "top listing", "personal service provider", "large companies", "small companies",
        "sme", "specialist responsibility", "management position", "sponsored",
    }
    for part in re.split(r"[,|]", tags or ""):
        part = part.strip()
        if not part or part.lower() in skip or re.search(r"\d+\s*%", part):
            continue
        return part
    return "unknown"


def detect_category_fields(
    keyword: str,
    tags: str,
    title: str,
    description: str = "",
    soup: Optional[BeautifulSoup] = None,
    industry: str = "",
    occupational_category: str = "",
) -> Dict[str, str]:
    if soup is not None and not industry:
        jsonld = _extract_jsonld_categories(soup)
        industry = jsonld.get("industry", "")
        occupational_category = occupational_category or jsonld.get("occupational_category", "")

    source_category = industry or _format_search_category(keyword)
    if _is_generic_category(source_category):
        source_category = _format_search_category(keyword)

    source_sub_category = ""
    if occupational_category and not _is_generic_category(occupational_category):
        source_sub_category = occupational_category

    inferred_sub_category = _match_subcategory_from_text(title, description, tags)
    if inferred_sub_category == "unknown":
        inferred_sub_category = _subcategory_from_tags(tags)
        if inferred_sub_category == "unknown":
            inferred_sub_category = ""

    sub_category = source_sub_category or inferred_sub_category or ""
    main_category = source_category if not _is_generic_category(source_category) else _format_search_category(keyword)

    return {
        "source_category": source_category if not _is_generic_category(source_category) else "",
        "source_sub_category": source_sub_category,
        "inferred_sub_category": inferred_sub_category,
        "main_category": main_category or "",
        "sub_category": sub_category,
    }


def detect_categories(
    keyword: str,
    tags: str,
    title: str,
    description: str = "",
    soup: Optional[BeautifulSoup] = None,
    industry: str = "",
    occupational_category: str = "",
) -> Tuple[str, str]:
    fields = detect_category_fields(
        keyword, tags, title, description, soup=soup,
        industry=industry, occupational_category=occupational_category,
    )
    return fields["main_category"], fields["sub_category"]


def parse_categories(
    keyword: str,
    tags: str,
    title: str,
    description: str = "",
    soup: Optional[BeautifulSoup] = None,
) -> Tuple[str, str]:
    return detect_categories(keyword, tags, title, description, soup=soup)


def detect_language(text: str) -> str:
    if not text or len(text.strip()) < 20:
        return "unknown"
    sample = text.lower()
    scores = {
        "de": len(re.findall(r"\b(und|der|die|das|mit|für|sie|wir|aufgaben|profil)\b", sample)),
        "fr": len(re.findall(r"\b(avec|pour|vous|nous|tâches|profil|poste)\b", sample)),
        "it": len(re.findall(r"\b(con|per|voi|noi|compiti|profilo|lavoro)\b", sample)),
        "en": len(re.findall(r"\b(and|the|with|for|you|we|tasks|profile|requirements)\b", sample)),
    }
    best = max(scores, key=scores.get)
    return best if scores[best] >= 2 else "unknown"


def detect_recruiter(company: str, tags: str = "") -> Tuple[str, str]:
    blob = f"{company} {tags}".lower()
    if not company:
        return "unknown", "unknown"
    for name in KNOWN_RECRUITERS:
        if name in blob:
            return "yes", "recruiter"
    if any(k in blob for k in ("personalvermitt", "recruitment", "staffing", "personal service provider")):
        return "yes", "recruiter"
    return "no", "company"


def parse_description_sections(description: str) -> Dict[str, str]:
    empty = {"tasks_raw": "", "requirements_raw": "", "benefits_raw": ""}
    if not description or is_missing(description):
        return empty

    section_map = {
        "tasks_raw": (
            r"(?:^|\n)\s*(?:aufgaben|ihre aufgaben|deine aufgaben|tasks|responsibilities|your role|tätigkeiten)\s*\n",
            r"(?=\n\s*(?:profil|dein profil|ihr profil|requirements|anforderungen|qualifikation|benefits|wissenswertes|wir bieten|unser angebot|kontakt)\s*\n|$)",
        ),
        "requirements_raw": (
            r"(?:^|\n)\s*(?:profil|dein profil|ihr profil|requirements|anforderungen|qualifikation|qualifikationen|your profile|was sie mitbringen|was du mitbringst)\s*\n",
            r"(?=\n\s*(?:aufgaben|deine aufgaben|benefits|wissenswertes|wir bieten|unser angebot|kontakt|tasks)\s*\n|$)",
        ),
        "benefits_raw": (
            r"(?:^|\n)\s*(?:benefits|wissenswertes|wir bieten|was wir bieten|unser angebot|our offer|angebot)\s*\n",
            r"(?=\n\s*(?:aufgaben|profil|requirements|kontakt|tasks|anforderungen)\s*\n|$)",
        ),
    }
    result = {}
    for field, (start_pat, end_pat) in section_map.items():
        match = re.search(start_pat + r"(.+?)" + end_pat, description, re.I | re.S)
        if match:
            text = re.sub(r"\n{3,}", "\n\n", match.group(1).strip())
            result[field] = text if text else ""
        else:
            result[field] = ""
    return result


def detect_position_level(title: str) -> str:
    if not title:
        return "unknown"
    lower = title.lower()
    rules = [
        ("intern", ("intern", "praktikum")),
        ("junior", ("junior", "einsteiger")),
        ("senior", ("senior", "lead")),
        ("manager", ("manager", "head of", "leiter")),
        ("director", ("director", "chef")),
    ]
    for level, keywords in rules:
        if any(k in lower for k in keywords):
            return level
    return "unknown"


def extract_start_date(text: str) -> str:
    if not text:
        return ""
    match = re.search(
        r"(?:start date|eintrittsdatum|startdatum|ab sofort|per)\s*[:\s]*(\d{2}[./]\d{2}[./]\d{4}|\d{4}-\d{2}-\d{2}|sofort)",
        text,
        re.I,
    )
    if match:
        val = match.group(1)
        if val.lower() == "sofort":
            return "immediate"
        return _normalize_date(val)
    return ""


def compute_content_hash(fields: Dict) -> str:
    payload = "|".join(
        str(fields.get(k, "") or "")
        for k in ("job_title", "company", "location_raw", "workload_min", "workload_max", "full_description_raw")
    )
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()[:16]


def compute_quality_fields(job: Dict) -> Dict:
    if is_inactive_listing(job):
        reason = job.get("expired_reason") or job.get("page_status") or "expired"
        return {
            "needs_review": "no",
            "missing_fields": f"listing expired ({reason})" if job.get("page_status") == "expired" else f"listing {job.get('page_status', 'inactive')} ({reason})",
            "extraction_confidence": 100,
        }

    missing_reasons = []
    for field, reason in REVIEW_REASONS:
        if is_missing(job.get(field)):
            missing_reasons.append(reason)

    total = len(REVIEW_REASONS)
    filled = total - len(missing_reasons)
    confidence = int(round(100 * filled / total)) if total else 0
    return {
        "needs_review": "yes" if missing_reasons else "no",
        "missing_fields": "; ".join(missing_reasons) if missing_reasons else "",
        "extraction_confidence": confidence,
    }


def refine_remote_type(remote_type: str, title: str, description: str) -> str:
    if remote_type not in ("", "unknown"):
        return remote_type
    blob = f"{title} {description}".lower()
    if any(w in blob for w in REMOTE_TERMS):
        return "remote"
    if any(w in blob for w in HYBRID_TERMS):
        return "hybrid"
    if any(w in blob for w in ONSITE_TERMS):
        return "on-site"
    return "unknown"


# ==================== SCRAPER ====================
def _fetch_html(url: str) -> str:
    response = http.get(url, timeout=REQUEST_TIMEOUT)
    if response.status_code in (403, 429):
        print(f"\nAccess blocked (HTTP {response.status_code}). Stopping — check manually.")
        sys.exit(1)
    response.raise_for_status()
    lower = response.text.lower()
    block_markers = (
        "g-recaptcha",
        "hcaptcha.com",
        "cf-browser-verification",
        "challenge-platform",
        "please verify you are a human",
        "are you a robot",
    )
    if any(marker in lower for marker in block_markers):
        print("\nCAPTCHA or login wall detected on a public page. Stopping — manual check required.")
        sys.exit(1)
    return response.text


def _parse_workload(text: str) -> tuple:
    match = re.search(r"(\d{1,3})\s*-\s*(\d{1,3})%", text)
    if match:
        return int(match.group(1)), int(match.group(2))
    match = re.search(r"(\d{1,3})%", text)
    if match:
        val = int(match.group(1))
        return val, val
    return None, None


def _parse_employment(tags: str) -> str:
    return normalize_employment_type(tags)


def _clean_location(location: str) -> str:
    location = re.sub(r"^(\d{4})(?=[A-Za-zÀ-ÿ])", r"\1 ", location.strip())
    return re.sub(r"\s+", " ", location).strip()


def _parse_list_page(html: str) -> List[Dict]:
    soup = BeautifulSoup(html, "html.parser")
    jobs = []
    for item in soup.select(".job-list-item"):
        link = item.select_one("a.job-link-detail, a[href*='/en/job/']")
        if not link:
            continue
        href = link.get("href", "")
        if not re.search(r"/en/job/[a-f0-9-]+/", href):
            continue
        url = href if href.startswith("http") else f"{BASE_URL}{href}"
        url = canonicalize_url(url)
        attrs = item.select_one(".job-attributes")
        company, location = "", ""
        if attrs:
            parts = [p.strip() for p in attrs.get_text(",", strip=True).split(",") if p.strip()]
            if parts:
                company = parts[0]
            if len(parts) > 1:
                location = parts[-1]
        tags_el = item.select_one(".job-tags")
        tags = tags_el.get_text(" ", strip=True) if tags_el else ""
        jobs.append({
            "url": url,
            "title": link.get_text(strip=True),
            "company": company,
            "location": location,
            "tags": tags,
        })
    return jobs


def _parse_detail_page(html: str, listing: Dict) -> Dict:
    soup = BeautifulSoup(html, "html.parser")
    job_id_el = soup.find(attrs={"data-job-id": True})
    numeric_job_id = job_id_el.get("data-job-id") if job_id_el else ""

    title_el = soup.select_one(".job-detail-content h1, .job-detail h1, h1")
    title = title_el.get_text(strip=True) if title_el else listing.get("title", "")

    company_el = soup.select_one(
        ".job-detail-content a[href*='/en/company/'], .job-detail a[href*='/en/company/']"
    ) or soup.select_one("a[href*='/en/company/']")
    company = company_el.get_text(strip=True) if company_el else listing.get("company", "")
    company_url = ""
    if company_el:
        href = company_el.get("href", "")
        company_url = href if href.startswith("http") else f"{BASE_URL}{href}"

    location = listing.get("location", "")
    for h4 in soup.find_all("h4"):
        if h4.get_text(strip=True).lower() in ("place of work", "arbeitsort"):
            nxt = h4.find_next(string=True)
            if nxt and nxt.strip().lower() not in ("place of work", "arbeitsort"):
                location = nxt.strip()
            else:
                p = h4.find_next("p")
                if p:
                    location = p.get_text(strip=True)
            break
    location = _clean_location(location)
    listing_location = _clean_location(listing.get("location", ""))

    desc_el = soup.select_one(".job-description")
    raw_description_html = str(desc_el) if desc_el else ""
    description = _clean_job_description_html(raw_description_html)

    dates = _extract_job_dates(soup)
    start_date = extract_start_date(description)

    contact_person, contact_phone, contact_email = "", "", ""
    block = soup.select_one(".contact-person-data")
    if block:
        name_el = block.select_one(".fullname")
        tel_el = block.select_one(".tel")
        email_el = block.select_one(".email")
        if name_el:
            contact_person = _clean_person_name(name_el.get_text(strip=True))
        if tel_el:
            contact_phone = _extract_phone(tel_el.get_text(strip=True)) or tel_el.get_text(strip=True)
        if email_el:
            contact_email = email_el.get_text(strip=True)

    tags = listing.get("tags", "")
    workload = extract_workload_from_page(
        soup=soup, title=title, tags=tags, description=description,
    )
    jsonld_employment = _extract_jsonld_employment_types(soup)
    parsed_desc = _extract_contact_from_description(raw_description_html or description)
    if not contact_person:
        contact_person = parsed_desc["contact_person"]
    if not contact_phone:
        contact_phone = parsed_desc["contact_phone"]
    if not contact_email:
        contact_email = parsed_desc["contact_email"]

    parts = contact_person.split(None, 1) if contact_person else ["", ""]
    url = canonicalize_url(listing.get("url", ""))
    source_job_uuid = extract_uuid_from_url(url)
    if not source_job_uuid and numeric_job_id:
        source_job_uuid = str(numeric_job_id)

    location_fields = resolve_location_fields(
        text_location=location,
        listing_location=listing_location,
        soup=soup,
        company_url=company_url,
        company=company,
    )
    location_fields["remote_type"] = refine_remote_type(
        location_fields["remote_type"], title, description
    )
    desc_sections = parse_description_sections(description)
    category_fields = detect_category_fields(KEYWORD, tags, title, description, soup=soup)
    if is_missing(category_fields.get("source_sub_category")) and listing.get("source_sub_category"):
        category_fields["source_sub_category"] = listing["source_sub_category"]
    if is_missing(category_fields.get("source_category")) and listing.get("source_category"):
        category_fields["source_category"] = listing["source_category"]
    is_recruiter, company_type = detect_recruiter(company, tags)
    language = detect_language(description or title)
    employment_type = normalize_employment_type(
        tags, title, description, jsonld_types=jsonld_employment, soup=soup,
    )

    item = {
        "id": numeric_job_id,
        "source": SOURCE,
        "source_job_uuid": source_job_uuid or "",
        "internal_job_id": build_internal_job_id(SOURCE, source_job_uuid) or "",
        "source_url": url,
        "canonical_job_url": url,
        "title": title,
        "company": company,
        "company_url": company_url,
        "location": location,
        "tags": tags,
        **location_fields,
        **workload,
        "employment_type": employment_type,
        **category_fields,
        "jsonld_industry": category_fields.get("source_category", ""),
        "jsonld_occupational_category": category_fields.get("source_sub_category", ""),
        "position_level": detect_position_level(title),
        "language": language,
        "is_recruiter": is_recruiter,
        "company_type": company_type,
        "description_full": description,
        "full_description_raw": description,
        **desc_sections,
        "posted_at": dates["posted_at"] or "",
        "expires_at": dates["expires_at"] or "",
        "start_date": start_date,
        "contact_email": contact_email,
        "contact_phone": contact_phone,
        "contact_firstname": parts[0],
        "contact_lastname": parts[1] if len(parts) > 1 else "",
        "search_query": KEYWORD,
        "search_subcategory": listing.get("search_subcategory", ""),
    }
    if url:
        _page_contact_cache[url] = {
            "contact_person": contact_person,
            "contact_email": contact_email,
            "contact_phone": contact_phone,
        }
    return item


def _collect_listings(search_slug: str, subcategory_label: str = "") -> List[Dict]:
    base = f"{BASE_URL}/en/jobs/{search_slug}/"
    seen_jobs: List[Dict] = []
    seen_keys: set = set()
    page = 1
    while True:
        url = base if page == 1 else f"{base}?p={page}"
        print(f"  Search page {page}...")
        try:
            html = _fetch_html(url)
        except requests.HTTPError as exc:
            if exc.response is not None and exc.response.status_code == 404:
                print(f"    End of results (page {page} not found).")
                break
            raise
        jobs = _parse_list_page(html)
        new = 0
        for job in jobs:
            job["search_subcategory"] = subcategory_label
            job["source_category"] = _format_search_category(KEYWORD)
            if subcategory_label:
                job["source_sub_category"] = subcategory_label
            keys = item_dedupe_keys(job)
            if any(k in seen_keys for k in keys):
                continue
            for k in keys:
                seen_keys.add(k)
            seen_jobs.append(job)
            new += 1
        print(f"    {len(jobs)} on page, {new} new, {len(seen_jobs)} total")
        if not jobs or new == 0:
            break
        if MAX_JOBS and len(seen_jobs) >= MAX_JOBS:
            break
        page += 1
        time.sleep(REQUEST_DELAY)
    return seen_jobs[:MAX_JOBS] if MAX_JOBS else seen_jobs


def _load_items_cache() -> List[Dict]:
    if os.path.exists(ITEMS_CACHE_FILE):
        with open(ITEMS_CACHE_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return []


def _save_items_cache(items: List[Dict]):
    with open(ITEMS_CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(items, f, ensure_ascii=False)


def _check_listing_page_status(item: Dict) -> Dict:
    """Re-fetch job page to detect expired listings and refresh missing active fields."""
    url = item.get("source_url") or item.get("url") or item.get("canonical_job_url")
    if not url:
        return item
    html, status_code, page_info = _fetch_job_page(url)
    item.update(page_info)
    item["page_checked_at"] = datetime.now().isoformat()

    if page_info["page_status"] in INACTIVE_PAGE_STATUSES:
        item["workload_raw"] = ""
        item["workload_min"] = ""
        item["workload_max"] = ""
        item["employment_type"] = ""
        return item

    if page_info["page_status"] != "active" or not html:
        return item

    soup = BeautifulSoup(html, "html.parser")
    title = item.get("title") or item.get("job_title") or ""
    desc = item.get("description_full") or item.get("full_description_raw") or ""
    if is_missing(item.get("workload_min")):
        item.update(extract_workload_from_page(
            soup=soup, title=title, tags=item.get("tags", ""), description=desc,
        ))
    if is_missing(item.get("employment_type")):
        item["employment_type"] = normalize_employment_type(
            item.get("tags", ""),
            title,
            desc,
            jsonld_types=_extract_jsonld_employment_types(soup),
            soup=soup,
        )
    if is_missing(item.get("source_sub_category")) or is_missing(item.get("sub_category")):
        category_fields = detect_category_fields(
            KEYWORD,
            item.get("tags", ""),
            title,
            desc,
            soup=soup,
            industry=item.get("jsonld_industry", ""),
            occupational_category=item.get("jsonld_occupational_category", ""),
        )
        for key, value in category_fields.items():
            if not is_missing(value) and is_missing(item.get(key)):
                item[key] = value
    time.sleep(0.12)
    return item


def _run_listing_status_checks(items: List[Dict], label: str = "Checking listing availability") -> None:
    to_check = [i for i in items if _needs_listing_status_refresh(i)]
    if not to_check:
        return
    print(f"{label} for {len(to_check)} jobs...")
    for start in range(0, len(to_check), SAVE_EVERY):
        chunk = to_check[start:start + SAVE_EVERY]
        with ThreadPoolExecutor(max_workers=DATE_FETCH_WORKERS) as executor:
            list(executor.map(_check_listing_page_status, chunk))
        print(f"  Checked {min(start + SAVE_EVERY, len(to_check))}/{len(to_check)}")
        _save_items_cache(items)
        time.sleep(REQUEST_DELAY)


def _enrich_item_from_page(item: Dict) -> Dict:
    """Re-fetch job page for location, workload, and category JSON-LD when missing."""
    needs_location = is_missing(item.get("city"))
    needs_workload = is_missing(item.get("workload_min"))
    needs_category = (
        is_missing(item.get("sub_category"))
        or not item.get("jsonld_industry")
    )
    if not needs_location and not needs_category and not needs_workload:
        return item
    url = item.get("source_url") or item.get("url") or item.get("canonical_job_url")
    if not url:
        return item
    html, status_code, page_info = _fetch_job_page(url)
    item.update(page_info)
    item["page_checked_at"] = datetime.now().isoformat()
    if page_info["page_status"] in INACTIVE_PAGE_STATUSES:
        item["workload_raw"] = ""
        item["workload_min"] = ""
        item["workload_max"] = ""
        item["employment_type"] = ""
        return item
    if page_info["page_status"] != "active" or not html:
        return item
    soup = BeautifulSoup(html, "html.parser")
    company_url = item.get("company_url", "")
    if not company_url:
        co = soup.select_one("a[href*='/en/company/']")
        if co:
            href = co.get("href", "")
            company_url = href if href.startswith("http") else f"{BASE_URL}{href}"
    if needs_location:
        loc = resolve_location_fields(
            text_location=item.get("location_raw") or item.get("location") or "",
            listing_location=item.get("location") or "",
            soup=soup,
            company_url=company_url,
            company=item.get("company", ""),
        )
        item.update(loc)
    title = item.get("title", "")
    desc = item.get("description_full") or item.get("full_description_raw") or ""
    if needs_workload:
        item.update(extract_workload_from_page(
            soup=soup,
            title=title,
            tags=item.get("tags", ""),
            description=desc,
        ))
    cats = _extract_jsonld_categories(soup)
    if cats.get("industry"):
        item["jsonld_industry"] = cats["industry"]
    if cats.get("occupational_category"):
        item["jsonld_occupational_category"] = cats["occupational_category"]
    category_fields = detect_category_fields(
        KEYWORD,
        item.get("tags", ""),
        title,
        desc,
        industry=cats.get("industry", ""),
        occupational_category=cats.get("occupational_category", ""),
    )
    item.update(category_fields)
    if is_missing(item.get("employment_type")):
        item["employment_type"] = normalize_employment_type(
            item.get("tags", ""),
            title,
            desc,
            jsonld_types=_extract_jsonld_employment_types(soup),
            soup=soup,
        )
    if company_url:
        item["company_url"] = company_url
    time.sleep(0.15)
    return item


def _enrich_item_dates(item: Dict) -> Dict:
    url = item.get("source_url") or item.get("url")
    if not url:
        return item
    for attempt in range(4):
        try:
            response = http.get(url, timeout=REQUEST_TIMEOUT)
            if response.status_code == 410:
                item.update(_page_status_fields("expired", True, "HTTP 410"))
                item["page_checked_at"] = datetime.now().isoformat()
                item["workload_raw"] = ""
                item["workload_min"] = ""
                item["workload_max"] = ""
                item["employment_type"] = ""
                return item
            if response.status_code == 404:
                item.update(_page_status_fields("not_found", True, "HTTP 404"))
                item["page_checked_at"] = datetime.now().isoformat()
                return item
            if response.status_code == 403:
                time.sleep(2 ** attempt + 1)
                continue
            response.raise_for_status()
            dates = _extract_job_dates(BeautifulSoup(response.text, "html.parser"))
            if dates["posted_at"]:
                item["posted_at"] = dates["posted_at"]
            if dates["expires_at"]:
                item["expires_at"] = dates["expires_at"]
            time.sleep(0.15)
            return item
        except requests.RequestException:
            time.sleep(2 ** attempt + 1)
    return item


def reprocess_cached_items(items: List[Dict], fetch_dates: bool = True) -> List[Dict]:
    """Normalize cached items to the structured schema and optionally re-fetch dates."""
    for item in items:
        raw = item.get("description_full") or item.get("full_description_raw") or ""
        if raw.lstrip().startswith("<"):
            item["description_full"] = _clean_job_description_html(raw)
        if not item.get("full_description_raw") or item.get("full_description_raw") == "unknown":
            item["full_description_raw"] = item.get("description_full") or "unknown"

        url = canonicalize_url(item.get("canonical_job_url") or item.get("source_url") or item.get("url") or "")
        uuid = item.get("source_job_uuid") or extract_uuid_from_url(url)
        if not uuid:
            uuid = str(item.get("id") or "unknown")
        item["source"] = SOURCE
        item["source_job_uuid"] = uuid
        item["internal_job_id"] = build_internal_job_id(SOURCE, uuid) if uuid != "unknown" else "unknown"
        item["canonical_job_url"] = url
        item["source_url"] = url

        desc = item.get("description_full") or item.get("full_description_raw") or ""
        wl = extract_workload_from_page(
            title=item.get("title", ""),
            tags=item.get("tags", ""),
            description=desc,
        )
        item["workload_raw"] = wl["workload_raw"]
        item["workload_min"] = wl["workload_min"]
        item["workload_max"] = wl["workload_max"]

        category_fields = detect_category_fields(
            KEYWORD,
            item.get("tags", ""),
            item.get("title", ""),
            desc,
            industry=item.get("jsonld_industry", ""),
            occupational_category=item.get("jsonld_occupational_category", ""),
        )
        for key, value in category_fields.items():
            if not is_missing(value):
                item[key] = value

        loc = resolve_location_fields(
            text_location=item.get("location_raw") or item.get("location") or "",
            listing_location=item.get("location") or "",
            company_url=item.get("company_url", ""),
            company=item.get("company", ""),
        )
        item.update(loc)

        sections = parse_description_sections(desc)
        for k, v in sections.items():
            if not item.get(k) or item.get(k) in ("", "unknown"):
                item[k] = v

        if not item.get("employment_type") or item.get("employment_type") == "":
            item["employment_type"] = normalize_employment_type(
                item.get("tags", ""), item.get("title", ""), desc
            )
        if not item.get("language") or item.get("language") == "unknown":
            item["language"] = detect_language(desc or item.get("title", ""))
        if is_missing(item.get("main_category")):
            item.update(category_fields)
        if is_missing(item.get("is_recruiter")):
            item["is_recruiter"], item["company_type"] = detect_recruiter(
                item.get("company", ""), item.get("tags", "")
            )
        if not item.get("position_level"):
            item["position_level"] = detect_position_level(item.get("title", ""))
        if not item.get("start_date"):
            item["start_date"] = extract_start_date(desc)
        item["remote_type"] = refine_remote_type(
            item.get("remote_type", "unknown"), item.get("title", ""), desc
        )

    items = dedupe_items(items)

    _run_listing_status_checks(items)

    need_enrichment = [
        i for i in items
        if not is_inactive_listing(i)
        and (
            is_missing(i.get("city"))
            or is_missing(i.get("workload_min"))
            or is_missing(i.get("sub_category"))
            or not i.get("jsonld_industry")
        )
    ]
    if need_enrichment:
        print(f"Enriching {len(need_enrichment)} jobs from job pages (location + workload + categories)...")
        for start in range(0, len(need_enrichment), SAVE_EVERY):
            chunk = need_enrichment[start:start + SAVE_EVERY]
            with ThreadPoolExecutor(max_workers=DATE_FETCH_WORKERS) as executor:
                list(executor.map(_enrich_item_from_page, chunk))
            print(f"  Enriched {min(start + SAVE_EVERY, len(need_enrichment))}/{len(need_enrichment)}")
            _save_items_cache(items)
            time.sleep(REQUEST_DELAY)

    _run_listing_status_checks(
        items,
        label="Re-checking jobs still missing data (expired vs. extraction issue)",
    )

    if not fetch_dates:
        return dedupe_items(items)

    need_dates = [
        i for i in items
        if not i.get("posted_at") or i.get("posted_at") in ("", "unknown")
    ]
    if not need_dates:
        return dedupe_items(items)

    print(f"Fetching publication dates for {len(need_dates)} jobs...")
    for start in range(0, len(need_dates), SAVE_EVERY):
        chunk = need_dates[start:start + SAVE_EVERY]
        with ThreadPoolExecutor(max_workers=DATE_FETCH_WORKERS) as executor:
            list(executor.map(_enrich_item_dates, chunk))
        done = min(start + SAVE_EVERY, len(need_dates))
        got = sum(1 for i in items if i.get("posted_at"))
        print(f"  Dates {done}/{len(need_dates)} ({got} total with publication date)")
        _save_items_cache(items)
        time.sleep(REQUEST_DELAY * 2)
    return dedupe_items(items)


def _load_progress() -> set:
    if os.path.exists(PROGRESS_FILE):
        with open(PROGRESS_FILE, "r", encoding="utf-8") as f:
            return set(json.load(f))
    return set()


def _save_progress(done_urls: set):
    with open(PROGRESS_FILE, "w", encoding="utf-8") as f:
        json.dump(sorted(done_urls), f, indent=2)


def _fetch_one_detail(listing: Dict) -> Dict:
    html, status_code, page_info = _fetch_job_page(listing["url"])
    if page_info["page_status"] in INACTIVE_PAGE_STATUSES:
        return _parse_expired_listing(listing, page_info)
    if page_info["page_status"] == "error" and not html:
        return _parse_expired_listing(listing, page_info)
    item = _parse_detail_page(html, listing)
    item.update(page_info)
    item["page_checked_at"] = datetime.now().isoformat()
    return item


def run_scraper(on_batch: Optional[Callable[[List[Dict]], None]] = None) -> List[Dict]:
    """Scrape JobScout24 search results and job detail pages."""
    search_targets = _build_search_slugs(SEARCH_SLUG)
    print(f"Scraping {BASE_URL}/en/jobs/{SEARCH_SLUG}/ (+ {max(0, len(search_targets) - 1)} subcategories)")
    listings: List[Dict] = []
    for slug, sub_label in search_targets:
        label = f" ({sub_label})" if sub_label else ""
        print(f"  Collecting /en/jobs/{slug}/{label}")
        listings.extend(_collect_listings(slug, sub_label))
    listings = dedupe_listings(listings)
    print(f"Found {len(listings)} unique job listings. Fetching details...")

    all_items = dedupe_items(_load_items_cache())
    cached_keys = set()
    for item in all_items:
        cached_keys.update(item_dedupe_keys(item))
    pending = []
    for job in listings:
        keys = item_dedupe_keys(job)
        if not any(k in cached_keys for k in keys):
            pending.append(job)

    if cached_keys:
        print(f"Resuming — {len(all_items)} jobs already cached, {len(pending)} remaining.")

    for start in range(0, len(pending), SAVE_EVERY):
        chunk = pending[start:start + SAVE_EVERY]
        with ThreadPoolExecutor(max_workers=DETAIL_WORKERS) as executor:
            batch = list(executor.map(_fetch_one_detail, chunk))
        all_items.extend(batch)
        all_items = dedupe_items(all_items)
        _save_items_cache(all_items)
        _save_progress({item.get("source_url") or item.get("url") for item in all_items})
        print(f"  Details {len(all_items)}/{len(listings)} — saving...")
        if on_batch:
            on_batch(all_items)
        time.sleep(REQUEST_DELAY)

    print(f"Scraped {len(all_items)} job postings.")
    return all_items


# ==================== TRANSFORM ====================
_page_contact_cache: Dict[str, Dict[str, str]] = {}

INVALID_PERSON_NAMES = {
    "ihre fragen", "zur stelle", "online bewerben", "bewerbungsunterlagen",
    "das team", "unser team", "human resources", "die geschäftsleitung",
    "consult pepper", "work selection", "yellowshark",
}


def _html_to_text(html: str) -> str:
    if not html:
        return ""
    text = re.sub(r"<style\b[^>]*>.*?</style>", " ", html, flags=re.I | re.S)
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.I)
    text = re.sub(r"<[^>]+>", " ", text)
    return unescape(re.sub(r"[ \t]+", " ", text)).strip()


def _clean_job_description_html(html: str) -> str:
    """Convert job description HTML to readable plain text (no CSS/style blocks)."""
    if not html:
        return ""
    if not html.lstrip().startswith("<"):
        return html.strip()
    block = BeautifulSoup(html, "html.parser")
    for tag in block.find_all("style"):
        tag.decompose()
    text = block.get_text("\n", strip=True)
    text = unescape(re.sub(r"\n{3,}", "\n\n", text))
    return text.strip()


def _normalize_date(value: str) -> str:
    if not value:
        return ""
    value = value.strip()
    iso = re.match(r"(\d{4}-\d{2}-\d{2})", value)
    if iso:
        return iso.group(1)
    dmy = re.match(r"(\d{2})[./](\d{2})[./](\d{4})", value)
    if dmy:
        return f"{dmy.group(3)}-{dmy.group(2)}-{dmy.group(1)}"
    return value


def _extract_job_dates(soup: BeautifulSoup) -> Dict[str, str]:
    posted_at = ""
    expires_at = ""
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or "")
        except (json.JSONDecodeError, TypeError):
            continue
        objs = data if isinstance(data, list) else [data]
        for obj in objs:
            if not isinstance(obj, dict) or obj.get("@type") != "JobPosting":
                continue
            posted_at = obj.get("datePosted") or posted_at
            expires_at = obj.get("validThrough") or expires_at
    if not posted_at:
        pub_el = soup.find(attrs={"data-pub-date": True})
        if pub_el:
            posted_at = pub_el.get("data-pub-date", "")
    if not expires_at:
        match = re.search(
            r"(?:Application deadline|Bewerbungsfrist|Apply until|Bewerbung bis)[:\s]*"
            r"(\d{2}[./]\d{2}[./]\d{4})",
            soup.get_text(" ", strip=True),
            re.I,
        )
        if match:
            expires_at = match.group(1)
    return {
        "posted_at": _normalize_date(posted_at),
        "expires_at": _normalize_date(expires_at),
    }


def _clean_person_name(name: str) -> str:
    name = unescape(name or "").strip(" .,:;-")
    name = re.split(r",|\||\(", name)[0].strip()
    name = re.sub(
        r"\s+(Head of|Leiter|Manager|Director|HR|Pensum|Tel\.?).*$",
        "",
        name,
        flags=re.I,
    ).strip()
    if len(name) < 3 or len(name) > 60:
        return ""
    if name.lower() in INVALID_PERSON_NAMES:
        return ""
    if len(name.split()) > 4:
        return ""
    return name


def _first_match(patterns: List[str], text: str, cleaner=_clean_person_name) -> str:
    for pattern in patterns:
        match = re.search(pattern, text, re.I)
        if match:
            name = cleaner(match.group(1))
            if name:
                return name
    return ""


def _extract_phone(text: str) -> str:
    if not text:
        return ""
    patterns = [
        r"\+41[\s\-]?(?:\d[\s\-]?){8,11}\d",
        r"0\d{2}[\s\-]\d{3}[\s\-]\d{2}[\s\-]\d{2}",
        r"0\d{2}[\s\-]?(?:\d[\s\-]?){7,10}\d",
        r"\(\+41\)[\s\-]?(?:\d[\s\-]?){8,11}\d",
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            return re.sub(r"\s+", " ", match.group(0).strip())
    return ""


def _extract_contact_from_description(description: str) -> Dict[str, str]:
    """Parse contact details embedded in job description HTML/text."""
    result = {"contact_person": "", "contact_email": "", "contact_phone": ""}
    if not description:
        return result

    text = _html_to_text(description)
    html = description

    email_match = re.search(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", text)
    if email_match:
        result["contact_email"] = email_match.group(0)

    result["contact_phone"] = _extract_phone(text)

    person_patterns = [
        r"z\.\s*H\.\s+([A-ZÄÖÜ][a-zäöüß\-]+(?:\s+[A-ZÄÖÜ][a-zäöüß\-]+)+)",
        r"freut\s+sich\s+([A-ZÄÖÜ][a-zäöüß\-]+(?:\s+[A-ZÄÖÜ][a-zäöüß\-]+)+)\s+auf",
        r"freue\s+ich\s+mich\s+auf[^.]{0,60}?z\.\s*H\.\s+([^,\.<]+)",
        r"(?:Ansprechpartner(?:in)?|Contact person)[:\s]+([A-ZÄÖÜ][a-zäöüß\-]+(?:\s+[A-ZÄÖÜ][a-zäöüß\-]+)+)",
        r"(?:beantwortet(?:\s+Ihnen)?\s+gerne)\s+([A-ZÄÖÜ][a-zäöüß\-]+(?:\s+[A-ZÄÖÜ][a-zäöüß\-]+)+)",
        r"(?:Kontakt|Contact)[:\s]+([A-ZÄÖÜ][a-zäöüß\-]+(?:\s+[A-ZÄÖÜ][a-zäöüß\-]+)+)",
    ]
    result["contact_person"] = _first_match(person_patterns, text)

    if not result["contact_person"]:
        html_person_patterns = [
            r"<p><b>Kontakt</b><br>([^<]+)</p>",
            r'class="h2-heading">Kontakt</div>\s*([^<]{3,80})',
            r"<br>([A-ZÄÖÜ][a-zäöüß\-]+(?:\s+[A-ZÄÖÜ][a-zäöüß\-]+)+)<br>(?:Head of|Leiter|Managing|Director|HR)",
            r"</strong><br>([A-ZÄÖÜ][a-zäöüß\-]+(?:\s+[A-ZÄÖÜ][a-zäöüß\-]+)+)<br>(?:Head of|Leiter|Managing|Director|HR)",
        ]
        result["contact_person"] = _first_match(html_person_patterns, html)

    kontakt_match = re.search(r"\bKontakt\b", text, re.I)
    if kontakt_match and not result["contact_person"]:
        snippet = text[kontakt_match.start():kontakt_match.start() + 500]
        snippet = re.split(
            r"\b(?:Arbeitsort|Pensum|Position|Branche|Vakanz|Mehr erfahren|Wir freuen)\b",
            snippet,
            maxsplit=1,
            flags=re.I,
        )[0]
        result["contact_person"] = _first_match(
            [
                r"(?:beantwortet(?:\s+Ihnen)?\s+gerne|Ansprechpartner(?:in)?(?:\s+ist)?)\s+"
                r"([A-ZÄÖÜ][a-zäöüß\-]+(?:\s+[A-ZÄÖÜ][a-zäöüß\-]+)+)",
                r"Kontakt[:\s]+([A-ZÄÖÜ][a-zäöüß\-]+(?:\s+[A-ZÄÖÜ][a-zäöüß\-]+){0,2})",
            ],
            snippet,
        )

    return result


def _resolve_contact(item: Dict) -> Dict[str, str]:
    description = item.get("description_full") or item.get("description") or ""
    job_url = item.get("source_url") or item.get("url") or ""
    page = _page_contact_cache.get(job_url, {})
    parsed = _extract_contact_from_description(description)

    contact_person = (
        _format_contact_person(item)
        or item.get("contactPerson", "")
        or parsed["contact_person"]
        or page.get("contact_person", "")
    )
    contact_email = (
        item.get("contact_email")
        or item.get("contactEmail")
        or item.get("apply_email")
        or parsed["contact_email"]
        or page.get("contact_email", "")
    )
    contact_phone = (
        item.get("contact_phone")
        or item.get("contactPhone")
        or parsed["contact_phone"]
        or page.get("contact_phone", "")
    )
    return {
        "contact_person": contact_person,
        "contact_email": contact_email,
        "contact_phone": contact_phone,
    }


def _format_contact_person(item: Dict) -> str:
    parts = [
        item.get("contact_salutation", ""),
        item.get("contact_firstname", ""),
        item.get("contact_lastname", ""),
    ]
    return " ".join(part for part in parts if part).strip()


def transform_item(item: Dict) -> Dict:
    description = item.get("full_description_raw") or item.get("description_full") or item.get("description") or ""
    if description.lstrip().startswith("<"):
        description = _clean_job_description_html(description)
    description = description.strip()

    url = canonicalize_url(
        item.get("canonical_job_url") or item.get("source_url") or item.get("url") or ""
    )
    uuid = item.get("source_job_uuid") or extract_uuid_from_url(url)
    internal_job_id = item.get("internal_job_id") or build_internal_job_id(SOURCE, uuid) or ""

    location_fields = parse_location_fields(item.get("location_raw") or item.get("location") or "")
    for key in ("city", "canton", "postal_code", "remote_type", "location_raw"):
        cached = item.get(key)
        if not is_missing(cached):
            location_fields[key] = cached
    if is_missing(location_fields["city"]) and item.get("location"):
        fallback = parse_location_fields(item["location"])
        for key in ("city", "canton", "postal_code"):
            if is_missing(location_fields.get(key)) and not is_missing(fallback.get(key)):
                location_fields[key] = fallback[key]

    city_normalized = normalize_city_display(location_fields.get("city", ""))
    if city_normalized:
        location_fields["city"] = city_normalized
    saved_canton = item.get("canton", "")
    if not is_missing(saved_canton) and str(saved_canton).upper() in SWISS_CANTONS:
        location_fields["canton"] = str(saved_canton).upper()
    else:
        location_fields["canton"] = validate_canton(
            location_fields.get("city", ""),
            location_fields.get("postal_code", ""),
            location_fields.get("canton", ""),
        )

    title = item.get("title") or item.get("job_title") or ""
    tags = item.get("tags") or ""
    desc_for_parse = description
    inactive = is_inactive_listing(item)

    if inactive:
        workload = {"workload_raw": "", "workload_min": "", "workload_max": ""}
    else:
        workload = extract_workload_from_page(title=title, tags=tags, description=desc_for_parse)
        for key in ("workload_raw", "workload_min", "workload_max"):
            cached = item.get(key)
            if not is_missing(cached):
                workload[key] = cached

    contact = _resolve_contact(item)
    category_fields = detect_category_fields(
        KEYWORD,
        tags,
        title,
        desc_for_parse,
        industry=item.get("jsonld_industry") or item.get("source_category") or "",
        occupational_category=item.get("jsonld_occupational_category") or item.get("source_sub_category") or "",
    )
    for key in ("source_category", "source_sub_category", "inferred_sub_category", "main_category", "sub_category"):
        cached = item.get(key)
        if not is_missing(cached):
            category_fields[key] = cached

    desc_sections = parse_description_sections(desc_for_parse)
    for field in ("tasks_raw", "requirements_raw", "benefits_raw"):
        if not is_missing(item.get(field)):
            desc_sections[field] = item[field]

    is_recruiter, company_type = detect_recruiter(item.get("company", ""), tags)
    if not is_missing(item.get("is_recruiter")):
        is_recruiter = item["is_recruiter"]
    if not is_missing(item.get("company_type")):
        company_type = item["company_type"]

    if inactive:
        employment_type = item.get("employment_type") or ""
    else:
        employment_type = normalize_employment_type(tags, title, desc_for_parse)
        if not is_missing(item.get("employment_type")):
            employment_type = item["employment_type"]

    pub_date = item.get("posted_at") or item.get("postedDate") or ""
    deadline = item.get("expires_at") or item.get("deadline") or ""
    status = item.get("status") or "active"

    skills_text = " ".join(
        part for part in (title, desc_for_parse, desc_sections.get("requirements_raw", "")) if part
    )
    skills_extracted = extract_skills(skills_text)

    job = {
        "internal_job_id": internal_job_id,
        "source": SOURCE,
        "source_job_uuid": uuid,
        "job_url": url,
        "canonical_job_url": url,
        "job_title": title,
        "company": item.get("company") or item.get("company_name") or "",
        "is_recruiter": is_recruiter if not is_missing(is_recruiter) else "",
        "company_type": company_type if not is_missing(company_type) else "",
        **location_fields,
        "city_normalized": city_normalized,
        **workload,
        "employment_type": employment_type,
        **category_fields,
        "position_level": item.get("position_level") or detect_position_level(title),
        "language": item.get("language") or detect_language(description),
        "publication_date": pub_date,
        "application_deadline": deadline,
        "start_date": item.get("start_date") or extract_start_date(description),
        "full_description_raw": description,
        **desc_sections,
        "skills_extracted": skills_extracted,
        "contact_person": contact["contact_person"],
        "contact_email": contact["contact_email"],
        "scraped_date": datetime.now().isoformat(),
        "status": status,
        "page_status": item.get("page_status") or ("expired" if _coerce_is_expired(item.get("is_expired")) else "unknown"),
        "listing_status": item.get("listing_status") or item.get("page_status") or "unknown",
        "is_expired": _coerce_is_expired(item.get("is_expired")),
        "expired_reason": item.get("expired_reason") or "",
        "page_checked_at": item.get("page_checked_at") or "",
        "search_subcategory": item.get("search_subcategory") or "",
        "expiry_check": compute_expiry_check(pub_date, status),
    }
    job["remote_type"] = refine_remote_type(job.get("remote_type", ""), job["job_title"], description)
    job["content_hash"] = compute_content_hash(job)
    job.update(compute_quality_fields(job))
    return job


def _state_key(job: Dict) -> str:
    return job.get("internal_job_id") or job.get("canonical_job_url") or job.get("job_url") or ""


# ==================== STATE MANAGEMENT ====================
def load_previous_state() -> Dict:
    if os.path.exists(STATE_FILE):
        with open(STATE_FILE, "r", encoding="utf-8") as f:
            raw = json.load(f)
        migrated = {}
        for key, value in raw.items():
            state_key = value.get("internal_job_id") or (
                key if not str(key).startswith("http") else ""
            )
            if not state_key:
                url = value.get("canonical_job_url") or value.get("job_url") or key
                uuid = extract_uuid_from_url(str(url))
                state_key = build_internal_job_id(SOURCE, uuid) if uuid else str(key)
            migrated[state_key] = value
        return migrated
    return {}


def save_current_state(jobs: Dict):
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(jobs, f, indent=2, ensure_ascii=False)


def compute_status_and_dates(
    current_jobs: List[Dict],
    previous: Dict,
    include_removed: bool = True,
) -> List[Dict]:
    now = datetime.now().isoformat()
    result = []
    current_keys = set()
    current_jobs = dedupe_jobs(current_jobs, merge_metadata=True)

    for job in current_jobs:
        key = _state_key(job)
        if not key:
            continue
        current_keys.add(key)
        prev = previous.get(key)
        if prev is None:
            job["first_seen_date"] = now
            job["last_seen_date"] = now
            job["status"] = "active"
        else:
            job["first_seen_date"] = prev.get("first_seen_date", now)
            job["last_seen_date"] = now
            if job.get("content_hash") and job.get("content_hash") != prev.get("content_hash"):
                job["status"] = "updated"
            else:
                job["status"] = "active"
        job["expiry_check"] = compute_expiry_check(job.get("publication_date"), job.get("status", "active"))
        result.append(job)

    if include_removed:
        for key, prev in previous.items():
            if key not in current_keys:
                removed = prev.copy()
                removed["last_seen_date"] = now
                removed["status"] = "removed"
                removed["scraped_date"] = now
                result.append(removed)

    return result


# ==================== EXPORT ====================
EXPORT_COLUMNS = [
    "internal_job_id", "source", "source_job_uuid", "job_url", "canonical_job_url",
    "job_title", "company", "is_recruiter", "company_type", "location_raw", "city",
    "city_normalized", "canton", "postal_code", "remote_type", "workload_raw",
    "workload_min", "workload_max", "employment_type", "main_category",
    "source_category", "source_sub_category", "inferred_sub_category", "sub_category",
    "position_level", "language", "publication_date", "application_deadline",
    "start_date", "full_description_raw", "tasks_raw", "requirements_raw",
    "benefits_raw", "skills_extracted", "contact_person", "contact_email",
    "first_seen_date", "last_seen_date", "scraped_date", "status",
    "page_status", "listing_status", "is_expired", "expired_reason", "page_checked_at",
    "expiry_check",
    "content_hash", "extraction_confidence", "needs_review", "missing_fields",
]


def _prepare_export_dataframe(jobs: List[Dict]) -> pd.DataFrame:
    jobs = dedupe_jobs(jobs, merge_metadata=True)
    rows = []
    for job in jobs:
        row = {col: clean_export_value(job.get(col, ""), col) for col in EXPORT_COLUMNS}
        rows.append(row)
    df = pd.DataFrame(rows, columns=EXPORT_COLUMNS)

    for subset in ("internal_job_id", "canonical_job_url", "source_job_uuid"):
        if subset not in df.columns:
            continue
        filled = df[subset].astype(str).str.strip().ne("")
        deduped = df[filled].drop_duplicates(subset=[subset], keep="first")
        df = pd.concat([deduped, df[~filled]], ignore_index=True)
    return df


def build_quality_report(df: pd.DataFrame) -> pd.DataFrame:
    rows = [{"metric": "total_jobs", "value": len(df)}]
    active = df[df["status"] == "active"] if "status" in df.columns else df
    rows.append({"metric": "active_jobs", "value": len(active)})
    rows.append({"metric": "needs_review", "value": int((df["needs_review"] == "yes").sum())})
    if "page_status" in df.columns:
        rows.append({"metric": "expired_listings", "value": int((df["page_status"] == "expired").sum())})
        rows.append({"metric": "not_found_listings", "value": int((df["page_status"] == "not_found").sum())})
        active_df = df[df["page_status"] == "active"]
        rows.append({"metric": "missing_workload_active", "value": int((active_df["workload_min"] == "").sum())})
    else:
        rows.append({"metric": "missing_workload", "value": int((df["workload_min"] == "").sum())})
    rows.append({"metric": "missing_employment_type", "value": int((df["employment_type"] == "").sum())})
    rows.append({"metric": "remote_unknown", "value": int((df["remote_type"] == "unknown").sum())})
    rows.append({"metric": "expiry_check", "value": int((df["expiry_check"] == "check").sum())})
    rows.append({"metric": "probably_expired", "value": int((df["expiry_check"] == "probably_expired").sum())})

    for column in ("employment_type", "remote_type", "sub_category", "status", "page_status", "listing_status", "expiry_check", "needs_review"):
        if column not in df.columns:
            continue
        counts = df[column].replace("", "(empty)").value_counts()
        for label, count in counts.items():
            rows.append({"metric": f"{column}:{label}", "value": int(count)})
    return pd.DataFrame(rows)


def _format_worksheet(ws):
    from openpyxl.utils import get_column_letter

    ws.freeze_panes = "A2"
    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = ws.dimensions
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        max_len = 12
        for row_idx in range(1, min(ws.max_row, 300) + 1):
            value = ws.cell(row=row_idx, column=col_idx).value
            if value is not None:
                max_len = max(max_len, min(len(str(value)), 60))
        ws.column_dimensions[letter].width = max_len + 2


def export_to_excel(jobs: List[Dict]):
    if not jobs:
        return

    before = len(jobs)
    jobs = dedupe_jobs(jobs, merge_metadata=True)
    removed = before - len(jobs)
    if removed:
        print(f"  Removed {removed} duplicate job(s) before export.")

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    df = _prepare_export_dataframe(jobs)
    expired_mask = df["is_expired"].apply(_coerce_is_expired) if "is_expired" in df.columns else False
    review_df = df[
        (df["needs_review"] == "yes")
        & (df["page_status"] != "expired")
        & (~expired_mask)
    ].copy()
    quality_df = build_quality_report(df)

    excel_path = os.path.join(OUTPUT_DIR, EXCEL_FILE)
    try:
        with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="Cleaned Jobs", index=False)
            quality_df.to_excel(writer, sheet_name="Quality Report", index=False)
            review_df.to_excel(writer, sheet_name="Needs Review", index=False)
            for sheet_name in ("Cleaned Jobs", "Quality Report", "Needs Review"):
                _format_worksheet(writer.sheets[sheet_name])
    except PermissionError:
        print(f"  Warning: could not write {excel_path} (file open?). Close it and re-run.")

    if CSV_FILE:
        csv_path = os.path.join(OUTPUT_DIR, CSV_FILE)
        df.to_csv(csv_path, index=False, encoding="utf-8-sig", sep=";")

    quality_path = os.path.join(OUTPUT_DIR, QUALITY_REPORT_FILE)
    quality_df.to_csv(quality_path, index=False, encoding="utf-8-sig", sep=";")

    review_csv_path = os.path.join(OUTPUT_DIR, NEEDS_REVIEW_FILE)
    review_df.to_csv(review_csv_path, index=False, encoding="utf-8-sig", sep=";")

    try:
        review_xlsx_path = os.path.join(OUTPUT_DIR, "needs_review.xlsx")
        with pd.ExcelWriter(review_xlsx_path, engine="openpyxl") as writer:
            review_df.to_excel(writer, sheet_name="Needs Review", index=False)
            _format_worksheet(writer.sheets["Needs Review"])
    except PermissionError:
        pass


def print_statistics(jobs: List[Dict]):
    counts = {}
    for job in jobs:
        s = job.get("status", "unknown")
        counts[s] = counts.get(s, 0) + 1
    print("\n=== Statistics ===")
    for s, c in counts.items():
        print(f"  {s.capitalize()}: {c}")
    print(f"  Total: {len(jobs)}")
    dupes = count_duplicate_jobs(jobs)
    if dupes:
        print(f"  Warning: {dupes} duplicate row(s) detected — run dedupe before use.")
    print(f"  Last run: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")


# ==================== MAIN ====================
def main():
    global KEYWORD, SEARCH_SLUG
    KEYWORD, SEARCH_SLUG = load_search_config()
    print(f"Search keyword: '{KEYWORD}' → {BASE_URL}/en/jobs/{SEARCH_SLUG}/")

    previous_state = load_previous_state()

    def save_batch(raw_items: List[Dict]):
        current_jobs = [transform_item(item) for item in raw_items]
        final_jobs = compute_status_and_dates(current_jobs, previous_state, include_removed=False)
        export_to_excel(final_jobs)
        alive = {_state_key(job): job for job in final_jobs if _state_key(job)}
        save_current_state(alive)
        with_contact = sum(
            1 for j in final_jobs
            if j.get("contact_person") not in ("", "unknown") or j.get("contact_email") not in ("", "unknown")
        )
        print(f"  Saved {len(final_jobs)} jobs ({with_contact} with contact info) -> {OUTPUT_DIR}/")

    reprocess_only = REPROCESS_CACHE_ONLY or "--reexport" in sys.argv
    test_mode = "--test" in sys.argv
    if test_mode:
        global MAX_JOBS
        MAX_JOBS = 10
        print("Test mode: processing up to 10 jobs only.")

    if reprocess_only:
        raw_items = _load_items_cache()
        if not raw_items:
            print("No cached items found. Run a full scrape first.")
            return
        print(f"Reprocessing {len(raw_items)} cached jobs (structured export)...")
        processed = reprocess_cached_items(raw_items, fetch_dates=not test_mode)
        _save_items_cache(processed)
        export_source = processed[:10] if test_mode else processed
        current_jobs = [transform_item(item) for item in export_source]
        final_jobs = compute_status_and_dates(
            current_jobs, previous_state, include_removed=not test_mode
        )
        export_to_excel(final_jobs)
        alive = {_state_key(job): job for job in final_jobs if job.get("status") != "removed" and _state_key(job)}
        save_current_state(alive)
        print_statistics(final_jobs)
        return

    raw_items = run_scraper(on_batch=save_batch)
    if not raw_items:
        print("No jobs found. Exiting.")
        return

    current_jobs = [transform_item(item) for item in raw_items]
    final_jobs = compute_status_and_dates(current_jobs, previous_state, include_removed=True)
    alive = {_state_key(job): job for job in final_jobs if job["status"] != "removed" and _state_key(job)}
    save_current_state(alive)
    export_to_excel(final_jobs)
    print_statistics(final_jobs)

    print(f"\nDone! Files in '{OUTPUT_DIR}/':")
    print(f"  - {EXCEL_FILE} (Cleaned Jobs, Quality Report, Needs Review sheets)")
    if CSV_FILE:
        print(f"  - {CSV_FILE} (UTF-8-SIG, semicolon delimiter)")
    print(f"  - {QUALITY_REPORT_FILE}")
    print(f"  - {NEEDS_REVIEW_FILE}")
    print(f"  - needs_review.xlsx")


if __name__ == "__main__":
    main()
