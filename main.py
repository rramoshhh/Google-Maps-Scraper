#!/usr/bin/env python3
"""
Google Maps business scraper.

Architecture:
    Phase 1: Discover every unique listing in the virtualized results feed.
    Phase 2: Process discovered listings independently from the feed by opening
             each place URL directly or re-searching by name plus any explicitly
             stored city in parallel.

Required packages:
    pip install -r requirements.txt

WSL runtime:
    Supported runtime is Ubuntu 24.04 on WSL with Google Chrome stable.
    Use scripts/setup_wsl_ubuntu_24_04.sh to install Python packages, Chrome,
    and the required Ubuntu libraries. Selenium Manager resolves ChromeDriver
    automatically; manual ChromeDriver installation is not required.
"""

from __future__ import annotations

import ast
import argparse
import html
import json
import math
import os
import shutil
import socket
import threading
import random
import re
import ssl
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import asdict, dataclass, field, replace
from datetime import datetime
from difflib import SequenceMatcher
from functools import lru_cache
from html.parser import HTMLParser
from http.client import IncompleteRead
from pathlib import Path
from typing import Callable, Iterable
from urllib.error import HTTPError, URLError
from urllib.parse import parse_qs, quote_plus, unquote, urljoin, urlsplit, urlunsplit
from urllib.request import Request, urlopen

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
try:
    from selenium import webdriver
    from selenium.common.exceptions import (
        ElementClickInterceptedException,
        ElementNotInteractableException,
        StaleElementReferenceException,
        TimeoutException,
        WebDriverException,
    )
    from selenium.webdriver.chrome.service import Service
    from selenium.webdriver.common.by import By
    from selenium.webdriver.common.keys import Keys
    from selenium.webdriver.remote.webelement import WebElement
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.support.ui import WebDriverWait
    SELENIUM_AVAILABLE = True
except ModuleNotFoundError:
    SELENIUM_AVAILABLE = False

    class WebDriverException(Exception):
        pass

    class TimeoutException(WebDriverException):
        pass

    class StaleElementReferenceException(WebDriverException):
        pass

    class ElementClickInterceptedException(WebDriverException):
        pass

    class ElementNotInteractableException(WebDriverException):
        pass

    class _MissingSeleniumProxy:
        def __init__(self, *args, **kwargs):
            del args, kwargs

        def __call__(self, *args, **kwargs):
            del args, kwargs
            raise ModuleNotFoundError("selenium is required for browser automation features.")

        def __getattr__(self, name: str):
            del name
            raise ModuleNotFoundError("selenium is required for browser automation features.")

    class _By:
        ID = "id"
        CSS_SELECTOR = "css selector"
        XPATH = "xpath"

    class _Keys:
        ENTER = "\n"
        ESCAPE = "\x1b"
        ARROW_DOWN = "\ue015"

    class _WebElement:
        pass

    class _WebDriverModule:
        Chrome = _MissingSeleniumProxy
        ChromeOptions = _MissingSeleniumProxy

    webdriver = _WebDriverModule()
    Service = _MissingSeleniumProxy
    By = _By()
    Keys = _Keys()
    WebElement = _WebElement
    EC = _MissingSeleniumProxy()
    WebDriverWait = _MissingSeleniumProxy


# ============================================================================
# Runtime defaults. User-facing configuration is provided through CLI arguments.
# ============================================================================
MANUAL_SEARCH_QUERIES: list[str] = []
MAX_RESULTS = 10000  # Set to an int to cap phase-2 processing after discovery.
PHASE1_WORKERS = 2
MAX_WORKERS = 3
PHASE3_MAX_WORKERS = 8

DISCOVERY_ACTION_DELAY_RANGE = (0.25, 0.8)
WORKER_ACTION_DELAY_RANGE = (0.1, 0.5)

DISCOVERY_SCROLL_STEP_RANGE = (90, 180)
REFIND_SCROLL_STEP_RANGE = (80, 160)
CLICK_RETRY_LIMIT = 3
LISTING_RETRY_LIMIT = 3
DETAIL_OPEN_TIMEOUT = 12
SEARCH_RESULTS_TIMEOUT = 10
DISCOVERY_STAGNANT_SCROLLS = 6
DISCOVERY_STAGNANT_HEIGHT_SCROLLS = 3
DISCOVERY_END_MARKER_CONFIRMATIONS = 2
DISCOVERY_LOAD_WAIT_TIMEOUT = 1.25
DISCOVERY_LOAD_POLL_INTERVAL = 0.15
DISCOVERY_BOUNCE_BACK_RANGE = (40, 100)
DISCOVERY_TARGET_RESULTS = 2500
DISCOVERY_TILE_OVERLAP_RATIO = 0.72
DISCOVERY_TILE_LOW_GAIN_THRESHOLD = 6
DISCOVERY_TILE_STALE_LIMIT = 8
DISCOVERY_TILE_STAGE_PLAN = ((1, 2), (2, 3))
DISCOVERY_TILE_MIN_ZOOM = 10
DISCOVERY_TILE_RETRY_LIMIT = 2
DISCOVERY_TILE_HIGH_YIELD_THRESHOLD = 10
DISCOVERY_TILE_DEEPER_ZOOM_BOOST = 1
DISCOVERY_TILE_MIN_PRIORITY = -50.0
DISCOVERY_QUERY_ZERO_YIELD_TILE_LIMIT = 10
DISCOVERY_QUERY_LOW_YIELD_LIMIT = 10
DISCOVERY_QUERY_MIN_PRODUCTIVE_TILES = 3
DISCOVERY_METRO_RADIUS_KM = 30.0
REFIND_SCROLL_LIMIT = 18
LISTING_NAME_SIMILARITY_THRESHOLD = 0.78
DEFAULT_PHONE_COUNTRY_PREFIX = ""
WORKER_STARTUP_STAGGER_RANGE = (0.4, 1.1)
LISTING_NAME_STOP_WORDS = {
    "the",
    "llc",
    "ltd",
    "inc",
    "gmbh",
    "bv",
    "bvba",
    "srl",
    "sa",
}
QUERY_LOCATION_PREPOSITIONS = ("in", "near", "around", "at")
LLM_SUBAREA_PREPOSITIONS = ("in", "near")
DISCOVERY_QUERY_POOL_LIMIT = 120
DISCOVERY_QUERY_RECOVERY_LIMIT = 3
LOCALITY_SEARCH_TIMEOUT = 12
SEARCH_WEB_TIMEOUT = 5
LOCALITY_PAGE_FETCH_LIMIT = 6
LOCALITY_SNIPPET_LIMIT = 8
LOCALITY_NAME_MAX_TOKENS = 5
LOCALITY_NAME_MAX_LENGTH = 48
LOCALITY_HTTP_READ_CHUNK_SIZE = 65536
LOCALITY_HTTP_MAX_BYTES = 2_000_000
EMAIL_CRAWL_TIMEOUT = LOCALITY_SEARCH_TIMEOUT
EMAIL_CRAWL_PAGE_LIMIT = 5
NOMINATIM_USER_AGENT = "GMAPS-Scraper/1.0 (operator-aware discovery)"
ENGLISH_DESKTOP_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/135.0.0.0 Safari/537.36"
)
PHASE3_RAW_EXTRA_COLUMNS = [
    "Primary Email",
    "All Emails",
    "Email Source URL",
    "Email Crawl Status",
    "Email Crawl Error",
]
EMAIL_PRIORITY_HINT_SCORES = {
    "contact": 120,
    "contacts": 120,
    "contatti": 120,
    "about": 90,
    "chi siamo": 90,
    "team": 80,
    "impressum": 70,
    "legal": 50,
    "privacy": 50,
}
EMAIL_GENERIC_LOCAL_PARTS = {
    "admin",
    "booking",
    "commerciale",
    "contact",
    "desk",
    "hello",
    "info",
    "office",
    "reception",
    "sales",
    "segreteria",
    "service",
    "studio",
    "support",
    "team",
}
EMAIL_SKIPPED_DOMAINS = {
    "facebook.com",
    "instagram.com",
    "linkedin.com",
    "messenger.com",
    "pinterest.com",
    "snapchat.com",
    "telegram.me",
    "tiktok.com",
    "t.me",
    "twitter.com",
    "wa.me",
    "whatsapp.com",
    "x.com",
    "youtube.com",
}
EMAIL_SKIPPED_FILE_EXTENSIONS = {
    ".7z",
    ".csv",
    ".doc",
    ".docx",
    ".gif",
    ".jpeg",
    ".jpg",
    ".json",
    ".pdf",
    ".png",
    ".ppt",
    ".pptx",
    ".rar",
    ".svg",
    ".txt",
    ".webp",
    ".xls",
    ".xlsx",
    ".xml",
    ".zip",
}
COMMON_SECOND_LEVEL_TLDS = {"ac", "co", "com", "edu", "gov", "net", "org"}
EMAIL_REGEX = re.compile(r"(?i)\b[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}\b")

CATEGORY_HINT_WORDS = {
    "bakery",
    "panetteria",
    "panificio",
    "forno",
    "pasticceria",
    "forneria",
    "restaurant",
    "restaurante",
    "ristorante",
    "bistro",
    "cafe",
    "cafeteria",
    "coffee",
    "bar",
    "pub",
    "bakery",
    "pizzeria",
    "diner",
    "grill",
    "steakhouse",
    "brasserie",
    "hotel",
    "hostel",
    "resort",
    "motel",
    "apartment",
    "lodging",
    "museum",
    "gallery",
    "park",
    "school",
    "university",
    "college",
    "hospital",
    "clinic",
    "dentist",
    "doctor",
    "pharmacy",
    "store",
    "shop",
    "market",
    "supermarket",
    "mall",
    "boutique",
    "salon",
    "spa",
    "gym",
    "studio",
    "church",
    "mosque",
    "temple",
    "synagogue",
    "service",
    "repair",
    "agency",
    "office",
    "company",
    "contractor",
    "dealer",
    "psychologist",
    "psychology",
    "psychotherapist",
    "psychotherapy",
    "psychiatrist",
    "psychiatry",
    "psychoanalyst",
    "psychoanalysis",
    "therapist",
    "therapy",
    "counselor",
    "counselling",
    "counseling",
    "mental",
    "health",
    "medical",
    "medico",
    "psicologo",
    "psicologa",
    "psicologi",
    "psicologhe",
    "psicoterapeuta",
    "psicoterapeuti",
    "psicoterapeute",
    "psicoanalista",
    "psicoanalisti",
    "psicoanaliste",
    "psichiatra",
    "psichiatra",
    "terapeuta",
    "terapeuti",
    "terapeute",
    "terapista",
    "terapisti",
    "terapiste",
    "sessuologo",
    "sessuologa",
    "consultorio",
    "familiare",
    "family",
    "coppia",
}
CATEGORY_CONNECTOR_WORDS = {
    "a",
    "an",
    "and",
    "center",
    "centre",
    "clinic",
    "clinica",
    "clinical",
    "clinico",
    "cognitive",
    "comportamentale",
    "comportamentale",
    "counseling",
    "counselling",
    "couple",
    "couples",
    "della",
    "delle",
    "dello",
    "del",
    "dell",
    "dei",
    "degli",
    "di",
    "e",
    "emdr",
    "family",
    "for",
    "health",
    "in",
    "individuale",
    "individuali",
    "medica",
    "medical",
    "medico",
    "mental",
    "of",
    "per",
    "salute",
    "sanitario",
    "service",
    "services",
    "sessuale",
    "studio",
    "the",
}
CATEGORY_REJECT_TOKENS = {
    "already",
    "dott",
    "dottoressa",
    "dr",
    "euriclinique",
    "gia",
    "key",
    "llc",
    "ltd",
    "srl",
    "spa",
}
POSTAL_CODE_REGEX = re.compile(
    r"\b(?:\d{3}\s?\d{2}|\d{5}(?:-\d{4})?|[A-Z]\d[A-Z]\s?\d[A-Z]\d|[A-Z]{1,2}\d[A-Z\d]?\s?\d[A-Z]{2})\b",
    flags=re.IGNORECASE,
)
QUERY_STOP_WORDS = {
    "a",
    "an",
    "and",
    "at",
    "by",
    "for",
    "from",
    "in",
    "near",
    "of",
    "on",
    "or",
    "the",
    "to",
    "with",
}
ADMINISTRATIVE_TEXT_TOKENS = {
    "area",
    "borough",
    "boroughs",
    "city",
    "cities",
    "comune",
    "council",
    "county",
    "district",
    "districts",
    "metro",
    "metropolitan",
    "municipal",
    "municipality",
    "municipalities",
    "neighborhood",
    "neighborhoods",
    "province",
    "region",
    "state",
}
PARSER_MODE_STRONG = "strong"
PARSER_MODE_HEURISTIC = "heuristic"
PARSER_MODE_UNRESOLVED = "unresolved"
PARSER_MODE_MANUAL = "manual_exact"
METRO_REASON_ENABLED = "enabled"
METRO_REASON_MISSING_VALID_CITY = "missing_valid_city"
METRO_REASON_CITY_FAILED_VALIDATION = "city_failed_validation"
METRO_REASON_TYPO_SUGGESTION_ONLY = "typo_suggestion_only"
METRO_REASON_MANUAL_ONLY = "manual_exact_query"
FRONTIER_MODE_RAW_ONLY = "raw_only"
FRONTIER_MODE_CITY_EXPANSION = "city_expansion"
FRONTIER_MODE_METRO_EXPANSION = "metro_expansion"

# Optional: set an explicit ChromeDriver path if Selenium Manager cannot resolve it.
CHROMEDRIVER_PATH = None
CHROME_BINARY_CANDIDATES = ("google-chrome", "google-chrome-stable")

RESULTS_DIR_NAME = "results"
OUTPUT_DIR_OVERRIDE: Path | None = None
MAPS_URL = "https://www.google.com/maps?hl=en"
WINDOW_SIZE = (1440, 1000)


EXPORT_COLUMN_ORDER = [
    "Name",
    "Category",
    "Tags",
    "Address",
    "Street Address",
    "City",
    "State/Province",
    "Country",
    "Hours",
    "Phone 1",
    "Phone 2",
    "Website",
    "Rating",
    "Reviews Count",
    "Google Maps URL",
    "Matched Queries",
]

DIRECTORY_COLUMN_ORDER = [
    "Category",
    "Company Name",
    "Address",
    "City",
    "State",
    "ZIP",
    "Website",
    "Phone",
    "Email",
    "Contact Page",
]

INTERNAL_OUTPUT_COLUMNS = {
    "_sequence",
    "_discovery_context",
    "_discovery_query",
    "_discovery_source_type",
    "Discovery Index",
    "Discovery ID",
    "Discovery Name",
    "Source URL",
    "Source Place ID",
    "Search Query",
    "Open Strategy",
    "Status",
    "Error",
    "Place ID",
    "Raw Address",
}
INTERNAL_OUTPUT_COLUMNS_CASEFOLD = {column.casefold() for column in INTERNAL_OUTPUT_COLUMNS}

SEARCH_BOX_LOCATORS = [
    (By.ID, "searchboxinput"),
    (By.CSS_SELECTOR, "input[aria-label='Search Google Maps']"),
    (By.CSS_SELECTOR, "input[role='combobox']"),
]

RESULTS_FEED_LOCATORS = [
    (By.CSS_SELECTOR, "div[role='feed']"),
    (By.XPATH, "//div[@role='feed']"),
]

MAP_VIEWPORT_LOCATORS = [
    (By.CSS_SELECTOR, "div[aria-label*='Use arrow keys to pan the map']"),
    (By.CSS_SELECTOR, "div.D21QYe"),
]

DETAIL_HEADING_LOCATORS = [
    (By.CSS_SELECTOR, "h1.DUwDvf"),
    (By.CSS_SELECTOR, "h1.fontHeadlineLarge"),
    (By.XPATH, "//div[@role='main']//h1"),
    (By.XPATH, "//div[contains(@class, 'm6QErb')]//h1"),
]

DETAIL_MAIN_LOCATORS = [
    (By.CSS_SELECTOR, "div[role='main']"),
    (By.XPATH, "//div[@role='main']"),
]

ADDRESS_LOCATORS = [
    (By.CSS_SELECTOR, "button[data-item-id='address']"),
    (By.XPATH, "//button[starts-with(@aria-label, 'Address:')]"),
]

PHONE_LOCATORS = [
    (By.CSS_SELECTOR, "button[data-item-id^='phone:']"),
    (By.CSS_SELECTOR, "a[href^='tel:']"),
    (By.XPATH, "//button[starts-with(@aria-label, 'Phone:')]"),
    (By.XPATH, "//a[starts-with(@aria-label, 'Phone:')]"),
]

WEBSITE_LOCATORS = [
    (By.CSS_SELECTOR, "a[data-item-id='authority']"),
    (By.CSS_SELECTOR, "button[data-item-id='authority']"),
    (By.XPATH, "//a[starts-with(@aria-label, 'Website:')]"),
]

CATEGORY_LOCATORS = [
    (By.CSS_SELECTOR, "button[jsaction*='pane.rating.category']"),
    (By.XPATH, "//button[contains(@jsaction, 'pane.rating.category')]"),
    (By.CSS_SELECTOR, "div.DkEaL"),
    (By.XPATH, "//div[contains(@class, 'DkEaL')]"),
]

HOURS_LOCATORS = [
    (By.CSS_SELECTOR, "button[data-item-id='oh']"),
    (By.XPATH, "//button[contains(@data-item-id, 'oh')]"),
    (By.XPATH, "//button[contains(@aria-label, 'Open') or contains(@aria-label, 'Closed')]"),
]

RATING_LOCATORS = [
    (By.CSS_SELECTOR, "div.F7nice span[aria-hidden='true']"),
    (By.CSS_SELECTOR, "span.ceNzKf"),
    (By.CSS_SELECTOR, "span[role='img']"),
    (By.CSS_SELECTOR, "div[role='img']"),
]

FEED_RESULT_LINK_SELECTOR = "a[href*='/maps/place/']"
DETAIL_BACK_BUTTON_LOCATORS = [
    (By.CSS_SELECTOR, "button[aria-label='Back']"),
    (By.XPATH, "//button[@aria-label='Back']"),
]
PHONE_REGEX = re.compile(r"(?:\+\d{1,3}[\s().-]*)?(?:\(?\d{2,4}\)?[\s().-]*){2,}\d")
RATING_REGEX = re.compile(r"(\d+(?:\.\d+)?)\s*(?:stars?|star)", flags=re.IGNORECASE)
INLINE_RATING_REGEX = re.compile(r"(?<!\d)(\d\.\d)(?!\d)")
REVIEWS_COUNT_REGEX = re.compile(r"\(([\d.,Kk]+)\)|([\d.,Kk]+)\s+reviews?", flags=re.IGNORECASE)
HOURS_LINE_REGEX = re.compile(
    r"^(Open|Closed|Opens|Closes|Temporarily closed|Open 24 hours|Closed temporarily)\b",
    flags=re.IGNORECASE,
)
WEEKDAY_LINE_REGEX = re.compile(
    r"^(Mon|Tue|Wed|Thu|Fri|Sat|Sun|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday)\b",
    flags=re.IGNORECASE,
)
SAFE_CITY_AREA_PHRASES = {
    "downtown",
    "city center",
    "city centre",
    "central area",
    "central district",
    "historic center",
    "historic centre",
    "old town",
}
LOCALITY_TAXONOMY_SPECS = (
    {"family": "neighborhood", "plural": "neighborhoods", "local_terms": ()},
    {"family": "district", "plural": "districts", "local_terms": ()},
    {"family": "quarter", "plural": "quarters", "local_terms": ()},
    {"family": "borough", "plural": "boroughs", "local_terms": ()},
    {"family": "arrondissement", "plural": "arrondissements", "local_terms": ("arrondissements",)},
    {"family": "quartiere", "plural": "quartieri", "local_terms": ("quartieri",)},
    {"family": "area", "plural": "local areas", "local_terms": ()},
)
LOCALITY_PROMPT_FAMILY_ORDER = ("neighborhood", "district", "quarter", "borough", "area")
LOCALITY_TAXONOMY_HINTS = {
    "neighborhood": "neighborhood",
    "neighborhoods": "neighborhood",
    "neighbourhood": "neighborhood",
    "neighbourhoods": "neighborhood",
    "district": "district",
    "districts": "district",
    "quarter": "quarter",
    "quarters": "quarter",
    "borough": "borough",
    "boroughs": "borough",
    "arrondissement": "arrondissement",
    "arrondissements": "arrondissement",
    "quartiere": "quartiere",
    "quartieri": "quartiere",
    "area": "area",
    "areas": "area",
    "local area": "area",
    "local areas": "area",
}
NEIGHBORHOOD_CONTEXT_PATTERN = re.compile(r"(?i)\bneighbou?rhoods?\b")
LOCALITY_VARIABLE_FAMILY_SCORES = {
    "neighborhood": 18.0,
    "quartiere": 17.0,
    "quarter": 16.0,
    "arrondissement": 15.0,
    "area": 12.0,
    "district": 9.0,
    "borough": 6.0,
}
ROMANCE_LANGUAGE_COUNTRIES = {
    "argentina",
    "brazil",
    "france",
    "italy",
    "mexico",
    "portugal",
    "romania",
    "san marino",
    "spain",
    "vatican city",
}
ROMANCE_PROMPT_PREPOSITIONS = {
    "italy": ("di",),
    "san marino": ("di",),
    "vatican city": ("di",),
    "france": ("de",),
    "spain": ("de",),
    "argentina": ("de",),
    "mexico": ("de",),
    "portugal": ("de",),
    "brazil": ("de",),
    "romania": ("de",),
}
GOOGLE_AI_MODE_URL = "https://www.google.com/ai?hl=en"
LOCALITY_MARKER_WORDS = (
    "neighborhood",
    "neighbourhood",
    "district",
    "borough",
    "quarter",
    "ward",
    "locality",
    "area",
    "quartiere",
    "quartieri",
    "arrondissement",
    "arrondissements",
    "barrio",
    "barrios",
    "municipio",
    "municipios",
    "municipi",
)
LOCALITY_LIST_INTRO_REGEX = re.compile(
    r"(?i)\b(?:neighborhoods?|neighbourhoods?|districts?|boroughs?|quarters?|wards?|"
    r"quartieri?|arrondissements?|barrios?|municipios?|municipi)\b"
    r"(?:\s+(?:include|includes|included|are|is|of|for|within|in))?\s*[:\-]?\s*(.+)"
)
TITLECASE_LOCALITY_REGEX = re.compile(
    r"\b([A-Z][A-Za-zÀ-ÖØ-öø-ÿ'`.-]*(?:\s+(?:[A-Z][A-Za-zÀ-ÖØ-öø-ÿ'`.-]*|"
    r"de|del|della|di|du|des|la|le|los|las|el|da|do|dos|van|von|y|of)){0,4})\b"
)
LOCALITY_STOP_WORDS = {
    "district",
    "districts",
    "neighborhood",
    "neighborhoods",
    "neighbourhood",
    "neighbourhoods",
    "borough",
    "boroughs",
    "quarter",
    "quarters",
    "ward",
    "wards",
    "area",
    "areas",
    "municipality",
    "municipal",
    "official",
    "city",
    "province",
    "state",
    "country",
    "region",
    "government",
    "council",
    "department",
    "office",
    "districts",
    "neighbourhoods",
    "municipi",
    "municipio",
    "quartiere",
    "quartieri",
}
OFFICIAL_DOMAIN_LABELS = {
    "borough",
    "city",
    "cityof",
    "comune",
    "commune",
    "council",
    "county",
    "gov",
    "gob",
    "mairie",
    "metropolis",
    "municipal",
    "municipality",
    "municipio",
    "pref",
    "prefecture",
    "province",
    "regione",
    "region",
    "state",
    "town",
}
OFFICIAL_DOMAIN_PREFIXES = (
    "boroughof",
    "cityof",
    "comune",
    "commune",
    "countyof",
    "municipio",
    "municipalidad",
    "townof",
    "villede",
)
PUBLIC_FALLBACK_DOMAINS = (
    "wikipedia.org",
    "wikivoyage.org",
    "britannica.com",
)
WIKI_FALLBACK_DOMAINS = (
    "wikipedia.org",
    "wikivoyage.org",
)
OFFICIAL_COUNTRY_CODE_TLDS = {
    "au",
    "ca",
    "de",
    "fr",
    "it",
    "uk",
    "us",
}
GENERIC_LOCATION_TOKENS = {
    "north",
    "south",
    "east",
    "west",
    "central",
    "center",
    "centre",
    "historic",
    "old",
    "new",
    "upper",
    "lower",
}
LOCALITY_SOURCE_STRONG_HINTS = (
    "list of neighbourhoods",
    "list of neighborhoods",
    "find your neighbourhood",
    "find your neighborhood",
    "neighbourhood profiles",
    "neighborhood profiles",
    "district profile",
    "district profiles",
    "borough profiles",
    "list of districts",
    "list of boroughs",
    "list of wards",
    "quartieri",
    "municipi",
)
LOCALITY_SOURCE_HINT_WORDS = {
    "borough",
    "boroughs",
    "district",
    "districts",
    "find",
    "localities",
    "locality",
    "map",
    "maps",
    "municipi",
    "municipio",
    "municipios",
    "neighborhood",
    "neighborhoods",
    "neighbourhood",
    "neighbourhoods",
    "profiles",
    "quartiere",
    "quartieri",
    "ward",
    "wards",
}
LOCALITY_SOURCE_NEGATIVE_HINTS = (
    "board of education",
    "city hall",
    "contact us",
    "demographic",
    "demographics",
    "density",
    "hotels",
    "population",
    "school board",
    "shopping",
    "things to do",
    "tourism",
    "travel guide",
)
LOCALITY_SOURCE_BLOCKLIST_HINTS = (
    "restaurant",
    "shopping mall",
    "store locator",
    "tour packages",
)
LOCALITY_SOURCE_GENERIC_PATHS = {
    "",
    "/",
    "/en",
    "/home",
    "/index",
    "/index.html",
}
LOCALITY_EXACT_DENYLIST = {
    "about",
    "back to top",
    "blog",
    "buy",
    "city government",
    "community portal",
    "contents",
    "contact",
    "create account",
    "data",
    "density",
    "get",
    "guide",
    "help",
    "home",
    "main page",
    "line",
    "list",
    "login",
    "map",
    "maps",
    "miniso",
    "population",
    "profile",
    "profiles",
    "recent changes",
    "register",
    "research",
    "retrieved",
    "search",
    "search ctrl",
    "special pages",
    "station",
    "toggle neighbourhoods",
    "upload file",
    "wikipedia",
    "and how they were created",
}
LOCALITY_META_REJECT_TOKENS = {
    "account",
    "back",
    "board",
    "boards",
    "blog",
    "community",
    "contents",
    "cover",
    "covers",
    "contact",
    "ctrl",
    "data",
    "department",
    "departments",
    "density",
    "donate",
    "edit",
    "file",
    "form",
    "forms",
    "guide",
    "help",
    "home",
    "include",
    "includes",
    "learn",
    "list",
    "lists",
    "clerk",
    "main",
    "login",
    "population",
    "portal",
    "profile",
    "profiles",
    "register",
    "research",
    "retrieved",
    "share",
    "skip",
    "special",
    "search",
    "toggle",
    "top",
    "upload",
    "wikipedia",
}
LOCALITY_UTILITY_PHRASES = {
    "back to top",
    "city government",
    "community portal",
    "create account",
    "main page",
    "planning board",
    "recent changes",
    "search results",
    "skip to content",
    "special pages",
    "town clerk",
    "toggle neighbourhoods",
    "toggle neighborhoods",
    "upload file",
    "use code with caution",
    "search ctrl",
    "and how they were created",
}
LOCALITY_POSTAL_CODE_PATTERN = re.compile(r"(?i)^\d{4,6}(?:-\d{3,4})?$")
LOCALITY_ADMIN_WRAPPER_PATTERN = re.compile(
    r"(?i)^(?:municipio|municipi|district|districts|zone|zones|sector|sectors|ward|wards|"
    r"arrondissement|arrondissements|borough|boroughs|quarter|quarters|quartiere|quartieri|"
    r"area|areas|neighborhood|neighborhoods|neighbourhood|neighbourhoods)\s*[#-]?\s*"
    r"(?:\d+[a-z]?|[ivxlcdm]+)\b"
)
LOCALITY_VARIABLE_NAME_PATTERN = re.compile(r"^[a-z_][a-z0-9_]*$")
LOCALITY_ADDRESS_REJECT_TOKENS = {
    "avenue",
    "boulevard",
    "bus",
    "corso",
    "court",
    "drive",
    "lane",
    "metro",
    "piazza",
    "piazzale",
    "railway",
    "road",
    "route",
    "station",
    "street",
    "terminal",
    "tram",
    "transit",
    "via",
    "viale",
}
LOCALITY_CASE_CONNECTOR_TOKENS = {
    "d",
    "da",
    "de",
    "del",
    "della",
    "des",
    "di",
    "do",
    "dos",
    "du",
    "el",
    "la",
    "las",
    "le",
    "los",
    "of",
    "van",
    "von",
    "y",
}
LOCALITY_SENTENCE_REJECT_TOKENS = {
    "and",
    "because",
    "created",
    "how",
    "that",
    "they",
    "were",
    "which",
}
LOCALITY_IMPERATIVE_REJECT_TOKENS = {
    "back",
    "create",
    "donate",
    "edit",
    "find",
    "learn",
    "log",
    "read",
    "share",
    "skip",
    "toggle",
    "upload",
    "view",
}
LOCALITY_MARKUP_PATTERN = re.compile(r"[<>{}\[\]|=_~]")
LOCALITY_TRAILING_DESCRIPTOR_PATTERN = re.compile(
    r"(?i)\s*(?:[-:|]\s*|\s+\b(?:is|are|for|in|of|with)\b\s+)"
    r"(?:district|districts|borough|boroughs|ward|wards|quartiere|quartieri|municipio|municipi|"
    r"neighborhood|neighborhoods|neighbourhood|neighbourhoods|profile|profiles|directory|map|maps|"
    r"population|density|guide|overview|history|article|wikipedia).*$"
)
LOCALITY_SEGMENT_SPLIT_REGEX = re.compile(r"\s*(?:,|;|/|\||•|·|\s+and\s+|\s+&\s+)\s*", flags=re.IGNORECASE)
HTML_LIST_ITEM_REGEX = re.compile(r"(?is)<li\b[^>]*>(.*?)</li>")
HTML_TABLE_ROW_REGEX = re.compile(r"(?is)<tr\b[^>]*>(.*?)</tr>")
HTML_TABLE_CELL_REGEX = re.compile(r"(?is)<t[dh]\b[^>]*>(.*?)</t[dh]>")
HTML_ANCHOR_REGEX = re.compile(r'(?is)<a\b[^>]*href=["\'](?P<href>[^"\']+)["\'][^>]*>(?P<text>.*?)</a>')
HTML_PRE_CODE_REGEX = re.compile(
    r"(?is)<pre\b[^>]*>\s*(?:<code\b[^>]*>)?(?P<pre>.*?)(?:</code>)?\s*</pre>|"
    r"<code\b[^>]*>(?P<code>.*?)</code>"
)
MAPS_QUERY_PREFIXES = ("in",)
MAPS_QUERY_CITY_VARIANTS = (
    "{topic} in {location}",
    "{plural_topic} {location}",
    "{location} {plural_topic}",
    "{location} {topic}",
)
MAPS_QUERY_LOCALITY_VARIANTS = (
    "{topic} {location}",
    "{plural_topic} {location}",
)
WEB_SEARCH_EXCLUSION_TERMS = (
    "-site:tripadvisor.*",
    "-site:yelp.*",
    "-site:facebook.com",
    "-site:instagram.com",
    "-site:tiktok.com",
    "-site:linkedin.com",
)
WEB_OPERATOR_GROUPS = {
    "district_terms": '(district OR districts OR neighborhood OR neighborhoods OR quartiere OR quartieri OR borough OR boroughs)',
    "municipality_terms": '(municipality OR municipalities OR comune OR comuni OR metro OR metropolitan)',
    "list_terms": '(list OR guide OR map)',
}
MUNICIPALITY_NAME_STOP_WORDS = {
    "metropolitan city",
    "province of",
}
MILAN_METRO_PRESET = {
    "anchor": {"name": "Milan", "latitude": 45.4642, "longitude": 9.19},
    "districts": (
        ("Brera", 45.4719, 9.1889, 1.0),
        ("Navigli", 45.4515, 9.1765, 0.99),
        ("Porta Romana", 45.4525, 9.2020, 0.98),
        ("Porta Venezia", 45.4742, 9.2058, 0.97),
        ("Porta Nuova", 45.4836, 9.1892, 0.96),
        ("Isola", 45.4868, 9.1891, 0.95),
        ("CityLife", 45.4781, 9.1551, 0.94),
        ("Chinatown", 45.4812, 9.1708, 0.93),
        ("Duomo", 45.4642, 9.1916, 0.92),
        ("Porta Garibaldi", 45.4831, 9.1865, 0.91),
        ("Corso Sempione", 45.4794, 9.1713, 0.9),
        ("Magenta", 45.4662, 9.1776, 0.89),
        ("Porta Genova", 45.4535, 9.1702, 0.88),
        ("NoLo", 45.4911, 9.2154, 0.87),
        ("Citta Studi", 45.4782, 9.2284, 0.86),
        ("Porta Vittoria", 45.4618, 9.2220, 0.85),
        ("Lambrate", 45.4847, 9.2330, 0.84),
        ("Ortica", 45.4748, 9.2341, 0.83),
        ("Washington", 45.4638, 9.1562, 0.82),
        ("Giambellino", 45.4471, 9.1524, 0.81),
        ("Lorenteggio", 45.4483, 9.1447, 0.8),
        ("San Siro", 45.4764, 9.1239, 0.79),
        ("Bovisa", 45.5025, 9.1608, 0.78),
        ("Niguarda", 45.5234, 9.1963, 0.77),
        ("Bicocca", 45.5157, 9.2134, 0.76),
        ("Affori", 45.5166, 9.1666, 0.75),
        ("Dergano", 45.5051, 9.1751, 0.74),
        ("Fiera", 45.4770, 9.1540, 0.73),
        ("Vigentino", 45.4356, 9.2061, 0.72),
        ("Gallaratese", 45.4968, 9.1199, 0.71),
        ("Gratosoglio", 45.4179, 9.1856, 0.7),
        ("Baggio", 45.4612, 9.1127, 0.69),
        ("QT8", 45.4860, 9.1371, 0.68),
        ("Tre Torri", 45.4788, 9.1556, 0.67),
        ("Centrale", 45.4857, 9.2048, 0.66),
        ("Precotto", 45.5154, 9.2221, 0.65),
        ("Turro", 45.5019, 9.2218, 0.64),
        ("Ripamonti", 45.4406, 9.2054, 0.63),
    ),
    "municipalities": (
        ("Sesto San Giovanni", 45.5333, 9.2333, 0.98),
        ("Segrate", 45.4905, 9.2962, 0.94),
        ("San Donato Milanese", 45.4105, 9.2680, 0.93),
        ("Bresso", 45.5382, 9.1865, 0.91),
        ("Novate Milanese", 45.5306, 9.1403, 0.89),
        ("Corsico", 45.4327, 9.1107, 0.88),
        ("Buccinasco", 45.4214, 9.1086, 0.87),
        ("Assago", 45.4056, 9.1325, 0.86),
        ("Rozzano", 45.3810, 9.1553, 0.85),
        ("Cologno Monzese", 45.5306, 9.2795, 0.84),
        ("Cinisello Balsamo", 45.5580, 9.2141, 0.83),
        ("Vimodrone", 45.5152, 9.2874, 0.82),
        ("Rho", 45.5281, 9.0399, 0.81),
        ("Pero", 45.5109, 9.0879, 0.8),
        ("Baranzate", 45.5275, 9.1179, 0.79),
        ("Cesano Boscone", 45.4421, 9.0959, 0.78),
        ("Settimo Milanese", 45.4760, 9.0569, 0.77),
        ("Cormano", 45.5498, 9.1661, 0.76),
        ("Arese", 45.5505, 9.0731, 0.75),
        ("Peschiera Borromeo", 45.4318, 9.3133, 0.74),
        ("Opera", 45.3738, 9.2108, 0.73),
        ("Pioltello", 45.5003, 9.3304, 0.72),
        ("Cernusco sul Naviglio", 45.5254, 9.3329, 0.71),
        ("Monza", 45.5845, 9.2744, 0.7),
        ("Paderno Dugnano", 45.5674, 9.1645, 0.69),
    ),
}

VISIBLE_RESULTS_JS = """
const feed = arguments[0];
const anchors = Array.from(feed.querySelectorAll("a[href*='/maps/place/']"));
return anchors.map((anchor) => {
  const card = anchor.closest('[role="article"]') || anchor.closest('div.Nv2PK') || anchor.parentElement;
  const rect = anchor.getBoundingClientRect();
  const style = window.getComputedStyle(anchor);
  const visible =
    rect.height > 0 &&
    rect.width > 0 &&
    style.display !== 'none' &&
    style.visibility !== 'hidden' &&
    !!(anchor.offsetParent || (card && card.offsetParent));

  return {
    href: anchor.href || '',
    ariaLabel: anchor.getAttribute('aria-label') || '',
    dataResultId: anchor.getAttribute('data-result-id') || (card ? card.getAttribute('data-result-id') || '' : ''),
    dataCid: anchor.getAttribute('data-cid') || (card ? card.getAttribute('data-cid') || '' : ''),
    text: ((card && card.innerText) || anchor.innerText || '').trim(),
    visible,
  };
});
"""

LOG_LOCK = threading.Lock()


@dataclass(frozen=True)
class SearchTarget:
    raw_query: str
    discovery_query: str
    topic: str = ""
    city: str = ""
    city_candidate: str = ""
    province_or_state: str = ""
    country_hint: str = ""
    location_text: str = ""
    city_aliases: tuple[str, ...] = ()
    parser_quality: str = "weak"
    parser_mode: str = PARSER_MODE_UNRESOLVED
    suggested_city: str = ""
    suggestion_confidence: str = ""
    metro_expansion_reason: str = METRO_REASON_MISSING_VALID_CITY
    frontier_mode: str = FRONTIER_MODE_RAW_ONLY


@dataclass(frozen=True)
class DiscoveryQueryPlan:
    query: str
    source_type: str
    family: str = ""
    location_label: str = ""
    score: float = 0.0


@dataclass(frozen=True)
class DiscoveryExpansion:
    lexical_variants: tuple[str, ...] = ()
    district_candidates: tuple[str, ...] = ()
    municipality_candidates: tuple[str, ...] = ()
    maps_query_variants: tuple[str, ...] = ()
    source_search_intents: tuple[str, ...] = ()
    fallback_query_variants: tuple[str, ...] = ()


@dataclass(frozen=True)
class LocalitySourceCandidate:
    title: str
    url: str
    snippet: str
    domain: str
    official: bool
    source_class: str = "fallback"
    score: float = 0.0


@dataclass(frozen=True)
class LocalityCodeBlockCandidate:
    variable_name: str
    localities: tuple[str, ...]
    score: float


@dataclass(frozen=True)
class MetroLocationCandidate:
    name: str
    kind: str
    distance_km: float
    relevance: float
    aliases: tuple[str, ...] = ()
    province_or_state: str = ""
    country_hint: str = ""
    synthetic: bool = False


@dataclass(frozen=True)
class SplitCandidate:
    city_candidate: str
    topic: str
    parser_mode: str
    score: float


@dataclass(frozen=True)
class CityValidationResult:
    city: str = ""
    province_or_state: str = ""
    country_hint: str = ""
    suggested_city: str = ""
    suggestion_confidence: str = ""


@dataclass(frozen=True)
class OperatorQueryPlan:
    label: str
    google_query: str
    backend_query: str
    source_type: str


@dataclass
class DiscoveryQueryRuntime:
    base_results_url: str = ""
    tiles: list[dict[str, str | int | float]] | None = None
    base_complete: bool = False
    next_tile_index: int = 0
    current_tile_index: int | None = None
    cumulative_unique_gain: int = 0
    tile_retry_counts: dict[str, int] = field(default_factory=dict)
    consecutive_low_yield_tiles: int = 0
    consecutive_zero_yield_tiles: int = 0
    productive_tiles: int = 0
    skipped_tiles: list[str] = field(default_factory=list)
    stop_reasons: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class RunContext:
    queries: tuple[str, ...]
    main_query: str
    started_at: datetime
    output_dir: Path


@dataclass
class BatchRunResult:
    run_context: RunContext
    per_query_outputs: list[tuple[str, Path]] = field(default_factory=list)
    failed_queries: list[str] = field(default_factory=list)
    combined_records: list[dict[str, str]] = field(default_factory=list)
    combined_output_path: Path | None = None
    email_enriched_output_path: Path | None = None


@dataclass(frozen=True)
class EmailPageCandidate:
    url: str
    anchor_text: str
    priority_score: int
    is_priority_page: bool
    discovery_index: int


@dataclass(frozen=True)
class EmailDiscovery:
    email: str
    source_url: str
    priority_level: int
    discovery_index: int


@dataclass(frozen=True)
class EmailCrawlResult:
    primary_email: str = ""
    all_emails: tuple[str, ...] = ()
    email_source_url: str = ""
    email_crawl_status: str = ""
    email_crawl_error: str = ""


def log(message: str) -> None:
    with LOG_LOCK:
        print(message, flush=True)


def human_pause(
    base: float | None = None,
    delay_range: tuple[float, float] = DISCOVERY_ACTION_DELAY_RANGE,
) -> None:
    """Sleep with light jitter to avoid machine-like pacing."""
    low, high = delay_range
    if base is None:
        delay = random.uniform(low, high)
    else:
        delay = max(low, min(high, base * random.uniform(0.8, 1.25)))
    time.sleep(delay)


def worker_pause(base: float | None = None) -> None:
    human_pause(base=base, delay_range=WORKER_ACTION_DELAY_RANGE)


def type_like_human(
    element: WebElement,
    value: str,
    delay_range: tuple[float, float] = DISCOVERY_ACTION_DELAY_RANGE,
) -> None:
    """Type slowly enough to look less robotic."""
    element.clear()
    human_pause(0.5, delay_range=delay_range)
    for character in value:
        element.send_keys(character)
        time.sleep(random.uniform(0.04, 0.14))
        if random.random() < 0.06:
            time.sleep(random.uniform(0.12, 0.28))


def normalize_space(value: str | None) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def fold_text(value: str | None) -> str:
    text = normalize_space(value).casefold()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(char for char in text if not unicodedata.combining(char))
    text = re.sub(r"[^\w\s]", " ", text)
    return normalize_space(text)


def normalize_listing_name(value: str | None) -> str:
    text = fold_text(value)
    if not text:
        return ""

    text = re.sub(r"_", " ", text)

    raw_tokens = [token for token in text.split() if token]
    filtered_tokens = [token for token in raw_tokens if token not in LISTING_NAME_STOP_WORDS]
    tokens = filtered_tokens or raw_tokens
    return " ".join(tokens)


def listing_name_similarity(expected_name: str | None, actual_name: str | None) -> float:
    expected = normalize_listing_name(expected_name)
    actual = normalize_listing_name(actual_name)
    if not expected or not actual:
        return 0.0

    if expected == actual:
        return 1.0

    if expected in actual or actual in expected:
        return 0.96

    expected_tokens = set(expected.split())
    actual_tokens = set(actual.split())
    if expected_tokens and actual_tokens and (
        expected_tokens.issubset(actual_tokens) or actual_tokens.issubset(expected_tokens)
    ):
        return 0.9

    return SequenceMatcher(None, expected, actual).ratio()


def listing_display_name(item: dict[str, str] | str) -> str:
    if isinstance(item, str):
        return item
    return normalize_space(item.get("Name") or item.get("name") or item.get("Discovery Name"))


def listing_display_url(item: dict[str, str] | str) -> str:
    if isinstance(item, str):
        return ""
    return canonicalize_listing_url(item.get("Link") or item.get("url") or item.get("Source URL"))


def listing_display_place_id(item: dict[str, str] | str) -> str:
    if isinstance(item, str):
        return ""
    return normalize_space(item.get("Place ID") or item.get("place_id") or item.get("Source Place ID"))


def is_same_listing(expected: dict[str, str] | str, actual: dict[str, str] | str) -> bool:
    expected_place_id = listing_display_place_id(expected)
    actual_place_id = listing_display_place_id(actual)
    if expected_place_id and actual_place_id and expected_place_id == actual_place_id:
        return True

    expected_url = listing_display_url(expected)
    actual_url = listing_display_url(actual)
    if expected_url and actual_url and expected_url == actual_url:
        return True

    similarity = listing_name_similarity(listing_display_name(expected), listing_display_name(actual))
    return similarity >= LISTING_NAME_SIMILARITY_THRESHOLD


def meaningful_lines(text: str | None) -> list[str]:
    lines = [normalize_space(line) for line in (text or "").splitlines()]
    return [line for line in lines if line and re.search(r"[A-Za-z0-9]", line)]


def singularize_category_token(token: str) -> str:
    text = fold_text(token)
    if text.endswith("ies") and len(text) > 3:
        return text[:-3] + "y"
    if text.endswith("es") and len(text) > 2:
        return text[:-2]
    if text.endswith("s") and len(text) > 1:
        return text[:-1]
    return text


def token_is_category_hint(token: str) -> bool:
    folded = fold_text(token)
    return folded in CATEGORY_HINT_WORDS or singularize_category_token(folded) in CATEGORY_HINT_WORDS


def sanitize_location_text(value: str | None) -> str:
    text = normalize_space(value)
    if not text:
        return ""
    text = re.sub(r"\b(with|for|open now)\b.*$", "", text, flags=re.IGNORECASE)
    return normalize_space(text.strip(" ,"))


def parse_location_parts(location_text: str | None) -> tuple[str, str, str]:
    normalized_location = sanitize_location_text(location_text)
    if not normalized_location:
        return "", "", ""

    parts = [normalize_space(part) for part in normalized_location.split(",") if normalize_space(part)]
    city = parts[0] if parts else normalized_location
    province_or_state = ""
    country_hint = ""
    if len(parts) >= 3:
        province_or_state = parts[-2]
        country_hint = parts[-1]
    elif len(parts) == 2:
        if looks_like_country_name(parts[-1]):
            country_hint = parts[-1]
        else:
            province_or_state = parts[-1]
    else:
        country_hint = infer_country_hint(city)
    return city, province_or_state, country_hint


def looks_like_location_phrase(value: str | None) -> bool:
    text = normalize_space(value)
    if not text:
        return False
    tokens = [token for token in fold_text(text).split() if token]
    if not tokens:
        return False
    return not all(token_is_category_hint(token) for token in tokens)


def extract_preposition_target(query: str) -> tuple[str, str, str]:
    normalized_query = normalize_space(query)
    if not normalized_query:
        return "", "", ""

    match = re.search(r"\b(in|near|around|at)\s+(.+)$", normalized_query, flags=re.IGNORECASE)
    if not match:
        return "", "", ""

    location_text = sanitize_location_text(match.group(2))
    topic = normalize_space(normalized_query[: match.start()].strip(" ,"))
    return topic, location_text, match.group(1).casefold()


def infer_country_hint(city: str) -> str:
    return ""


def looks_like_country_name(value: str | None) -> bool:
    text = fold_text(value)
    if not text:
        return False
    if len(text) <= 3:
        return True
    return any(
        token in text
        for token in (
            "united",
            "kingdom",
            "italy",
            "france",
            "germany",
            "spain",
            "canada",
            "states",
            "czech",
            "australia",
            "ireland",
            "portugal",
            "poland",
            "mexico",
            "brazil",
            "argentina",
            "japan",
            "india",
        )
    )


def build_city_aliases(*values: str) -> tuple[str, ...]:
    aliases: list[str] = []
    seen: set[str] = set()
    for value in values:
        normalized_value = normalize_query_phrase(value)
        if not normalized_value:
            continue
        dedupe_key = fold_text(normalized_value)
        if dedupe_key in seen:
            continue
        seen.add(dedupe_key)
        aliases.append(normalized_value)
    return tuple(aliases)


def normalized_similarity(left: str | None, right: str | None) -> float:
    normalized_left = fold_text(left)
    normalized_right = fold_text(right)
    if not normalized_left or not normalized_right:
        return 0.0
    return SequenceMatcher(None, normalized_left, normalized_right).ratio()


def phrase_token_overlap_ratio(left: str | None, right: str | None) -> float:
    left_tokens = {token for token in fold_text(left).split() if token}
    right_tokens = {token for token in fold_text(right).split() if token}
    if not left_tokens or not right_tokens:
        return 0.0
    return len(left_tokens & right_tokens) / max(1, min(len(left_tokens), len(right_tokens)))


def topic_phrase_score(value: str | None) -> float:
    normalized_value = normalize_query_phrase(value)
    tokens = [token for token in fold_text(normalized_value).split() if token]
    if not normalized_value or not tokens:
        return float("-inf")
    if len(tokens) > 4 or any(char.isdigit() for char in normalized_value):
        return float("-inf")
    if all(token in QUERY_STOP_WORDS for token in tokens):
        return float("-inf")
    if all(token in ADMINISTRATIVE_TEXT_TOKENS for token in tokens):
        return float("-inf")

    score = float(len(tokens) * 3)
    if len(tokens) == 1:
        score += 1.0
    elif len(tokens) <= 3:
        score += 2.5
    stopword_count = sum(token in QUERY_STOP_WORDS for token in tokens)
    if stopword_count:
        score -= stopword_count * 1.5
    if token_is_category_hint(tokens[-1]):
        score += 6.0
    elif any(token_is_category_hint(token) for token in tokens):
        score += 3.0
    return score


def plausible_place_phrase(value: str | None, topic: str | None = "") -> bool:
    normalized_value = sanitize_location_text(value)
    tokens = [token for token in fold_text(normalized_value).split() if token]
    if not normalized_value or not tokens:
        return False
    if len(tokens) > 3 or any(char.isdigit() for char in normalized_value):
        return False
    if any(token in QUERY_LOCATION_PREPOSITIONS for token in tokens):
        return False
    if all(token in QUERY_STOP_WORDS for token in tokens):
        return False
    if all(token in ADMINISTRATIVE_TEXT_TOKENS for token in tokens):
        return False
    if any(token_is_category_hint(token) for token in tokens):
        return False

    topic_text = normalize_query_phrase(topic)
    if topic_text:
        if fold_text(topic_text) in fold_text(normalized_value):
            return False
        if phrase_token_overlap_ratio(normalized_value, topic_text) >= 0.5:
            return False

    return True


def build_split_candidate(city_candidate: str, topic: str, parser_mode: str) -> SplitCandidate | None:
    normalized_city = sanitize_location_text(city_candidate)
    normalized_topic = normalize_query_phrase(topic)
    if not normalized_city or not normalized_topic:
        return None
    if not plausible_place_phrase(normalized_city, normalized_topic):
        return None

    topic_score = topic_phrase_score(normalized_topic)
    if topic_score == float("-inf"):
        return None

    city_validation = validate_city_candidate(normalized_city)
    location_tokens = [token for token in fold_text(normalized_city).split() if token]
    score = topic_score - (len(location_tokens) * 1.5)
    if len(location_tokens) == 1:
        score += 3.0
    if parser_mode == PARSER_MODE_STRONG:
        score += 4.0
    if city_validation.city:
        score += 10.0
    elif city_validation.suggested_city:
        score += 2.0

    topic_tokens = [token for token in fold_text(normalized_topic).split() if token]
    if len(topic_tokens) <= 2:
        topic_validation = validate_city_candidate(normalized_topic)
        if topic_validation.city and not city_validation.city:
            score -= 8.0
    return SplitCandidate(
        city_candidate=normalized_city,
        topic=normalized_topic,
        parser_mode=parser_mode,
        score=score,
    )


def choose_best_topic_location_split(tokens: list[str]) -> SplitCandidate | None:
    if len(tokens) < 2:
        return None

    best_candidate: SplitCandidate | None = None
    for split_index in range(1, len(tokens)):
        prefix_city = " ".join(tokens[:split_index])
        suffix_topic = " ".join(tokens[split_index:])
        suffix_mode = PARSER_MODE_STRONG if token_is_category_hint(tokens[-1]) else PARSER_MODE_HEURISTIC
        candidate = build_split_candidate(prefix_city, suffix_topic, suffix_mode)
        if candidate is not None and (best_candidate is None or candidate.score > best_candidate.score):
            best_candidate = candidate

        prefix_topic = " ".join(tokens[:split_index])
        suffix_city = " ".join(tokens[split_index:])
        prefix_mode = PARSER_MODE_STRONG if token_is_category_hint(tokens[0]) else PARSER_MODE_HEURISTIC
        candidate = build_split_candidate(suffix_city, prefix_topic, prefix_mode)
        if candidate is not None and (best_candidate is None or candidate.score > best_candidate.score):
            best_candidate = candidate

    return best_candidate


def extract_place_primary_name(result: dict[str, object]) -> str:
    for key in ("name", "display_name"):
        value = normalize_space(str(result.get(key) or ""))
        if value:
            return normalize_query_phrase(value.split(",")[0])
    return ""


@lru_cache(maxsize=256)
def validate_city_candidate(
    city_candidate: str,
    province_or_state: str = "",
    country_hint: str = "",
) -> CityValidationResult:
    normalized_candidate = sanitize_location_text(city_candidate)
    if not plausible_place_phrase(normalized_candidate):
        return CityValidationResult()

    folded_candidate = fold_text(normalized_candidate)
    if folded_candidate == "milan":
        return CityValidationResult(
            city="Milan",
            province_or_state=province_or_state,
            country_hint=country_hint or infer_country_hint("Milan"),
        )

    query = ", ".join(
        part for part in (normalized_candidate, province_or_state, country_hint) if normalize_space(part)
    )
    if not query:
        return CityValidationResult()

    best_suggestion = ""
    best_score = 0.0
    for result in nominatim_search(query, limit=5):
        primary_name = extract_place_primary_name(result)
        if not primary_name:
            continue
        folded_primary_name = fold_text(primary_name)
        if folded_primary_name == folded_candidate:
            return CityValidationResult(
                city=primary_name,
                province_or_state=province_or_state,
                country_hint=country_hint or infer_country_hint(primary_name),
            )
        similarity = normalized_similarity(primary_name, normalized_candidate)
        if similarity > best_score:
            best_score = similarity
            best_suggestion = primary_name

    if best_suggestion and best_score >= 0.88:
        confidence = "high" if best_score >= 0.94 else "medium"
        return CityValidationResult(
            suggested_city=best_suggestion,
            suggestion_confidence=confidence,
        )
    return CityValidationResult()


def metro_expansion_skip_reason(city: str, city_candidate: str, suggested_city: str) -> str:
    if city:
        return METRO_REASON_ENABLED
    if suggested_city and city_candidate:
        return METRO_REASON_TYPO_SUGGESTION_ONLY
    if city_candidate:
        return METRO_REASON_CITY_FAILED_VALIDATION
    return METRO_REASON_MISSING_VALID_CITY


def build_search_target(
    *,
    raw_query: str,
    topic: str = "",
    parser_mode: str = PARSER_MODE_UNRESOLVED,
    city_candidate: str = "",
    province_or_state: str = "",
    country_hint: str = "",
    location_text: str = "",
) -> SearchTarget:
    normalized_topic = normalize_query_phrase(topic)
    normalized_city_candidate = sanitize_location_text(city_candidate)
    parsed_location_text = sanitize_location_text(location_text or normalized_city_candidate)
    validation = validate_city_candidate(
        normalized_city_candidate,
        province_or_state=province_or_state,
        country_hint=country_hint,
    )
    city = validation.city
    resolved_country_hint = validation.country_hint or country_hint
    discovery_query = raw_query
    if normalized_topic and city:
        discovery_query = normalize_space(f"{normalized_topic} in {city}")
        if province_or_state:
            discovery_query = normalize_space(f"{discovery_query}, {province_or_state}")
        if resolved_country_hint:
            discovery_query = normalize_space(f"{discovery_query}, {resolved_country_hint}")

    parser_quality = "strong" if parser_mode == PARSER_MODE_STRONG else "weak"
    return SearchTarget(
        raw_query=raw_query,
        discovery_query=normalize_space(discovery_query),
        topic=normalized_topic,
        city=city,
        city_candidate=normalized_city_candidate,
        province_or_state=province_or_state,
        country_hint=resolved_country_hint,
        location_text=parsed_location_text,
        city_aliases=build_city_aliases(city, parsed_location_text if city else ""),
        parser_quality=parser_quality,
        parser_mode=parser_mode,
        suggested_city=validation.suggested_city,
        suggestion_confidence=validation.suggestion_confidence,
        metro_expansion_reason=metro_expansion_skip_reason(
            city,
            normalized_city_candidate,
            validation.suggested_city,
        ),
        frontier_mode=FRONTIER_MODE_RAW_ONLY,
    )


def parse_search_target(query: str) -> SearchTarget:
    raw_query = normalize_space(query)
    if not raw_query:
        return SearchTarget(
            raw_query="",
            discovery_query="",
            parser_quality="manual",
            parser_mode=PARSER_MODE_MANUAL,
            metro_expansion_reason=METRO_REASON_MANUAL_ONLY,
            frontier_mode=FRONTIER_MODE_RAW_ONLY,
        )

    return SearchTarget(
        raw_query=raw_query,
        discovery_query=raw_query,
        parser_quality="manual",
        parser_mode=PARSER_MODE_MANUAL,
        metro_expansion_reason=METRO_REASON_MANUAL_ONLY,
        frontier_mode=FRONTIER_MODE_RAW_ONLY,
    )


def canonicalize_listing_url(url: str | None) -> str:
    raw_url = normalize_space(url)
    if not raw_url:
        return ""

    parsed = urlsplit(raw_url)
    cleaned_path = parsed.path.rstrip("/")
    return urlunsplit((parsed.scheme, parsed.netloc, cleaned_path, "", ""))


def wait_for_any(
    driver: webdriver.Chrome,
    locators: Iterable[tuple[str, str]],
    timeout: int = 20,
    state: str = "visible",
) -> WebElement:
    """Try several selectors because Maps changes markup often."""
    deadline = time.time() + timeout
    last_error: Exception | None = None

    condition_factory = {
        "visible": EC.visibility_of_element_located,
        "clickable": EC.element_to_be_clickable,
        "present": EC.presence_of_element_located,
    }
    condition = condition_factory[state]

    while time.time() < deadline:
        remaining = max(1, int(deadline - time.time()))
        for locator in locators:
            try:
                return WebDriverWait(
                    driver,
                    min(4, remaining),
                    poll_frequency=0.3,
                    ignored_exceptions=(StaleElementReferenceException,),
                ).until(condition(locator))
            except TimeoutException as exc:
                last_error = exc
            except StaleElementReferenceException as exc:
                last_error = exc
        time.sleep(0.2)

    raise TimeoutException(f"Could not find element using locators: {list(locators)}") from last_error


def wait_for_results_feed(driver: webdriver.Chrome, timeout: int = 20) -> WebElement:
    return wait_for_any(driver, RESULTS_FEED_LOCATORS, timeout=timeout, state="visible")


def wait_for_map_viewport(driver: webdriver.Chrome, timeout: int = 20) -> WebElement:
    return wait_for_any(driver, MAP_VIEWPORT_LOCATORS, timeout=timeout, state="visible")


def is_place_detail_url(url: str | None) -> bool:
    return "/place/" in normalize_space(url)


def find_visible_element(
    driver: webdriver.Chrome,
    locators: Iterable[tuple[str, str]],
    require_text: bool = False,
) -> WebElement | None:
    for by, value in locators:
        for element in driver.find_elements(by, value):
            try:
                if not element.is_displayed():
                    continue

                if require_text and not normalize_space(element.text):
                    continue

                return element
            except StaleElementReferenceException:
                continue

    return None


def find_visible_detail_heading(driver: webdriver.Chrome) -> WebElement | None:
    return find_visible_element(driver, DETAIL_HEADING_LOCATORS, require_text=True)


def wait_for_detail_panel(driver: webdriver.Chrome, timeout: int = 10) -> bool:
    deadline = time.time() + timeout

    while time.time() < deadline:
        if is_place_detail_url(driver.current_url):
            return True

        if find_visible_detail_heading(driver) is not None:
            return True

        time.sleep(0.25)

    return False


def detail_panel_is_open(driver: webdriver.Chrome) -> bool:
    if is_place_detail_url(driver.current_url):
        return True

    if find_visible_detail_heading(driver) is not None:
        return True

    return find_visible_element(driver, DETAIL_BACK_BUTTON_LOCATORS) is not None


def wait_for_detail_panel_to_close(driver: webdriver.Chrome, timeout: int = 10) -> bool:
    deadline = time.time() + timeout

    while time.time() < deadline:
        if not detail_panel_is_open(driver):
            return True
        time.sleep(0.25)

    return False


def init_driver() -> webdriver.Chrome:
    chrome_binary = ensure_runtime_preflight()
    options = webdriver.ChromeOptions()
    options.binary_location = chrome_binary
    options.add_argument(f"--window-size={WINDOW_SIZE[0]},{WINDOW_SIZE[1]}")
    options.add_argument("--lang=en-US")
    options.add_argument(f"--user-agent={ENGLISH_DESKTOP_USER_AGENT}")
    options.add_argument("--incognito")
    options.add_argument("--disable-notifications")
    options.add_argument("--disable-blink-features=AutomationControlled")
    remote_debug_port = normalize_space(os.getenv("GMAPS_REMOTE_DEBUG_PORT", ""))
    if remote_debug_port:
        options.add_argument(f"--remote-debugging-port={remote_debug_port}")
    options.add_experimental_option("prefs", {"intl.accept_languages": "en,en_US"})
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)

    service = Service(CHROMEDRIVER_PATH) if CHROMEDRIVER_PATH else Service()
    driver = webdriver.Chrome(service=service, options=options)
    driver.set_page_load_timeout(60)
    try:
        driver.execute_cdp_cmd(
            "Page.addScriptToEvaluateOnNewDocument",
            {
                "source": """
                    Object.defineProperty(navigator, 'webdriver', {
                        get: () => undefined
                    });
                """
            },
        )
    except WebDriverException:
        pass
    return driver


def create_discovery_driver() -> webdriver.Chrome:
    return init_driver()


def dismiss_consent_if_present(driver: webdriver.Chrome) -> None:
    consent_buttons = [
        (By.XPATH, "//button[normalize-space()='Reject all']"),
        (By.XPATH, "//button[normalize-space()='Accept all']"),
    ]

    try:
        button = wait_for_any(driver, consent_buttons, timeout=8, state="clickable")
        human_pause(0.8)
        button.click()
        human_pause(1.2)
    except (TimeoutException, WebDriverException):
        return


def search_maps(driver: webdriver.Chrome, query: str) -> str:
    driver.get(MAPS_URL)
    dismiss_consent_if_present(driver)
    human_pause()

    search_box = wait_for_any(driver, SEARCH_BOX_LOCATORS, timeout=25, state="clickable")
    type_like_human(search_box, query)
    human_pause(0.7)
    search_box.send_keys(Keys.ENTER)
    human_pause(0.8)

    wait_for_results_feed(driver, timeout=30)
    search_results_url = driver.current_url
    setattr(driver, "_maps_results_url", search_results_url)
    return search_results_url


def build_listing_search_query(listing: dict[str, str]) -> str:
    name = normalize_space(listing.get("name") or listing.get("Discovery Name"))
    city = normalize_space(listing.get("search_city"))

    parts = [name] if name else []
    if city and fold_text(city) not in fold_text(name):
        parts.append(city)
    return normalize_space(" ".join(parts))


def normalize_query_phrase(value: str | None) -> str:
    return normalize_space(value).strip(" ,")


def normalize_llm_phrase(value: str | None) -> str:
    text = normalize_query_phrase(value)
    if not text:
        return ""
    text = re.sub(r"^[\"'`]+|[\"'`]+$", "", text)
    return normalize_space(text)


def results_dir() -> Path:
    path = OUTPUT_DIR_OVERRIDE or Path(__file__).resolve().with_name(RESULTS_DIR_NAME)
    path.mkdir(parents=True, exist_ok=True)
    return path


def runtime_setup_script_path() -> Path:
    return Path(__file__).resolve().parent / "scripts" / "setup_wsl_ubuntu_24_04.sh"


def is_wsl_runtime() -> bool:
    if os.name != "posix":
        return False

    for probe in (Path("/proc/version"), Path("/proc/sys/kernel/osrelease")):
        try:
            if "microsoft" in probe.read_text(encoding="utf-8", errors="ignore").casefold():
                return True
        except OSError:
            continue
    return False


def find_chrome_binary() -> str:
    for candidate in CHROME_BINARY_CANDIDATES:
        resolved = shutil.which(candidate)
        if resolved:
            return resolved
    return ""


def ensure_runtime_preflight() -> str:
    if not SELENIUM_AVAILABLE:
        raise RuntimeError(
            "Selenium is not installed. Run `pip install -r requirements.txt` before starting the scraper."
        )

    chrome_binary = find_chrome_binary()
    if chrome_binary:
        return chrome_binary

    setup_script = runtime_setup_script_path()
    if is_wsl_runtime():
        raise RuntimeError(
            "Google Chrome stable is not available on PATH inside WSL. "
            "Install it with `scripts/setup_wsl_ubuntu_24_04.sh` or follow the same steps manually, "
            "then rerun `python main.py`."
        )

    raise RuntimeError(
        "Google Chrome was not found on PATH. The supported runtime is Ubuntu 24.04 on WSL. "
        f"Use `{setup_script.as_posix()}` from WSL to install Chrome and the required libraries."
    )


def build_query_slug(query: str) -> str:
    slug_source = re.sub(r"\b(in|near|around|at)\b", " ", fold_text(query), flags=re.IGNORECASE)
    return re.sub(r"_+", "_", slug_source.replace(" ", "_")).strip("_") or "google_maps_results"


def selected_manual_queries() -> list[str]:
    selected_queries: list[str] = []
    for query in MANUAL_SEARCH_QUERIES:
        normalized_query = normalize_space(query)
        if normalized_query:
            selected_queries.append(normalized_query)
    return selected_queries


def read_queries_file(path: Path) -> list[str]:
    queries: list[str] = []
    for line in path.read_text(encoding="utf-8").splitlines():
        stripped = normalize_space(line)
        if stripped and not stripped.startswith("#"):
            queries.append(stripped)
    return queries


def select_queries_for_run(
    cli_queries: Iterable[str] | None = None,
    queries_file: Path | None = None,
) -> list[str]:
    selected_queries: list[str] = []
    if queries_file is not None:
        selected_queries.extend(read_queries_file(queries_file))

    for query in cli_queries or []:
        normalized_query = normalize_space(query)
        if normalized_query:
            selected_queries.append(normalized_query)

    if not selected_queries:
        raise ValueError("Pass at least one search with --query or provide a --queries-file.")
    return selected_queries


def build_run_folder_name(main_query: str, now: datetime | None = None) -> str:
    timestamp = now or datetime.now()
    return f"{build_query_slug(main_query)}_{timestamp.strftime('%Y-%m-%d_%H-%M-%S')}"


def create_run_context(queries: list[str], now: datetime | None = None) -> RunContext:
    if not queries:
        raise ValueError("At least one query is required to create a run context.")

    started_at = now or datetime.now()
    output_dir = results_dir() / build_run_folder_name(queries[0], now=started_at)
    output_dir.mkdir(parents=True, exist_ok=True)
    return RunContext(
        queries=tuple(queries),
        main_query=queries[0],
        started_at=started_at,
        output_dir=output_dir,
    )


def resolve_output_dir(run_context: RunContext | None = None) -> Path:
    return run_context.output_dir if run_context is not None else results_dir()


def build_output_file_path(
    query: str,
    *,
    suffix: str,
    extension: str,
    run_context: RunContext | None = None,
    now: datetime | None = None,
) -> Path:
    output_dir = resolve_output_dir(run_context)
    timestamp = now or (run_context.started_at if run_context is not None else datetime.now())
    query_slug = build_query_slug(query)
    date_part = timestamp.strftime("%Y-%m-%d")
    base_name = f"{query_slug}_{date_part}"
    if suffix:
        base_name = f"{base_name}_{suffix}"

    output_path = output_dir / f"{base_name}.{extension}"
    if output_path.exists():
        time_part = timestamp.strftime("%H-%M-%S")
        output_path = output_dir / f"{base_name}_{time_part}.{extension}"
        duplicate_index = 1
        while output_path.exists():
            output_path = output_dir / f"{base_name}_{time_part}_{duplicate_index}.{extension}"
            duplicate_index += 1
    return output_path


def build_phase1_checkpoint_path(query: str, run_context: RunContext | None = None) -> Path:
    return build_output_file_path(
        query,
        suffix="phase1_checkpoint",
        extension="json",
        run_context=run_context,
    )


def build_phase3_output_path(query: str, run_context: RunContext | None = None, now: datetime | None = None) -> Path:
    return build_output_file_path(
        query,
        suffix="with_emails",
        extension="xlsx",
        run_context=run_context,
        now=now,
    )


def read_limited_response_bytes(response, max_bytes: int = LOCALITY_HTTP_MAX_BYTES) -> bytes:
    chunks: list[bytes] = []
    total_bytes = 0

    while True:
        chunk = response.read(min(LOCALITY_HTTP_READ_CHUNK_SIZE, max_bytes - total_bytes))
        if not chunk:
            break
        chunks.append(chunk)
        total_bytes += len(chunk)
        if total_bytes >= max_bytes:
            break

    return b"".join(chunks)


def fetch_url_text(url: str, timeout: int = LOCALITY_SEARCH_TIMEOUT) -> str:
    request = Request(
        url,
        headers={
            "User-Agent": ENGLISH_DESKTOP_USER_AGENT,
            "Accept-Language": "en-US,en;q=0.9",
        },
    )
    with urlopen(request, timeout=timeout) as response:
        charset = response.headers.get_content_charset() or "utf-8"
        return read_limited_response_bytes(response).decode(charset, errors="replace")


def strip_html_to_text(raw_html: str) -> str:
    text = re.sub(r"(?is)<script[^>]*>.*?</script>", " ", raw_html)
    text = re.sub(r"(?is)<style[^>]*>.*?</style>", " ", text)
    text = re.sub(r"(?is)<!--.*?-->", " ", text)
    text = re.sub(r"(?i)<br\s*/?>", "\n", text)
    text = re.sub(r"(?i)</(?:p|div|li|tr|td|th|section|article|h[1-6])>", "\n", text)
    text = re.sub(r"(?s)<[^>]+>", " ", text)
    text = html.unescape(text)
    text = text.replace("\xa0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{2,}", "\n", text)
    return "\n".join(normalize_space(line) for line in text.replace("\r", "\n").splitlines() if normalize_space(line))


class AnchorLinkHTMLParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.links: list[tuple[str, str]] = []
        self._href: str | None = None
        self._text_chunks: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag.casefold() != "a":
            return
        if self._href is not None:
            self._flush_link()
        attributes = {key.casefold(): value or "" for key, value in attrs}
        self._href = normalize_space(attributes.get("href", ""))
        self._text_chunks = []

    def handle_data(self, data: str) -> None:
        if self._href is not None and data:
            self._text_chunks.append(data)

    def handle_endtag(self, tag: str) -> None:
        if tag.casefold() == "a" and self._href is not None:
            self._flush_link()

    def close(self) -> None:
        super().close()
        if self._href is not None:
            self._flush_link()

    def _flush_link(self) -> None:
        if self._href is None:
            return
        href = normalize_space(html.unescape(self._href))
        text = normalize_space(html.unescape("".join(self._text_chunks)))
        if href:
            self.links.append((href, text))
        self._href = None
        self._text_chunks = []


def parse_html_anchor_links(raw_html: str) -> list[tuple[str, str]]:
    parser = AnchorLinkHTMLParser()
    parser.feed(raw_html or "")
    parser.close()
    return parser.links


def normalize_website_url(url: str | None) -> str:
    raw_url = normalize_space(html.unescape(url or ""))
    if not raw_url:
        return ""

    if raw_url.startswith("//"):
        raw_url = f"https:{raw_url}"
    elif "://" not in raw_url:
        raw_url = f"https://{raw_url.lstrip('/')}"

    parsed = urlsplit(raw_url)
    scheme = parsed.scheme.casefold()
    if scheme not in {"http", "https"}:
        return ""

    netloc = normalize_space(parsed.netloc or parsed.path)
    path = parsed.path if parsed.netloc else "/"
    if not netloc:
        return ""

    return urlunsplit((scheme, netloc, path or "/", parsed.query, ""))


def normalize_url_host(url: str) -> str:
    host = normalize_space(urlsplit(url).netloc).casefold()
    host = host.split("@", 1)[-1]
    host = host.split(":", 1)[0]
    return host.removeprefix("www.")


def registrable_domain_key(host: str) -> str:
    labels = [normalize_space(label).casefold() for label in host.split(".") if normalize_space(label)]
    if len(labels) <= 2:
        return ".".join(labels)
    if len(labels[-1]) == 2 and labels[-2] in COMMON_SECOND_LEVEL_TLDS:
        return ".".join(labels[-3:])
    return ".".join(labels[-2:])


def urls_share_domain(base_url: str, candidate_url: str) -> bool:
    base_domain = registrable_domain_key(normalize_url_host(base_url))
    candidate_domain = registrable_domain_key(normalize_url_host(candidate_url))
    return bool(base_domain and candidate_domain and base_domain == candidate_domain)


def email_link_is_map_url(url: str) -> bool:
    parsed = urlsplit(url)
    host = normalize_url_host(url)
    path = normalize_space(parsed.path).casefold()
    if host == "maps.apple.com":
        return True
    return "google." in host and path.startswith("/maps")


def email_link_is_skipped_domain(url: str) -> bool:
    host = normalize_url_host(url)
    return any(host == blocked or host.endswith(f".{blocked}") for blocked in EMAIL_SKIPPED_DOMAINS)


def email_link_is_download(url: str) -> bool:
    path = normalize_space(urlsplit(url).path).casefold()
    return Path(path).suffix.casefold() in EMAIL_SKIPPED_FILE_EXTENSIONS


def should_skip_email_candidate_link(base_url: str, url: str) -> bool:
    normalized_url = normalize_website_url(url)
    if not normalized_url:
        return True
    if email_link_is_skipped_domain(normalized_url) or email_link_is_map_url(normalized_url) or email_link_is_download(normalized_url):
        return True
    if not urls_share_domain(base_url, normalized_url):
        return True
    return False


def email_candidate_priority_score(url: str, anchor_text: str) -> int:
    parsed = urlsplit(url)
    context = fold_text(" ".join(part for part in (parsed.path, parsed.query, anchor_text) if normalize_space(part)))
    return sum(weight for hint, weight in EMAIL_PRIORITY_HINT_SCORES.items() if hint in context)


def email_page_path_depth(url: str) -> int:
    path = normalize_space(urlsplit(url).path)
    return len([segment for segment in path.split("/") if normalize_space(segment)])


def rank_same_domain_candidate_pages(
    base_url: str,
    raw_html: str,
    *,
    max_pages: int = EMAIL_CRAWL_PAGE_LIMIT - 1,
) -> list[EmailPageCandidate]:
    if max_pages <= 0:
        return []

    ranked_candidates: list[EmailPageCandidate] = []
    seen_urls = {normalize_website_url(base_url)}

    for discovery_index, (href, anchor_text) in enumerate(parse_html_anchor_links(raw_html), start=1):
        normalized_href = normalize_space(href)
        if not normalized_href or normalized_href.startswith("#"):
            continue
        candidate_url = normalize_website_url(urljoin(base_url, normalized_href))
        if not candidate_url or candidate_url in seen_urls:
            continue
        if should_skip_email_candidate_link(base_url, candidate_url):
            continue

        priority_score = email_candidate_priority_score(candidate_url, anchor_text)
        ranked_candidates.append(
            EmailPageCandidate(
                url=candidate_url,
                anchor_text=anchor_text,
                priority_score=priority_score,
                is_priority_page=priority_score > 0,
                discovery_index=discovery_index,
            )
        )
        seen_urls.add(candidate_url)

    ranked_candidates.sort(
        key=lambda item: (
            0 if item.is_priority_page else 1,
            -item.priority_score,
            email_page_path_depth(item.url),
            len(item.url),
            item.discovery_index,
        )
    )
    return ranked_candidates[:max_pages]


def normalize_email_value(value: str) -> str:
    email_value = normalize_space(value).strip(".,;:<>[](){}\"'")
    if not email_value or email_value.count("@") != 1:
        return ""
    email_value = email_value.casefold()
    if not EMAIL_REGEX.fullmatch(email_value):
        return ""
    return email_value


def normalize_obfuscated_email_text(text: str) -> str:
    normalized_text = html.unescape(text or "")
    normalized_text = re.sub(
        r"(?i)([a-z0-9._%+\-]+)\s*(?:\(\s*at\s*\)|\[\s*at\s*\]|\bat\b)\s*",
        r"\1@",
        normalized_text,
    )
    normalized_text = re.sub(
        r"(?i)([a-z0-9\-]+)\s*(?:\(\s*dot\s*\)|\[\s*dot\s*\]|\bdot\b)\s*",
        r"\1.",
        normalized_text,
    )
    return normalized_text


def extract_emails_from_text(text: str) -> list[str]:
    matches: list[str] = []
    seen: set[str] = set()

    def add_matches(candidate_text: str) -> None:
        for match in EMAIL_REGEX.finditer(candidate_text):
            email_value = normalize_email_value(match.group(0))
            if not email_value or email_value in seen:
                continue
            seen.add(email_value)
            matches.append(email_value)

    add_matches(text or "")
    add_matches(normalize_obfuscated_email_text(text or ""))
    return matches


def extract_emails_from_html(raw_html: str) -> list[str]:
    emails: list[str] = []
    seen: set[str] = set()

    def add_email(email_value: str) -> None:
        normalized_email = normalize_email_value(email_value)
        if not normalized_email or normalized_email in seen:
            return
        seen.add(normalized_email)
        emails.append(normalized_email)

    for email_value in extract_emails_from_text(strip_html_to_text(raw_html)):
        add_email(email_value)

    for href, _ in parse_html_anchor_links(raw_html):
        if not href.casefold().startswith("mailto:"):
            continue
        mailto_target = href.split("?", 1)[0][7:]
        for part in re.split(r"[;,]", html.unescape(mailto_target)):
            add_email(part)

    return emails


def email_local_part_is_generic(email_value: str) -> bool:
    local_part = email_value.split("@", 1)[0].casefold()
    normalized_local_part = re.sub(r"[^a-z0-9]+", "", local_part)
    return normalized_local_part in EMAIL_GENERIC_LOCAL_PARTS


def rank_email_discoveries(discoveries: list[EmailDiscovery]) -> list[EmailDiscovery]:
    unique_discoveries: list[EmailDiscovery] = []
    seen_emails: set[str] = set()
    for discovery in discoveries:
        if discovery.email in seen_emails:
            continue
        seen_emails.add(discovery.email)
        unique_discoveries.append(discovery)

    ranked_discoveries: list[EmailDiscovery] = []
    for priority_level in sorted({item.priority_level for item in unique_discoveries}):
        bucket = [item for item in unique_discoveries if item.priority_level == priority_level]
        if len(bucket) > 1:
            non_generic = [item for item in bucket if not email_local_part_is_generic(item.email)]
            generic = [item for item in bucket if email_local_part_is_generic(item.email)]
            bucket = non_generic + generic
        ranked_discoveries.extend(bucket)
    return ranked_discoveries


def build_email_crawl_result(
    discoveries: list[EmailDiscovery],
    *,
    crawl_status: str,
    crawl_error: str = "",
) -> EmailCrawlResult:
    ranked_discoveries = rank_email_discoveries(discoveries)
    primary_discovery = ranked_discoveries[0] if ranked_discoveries else None
    return EmailCrawlResult(
        primary_email=primary_discovery.email if primary_discovery else "",
        all_emails=tuple(item.email for item in ranked_discoveries),
        email_source_url=primary_discovery.source_url if primary_discovery else "",
        email_crawl_status=crawl_status,
        email_crawl_error=normalize_space(crawl_error),
    )


def format_email_crawl_error(exc: Exception) -> str:
    return normalize_space(f"{type(exc).__name__}: {exc}")


def fetch_html_page(url: str, timeout: int = EMAIL_CRAWL_TIMEOUT) -> tuple[str, str]:
    request = Request(
        url,
        headers={
            "User-Agent": ENGLISH_DESKTOP_USER_AGENT,
            "Accept-Language": "en-US,en;q=0.9",
        },
    )
    with urlopen(request, timeout=timeout) as response:
        final_url = normalize_website_url(response.geturl())
        content_type = normalize_space(response.headers.get_content_type())
        if content_type and "html" not in content_type:
            raise ValueError(f"non-html content: {content_type}")
        charset = response.headers.get_content_charset() or "utf-8"
        raw_html = read_limited_response_bytes(response).decode(charset, errors="replace")
        return final_url, raw_html


def crawl_website_for_emails(
    website: str,
    *,
    fetch_page: Callable[[str, int], tuple[str, str]] = fetch_html_page,
    page_limit: int = EMAIL_CRAWL_PAGE_LIMIT,
    timeout: int = EMAIL_CRAWL_TIMEOUT,
) -> EmailCrawlResult:
    normalized_website = normalize_website_url(website)
    if not normalized_website:
        return build_email_crawl_result([], crawl_status="missing_website")
    if email_link_is_skipped_domain(normalized_website) or email_link_is_map_url(normalized_website) or email_link_is_download(normalized_website):
        return build_email_crawl_result(
            [],
            crawl_status="unsupported_website",
            crawl_error=f"unsupported website url: {normalized_website}",
        )

    try:
        homepage_url, homepage_html = fetch_page(normalized_website, timeout=timeout)
    except (HTTPError, URLError, TimeoutError, socket.timeout, ssl.SSLError, IncompleteRead, OSError, ValueError) as exc:
        return build_email_crawl_result([], crawl_status="fetch_failed", crawl_error=format_email_crawl_error(exc))

    homepage_url = normalize_website_url(homepage_url)
    if not homepage_url or should_skip_email_candidate_link(normalized_website, homepage_url):
        redirected_target = homepage_url or "blank"
        return build_email_crawl_result(
            [],
            crawl_status="unusable_redirect",
            crawl_error=f"redirected to unusable destination: {redirected_target}",
        )

    pages_to_visit: list[tuple[int, str, str | None]] = [(1, homepage_url, homepage_html)]
    candidate_pages = rank_same_domain_candidate_pages(
        homepage_url,
        homepage_html,
        max_pages=max(0, page_limit - 1),
    )
    pages_to_visit.extend(
        (
            0 if candidate.is_priority_page else 2,
            candidate.url,
            None,
        )
        for candidate in candidate_pages
    )

    discoveries: list[EmailDiscovery] = []
    crawl_errors: list[str] = []

    for priority_level, page_url, page_html in pages_to_visit[: max(1, page_limit)]:
        current_url = page_url
        current_html = page_html
        if current_html is None:
            try:
                current_url, current_html = fetch_page(page_url, timeout=timeout)
            except (HTTPError, URLError, TimeoutError, socket.timeout, ssl.SSLError, IncompleteRead, OSError, ValueError) as exc:
                crawl_errors.append(f"{page_url}: {format_email_crawl_error(exc)}")
                continue
            current_url = normalize_website_url(current_url)
            if not current_url or should_skip_email_candidate_link(homepage_url, current_url):
                redirected_target = current_url or "blank"
                crawl_errors.append(f"{page_url}: redirected to unusable destination: {redirected_target}")
                continue

        for email_value in extract_emails_from_html(current_html or ""):
            discoveries.append(
                EmailDiscovery(
                    email=email_value,
                    source_url=current_url,
                    priority_level=priority_level,
                    discovery_index=len(discoveries),
                )
            )

    unique_errors: list[str] = []
    seen_errors: set[str] = set()
    for error in crawl_errors:
        normalized_error = normalize_space(error)
        if not normalized_error or normalized_error in seen_errors:
            continue
        seen_errors.add(normalized_error)
        unique_errors.append(normalized_error)

    return build_email_crawl_result(
        discoveries,
        crawl_status="partial" if unique_errors else "ok",
        crawl_error=" | ".join(unique_errors),
    )


def decode_search_result_url(raw_url: str) -> str:
    normalized_url = normalize_space(html.unescape(raw_url))
    if not normalized_url:
        return ""

    parsed = urlsplit(normalized_url)
    if "duckduckgo.com" in parsed.netloc:
        query = parse_qs(parsed.query)
        uddg = normalize_space(unquote(query.get("uddg", [""])[0]))
        if uddg:
            return uddg
    return normalized_url


def parse_duckduckgo_results(raw_html: str) -> list[dict[str, str]]:
    results: list[dict[str, str]] = []
    pattern = re.compile(
        r'<a[^>]+class="[^"]*result__a[^"]*"[^>]+href="(?P<href>[^"]+)"[^>]*>(?P<title>.*?)</a>'
        r'.{0,1600}?'
        r'(?:<a[^>]+class="[^"]*result__snippet[^"]*"[^>]*>(?P<snippet_link>.*?)</a>|'
        r'<div[^>]+class="[^"]*result__snippet[^"]*"[^>]*>(?P<snippet_div>.*?)</div>)',
        flags=re.IGNORECASE | re.DOTALL,
    )
    for match in pattern.finditer(raw_html):
        href = decode_search_result_url(match.group("href") or "")
        title = strip_html_to_text(match.group("title") or "")
        snippet = strip_html_to_text(match.group("snippet_link") or match.group("snippet_div") or "")
        if href and title:
            results.append({"url": href, "title": title, "snippet": snippet})
    return results


def search_web(query: str, max_results: int = LOCALITY_SNIPPET_LIMIT) -> list[dict[str, str]]:
    search_url = f"https://html.duckduckgo.com/html/?q={quote_plus(query)}"
    try:
        raw_html = fetch_url_text(search_url, timeout=SEARCH_WEB_TIMEOUT)
    except (HTTPError, URLError, TimeoutError, ValueError, OSError, socket.timeout, IncompleteRead, ssl.SSLError):
        return []
    return parse_duckduckgo_results(raw_html)[:max_results]


def extract_pre_code_blocks(raw_html: str) -> list[str]:
    blocks: list[str] = []
    seen: set[str] = set()
    for match in HTML_PRE_CODE_REGEX.finditer(raw_html or ""):
        block_html = match.group("pre") or match.group("code") or ""
        block_text = strip_html_to_text(html.unescape(block_html))
        if not block_text:
            continue
        dedupe_key = fold_text(block_text)
        if dedupe_key in seen:
            continue
        seen.add(dedupe_key)
        blocks.append(block_text)
    return blocks


def locality_taxonomy_spec_map() -> dict[str, dict[str, object]]:
    return {str(item["family"]): item for item in LOCALITY_TAXONOMY_SPECS}


def detect_locality_taxonomy_hint(*values: str) -> str:
    for value in values:
        folded_value = fold_text(value)
        if not folded_value:
            continue
        for alias, family in LOCALITY_TAXONOMY_HINTS.items():
            if alias in folded_value:
                return family
    return ""


def locality_context_has_explicit_neighborhood_evidence(*values: str) -> bool:
    for value in values:
        folded_value = fold_text(value)
        if folded_value and NEIGHBORHOOD_CONTEXT_PATTERN.search(folded_value):
            return True
    return False


def romance_locality_prompt_enabled(search_target: SearchTarget) -> bool:
    country_token = fold_text(search_target.country_hint)
    if country_token in ROMANCE_LANGUAGE_COUNTRIES:
        return True
    city_value = normalize_query_phrase(search_target.city)
    if any(char in city_value for char in "àáâãäåçèéêëìíîïñòóôõöùúûüýÿ"):
        return True
    city_folded = fold_text(city_value)
    if re.search(r"\b(?:saint|santa|porto|villa|san)\b", city_folded):
        return True
    return False


def localized_prompt_prepositions(search_target: SearchTarget) -> tuple[str, ...]:
    country_token = fold_text(search_target.country_hint)
    if country_token in ROMANCE_PROMPT_PREPOSITIONS:
        return ROMANCE_PROMPT_PREPOSITIONS[country_token]
    return ("di", "de")


def build_locality_prompt_cascade(search_target: SearchTarget) -> list[str]:
    city = normalize_query_phrase(search_target.city)
    if not city:
        return []

    taxonomy_hint = detect_locality_taxonomy_hint(
        search_target.raw_query,
        search_target.discovery_query,
        search_target.topic,
    )
    ordered_families = list(LOCALITY_PROMPT_FAMILY_ORDER)
    if taxonomy_hint:
        if taxonomy_hint in ordered_families:
            ordered_families.remove(taxonomy_hint)
        ordered_families.insert(0, taxonomy_hint)

    specs = locality_taxonomy_spec_map()
    prompts: list[str] = []
    seen: set[str] = set()

    def add_prompt(prompt: str) -> None:
        normalized_prompt = normalize_space(prompt)
        dedupe_key = fold_text(normalized_prompt)
        if not normalized_prompt or dedupe_key in seen:
            return
        seen.add(dedupe_key)
        prompts.append(normalized_prompt)

    for family in ordered_families:
        spec = specs.get(family)
        if spec is None:
            continue
        plural = str(spec["plural"])
        add_prompt(f"list of {city} {plural} python array list")
        add_prompt(f"{city} {plural} python array list")

    if romance_locality_prompt_enabled(search_target):
        localized_families = [family for family in ordered_families if specs.get(family, {}).get("local_terms")]
        for family in ("arrondissement", "quartiere"):
            if specs.get(family, {}).get("local_terms") and family not in localized_families:
                localized_families.append(family)
        for preposition in localized_prompt_prepositions(search_target):
            for family in localized_families:
                spec = specs.get(family)
                if spec is None:
                    continue
                for local_term in spec.get("local_terms", ()):
                    add_prompt(f"{local_term} {preposition} {city} python array list")

    return prompts


def locality_name_looks_like_postal_code(value: str) -> bool:
    normalized_value = normalize_query_phrase(value)
    return bool(LOCALITY_POSTAL_CODE_PATTERN.fullmatch(normalized_value))


def locality_name_looks_like_admin_wrapper(value: str) -> bool:
    normalized_value = normalize_query_phrase(value)
    return bool(LOCALITY_ADMIN_WRAPPER_PATTERN.match(normalized_value))


def locality_name_looks_like_utility_text(value: str) -> bool:
    folded_value = fold_text(value)
    if not folded_value:
        return False
    if folded_value in LOCALITY_EXACT_DENYLIST:
        return True
    if any(phrase in folded_value for phrase in LOCALITY_UTILITY_PHRASES):
        return True
    if folded_value.startswith(("note ", "comment ", "heading ")):
        return True
    if value.strip().startswith(("#", "//")) or value.strip().endswith(":"):
        return True
    return False


def locality_name_looks_like_variable_name(value: str) -> bool:
    normalized_value = normalize_query_phrase(value)
    if not LOCALITY_VARIABLE_NAME_PATTERN.fullmatch(normalized_value):
        return False
    return "_" in normalized_value or normalized_value.casefold() in LOCALITY_META_REJECT_TOKENS


def locality_token_has_place_name_shape(token: str) -> bool:
    stripped_token = token.strip("()[]{}'`.,-")
    if not stripped_token:
        return False

    folded_token = fold_text(stripped_token)
    if folded_token in LOCALITY_CASE_CONNECTOR_TOKENS:
        return True

    first_alpha = next((char for char in stripped_token if char.isalpha()), "")
    if not first_alpha:
        return False
    return first_alpha.isupper()


def locality_name_has_title_like_format(value: str) -> bool:
    normalized_value = normalize_query_phrase(value)
    if not normalized_value:
        return False

    tokens = [token for token in normalized_value.split() if token]
    if not tokens:
        return False
    return all(locality_token_has_place_name_shape(token) for token in tokens)


def locality_name_looks_like_sentence_fragment(value: str) -> bool:
    tokens = [token for token in fold_text(value).split() if token]
    if not tokens:
        return False
    if len(tokens) >= 3 and any(token in LOCALITY_SENTENCE_REJECT_TOKENS for token in tokens):
        return True
    return any(token in LOCALITY_IMPERATIVE_REJECT_TOKENS for token in tokens)


def locality_name_has_markup_or_numbering(value: str) -> bool:
    normalized_value = normalize_query_phrase(value)
    if not normalized_value:
        return False
    if LOCALITY_MARKUP_PATTERN.search(normalized_value):
        return True
    return any(char.isdigit() for char in normalized_value)


def locality_name_looks_like_place_phrase(value: str, topic: str = "") -> bool:
    normalized_value = normalize_query_phrase(value)
    tokens = [token for token in fold_text(normalized_value).split() if token]
    if not normalized_value or not tokens:
        return False
    if any(token in QUERY_LOCATION_PREPOSITIONS for token in tokens):
        return False
    if all(token in QUERY_STOP_WORDS for token in tokens):
        return False
    if all(token in ADMINISTRATIVE_TEXT_TOKENS for token in tokens):
        return False
    if any(token_is_category_hint(token) for token in tokens):
        return False

    topic_text = normalize_query_phrase(topic)
    if topic_text:
        if fold_text(topic_text) in fold_text(normalized_value):
            return False
        if phrase_token_overlap_ratio(normalized_value, topic_text) >= 0.5:
            return False
    return True


def score_locality_variable_name(variable_name: str) -> float:
    folded_name = fold_text(variable_name)
    best_score = 0.0
    for alias, family in LOCALITY_TAXONOMY_HINTS.items():
        if alias.replace(" ", "") in folded_name.replace(" ", ""):
            best_score = max(best_score, LOCALITY_VARIABLE_FAMILY_SCORES.get(family, 0.0))
    if any(token in folded_name for token in ("postal", "postcode", "zip", "api", "numpy", "json", "response")):
        best_score -= 35.0
    return best_score


def extract_locality_list_candidates_from_code_block(
    block_text: str,
    search_target: SearchTarget,
    prompt_context: str = "",
) -> list[LocalityCodeBlockCandidate]:
    candidates: list[LocalityCodeBlockCandidate] = []
    normalized_block = normalize_space(block_text)
    if not normalized_block:
        return candidates

    try:
        parsed = ast.parse(block_text)
    except SyntaxError:
        return candidates

    block_context = fold_text(block_text)
    for statement in parsed.body:
        target_name = ""
        value_node: ast.AST | None = None
        if isinstance(statement, ast.Assign) and len(statement.targets) == 1 and isinstance(statement.targets[0], ast.Name):
            target_name = statement.targets[0].id
            value_node = statement.value
        elif isinstance(statement, ast.AnnAssign) and isinstance(statement.target, ast.Name):
            target_name = statement.target.id
            value_node = statement.value
        else:
            continue

        if not isinstance(value_node, ast.List):
            continue

        source_segment = ast.get_source_segment(block_text, value_node) or ""
        if not source_segment:
            continue

        try:
            literal_value = ast.literal_eval(source_segment)
        except (ValueError, SyntaxError):
            continue
        if not isinstance(literal_value, list) or not literal_value or not all(isinstance(item, str) for item in literal_value):
            continue
        explicit_family = detect_locality_taxonomy_hint(target_name, source_segment)
        if explicit_family and explicit_family != "neighborhood":
            continue
        if not locality_context_has_explicit_neighborhood_evidence(prompt_context, target_name, source_segment):
            continue

        accepted: list[str] = []
        seen: set[str] = set()
        admin_wrappers = 0
        postal_items = 0
        utility_items = 0
        for item in literal_value:
            normalized_item = normalize_llm_phrase(item)
            if not normalized_item:
                continue
            if locality_name_looks_like_postal_code(normalized_item):
                postal_items += 1
                continue
            if locality_name_looks_like_admin_wrapper(normalized_item):
                admin_wrappers += 1
                continue
            if locality_name_looks_like_utility_text(normalized_item) or locality_name_looks_like_variable_name(normalized_item):
                utility_items += 1
                continue
            is_valid, _ = validate_locality_candidate(normalized_item, search_target)
            if not is_valid:
                continue
            dedupe_key = fold_text(normalized_item)
            if dedupe_key in seen:
                continue
            seen.add(dedupe_key)
            accepted.append(normalized_item)

        if len(accepted) < 3:
            continue

        score = float(len(accepted) * 12)
        score += score_locality_variable_name(target_name)
        score -= admin_wrappers * 12.0
        score -= postal_items * 18.0
        score -= utility_items * 10.0
        if any(token in block_context for token in ("numpy", "np array", "requests", "api", "endpoint", "json response")):
            score -= 35.0
        if any(token in fold_text(target_name) for token in ("borough", "district")):
            score -= 2.5

        candidates.append(
            LocalityCodeBlockCandidate(
                variable_name=target_name,
                localities=tuple(accepted),
                score=score,
            )
        )

    candidates.sort(key=lambda item: (-item.score, -len(item.localities), fold_text(item.variable_name)))
    return candidates


def get_source_domain(url: str) -> str:
    return normalize_space(urlsplit(url).netloc).casefold().removeprefix("www.")


def tokenize_source_domain(domain: str) -> tuple[list[str], set[str]]:
    labels = [normalize_space(label).casefold() for label in domain.split(".") if normalize_space(label)]
    tokens: set[str] = set()
    for label in labels:
        tokens.update(token for token in re.split(r"[^a-z0-9]+", label) if token)
    return labels, tokens


def source_looks_official(domain: str, search_target: SearchTarget) -> bool:
    if not domain:
        return False
    labels, domain_tokens = tokenize_source_domain(domain)
    if not labels:
        return False

    if "gov" in labels or "gob" in labels:
        return True
    if any(label in OFFICIAL_DOMAIN_LABELS for label in labels):
        return True
    if any(any(label.startswith(prefix) for prefix in OFFICIAL_DOMAIN_PREFIXES) for label in labels):
        return True

    city_tokens = {token for token in fold_text(search_target.city).split() if token}
    region_tokens = {token for token in fold_text(search_target.province_or_state).split() if token}
    civic_tokens = {
        "borough",
        "city",
        "council",
        "county",
        "gov",
        "gob",
        "municipal",
        "municipality",
        "municipio",
        "pref",
        "prefecture",
        "regione",
        "region",
        "state",
        "town",
    }
    if city_tokens and city_tokens & domain_tokens and civic_tokens & domain_tokens:
        return True
    if (
        city_tokens
        and city_tokens & domain_tokens
        and len(labels) == 2
        and labels[-1] in OFFICIAL_COUNTRY_CODE_TLDS
    ):
        return True
    if region_tokens and region_tokens & domain_tokens and {"gov", "gob", "region", "regione", "state", "province"} & domain_tokens:
        return True
    return False


def source_is_public_fallback(domain: str) -> bool:
    return any(domain.endswith(item) for item in PUBLIC_FALLBACK_DOMAINS)


def source_is_wiki_fallback(domain: str) -> bool:
    return any(domain.endswith(item) for item in WIKI_FALLBACK_DOMAINS)


def classify_locality_source(domain: str, official: bool) -> str:
    if official:
        return "official"
    if source_is_wiki_fallback(domain):
        return "wiki"
    return "fallback"


def locality_source_context(candidate: LocalitySourceCandidate) -> str:
    return normalize_space(" ".join(part for part in (candidate.title, candidate.snippet, candidate.url) if part))


def locality_source_score(candidate: LocalitySourceCandidate, search_target: SearchTarget) -> float:
    context = locality_source_context(candidate)
    folded_context = fold_text(context)
    parsed_url = urlsplit(candidate.url)
    path = normalize_space(parsed_url.path).casefold()

    score = 70.0 if candidate.source_class == "official" else 52.0 if candidate.source_class == "wiki" else 18.0
    positive_hits = sum(1 for phrase in LOCALITY_SOURCE_STRONG_HINTS if phrase in folded_context)
    score += positive_hits * 18.0
    score += sum(3.5 for token in LOCALITY_SOURCE_HINT_WORDS if token in folded_context)
    score -= sum(14.0 for phrase in LOCALITY_SOURCE_NEGATIVE_HINTS if phrase in folded_context)
    score -= sum(24.0 for phrase in LOCALITY_SOURCE_BLOCKLIST_HINTS if phrase in folded_context)

    if path in LOCALITY_SOURCE_GENERIC_PATHS and positive_hits == 0:
        score -= 28.0
    if re.search(r"/(?:neighbou?rhoods?|districts?|boroughs?|wards?|quartieri|municipi|areas?|profiles?)(?:/|$)", path):
        score += 16.0
    if source_mentions_target_city(context, search_target):
        score += 8.0
    return score


def locality_source_should_skip(candidate: LocalitySourceCandidate, search_target: SearchTarget) -> bool:
    context = fold_text(locality_source_context(candidate))
    positive_hits = sum(1 for phrase in LOCALITY_SOURCE_STRONG_HINTS if phrase in context)
    negative_hits = sum(1 for phrase in LOCALITY_SOURCE_NEGATIVE_HINTS if phrase in context)
    block_hits = sum(1 for phrase in LOCALITY_SOURCE_BLOCKLIST_HINTS if phrase in context)
    if block_hits and positive_hits == 0:
        return True
    if candidate.source_class == "fallback" and positive_hits == 0:
        return True
    if negative_hits >= 2 and positive_hits == 0:
        return True
    if candidate.score < 28.0:
        return True
    return False


def build_locality_source_candidate(
    *,
    title: str,
    url: str,
    snippet: str,
    domain: str,
    official: bool,
    search_target: SearchTarget,
) -> LocalitySourceCandidate:
    source_class = classify_locality_source(domain, official)
    base_candidate = LocalitySourceCandidate(
        title=normalize_space(title),
        url=normalize_space(url),
        snippet=normalize_space(snippet),
        domain=domain,
        official=official,
        source_class=source_class,
    )
    return replace(base_candidate, score=locality_source_score(base_candidate, search_target))


def locality_source_candidates(search_target: SearchTarget) -> list[LocalitySourceCandidate]:
    city = search_target.city
    if not city:
        return []

    location_parts: list[str] = []
    if search_target.province_or_state:
        location_parts.append(search_target.province_or_state)
    if search_target.country_hint:
        location_parts.append(search_target.country_hint)
    location_context = " ".join(location_parts).strip()
    scoped_city = normalize_space(" ".join(part for part in (city, location_context) if part))

    official_queries = [
        f"{scoped_city} find your neighbourhood",
        f"{scoped_city} neighbourhood profiles",
        f"{scoped_city} neighborhood profiles",
        f"official neighborhoods districts of {scoped_city}",
        f"{scoped_city} municipality neighborhoods",
        f"{scoped_city} districts official",
        f"{scoped_city} boroughs official",
        f"{scoped_city} quartieri official",
        f"{scoped_city} arrondissements official",
        f"{scoped_city} barrios official",
    ]
    public_queries = [
        f"{scoped_city} list of neighbourhoods wikipedia",
        f"{scoped_city} list of neighborhoods wikipedia",
        f"{scoped_city} neighborhoods wiki",
        f"{scoped_city} districts wikipedia",
    ]

    candidates: list[LocalitySourceCandidate] = []
    seen_urls: set[str] = set()
    for query in official_queries + public_queries:
        for result in search_web(query):
            url = normalize_space(result.get("url"))
            if not url or url in seen_urls:
                continue
            domain = get_source_domain(url)
            official = source_looks_official(domain, search_target)
            if query in official_queries and not official:
                continue
            if query in public_queries and not source_is_wiki_fallback(domain):
                continue
            candidate = build_locality_source_candidate(
                title=result.get("title") or "",
                url=url,
                snippet=result.get("snippet") or "",
                domain=domain,
                official=official,
                search_target=search_target,
            )
            if locality_source_should_skip(candidate, search_target):
                continue
            seen_urls.add(url)
            candidates.append(candidate)
    candidates.sort(key=lambda item: (-item.score, 0 if item.source_class == "official" else 1 if item.source_class == "wiki" else 2, item.domain, item.url))
    return candidates


def extract_titlecase_localities(text: str) -> list[str]:
    candidates: list[str] = []
    for match in TITLECASE_LOCALITY_REGEX.finditer(text):
        value = normalize_query_phrase(match.group(1))
        if value:
            candidates.append(value)
    return candidates


def validate_locality_candidate(candidate: str, search_target: SearchTarget) -> tuple[bool, str]:
    normalized_candidate = normalize_query_phrase(candidate)
    folded_candidate = fold_text(normalized_candidate)
    if not normalized_candidate or not folded_candidate:
        return False, "empty"
    if locality_name_looks_like_utility_text(normalized_candidate):
        return False, "utility_text"
    if locality_name_looks_like_postal_code(normalized_candidate):
        return False, "postal_code"
    if locality_name_looks_like_admin_wrapper(normalized_candidate):
        return False, "admin_wrapper"
    if locality_name_looks_like_variable_name(normalized_candidate):
        return False, "variable_name"
    if locality_name_has_markup_or_numbering(normalized_candidate):
        return False, "markup_or_numbering"
    if locality_name_looks_like_sentence_fragment(normalized_candidate):
        return False, "sentence_fragment"

    city_token = fold_text(search_target.city)
    province_token = fold_text(search_target.province_or_state)
    country_token = fold_text(search_target.country_hint)
    if folded_candidate in {city_token, province_token, country_token}:
        return False, "same_as_location"

    tokens = [token for token in folded_candidate.split() if token]
    if not tokens:
        return False, "no_tokens"
    if len(tokens) > LOCALITY_NAME_MAX_TOKENS or len(normalized_candidate) > LOCALITY_NAME_MAX_LENGTH:
        return False, "too_long"
    if all(token in GENERIC_LOCATION_TOKENS for token in tokens):
        return False, "generic_direction"
    if folded_candidate in LOCALITY_EXACT_DENYLIST:
        return False, "denylist_exact"
    if any(token in {"wikipedia", "retrieved"} for token in tokens):
        return False, "meta_token"
    if any(token in LOCALITY_META_REJECT_TOKENS for token in tokens):
        return False, "ui_meta_token"
    if any(token in {"cover", "covers", "include", "includes", "list", "lists", "profile", "profiles"} for token in tokens):
        return False, "context_word"
    if normalized_candidate.isupper() and len(tokens) <= 2:
        return False, "all_caps_token"
    if city_token and city_token in folded_candidate:
        return False, "contains_city"
    if province_token and province_token in folded_candidate:
        return False, "contains_province"
    if country_token and country_token in folded_candidate:
        return False, "contains_country"
    if tokens[-1] in LOCALITY_ADDRESS_REJECT_TOKENS:
        return False, "address_or_transport_suffix"
    if not locality_name_has_title_like_format(normalized_candidate):
        return False, "not_title_like"
    if not locality_name_looks_like_place_phrase(normalized_candidate, search_target.topic):
        return False, "not_place_phrase"
    if sum(char.isalpha() for char in normalized_candidate) < max(3, int(len(normalized_candidate) * 0.6)):
        return False, "not_enough_alpha"
    return True, "accepted"


def locality_candidate_is_valid(candidate: str, search_target: SearchTarget) -> bool:
    return validate_locality_candidate(candidate, search_target)[0]


def validate_locality_for_query_generation(
    candidate: str,
    search_target: SearchTarget,
) -> tuple[bool, str]:
    normalized_candidate = normalize_query_phrase(candidate)
    is_valid, reason = validate_locality_candidate(normalized_candidate, search_target)
    if not is_valid:
        return False, reason

    tokens = [token for token in fold_text(normalized_candidate).split() if token]
    if len(tokens) > 4:
        return False, "too_many_tokens_for_query"
    if len(tokens) >= 3 and any(token in LOCALITY_SENTENCE_REJECT_TOKENS for token in tokens):
        return False, "sentence_fragment"
    return True, "accepted"


def filter_locality_phrases_for_query_generation(
    search_target: SearchTarget,
    locality_phrases: Iterable[str],
) -> list[str]:
    filtered_localities: list[str] = []
    seen: set[str] = set()
    rejected: list[str] = []

    for phrase in locality_phrases:
        normalized_phrase = normalize_query_phrase(phrase)
        is_valid, reason = validate_locality_for_query_generation(normalized_phrase, search_target)
        if not is_valid:
            if normalized_phrase:
                rejected.append(f"{normalized_phrase} ({reason})")
            continue
        dedupe_key = fold_text(normalized_phrase)
        if dedupe_key in seen:
            continue
        seen.add(dedupe_key)
        filtered_localities.append(normalized_phrase)

    accepted_sample = filtered_localities[:8] or ["none"]
    rejected_sample = rejected[:8] or ["none"]
    log(
        f"[phase-1] Metro locality gate | accepted={accepted_sample} | rejected={rejected_sample}"
    )
    return filtered_localities


def source_mentions_target_city(text: str, search_target: SearchTarget) -> bool:
    folded_text = fold_text(text)
    aliases = search_target.city_aliases or build_city_aliases(search_target.city)
    return any(alias and fold_text(alias) in folded_text for alias in aliases)


def clean_locality_fragment(fragment: str) -> str:
    text = normalize_space(fragment)
    if not text:
        return ""
    text = re.sub(r"\[[^\]]+\]", " ", text)
    text = re.sub(r"\((?:citation needed|official website|map|maps?|population|density|profile|profiles?)\)", " ", text, flags=re.IGNORECASE)
    text = LOCALITY_TRAILING_DESCRIPTOR_PATTERN.sub("", text)
    return normalize_query_phrase(text.strip(" -:;|,."))


def add_locality_candidate(
    raw_value: str,
    search_target: SearchTarget,
    accepted: list[str],
    seen: set[str],
    rejected: list[str] | None = None,
    context_hint: str = "",
) -> None:
    normalized_value = clean_locality_fragment(raw_value)
    if not locality_context_has_explicit_neighborhood_evidence(normalized_value, context_hint):
        if rejected is not None and normalized_value:
            rejected.append(f"{normalized_value} (missing_neighborhood_context)")
        return
    is_valid, reason = validate_locality_candidate(normalized_value, search_target)
    if not is_valid:
        if rejected is not None and normalized_value:
            rejected.append(f"{normalized_value} ({reason})")
        return
    dedupe_key = fold_text(normalized_value)
    if dedupe_key in seen:
        return
    seen.add(dedupe_key)
    accepted.append(normalized_value)


def extract_localities_from_fragment(
    fragment: str,
    search_target: SearchTarget,
    rejected: list[str] | None = None,
    context_hint: str = "",
) -> list[str]:
    text = clean_locality_fragment(fragment)
    if not text:
        return []
    if not locality_context_has_explicit_neighborhood_evidence(text, context_hint):
        if rejected is not None:
            rejected.append(f"{text} (missing_neighborhood_context)")
        return []

    extracted: list[str] = []
    seen: set[str] = set()
    folded_text = fold_text(text)
    has_markers = any(marker in folded_text for marker in LOCALITY_MARKER_WORDS)
    has_separators = bool(LOCALITY_SEGMENT_SPLIT_REGEX.search(text))
    if not has_markers and not has_separators:
        add_locality_candidate(text, search_target, extracted, seen, rejected, context_hint)
    if not has_markers and not has_separators:
        return extracted

    extracted_from_list_intro = False
    if has_markers:
        list_match = LOCALITY_LIST_INTRO_REGEX.search(text)
        if list_match:
            extracted_from_list_intro = True
            tail = list_match.group(1)
            for segment in LOCALITY_SEGMENT_SPLIT_REGEX.split(tail):
                add_locality_candidate(segment, search_target, extracted, seen, rejected, text)
                for candidate in extract_titlecase_localities(segment):
                    add_locality_candidate(candidate, search_target, extracted, seen, rejected, text)

    if has_separators and len(text) <= 180 and not extracted_from_list_intro:
        for segment in LOCALITY_SEGMENT_SPLIT_REGEX.split(text):
            add_locality_candidate(segment, search_target, extracted, seen, rejected, text)
            if has_markers:
                for candidate in extract_titlecase_localities(segment):
                    add_locality_candidate(candidate, search_target, extracted, seen, rejected, text)
    return extracted


def extract_localities_from_text(text: str, search_target: SearchTarget, context_hint: str = "") -> list[str]:
    candidates: list[str] = []
    lines = [normalize_space(line) for line in text.splitlines() if normalize_space(line)]
    seen: set[str] = set()
    for line in lines:
        if len(line) > 220:
            continue
        folded_line = fold_text(line)
        if not locality_context_has_explicit_neighborhood_evidence(line, context_hint):
            continue
        if not any(marker in folded_line for marker in LOCALITY_MARKER_WORDS) and not LOCALITY_SEGMENT_SPLIT_REGEX.search(line):
            continue
        for candidate in extract_localities_from_fragment(line, search_target, context_hint=context_hint):
            dedupe_key = fold_text(candidate)
            if dedupe_key in seen:
                continue
            seen.add(dedupe_key)
            candidates.append(candidate)
    return candidates


def extract_html_list_items(raw_html: str) -> list[str]:
    return [strip_html_to_text(match.group(1)) for match in HTML_LIST_ITEM_REGEX.finditer(raw_html)]


def extract_html_table_cells(raw_html: str) -> list[str]:
    cells: list[str] = []
    for row_match in HTML_TABLE_ROW_REGEX.finditer(raw_html):
        row_html = row_match.group(1)
        row_cells = [strip_html_to_text(cell_match.group(1)) for cell_match in HTML_TABLE_CELL_REGEX.finditer(row_html)]
        cells.extend(cell for cell in row_cells if cell)
    return cells


def extract_html_anchors(raw_html: str) -> list[tuple[str, str]]:
    anchors: list[tuple[str, str]] = []
    for match in HTML_ANCHOR_REGEX.finditer(raw_html):
        href = normalize_space(html.unescape(match.group("href") or ""))
        text = strip_html_to_text(match.group("text") or "")
        if href and text:
            anchors.append((href, text))
    return anchors


def structured_locality_fragments(
    raw_html: str,
    candidate: LocalitySourceCandidate,
) -> list[str]:
    fragments: list[str] = []
    if candidate.source_class == "wiki":
        fragments.extend(extract_html_list_items(raw_html))
        fragments.extend(extract_html_table_cells(raw_html))
        for href, text in extract_html_anchors(raw_html):
            if "/wiki/" not in href or ":" in href or href.startswith("#"):
                continue
            fragments.append(text)
        return fragments

    fragments.extend(extract_html_list_items(raw_html))
    fragments.extend(extract_html_table_cells(raw_html))
    for href, text in extract_html_anchors(raw_html):
        folded_href = fold_text(href)
        if any(marker in folded_href for marker in LOCALITY_MARKER_WORDS):
            fragments.append(text)
            continue
        if len(text.split()) <= LOCALITY_NAME_MAX_TOKENS + 1:
            fragments.append(text)
    return fragments


def rank_locality_phrases(
    locality_items: list[tuple[str, float, int]],
) -> list[str]:
    if not locality_items:
        return []

    ranked: dict[str, tuple[str, float, int]] = {}
    for phrase, score, order in locality_items:
        dedupe_key = fold_text(phrase)
        existing = ranked.get(dedupe_key)
        if existing is None or score > existing[1] or (score == existing[1] and order < existing[2]):
            ranked[dedupe_key] = (phrase, score, order)

    ordered = sorted(ranked.values(), key=lambda item: (-item[1], item[2], fold_text(item[0])))
    return [item[0] for item in ordered]


def fetch_locality_page_text(candidate: LocalitySourceCandidate) -> str:
    try:
        return fetch_url_text(candidate.url)
    except (HTTPError, URLError, TimeoutError, ValueError, OSError, socket.timeout, IncompleteRead, ssl.SSLError):
        return ""


def lookup_localities_from_candidates(
    search_target: SearchTarget,
    source_candidates: list[LocalitySourceCandidate],
) -> list[str]:
    if not (search_target.city and search_target.topic):
        return []
    if not source_candidates:
        return []

    source_counts = {"official": 0, "wiki": 0, "fallback": 0}
    for candidate in source_candidates:
        source_counts[candidate.source_class] = source_counts.get(candidate.source_class, 0) + 1
    log(
        "[phase-1] Locality source candidates | "
        f"official={source_counts.get('official', 0)} | "
        f"wiki={source_counts.get('wiki', 0)} | "
        f"fallback={source_counts.get('fallback', 0)}"
    )

    ranked_localities: list[tuple[str, float, int]] = []
    rejected_candidates: list[str] = []
    sequence = 0
    for candidate in source_candidates[:LOCALITY_PAGE_FETCH_LIMIT]:
        context_text = "\n".join(part for part in (candidate.title, candidate.snippet) if part)
        source_context_hint = "\n".join(part for part in (candidate.title, candidate.snippet, candidate.url) if part)
        if (
            source_mentions_target_city(context_text, search_target)
            and locality_context_has_explicit_neighborhood_evidence(source_context_hint)
        ):
            for phrase in extract_localities_from_text(context_text, search_target, source_context_hint):
                ranked_localities.append((phrase, candidate.score + 6.0, sequence))
                sequence += 1

        raw_html = fetch_locality_page_text(candidate)
        page_text = strip_html_to_text(raw_html) if raw_html else ""
        if not page_text or not source_mentions_target_city(page_text[:4000], search_target):
            continue
        page_context_hint = "\n".join(part for part in (source_context_hint, page_text[:4000]) if part)
        if not locality_context_has_explicit_neighborhood_evidence(page_context_hint):
            continue

        candidate_start_count = len(ranked_localities)
        for fragment in structured_locality_fragments(raw_html, candidate):
            for phrase in extract_localities_from_fragment(
                fragment,
                search_target,
                rejected_candidates,
                page_context_hint,
            ):
                ranked_localities.append((phrase, candidate.score, sequence))
                sequence += 1

        if len(ranked_localities) == candidate_start_count:
            for phrase in extract_localities_from_text(page_text, search_target, page_context_hint):
                ranked_localities.append((phrase, candidate.score - 5.0, sequence))
                sequence += 1

    locality_phrases = rank_locality_phrases(ranked_localities)
    accepted_sample = locality_phrases[:8] or ["none"]
    rejected_sample = rejected_candidates[:8] or ["none"]
    log(
        f"[phase-1] Locality extraction samples | accepted={accepted_sample} | rejected={rejected_sample}"
    )
    return locality_phrases


def lookup_city_localities(search_target: SearchTarget) -> list[str]:
    if not search_target.city:
        return []

    return lookup_localities_from_candidates(search_target, locality_source_candidates(search_target))


def pluralize_topic_phrase(topic: str) -> str:
    normalized_topic = normalize_query_phrase(topic)
    if not normalized_topic:
        return ""

    tokens = normalized_topic.split()
    if not tokens:
        return ""

    last_token = tokens[-1]
    singular_last = singularize_category_token(last_token)
    if not token_is_category_hint(last_token):
        return normalized_topic

    if singular_last.endswith("y") and len(singular_last) > 2:
        plural_last = singular_last[:-1] + "ies"
    elif singular_last.endswith(("s", "x", "z", "ch", "sh")):
        plural_last = singular_last + "es"
    else:
        plural_last = singular_last + "s"
    tokens[-1] = plural_last
    return normalize_space(" ".join(tokens))


def haversine_km(latitude_a: float, longitude_a: float, latitude_b: float, longitude_b: float) -> float:
    radius_km = 6371.0
    lat_a = math.radians(latitude_a)
    lat_b = math.radians(latitude_b)
    delta_lat = math.radians(latitude_b - latitude_a)
    delta_lon = math.radians(longitude_b - longitude_a)
    hav = (
        math.sin(delta_lat / 2) ** 2
        + math.cos(lat_a) * math.cos(lat_b) * math.sin(delta_lon / 2) ** 2
    )
    return radius_km * 2 * math.atan2(math.sqrt(hav), math.sqrt(max(0.0, 1 - hav)))


def normalize_metro_candidate_name(value: str | None) -> str:
    text = normalize_query_phrase(value)
    folded = fold_text(text)
    for phrase in MUNICIPALITY_NAME_STOP_WORDS:
        if folded.startswith(phrase):
            text = normalize_query_phrase(text[len(phrase) :])
            break
    return normalize_query_phrase(text.strip(",- "))


def fetch_json_url(url: str, timeout: int = LOCALITY_SEARCH_TIMEOUT) -> object:
    request = Request(
        url,
        headers={
            "User-Agent": NOMINATIM_USER_AGENT,
            "Accept-Language": "en-US,en;q=0.9",
        },
    )
    with urlopen(request, timeout=timeout) as response:
        charset = response.headers.get_content_charset() or "utf-8"
        return json.loads(read_limited_response_bytes(response).decode(charset, errors="replace"))


def nominatim_search(query: str, limit: int = 5) -> list[dict[str, object]]:
    search_url = (
        "https://nominatim.openstreetmap.org/search?"
        f"format=jsonv2&limit={max(1, limit)}&q={quote_plus(query)}"
    )
    try:
        payload = fetch_json_url(search_url)
    except (HTTPError, URLError, TimeoutError, ValueError, json.JSONDecodeError, OSError, socket.timeout, IncompleteRead, ssl.SSLError):
        return []
    return payload if isinstance(payload, list) else []


def resolve_anchor_city_coordinates(search_target: SearchTarget) -> tuple[float, float] | None:
    city_token = fold_text(search_target.city)
    if city_token == "milan":
        anchor = MILAN_METRO_PRESET["anchor"]
        return float(anchor["latitude"]), float(anchor["longitude"])

    parts = [search_target.city, search_target.province_or_state, search_target.country_hint]
    query = ", ".join(part for part in parts if normalize_space(part))
    if not query:
        return None

    for result in nominatim_search(query, limit=3):
        try:
            latitude = float(result.get("lat"))  # type: ignore[arg-type]
            longitude = float(result.get("lon"))  # type: ignore[arg-type]
        except (TypeError, ValueError):
            continue
        primary_name = extract_place_primary_name(result)
        if search_target.city and fold_text(primary_name) != fold_text(search_target.city):
            continue
        return latitude, longitude
    return None


def simplify_operator_query_for_backend(query: str) -> str:
    simplified = normalize_space(query)
    simplified = re.sub(r"\b(?:allintitle|intitle|allinurl|inurl):", "", simplified, flags=re.IGNORECASE)
    simplified = simplified.replace("(", " ").replace(")", " ")
    simplified = re.sub(r"\bOR\b", " ", simplified, flags=re.IGNORECASE)
    simplified = re.sub(r"\s+", " ", simplified)
    return normalize_space(simplified)


def build_operator_source_query_plans(
    search_target: SearchTarget,
    source_intents: Iterable[str] = (),
) -> list[OperatorQueryPlan]:
    city = normalize_query_phrase(search_target.city)
    topic = normalize_query_phrase(search_target.topic or search_target.raw_query)
    if not city:
        return []

    location_context = ", ".join(
        part for part in (city, search_target.province_or_state, search_target.country_hint) if normalize_space(part)
    )
    quoted_city = f'"{city}"'
    quoted_topic = f'"{topic}"' if topic else ""
    query_plans: list[OperatorQueryPlan] = []
    seen: set[str] = set()

    templates = [
        (
            "official-districts",
            "official",
            f'site:comune.milano.it {quoted_city} {WEB_OPERATOR_GROUPS["district_terms"]} {WEB_OPERATOR_GROUPS["list_terms"]} intitle:{quoted_city} {" ".join(WEB_SEARCH_EXCLUSION_TERMS)}',
        ),
        (
            "municipal-pages",
            "official",
            f'(site:comune.milano.it OR site:cittametropolitana.mi.it OR site:wikipedia.org) {quoted_city} {WEB_OPERATOR_GROUPS["municipality_terms"]} {WEB_OPERATOR_GROUPS["list_terms"]} {" ".join(WEB_SEARCH_EXCLUSION_TERMS)}',
        ),
        (
            "neighborhood-guides",
            "reference",
            f'(site:wikipedia.org OR site:wikivoyage.org OR site:visitmilano.it) {quoted_city} {WEB_OPERATOR_GROUPS["district_terms"]} allintitle:{quoted_city} {" ".join(WEB_SEARCH_EXCLUSION_TERMS)}',
        ),
        (
            "topic-phrasing",
            "reference",
            f'{quoted_topic} {quoted_city} (site:wikipedia.org OR site:thefork.com OR site:timeout.com) {" ".join(WEB_SEARCH_EXCLUSION_TERMS)}',
        ),
        (
            "locality-urls",
            "reference",
            f'{quoted_city} {WEB_OPERATOR_GROUPS["district_terms"]} inurl:quartieri OR inurl:districts OR inurl:neighborhoods {" ".join(WEB_SEARCH_EXCLUSION_TERMS)}',
        ),
    ]

    for intent in source_intents:
        normalized_intent = normalize_query_phrase(intent)
        if not normalized_intent:
            continue
        templates.append(
            (
                f"intent-{build_query_slug(normalized_intent)}",
                "reference",
                f'{quoted_city} "{normalized_intent}" {WEB_OPERATOR_GROUPS["district_terms"]} {" ".join(WEB_SEARCH_EXCLUSION_TERMS)}',
            )
        )

    if fold_text(city) != "milan":
        generic_templates: list[tuple[str, str, str]] = []
        for label, source_type, google_query in templates:
            generic_templates.append(
                (
                    label,
                    source_type,
                    google_query.replace("site:comune.milano.it", "(site:.gov OR site:wikipedia.org OR site:wikivoyage.org)"),
                )
            )
        templates = generic_templates

    for label, source_type, google_query in templates:
        backend_query = simplify_operator_query_for_backend(google_query.replace(location_context, city))
        dedupe_key = fold_text(f"{label}::{backend_query}")
        if dedupe_key in seen:
            continue
        seen.add(dedupe_key)
        query_plans.append(
            OperatorQueryPlan(
                label=label,
                google_query=normalize_space(google_query.replace(location_context, city)),
                backend_query=backend_query,
                source_type=source_type,
            )
        )
    return query_plans


def operator_locality_source_candidates(
    search_target: SearchTarget,
    expansion: DiscoveryExpansion,
) -> list[LocalitySourceCandidate]:
    candidates: list[LocalitySourceCandidate] = []
    seen_urls: set[str] = set()
    for query_plan in build_operator_source_query_plans(search_target, expansion.source_search_intents):
        for result in search_web(query_plan.backend_query):
            url = normalize_space(result.get("url"))
            if not url or url in seen_urls:
                continue
            domain = get_source_domain(url)
            official = source_looks_official(domain, search_target)
            if query_plan.source_type == "official" and not official:
                continue
            if query_plan.source_type != "official" and not (official or source_is_public_fallback(domain)):
                continue
            candidate = build_locality_source_candidate(
                title=result.get("title") or "",
                url=url,
                snippet=result.get("snippet") or "",
                domain=domain,
                official=official,
                search_target=search_target,
            )
            if locality_source_should_skip(candidate, search_target):
                continue
            seen_urls.add(url)
            candidates.append(candidate)
    candidates.sort(
        key=lambda item: (
            -item.score,
            0 if item.source_class == "official" else 1 if item.source_class == "wiki" else 2,
            item.domain,
            item.url,
        )
    )
    return candidates


def lookup_operator_localities(search_target: SearchTarget, expansion: DiscoveryExpansion) -> list[str]:
    if not (search_target.city and search_target.topic):
        return []

    source_candidates = operator_locality_source_candidates(search_target, expansion)
    return lookup_localities_from_candidates(search_target, source_candidates)


def build_metro_location_candidate(
    search_target: SearchTarget,
    name: str,
    kind: str,
    latitude: float,
    longitude: float,
    relevance: float,
    anchor_coordinates: tuple[float, float] | None,
) -> MetroLocationCandidate | None:
    normalized_name = normalize_metro_candidate_name(name)
    if not normalized_name:
        return None

    distance_km = 0.0
    if anchor_coordinates is not None:
        distance_km = haversine_km(anchor_coordinates[0], anchor_coordinates[1], latitude, longitude)
        if kind != "city" and distance_km > DISCOVERY_METRO_RADIUS_KM:
            return None

    return MetroLocationCandidate(
        name=normalized_name,
        kind=kind,
        distance_km=distance_km,
        relevance=relevance,
        aliases=build_city_aliases(normalized_name, f"{normalized_name} {search_target.city}".strip()),
        province_or_state=search_target.province_or_state,
        country_hint=search_target.country_hint,
    )


def validate_llm_location_candidate(
    value: str,
    search_target: SearchTarget,
    allowed_names: set[str],
    kind: str,
) -> tuple[bool, str]:
    normalized_value = normalize_metro_candidate_name(value)
    if not normalized_value:
        return False, "empty"
    folded_value = fold_text(normalized_value)
    if folded_value == fold_text(search_target.city):
        return False, "same_as_city"
    if fold_text(search_target.topic) in folded_value:
        return False, "contains_topic"
    if not locality_candidate_is_valid(normalized_value, search_target):
        return False, "invalid_locality"
    if allowed_names and folded_value not in allowed_names:
        return False, f"outside_validated_{kind}_whitelist"
    return True, "accepted"


def build_metro_whitelist(
    search_target: SearchTarget,
    locality_phrases: list[str],
    expansion: DiscoveryExpansion,
) -> list[MetroLocationCandidate]:
    del expansion
    city = normalize_query_phrase(search_target.city)
    if not city or not plausible_place_phrase(city, search_target.topic):
        return []

    metro_candidates: list[MetroLocationCandidate] = []
    seen: set[str] = set()

    def add_candidate(candidate: MetroLocationCandidate | None) -> None:
        if candidate is None:
            return
        dedupe_key = fold_text(candidate.name)
        if dedupe_key in seen:
            return
        seen.add(dedupe_key)
        metro_candidates.append(candidate)

    add_candidate(
        MetroLocationCandidate(
            name=city,
            kind="city",
            distance_km=0.0,
            relevance=10.0,
            aliases=build_city_aliases(city, search_target.location_text),
            province_or_state=search_target.province_or_state,
            country_hint=search_target.country_hint,
        )
    )

    validated_localities = locality_phrases[:24]
    for phrase in validated_localities:
        normalized_phrase = normalize_metro_candidate_name(phrase)
        if not validate_locality_for_query_generation(normalized_phrase, search_target)[0]:
            continue
        add_candidate(
            MetroLocationCandidate(
                name=normalized_phrase,
                kind="district",
                distance_km=0.0,
                relevance=0.6,
                aliases=build_city_aliases(normalized_phrase, f"{normalized_phrase} {city}"),
                province_or_state=search_target.province_or_state,
                country_hint=search_target.country_hint,
            )
        )

    if len(metro_candidates) == 1:
        for direction in ("North", "South", "East", "West"):
            directional_name = f"{direction} {city}"
            add_candidate(
                MetroLocationCandidate(
                    name=directional_name,
                    kind="district",
                    distance_km=0.0,
                    relevance=0.4,
                    aliases=build_city_aliases(directional_name, f"{directional_name} {city}"),
                    province_or_state=search_target.province_or_state,
                    country_hint=search_target.country_hint,
                    synthetic=True,
                )
            )

    metro_candidates.sort(
        key=lambda item: (
            0 if item.kind == "city" else 1 if item.kind == "district" else 2,
            -(item.relevance),
            item.distance_km,
            item.name,
        )
    )
    return metro_candidates


def coerce_safe_city_level_phrase(value: str | None, search_target: SearchTarget) -> str:
    phrase = normalize_llm_phrase(value)
    if not phrase:
        return ""

    folded_phrase = fold_text(phrase)
    city_token = fold_text(search_target.city)
    province_token = fold_text(search_target.province_or_state)
    country_token = fold_text(search_target.country_hint)
    if any(marker in folded_phrase for marker in LOCALITY_MARKER_WORDS):
        return ""
    if province_token and province_token in folded_phrase and city_token not in folded_phrase:
        return ""
    if country_token and country_token in folded_phrase and city_token not in folded_phrase:
        return ""

    if city_token and city_token in folded_phrase:
        return phrase

    if folded_phrase in SAFE_CITY_AREA_PHRASES:
        return normalize_space(f"{phrase} {search_target.city}")

    return ""


def serialize_search_target(search_target: SearchTarget) -> dict[str, object]:
    return asdict(search_target)


def serialize_query_pool(query_pool: list[DiscoveryQueryPlan]) -> list[dict[str, str]]:
    return [asdict(item) for item in query_pool]


def serialize_query_runtime(runtime: DiscoveryQueryRuntime) -> dict[str, object]:
    return {
        "base_results_url": runtime.base_results_url,
        "tiles": runtime.tiles or [],
        "base_complete": runtime.base_complete,
        "next_tile_index": runtime.next_tile_index,
        "current_tile_index": runtime.current_tile_index,
        "cumulative_unique_gain": runtime.cumulative_unique_gain,
        "tile_retry_counts": dict(runtime.tile_retry_counts),
        "consecutive_low_yield_tiles": runtime.consecutive_low_yield_tiles,
        "consecutive_zero_yield_tiles": runtime.consecutive_zero_yield_tiles,
        "productive_tiles": runtime.productive_tiles,
        "skipped_tiles": list(runtime.skipped_tiles),
        "stop_reasons": list(runtime.stop_reasons),
    }


def serialize_phase1_diagnostics(
    search_target: SearchTarget,
    query_pool: list[DiscoveryQueryPlan],
) -> dict[str, object]:
    return {
        "query_mode": "manual_exact",
        "raw_query": search_target.raw_query,
        "discovery_query": search_target.discovery_query,
        "query_count": len(query_pool),
        "frontier_mode": FRONTIER_MODE_RAW_ONLY,
    }


def deserialize_query_runtime(payload: object) -> DiscoveryQueryRuntime:
    if not isinstance(payload, dict):
        return DiscoveryQueryRuntime()
    return DiscoveryQueryRuntime(
        base_results_url=normalize_space(payload.get("base_results_url")),  # type: ignore[arg-type]
        tiles=payload.get("tiles") if isinstance(payload.get("tiles"), list) else None,  # type: ignore[arg-type]
        base_complete=bool(payload.get("base_complete")),
        next_tile_index=max(0, int(payload.get("next_tile_index") or 0)),
        current_tile_index=payload.get("current_tile_index") if isinstance(payload.get("current_tile_index"), int) else None,
        cumulative_unique_gain=max(0, int(payload.get("cumulative_unique_gain") or 0)),
        tile_retry_counts={
            normalize_space(str(key)): int(value)
            for key, value in (payload.get("tile_retry_counts") or {}).items()  # type: ignore[union-attr]
            if normalize_space(str(key))
        }
        if isinstance(payload.get("tile_retry_counts"), dict)
        else {},
        consecutive_low_yield_tiles=max(0, int(payload.get("consecutive_low_yield_tiles") or 0)),
        consecutive_zero_yield_tiles=max(0, int(payload.get("consecutive_zero_yield_tiles") or 0)),
        productive_tiles=max(0, int(payload.get("productive_tiles") or 0)),
        skipped_tiles=[
            normalize_space(str(item))
            for item in (payload.get("skipped_tiles") or [])
            if normalize_space(str(item))
        ]
        if isinstance(payload.get("skipped_tiles"), list)
        else [],
        stop_reasons=[
            normalize_space(str(item))
            for item in (payload.get("stop_reasons") or [])
            if normalize_space(str(item))
        ]
        if isinstance(payload.get("stop_reasons"), list)
        else [],
    )


def collect_discovery_dedupe_keys(listings: list[dict[str, str]]) -> dict[str, list[str]]:
    place_ids: list[str] = []
    urls: list[str] = []
    result_ids: list[str] = []
    fingerprints: list[str] = []
    seen_values: set[str] = set()
    for listing in listings:
        for bucket, value in (
            (place_ids, normalize_space(listing.get("place_id") or listing.get("Place ID"))),
            (urls, canonicalize_listing_url(listing.get("url") or listing.get("Source URL"))),
            (result_ids, normalize_space(listing.get("data_result_id"))),
            (result_ids, normalize_space(listing.get("data_cid"))),
            (fingerprints, build_listing_fingerprint(listing)),
        ):
            key = f"{id(bucket)}::{value}"
            if not value or key in seen_values:
                continue
            seen_values.add(key)
            bucket.append(value)
    return {
        "place_ids": place_ids,
        "urls": urls,
        "result_ids": result_ids,
        "fingerprints": fingerprints,
    }


def write_phase1_checkpoint(
    checkpoint_path: Path,
    *,
    search_target: SearchTarget,
    query_pool: list[DiscoveryQueryPlan],
    locality_phrases: list[str],
    completed_query_indices: set[int],
    all_listings: list[dict[str, str]],
    seen_ids: set[str],
    reason: str,
    active_query_index: int | None = None,
    query_runtimes: dict[int, DiscoveryQueryRuntime] | None = None,
) -> None:
    payload = {
        "saved_at": datetime.now().isoformat(timespec="seconds"),
        "reason": reason,
        "active_query_index": active_query_index,
        "search_target": serialize_search_target(search_target),
        "diagnostics": serialize_phase1_diagnostics(search_target, query_pool),
        "query_pool": serialize_query_pool(query_pool),
        "manual_query_inputs": [search_target.raw_query],
        "completed_query_indices": sorted(completed_query_indices),
        "completed_query_texts": [query_pool[index - 1].query for index in sorted(completed_query_indices)],
        "query_runtimes": {
            str(index): serialize_query_runtime(runtime)
            for index, runtime in sorted((query_runtimes or {}).items())
        },
        "deduped_discovered_listings": dedupe_discovered_listings(list(all_listings), stage_label="[phase-1]", log_summary=False),
        "seen_ids": sorted(seen_ids),
        "dedupe_keys": collect_discovery_dedupe_keys(all_listings),
    }
    checkpoint_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def load_phase1_checkpoint(
    checkpoint_path: Path,
    query_pool: list[DiscoveryQueryPlan],
) -> tuple[list[dict[str, str]], set[str], set[int], dict[int, DiscoveryQueryRuntime], int | None]:
    if not checkpoint_path.exists():
        return [], set(), set(), {}, None

    try:
        payload = json.loads(checkpoint_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return [], set(), set(), {}, None

    if not isinstance(payload, dict):
        return [], set(), set(), {}, None

    checkpoint_queries = [
        normalize_query_phrase(item.get("query"))
        for item in payload.get("query_pool", [])
        if isinstance(item, dict)
    ]
    current_queries = [normalize_query_phrase(item.query) for item in query_pool]
    if checkpoint_queries and checkpoint_queries != current_queries:
        log("[phase-1] Existing checkpoint query pool no longer matches current frontier; ignoring stale checkpoint")
        return [], set(), set(), {}, None

    stored_listings = payload.get("deduped_discovered_listings")
    all_listings = stored_listings if isinstance(stored_listings, list) else []
    seen_ids = {
        normalize_space(str(item))
        for item in payload.get("seen_ids", [])
        if normalize_space(str(item))
    }
    completed_query_indices = {
        int(item)
        for item in payload.get("completed_query_indices", [])
        if isinstance(item, int) and 1 <= int(item) <= len(query_pool)
    }
    query_runtimes = {
        int(index): deserialize_query_runtime(runtime_payload)
        for index, runtime_payload in (payload.get("query_runtimes") or {}).items()
        if str(index).isdigit()
    }
    active_query_index = payload.get("active_query_index") if isinstance(payload.get("active_query_index"), int) else None

    for listing in all_listings:
        listing_id = normalize_space(listing.get("id") or listing.get("Discovery ID"))
        if listing_id:
            seen_ids.add(listing_id)

    return all_listings, seen_ids, completed_query_indices, query_runtimes, active_query_index


def format_location_query(topic: str, preposition: str, location_phrase: str, country_hint: str = "") -> str:
    normalized_topic = normalize_query_phrase(topic)
    normalized_location = normalize_query_phrase(location_phrase)
    if not normalized_topic or not normalized_location:
        return ""

    folded_location = fold_text(normalized_location)
    if country_hint and fold_text(country_hint) not in folded_location:
        normalized_location = f"{normalized_location}, {country_hint}"

    return normalize_space(f"{normalized_topic} {preposition} {normalized_location}")


def build_locality_query_phrase(locality_phrase: str, search_target: SearchTarget) -> str:
    locality = normalize_query_phrase(locality_phrase)
    city = normalize_query_phrase(search_target.city)
    if not locality:
        return city
    if not city:
        return locality
    return normalize_space(f"{locality}, {city}")


def build_maps_search_url(query: str, place_id: str = "") -> str:
    encoded_query = quote_plus(normalize_space(query))
    if place_id.startswith("ChI"):
        return f"https://www.google.com/maps/search/?api=1&query={encoded_query}&query_place_id={quote_plus(place_id)}"
    return f"https://www.google.com/maps/search/?api=1&query={encoded_query}"


def parse_place_id(*urls: str | None) -> str:
    patterns = [
        r"!19s(ChI[^!?&]+)",
        r"!1s(ChI[^!?&]+)",
        r"ftid=([^&#]+)",
        r"!1s(0x[0-9a-f]+:0x[0-9a-f]+)",
        r"!16s(/?g/[^!?&]+)",
    ]

    for raw_url in urls:
        if not raw_url:
            continue
        decoded_url = unquote(raw_url)
        for pattern in patterns:
            match = re.search(pattern, decoded_url, flags=re.IGNORECASE)
            if match:
                return match.group(1).lstrip("/")

    return ""


def extract_card_name_from_snapshot(snapshot: dict[str, str]) -> str:
    name = normalize_space(snapshot.get("ariaLabel"))
    if name:
        return name

    lines = meaningful_lines(snapshot.get("text"))
    return lines[0] if lines else ""


def build_listing_record_from_snapshot(snapshot: dict[str, str]) -> dict[str, str] | None:
    href = normalize_space(snapshot.get("href"))
    if not href:
        return None

    place_id = parse_place_id(href)
    url = canonicalize_listing_url(href)
    data_result_id = normalize_space(snapshot.get("dataResultId"))
    data_cid = normalize_space(snapshot.get("dataCid"))
    listing_id = place_id or data_result_id or data_cid or url
    if not listing_id:
        return None

    return {
        "id": listing_id,
        "name": extract_card_name_from_snapshot(snapshot),
        "url": url,
        "place_id": place_id,
        "data_result_id": data_result_id,
        "data_cid": data_cid,
        "card_text": normalize_space(snapshot.get("text")),
        "card_aria_label": normalize_space(snapshot.get("ariaLabel")),
    }


def read_visible_result_cards(driver: webdriver.Chrome, feed: WebElement) -> list[dict[str, str]]:
    snapshots = driver.execute_script(VISIBLE_RESULTS_JS, feed) or []
    visible_cards: list[dict[str, str]] = []

    for snapshot in snapshots:
        if not snapshot.get("visible"):
            continue
        listing = build_listing_record_from_snapshot(snapshot)
        if listing is not None:
            visible_cards.append(listing)

    return visible_cards


def get_fresh_results_feed(
    driver: webdriver.Chrome,
    feed: WebElement | None = None,
    timeout: int = 8,
) -> WebElement:
    if feed is not None:
        try:
            _ = feed.tag_name
            return feed
        except StaleElementReferenceException:
            pass

    return wait_for_results_feed(driver, timeout=timeout)


def get_feed_scroll_state(driver: webdriver.Chrome, feed: WebElement) -> dict[str, float]:
    scroll_top, scroll_height, client_height = driver.execute_script(
        "return [arguments[0].scrollTop, arguments[0].scrollHeight, arguments[0].clientHeight];",
        feed,
    )
    scroll_top = float(scroll_top or 0.0)
    scroll_height = float(scroll_height or 0.0)
    client_height = float(client_height or 0.0)
    return {
        "scroll_top": scroll_top,
        "scroll_height": scroll_height,
        "client_height": client_height,
        "max_top": max(0.0, scroll_height - client_height),
    }


def get_feed_scroll_metrics(driver: webdriver.Chrome, feed: WebElement) -> tuple[float, float, float]:
    state = get_feed_scroll_state(driver, feed)
    return state["scroll_top"], state["max_top"], state["client_height"]


def scroll_feed_to(driver: webdriver.Chrome, feed: WebElement, target_top: float) -> None:
    _, max_top, _ = get_feed_scroll_metrics(driver, feed)
    bounded_top = max(0.0, min(float(target_top), max_top))
    driver.execute_script("arguments[0].scrollTop = arguments[1];", feed, bounded_top)
    human_pause(0.45)


def scroll_feed(
    driver: webdriver.Chrome,
    feed: WebElement,
    step_range: tuple[int, int],
) -> bool:
    start_top, max_top, _ = get_feed_scroll_metrics(driver, feed)
    if start_top >= max_top - 4:
        return False

    delta = random.randint(*step_range)
    target_top = min(start_top + delta, max_top)
    if abs(target_top - start_top) < 4:
        return False

    scroll_feed_to(driver, feed, target_top)
    end_top, _, _ = get_feed_scroll_metrics(driver, feed)
    return abs(end_top - start_top) > 4


def feed_has_end_of_results_marker(feed: WebElement) -> bool:
    try:
        normalized_text = normalize_space(feed.text).casefold()
    except StaleElementReferenceException:
        return False

    return any(
        marker in normalized_text
        for marker in (
            "you've reached the end",
            "youve reached the end",
            "reached the end of the list",
        )
    )


def has_end_of_results_marker(driver: webdriver.Chrome) -> bool:
    try:
        feed = wait_for_results_feed(driver, timeout=4)
        return feed_has_end_of_results_marker(feed)
    except TimeoutException:
        return False


def query_preserves_topic(query: str, search_target: SearchTarget) -> bool:
    folded_query = fold_text(query)
    folded_topic = fold_text(search_target.topic or search_target.raw_query)
    if folded_topic and folded_topic not in folded_query:
        return False

    topic_tokens = {token for token in folded_topic.split() if token}
    query_tokens = {token for token in folded_query.split() if token}
    other_category_tokens = {
        token
        for token in query_tokens
        if token in CATEGORY_HINT_WORDS and token not in topic_tokens and singularize_category_token(token) not in topic_tokens
    }
    return not other_category_tokens


def build_location_query_string(
    topic: str,
    location: str,
    template: str,
) -> str:
    normalized_topic = normalize_query_phrase(topic)
    plural_topic = pluralize_topic_phrase(normalized_topic)
    normalized_location = normalize_query_phrase(location)
    return normalize_space(
        template.format(
            topic=normalized_topic,
            plural_topic=plural_topic or normalized_topic,
            location=normalized_location,
        )
    )


def build_topic_lexical_variants(search_target: SearchTarget, expansion: DiscoveryExpansion) -> list[str]:
    base_topic = normalize_query_phrase(search_target.topic or search_target.raw_query)
    variants: list[str] = []
    seen: set[str] = set()
    for item in (base_topic, pluralize_topic_phrase(base_topic), *expansion.lexical_variants):
        normalized_item = normalize_query_phrase(item)
        if not normalized_item:
            continue
        if not query_preserves_topic(normalized_item, search_target):
            continue
        dedupe_key = fold_text(normalized_item)
        if dedupe_key in seen:
            continue
        seen.add(dedupe_key)
        variants.append(normalized_item)
    return variants or ([base_topic] if base_topic else [])


def generated_query_is_redundant(
    query: str,
    search_target: SearchTarget,
    location_label: str = "",
) -> bool:
    normalized_query = normalize_query_phrase(query)
    folded_query = fold_text(normalized_query)
    folded_raw = fold_text(search_target.raw_query)
    folded_location = fold_text(location_label)
    folded_topic = fold_text(search_target.topic)
    if not normalized_query:
        return True
    if folded_query == folded_raw:
        return True
    if folded_location:
        if folded_location == folded_raw:
            return True
        if normalized_similarity(location_label, search_target.raw_query) >= 0.9:
            return True
        if folded_topic and folded_topic in folded_location:
            return True
    return False


def build_raw_only_query_pool(
    search_target: SearchTarget,
    expansion: DiscoveryExpansion,
) -> list[DiscoveryQueryPlan]:
    query_pool: list[DiscoveryQueryPlan] = []
    seen: set[str] = set()
    del expansion

    def add_query(query: str, source_type: str, score: float) -> None:
        normalized_query = normalize_query_phrase(query)
        dedupe_key = fold_text(normalized_query)
        if not normalized_query or dedupe_key in seen:
            return
        if source_type != "base" and any(preposition in dedupe_key.split() for preposition in QUERY_LOCATION_PREPOSITIONS):
            return
        seen.add(dedupe_key)
        query_pool.append(
            DiscoveryQueryPlan(
                query=normalized_query,
                source_type=source_type,
                family="raw",
                location_label="",
                score=score,
            )
        )

    add_query(search_target.raw_query, "base", 100.0)
    query_pool.sort(key=lambda item: (-item.score, item.source_type, item.query))
    return query_pool[:DISCOVERY_QUERY_POOL_LIMIT]


def build_maps_safe_query_variants(
    search_target: SearchTarget,
    metro_candidates: list[MetroLocationCandidate],
    expansion: DiscoveryExpansion,
) -> list[DiscoveryQueryPlan]:
    del expansion
    query_pool: list[DiscoveryQueryPlan] = []
    seen_queries: set[str] = set()
    topic_variants = build_topic_lexical_variants(search_target, DiscoveryExpansion())

    def add_query(query: str, source_type: str, family: str, location_label: str, score: float) -> None:
        normalized_query = normalize_query_phrase(query)
        if not normalized_query or not query_preserves_topic(normalized_query, search_target):
            return
        if source_type != "base" and location_label and generated_query_is_redundant(normalized_query, search_target, location_label):
            return
        dedupe_key = fold_text(normalized_query)
        if dedupe_key in seen_queries or len(query_pool) >= DISCOVERY_QUERY_POOL_LIMIT:
            return
        seen_queries.add(dedupe_key)
        query_pool.append(
            DiscoveryQueryPlan(
                query=normalized_query,
                source_type=source_type,
                family=family,
                location_label=location_label,
                score=score,
            )
        )

    base_query = search_target.discovery_query or search_target.raw_query
    add_query(base_query, "base", "city", search_target.city or "", 100.0)

    for candidate_index, candidate in enumerate(metro_candidates):
        templates = MAPS_QUERY_CITY_VARIANTS if candidate.kind == "city" else MAPS_QUERY_LOCALITY_VARIANTS
        location_value = (
            candidate.name
            if candidate.kind == "city"
            else build_locality_query_phrase(candidate.name, search_target)
        )
        for template_index, template in enumerate(templates):
            for topic_index, topic_variant in enumerate(topic_variants[:3]):
                score = 90.0 - candidate_index - (template_index * 0.6) - (topic_index * 0.25)
                add_query(
                    build_location_query_string(topic_variant, location_value, template),
                    candidate.kind,
                    candidate.kind,
                    candidate.name,
                    score + candidate.relevance,
                )

    query_pool.sort(key=lambda item: (-item.score, item.source_type, item.query))
    return query_pool[:DISCOVERY_QUERY_POOL_LIMIT]


def build_discovery_query_pool(
    search_target: SearchTarget,
    metro_candidates: list[MetroLocationCandidate],
    expansion: DiscoveryExpansion,
) -> list[DiscoveryQueryPlan]:
    del metro_candidates
    return build_raw_only_query_pool(search_target, expansion)


def determine_frontier_mode(
    search_target: SearchTarget,
    query_pool: list[DiscoveryQueryPlan],
) -> str:
    if not search_target.city:
        return FRONTIER_MODE_RAW_ONLY
    if any(item.family in {"district", "municipality"} for item in query_pool):
        return FRONTIER_MODE_METRO_EXPANSION
    return FRONTIER_MODE_CITY_EXPANSION


def prepare_discovery_campaign(query: str) -> tuple[SearchTarget, list[DiscoveryQueryPlan], list[str]]:
    search_target = parse_search_target(query)
    query_pool = [
        DiscoveryQueryPlan(
            query=search_target.discovery_query,
            source_type="manual",
            family="manual",
            location_label="",
            score=100.0,
        )
    ]
    locality_phrases: list[str] = []
    if not query_pool:
        raise RuntimeError("Manual discovery query list is empty.")

    log("[phase-1] Manual discovery mode enabled: exact query passthrough")
    for index, item in enumerate(query_pool, start=1):
        log(f"[phase-1] query {index:02d}/{len(query_pool):02d} [{item.source_type}] {item.query}")

    return search_target, query_pool, locality_phrases


def cleaned_listing_card_text(value: str | None) -> str:
    return normalize_space(" | ".join(meaningful_lines(value)))


def build_listing_fingerprint(listing: dict[str, str]) -> str:
    normalized_name = normalize_listing_name(listing.get("name") or listing.get("Discovery Name"))
    normalized_card_text = cleaned_listing_card_text(listing.get("card_text"))
    if not normalized_name or not normalized_card_text:
        return ""
    return f"{normalized_name}|{normalized_card_text}"


def resequence_discovered_listings(listings: list[dict[str, str]]) -> list[dict[str, str]]:
    for index, listing in enumerate(listings, start=1):
        listing["sequence"] = index
    return listings


def dedupe_discovered_listings(
    listings: list[dict[str, str]],
    *,
    stage_label: str = "[phase-1]",
    log_summary: bool = True,
) -> list[dict[str, str]]:
    deduped_listings: list[dict[str, str]] = []
    seen_place_ids: set[str] = set()
    seen_urls: set[str] = set()
    seen_result_ids: set[str] = set()
    seen_fingerprints: set[str] = set()

    for listing in listings:
        place_id = normalize_space(listing.get("place_id") or listing.get("Place ID"))
        canonical_url = canonicalize_listing_url(listing.get("url") or listing.get("Source URL"))
        data_result_id = normalize_space(listing.get("data_result_id"))
        data_cid = normalize_space(listing.get("data_cid"))
        fingerprint = build_listing_fingerprint(listing)

        duplicate_reason = ""
        if place_id and place_id in seen_place_ids:
            duplicate_reason = "place_id"
        elif canonical_url and canonical_url in seen_urls:
            duplicate_reason = "url"
        elif data_result_id and data_result_id in seen_result_ids:
            duplicate_reason = "data_result_id"
        elif data_cid and data_cid in seen_result_ids:
            duplicate_reason = "data_cid"
        elif fingerprint and fingerprint in seen_fingerprints:
            duplicate_reason = "fingerprint"

        if duplicate_reason:
            continue

        deduped_listings.append(listing)
        if place_id:
            seen_place_ids.add(place_id)
        if canonical_url:
            seen_urls.add(canonical_url)
        if data_result_id:
            seen_result_ids.add(data_result_id)
        if data_cid:
            seen_result_ids.add(data_cid)
        if fingerprint:
            seen_fingerprints.add(fingerprint)

    resequence_discovered_listings(deduped_listings)
    if log_summary:
        log(f"{stage_label} Deduped discovered listings: before={len(listings)} after={len(deduped_listings)}")
    return deduped_listings


def append_new_listings_from_cards(
    cards: list[dict[str, str]],
    all_listings: list[dict[str, str]],
    seen_ids: set[str],
    search_target: SearchTarget,
    context_label: str,
    discovery_query: str,
    source_type: str,
    lock: threading.Lock | None = None,
) -> dict[str, int]:
    stats = {"raw": 0, "accepted": 0, "provisional": 0, "rejected": 0}

    def append_listing(listing: dict[str, str]) -> None:
        listing_id = listing.get("id")
        if not listing_id or listing_id in seen_ids:
            return

        stats["raw"] += 1
        seen_ids.add(listing_id)
        listing_record = listing.copy()
        listing_record["sequence"] = len(all_listings) + 1
        listing_record["search_query_seed"] = search_target.raw_query
        listing_record["search_city"] = search_target.city
        listing_record["search_query"] = build_listing_search_query(listing_record)
        listing_record["discovery_context"] = context_label
        listing_record["discovery_query"] = discovery_query
        listing_record["discovery_source_type"] = source_type
        listing_record["city_validation_required"] = "0"
        listing_record["city_match_status"] = "accepted"
        all_listings.append(listing_record)
        stats["accepted"] += 1

    for listing in cards:
        if lock is None:
            append_listing(listing)
            continue
        with lock:
            append_listing(listing)

    return stats


def get_discovery_listing_total(
    all_listings: list[dict[str, str]],
    lock: threading.Lock | None = None,
) -> int:
    if lock is None:
        return len(all_listings)
    with lock:
        return len(all_listings)


def scroll_feed_to_bottom_and_wait(
    driver: webdriver.Chrome,
    feed: WebElement,
    previous_scroll_height: float,
    previous_visible_ids: set[str],
    timeout: float = DISCOVERY_LOAD_WAIT_TIMEOUT,
) -> tuple[WebElement, list[dict[str, str]], dict[str, float], bool]:
    feed = get_fresh_results_feed(driver, feed)
    driver.execute_script("arguments[0].scrollTop = arguments[0].scrollHeight;", feed)
    time.sleep(random.uniform(0.25, 0.45))

    deadline = time.time() + timeout
    panel_changed = False

    while time.time() < deadline:
        feed = get_fresh_results_feed(driver, feed)
        cards = read_visible_result_cards(driver, feed)
        state = get_feed_scroll_state(driver, feed)
        current_visible_ids = {card["id"] for card in cards}

        if (
            state["scroll_height"] > previous_scroll_height + 4
            or current_visible_ids != previous_visible_ids
            or feed_has_end_of_results_marker(feed)
        ):
            panel_changed = True
            break

        time.sleep(DISCOVERY_LOAD_POLL_INTERVAL)

    feed = get_fresh_results_feed(driver, feed)
    cards = read_visible_result_cards(driver, feed)
    state = get_feed_scroll_state(driver, feed)
    return feed, cards, state, panel_changed


def bounce_feed_up(driver: webdriver.Chrome, feed: WebElement) -> WebElement:
    feed = get_fresh_results_feed(driver, feed)
    state = get_feed_scroll_state(driver, feed)
    if state["scroll_top"] <= 0:
        return feed

    bounce_distance = min(
        int(state["scroll_top"]),
        max(
            DISCOVERY_BOUNCE_BACK_RANGE[0],
            min(DISCOVERY_BOUNCE_BACK_RANGE[1], int(state["client_height"] * 0.35)),
        ),
    )
    if bounce_distance <= 0:
        return feed

    driver.execute_script(
        "arguments[0].scrollTop = Math.max(0, arguments[0].scrollTop - arguments[1]);",
        feed,
        bounce_distance,
    )
    time.sleep(random.uniform(0.15, 0.3))
    return get_fresh_results_feed(driver, feed)


def parse_maps_search_viewport(url: str | None) -> tuple[float, float, int] | None:
    raw_url = normalize_space(url)
    if not raw_url:
        return None

    match = re.search(r"/@([-0-9.]+),([-0-9.]+),([-0-9.]+)z", raw_url)
    if not match:
        return None

    try:
        latitude = float(match.group(1))
        longitude = float(match.group(2))
        zoom = int(round(float(match.group(3))))
    except ValueError:
        return None

    return latitude, longitude, zoom


def build_maps_tile_url(base_url: str, latitude: float, longitude: float, zoom: int) -> str:
    return re.sub(
        r"/@[-0-9.]+,[-0-9.]+,[-0-9.]+z",
        f"/@{latitude:.6f},{longitude:.6f},{zoom}z",
        normalize_space(base_url),
        count=1,
    )


def get_map_viewport_metrics(driver: webdriver.Chrome) -> dict[str, float]:
    viewport = wait_for_map_viewport(driver, timeout=20)
    width, height = driver.execute_script(
        """
        const rect = arguments[0].getBoundingClientRect();
        return [rect.width || 0, rect.height || 0];
        """,
        viewport,
    )
    return {
        "width": max(1.0, float(width or 0.0)),
        "height": max(1.0, float(height or 0.0)),
    }


def build_tile_stage_plan(base_zoom: int) -> list[tuple[int, int]]:
    stage_radius_by_zoom: dict[int, int] = {}
    for zoom_delta, radius in DISCOVERY_TILE_STAGE_PLAN:
        zoom = max(DISCOVERY_TILE_MIN_ZOOM, int(base_zoom) - int(zoom_delta))
        stage_radius_by_zoom[zoom] = max(radius, stage_radius_by_zoom.get(zoom, 0))

    return sorted(stage_radius_by_zoom.items(), key=lambda item: item[0], reverse=True)


def build_tile_grid_positions(radius: int) -> list[tuple[int, int]]:
    positions: list[tuple[int, int]] = []
    for ring in range(1, radius + 1):
        for dy in range(-ring, ring + 1):
            for dx in range(-ring, ring + 1):
                if max(abs(dx), abs(dy)) != ring:
                    continue
                positions.append((dx, dy))

    positions.sort(
        key=lambda item: (
            max(abs(item[0]), abs(item[1])),
            abs(item[0]) + abs(item[1]),
            abs(item[1]),
            abs(item[0]),
            item[1],
            item[0],
        )
    )
    return positions


def build_discovery_tiles(
    base_url: str,
    base_latitude: float,
    base_longitude: float,
    base_zoom: int,
    map_width: float,
    map_height: float,
) -> list[dict[str, str | int | float]]:
    tiles: list[dict[str, str | int | float]] = []
    seen_urls: set[str] = set()
    cosine_latitude = max(0.2, math.cos(math.radians(base_latitude)))

    for zoom, radius in build_tile_stage_plan(base_zoom):
        meters_per_pixel = 156543.03392 * cosine_latitude / (2 ** zoom)
        horizontal_meters = map_width * meters_per_pixel * DISCOVERY_TILE_OVERLAP_RATIO
        vertical_meters = map_height * meters_per_pixel * DISCOVERY_TILE_OVERLAP_RATIO
        latitude_step = vertical_meters / 111320.0
        longitude_step = horizontal_meters / (111320.0 * cosine_latitude)

        for grid_x, grid_y in build_tile_grid_positions(radius):
            latitude = base_latitude - (grid_y * latitude_step)
            longitude = base_longitude + (grid_x * longitude_step)
            tile_url = build_maps_tile_url(base_url, latitude, longitude, zoom)
            if not tile_url or tile_url in seen_urls:
                continue

            seen_urls.add(tile_url)
            ring_distance = max(abs(grid_x), abs(grid_y))
            tiles.append(
                {
                    "url": tile_url,
                    "label": f"z{zoom} ({grid_x:+d},{grid_y:+d})",
                    "zoom": zoom,
                    "grid_x": grid_x,
                    "grid_y": grid_y,
                    "latitude": latitude,
                    "longitude": longitude,
                    "ring_distance": ring_distance,
                    "priority": max(1.0, 50.0 - (ring_distance * 4.0) - ((base_zoom - zoom) * 3.0)),
                    "status": "pending",
                    "deeper_pass_used": False,
                }
            )

    return tiles


class DiscoveryRecoveryError(RuntimeError):
    pass


def choose_next_active_tile(runtime: DiscoveryQueryRuntime) -> tuple[int, dict[str, str | int | float]] | None:
    tiles = runtime.tiles or []
    active_tiles: list[tuple[int, dict[str, str | int | float]]] = []
    for index, tile in enumerate(tiles):
        if normalize_space(str(tile.get("status") or "pending")) not in {"pending", "retry"}:
            continue
        active_tiles.append((index, tile))
    if not active_tiles:
        return None
    active_tiles.sort(
        key=lambda item: (
            -float(item[1].get("priority") or 0.0),
            int(item[1].get("ring_distance") or 0),
            -int(item[1].get("zoom") or 0),
            item[0],
        )
    )
    return active_tiles[0]


def mark_tile_status(tile: dict[str, str | int | float], status: str) -> None:
    tile["status"] = status


def schedule_deeper_tile_pass(
    runtime: DiscoveryQueryRuntime,
    tile: dict[str, str | int | float],
    base_url: str,
    base_zoom: int,
) -> None:
    if bool(tile.get("deeper_pass_used")):
        return

    current_zoom = int(tile.get("zoom") or base_zoom)
    deeper_zoom = min(base_zoom, current_zoom + DISCOVERY_TILE_DEEPER_ZOOM_BOOST)
    if deeper_zoom <= current_zoom:
        return

    latitude = float(tile.get("latitude") or 0.0)
    longitude = float(tile.get("longitude") or 0.0)
    tile_url = build_maps_tile_url(base_url, latitude, longitude, deeper_zoom)
    if not tile_url:
        return

    existing_urls = {normalize_space(str(item.get("url"))) for item in (runtime.tiles or [])}
    if tile_url in existing_urls:
        tile["deeper_pass_used"] = True
        return

    deeper_tile = {
        "url": tile_url,
        "label": f"z{deeper_zoom} ({int(tile.get('grid_x') or 0):+d},{int(tile.get('grid_y') or 0):+d}) deep",
        "zoom": deeper_zoom,
        "grid_x": int(tile.get("grid_x") or 0),
        "grid_y": int(tile.get("grid_y") or 0),
        "latitude": latitude,
        "longitude": longitude,
        "ring_distance": int(tile.get("ring_distance") or 0),
        "priority": float(tile.get("priority") or 0.0) + 5.0,
        "status": "pending",
        "deeper_pass_used": True,
    }
    tile["deeper_pass_used"] = True
    runtime.tiles = (runtime.tiles or []) + [deeper_tile]


def collect_listings_from_current_feed(
    driver: webdriver.Chrome,
    search_target: SearchTarget,
    all_listings: list[dict[str, str]],
    seen_ids: set[str],
    discovery_query: str,
    source_type: str,
    context_label: str = "base",
    lock: threading.Lock | None = None,
) -> dict[str, int]:
    feed = wait_for_results_feed(driver, timeout=30)
    driver.execute_script("arguments[0].scrollTop = 0;", feed)
    time.sleep(random.uniform(0.15, 0.3))

    no_new_scrolls = 0
    stagnant_height_scrolls = 0
    end_marker_confirmations = 0
    low_gain_mode = False
    low_gain_bounce_pending = False
    low_gain_bounce_used = False

    initial_cards = read_visible_result_cards(driver, feed)
    totals = {"raw": 0, "accepted": 0, "provisional": 0, "rejected": 0}
    initial_stats = append_new_listings_from_cards(
        initial_cards,
        all_listings,
        seen_ids,
        search_target,
        context_label,
        discovery_query,
        source_type,
        lock=lock,
    )
    for key in totals:
        totals[key] += initial_stats[key]
    if initial_stats["raw"]:
        log(
            f"[phase-1] {context_label} raw={initial_stats['raw']} accepted={initial_stats['accepted']} "
            f"provisional={initial_stats['provisional']} total={get_discovery_listing_total(all_listings, lock)}"
        )

    previous_state = get_feed_scroll_state(driver, feed)
    previous_visible_ids = {card["id"] for card in initial_cards}
    scroll_round = 0

    while True:
        scroll_round += 1
        round_start_height = previous_state["scroll_height"]
        stats_this_round = {"raw": 0, "accepted": 0, "provisional": 0, "rejected": 0}

        feed, cards, current_state, panel_changed = scroll_feed_to_bottom_and_wait(
            driver,
            feed,
            previous_state["scroll_height"],
            previous_visible_ids,
        )
        current_stats = append_new_listings_from_cards(
            cards,
            all_listings,
            seen_ids,
            search_target,
            context_label,
            discovery_query,
            source_type,
            lock=lock,
        )
        for key in totals:
            totals[key] += current_stats[key]
            stats_this_round[key] += current_stats[key]
        previous_visible_ids = {card["id"] for card in cards}
        previous_state = current_state

        regular_bounce = (
            scroll_round % 4 == 0
            and not low_gain_mode
            and no_new_scrolls == 0
            and stagnant_height_scrolls == 0
        )
        final_low_gain_bounce = low_gain_mode and low_gain_bounce_pending and not low_gain_bounce_used
        should_bounce = regular_bounce or final_low_gain_bounce
        if should_bounce:
            if final_low_gain_bounce:
                log(
                    f"[phase-1] {context_label} running final recovery bounce after low-gain start | "
                    f"pass={scroll_round} total={get_discovery_listing_total(all_listings, lock)}"
                )
            feed = bounce_feed_up(driver, feed)
            bounce_cards = read_visible_result_cards(driver, feed)
            bounce_stats = append_new_listings_from_cards(
                bounce_cards,
                all_listings,
                seen_ids,
                search_target,
                context_label,
                discovery_query,
                source_type,
                lock=lock,
            )
            for key in totals:
                totals[key] += bounce_stats[key]
                stats_this_round[key] += bounce_stats[key]

            bounce_state = get_feed_scroll_state(driver, feed)
            bounce_visible_ids = {card["id"] for card in bounce_cards}
            feed, cards, current_state, bounce_changed = scroll_feed_to_bottom_and_wait(
                driver,
                feed,
                bounce_state["scroll_height"],
                bounce_visible_ids,
            )
            final_bounce_stats = append_new_listings_from_cards(
                cards,
                all_listings,
                seen_ids,
                search_target,
                context_label,
                discovery_query,
                source_type,
                lock=lock,
            )
            for key in totals:
                totals[key] += final_bounce_stats[key]
                stats_this_round[key] += final_bounce_stats[key]
            previous_visible_ids = {card["id"] for card in cards}
            previous_state = current_state
            panel_changed = panel_changed or bounce_changed
            if final_low_gain_bounce:
                low_gain_bounce_pending = False
                low_gain_bounce_used = True

        discovered_this_round = stats_this_round["accepted"]
        if discovered_this_round > 0:
            no_new_scrolls = 0
            log(
                f"[phase-1] {context_label} pass {scroll_round}: raw={stats_this_round['raw']} "
                f"accepted={stats_this_round['accepted']} "
                f"total={get_discovery_listing_total(all_listings, lock)}"
            )
        else:
            no_new_scrolls += 1

        if previous_state["scroll_height"] > round_start_height + 4:
            stagnant_height_scrolls = 0
        else:
            stagnant_height_scrolls += 1

        if feed_has_end_of_results_marker(feed):
            end_marker_confirmations += 1
        else:
            end_marker_confirmations = 0

        repeated_zero_new = no_new_scrolls >= 2
        zero_new_with_stable_height = no_new_scrolls > 0 and stagnant_height_scrolls >= DISCOVERY_STAGNANT_HEIGHT_SCROLLS
        entering_low_gain = not low_gain_mode and (repeated_zero_new or zero_new_with_stable_height)
        if entering_low_gain:
            low_gain_mode = True
            low_gain_bounce_pending = True

        if entering_low_gain:
            low_gain_reason = (
                "repeated zero-new passes"
                if repeated_zero_new
                else "zero-new pass with stable feed height"
            )
            log(
                f"[phase-1] {context_label} entering low-gain mode | "
                f"reason={low_gain_reason} | pass={scroll_round} total={get_discovery_listing_total(all_listings, lock)}"
            )

        if (
            no_new_scrolls >= DISCOVERY_STAGNANT_SCROLLS
            and stagnant_height_scrolls >= DISCOVERY_STAGNANT_HEIGHT_SCROLLS
            and (end_marker_confirmations >= DISCOVERY_END_MARKER_CONFIRMATIONS or not panel_changed)
        ):
            stop_reasons = [
                "repeated zero-new feed passes",
                "stable feed height with no recovery",
            ]
            if end_marker_confirmations >= DISCOVERY_END_MARKER_CONFIRMATIONS:
                stop_reasons.append("end-of-results marker confirmed")
            elif not panel_changed:
                stop_reasons.append("panel did not recover")
            log(
                f"[phase-1] {context_label} stopping feed scan | "
                f"reason={'; '.join(stop_reasons)} | "
                f"no-new={no_new_scrolls}/{DISCOVERY_STAGNANT_SCROLLS} "
                f"height-stable={stagnant_height_scrolls}/{DISCOVERY_STAGNANT_HEIGHT_SCROLLS} "
                f"end-marker={end_marker_confirmations}"
            )
            break

    return totals


def collect_listings_for_query_session(
    driver: webdriver.Chrome,
    search_target: SearchTarget,
    discovery_plan: DiscoveryQueryPlan,
    runtime: DiscoveryQueryRuntime,
    all_listings: list[dict[str, str]],
    seen_ids: set[str],
    discovery_target: int | None,
    lock: threading.Lock | None = None,
) -> int:
    if not runtime.base_complete:
        runtime.base_results_url = search_maps(driver, discovery_plan.query)
        viewport = parse_maps_search_viewport(runtime.base_results_url or driver.current_url)
        if viewport is None:
            raise RuntimeError("Could not parse the Google Maps search viewport from the current URL.")

        map_metrics = get_map_viewport_metrics(driver)
        base_latitude, base_longitude, base_zoom = viewport

        base_stats = collect_listings_from_current_feed(
            driver,
            search_target,
            all_listings,
            seen_ids,
            discovery_plan.query,
            discovery_plan.source_type,
            context_label="base",
            lock=lock,
        )
        runtime.cumulative_unique_gain += int(base_stats.get("accepted") or 0)
        runtime.base_complete = True
        runtime.tiles = build_discovery_tiles(
            runtime.base_results_url or driver.current_url,
            base_latitude,
            base_longitude,
            base_zoom,
            map_metrics["width"],
            map_metrics["height"],
        )

    if discovery_target is not None and get_discovery_listing_total(all_listings, lock) >= discovery_target:
        return runtime.cumulative_unique_gain

    viewport = parse_maps_search_viewport(runtime.base_results_url or driver.current_url)
    base_zoom = viewport[2] if viewport is not None else DISCOVERY_TILE_MIN_ZOOM

    while True:
        if discovery_target is not None and get_discovery_listing_total(all_listings, lock) >= discovery_target:
            break

        next_tile = choose_next_active_tile(runtime)
        if next_tile is None:
            break

        tile_index, tile = next_tile
        runtime.current_tile_index = tile_index
        max_grid_distance = max(abs(int(tile["grid_x"])), abs(int(tile["grid_y"])))
        if max_grid_distance > 2:
            log(
                f"[phase-1] [{discovery_plan.source_type}] {discovery_plan.query} | "
                f"tile {tile_index + 1}/{len(runtime.tiles or [])} {tile['label']} -> skipped (outside city radius)"
            )
            mark_tile_status(tile, "skipped")
            runtime.skipped_tiles.append(str(tile["label"]))
            runtime.stop_reasons.append("tile_skipped_after_retries")
            continue

        tile_url = str(tile["url"])
        tile_label = str(tile["label"])
        mark_tile_status(tile, "retry")
        driver.get(tile_url)
        time.sleep(random.uniform(0.9, 1.4))

        try:
            tile_stats = collect_listings_from_current_feed(
                driver,
                search_target,
                all_listings,
                seen_ids,
                discovery_plan.query,
                discovery_plan.source_type,
                context_label=tile_label,
                lock=lock,
            )
        except TimeoutException:
            tile_retry_key = normalize_space(tile_label)
            retry_count = runtime.tile_retry_counts.get(tile_retry_key, 0) + 1
            runtime.tile_retry_counts[tile_retry_key] = retry_count
            runtime.stop_reasons.append("tile_retry")
            if retry_count > DISCOVERY_TILE_RETRY_LIMIT:
                mark_tile_status(tile, "skipped")
                runtime.skipped_tiles.append(tile_retry_key)
                runtime.stop_reasons.append("tile_skipped_after_retries")
                log(
                    f"[phase-1] [{discovery_plan.source_type}] {discovery_plan.query} | "
                    f"tile {tile_index + 1}/{len(runtime.tiles or [])} {tile_label} -> skipped after retries"
                )
                continue
            raise DiscoveryRecoveryError(
                f"[{discovery_plan.source_type}] {discovery_plan.query} | "
                f"tile {tile_index + 1}/{len(runtime.tiles or [])} {tile_label} -> feed timeout"
            )
        except WebDriverException as exc:
            tile_retry_key = normalize_space(tile_label)
            retry_count = runtime.tile_retry_counts.get(tile_retry_key, 0) + 1
            runtime.tile_retry_counts[tile_retry_key] = retry_count
            runtime.stop_reasons.append("tile_retry")
            if retry_count > DISCOVERY_TILE_RETRY_LIMIT:
                mark_tile_status(tile, "skipped")
                runtime.skipped_tiles.append(tile_retry_key)
                runtime.stop_reasons.append("tile_skipped_after_retries")
                log(
                    f"[phase-1] [{discovery_plan.source_type}] {discovery_plan.query} | "
                    f"tile {tile_index + 1}/{len(runtime.tiles or [])} {tile_label} -> skipped after retries"
                )
                continue
            raise DiscoveryRecoveryError(
                f"[{discovery_plan.source_type}] {discovery_plan.query} | "
                f"tile {tile_index + 1}/{len(runtime.tiles or [])} {tile_label} -> browser error: {exc.__class__.__name__}"
            ) from exc

        tiles = runtime.tiles or []
        log(
            f"[phase-1] [{discovery_plan.source_type}] {discovery_plan.query} | "
            f"tile {tile_index + 1}/{len(tiles)} {tile_label} -> "
            f"raw={tile_stats['raw']} accepted={tile_stats['accepted']} | total={get_discovery_listing_total(all_listings, lock)}"
        )
        runtime.next_tile_index = max(runtime.next_tile_index, tile_index + 1)
        mark_tile_status(tile, "complete")

        tile_gain = tile_stats["accepted"]
        runtime.cumulative_unique_gain += tile_gain
        if tile_gain == 0:
            runtime.consecutive_zero_yield_tiles += 1
        else:
            runtime.consecutive_zero_yield_tiles = 0

        if runtime.consecutive_zero_yield_tiles >= DISCOVERY_QUERY_ZERO_YIELD_TILE_LIMIT:
            log(
                f"[phase-1] [{discovery_plan.source_type}] {discovery_plan.query} | "
                f"query exhausted after {runtime.consecutive_zero_yield_tiles} zero-yield tiles | "
                f"total={get_discovery_listing_total(all_listings, lock)}"
            )
            runtime.stop_reasons.append("query_family_zero_yield_exhaustion")
            break

        if tile_gain < DISCOVERY_TILE_LOW_GAIN_THRESHOLD:
            runtime.consecutive_low_yield_tiles += 1
            tile["priority"] = max(
                DISCOVERY_TILE_MIN_PRIORITY,
                float(tile.get("priority") or 0.0) - 4.0,
            )
        else:
            runtime.consecutive_low_yield_tiles = 0
            runtime.productive_tiles += 1
            if tile_gain >= DISCOVERY_TILE_HIGH_YIELD_THRESHOLD:
                schedule_deeper_tile_pass(runtime, tile, runtime.base_results_url or driver.current_url, base_zoom)

        if (
            runtime.productive_tiles >= DISCOVERY_QUERY_MIN_PRODUCTIVE_TILES
            and runtime.consecutive_low_yield_tiles >= DISCOVERY_QUERY_LOW_YIELD_LIMIT
        ):
            log(
                f"[phase-1] [{discovery_plan.source_type}] {discovery_plan.query} | "
                f"query family exhausted after {runtime.consecutive_low_yield_tiles} low-gain tiles | "
                f"productive_tiles={runtime.productive_tiles} total={get_discovery_listing_total(all_listings, lock)}"
            )
            runtime.stop_reasons.append("query_family_low_yield_exhaustion")
            break

    return runtime.cumulative_unique_gain


def run_discovery_campaign(
    search_target: SearchTarget,
    query_pool: list[DiscoveryQueryPlan],
    locality_phrases: list[str],
    *,
    run_context: RunContext | None = None,
) -> list[dict[str, str]]:
    discovery_target = None if DISCOVERY_TARGET_RESULTS <= 0 else DISCOVERY_TARGET_RESULTS
    checkpoint_path = build_phase1_checkpoint_path(search_target.raw_query, run_context=run_context)
    all_listings, seen_ids, completed_query_indices, query_runtimes, active_query_index = load_phase1_checkpoint(
        checkpoint_path,
        query_pool,
    )

    if all_listings:
        log(
            f"[phase-1] Resuming from checkpoint | listings={len(all_listings)} | "
            f"completed_queries={len(completed_query_indices)} | active_query_index={active_query_index or 'none'}"
        )

    log(
        f"[phase-1] manual-query='{search_target.raw_query}' | "
        f"discovery-query='{search_target.discovery_query}' | "
        f"mode='{search_target.parser_mode}'"
    )

    shared_lock = threading.Lock()
    claimed_query_indices: set[int] = set()
    worker_count = max(1, min(PHASE1_WORKERS, 2, len(query_pool) or 1))
    worker_specs: list[tuple[str, range]] = [("A", range(1, len(query_pool) + 1))]
    if worker_count >= 2 and len(query_pool) > 1:
        worker_specs.append(("B", range(len(query_pool), 0, -1)))

    log(
        f"[phase-1] Starting {len(worker_specs)} phase-1 worker(s) "
        f"with dedicated discovery drivers"
    )

    def write_checkpoint_locked(reason: str, active_query_index: int | None = None) -> None:
        write_phase1_checkpoint(
            checkpoint_path,
            search_target=search_target,
            query_pool=query_pool,
            locality_phrases=locality_phrases,
            completed_query_indices=completed_query_indices,
            all_listings=all_listings,
            seen_ids=seen_ids,
            reason=reason,
            active_query_index=active_query_index,
            query_runtimes=query_runtimes,
        )

    def phase1_worker(worker_label: str, query_indices: range) -> None:
        driver: webdriver.Chrome | None = None
        try:
            for query_index in query_indices:
                with shared_lock:
                    if discovery_target is not None and len(all_listings) >= discovery_target:
                        break
                    if query_index in completed_query_indices or query_index in claimed_query_indices:
                        continue
                    claimed_query_indices.add(query_index)
                    before_query = len(all_listings)
                    runtime = query_runtimes.get(query_index, DiscoveryQueryRuntime())

                discovery_plan = query_pool[query_index - 1]
                log(
                    f"[phase-1][worker {worker_label}] Launching query {query_index}/{len(query_pool)} "
                    f"[{discovery_plan.source_type}] {discovery_plan.query}"
                )

                recovery_attempts = 0
                query_gain = runtime.cumulative_unique_gain

                try:
                    while True:
                        try:
                            if driver is None:
                                driver = create_discovery_driver()
                            query_gain = collect_listings_for_query_session(
                                driver,
                                search_target,
                                discovery_plan,
                                runtime,
                                all_listings,
                                seen_ids,
                                discovery_target,
                                lock=shared_lock,
                            )
                            with shared_lock:
                                query_runtimes[query_index] = runtime
                            break
                        except (DiscoveryRecoveryError, TimeoutException, WebDriverException) as exc:
                            recovery_attempts += 1
                            with shared_lock:
                                query_runtimes[query_index] = runtime
                                write_checkpoint_locked("tile_retry", active_query_index=query_index)
                            log(
                                f"[phase-1][worker {worker_label}] Browser recovery "
                                f"{recovery_attempts}/{DISCOVERY_QUERY_RECOVERY_LIMIT} | "
                                f"query {query_index}/{len(query_pool)} -> {exc}"
                            )
                            safe_quit_driver(driver)
                            driver = None
                            if recovery_attempts >= DISCOVERY_QUERY_RECOVERY_LIMIT:
                                runtime.stop_reasons.append("query_aborted_after_recovery_limit")
                                with shared_lock:
                                    query_runtimes[query_index] = runtime
                                    write_checkpoint_locked(
                                        "query_aborted_after_recovery_limit",
                                        active_query_index=query_index,
                                    )
                                log(
                                    f"[phase-1][worker {worker_label}] Query {query_index}/{len(query_pool)} "
                                    "exceeded recovery limit; advancing to next discovery query"
                                )
                                break

                    with shared_lock:
                        cumulative_total = len(all_listings)
                        completed_query_indices.add(query_index)
                        query_runtimes[query_index] = runtime
                        write_checkpoint_locked("query_complete", active_query_index=query_index)
                finally:
                    with shared_lock:
                        claimed_query_indices.discard(query_index)

                log(
                    f"[phase-1][worker {worker_label}] Query {query_index}/{len(query_pool)} complete | "
                    f"gain={query_gain} | cumulative={cumulative_total}"
                )
                if cumulative_total == before_query:
                    log(
                        f"[phase-1][worker {worker_label}] Query stalled, "
                        "advancing to next queued discovery query"
                    )
        finally:
            safe_quit_driver(driver)

    with ThreadPoolExecutor(max_workers=len(worker_specs)) as executor:
        futures = [executor.submit(phase1_worker, worker_label, query_indices) for worker_label, query_indices in worker_specs]
        for future in as_completed(futures):
            future.result()

    log(f"[phase-1] Raw campaign total before dedupe: {len(all_listings)}")
    deduped_listings = dedupe_discovered_listings(all_listings, stage_label="[phase-1]")
    log(f"[phase-1] Collected {len(deduped_listings)} unique listings after dedupe")
    return deduped_listings


def phase1_collect_listings(
    driver: webdriver.Chrome | None,
    query: str,
    search_target: SearchTarget | None = None,
    query_pool: list[DiscoveryQueryPlan] | None = None,
    locality_phrases: list[str] | None = None,
    *,
    run_context: RunContext | None = None,
) -> list[dict[str, str]]:
    del driver
    raw_query = normalize_space(query)
    if not raw_query:
        raise ValueError("Search query must not be empty.")

    resolved_target = search_target or parse_search_target(raw_query)
    resolved_pool = query_pool
    resolved_localities = locality_phrases or []
    if resolved_pool is None:
        resolved_target, resolved_pool, resolved_localities = prepare_discovery_campaign(raw_query)

    return run_discovery_campaign(
        resolved_target,
        resolved_pool,
        resolved_localities,
        run_context=run_context,
    )


def find_existing_batch_business_key(
    listing: dict[str, str],
    *,
    place_id_to_key: dict[str, str],
    url_to_key: dict[str, str],
    fingerprint_to_key: dict[str, str],
) -> str | None:
    place_id = listing_display_place_id(listing)
    if place_id and place_id in place_id_to_key:
        return place_id_to_key[place_id]

    canonical_url = listing_display_url(listing)
    if canonical_url and canonical_url in url_to_key:
        return url_to_key[canonical_url]

    fingerprint = build_listing_fingerprint(listing)
    if fingerprint and fingerprint in fingerprint_to_key:
        return fingerprint_to_key[fingerprint]

    return None


def register_batch_listing_identities(
    business_key: str,
    listing: dict[str, str],
    *,
    place_id_to_key: dict[str, str],
    url_to_key: dict[str, str],
    fingerprint_to_key: dict[str, str],
) -> None:
    place_id = listing_display_place_id(listing)
    canonical_url = listing_display_url(listing)
    fingerprint = build_listing_fingerprint(listing)

    if place_id:
        place_id_to_key[place_id] = business_key
    if canonical_url:
        url_to_key[canonical_url] = business_key
    if fingerprint:
        fingerprint_to_key[fingerprint] = business_key


def append_query_match(matched_queries: dict[str, list[str]], business_key: str, query: str) -> None:
    values = matched_queries.setdefault(business_key, [])
    if query not in values:
        values.append(query)


def build_combined_batch_records(
    records_by_key: dict[str, dict[str, str]],
    matched_queries: dict[str, list[str]],
    batch_order: dict[str, int],
) -> list[dict[str, str]]:
    combined_records: list[dict[str, str]] = []
    for business_key, order_index in sorted(batch_order.items(), key=lambda item: item[1]):
        if business_key not in records_by_key:
            continue
        combined_record = dict(records_by_key[business_key])
        combined_record["_sequence"] = order_index
        combined_record["Matched Queries"] = ", ".join(matched_queries.get(business_key, []))
        combined_records.append(combined_record)
    return combined_records


def run_queries_sequentially(
    queries: list[str],
    *,
    max_workers: int,
    run_context: RunContext,
) -> BatchRunResult:
    result = BatchRunResult(run_context=run_context)
    place_id_to_key: dict[str, str] = {}
    url_to_key: dict[str, str] = {}
    fingerprint_to_key: dict[str, str] = {}
    matched_queries: dict[str, list[str]] = {}
    batch_order: dict[str, int] = {}
    records_by_key: dict[str, dict[str, str]] = {}
    next_business_index = 1

    for query_index, query in enumerate(queries, start=1):
        log(f"[batch] Starting query {query_index}/{len(queries)}: {query}")
        try:
            search_target, query_pool, locality_phrases = prepare_discovery_campaign(query)
            discovered_listings = phase1_collect_listings(
                None,
                query,
                search_target=search_target,
                query_pool=query_pool,
                locality_phrases=locality_phrases,
                run_context=run_context,
            )

            new_listings: list[dict[str, str]] = []
            pending_keys_by_discovery_id: dict[str, str] = {}
            duplicate_count = 0

            for listing in discovered_listings:
                business_key = find_existing_batch_business_key(
                    listing,
                    place_id_to_key=place_id_to_key,
                    url_to_key=url_to_key,
                    fingerprint_to_key=fingerprint_to_key,
                )
                if business_key is None:
                    business_key = f"business-{next_business_index}"
                    next_business_index += 1
                    batch_order[business_key] = len(batch_order) + 1
                    new_listings.append(listing)
                    discovery_id = normalize_space(listing.get("id"))
                    if discovery_id:
                        pending_keys_by_discovery_id[discovery_id] = business_key
                else:
                    duplicate_count += 1

                register_batch_listing_identities(
                    business_key,
                    listing,
                    place_id_to_key=place_id_to_key,
                    url_to_key=url_to_key,
                    fingerprint_to_key=fingerprint_to_key,
                )
                append_query_match(matched_queries, business_key, query)

            log(
                f"[batch] {query} | discovered={len(discovered_listings)} | "
                f"new={len(new_listings)} | skipped_as_seen={duplicate_count}"
            )

            records = phase2_process_listings_parallel(new_listings, search_target, max_workers=max_workers)
            for record in records:
                business_key = pending_keys_by_discovery_id.get(normalize_space(record.get("Discovery ID")))
                if not business_key:
                    continue
                records_by_key[business_key] = record

            output_path = export_to_excel(records, query, run_context=run_context)
            result.per_query_outputs.append((query, output_path))
            log(f"[batch] Saved query export for '{query}' to: {output_path}")
        except Exception as exc:
            result.failed_queries.append(query)
            log(f"[batch] Query failed and batch will continue | query='{query}' | error={exc}")

    result.combined_records = build_combined_batch_records(records_by_key, matched_queries, batch_order)
    result.combined_output_path = export_to_excel(
        result.combined_records,
        run_context.main_query,
        run_context=run_context,
        file_label="combined",
    )
    try:
        result.email_enriched_output_path = run_phase3_email_enrichment(result.combined_records, run_context)
    except Exception as exc:
        log(f"[phase3] Email enrichment failed after combined export | error={exc}")
    return result


def listing_matches(candidate_url: str, listing: dict[str, str]) -> bool:
    candidate_place_id = parse_place_id(candidate_url)
    normalized_candidate_url = canonicalize_listing_url(candidate_url)

    if listing.get("place_id") and candidate_place_id == listing["place_id"]:
        return True
    if listing.get("url") and normalized_candidate_url == listing["url"]:
        return True
    return False


def detail_matches_listing(record: dict[str, str], listing: dict[str, str]) -> bool:
    return is_same_listing(listing, record)


def find_listing_anchor_in_view(
    feed: WebElement,
    listing: dict[str, str],
) -> WebElement | None:
    for anchor in feed.find_elements(By.CSS_SELECTOR, FEED_RESULT_LINK_SELECTOR):
        try:
            if not anchor.is_displayed():
                continue

            href = anchor.get_attribute("href")
            if not href:
                continue

            if listing_matches(href, listing):
                return anchor
        except StaleElementReferenceException:
            continue

    return None


def safe_click(
    driver: webdriver.Chrome,
    element: WebElement,
    delay_range: tuple[float, float] = DISCOVERY_ACTION_DELAY_RANGE,
) -> bool:
    """
    Robust click handler for flaky Maps cards.

    Strategy:
        1. Scroll element into the center.
        2. Try native Selenium click().
        3. Fall back to JS click().
        4. Retry on intercepted/not interactable timing issues.
    """
    last_error: Exception | None = None

    for _ in range(CLICK_RETRY_LIMIT):
        try:
            driver.execute_script(
                """
                arguments[0].scrollIntoView({
                    block: 'center',
                    inline: 'nearest',
                    behavior: 'instant'
                });
                """,
                element,
            )
            human_pause(0.3, delay_range=delay_range)

            try:
                element.click()
                human_pause(0.25, delay_range=delay_range)
                return True
            except (
                ElementClickInterceptedException,
                ElementNotInteractableException,
                WebDriverException,
            ) as exc:
                last_error = exc
                driver.execute_script("arguments[0].click();", element)
                human_pause(0.25, delay_range=delay_range)
                return True
        except StaleElementReferenceException as exc:
            last_error = exc
            break
        except WebDriverException as exc:
            last_error = exc
            human_pause(0.35, delay_range=delay_range)

    if last_error:
        log(f"[click-failed] {last_error.__class__.__name__}")
    return False


def click_detail_back_button(driver: webdriver.Chrome) -> bool:
    try:
        button = wait_for_any(driver, DETAIL_BACK_BUTTON_LOCATORS, timeout=5, state="clickable")
        try:
            button.click()
        except WebDriverException:
            driver.execute_script("arguments[0].click();", button)
        human_pause(0.45)
        return True
    except (TimeoutException, WebDriverException):
        return False


def return_to_results(driver: webdriver.Chrome) -> None:
    if not detail_panel_is_open(driver):
        try:
            wait_for_results_feed(driver, timeout=3)
            return
        except TimeoutException:
            pass

        results_url = getattr(driver, "_maps_results_url", "")
        if results_url:
            driver.get(results_url)
            wait_for_results_feed(driver, timeout=25)
            human_pause(0.7)
        return

    if click_detail_back_button(driver):
        try:
            wait_for_detail_panel_to_close(driver, timeout=10)
            wait_for_results_feed(driver, timeout=10)
            human_pause(0.45)
            return
        except TimeoutException:
            pass

    try:
        driver.back()
        wait_for_detail_panel_to_close(driver, timeout=12)
        wait_for_results_feed(driver, timeout=12)
        human_pause(0.5)
        return
    except (TimeoutException, WebDriverException):
        pass

    results_url = getattr(driver, "_maps_results_url", "")
    if results_url:
        driver.get(results_url)
        wait_for_results_feed(driver, timeout=25)
        human_pause(0.7)


def ensure_results_feed(driver: webdriver.Chrome, timeout: int = 20) -> WebElement:
    try:
        return wait_for_results_feed(driver, timeout=timeout)
    except TimeoutException:
        return_to_results(driver)
        return wait_for_results_feed(driver, timeout=timeout)


def locate_listing_by_scrolling(
    driver: webdriver.Chrome,
    listing: dict[str, str],
    reset_to_top: bool = False,
) -> WebElement | None:
    feed = ensure_results_feed(driver, timeout=20)
    if reset_to_top:
        scroll_feed_to(driver, feed, 0)

    for _ in range(REFIND_SCROLL_LIMIT):
        feed = ensure_results_feed(driver, timeout=20)
        anchor = find_listing_anchor_in_view(feed, listing)
        if anchor is not None:
            return anchor

        if has_end_of_results_marker(driver):
            current_top, max_top, _ = get_feed_scroll_metrics(driver, feed)
            if current_top >= max_top - 4:
                break

        if not scroll_feed(driver, feed, REFIND_SCROLL_STEP_RANGE):
            break

    return None


def element_value(element: WebElement, prefix: str = "") -> str:
    aria_label = normalize_space(element.get_attribute("aria-label"))
    if prefix and aria_label.startswith(prefix):
        return normalize_space(aria_label.replace(prefix, "", 1))
    if aria_label and not prefix:
        return aria_label

    text_lines = meaningful_lines(element.text)
    if text_lines:
        return " ".join(text_lines)

    href = element.get_attribute("href")
    if href and href.startswith("tel:"):
        return href.removeprefix("tel:")

    return ""


def find_all_elements(driver: webdriver.Chrome, locators: Iterable[tuple[str, str]]) -> list[WebElement]:
    found: list[WebElement] = []
    seen: set[str] = set()

    for by, value in locators:
        for element in driver.find_elements(by, value):
            element_id = element.id
            if element_id in seen:
                continue
            seen.add(element_id)
            found.append(element)

    return found


def clean_phone(value: str) -> str:
    cleaned = normalize_space(value)
    cleaned = re.sub(r"^Phone:\s*", "", cleaned, flags=re.IGNORECASE)
    return cleaned.strip(" -")


def normalize_phone(phone: str) -> str:
    cleaned = clean_phone(phone)
    if not cleaned:
        return ""

    digits = re.sub(r"\D", "", cleaned)
    if not digits:
        return ""

    if cleaned.startswith("+"):
        return f"+{digits}"

    if digits.startswith("00"):
        return f"+{digits[2:]}"

    # Keep local-format numbers untouched unless Google already exposes
    # an explicit international prefix (for example via tel:+420...).
    return digits


def extract_phone_numbers(driver: webdriver.Chrome) -> tuple[str, str]:
    phones: list[str] = []

    for element in find_all_elements(driver, PHONE_LOCATORS):
        try:
            raw_values = [
                element_value(element, prefix="Phone:"),
                normalize_space(element.get_attribute("href") or ""),
                normalize_space(element.get_attribute("data-item-id") or ""),
            ]
            for raw_value in raw_values:
                if raw_value.startswith("tel:"):
                    raw_value = raw_value.removeprefix("tel:")

                for match in PHONE_REGEX.findall(raw_value):
                    phone = normalize_phone(match)
                    digits = re.sub(r"\D", "", phone)
                    if len(digits) < 7:
                        continue
                    if phone not in phones:
                        phones.append(phone)
        except StaleElementReferenceException:
            continue

    phone_1 = phones[0] if len(phones) > 0 else ""
    phone_2 = phones[1] if len(phones) > 1 else ""
    return phone_1, phone_2


def extract_detail_text_lines(driver: webdriver.Chrome) -> list[str]:
    main_panel = find_visible_element(driver, DETAIL_MAIN_LOCATORS)
    if main_panel is None:
        return []

    try:
        lines = meaningful_lines(main_panel.text)
    except StaleElementReferenceException:
        return []

    deduped_lines: list[str] = []
    seen: set[str] = set()
    for line in lines:
        normalized = line.casefold()
        if normalized in seen:
            continue
        seen.add(normalized)
        deduped_lines.append(line)
    return deduped_lines


def parse_rating_and_reviews_from_text(value: str) -> tuple[str, str]:
    text = normalize_space(value)
    if not text:
        return "", ""

    rating = ""
    review_count = ""

    rating_match = RATING_REGEX.search(text) or INLINE_RATING_REGEX.search(text)
    if rating_match:
        rating = rating_match.group(1)

    reviews_match = REVIEWS_COUNT_REGEX.search(text)
    if reviews_match:
        review_count = normalize_space(reviews_match.group(1) or reviews_match.group(2) or "")

    return rating, review_count


def extract_rating_and_reviews(driver: webdriver.Chrome) -> tuple[str, str]:
    best_rating = ""
    best_review_count = ""

    for element in find_all_elements(driver, RATING_LOCATORS):
        try:
            values = [
                normalize_space(element.get_attribute("aria-label")),
                normalize_space(element.text),
            ]
            for value in values:
                rating, review_count = parse_rating_and_reviews_from_text(value)
                if rating and not best_rating:
                    best_rating = rating
                if review_count and not best_review_count:
                    best_review_count = review_count
                if best_rating and best_review_count:
                    return best_rating, best_review_count
        except StaleElementReferenceException:
            continue

    for line in extract_detail_text_lines(driver)[:24]:
        rating, review_count = parse_rating_and_reviews_from_text(line)
        if rating and not best_rating:
            best_rating = rating
        if review_count and not best_review_count:
            best_review_count = review_count
        if best_rating and best_review_count:
            return best_rating, best_review_count

    return best_rating, best_review_count


def split_category_value(value: str) -> tuple[str, str]:
    parts = [normalize_space(part) for part in re.split(r"[·•|]", value) if normalize_space(part)]
    filtered_parts: list[str] = []
    for part in parts:
        if re.fullmatch(r"[$€£¥]+", part):
            continue
        if re.fullmatch(r"\([\d.,Kk]+\)", part):
            continue
        _, review_count = parse_rating_and_reviews_from_text(part)
        if review_count:
            continue
        filtered_parts.append(part)

    if not filtered_parts:
        return "", ""
    return filtered_parts[0], "; ".join(filtered_parts[1:])


def token_matches_professional_category(token: str) -> bool:
    return bool(
        re.fullmatch(
            r"(?:"
            r"psicolog(?:o|a|i|he)|"
            r"psicoterapeut(?:a|i|e)|"
            r"psicoanalist(?:a|i|e)|"
            r"psichiatr(?:a|i)|"
            r"psycholog(?:ist|y)|"
            r"psychotherap(?:ist|y)|"
            r"psychoanal(?:yst|ysis)|"
            r"psychiatr(?:ist|y)|"
            r"therap(?:ist|y)|"
            r"terapeut(?:a|i|e)|"
            r"terapist(?:a|i|e)|"
            r"counsel(?:or|ing|ling)|"
            r"sessuolog(?:o|a|i|he)"
            r")",
            token,
        )
    )


def text_matches_professional_category(value: str) -> bool:
    return any(token_matches_professional_category(token) for token in fold_text(value).split())


def is_price_like_text(value: str) -> bool:
    text = normalize_space(value)
    if not text:
        return False

    folded = fold_text(text)
    if any(currency in text for currency in ("Kč", "$", "€", "£", "¥")):
        return True
    if re.search(r"\b(?:kc|usd|eur|gbp|czk)\b", folded):
        return True
    if re.fullmatch(r"[\d\s.,+\-–—]+", text):
        return True
    if re.search(r"\d", text) and re.search(r"[+\-–—/]", text):
        return True
    return False


def looks_like_business_category(value: str, strict: bool = False) -> bool:
    text = normalize_space(value)
    if not text or is_price_like_text(text):
        return False
    if len(text) > 80:
        return False
    if text.startswith("http") or "www." in text:
        return False
    if PHONE_REGEX.search(text):
        return False
    if HOURS_LINE_REGEX.match(text) or WEEKDAY_LINE_REGEX.match(text):
        return False
    if parse_rating_and_reviews_from_text(text)[0]:
        return False

    folded = fold_text(text)
    tokens = [token for token in folded.split() if token]
    if not tokens:
        return False
    if not any(any(char.isalpha() for char in token) for token in tokens):
        return False
    has_category_hint = any(token in CATEGORY_HINT_WORDS for token in tokens) or text_matches_professional_category(text)
    if not has_category_hint:
        return False
    if not strict:
        return True
    if "(" in text or ")" in text:
        return False

    significant_tokens = [
        token for token in tokens if token not in CATEGORY_CONNECTOR_WORDS and token not in QUERY_STOP_WORDS
    ]
    if not significant_tokens:
        return False
    if any(token in CATEGORY_REJECT_TOKENS for token in significant_tokens):
        return False

    unknown_tokens = [
        token
        for token in significant_tokens
        if token not in CATEGORY_HINT_WORDS and token not in CATEGORY_CONNECTOR_WORDS and not token_matches_professional_category(token)
    ]
    return not unknown_tokens


def extract_valid_category_and_tags(value: str, strict: bool = False) -> tuple[str, str]:
    category, tags = split_category_value(value)
    if category and looks_like_business_category(category, strict=strict):
        return category, tags

    parts = [normalize_space(part) for part in re.split(r"[Â·â€¢|]", value) if normalize_space(part)]
    valid_parts = [part for part in parts if looks_like_business_category(part, strict=strict)]
    if not valid_parts:
        return "", ""
    return valid_parts[0], "; ".join(valid_parts[1:])


def looks_like_metadata_line(value: str) -> bool:
    text = normalize_space(value)
    if not text:
        return False
    folded = fold_text(text)
    blocked_prefixes = (
        "address",
        "phone",
        "website",
        "share",
        "save",
        "call",
        "directions",
        "send to your phone",
    )
    if folded.startswith(blocked_prefixes):
        return False
    if PHONE_REGEX.search(text):
        return False
    if text.startswith("http") or "www." in text:
        return False
    if HOURS_LINE_REGEX.match(text) or WEEKDAY_LINE_REGEX.match(text):
        return False
    if parse_rating_and_reviews_from_text(text)[0]:
        return False
    return True


def extract_category_and_tags(driver: webdriver.Chrome, business_name: str) -> tuple[str, str]:
    explicit_candidate_texts: list[str] = []
    fallback_candidate_texts: list[str] = []

    for element in find_all_elements(driver, CATEGORY_LOCATORS):
        try:
            text = normalize_space(element.text or element.get_attribute("aria-label"))
            if text:
                explicit_candidate_texts.append(text)
        except StaleElementReferenceException:
            continue

    detail_lines = extract_detail_text_lines(driver)
    for line in detail_lines[:12]:
        if line == business_name:
            continue
        if not looks_like_metadata_line(line):
            continue
        if len(line) > 80:
            continue
        fallback_candidate_texts.append(line)

    seen: set[str] = set()
    folded_business_name = fold_text(business_name)
    for candidates, strict in ((explicit_candidate_texts, False), (fallback_candidate_texts, True)):
        for candidate in candidates:
            normalized = fold_text(candidate)
            if not normalized or normalized in seen or normalized == folded_business_name:
                continue
            seen.add(normalized)
            category, tags = extract_valid_category_and_tags(candidate, strict=strict)
            if category:
                return category, tags

    return "", ""


def extract_hours(driver: webdriver.Chrome) -> str:
    table_rows = driver.find_elements(By.CSS_SELECTOR, "table.eK4R0e tr")
    weekly_hours: list[str] = []
    for row in table_rows:
        try:
            row_text = normalize_space(row.text)
            if row_text:
                weekly_hours.append(row_text)
        except StaleElementReferenceException:
            continue
    if weekly_hours:
        return " | ".join(weekly_hours)

    for element in find_all_elements(driver, HOURS_LOCATORS):
        try:
            values = [
                normalize_space(element.get_attribute("aria-label")),
                normalize_space(element.text),
            ]
            for value in values:
                if HOURS_LINE_REGEX.match(value) or WEEKDAY_LINE_REGEX.match(value):
                    return value
        except StaleElementReferenceException:
            continue

    for line in extract_detail_text_lines(driver)[:18]:
        if HOURS_LINE_REGEX.match(line):
            return line

    weekday_lines = [line for line in extract_detail_text_lines(driver) if WEEKDAY_LINE_REGEX.match(line)]
    if weekday_lines:
        return " | ".join(weekday_lines[:7])

    return ""


def extract_website(driver: webdriver.Chrome) -> str:
    for element in find_all_elements(driver, WEBSITE_LOCATORS):
        try:
            href = normalize_space(element.get_attribute("href"))
            if href.startswith("http"):
                return href

            website = element_value(element, prefix="Website:")
            if website.startswith("http"):
                return website
            if website:
                return website
        except StaleElementReferenceException:
            continue
    return ""


def extract_address_text(driver: webdriver.Chrome) -> str:
    for locator in ADDRESS_LOCATORS:
        elements = driver.find_elements(*locator)
        for element in elements:
            try:
                address = element_value(element, prefix="Address:")
                if address:
                    return address
            except StaleElementReferenceException:
                continue
    return ""


def extract_footer_country(driver: webdriver.Chrome) -> str:
    buttons = driver.find_elements(By.CSS_SELECTOR, "div[role='contentinfo'] button")
    for button in buttons:
        text = normalize_space(button.text)
        if text and text.lower() not in {"terms", "privacy", "send product feedback"}:
            return text
    return ""


def strip_postal_tokens(value: str) -> str:
    cleaned = normalize_space(value)

    patterns = [
        r"^\d{4}\s?[A-Z]{2}\s+",
        r"^\d{5}(?:-\d{4})?\s+",
        r"\s+\d{5}(?:-\d{4})?$",
        r"\s+[A-Z]\d[A-Z]\s?\d[A-Z]\d$",
        r"\s+[A-Z]{1,2}\d[A-Z\d]?\s?\d[A-Z]{2}$",
    ]

    for pattern in patterns:
        cleaned = re.sub(pattern, "", cleaned, flags=re.IGNORECASE)

    return normalize_space(cleaned)


def looks_like_country(value: str) -> bool:
    text = normalize_space(value)
    return bool(text and not any(char.isdigit() for char in text) and 1 <= len(text.split()) <= 5)


def looks_like_country_segment(value: str) -> bool:
    text = normalize_space(value)
    if not looks_like_country(text):
        return False
    if POSTAL_CODE_REGEX.search(text):
        return False
    if re.fullmatch(r"[A-Z]{2,3}", text):
        return False
    if re.search(r"\b[A-Z]{2,3}$", text):
        return False
    return True


def extract_province_suffix(value: str) -> tuple[str, str]:
    """Split 'Milano MI' → ('Milano', 'MI'). Returns (city, province)."""
    text = normalize_space(value)
    match = re.search(r"\s+([A-Z]{2,3})$", text)
    if match:
        return normalize_space(text[: match.start()]), match.group(1)
    return text, ""


def parse_locality_block(value: str) -> tuple[str, str]:
    locality = normalize_space(value)
    if not locality:
        return "", ""

    locality_parts = [normalize_space(part) for part in locality.split(",") if normalize_space(part)]
    primary_part = locality_parts[0] if locality_parts else locality
    city, state = extract_province_suffix(strip_postal_tokens(primary_part))
    if not state and len(locality_parts) > 1:
        state = normalize_space(strip_postal_tokens(locality_parts[-1]))
    return normalize_space(city), normalize_space(state)


def parse_address_components(address: str, fallback_country: str = "") -> dict[str, str]:
    street = ""
    city = ""
    state = ""
    country = normalize_space(fallback_country)

    parts = [normalize_space(part) for part in address.split(",") if normalize_space(part)]

    if not parts:
        return {"street": street, "city": city, "state": state, "country": country}

    if looks_like_country_segment(parts[-1]):
        country = parts[-1]
        parts = parts[:-1]

    if not parts:
        return {"street": street, "city": city, "state": state, "country": country}

    working_address = ", ".join(parts)
    postal_matches = list(POSTAL_CODE_REGEX.finditer(working_address))
    if postal_matches:
        locality_match = postal_matches[-1]
        street = normalize_space(working_address[: locality_match.start()].rstrip(" ,"))
        locality = normalize_space(working_address[locality_match.end() :].lstrip(" ,"))
        city, state = parse_locality_block(locality)
        return {"street": street, "city": city, "state": state, "country": country}

    street = normalize_space(", ".join(parts[:-1])) if len(parts) > 1 else parts[0]
    city, state = parse_locality_block(parts[-1])

    return {"street": street, "city": city, "state": state, "country": country}


def extract_name(driver: webdriver.Chrome) -> str:
    heading = wait_for_any(driver, DETAIL_HEADING_LOCATORS, timeout=20, state="visible")
    return normalize_space(heading.text)


def extract_business_data(driver: webdriver.Chrome, listing: dict[str, str]) -> dict[str, str]:
    name = extract_name(driver) or listing.get("name", "")
    link = driver.current_url
    place_id = parse_place_id(link, listing.get("url")) or listing.get("place_id", "")
    address = extract_address_text(driver)
    footer_country = extract_footer_country(driver)
    phone_1, phone_2 = extract_phone_numbers(driver)
    website = extract_website(driver)
    rating, reviews_count = extract_rating_and_reviews(driver)
    category, tags = extract_category_and_tags(driver, name)
    hours = extract_hours(driver)
    address_parts = parse_address_components(address, fallback_country=footer_country)

    return {
        "Link": link,
        "Place ID": place_id,
        "Name": name,
        "Category": category,
        "Tags": tags,
        "Address": address,
        "Country": address_parts["country"],
        "Hours": hours,
        "Phone 1": phone_1,
        "Phone 2": phone_2,
        "Website": website,
        "Rating": rating,
        "Reviews Count": reviews_count,
        "Street Address": address_parts["street"],
        "City": address_parts["city"],
        "State/Province": address_parts["state"],
    }


def build_base_output_record(listing: dict[str, str]) -> dict[str, str]:
    return {
        "_discovery_context": listing.get("discovery_context", ""),
        "_discovery_query": listing.get("discovery_query", ""),
        "_discovery_source_type": listing.get("discovery_source_type", ""),
        "Discovery Index": listing.get("sequence", ""),
        "Discovery ID": listing.get("id", ""),
        "Discovery Name": listing.get("name", ""),
        "Source URL": listing.get("url", ""),
        "Source Place ID": listing.get("place_id", ""),
        "Search Query": listing.get("search_query") or build_listing_search_query(listing),
        "Open Strategy": "",
        "Status": "",
        "Error": "",
        "Link": "",
        "Place ID": listing.get("place_id", ""),
        "Name": "",
        "Category": "",
        "Tags": "",
        "Address": "",
        "Country": "",
        "Hours": "",
        "Phone 1": "",
        "Phone 2": "",
        "Website": "",
        "Rating": "",
        "Reviews Count": "",
        "Street Address": "",
        "City": "",
        "State/Province": "",
        "_sequence": int(listing.get("sequence") or 0),
    }

def candidate_listing_score(expected: dict[str, str], candidate: dict[str, str]) -> float:
    score = listing_name_similarity(expected.get("name"), candidate.get("name"))
    if listing_matches(candidate.get("url", ""), expected):
        score += 3.0
    return score


def find_anchor_for_listing(feed: WebElement, listing: dict[str, str]) -> WebElement | None:
    for anchor in feed.find_elements(By.CSS_SELECTOR, FEED_RESULT_LINK_SELECTOR):
        try:
            href = anchor.get_attribute("href")
            if href and listing_matches(href, listing):
                return anchor
        except StaleElementReferenceException:
            continue
    return None


def select_best_visible_search_result(driver: webdriver.Chrome, listing: dict[str, str]) -> WebElement | None:
    feed = wait_for_results_feed(driver, timeout=SEARCH_RESULTS_TIMEOUT)
    visible_cards = read_visible_result_cards(driver, feed)
    if not visible_cards:
        return None

    ranked_cards = sorted(
        visible_cards,
        key=lambda candidate: candidate_listing_score(listing, candidate),
        reverse=True,
    )
    for candidate in ranked_cards:
        if listing_matches(candidate.get("url", ""), listing) or is_same_listing(listing, candidate):
            return find_anchor_for_listing(feed, candidate)

    return None


def submit_listing_search(driver: webdriver.Chrome, query: str) -> None:
    driver.get(MAPS_URL)
    dismiss_consent_if_present(driver)
    worker_pause(0.3)

    search_box = wait_for_any(driver, SEARCH_BOX_LOCATORS, timeout=25, state="clickable")
    type_like_human(search_box, query, delay_range=WORKER_ACTION_DELAY_RANGE)
    worker_pause(0.2)
    search_box.send_keys(Keys.ENTER)
    worker_pause(0.35)


def open_listing_via_url(driver: webdriver.Chrome, listing: dict[str, str]) -> bool:
    target_url = canonicalize_listing_url(listing.get("url"))
    if not target_url:
        return False

    driver.get(target_url)
    worker_pause(0.35)
    return wait_for_detail_panel(driver, timeout=DETAIL_OPEN_TIMEOUT)


def open_listing_via_search(driver: webdriver.Chrome, listing: dict[str, str]) -> bool:
    query = listing.get("search_query") or build_listing_search_query(listing)
    if not query:
        return False

    driver.get(build_maps_search_url(query, listing.get("place_id", "")))
    worker_pause(0.35)
    if wait_for_detail_panel(driver, timeout=DETAIL_OPEN_TIMEOUT):
        return True

    try:
        anchor = select_best_visible_search_result(driver, listing)
    except TimeoutException:
        anchor = None

    if anchor is not None:
        if not safe_click(driver, anchor, delay_range=WORKER_ACTION_DELAY_RANGE):
            return False

        worker_pause(0.2)
        if wait_for_detail_panel(driver, timeout=DETAIL_OPEN_TIMEOUT):
            return True

    submit_listing_search(driver, query)
    if wait_for_detail_panel(driver, timeout=DETAIL_OPEN_TIMEOUT):
        return True

    try:
        anchor = select_best_visible_search_result(driver, listing)
    except TimeoutException:
        return False

    if anchor is None:
        return False

    if not safe_click(driver, anchor, delay_range=WORKER_ACTION_DELAY_RANGE):
        return False

    worker_pause(0.2)
    return wait_for_detail_panel(driver, timeout=DETAIL_OPEN_TIMEOUT)


def open_listing_for_attempt(driver: webdriver.Chrome, listing: dict[str, str], attempt: int) -> str:
    strategies: list[str] = []
    if attempt % 2 == 1:
        if listing.get("url"):
            strategies.append("url")
        strategies.append("search")
    else:
        strategies.append("search")
        if listing.get("url"):
            strategies.append("url")

    tried: set[str] = set()
    for strategy in strategies:
        if strategy in tried:
            continue
        tried.add(strategy)

        if strategy == "url" and open_listing_via_url(driver, listing):
            return strategy
        if strategy == "search" and open_listing_via_search(driver, listing):
            return strategy

    return ""


def process_single_listing(
    driver: webdriver.Chrome,
    listing: dict[str, str],
    worker_id: int,
    search_target: SearchTarget,
) -> dict[str, str]:
    listing_name = listing.get("name") or listing.get("id", "unknown listing")
    base_record = build_base_output_record(listing)
    last_reason = "unknown error"

    for attempt in range(1, LISTING_RETRY_LIMIT + 1):
        try:
            open_strategy = open_listing_for_attempt(driver, listing, attempt)
            if not open_strategy:
                last_reason = "detail panel did not load via direct URL or search"
            else:
                record = build_base_output_record(listing)
                record.update(extract_business_data(driver, listing))
                record["Open Strategy"] = open_strategy
                record["Status"] = "success"
                record["Error"] = ""

                if detail_matches_listing(record, listing):
                    sequence = int(record.get("Discovery Index") or 0)
                    log(
                        f"[worker {worker_id}] "
                        f"[{sequence:03d}] {record['Name'] or listing_name}"
                    )
                    return record

                last_reason = "opened detail does not match target listing"
                log(
                    f"[worker {worker_id}] [mismatch] "
                    f"expected='{listing.get('name', '')}' | actual='{record.get('Name', '')}' | "
                    f"expected_url='{listing.get('url', '')}' | actual_url='{record.get('Link', '')}'"
                )
        except TimeoutException:
            last_reason = "timed out while waiting for the detail panel"
        except StaleElementReferenceException:
            last_reason = "listing DOM went stale while scraping"
        except WebDriverException as exc:
            last_reason = exc.__class__.__name__
        except Exception as exc:
            last_reason = exc.__class__.__name__

        log(f"[worker {worker_id}] [retry {attempt}/{LISTING_RETRY_LIMIT}] {listing_name} -> {last_reason}")
        worker_pause(0.25)

    failed_record = base_record.copy()
    failed_record["Status"] = "failed"
    failed_record["Error"] = last_reason
    failed_sequence = int(failed_record.get("Discovery Index") or 0)
    log(
        f"[worker {worker_id}] [failed {failed_sequence:03d}] "
        f"{listing_name} -> {last_reason}"
    )
    return failed_record


def driver_session_is_healthy(driver: webdriver.Chrome | None) -> bool:
    if driver is None:
        return False

    try:
        _ = driver.current_window_handle
        return True
    except WebDriverException:
        return False


def create_worker_driver() -> webdriver.Chrome:
    driver = init_driver()
    driver.get(MAPS_URL)
    dismiss_consent_if_present(driver)
    worker_pause(0.35)
    return driver


def safe_quit_driver(driver: webdriver.Chrome | None) -> None:
    if driver is None:
        return

    try:
        worker_pause(0.2)
        driver.quit()
    except WebDriverException:
        pass


def process_worker_batch(
    worker_id: int,
    listings: list[dict[str, str]],
    search_target: SearchTarget,
) -> list[dict[str, str]]:
    if not listings:
        return []

    records: list[dict[str, str]] = []
    driver: webdriver.Chrome | None = None

    try:
        time.sleep(random.uniform(*WORKER_STARTUP_STAGGER_RANGE))
        driver = create_worker_driver()

        for listing in listings:
            if not driver_session_is_healthy(driver):
                safe_quit_driver(driver)
                driver = create_worker_driver()
            records.append(process_single_listing(driver, listing, worker_id, search_target))
    except Exception as exc:
        reason = f"worker startup failed: {exc.__class__.__name__}"
        log(f"[worker {worker_id}] {reason}")
        completed_ids = {record.get("Discovery ID") for record in records}
        for listing in listings:
            if listing.get("id") in completed_ids:
                continue
            failed_record = build_base_output_record(listing)
            failed_record["Status"] = "failed"
            failed_record["Error"] = reason
            records.append(failed_record)
    finally:
        safe_quit_driver(driver)

    return records


def phase2_process_listings_parallel(
    listings: list[dict[str, str]],
    search_target: SearchTarget,
    max_workers: int = MAX_WORKERS,
) -> list[dict[str, str]]:
    deduped_for_phase2 = dedupe_discovered_listings(
        list(listings),
        stage_label="[phase-2]",
        log_summary=False,
    )
    if len(deduped_for_phase2) != len(listings):
        log(
            f"[phase-2] Safety dedupe removed {len(listings) - len(deduped_for_phase2)} "
            "duplicate listings before workers started"
        )

    listings_to_process = deduped_for_phase2 if MAX_RESULTS is None else deduped_for_phase2[:MAX_RESULTS]
    if not listings_to_process:
        return []

    worker_count = max(1, min(max_workers, len(listings_to_process)))
    batches = [[] for _ in range(worker_count)]
    for index, listing in enumerate(listings_to_process):
        batches[index % worker_count].append(listing)

    log(
        f"[phase-2] Processing {len(listings_to_process)} listings in parallel "
        f"with {worker_count} worker(s)"
    )

    records: list[dict[str, str]] = []
    with ThreadPoolExecutor(max_workers=worker_count) as executor:
        futures = [
            executor.submit(process_worker_batch, worker_id + 1, batch, search_target)
            for worker_id, batch in enumerate(batches)
            if batch
        ]
        for future in as_completed(futures):
            records.extend(future.result())

    records.sort(key=lambda record: (record.get("_sequence", 0), record.get("Discovery Index", 0)))
    failed_count = sum(1 for record in records if record.get("Status") != "success")
    log(
        f"[phase-2] Completed {len(records)} listings | "
        f"success={len(records) - failed_count} | failed={failed_count}"
    )
    return records


def process_listings(driver: webdriver.Chrome, listings: list[dict[str, str]]) -> list[dict[str, str]]:
    del driver
    return phase2_process_listings_parallel(
        listings,
        parse_search_target(select_queries_for_run()[0]),
        max_workers=MAX_WORKERS,
    )


def scrape_businesses(
    driver: webdriver.Chrome | None,
    query: str,
    max_workers: int = MAX_WORKERS,
) -> list[dict[str, str]]:
    search_target, query_pool, locality_phrases = prepare_discovery_campaign(query)
    all_listings = phase1_collect_listings(
        driver,
        query,
        search_target=search_target,
        query_pool=query_pool,
        locality_phrases=locality_phrases,
    )
    return phase2_process_listings_parallel(all_listings, search_target, max_workers=max_workers)


def generate_filename(
    query: str,
    *,
    run_context: RunContext | None = None,
    file_label: str = "",
    now: datetime | None = None,
) -> Path:
    return build_output_file_path(
        query,
        suffix=file_label,
        extension="xlsx",
        run_context=run_context,
        now=now,
    )


def select_success_records_for_export(records: list[dict[str, str]]) -> list[dict[str, str]]:
    ordered_records = sorted(records, key=lambda record: (record.get("_sequence", 0), record.get("Discovery Index", 0)))
    has_success_status = any(
        normalize_space(str(record.get("Status", ""))).casefold() == "success" for record in ordered_records
    )
    if not has_success_status:
        return [dict(record) for record in ordered_records]
    return [
        dict(record)
        for record in ordered_records
        if normalize_space(str(record.get("Status", ""))).casefold() == "success"
    ]


def prepare_export_dataframe(
    records: list[dict[str, str]],
    *,
    extra_columns: list[str] | None = None,
) -> pd.DataFrame:
    selected_records = select_success_records_for_export(records)
    dataframe = pd.DataFrame(selected_records)
    ordered_extra_columns = [column for column in (extra_columns or []) if column not in EXPORT_COLUMN_ORDER]
    if dataframe.empty:
        return pd.DataFrame(columns=EXPORT_COLUMN_ORDER + ordered_extra_columns)

    columns_to_drop = [
        column for column in dataframe.columns if column.casefold() in INTERNAL_OUTPUT_COLUMNS_CASEFOLD
    ]
    dataframe = dataframe.drop(columns=columns_to_drop, errors="ignore")

    if "Link" in dataframe.columns and "Google Maps URL" not in dataframe.columns:
        dataframe = dataframe.rename(columns={"Link": "Google Maps URL"})

    ordered_columns = [column for column in EXPORT_COLUMN_ORDER if column in dataframe.columns]
    for column in ordered_extra_columns:
        if column not in dataframe.columns:
            dataframe[column] = ""
    remaining_columns = [
        column for column in dataframe.columns if column not in ordered_columns and column not in ordered_extra_columns
    ]
    dataframe = dataframe[ordered_columns + ordered_extra_columns + remaining_columns]

    return dataframe.fillna("")


def display_website_label(website: str) -> str:
    raw_value = normalize_space(website)
    if not raw_value:
        return ""

    parsed = urlsplit(raw_value if "://" in raw_value else f"https://{raw_value}")
    host = normalize_space(parsed.netloc or parsed.path)
    path = normalize_space(parsed.path)
    display_value = f"{host}{path}" if path and path != "/" else host
    return re.sub(r"^www\.", "", display_value, flags=re.IGNORECASE).rstrip("/")


def extract_zip_code(*values: str) -> str:
    patterns = [
        r"\b\d{3}\s?\d{2}\b",
        r"\b\d{5}(?:-\d{4})?\b",
        r"\b[A-Z]\d[A-Z]\s?\d[A-Z]\d\b",
        r"\b[A-Z]{1,2}\d[A-Z\d]?\s?\d[A-Z]{2}\b",
    ]
    for value in values:
        text = normalize_space(value)
        if not text:
            continue
        for pattern in patterns:
            match = re.search(pattern, text, flags=re.IGNORECASE)
            if match:
                return normalize_space(match.group(0))
    return ""


def clean_city_name(value: str) -> str:
    city = normalize_space(value)
    zip_code = extract_zip_code(city)
    if zip_code:
        city = normalize_space(city.replace(zip_code, ""))
    city, _ = extract_province_suffix(city)
    return normalize_space(city)


def extract_contact_page(website: str) -> str:
    cleaned = normalize_space(website)
    if "contact" in cleaned.casefold():
        return cleaned
    return ""


def prepare_directory_dataframe(dataframe: pd.DataFrame) -> pd.DataFrame:
    if dataframe.empty:
        return pd.DataFrame(columns=DIRECTORY_COLUMN_ORDER)

    directory_rows: list[dict[str, str]] = []
    for _, row in dataframe.iterrows():
        street = normalize_space(str(row.get("Street Address", ""))) or normalize_space(str(row.get("Address", "")))
        city = clean_city_name(str(row.get("City", "")))
        state = normalize_space(str(row.get("State/Province", "")))
        zip_code = extract_zip_code(
            str(row.get("Address", "")),
            str(row.get("City", "")),
            str(row.get("State/Province", "")),
        )
        website = normalize_space(str(row.get("Website", "")))
        category = normalize_space(str(row.get("Category", "")))
        primary_email = normalize_space(str(row.get("Primary Email", "") or row.get("Email", "")))
        contact_page = normalize_space(str(row.get("Email Source URL", "") or row.get("Contact Page", "")))
        directory_rows.append(
            {
                "Category": category,
                "Company Name": normalize_space(str(row.get("Name", ""))),
                "Address": street,
                "City": city,
                "State": state,
                "ZIP": zip_code,
                "Website": display_website_label(website),
                "Phone": normalize_space(str(row.get("Phone 1", "") or row.get("Phone 2", ""))),
                "Email": primary_email,
                "Contact Page": contact_page or extract_contact_page(website),
            }
        )

    return pd.DataFrame(directory_rows, columns=DIRECTORY_COLUMN_ORDER).fillna("")


def auto_adjust_excel_columns(worksheet, dataframe: pd.DataFrame) -> None:
    for column_index, column_name in enumerate(dataframe.columns, start=1):
        column_values = dataframe[column_name].astype(str).tolist() if column_name in dataframe.columns else []
        max_length = max([len(str(column_name)), *[len(value) for value in column_values]] or [len(str(column_name))])
        worksheet.column_dimensions[get_column_letter(column_index)].width = max_length + 2


def style_directory_sheet(worksheet, dataframe: pd.DataFrame, query: str) -> None:
    worksheet.sheet_view.showGridLines = False
    worksheet.freeze_panes = "A2"
    del query

    header_fill = PatternFill("solid", fgColor="FF1E1E")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    stripe_fill = PatternFill("solid", fgColor="F8F8F8")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    header_row = 1
    data_start_row = 2
    for column_index, column_name in enumerate(dataframe.columns, start=1):
        cell = worksheet.cell(row=header_row, column=column_index, value=column_name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_index in range(data_start_row, data_start_row + len(dataframe)):
        base_fill = white_fill if (row_index - data_start_row) % 2 == 0 else stripe_fill
        for column_index in range(1, len(dataframe.columns) + 1):
            cell = worksheet.cell(row=row_index, column=column_index)
            cell.fill = base_fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="left", vertical="center")

    for column_letter, width in {
        "A": 24,
        "B": 42,
        "C": 28,
        "D": 18,
        "E": 10,
        "F": 10,
        "G": 34,
        "H": 18,
        "I": 28,
        "J": 42,
    }.items():
        worksheet.column_dimensions[column_letter].width = width

    worksheet.auto_filter.ref = f"A{header_row}:J{max(header_row, data_start_row + len(dataframe) - 1)}"


def style_raw_results_sheet(worksheet, dataframe: pd.DataFrame) -> None:
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    worksheet.sheet_view.showGridLines = False

    header_fill = PatternFill("solid", fgColor="E2E8F0")
    thin_border = Border(bottom=Side(style="thin", color="D9E2EC"))

    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="334155")
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="left", vertical="center")

    for row in worksheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def export_to_excel(
    records: list[dict[str, str]],
    query: str,
    *,
    run_context: RunContext | None = None,
    file_label: str = "",
    now: datetime | None = None,
    output_path: Path | None = None,
    raw_extra_columns: list[str] | None = None,
) -> Path:
    output_path = output_path or generate_filename(query, run_context=run_context, file_label=file_label, now=now)
    raw_dataframe = prepare_export_dataframe(records, extra_columns=raw_extra_columns)
    directory_dataframe = prepare_directory_dataframe(raw_dataframe)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        directory_dataframe.to_excel(writer, index=False, sheet_name="Businesses")
        raw_dataframe.to_excel(writer, index=False, sheet_name="Raw Data")

        businesses_sheet = writer.sheets["Businesses"]
        raw_sheet = writer.sheets["Raw Data"]

        style_directory_sheet(businesses_sheet, directory_dataframe, query)
        style_raw_results_sheet(raw_sheet, raw_dataframe)
        auto_adjust_excel_columns(raw_sheet, raw_dataframe)

    return output_path


def merge_email_fields_into_records(
    records: list[dict[str, str]],
    crawl_results: list[EmailCrawlResult],
) -> list[dict[str, str]]:
    enriched_records: list[dict[str, str]] = []
    for record, crawl_result in zip(records, crawl_results):
        enriched_record = dict(record)
        enriched_record["Primary Email"] = crawl_result.primary_email
        enriched_record["All Emails"] = ", ".join(crawl_result.all_emails)
        enriched_record["Email Source URL"] = crawl_result.email_source_url
        enriched_record["Email Crawl Status"] = crawl_result.email_crawl_status
        enriched_record["Email Crawl Error"] = crawl_result.email_crawl_error
        enriched_records.append(enriched_record)
    return enriched_records


def run_phase3_email_enrichment(
    combined_records: list[dict[str, str]],
    run_context: RunContext,
    *,
    max_workers: int = PHASE3_MAX_WORKERS,
    fetch_page: Callable[[str, int], tuple[str, str]] = fetch_html_page,
) -> Path:
    successful_records = select_success_records_for_export(combined_records)
    log(
        f"[phase3] Email enrichment starting for {len(successful_records)} successful rows "
        f"with {max(1, int(max_workers))} HTTP workers."
    )

    crawl_results: list[EmailCrawlResult] = [
        EmailCrawlResult(email_crawl_status="missing_website") for _ in successful_records
    ]

    if successful_records:
        with ThreadPoolExecutor(max_workers=max(1, int(max_workers))) as executor:
            future_to_index = {
                executor.submit(
                    crawl_website_for_emails,
                    normalize_space(str(record.get("Website", ""))),
                    fetch_page=fetch_page,
                ): index
                for index, record in enumerate(successful_records)
            }

            for future in as_completed(future_to_index):
                index = future_to_index[future]
                try:
                    crawl_results[index] = future.result()
                except Exception as exc:
                    crawl_results[index] = EmailCrawlResult(
                        email_crawl_status="worker_error",
                        email_crawl_error=format_email_crawl_error(exc),
                    )

    enriched_records = merge_email_fields_into_records(successful_records, crawl_results)
    output_path = build_phase3_output_path(run_context.main_query, run_context=run_context)
    export_to_excel(
        enriched_records,
        run_context.main_query,
        run_context=run_context,
        output_path=output_path,
        raw_extra_columns=PHASE3_RAW_EXTRA_COLUMNS,
    )
    log(f"[phase3] Saved email-enriched workbook to: {output_path}")
    return output_path


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Scrape Google Maps business listings for one or more CLI-provided search queries."
    )
    parser.add_argument(
        "--query",
        dest="queries",
        action="append",
        default=[],
        help=(
            "Google Maps search query to scrape. Repeat this option for multiple queries, "
            "for example: --query \"restaurants in Milan\" --query \"cafes in Rome\"."
        ),
    )
    parser.add_argument(
        "--queries-file",
        type=Path,
        help="Optional UTF-8 text file containing one search query per line. Lines starting with # are ignored.",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help=f"Directory for generated workbooks and checkpoints. Default: ./{RESULTS_DIR_NAME}.",
    )
    parser.add_argument(
        "--max-workers",
        type=int,
        default=MAX_WORKERS,
        help=f"Number of parallel worker browsers to use. Default: {MAX_WORKERS}.",
    )
    parser.add_argument(
        "--max-results",
        type=int,
        default=MAX_RESULTS,
        help="Maximum number of discovered listings to process in phase 2. Use 0 or a negative number for no cap.",
    )
    parser.add_argument(
        "--discovery-target",
        type=int,
        default=DISCOVERY_TARGET_RESULTS,
        help="Phase-1 discovery target. Use 0 or a negative number for no cap.",
    )
    parser.add_argument(
        "--country-prefix",
        default=DEFAULT_PHONE_COUNTRY_PREFIX,
        help=(
            "Optional country prefix to apply when normalizing extracted phone numbers. "
            f"Default: {DEFAULT_PHONE_COUNTRY_PREFIX or 'none'}."
        ),
    )
    return parser.parse_args(argv)


def main() -> None:
    global DEFAULT_PHONE_COUNTRY_PREFIX
    global MAX_RESULTS
    global DISCOVERY_TARGET_RESULTS
    global OUTPUT_DIR_OVERRIDE

    args = parse_args()
    ensure_runtime_preflight()
    if args.output_dir is not None:
        OUTPUT_DIR_OVERRIDE = args.output_dir.expanduser().resolve()
    queries = select_queries_for_run(args.queries, args.queries_file)

    DEFAULT_PHONE_COUNTRY_PREFIX = normalize_space(args.country_prefix) or DEFAULT_PHONE_COUNTRY_PREFIX
    MAX_RESULTS = None if args.max_results is None or args.max_results <= 0 else args.max_results
    DISCOVERY_TARGET_RESULTS = (
        0 if args.discovery_target is None or args.discovery_target <= 0 else int(args.discovery_target)
    )
    if DISCOVERY_TARGET_RESULTS <= 0:
        DISCOVERY_TARGET_RESULTS = 0
    max_workers = max(1, int(args.max_workers))

    run_context = create_run_context(queries)
    log(f"[batch] Run folder: {run_context.output_dir}")

    result = run_queries_sequentially(queries, max_workers=max_workers, run_context=run_context)
    exported_rows = len(prepare_export_dataframe(result.combined_records))
    log(f"\nSaved {exported_rows} unique rows to: {result.combined_output_path}")
    if result.email_enriched_output_path is not None:
        log(f"[phase3] Email-enriched workbook: {result.email_enriched_output_path}")
    if result.failed_queries:
        log(f"[batch] Failed queries: {', '.join(result.failed_queries)}")


if __name__ == "__main__":
    main()
