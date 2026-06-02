#!/usr/bin/env python3
from __future__ import annotations

import argparse
import html
import re
import socket
import ssl
import sys
import threading
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from html.parser import HTMLParser
from http.client import IncompleteRead
from pathlib import Path
from typing import Callable
from urllib.error import HTTPError, URLError
from urllib.parse import urljoin, urlsplit, urlunsplit
from urllib.request import Request, urlopen

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

PHASE3_MAX_WORKERS = 8
LOCALITY_SEARCH_TIMEOUT = 12
LOCALITY_HTTP_READ_CHUNK_SIZE = 65536
LOCALITY_HTTP_MAX_BYTES = 2_000_000
EMAIL_CRAWL_TIMEOUT = LOCALITY_SEARCH_TIMEOUT
EMAIL_CRAWL_PAGE_LIMIT = 5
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

LOG_LOCK = threading.Lock()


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


def normalize_space(value: str | None) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def fold_text(value: str | None) -> str:
    text = normalize_space(value).casefold()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(char for char in text if not unicodedata.combining(char))
    text = re.sub(r"[^\w\s]", " ", text)
    return normalize_space(text)


def normalize_input_path_value(value: str | None) -> str:
    return (value or "").strip()


def coerce_windows_path_for_current_platform(raw_path: str) -> str:
    windows_drive_match = re.fullmatch(r"([A-Za-z]):[\\/](.+)", raw_path)
    if windows_drive_match and not sys.platform.startswith("win"):
        drive_letter = windows_drive_match.group(1).casefold()
        remainder = windows_drive_match.group(2).replace("\\", "/")
        return f"/mnt/{drive_letter}/{remainder}"
    return raw_path


def resolve_input_workbook_path(input_workbook: str) -> Path:
    normalized_value = normalize_input_path_value(input_workbook)
    coerced_value = coerce_windows_path_for_current_platform(normalized_value)
    return Path(coerced_value).expanduser().resolve()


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
    return "\n".join(
        normalize_space(line)
        for line in text.replace("\r", "\n").splitlines()
        if normalize_space(line)
    )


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
    if (
        email_link_is_skipped_domain(normalized_url)
        or email_link_is_map_url(normalized_url)
        or email_link_is_download(normalized_url)
    ):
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
    fetch_page: Callable[[str, int], tuple[str, str]] | None = None,
    page_limit: int = EMAIL_CRAWL_PAGE_LIMIT,
    timeout: int = EMAIL_CRAWL_TIMEOUT,
) -> EmailCrawlResult:
    fetch_page = fetch_page or fetch_html_page

    normalized_website = normalize_website_url(website)
    if not normalized_website:
        return build_email_crawl_result([], crawl_status="missing_website")
    if (
        email_link_is_skipped_domain(normalized_website)
        or email_link_is_map_url(normalized_website)
        or email_link_is_download(normalized_website)
    ):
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


def extract_province_suffix(value: str) -> tuple[str, str]:
    text = normalize_space(value)
    match = re.search(r"\s+([A-Z]{2,3})$", text)
    if match:
        return normalize_space(text[: match.start()]), match.group(1)
    return text, ""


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
    output_path: Path,
    raw_extra_columns: list[str] | None = None,
) -> Path:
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


def records_from_dataframe(dataframe: pd.DataFrame) -> list[dict[str, str]]:
    working_dataframe = dataframe.copy()
    working_dataframe.columns = [normalize_space(str(column)) for column in working_dataframe.columns]
    working_dataframe = working_dataframe.fillna("")

    records: list[dict[str, str]] = []
    for row_index, row in enumerate(working_dataframe.to_dict(orient="records"), start=1):
        record = {column: "" if value is None else str(value) for column, value in row.items()}
        if not normalize_space(record.get("_sequence", "")):
            record["_sequence"] = f"{row_index:09d}"
        if "Discovery Index" not in record:
            record["Discovery Index"] = ""
        records.append(record)
    return records


def load_source_records(workbook_path: Path) -> tuple[str, list[dict[str, str]]]:
    with pd.ExcelFile(workbook_path, engine="openpyxl") as excel_file:
        if not excel_file.sheet_names:
            raise ValueError(f"Workbook has no worksheets: {workbook_path}")
        sheet_name = "Raw Data" if "Raw Data" in excel_file.sheet_names else excel_file.sheet_names[0]
        dataframe = pd.read_excel(excel_file, sheet_name=sheet_name, dtype=str, keep_default_na=False)
    return sheet_name, records_from_dataframe(dataframe)


def build_output_workbook_path(input_path: Path) -> Path:
    base_name = f"{input_path.stem}_with_emails"
    output_path = input_path.with_name(f"{base_name}.xlsx")
    suffix = 1
    while output_path.exists():
        output_path = input_path.with_name(f"{base_name}_{suffix}.xlsx")
        suffix += 1
    return output_path


def run_phase3_email_enrichment(
    combined_records: list[dict[str, str]],
    *,
    query: str,
    output_path: Path,
    max_workers: int = PHASE3_MAX_WORKERS,
    fetch_page: Callable[[str, int], tuple[str, str]] | None = None,
) -> Path:
    fetch_page = fetch_page or fetch_html_page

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
    export_to_excel(
        enriched_records,
        query,
        output_path=output_path,
        raw_extra_columns=PHASE3_RAW_EXTRA_COLUMNS,
    )
    log(f"[phase3] Saved email-enriched workbook to: {output_path}")
    return output_path


def enrich_workbook(
    input_path: Path,
    *,
    max_workers: int = PHASE3_MAX_WORKERS,
    fetch_page: Callable[[str, int], tuple[str, str]] | None = None,
) -> Path:
    source_sheet, records = load_source_records(input_path)
    output_path = build_output_workbook_path(input_path)
    query = normalize_space(records[0].get("Matched Queries", "")) if records else ""
    query = query or input_path.stem

    log(f"[phase3] Loaded {len(records)} row(s) from sheet '{source_sheet}'")
    return run_phase3_email_enrichment(
        records,
        query=query,
        output_path=output_path,
        max_workers=max_workers,
        fetch_page=fetch_page,
    )


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Run standalone phase-3 email enrichment for an existing workbook.")
    parser.add_argument(
        "input_workbook",
        help="Path to the input .xlsx workbook generated by main.py.",
    )
    parser.add_argument(
        "--max-workers",
        type=int,
        default=PHASE3_MAX_WORKERS,
        help=f"Number of parallel HTTP workers to use. Default: {PHASE3_MAX_WORKERS}.",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    input_workbook = normalize_input_path_value(args.input_workbook)
    if not input_workbook:
        print(
            "[phase3] No input workbook provided. Pass <input.xlsx> on the CLI.",
            file=sys.stderr,
        )
        return 1

    input_path = resolve_input_workbook_path(input_workbook)

    if not input_path.exists():
        print(f"[phase3] Input workbook not found: {input_path}", file=sys.stderr)
        return 1
    if not input_path.is_file():
        print(f"[phase3] Input path is not a file: {input_path}", file=sys.stderr)
        return 1
    if input_path.suffix.casefold() != ".xlsx":
        print(f"[phase3] Input workbook must be an .xlsx file: {input_path}", file=sys.stderr)
        return 1

    log(f"[phase3] Loading workbook from: {input_path}")
    output_path = enrich_workbook(
        input_path,
        max_workers=max(1, int(args.max_workers)),
        fetch_page=fetch_html_page,
    )
    print(output_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
