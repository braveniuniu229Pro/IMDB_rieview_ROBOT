#!/usr/bin/env python3
"""
Pull IMDb reviews and export them to CSV.
"""

from __future__ import annotations

import argparse
import csv
import random
import re
import time
import zipfile
from dataclasses import asdict, dataclass
from http.cookies import SimpleCookie
from pathlib import Path
from typing import Any, Optional
import xml.etree.ElementTree as ET

import requests
from bs4 import BeautifulSoup, Tag

# ======================================================
# Global Config (edit these values before running script)
# ======================================================
TITLE_IDS = ["tt0111161"]
TITLE_IDS_FILE = ""
TITLE_MAP_XLSX_FILE = ""
XLSX_MOVIE_COLUMN = "电影"
XLSX_ID_COLUMN = "代码"
MAX_REVIEWS_PER_TITLE = 20

OUTPUT_DIR = Path("output")
OUTPUT_BASENAME = "imdb_reviews.csv"
SAVE_ONE_FILE_PER_TITLE = False
CSV_ENCODING = "utf-8-sig"

REQUEST_TIMEOUT_SECONDS = 25
REQUEST_RETRY_TIMES = 4
REQUEST_BACKOFF_SECONDS = 1.8
REQUEST_INTERVAL_SECONDS = 2.0
REQUEST_JITTER_SECONDS = 0.7

SCRAPE_MODE = "playwright"  # requests | playwright | auto

PLAYWRIGHT_HEADLESS = True
PLAYWRIGHT_SLOW_MO_MS = 0
PLAYWRIGHT_NAVIGATION_TIMEOUT_SECONDS = 45
PLAYWRIGHT_ACTION_TIMEOUT_SECONDS = 20
PLAYWRIGHT_WAIT_AFTER_LOAD_MORE_SECONDS = 1.6
PLAYWRIGHT_MANUAL_CHALLENGE_WAIT_SECONDS = 90
PLAYWRIGHT_STORAGE_STATE_PATH = ""
PLAYWRIGHT_SAVE_STORAGE_STATE_PATH = ""
PLAYWRIGHT_MAX_LOAD_MORE_CLICKS = 300
PLAYWRIGHT_PREPARE_ONLY = False

USER_AGENT = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)
ACCEPT_LANGUAGE = "en-US,en;q=0.9"
COOKIE_STRING = ""

BASE_URL = "https://www.imdb.com"
REVIEW_NODE_SELECTOR = (
    "div.review-container, article.user-review-item, article[data-testid='review-card-parent'], "
    "[data-testid='review-list'] article"
)
LOAD_MORE_SELECTORS = [
    "button.ipc-see-more__button",
    "button.ipl-load-more__button",
    "button[data-testid='load-more-trigger']",
    "button:has-text('Load more')",
    "button:has-text('Load More')",
]


@dataclass
class ReviewRecord:
    title_id: str
    review_id: str
    author: str
    review_date: str
    rating_10: Optional[int]
    review_title: str
    review_text: str
    helpfulness: str


@dataclass
class TitleTarget:
    title_id: str
    output_title: str


class WAFChallengeError(RuntimeError):
    """Raised when IMDb returns a WAF challenge page."""


def normalize_whitespace(value: str) -> str:
    return re.sub(r"\s+", " ", value).strip()


def extract_title_id(raw: str) -> Optional[str]:
    match = re.search(r"\b(tt\d{7,10})\b", raw, flags=re.IGNORECASE)
    if not match:
        return None
    return match.group(1).lower()


def collect_title_ids(title_ids_raw: str, title_ids_file: str) -> list[str]:
    parsed: list[str] = []
    seen: set[str] = set()

    def add_value(raw_value: str) -> None:
        for token in raw_value.replace("\n", ",").split(","):
            cleaned = token.strip()
            if not cleaned:
                continue
            title_id = extract_title_id(cleaned)
            if not title_id:
                continue
            if title_id in seen:
                continue
            seen.add(title_id)
            parsed.append(title_id)

    if title_ids_raw.strip():
        add_value(title_ids_raw)
    else:
        for item in TITLE_IDS:
            add_value(item)

    if title_ids_file.strip():
        file_path = Path(title_ids_file).expanduser()
        if not file_path.exists():
            raise SystemExit(f"--title-ids-file not found: {file_path}")
        content = file_path.read_text(encoding="utf-8")
        add_value(content)

    return parsed


XLSX_MAIN_NS = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def xlsx_column_index(cell_ref: str) -> Optional[int]:
    match = re.match(r"([A-Za-z]+)", cell_ref)
    if not match:
        return None
    letters = match.group(1).upper()
    index = 0
    for char in letters:
        index = index * 26 + (ord(char) - ord("A") + 1)
    return index - 1


def read_xlsx_shared_strings(book: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in book.namelist():
        return []
    root = ET.fromstring(book.read("xl/sharedStrings.xml"))
    results: list[str] = []
    for shared_string in root.findall(".//x:si", XLSX_MAIN_NS):
        parts = [item or "" for item in shared_string.itertext()]
        results.append("".join(parts).strip())
    return results


def read_xlsx_cell(cell: ET.Element, shared_strings: list[str]) -> str:
    cell_type = cell.attrib.get("t", "")
    if cell_type == "s":
        raw_index = cell.findtext("x:v", default="", namespaces=XLSX_MAIN_NS).strip()
        if not raw_index:
            return ""
        try:
            return shared_strings[int(raw_index)]
        except (ValueError, IndexError):
            return ""
    if cell_type == "inlineStr":
        inline = cell.find("x:is", XLSX_MAIN_NS)
        if inline is None:
            return ""
        return "".join(part or "" for part in inline.itertext()).strip()
    value = cell.findtext("x:v", default="", namespaces=XLSX_MAIN_NS)
    return value.strip()


def read_xlsx_first_sheet_rows(xlsx_path: Path) -> list[list[str]]:
    with zipfile.ZipFile(xlsx_path) as book:
        sheet_candidates = sorted(
            name
            for name in book.namelist()
            if name.startswith("xl/worksheets/") and name.endswith(".xml")
        )
        if not sheet_candidates:
            raise SystemExit(f"No worksheet found in xlsx file: {xlsx_path}")
        sheet_root = ET.fromstring(book.read(sheet_candidates[0]))
        shared_strings = read_xlsx_shared_strings(book)

    rows: list[list[str]] = []
    for row_node in sheet_root.findall(".//x:sheetData/x:row", XLSX_MAIN_NS):
        values_by_index: dict[int, str] = {}
        for cell in row_node.findall("x:c", XLSX_MAIN_NS):
            cell_ref = cell.attrib.get("r", "")
            index = xlsx_column_index(cell_ref)
            if index is None:
                index = len(values_by_index)
            values_by_index[index] = read_xlsx_cell(cell, shared_strings)

        if not values_by_index:
            rows.append([])
            continue

        max_index = max(values_by_index)
        row_values = [""] * (max_index + 1)
        for index, value in values_by_index.items():
            row_values[index] = value
        rows.append(row_values)
    return rows


def find_header_index(headers: list[str], expected_name: str) -> Optional[int]:
    expected = normalize_whitespace(expected_name).lower()
    for index, header in enumerate(headers):
        normalized_header = normalize_whitespace(header).lower()
        if normalized_header == expected:
            return index
    return None


def collect_title_targets_from_xlsx(
    xlsx_file: str,
    movie_column_name: str,
    id_column_name: str,
) -> list[TitleTarget]:
    xlsx_path = Path(xlsx_file).expanduser()
    if not xlsx_path.exists():
        raise SystemExit(f"--title-map-xlsx not found: {xlsx_path}")

    try:
        rows = read_xlsx_first_sheet_rows(xlsx_path)
    except zipfile.BadZipFile as exc:
        raise SystemExit(f"Invalid xlsx file: {xlsx_path}") from exc

    if not rows:
        return []

    headers = rows[0]
    movie_index = find_header_index(headers, movie_column_name)
    id_index = find_header_index(headers, id_column_name)
    if movie_index is None or id_index is None:
        raise SystemExit(
            "Cannot find required xlsx headers. "
            f"movie column='{movie_column_name}', id column='{id_column_name}', "
            f"actual headers={headers}"
        )

    parsed: list[TitleTarget] = []
    seen_ids: set[str] = set()
    for row_number, row in enumerate(rows[1:], start=2):
        raw_movie = row[movie_index].strip() if movie_index < len(row) else ""
        raw_id = row[id_index].strip() if id_index < len(row) else ""
        if not raw_movie and not raw_id:
            continue

        title_id = extract_title_id(raw_id)
        if not title_id:
            print(f"[xlsx] row {row_number} skipped, invalid IMDb ID: {raw_id}")
            continue
        if title_id in seen_ids:
            continue
        seen_ids.add(title_id)

        output_title = raw_movie if raw_movie else title_id
        parsed.append(TitleTarget(title_id=title_id, output_title=output_title))

    return parsed


def collect_targets(args: argparse.Namespace) -> list[TitleTarget]:
    if args.title_map_xlsx.strip():
        return collect_title_targets_from_xlsx(
            xlsx_file=args.title_map_xlsx,
            movie_column_name=args.xlsx_movie_column,
            id_column_name=args.xlsx_id_column,
        )
    title_ids = collect_title_ids(args.title_ids, args.title_ids_file)
    return [TitleTarget(title_id=title_id, output_title=title_id) for title_id in title_ids]


def pick_first_text(node: Tag, selectors: list[str]) -> str:
    for selector in selectors:
        target = node.select_one(selector)
        if target:
            text = normalize_whitespace(target.get_text(" ", strip=True))
            if text:
                return text
    return ""


def extract_review_id(node: Tag) -> str:
    direct_keys = (
        node.get("data-review-id"),
        node.get("id"),
    )
    for key in direct_keys:
        if key:
            return key

    child = node.select_one("[data-review-id]")
    if child and child.get("data-review-id"):
        return child["data-review-id"]

    for link in node.select("a[href]"):
        href = link.get("href", "")
        match = re.search(r"/review/(rw\d+)", href)
        if match:
            return match.group(1)
    return ""


def parse_rating(value: str) -> Optional[int]:
    if not value:
        return None
    match = re.search(r"(\d{1,2})\s*/\s*10", value)
    if match:
        rating = int(match.group(1))
        return rating if 0 <= rating <= 10 else None
    match = re.search(r"\b(\d{1,2})\b", value)
    if match:
        rating = int(match.group(1))
        return rating if 0 <= rating <= 10 else None
    return None


def parse_review_node(output_title: str, node: Tag) -> ReviewRecord:
    review_id = extract_review_id(node)

    author = pick_first_text(
        node,
        [
            ".display-name-link a",
            "[data-testid='author-link']",
            ".ipc-link--baseAlt",
        ],
    )

    review_date = pick_first_text(
        node,
        [
            ".review-date",
            "[data-testid='review-date']",
            "time",
        ],
    )

    rating_raw = pick_first_text(
        node,
        [
            ".rating-other-user-rating span",
            "[data-testid='review-rating'] span",
            ".ipc-rating-star--rating",
        ],
    )
    rating_10 = parse_rating(rating_raw)

    review_title = pick_first_text(
        node,
        [
            "a.title",
            ".title",
            "[data-testid='review-summary']",
            "h3.ipc-title__text",
        ],
    )

    review_text = pick_first_text(
        node,
        [
            ".text.show-more__control",
            ".content .text",
            "[data-testid='review-content']",
            ".ipc-html-content-inner-div",
        ],
    )

    helpfulness = pick_first_text(
        node,
        [
            ".actions.text-muted",
            "[data-testid='review-actions']",
        ],
    )

    return ReviewRecord(
        title_id=output_title,
        review_id=review_id,
        author=author,
        review_date=review_date,
        rating_10=rating_10,
        review_title=review_title,
        review_text=review_text,
        helpfulness=helpfulness,
    )


def find_review_nodes(soup: BeautifulSoup) -> list[Tag]:
    selectors = [
        "div.review-container",
        "article.user-review-item",
        "article[data-testid='review-card-parent']",
        "[data-testid='review-list'] article",
    ]
    for selector in selectors:
        nodes = soup.select(selector)
        if nodes:
            return nodes
    return []


def extract_pagination_key(soup: BeautifulSoup, html: str) -> Optional[str]:
    key_sources = [
        soup.select_one("div.load-more-data[data-key]"),
        soup.select_one("[data-pagination-key]"),
    ]
    for item in key_sources:
        if not item:
            continue
        data_key = item.get("data-key") or item.get("data-pagination-key")
        if data_key:
            return data_key

    regex_patterns = [
        r'data-key="([^"]+)"',
        r'"paginationKey"\s*:\s*"([^"]+)"',
        r"paginationKey=([A-Za-z0-9:_-]+)",
    ]
    for pattern in regex_patterns:
        match = re.search(pattern, html)
        if match:
            return match.group(1)
    return None


def parse_review_page(output_title: str, html: str) -> tuple[list[ReviewRecord], Optional[str]]:
    soup = BeautifulSoup(html, "html.parser")
    nodes = find_review_nodes(soup)
    reviews = []
    for node in nodes:
        record = parse_review_node(output_title, node)
        if record.review_title or record.review_text:
            reviews.append(record)
    pagination_key = extract_pagination_key(soup, html)
    return reviews, pagination_key


def build_session(cookie_string: str) -> requests.Session:
    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": USER_AGENT,
            "Accept-Language": ACCEPT_LANGUAGE,
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            "Connection": "keep-alive",
            "Referer": "https://www.imdb.com/",
        }
    )
    for item in parse_cookie_string(cookie_string):
        session.cookies.set(item["name"], item["value"], domain=item["domain"], path=item["path"])
    return session


def sleep_with_jitter(base_seconds: float, jitter_seconds: float) -> None:
    if base_seconds <= 0 and jitter_seconds <= 0:
        return
    low = max(0.0, base_seconds - max(0.0, jitter_seconds))
    high = max(0.0, base_seconds + max(0.0, jitter_seconds))
    time.sleep(random.uniform(low, high))


def parse_cookie_string(cookie_string: str) -> list[dict[str, Any]]:
    if not cookie_string.strip():
        return []
    cookie = SimpleCookie()
    cookie.load(cookie_string)
    results = []
    for key, morsel in cookie.items():
        results.append(
            {
                "name": key,
                "value": morsel.value,
                "domain": ".imdb.com",
                "path": "/",
            }
        )
    return results


def is_waf_or_challenge_html(html: str) -> bool:
    lowered = html.lower()
    markers = [
        "x-amzn-waf-action",
        "captcha",
        "verify you are human",
        "verify that you're not a robot",
        "security check",
        "robot check",
        "sorry, we just need to make sure",
        "403 forbidden",
        "access denied",
        "token.awswaf.com",
        "awswafintegration",
        "challenge-container",
        "window.gokuprops",
    ]
    return any(marker in lowered for marker in markers)


def fetch_html(
    session: requests.Session,
    url: str,
    timeout_seconds: int,
    retry_times: int,
    backoff_seconds: float,
    params: Optional[dict] = None,
) -> str:
    last_error: Optional[Exception] = None

    for attempt in range(1, retry_times + 1):
        try:
            response = session.get(url, params=params, timeout=timeout_seconds)
        except requests.RequestException as exc:
            last_error = exc
        else:
            waf_action = response.headers.get("x-amzn-waf-action", "").lower()
            if waf_action == "challenge":
                last_error = WAFChallengeError(
                    "IMDb returned WAF challenge. Try longer interval, different IP, or browser cookies."
                )
            elif response.status_code == 200 and is_waf_or_challenge_html(response.text):
                last_error = WAFChallengeError(
                    "IMDb returned challenge HTML page. Try Playwright mode or browser cookies."
                )
            elif response.status_code == 200:
                return response.text
            elif response.status_code in {429, 500, 502, 503, 504}:
                last_error = RuntimeError(f"Retryable status code: {response.status_code}")
            else:
                snippet = normalize_whitespace(response.text[:160])
                raise RuntimeError(
                    f"Unexpected status {response.status_code} for {response.url}. "
                    f"Response starts with: {snippet}"
                )

        if attempt < retry_times:
            time.sleep(backoff_seconds * attempt)

    if isinstance(last_error, WAFChallengeError):
        raise last_error
    raise RuntimeError(f"Failed to fetch {url} after {retry_times} attempts: {last_error}")


def crawl_title_reviews(
    session: requests.Session,
    title_id: str,
    output_title: str,
    max_reviews: int,
    timeout_seconds: int,
    retry_times: int,
    backoff_seconds: float,
    request_interval_seconds: float,
    request_jitter_seconds: float,
) -> list[ReviewRecord]:
    review_url = f"{BASE_URL}/title/{title_id}/reviews"
    ajax_url = f"{BASE_URL}/title/{title_id}/reviews/_ajax"

    html = fetch_html(
        session=session,
        url=review_url,
        timeout_seconds=timeout_seconds,
        retry_times=retry_times,
        backoff_seconds=backoff_seconds,
    )
    reviews, pagination_key = parse_review_page(output_title, html)

    deduped: list[ReviewRecord] = []
    seen_ids: set[str] = set()
    seen_keys: set[str] = set()

    def append_new(records: list[ReviewRecord]) -> int:
        added = 0
        for item in records:
            key = item.review_id or f"fallback_{hash(item.review_title + item.review_text)}"
            if key in seen_ids:
                continue
            seen_ids.add(key)
            deduped.append(item)
            added += 1
            if len(deduped) >= max_reviews:
                break
        return added

    append_new(reviews)
    print(f"[{title_id}] first page => {len(deduped)} reviews")

    while pagination_key and len(deduped) < max_reviews:
        if pagination_key in seen_keys:
            break
        seen_keys.add(pagination_key)

        sleep_with_jitter(request_interval_seconds, request_jitter_seconds)
        html = fetch_html(
            session=session,
            url=ajax_url,
            params={"paginationKey": pagination_key},
            timeout_seconds=timeout_seconds,
            retry_times=retry_times,
            backoff_seconds=backoff_seconds,
        )

        page_reviews, next_key = parse_review_page(output_title, html)
        added_now = append_new(page_reviews)
        print(f"[{title_id}] ajax page => +{added_now}, total={len(deduped)}")

        if added_now == 0 and next_key == pagination_key:
            break
        pagination_key = next_key

    return deduped[:max_reviews]


def get_playwright_objects() -> tuple[Any, Any]:
    try:
        from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
        from playwright.sync_api import sync_playwright
    except ImportError as exc:
        raise RuntimeError(
            "Playwright is not installed. Run:\n"
            "1) .venv/bin/pip install playwright\n"
            "2) .venv/bin/playwright install chromium"
        ) from exc
    return sync_playwright, PlaywrightTimeoutError


def open_playwright_runtime(
    cookie_string: str,
    headless: bool,
    slow_mo_ms: int,
    navigation_timeout_seconds: int,
    action_timeout_seconds: int,
    storage_state_path: str,
) -> tuple[Any, Any, Any, Any]:
    sync_playwright, _ = get_playwright_objects()
    playwright = sync_playwright().start()
    browser = playwright.chromium.launch(
        headless=headless,
        slow_mo=slow_mo_ms if slow_mo_ms > 0 else None,
    )

    context_kwargs: dict[str, Any] = {
        "user_agent": USER_AGENT,
        "locale": ACCEPT_LANGUAGE.split(",")[0].strip(),
        "extra_http_headers": {"Accept-Language": ACCEPT_LANGUAGE},
        "viewport": {"width": 1440, "height": 980},
    }
    if storage_state_path.strip():
        state_file = Path(storage_state_path).expanduser()
        if state_file.exists():
            context_kwargs["storage_state"] = str(state_file)
        else:
            print(f"Storage state file not found, ignoring: {state_file}")

    context = browser.new_context(**context_kwargs)
    cookies = parse_cookie_string(cookie_string)
    if cookies:
        context.add_cookies(cookies)

    page = context.new_page()
    page.set_default_timeout(action_timeout_seconds * 1000)
    page.set_default_navigation_timeout(navigation_timeout_seconds * 1000)
    return playwright, browser, context, page


def close_playwright_runtime(runtime: Optional[tuple[Any, Any, Any, Any]]) -> None:
    if not runtime:
        return
    playwright, browser, context, _page = runtime
    for closer in (context.close, browser.close, playwright.stop):
        try:
            closer()
        except Exception:
            pass


def save_playwright_storage_state(
    runtime: Optional[tuple[Any, Any, Any, Any]],
    save_path: str,
) -> None:
    if not runtime or not save_path.strip():
        return
    _, _, context, _ = runtime
    output = Path(save_path).expanduser()
    output.parent.mkdir(parents=True, exist_ok=True)
    context.storage_state(path=str(output))
    print(f"Saved Playwright storage state -> {output}")


def prepare_playwright_session(
    page: Any,
    title_id: str,
    manual_wait_seconds: int,
) -> None:
    review_url = f"{BASE_URL}/title/{title_id}/reviews"
    page.goto(review_url, wait_until="domcontentloaded")
    page.wait_for_timeout(1200)
    current_html = page.content()
    status_text = ""
    if is_waf_or_challenge_html(current_html):
        status_text = "challenge/blocked page"
    print(f"[prepare] opened {review_url} ({status_text or 'normal page'})")
    if manual_wait_seconds <= 0:
        return
    print(
        f"[prepare] please complete login/captcha in browser, waiting {manual_wait_seconds}s..."
    )
    page.wait_for_timeout(manual_wait_seconds * 1000)


def find_load_more_locator(page: Any) -> Optional[Any]:
    for selector in LOAD_MORE_SELECTORS:
        locator = page.locator(selector)
        if locator.count() == 0:
            continue
        candidate = locator.first
        try:
            if candidate.is_visible() and candidate.is_enabled():
                return candidate
        except Exception:
            continue
    return None


def crawl_title_reviews_playwright(
    page: Any,
    title_id: str,
    output_title: str,
    max_reviews: int,
    request_interval_seconds: float,
    request_jitter_seconds: float,
    wait_after_load_more_seconds: float,
    manual_challenge_wait_seconds: int,
    max_load_more_clicks: int,
) -> list[ReviewRecord]:
    _sync_playwright, PlaywrightTimeoutError = get_playwright_objects()
    review_url = f"{BASE_URL}/title/{title_id}/reviews"

    response = page.goto(review_url, wait_until="domcontentloaded")
    page.wait_for_timeout(1200)
    html = page.content()
    status_code = response.status if response else None
    if status_code and status_code >= 400:
        print(f"[{title_id}] playwright HTTP status: {status_code}")
    if is_waf_or_challenge_html(html):
        if manual_challenge_wait_seconds > 0:
            print(
                f"[{title_id}] challenge detected. "
                f"Please solve it in browser within {manual_challenge_wait_seconds}s..."
            )
            page.wait_for_timeout(manual_challenge_wait_seconds * 1000)
            html = page.content()
            page.wait_for_timeout(600)
        if is_waf_or_challenge_html(html):
            raise WAFChallengeError(
                "Playwright mode still got challenge page. Try headed mode + cookies + slower interval."
            )

    deduped: list[ReviewRecord] = []
    seen_ids: set[str] = set()

    def append_new(records: list[ReviewRecord]) -> int:
        added = 0
        for item in records:
            key = item.review_id or f"fallback_{hash(item.review_title + item.review_text)}"
            if key in seen_ids:
                continue
            seen_ids.add(key)
            deduped.append(item)
            added += 1
            if len(deduped) >= max_reviews:
                break
        return added

    page_reviews, _pagination_key = parse_review_page(output_title, html)
    append_new(page_reviews)
    print(f"[{title_id}] playwright first page => {len(deduped)} reviews")

    clicks = 0
    no_new_rounds = 0
    while len(deduped) < max_reviews and clicks < max_load_more_clicks:
        load_more = find_load_more_locator(page)
        if not load_more:
            break

        before_nodes = page.locator(REVIEW_NODE_SELECTOR).count()
        sleep_with_jitter(request_interval_seconds, request_jitter_seconds)
        load_more.scroll_into_view_if_needed()
        load_more.click()
        clicks += 1
        page.wait_for_timeout(max(0.0, wait_after_load_more_seconds) * 1000)
        try:
            page.wait_for_function(
                "({ selector, beforeCount }) => document.querySelectorAll(selector).length > beforeCount",
                arg={"selector": REVIEW_NODE_SELECTOR, "beforeCount": before_nodes},
                timeout=15000,
            )
        except PlaywrightTimeoutError:
            pass

        html = page.content()
        page_reviews, _ = parse_review_page(output_title, html)
        added_now = append_new(page_reviews)
        print(f"[{title_id}] playwright load-more => +{added_now}, total={len(deduped)}")

        if added_now == 0:
            no_new_rounds += 1
        else:
            no_new_rounds = 0
        if no_new_rounds >= 2:
            break

    return deduped[:max_reviews]


def write_reviews_csv(path: Path, rows: list[ReviewRecord]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = [name for name in ReviewRecord.__annotations__.keys()]
    with path.open("w", newline="", encoding=CSV_ENCODING) as file:
        writer = csv.DictWriter(file, fieldnames=fieldnames)
        writer.writeheader()
        for row in rows:
            writer.writerow(asdict(row))


def init_reviews_csv(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = [name for name in ReviewRecord.__annotations__.keys()]
    with path.open("w", newline="", encoding=CSV_ENCODING) as file:
        writer = csv.DictWriter(file, fieldnames=fieldnames)
        writer.writeheader()


def append_reviews_csv(path: Path, rows: list[ReviewRecord]) -> None:
    if not rows:
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = [name for name in ReviewRecord.__annotations__.keys()]
    with path.open("a", newline="", encoding=CSV_ENCODING) as file:
        writer = csv.DictWriter(file, fieldnames=fieldnames)
        for row in rows:
            writer.writerow(asdict(row))


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Scrape IMDb reviews and save to CSV.")
    parser.add_argument(
        "--mode",
        choices=["requests", "playwright", "auto"],
        default=SCRAPE_MODE,
        help="Scrape mode: requests | playwright | auto",
    )
    parser.add_argument(
        "--title-ids",
        default="",
        help="IMDb title IDs separated by comma, e.g. tt0111161,tt0109830",
    )
    parser.add_argument(
        "--title-ids-file",
        default=TITLE_IDS_FILE,
        help="Text file path containing IMDb IDs or URLs (comma/newline separated).",
    )
    parser.add_argument(
        "--title-map-xlsx",
        default=TITLE_MAP_XLSX_FILE,
        help="XLSX file path containing movie names and IMDb IDs.",
    )
    parser.add_argument(
        "--xlsx-movie-column",
        default=XLSX_MOVIE_COLUMN,
        help="Header name for movie title column in xlsx file.",
    )
    parser.add_argument(
        "--xlsx-id-column",
        default=XLSX_ID_COLUMN,
        help="Header name for IMDb ID column in xlsx file.",
    )
    parser.add_argument("--max-reviews", type=int, default=MAX_REVIEWS_PER_TITLE)
    parser.add_argument("--output", default=str(OUTPUT_DIR / OUTPUT_BASENAME))
    parser.add_argument("--sleep", type=float, default=REQUEST_INTERVAL_SECONDS)
    parser.add_argument("--jitter", type=float, default=REQUEST_JITTER_SECONDS)
    parser.add_argument("--timeout", type=int, default=REQUEST_TIMEOUT_SECONDS)
    parser.add_argument("--retries", type=int, default=REQUEST_RETRY_TIMES)
    parser.add_argument("--backoff", type=float, default=REQUEST_BACKOFF_SECONDS)
    parser.add_argument("--cookie-string", default=COOKIE_STRING)
    parser.add_argument(
        "--headless",
        dest="headless",
        action="store_true",
        help="Run Playwright in headless mode.",
    )
    parser.add_argument(
        "--headed",
        dest="headless",
        action="store_false",
        help="Run Playwright with visible browser window.",
    )
    parser.add_argument(
        "--slow-mo-ms",
        type=int,
        default=PLAYWRIGHT_SLOW_MO_MS,
        help="Playwright slow motion delay (milliseconds) per action.",
    )
    parser.add_argument(
        "--pw-nav-timeout",
        type=int,
        default=PLAYWRIGHT_NAVIGATION_TIMEOUT_SECONDS,
        help="Playwright navigation timeout in seconds.",
    )
    parser.add_argument(
        "--pw-action-timeout",
        type=int,
        default=PLAYWRIGHT_ACTION_TIMEOUT_SECONDS,
        help="Playwright action timeout in seconds.",
    )
    parser.add_argument(
        "--pw-manual-wait",
        type=int,
        default=PLAYWRIGHT_MANUAL_CHALLENGE_WAIT_SECONDS,
        help="Seconds to wait for manual challenge solving when blocked.",
    )
    parser.add_argument(
        "--pw-after-load-more",
        type=float,
        default=PLAYWRIGHT_WAIT_AFTER_LOAD_MORE_SECONDS,
        help="Seconds to wait after each Load More click.",
    )
    parser.add_argument(
        "--pw-max-clicks",
        type=int,
        default=PLAYWRIGHT_MAX_LOAD_MORE_CLICKS,
        help="Maximum number of Load More clicks per title in Playwright mode.",
    )
    parser.add_argument(
        "--pw-storage-state",
        default=PLAYWRIGHT_STORAGE_STATE_PATH,
        help="Optional Playwright storage state JSON path.",
    )
    parser.add_argument(
        "--pw-save-storage-state",
        default=PLAYWRIGHT_SAVE_STORAGE_STATE_PATH,
        help="Optional path to save Playwright storage state JSON on exit.",
    )
    parser.add_argument(
        "--pw-prepare-only",
        action="store_true",
        default=PLAYWRIGHT_PREPARE_ONLY,
        help="Only open headed browser for manual login/challenge solving, then save storage state and exit.",
    )
    parser.add_argument(
        "--per-title",
        dest="per_title",
        action="store_true",
        help="Save one CSV per title (filename will append title ID).",
    )
    parser.add_argument(
        "--single-file",
        dest="per_title",
        action="store_false",
        help="Save all titles into one CSV file.",
    )
    parser.set_defaults(per_title=SAVE_ONE_FILE_PER_TITLE, headless=PLAYWRIGHT_HEADLESS)
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    targets = collect_targets(args)
    if not targets:
        raise SystemExit(
            "No valid title IDs. Set TITLE_IDS, pass --title-ids, or provide --title-ids-file."
        )
    if args.max_reviews <= 0:
        raise SystemExit("--max-reviews must be > 0")
    mode = args.mode.lower().strip()
    if mode not in {"requests", "playwright", "auto"}:
        raise SystemExit("--mode must be one of: requests, playwright, auto")
    if args.pw_prepare_only and mode == "requests":
        raise SystemExit("--pw-prepare-only requires --mode playwright or --mode auto")

    session = build_session(args.cookie_string) if mode in {"requests", "auto"} else None
    playwright_runtime: Optional[tuple[Any, Any, Any, Any]] = None
    total_rows_saved = 0
    output_path = Path(args.output)
    if output_path.suffix.lower() != ".csv":
        output_path = output_path / OUTPUT_BASENAME

    print("Start scraping IMDb reviews...")
    title_ids = [target.title_id for target in targets]
    if len(title_ids) <= 10:
        print(f"Title IDs ({len(title_ids)}): {title_ids}")
    else:
        preview = ", ".join(title_ids[:10])
        print(f"Title IDs ({len(title_ids)} total): {preview}, ...")
    print(f"Mode: {mode}")
    print(f"Max reviews/title: {args.max_reviews}")
    print(f"Interval: {args.sleep}s +/- {args.jitter}s")
    if args.pw_prepare_only:
        print("Prepare-only: enabled")

    def ensure_playwright_runtime() -> tuple[Any, Any, Any, Any]:
        nonlocal playwright_runtime
        if playwright_runtime is None:
            playwright_runtime = open_playwright_runtime(
                cookie_string=args.cookie_string,
                headless=args.headless,
                slow_mo_ms=args.slow_mo_ms,
                navigation_timeout_seconds=args.pw_nav_timeout,
                action_timeout_seconds=args.pw_action_timeout,
                storage_state_path=args.pw_storage_state,
            )
        return playwright_runtime

    try:
        if args.pw_prepare_only:
            _playwright, _browser, _context, page = ensure_playwright_runtime()
            prepare_playwright_session(
                page=page,
                title_id=targets[0].title_id,
                manual_wait_seconds=args.pw_manual_wait,
            )
            print("Prepare-only done.")
            if not args.pw_save_storage_state.strip():
                print(
                    "Tip: add --pw-save-storage-state imdb_state.json so solved session can be reused later."
                )
        else:
            if not args.per_title:
                init_reviews_csv(output_path)
            for target in targets:
                title_id = target.title_id
                rows: list[ReviewRecord] = []
                try:
                    if mode == "requests":
                        if session is None:
                            raise RuntimeError("Requests session is not initialized.")
                        rows = crawl_title_reviews(
                            session=session,
                            title_id=title_id,
                            output_title=target.output_title,
                            max_reviews=args.max_reviews,
                            timeout_seconds=args.timeout,
                            retry_times=args.retries,
                            backoff_seconds=args.backoff,
                            request_interval_seconds=args.sleep,
                            request_jitter_seconds=args.jitter,
                        )
                    elif mode == "playwright":
                        _playwright, _browser, _context, page = ensure_playwright_runtime()
                        rows = crawl_title_reviews_playwright(
                            page=page,
                            title_id=title_id,
                            output_title=target.output_title,
                            max_reviews=args.max_reviews,
                            request_interval_seconds=args.sleep,
                            request_jitter_seconds=args.jitter,
                            wait_after_load_more_seconds=args.pw_after_load_more,
                            manual_challenge_wait_seconds=args.pw_manual_wait,
                            max_load_more_clicks=args.pw_max_clicks,
                        )
                    else:
                        if session is None:
                            raise RuntimeError("Requests session is not initialized.")
                        try:
                            rows = crawl_title_reviews(
                                session=session,
                                title_id=title_id,
                                output_title=target.output_title,
                                max_reviews=args.max_reviews,
                                timeout_seconds=args.timeout,
                                retry_times=args.retries,
                                backoff_seconds=args.backoff,
                                request_interval_seconds=args.sleep,
                                request_jitter_seconds=args.jitter,
                            )
                        except WAFChallengeError as requests_exc:
                            print(f"[{title_id}] requests blocked, fallback to Playwright: {requests_exc}")
                            _playwright, _browser, _context, page = ensure_playwright_runtime()
                            rows = crawl_title_reviews_playwright(
                                page=page,
                                title_id=title_id,
                                output_title=target.output_title,
                                max_reviews=args.max_reviews,
                                request_interval_seconds=args.sleep,
                                request_jitter_seconds=args.jitter,
                                wait_after_load_more_seconds=args.pw_after_load_more,
                                manual_challenge_wait_seconds=args.pw_manual_wait,
                                max_load_more_clicks=args.pw_max_clicks,
                            )
                except WAFChallengeError as exc:
                    print(f"[{title_id}] stopped by IMDb challenge: {exc}")
                    continue
                except Exception as exc:
                    print(f"[{title_id}] failed: {exc}")
                    continue

                if args.per_title:
                    title_path = output_path.with_name(f"{output_path.stem}_{title_id}.csv")
                    write_reviews_csv(title_path, rows)
                    print(f"[{title_id}] saved {len(rows)} reviews -> {title_path}")
                else:
                    append_reviews_csv(output_path, rows)
                    total_rows_saved += len(rows)
                    print(f"[{title_id}] appended {len(rows)} reviews -> {output_path}")
    finally:
        if args.pw_save_storage_state.strip():
            try:
                save_playwright_storage_state(playwright_runtime, args.pw_save_storage_state)
            except Exception as exc:
                print(f"Failed to save storage state: {exc}")
        close_playwright_runtime(playwright_runtime)

    if not args.pw_prepare_only:
        if not args.per_title:
            print(f"Saved {total_rows_saved} reviews -> {output_path}")

        if total_rows_saved == 0 and not args.per_title:
            print(
                "No rows saved. If IMDb blocks requests, try Playwright headed mode, "
                "higher --sleep, and pass --cookie-string."
            )


if __name__ == "__main__":
    main()
