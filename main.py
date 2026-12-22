import hashlib
import html
import io
import json
import os
import re
import sys
import time
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from typing import Any
from urllib.parse import urljoin, urlparse

import pandas as pd
import pdfplumber
import requests
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

PAGE_URL = "https://rgkript.ru/raspisanie-zanyatiy/"
DEFAULT_GROUP = "ТЭТ-22"
STATE_FILE = Path(__file__).resolve().parent / "schedule_state.json"
DATA_FILE = Path(__file__).resolve().parent / "schedule_data.json"
MSK_TZ = timezone(timedelta(hours=3))
MAX_REPLACEMENT_DAYS = 14

DAYS_OF_WEEK = [
    "Понедельник",
    "Вторник",
    "Среда",
    "Четверг",
    "Пятница",
    "Суббота",
]

RUSSIAN_MONTHS_GENITIVE = {
    1: "января",
    2: "февраля",
    3: "марта",
    4: "апреля",
    5: "мая",
    6: "июня",
    7: "июля",
    8: "августа",
    9: "сентября",
    10: "октября",
    11: "ноября",
    12: "декабря",
}
RUSSIAN_MONTHS_BY_NAME = {name: num for num, name in RUSSIAN_MONTHS_GENITIVE.items()}

REQUEST_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    )
}

_TEACHER_ONLY_RE = re.compile(
    r"^[А-ЯЁ][а-яё-]+(?:\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.?|\s+[А-ЯЁ]\.[А-ЯЁ]\.?)"
    r"(?:\s*[,/]\s*[А-ЯЁ][а-яё-]+(?:\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.?|\s+[А-ЯЁ]\.[А-ЯЁ]\.?))*$"
)
_TEACHER_WITH_ROOM_RE = re.compile(
    r"^[А-ЯЁ][а-яё-]+(?:\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.?|\s+[А-ЯЁ]\.[А-ЯЁ]\.?)"
    r"(?:\s*(?:[,/]|\s)\s*[А-ЯЁ][а-яё-]+(?:\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.?|\s+[А-ЯЁ]\.[А-ЯЁ]\.?))*"
    r"(?:\s*\([^)]{1,40}\))?"
    r"(?:\s+(?:а\.?\s*[\w./-]+|каб\.?\s*[\w./-]+|ауд\.?\s*[\w./-]+|с/з|а/к\s*\d+|\d{2,3}[а-яА-Я]?))*"
    r"(?:\s*\([^)]{1,40}\))?$",
    re.IGNORECASE,
)
_ROOM_ONLY_RE = re.compile(
    r"^(?:а\.?\s*[\w./-]+|к\.?\s*\d+|[\w.-]+/к\.?\s*\d+|каб\.?\s*[\w./-]+|ауд\.?\s*[\w./-]+|"
    r"с/з|спорт\.?\s*зал|акт\.?\s*зал|\d{2,3}[а-яА-Я]?)$",
    re.IGNORECASE,
)
_MARKER_ONLY_RE = re.compile(
    r"^(?:нет|отмена|снята|снято|б[./\\]з|без\s+замены|[-–—]+|числ\.?|знам\.?|числитель|знаменатель|"
    r"[12I]{1,2}\s*п/?г\.?|[12]\s*нед\.?)$",
    re.IGNORECASE,
)
_CANCEL_WORDS_RE = re.compile(
    r"^(?:нет|нет\s+пары|отмена|отменена|отменено|снята|снято|пара\s+снята|пара\s+отменена|"
    r"занятий\s+нет|б\s*[./\\]\s*з\.?|без\s+замен[ыа]?|[-–—]+)$",
    re.IGNORECASE,
)


def normalize_space(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def load_state(path: Path) -> dict[str, Any]:
    if not path.exists():
        return {"xls": None, "pdfs": {}}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(data, dict):
            return {"xls": None, "pdfs": {}}
        return {
            "xls": data.get("xls"),
            "pdfs": data.get("pdfs") if isinstance(data.get("pdfs"), dict) else {},
        }
    except json.JSONDecodeError:
        return {"xls": None, "pdfs": {}}


def save_state(path: Path, state: dict[str, Any]) -> None:
    path.write_text(
        json.dumps(state, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )


def load_schedule_data(path: Path = DATA_FILE) -> dict[str, Any]:
    default_data: dict[str, Any] = {
        "schema_version": 1,
        "group_name": DEFAULT_GROUP,
        "updated_at": "",
        "xls": None,
        "replacements": {},
    }
    if not path.exists():
        return default_data
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return default_data
    if not isinstance(raw, dict):
        return default_data
    return {
        "schema_version": int(raw.get("schema_version") or 1),
        "group_name": str(raw.get("group_name") or DEFAULT_GROUP),
        "updated_at": str(raw.get("updated_at") or ""),
        "xls": raw.get("xls") if isinstance(raw.get("xls"), dict) else None,
        "replacements": raw.get("replacements") if isinstance(raw.get("replacements"), dict) else {},
    }


def save_schedule_data(path: Path, data: dict[str, Any]) -> None:
    path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )


def create_http_session() -> requests.Session:
    retry = Retry(
        total=4,
        connect=4,
        read=4,
        backoff_factor=2,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry)
    session = requests.Session()
    session.headers.update(REQUEST_HEADERS)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    return session


HTTP_SESSION = create_http_session()

SCHEDULE_LINK_SELECTOR = 'a[href*=".xls" i], a[href*=".pdf" i]'


class ScheduleBrowserSession:
    """Headless Chromium session for loading rgkript.ru and downloading schedule files with shared cookies."""

    def __init__(self, timeout_ms: int = 45_000, max_retries: int = 3) -> None:
        self.timeout_ms = timeout_ms
        self.max_retries = max_retries
        self._pw: Any = None
        self._browser: Any = None
        self._context: Any = None

    def __enter__(self) -> "ScheduleBrowserSession":
        from playwright.sync_api import sync_playwright

        self._pw = sync_playwright().start()
        self._browser = self._pw.chromium.launch(headless=True)
        self._context = self._browser.new_context(
            user_agent=REQUEST_HEADERS["User-Agent"],
            locale="ru-RU",
            ignore_https_errors=True,
        )
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        for obj, method in (
            (self._context, "close"),
            (self._browser, "close"),
            (self._pw, "stop"),
        ):
            if obj is not None:
                try:
                    getattr(obj, method)()
                except Exception:
                    pass
        self._context = None
        self._browser = None
        self._pw = None

    def fetch_page_html(self, url: str = PAGE_URL) -> str:
        if self._context is None:
            raise RuntimeError("ScheduleBrowserSession must be used as a context manager")

        target_host = (urlparse(url).hostname or "").lower()
        blocked_types = {"image", "media", "font", "stylesheet"}

        def _handle_route(route: Any) -> None:
            req = route.request
            host = (urlparse(req.url).hostname or "").lower()
            same_site = bool(target_host) and (host == target_host or host.endswith(f".{target_host}"))
            if not same_site or req.resource_type in blocked_types:
                route.abort()
            else:
                route.continue_()

        last_exc: Exception | None = None
        for attempt in range(1, self.max_retries + 1):
            page = self._context.new_page()
            try:
                page.route("**/*", _handle_route)
                page.goto(url, wait_until="domcontentloaded", timeout=self.timeout_ms)
                page.locator(SCHEDULE_LINK_SELECTOR).first.wait_for(
                    state="attached",
                    timeout=self.timeout_ms,
                )
                return page.content()
            except Exception as exc:
                last_exc = exc
                print(
                    f"Warning: Playwright page load attempt {attempt}/{self.max_retries} failed for {url}: {exc}",
                    file=sys.stderr,
                )
                if attempt < self.max_retries:
                    time.sleep(2 * attempt)
            finally:
                try:
                    page.close()
                except Exception:
                    pass

        raise RuntimeError(f"Failed to load {url} via Playwright after {self.max_retries} attempts: {last_exc}")

    def fetch_bytes(self, url: str) -> bytes:
        if self._context is None:
            raise RuntimeError("ScheduleBrowserSession must be used as a context manager")

        last_exc: Exception | None = None
        for attempt in range(1, self.max_retries + 1):
            try:
                resp = self._context.request.get(url, timeout=self.timeout_ms)
                if not resp.ok:
                    raise RuntimeError(f"HTTP {resp.status} {resp.status_text} for {url}")
                return resp.body()
            except Exception as exc:
                last_exc = exc
                print(
                    f"Warning: Playwright file download attempt {attempt}/{self.max_retries} failed for {url}: {exc}",
                    file=sys.stderr,
                )
                if attempt < self.max_retries:
                    time.sleep(2 * attempt)

        raise RuntimeError(f"Failed to download {url} via Playwright after {self.max_retries} attempts: {last_exc}")


def parse_schedule_page(html_text: str) -> tuple[dict[str, str] | None, list[dict[str, str]]]:
    soup = BeautifulSoup(html_text, "html.parser")
    content = soup.select_one("#page-525 .page-content") or soup.select_one(".page-content") or soup

    # 1. General .xls link inside the table with "УЧЕБНЫЕ ГРУППЫ" / "ПРЕПОДАВАТЕЛИ" images
    xls_info: dict[str, str] | None = None
    xls_links = content.select('table a[href$=".xls"], table a[href$=".XLS"]')
    if not xls_links:
        xls_links = [
            a
            for a in content.find_all("a", href=True)
            if urlparse(a["href"]).path.lower().endswith(".xls")
        ]

    if xls_links:
        first_href = urljoin(PAGE_URL, xls_links[0]["href"].strip())
        heading_tag = None
        for h3 in content.find_all("h3"):
            h3_text = h3.get_text(" ", strip=True).lower()
            if "расписание учебных занятий" in h3_text:
                heading_tag = h3
                break
        if not heading_tag:
            for h3 in content.find_all("h3"):
                if "расписание" in h3.get_text(" ", strip=True).lower():
                    heading_tag = h3
                    break
        title = normalize_space(heading_tag.get_text(" ", strip=True)) if heading_tag else "Расписание занятий"
        xls_info = {"url": first_href, "title": title}

    # 2. Replacement .pdf links ("ЗАМЕНЫ на ...")
    pdf_links: list[dict[str, str]] = []
    seen_urls: set[str] = set()

    candidates = content.select('blockquote a[href$=".pdf"], blockquote a[href$=".PDF"]')
    if not candidates:
        candidates = [
            a
            for a in content.find_all("a", href=True)
            if urlparse(a["href"]).path.lower().endswith(".pdf")
        ]

    for a in candidates:
        href = urljoin(PAGE_URL, a["href"].strip())
        link_text = normalize_space(a.get_text())
        parent_text = normalize_space(a.parent.get_text(" ", strip=True)) if a.parent else ""
        title = link_text if "замен" in link_text.lower() else parent_text

        if "замен" not in title.lower():
            continue

        if href not in seen_urls:
            seen_urls.add(href)
            pdf_links.append({"url": href, "title": title or Path(urlparse(href).path).name})

    return xls_info, pdf_links


def format_slot_lines(lines: list[str]) -> str:
    if not lines:
        return ""
    formatted: list[str] = []
    for line in lines:
        if re.match(r"^а\.", line, re.IGNORECASE) and formatted:
            formatted[-1] = f"{formatted[-1]} ({line})"
        else:
            formatted.append(line)
    return " / ".join(formatted)


def _clean_subject_fragment(raw: str) -> str:
    """Strip room numbers, teacher initials, and subgroup prefixes from a schedule line."""
    text = normalize_space(raw)
    if not text:
        return ""
    if (
        _ROOM_ONLY_RE.match(text)
        or _TEACHER_ONLY_RE.match(text)
        or _TEACHER_WITH_ROOM_RE.match(text)
        or _MARKER_ONLY_RE.match(text)
    ):
        return ""

    text = re.sub(r"\((?:а\.?|каб\.?|ауд\.?)\s*[^)]*\)", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\b(?:а\.|каб\.|ауд\.)\s*[\w./-]+$", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+[А-ЯЁ][а-яё-]+\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.?$", "", text)
    text = re.sub(
        r"^(?:[12I]{1,2}\s*п/?г\.?|числ\.?|знам\.?|числитель|знаменатель)\s*[:\-–]?\s*",
        "",
        text,
        flags=re.IGNORECASE,
    )
    text = normalize_space(text).strip(" /,-–:")

    if not text or len(text) < 2:
        return ""
    if (
        _ROOM_ONLY_RE.match(text)
        or _TEACHER_ONLY_RE.match(text)
        or _TEACHER_WITH_ROOM_RE.match(text)
        or _MARKER_ONLY_RE.match(text)
    ):
        return ""
    if text.isdigit():
        return ""
    return text


def extract_subjects_from_lines(lines: list[str]) -> list[str]:
    """Extract distinct subject names from a cell's lines."""
    found: list[str] = []
    seen_cf: set[str] = set()
    for raw_line in lines:
        line = normalize_space(raw_line)
        if not line:
            continue
        if (
            _ROOM_ONLY_RE.match(line)
            or _TEACHER_ONLY_RE.match(line)
            or _TEACHER_WITH_ROOM_RE.match(line)
            or _MARKER_ONLY_RE.match(line)
        ):
            continue
        for part in re.split(r"\s*/\s*", line):
            cleaned = _clean_subject_fragment(part)
            if cleaned:
                cf = cleaned.casefold()
                if cf not in seen_cf:
                    seen_cf.add(cf)
                    found.append(cleaned)
    return found


def _extract_xls_teachers(xls_bytes: bytes, group_name: str, group_subjects: list[str]) -> tuple[dict[str, list[str]], dict[str, list[str]]]:
    """Extract teacher -> subjects mappings from the 'Преподаватели' sheet if present."""
    try:
        df = pd.read_excel(
            io.BytesIO(xls_bytes),
            sheet_name="Преподаватели",
            header=None,
            engine="xlrd",
            dtype=object,
        )
    except Exception:
        return {}, {}

    if df.shape[1] < 2:
        return {}, {}

    group_pattern = re.compile(rf"(?<!\w){re.escape(group_name)}(?!\w)", re.IGNORECASE)
    group_subjects_cf = {s.casefold() for s in group_subjects}
    group_teachers: dict[str, list[str]] = {}
    all_teacher_subjects: dict[str, list[str]] = {}

    row_idx = 0
    while row_idx + 1 < len(df):
        day_check = df.iat[row_idx + 1, 1]
        teacher_val = df.iat[row_idx, 1]
        if (
            not pd.isna(day_check)
            and normalize_space(str(day_check)).casefold() == "понедельник"
            and not pd.isna(teacher_val)
        ):
            teacher_name = normalize_space(str(teacher_val))
            if teacher_name:
                slots_start = row_idx + 2
                max_col = min(df.shape[1], 7)
                t_group_subjs = group_teachers.setdefault(teacher_name, [])
                t_group_seen = {s.casefold() for s in t_group_subjs}
                t_all_subjs = all_teacher_subjects.setdefault(teacher_name, [])
                t_all_seen = {s.casefold() for s in t_all_subjs}

                for slot_idx in range(6):
                    r0 = slots_start + slot_idx * 4
                    if r0 >= len(df):
                        break
                    for c in range(1, max_col):
                        for offset in range(3):
                            rr = r0 + offset
                            if rr + 1 >= r0 + 4 or rr + 1 >= len(df):
                                break
                            cell_top = df.iat[rr, c]
                            cell_sub = df.iat[rr + 1, c]
                            if pd.isna(cell_top) or pd.isna(cell_sub):
                                continue
                            top_text = normalize_space(str(cell_top))
                            sub_text = normalize_space(str(cell_sub))
                            if not top_text or not sub_text:
                                continue
                            subjs = extract_subjects_from_lines([sub_text])
                            if not subjs:
                                continue
                            for subj in subjs:
                                cf = subj.casefold()
                                if cf not in t_all_seen:
                                    t_all_seen.add(cf)
                                    t_all_subjs.append(subj)
                            if group_pattern.search(top_text):
                                for subj in subjs:
                                    cf = subj.casefold()
                                    if cf not in t_group_seen:
                                        t_group_seen.add(cf)
                                        t_group_subjs.append(subj)
                row_idx += 26
                continue
        row_idx += 1

    filtered_group_teachers = {k: v for k, v in group_teachers.items() if v}
    other_teachers: dict[str, list[str]] = {}
    for teacher_name, subjs in all_teacher_subjects.items():
        if teacher_name in filtered_group_teachers or not subjs:
            continue
        if len(subjs) == 1 or any(s.casefold() in group_subjects_cf for s in subjs):
            other_teachers[teacher_name] = subjs

    return filtered_group_teachers, other_teachers


def parse_xls_structured(xls_bytes: bytes, group_name: str) -> dict[str, Any] | None:
    """Parse .xls schedule into structured dict (days, subjects, teachers, other_teachers)."""
    df = pd.read_excel(
        io.BytesIO(xls_bytes),
        sheet_name="Учебные группы",
        header=None,
        engine="xlrd",
        dtype=object,
    )

    target_norm = normalize_space(group_name).casefold()
    group_row: int | None = None

    for row_idx in range(len(df)):
        val = df.iat[row_idx, 1]
        if pd.isna(val):
            continue
        if normalize_space(str(val)).casefold() == target_norm:
            group_row = row_idx
            break

    if group_row is None:
        return None

    week_header = ""
    for r in range(max(0, group_row - 6), group_row):
        for c in range(min(df.shape[1], 7)):
            val = df.iat[r, c]
            if pd.isna(val):
                continue
            text = normalize_space(str(val))
            if any(k in text.lower() for k in ("учебных занятий", "семестр", "недел")) or re.search(
                r"\d{2}\.\d{2}\.\d{4}", text
            ):
                week_header = text
                break
        if week_header:
            break

    days_row = group_row + 1
    day_cols: list[tuple[int, str]] = []
    for c in range(1, min(df.shape[1], 8)):
        val = df.iat[days_row, c]
        if not pd.isna(val):
            day_text = normalize_space(str(val))
            if day_text:
                day_cols.append((c, day_text))

    if not day_cols:
        day_cols = [(i + 1, day) for i, day in enumerate(DAYS_OF_WEEK)]

    slots_start = days_row + 1
    days_payload: dict[str, list[dict[str, Any]]] = {day: [] for _, day in day_cols}
    all_subjects: list[str] = []
    seen_subjects_cf: set[str] = set()

    for slot_idx in range(6):
        r0 = slots_start + slot_idx * 4
        if r0 >= len(df):
            break

        time_val = df.iat[r0, 0]
        time_str = normalize_space(str(time_val)) if not pd.isna(time_val) else f"{slot_idx + 1} пара"
        if not time_str:
            time_str = f"{slot_idx + 1} пара"

        for col_idx, day_name in day_cols:
            cell_lines: list[str] = []
            for offset in range(4):
                rr = r0 + offset
                if rr >= len(df) or col_idx >= df.shape[1]:
                    continue
                val = df.iat[rr, col_idx]
                if pd.isna(val):
                    continue
                text = normalize_space(str(val))
                if text:
                    cell_lines.append(text)

            entry = format_slot_lines(cell_lines)
            if not entry:
                continue

            slot_subjects = extract_subjects_from_lines(cell_lines)
            for subj in slot_subjects:
                cf = subj.casefold()
                if cf not in seen_subjects_cf:
                    seen_subjects_cf.add(cf)
                    all_subjects.append(subj)

            days_payload[day_name].append(
                {
                    "slot_num": slot_idx + 1,
                    "time_str": time_str,
                    "display": entry,
                    "subjects": slot_subjects,
                }
            )

    sorted_subjects = sorted(all_subjects, key=lambda s: s.casefold())
    teachers, other_teachers = _extract_xls_teachers(xls_bytes, group_name, sorted_subjects)

    return {
        "week_header": week_header,
        "subjects": sorted_subjects,
        "days": days_payload,
        "teachers": teachers,
        "other_teachers": other_teachers,
    }


def _is_revision_pdf(url: str, title: str) -> bool:
    blob = f"{url} {title}".lower()
    return bool(re.search(r"(?:^|[^a-zа-яё])(?:izm|изм|испр)(?:[^a-zа-яё]|$)", blob))


def _format_xls_message(structured: dict[str, Any], group_name: str) -> str:
    lines_out: list[str] = [
        f"📅 <b>Расписание для группы {html.escape(group_name)}</b>"
    ]
    week_header = structured.get("week_header") or ""
    if week_header:
        lines_out.append(f"<i>{html.escape(week_header)}</i>")
    lines_out.append("")

    for day_name, lessons in structured["days"].items():
        lines_out.append(f"<b>{html.escape(day_name)}</b>:")
        if not lessons:
            lines_out.append("  — нет пар")
        else:
            for item in lessons:
                lines_out.append(
                    f"  <code>{html.escape(str(item['time_str']))}</code> — {html.escape(str(item['display']))}"
                )
        lines_out.append("")

    return "\n".join(lines_out).strip()


def parse_xls_for_group(xls_bytes: bytes, group_name: str) -> str | None:
    structured = parse_xls_structured(xls_bytes, group_name)
    if structured is None:
        return None
    return _format_xls_message(structured, group_name)


def clean_table_cell(cell: Any) -> str:
    if cell is None:
        return ""
    return normalize_space(str(cell))


def _parse_pair_numbers(pair_text: str) -> list[int]:
    """Extract and expand pair numbers (e.g. '4п', '1-3', '1, 2') clamped to 1..8."""
    nums: list[int] = []
    seen: set[int] = set()
    for match in re.finditer(r"(\d+)\s*[-–—]\s*(\d+)|(\d+)", pair_text):
        if match.group(1) and match.group(2):
            start, end = int(match.group(1)), int(match.group(2))
            if 1 <= start <= end <= 8:
                for n in range(start, end + 1):
                    if n not in seen:
                        seen.add(n)
                        nums.append(n)
                continue
            for n in (start, end):
                if 1 <= n <= 8 and n not in seen:
                    seen.add(n)
                    nums.append(n)
        elif match.group(3):
            n = int(match.group(3))
            if 1 <= n <= 8 and n not in seen:
                seen.add(n)
                nums.append(n)
    return nums


def extract_date_from_texts(texts: list[str], reference_date: date | None = None) -> str | None:
    """Extract YYYY-MM-DD date from DD.MM.YYYY, DD.MM.YY, or '<day> <russian_month>' strings."""
    ref = reference_date or datetime.now(MSK_TZ).date()
    for raw in texts:
        text = normalize_space(str(raw or ""))
        if not text:
            continue
        m_full = re.search(r"(?<!\d)(\d{1,2})\.(\d{1,2})\.(\d{4})(?!\d)", text)
        if m_full:
            d, m, y = int(m_full.group(1)), int(m_full.group(2)), int(m_full.group(3))
            try:
                return date(y, m, d).isoformat()
            except ValueError:
                pass
        m_short = re.search(r"(?<!\d)(\d{1,2})\.(\d{1,2})\.(\d{2})(?!\d)", text)
        if m_short:
            d, m, y2 = int(m_short.group(1)), int(m_short.group(2)), int(m_short.group(3))
            try:
                return date(2000 + y2, m, d).isoformat()
            except ValueError:
                pass
        lowered = text.lower()
        for m_word in re.finditer(r"(?<!\d)(\d{1,2})\s+([а-яё]+)", lowered):
            d = int(m_word.group(1))
            month_num = RUSSIAN_MONTHS_BY_NAME.get(m_word.group(2))
            if not month_num:
                continue
            year = ref.year
            if ref.month == 12 and month_num == 1:
                year += 1
            elif ref.month == 1 and month_num == 12:
                year -= 1
            try:
                return date(year, month_num, d).isoformat()
            except ValueError:
                pass
    return None


def parse_pdf_structured(pdf_bytes: bytes, group_name: str) -> tuple[list[str], list[dict[str, Any]]]:
    """Extract replacement headers and structured entry dicts for group_name from a PDF."""
    target_norm = normalize_space(group_name).casefold()
    group_pattern = re.compile(rf"(?<!\w){re.escape(group_name)}(?!\w)", re.IGNORECASE)

    headers_found: list[str] = []
    entries: list[dict[str, Any]] = []

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text() or ""
            for raw_line in page_text.splitlines():
                line = normalize_space(raw_line)
                if ("замены" in line.lower() or re.search(r"\d{1,2}\.\d{2}\.\d{2,4}", line)) and line not in headers_found:
                    if not group_pattern.search(line):
                        headers_found.append(line)

            if not group_pattern.search(page_text):
                continue

            entries_before = len(entries)
            tables = page.extract_tables() or []
            for table in tables:
                in_group_block = False
                for row in table:
                    if not row:
                        continue
                    cleaned = [clean_table_cell(c) for c in row]
                    if not any(cleaned):
                        continue

                    col0 = cleaned[0]
                    col0_cf = col0.casefold()
                    if col0_cf == target_norm or group_pattern.search(col0):
                        in_group_block = True
                    elif col0:
                        in_group_block = False
                        continue
                    elif not in_group_block:
                        continue

                    parts = [p for p in cleaned[1:] if p]
                    if not parts:
                        continue

                    if len(parts) >= 3:
                        pair, scheduled, *rest = parts
                        replacement = " ".join(rest)
                        pair_nums = _parse_pair_numbers(pair)
                        is_cancel = bool(_CANCEL_WORDS_RE.match(normalize_space(replacement)))
                        subjs = [] if is_cancel else extract_subjects_from_lines([replacement])
                        raw_line = f"{pair}: {scheduled} → {replacement}"
                        entries.append(
                            {
                                "pair_nums": pair_nums,
                                "scheduled": scheduled,
                                "replacement": replacement,
                                "subjects": subjs,
                                "raw_line": raw_line,
                                "is_cancellation": is_cancel,
                            }
                        )
                    else:
                        joined = " | ".join(parts)
                        pair_nums = _parse_pair_numbers(parts[0])
                        repl_part = parts[-1]
                        is_cancel = any(_CANCEL_WORDS_RE.match(normalize_space(p)) for p in parts[1:]) or (
                            len(parts) == 1 and bool(_CANCEL_WORDS_RE.match(normalize_space(repl_part)))
                        )
                        subjs = [] if is_cancel else extract_subjects_from_lines([repl_part])
                        entries.append(
                            {
                                "pair_nums": pair_nums,
                                "scheduled": "",
                                "replacement": repl_part,
                                "subjects": subjs,
                                "raw_line": joined,
                                "is_cancellation": is_cancel,
                            }
                        )

            if len(entries) == entries_before:
                for raw_line in page_text.splitlines():
                    line = normalize_space(raw_line)
                    if group_pattern.search(line):
                        without_group = group_pattern.sub("", line, count=1).strip(" |:-")
                        pair_nums = _parse_pair_numbers(without_group[:6])
                        is_cancel = bool(
                            _CANCEL_WORDS_RE.match(normalize_space(without_group))
                            or re.search(r"\b(?:б\s*[./\\]\s*з\.?|без\s+замен[ыа]?|отмен\w*|нет\s+пары)\b", without_group, re.IGNORECASE)
                        )
                        subjs = [] if is_cancel else extract_subjects_from_lines([without_group])
                        entries.append(
                            {
                                "pair_nums": pair_nums,
                                "scheduled": "",
                                "replacement": without_group,
                                "subjects": subjs,
                                "raw_line": without_group or line,
                                "is_cancellation": is_cancel,
                            }
                        )

    return headers_found, entries


def parse_pdf_for_group(pdf_bytes: bytes, group_name: str) -> tuple[list[str], list[str]]:
    headers_found, entries = parse_pdf_structured(pdf_bytes, group_name)
    return headers_found, [f"• {e['raw_line']}" for e in entries]


def send_telegram_message(token: str, chat_id: str, text: str) -> None:
    url = f"https://api.telegram.org/bot{token}/sendMessage"
    max_len = 4000
    chunks: list[str] = []
    remaining = text
    while len(remaining) > max_len:
        split_at = remaining.rfind("\n", 0, max_len)
        if split_at <= 0:
            split_at = max_len
        chunks.append(remaining[:split_at])
        remaining = remaining[split_at:].lstrip("\n")
    if remaining:
        chunks.append(remaining)

    for chunk in chunks:
        resp = HTTP_SESSION.post(
            url,
            data={
                "chat_id": chat_id,
                "text": chunk,
                "parse_mode": "HTML",
                "disable_web_page_preview": True,
            },
            timeout=30,
        )
        resp.raise_for_status()


def send_telegram_document(
    token: str,
    chat_id: str,
    filename: str,
    file_bytes: bytes,
    caption: str = "",
) -> None:
    url = f"https://api.telegram.org/bot{token}/sendDocument"
    data: dict[str, Any] = {"chat_id": chat_id}
    if caption:
        data["caption"] = caption[:1024]
    resp = HTTP_SESSION.post(
        url,
        data=data,
        files={"document": (filename, file_bytes, "application/pdf")},
        timeout=60,
    )
    resp.raise_for_status()


def _schedule_data_snapshot(data: dict[str, Any]) -> dict[str, Any]:
    return {k: v for k, v in data.items() if k != "updated_at"}


def _merge_pdf_entries(sorted_items: list[dict[str, Any]]) -> tuple[list[str], list[dict[str, Any]]]:
    headers: list[str] = []
    merged_entries: list[dict[str, Any]] = []
    for item in sorted_items:
        for hdr in item["headers"]:
            if hdr not in headers:
                headers.append(hdr)
        for entry in item["entries"]:
            entry_pairs = set(entry.get("pair_nums") or [])
            if entry_pairs:
                kept: list[dict[str, Any]] = []
                for prev in merged_entries:
                    prev_pairs = set(prev.get("pair_nums") or [])
                    if prev_pairs & entry_pairs:
                        remaining = [p for p in prev["pair_nums"] if p not in entry_pairs]
                        if remaining:
                            updated_prev = dict(prev)
                            updated_prev["pair_nums"] = remaining
                            kept.append(updated_prev)
                    else:
                        kept.append(prev)
                merged_entries = kept
            merged_entries.append(entry)
    return headers, merged_entries


def _build_stale_xls_fallback_url(xls_url: str, xls_title: str) -> str | None:
    """If the heading date is newer than the date in the .xls URL, build the expected updated URL."""
    title_date_iso = extract_date_from_texts([xls_title])
    url_date_iso = extract_date_from_texts([xls_url])
    if not title_date_iso or not url_date_iso or title_date_iso <= url_date_iso:
        return None
    title_date = date.fromisoformat(title_date_iso)
    url_date = date.fromisoformat(url_date_iso)
    old_full = url_date.strftime("%d.%m.%Y")
    new_full = title_date.strftime("%d.%m.%Y")
    parsed = urlparse(xls_url)
    if old_full not in parsed.path:
        return None
    new_path = parsed.path.replace(old_full, new_full, 1)
    # Normalize month segment if year/month rolled over (e.g. /2026/11/ -> /2026/12/)
    old_ym = f"/{url_date.year}/{url_date.month:02d}/"
    new_ym = f"/{title_date.year}/{title_date.month:02d}/"
    if old_ym in new_path and new_ym != old_ym:
        new_path = new_path.replace(old_ym, new_ym, 1)
    new_path = re.sub(r"/{2,}", "/", new_path)
    return parsed._replace(path=new_path).geturl()


def sync_schedule_and_data(
    browser_session: Any,
    state: dict[str, Any],
    schedule_data: dict[str, Any],
    group_name: str,
    send_message_fn: Any,
    send_document_fn: Any,
    today: date | None = None,
) -> tuple[bool, bool, bool]:
    """
    Fetch rgkript.ru, send Telegram alerts on new/changed files, and keep schedule_data updated.
    Returns (state_changed, data_changed, sent_anything).
    """
    ref_today = today or datetime.now(MSK_TZ).date()
    state_changed = False
    sent_anything = False
    before_snapshot = json.dumps(_schedule_data_snapshot(schedule_data), ensure_ascii=False, sort_keys=True)

    schedule_data["schema_version"] = 1
    schedule_data["group_name"] = group_name
    replacements_map: dict[str, Any] = schedule_data.setdefault("replacements", {})

    page_html = browser_session.fetch_page_html(PAGE_URL)
    xls_info, pdf_links = parse_schedule_page(page_html)
    print(f"Found XLS: {xls_info}")
    print(f"Found replacement PDFs: {len(pdf_links)}")

    # 1. Check general .xls schedule
    if xls_info:
        xls_url = xls_info["url"]
        xls_bytes: bytes | None = None
        fallback_url = _build_stale_xls_fallback_url(xls_url, xls_info["title"])
        if fallback_url:
            try:
                candidate_bytes = browser_session.fetch_bytes(fallback_url)
                if candidate_bytes:
                    print(
                        f"Detected stale XLS link ({xls_url}); using newer file matching title: {fallback_url}"
                    )
                    xls_url = fallback_url
                    xls_bytes = candidate_bytes
            except Exception as exc:
                print(
                    f"Info: newer XLS probe {fallback_url} unavailable ({exc}); falling back to linked URL.",
                    file=sys.stderr,
                )
        if xls_bytes is None:
            try:
                xls_bytes = browser_session.fetch_bytes(xls_url)
            except Exception as exc:
                print(f"Warning: failed to download XLS {xls_url} ({exc}).", file=sys.stderr)
                xls_bytes = None

        if xls_bytes is not None:
            xls_hash = sha256_bytes(xls_bytes)
            prev_xls = state.get("xls") or {}
            xls_alert_needed = prev_xls.get("url") != xls_url or prev_xls.get("sha256") != xls_hash
            prev_data_xls = schedule_data.get("xls") or {}
            xls_data_needed = (
                prev_data_xls.get("url") != xls_url
                or prev_data_xls.get("sha256") != xls_hash
                or prev_data_xls.get("title") != xls_info["title"]
                or not isinstance(prev_data_xls.get("days"), dict)
            )

            structured: dict[str, Any] | None = None
            if xls_alert_needed or xls_data_needed:
                structured = parse_xls_structured(xls_bytes, group_name)

            if xls_alert_needed:
                print(f"XLS changed or new: {xls_url} (sha256={xls_hash[:12]}...)")
                if structured is not None:
                    send_message_fn(_format_xls_message(structured, group_name))
                    sent_anything = True
                    print(f"Sent XLS schedule for group '{group_name}'.")
                else:
                    print(f"Group '{group_name}' not found in sheet 'Учебные группы'.")

                state["xls"] = {
                    "url": xls_url,
                    "sha256": xls_hash,
                    "title": xls_info["title"],
                }
                state_changed = True
            else:
                print("XLS schedule is unchanged.")

            if xls_data_needed and structured is not None:
                schedule_data["xls"] = {
                    "url": xls_url,
                    "sha256": xls_hash,
                    "title": xls_info["title"],
                    "week_header": structured["week_header"],
                    "subjects": structured["subjects"],
                    "days": structured["days"],
                    "teachers": structured["teachers"],
                    "other_teachers": structured["other_teachers"],
                }

    # 2. Check replacement .pdf files
    pdfs_state: dict[str, Any] = state.setdefault("pdfs", {})
    current_pdfs_by_date: dict[str, list[dict[str, Any]]] = {}

    for idx, pdf_item in enumerate(pdf_links):
        pdf_url = pdf_item["url"]
        pdf_title = pdf_item["title"]
        try:
            pdf_bytes = browser_session.fetch_bytes(pdf_url)
        except Exception as exc:
            print(f"Warning: failed to download PDF {pdf_url} ({exc}).", file=sys.stderr)
            continue

        pdf_hash = sha256_bytes(pdf_bytes)
        prev_pdf = pdfs_state.get(pdf_url) or {}
        pdf_alert_needed = prev_pdf.get("sha256") != pdf_hash

        hint_date = extract_date_from_texts([pdf_title, pdf_url], reference_date=ref_today)
        existing_rec = replacements_map.get(hint_date) if hint_date else None
        needs_parse = pdf_alert_needed or not (
            isinstance(existing_rec, dict) and pdf_hash in (existing_rec.get("source_hashes") or [])
        )

        headers_found: list[str] = []
        entries: list[dict[str, Any]] = []
        if needs_parse:
            headers_found, entries = parse_pdf_structured(pdf_bytes, group_name)
            iso_date = extract_date_from_texts([pdf_title, pdf_url, *headers_found], reference_date=ref_today)
        else:
            iso_date = hint_date

        if pdf_alert_needed:
            print(f"PDF changed or new: {pdf_url} (sha256={pdf_hash[:12]}...)")
            if entries:
                msg_lines = [
                    f"🔄 <b>{html.escape(pdf_title)}</b>",
                    f"Группа: <b>{html.escape(group_name)}</b>",
                ]
                if headers_found:
                    msg_lines.append(f"<i>{html.escape(headers_found[0])}</i>")
                msg_lines.append("")
                msg_lines.extend(html.escape(f"• {e['raw_line']}") for e in entries)
                send_message_fn("\n".join(msg_lines))

                filename = Path(urlparse(pdf_url).path).name or "zameny.pdf"
                send_document_fn(filename, pdf_bytes, pdf_title)
                sent_anything = True
                print(f"Sent PDF replacements and file '{filename}' for group '{group_name}'.")
            else:
                print(f"No replacements for '{group_name}' in '{pdf_title}'.")

            pdfs_state[pdf_url] = {
                "sha256": pdf_hash,
                "title": pdf_title,
            }
            state_changed = True
        else:
            print(f"PDF '{pdf_title}' is unchanged.")

        if iso_date:
            current_pdfs_by_date.setdefault(iso_date, []).append(
                {
                    "idx": idx,
                    "url": pdf_url,
                    "title": pdf_title,
                    "sha256": pdf_hash,
                    "is_revision": _is_revision_pdf(pdf_url, pdf_title),
                    "needs_parse": needs_parse,
                    "headers": headers_found,
                    "entries": entries,
                    "pdf_bytes": pdf_bytes,
                }
            )

    for iso_date, items in current_pdfs_by_date.items():
        sorted_items = sorted(items, key=lambda x: (1 if x["is_revision"] else 0, x["idx"]))
        source_hashes = [x["sha256"] for x in sorted_items]
        source_urls = [x["url"] for x in sorted_items]
        existing_rec = replacements_map.get(iso_date)
        if (
            isinstance(existing_rec, dict)
            and existing_rec.get("source_hashes") == source_hashes
            and existing_rec.get("source_urls") == source_urls
        ):
            continue

        for item in sorted_items:
            if not item["needs_parse"]:
                hdrs, ents = parse_pdf_structured(item["pdf_bytes"], group_name)
                item["headers"] = hdrs
                item["entries"] = ents

        merged_headers, merged_entries = _merge_pdf_entries(sorted_items)
        replacements_map[iso_date] = {
            "date": iso_date,
            "title": sorted_items[-1]["title"],
            "source_urls": source_urls,
            "source_hashes": source_hashes,
            "headers": merged_headers,
            "entries": merged_entries,
        }

    cutoff = (ref_today - timedelta(days=MAX_REPLACEMENT_DAYS)).isoformat()
    for old_date in [k for k in list(replacements_map) if k < cutoff]:
        replacements_map.pop(old_date, None)

    after_snapshot = json.dumps(_schedule_data_snapshot(schedule_data), ensure_ascii=False, sort_keys=True)
    data_changed = after_snapshot != before_snapshot
    if data_changed:
        schedule_data["updated_at"] = datetime.now(MSK_TZ).isoformat(timespec="seconds")

    return state_changed, data_changed, sent_anything


def main() -> int:
    token = os.environ.get("TELEGRAM_TOKEN", "").strip()
    chat_id = os.environ.get("TELEGRAM_CHAT_ID", "").strip()
    group_name = os.environ.get("GROUP_NAME", DEFAULT_GROUP).strip() or DEFAULT_GROUP

    if not token or not chat_id:
        print("Error: TELEGRAM_TOKEN and TELEGRAM_CHAT_ID must be set.", file=sys.stderr)
        return 1

    state = load_state(STATE_FILE)
    schedule_data = load_schedule_data(DATA_FILE)
    state_changed = False
    data_changed = False
    sent_anything = False

    print(f"Fetching {PAGE_URL} for group '{group_name}' via Playwright...")
    with ScheduleBrowserSession() as browser_session:
        try:
            state_changed, data_changed, sent_anything = sync_schedule_and_data(
                browser_session=browser_session,
                state=state,
                schedule_data=schedule_data,
                group_name=group_name,
                send_message_fn=lambda text: send_telegram_message(token, chat_id, text),
                send_document_fn=lambda fn, fb, cap: send_telegram_document(token, chat_id, fn, fb, caption=cap),
            )
        except Exception as exc:
            print(
                f"Warning: could not reach {PAGE_URL} ({exc}). Skipping this check.",
                file=sys.stderr,
            )
            return 0

    if state_changed:
        save_state(STATE_FILE, state)
        print("Updated schedule_state.json.")

    if data_changed:
        save_schedule_data(DATA_FILE, schedule_data)
        print("Updated schedule_data.json.")

    if not sent_anything:
        print(f"No new schedule/replacement changes for '{group_name}'. Exiting 0.")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
