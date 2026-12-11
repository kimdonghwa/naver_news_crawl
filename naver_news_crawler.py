from __future__ import annotations

import json
import random
import re
import time
from datetime import date, datetime, timedelta
from html import unescape
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, unquote, urlencode, urljoin, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup, Tag


# ============================================================
# 1. 사용자 설정
# ============================================================

# 여러 키워드를 돌리고 싶으면 ["ASML", "삼성전자", "하이닉스"]처럼 추가
KEYWORDS = ["ASML"]

# MODE 선택:
# - "daily"       : 특정 시작일~종료일을 하루씩 쪼개서 수집. 과거 기간 수집에 추천.
# - "last_1_day" : 네가 준 URL 방식. 최근 1일 뉴스만 수집.
MODE = "daily"

# MODE = "daily"일 때 사용
START_DATE = "2026-05-22"
END_DATE = "2026-06-11"

# 네이버 뉴스 정렬
# - "0": 관련도순
# - "1": 최신순
# - "2": 오래된순
SORT = "2"

# 날짜별 최대 페이지 수
# 네이버 검색은 결과가 많을 수 있으므로 안전장치로 둠.
# 1페이지당 약 10건이므로 200이면 최대 약 2,000건 시도.
MAX_PAGES_PER_PERIOD = 200

# 요청 간 대기시간. 너무 낮추지 않는 것을 추천.
SLEEP_MIN = 0.8
SLEEP_MAX = 1.8

# 결과 저장 폴더
OUTPUT_DIR = "output"

# 로컬 HTML 파일 테스트용.
# 예: LOCAL_HTML_TEST_PATH = r"C:\Users\me\Downloads\ASML _ 네이버 뉴스검색.html"
# 실제 크롤링을 할 때는 빈 문자열로 둔다.
LOCAL_HTML_TEST_PATH = ""


# ============================================================
# 2. 기본 상수 / 정규식
# ============================================================

SEARCH_BASE_URL = "https://search.naver.com/search.naver"
MORE_API_URL = "https://s.search.naver.com/p/newssearch/4/api/tab/more"

TITLE_SELECTOR = 'a[data-heatmap-target=".tit"], a.news_tit, a._sp_each_title'
PROFILE_SELECTOR = '[data-sds-comp="Profile"]'
PRESS_SELECTOR = ".sds-comps-profile-info-title-text"
DATE_AREA_SELECTOR = ".sds-comps-profile-info-subtexts"

EXACT_DATE_RE = re.compile(r"(\d{4})\.(\d{1,2})\.(\d{1,2})\.?")
DATE_TEXT_RE = re.compile(
    r"\d{4}\.\d{1,2}\.\d{1,2}\.?|"
    r"\d+\s*(?:초|분|시간|일|주|개월|년)\s*전|"
    r"오늘|어제|그제"
)
RELATIVE_DATE_RE = re.compile(r"(\d+)\s*(초|분|시간|일|주|개월|년)\s*전")

ACCESSIBILITY_NOISE_RE = re.compile(
    r"새\s*창\s*열림|"
    r"새창\s*열림|"
    r"새창열림|"
    r"레이어\s*열림|"
    r"레이어\s*닫힘"
)

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/125.0.0.0 Safari/537.36"
    ),
    "Accept": (
        "text/html,application/xhtml+xml,application/xml;q=0.9,"
        "application/json;q=0.8,*/*;q=0.7"
    ),
    "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7",
    "Connection": "keep-alive",
}

EXCEL_COLUMNS = [
    "keyword",
    "published_date",
    "press",
    "media",
    "article_hyperlink",
    "title",
    "published_text",
    "paper_info",
    "url",
    "naver_news_url",
    "press_url",
    "summary",
    "search_mode",
    "period_start",
    "period_end",
    "page_start",
    "search_page_url",
    "collected_at",
    "published_date_source",
]


# ============================================================
# 3. 유틸 함수
# ============================================================

def now_kst() -> datetime:
    """
    한국 시간 기준 현재 시각.
    Python 버전에 따라 zoneinfo가 안 될 수도 있어 fallback 포함.
    """
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("Asia/Seoul"))
    except Exception:
        return datetime.now()


def clean_text(value: str | None) -> str:
    if not value:
        return ""

    text = unescape(value)
    text = text.replace("\xa0", " ")

    # 네이버 접근성/숨김 안내 문구 제거
    text = ACCESSIBILITY_NOISE_RE.sub("", text)

    text = re.sub(r"\s+", " ", text).strip()
    text = text.replace("언론사 선정", "").strip()

    # 구두점 앞 불필요한 공백 제거
    text = re.sub(r"\s+([,.;:!?%…])", r"\1", text)

    # 따옴표/괄호 주변 공백 정리
    text = re.sub(r"([(\[\"'“‘])\s+", r"\1", text)
    text = re.sub(r"\s+([)\]\"'”’])", r"\1", text)

    # <mark>ASML</mark> 때문에 "ASML 과"처럼 벌어지는 조사 공백 보정
    text = re.sub(
        r"([A-Za-z0-9가-힣%])\s+"
        r"(은|는|이|가|을|를|와|과|도|의|에|로|으로|부터|까지|만|처럼|보다)"
        r"(?=[\s\.,…\"'”’\)]|$)",
        r"\1\2",
        text,
    )

    return text.strip()


def is_hidden_text_node(text_node) -> bool:
    """
    네이버 접근성/아이콘/숨김 텍스트인지 판단.
    예: <span class="blind">새 창 열림</span>
    """
    parent = getattr(text_node, "parent", None)

    while isinstance(parent, Tag):
        classes = set(parent.get("class", []))

        if classes & {
            "blind",
            "u_skip",
            "screen_out",
            "ir",
            "ir_wa",
            "spnew",
            "api_ico_alert",
        }:
            return True

        if parent.get("aria-hidden") == "true":
            return True

        style = parent.get("style", "")
        style_clean = style.replace(" ", "").lower()

        if "display:none" in style_clean or "visibility:hidden" in style_clean:
            return True

        parent = parent.parent

    return False


def get_text(tag: Tag | None) -> str:
    if tag is None:
        return ""

    parts: list[str] = []

    for text_node in tag.find_all(string=True):
        if is_hidden_text_node(text_node):
            continue

        text = str(text_node).strip()

        if text:
            parts.append(text)

    return clean_text(" ".join(parts))


def parse_yyyy_mm_dd(value: str) -> date:
    return datetime.strptime(value, "%Y-%m-%d").date()


def dot_date(d: date) -> str:
    return d.strftime("%Y.%m.%d")


def compact_date(d: date) -> str:
    return d.strftime("%Y%m%d")


def iter_dates(start_date: str, end_date: str):
    start = parse_yyyy_mm_dd(start_date)
    end = parse_yyyy_mm_dd(end_date)

    current = start
    while current <= end:
        yield current
        current += timedelta(days=1)


def safe_filename(text: str) -> str:
    text = re.sub(r'[\\/:*?"<>|]+', "_", text)
    text = re.sub(r"\s+", "_", text).strip("_")
    return text[:100] if text else "result"


def normalize_href(href: str) -> str:
    """
    href가 상대주소거나 네이버 클릭 로그 주소일 때 최대한 원문 URL로 정리.
    """
    if not href:
        return ""

    href = unescape(href.strip())

    if href.startswith("//"):
        href = "https:" + href
    elif href.startswith("/"):
        href = urljoin("https://search.naver.com", href)

    # 네이버 클릭 로그 URL 안에 u=원문URL 이 들어간 경우 처리
    try:
        parsed = urlparse(href)
        qs = parse_qs(parsed.query)
        if "u" in qs and qs["u"]:
            return unquote(qs["u"][0])
    except Exception:
        pass

    return href


def coerce_date(value: date | str | None) -> date | None:
    if value is None:
        return None
    if isinstance(value, date):
        return value
    return parse_yyyy_mm_dd(value)


# ============================================================
# 4. 네이버 URL 생성
# ============================================================

def sort_to_so(sort: str) -> str:
    """
    네이버 nso의 so 값.
    업로드한 HTML과 네가 준 URL에서는 오래된순 sort=2도 so:r 형태로 잡혀 있음.
    최신순 sort=1일 때는 so:dd를 사용.
    """
    return "dd" if str(sort) == "1" else "r"


def make_nso(
    mode: str,
    sort: str,
    target_date: date | None = None,
) -> str:
    so = sort_to_so(sort)

    if mode == "last_1_day":
        return f"so:{so},p:1d,a:all"

    if mode == "daily":
        if target_date is None:
            raise ValueError("daily 모드에서는 target_date가 필요합니다.")

        ymd = compact_date(target_date)
        return f"so:{so},p:from{ymd}to{ymd},a:all"

    raise ValueError(f"지원하지 않는 mode입니다: {mode}")


def build_search_url(
    keyword: str,
    mode: str,
    sort: str,
    start: int = 1,
    target_date: date | None = None,
) -> str:
    """
    첫 페이지 또는 fallback용 일반 네이버 뉴스 검색 URL.
    """
    if mode == "last_1_day":
        pd_value = "4"
        ds_value = ""
        de_value = ""
    elif mode == "daily":
        if target_date is None:
            raise ValueError("daily 모드에서는 target_date가 필요합니다.")
        pd_value = "3"
        ds_value = dot_date(target_date)
        de_value = dot_date(target_date)
    else:
        raise ValueError(f"지원하지 않는 mode입니다: {mode}")

    params = {
        "where": "news",
        "ssc": "tab.news.all",
        "query": keyword,
        "sm": "tab_opt",
        "sort": sort,
        "photo": "0",
        "field": "0",
        "pd": pd_value,
        "ds": ds_value,
        "de": de_value,
        "docid": "",
        "related": "0",
        "mynews": "0",
        "office_type": "0",
        "office_section_code": "0",
        "news_office_checked": "",
        "nso": make_nso(mode=mode, sort=sort, target_date=target_date),
        "is_sug_officeid": "0",
        "office_category": "0",
        "service_area": "0",
        "start": str(start),
    }

    return f"{SEARCH_BASE_URL}?{urlencode(params)}"


def build_more_api_url(
    keyword: str,
    mode: str,
    sort: str,
    start: int,
    target_date: date | None = None,
) -> str:
    """
    두 번째 페이지부터 사용하는 네이버 뉴스 더보기 API URL.
    업로드 HTML에서 확인된 s.search.naver.com/p/newssearch/3/api/tab/more 구조를 사용.
    """
    if mode == "last_1_day":
        pd_value = "4"
        ds_value = ""
        de_value = ""
    elif mode == "daily":
        if target_date is None:
            raise ValueError("daily 모드에서는 target_date가 필요합니다.")
        pd_value = "3"
        ds_value = dot_date(target_date)
        de_value = dot_date(target_date)
    else:
        raise ValueError(f"지원하지 않는 mode입니다: {mode}")

    params = {
        "abt": "null",
        "de": de_value,
        "ds": ds_value,
        "eid": "",
        "field": "0",
        "force_original": "",
        "is_dts": "0",
        "is_sug_officeid": "0",
        "mynews": "0",
        "news_office_checked": "",
        "nlu_query": "",
        "nqx_theme": json.dumps(
            {"theme": {"main": {"name": "site", "source": "TOS"}}},
            ensure_ascii=False,
            separators=(",", ":"),
        ),
        "nso": make_nso(mode=mode, sort=sort, target_date=target_date),
        "nx_and_query": "",
        "nx_search_hlquery": "",
        "nx_search_query": "",
        "nx_sub_query": "",
        "office_category": "0",
        "office_section_code": "0",
        "office_type": "0",
        "pd": pd_value,
        "photo": "0",
        "query": keyword,
        "query_original": "",
        "rev": "0",
        "service_area": "0",
        "sm": "tab_smr",
        "sort": sort,
        "spq": "0",
        "ssc": "tab.news.all",
        "start": str(start),
    }

    return f"{MORE_API_URL}?{urlencode(params)}"


# ============================================================
# 5. 요청 / 응답 처리
# ============================================================

def get_with_retries(
    session: requests.Session,
    url: str,
    referer: str | None = None,
    max_retries: int = 3,
    timeout: int = 15,
) -> str:
    headers = HEADERS.copy()

    if referer:
        headers["Referer"] = referer

    last_error: Exception | None = None

    for attempt in range(1, max_retries + 1):
        try:
            response = session.get(url, headers=headers, timeout=timeout)
            response.raise_for_status()
            return response.text

        except requests.RequestException as exc:
            last_error = exc
            print(f"  ! 요청 실패 {attempt}/{max_retries}: {exc}")

            if attempt < max_retries:
                time.sleep(1.5 * attempt + random.uniform(0.3, 1.0))

    raise RuntimeError(f"요청 실패: {url}") from last_error


def extract_html_from_json_object(obj: Any) -> str:
    """
    more API 응답이 JSON일 때, 내부 HTML 조각을 최대한 찾아낸다.
    네이버 응답 구조가 바뀔 수 있어 재귀적으로 탐색.
    """
    if obj is None:
        return ""

    if isinstance(obj, str):
        s = unescape(obj)
        if "<a" in s or "<div" in s or "data-heatmap-target" in s:
            return s
        return ""

    if isinstance(obj, list):
        chunks = []
        for item in obj:
            html = extract_html_from_json_object(item)
            if html:
                chunks.append(html)
        return "\n".join(chunks)

    if isinstance(obj, dict):
        preferred_keys = [
            "html",
            "contents",
            "content",
            "result",
            "data",
            "items",
            "list",
            "body",
        ]

        chunks = []

        for key in preferred_keys:
            if key in obj:
                html = extract_html_from_json_object(obj[key])
                if html:
                    chunks.append(html)

        if chunks:
            return "\n".join(chunks)

        for value in obj.values():
            html = extract_html_from_json_object(value)
            if html:
                chunks.append(html)

        return "\n".join(chunks)

    return ""


def response_text_to_html(text: str) -> str:
    """
    일반 HTML이면 그대로 반환.
    JSON이면 내부 HTML 조각을 추출.
    """
    stripped = text.strip()

    if stripped.startswith("{") or stripped.startswith("["):
        try:
            data = json.loads(stripped)
            html = extract_html_from_json_object(data)
            if html:
                return html
        except json.JSONDecodeError:
            pass

    return text


def html_has_news_titles(html: str) -> bool:
    return (
        'data-heatmap-target=".tit"' in html
        or "data-heatmap-target='.tit'" in html
        or "news_tit" in html
        or "_sp_each_title" in html
    )


def fetch_result_html(
    session: requests.Session,
    keyword: str,
    mode: str,
    sort: str,
    start: int,
    target_date: date | None = None,
) -> tuple[str, str]:
    """
    start=1은 일반 검색 페이지 사용.
    start=11부터는 more API를 먼저 시도하고,
    실패하거나 결과가 이상하면 일반 검색 URL로 fallback.
    """
    search_url = build_search_url(
        keyword=keyword,
        mode=mode,
        sort=sort,
        start=start,
        target_date=target_date,
    )

    if start == 1:
        raw = get_with_retries(session, search_url)
        return response_text_to_html(raw), search_url

    more_url = build_more_api_url(
        keyword=keyword,
        mode=mode,
        sort=sort,
        start=start,
        target_date=target_date,
    )

    try:
        raw = get_with_retries(session, more_url, referer=search_url)
        html = response_text_to_html(raw)

        if html_has_news_titles(html):
            return html, more_url

        print("  ! more API에서 기사 제목을 찾지 못해 일반 검색 URL로 재시도합니다.")

    except Exception as exc:
        print(f"  ! more API 실패, 일반 검색 URL로 재시도합니다: {exc}")

    raw = get_with_retries(session, search_url)
    return response_text_to_html(raw), search_url


# ============================================================
# 6. HTML 파싱
# ============================================================

def closest_news_card(title_a: Tag) -> Tag:
    """
    제목 a 태그에서 시작해 부모를 올라가며 기사 1개 카드 영역을 찾는다.

    조건:
    - 내부 제목 링크가 1개
    - Profile 컴포넌트가 있으면 가장 좋음
    """
    node: Tag | None = title_a
    best: Tag = title_a.parent if isinstance(title_a.parent, Tag) else title_a

    for _ in range(15):
        if not isinstance(node, Tag):
            break

        title_count = len(node.select(TITLE_SELECTOR))
        has_profile = node.select_one(PROFILE_SELECTOR) is not None
        has_body = node.select_one('a[data-heatmap-target=".body"]') is not None

        if title_count == 1 and has_profile:
            return node

        if title_count == 1 and has_body:
            best = node

        node = node.parent if isinstance(node.parent, Tag) else None

    return best


def extract_press(card: Tag) -> str:
    profile = card.select_one(PROFILE_SELECTOR)

    if profile:
        selectors = [
            PRESS_SELECTOR,
            ".sds-comps-profile-info-title",
            'a[data-heatmap-target=".prof"] span.sds-comps-text',
            'a[data-heatmap-target=".prof"]',
        ]

        for selector in selectors:
            el = profile.select_one(selector)
            text = get_text(el)
            if text:
                return text

    # 구형 네이버 뉴스 구조 fallback
    selectors = [
        "a.info.press",
        "span.info.press",
        "span._sp_each_source",
    ]

    for selector in selectors:
        el = card.select_one(selector)
        text = get_text(el)
        if text:
            return text

    return ""


def extract_press_url(card: Tag) -> str:
    profile = card.select_one(PROFILE_SELECTOR)

    if profile:
        a = profile.select_one('a[data-heatmap-target=".prof"]')
        if a and a.get("href"):
            return normalize_href(a["href"])

    return ""


def extract_published_text(card: Tag) -> str:
    profile = card.select_one(PROFILE_SELECTOR)

    if profile:
        date_area = profile.select_one(DATE_AREA_SELECTOR) or profile

        for el in date_area.select("span, a, div"):
            text = get_text(el)
            match = DATE_TEXT_RE.search(text)

            if match:
                return match.group(0).strip()

    # 구형 구조 fallback
    candidates = card.select("span, dd, div")
    for el in candidates:
        text = get_text(el)
        match = DATE_TEXT_RE.search(text)

        if match:
            return match.group(0).strip()

    return ""

def extract_profile_subtexts(card: Tag) -> list[str]:
    """
    언론사 아래 작은 정보 영역의 텍스트들을 순서대로 가져온다.

    예:
    ["2주 전"]
    ["A5면 1단", "2주 전"]
    ["2026.06.11.", "A5면 1단"]
    """
    profile = card.select_one(PROFILE_SELECTOR)

    if not profile:
        return []

    date_area = profile.select_one(DATE_AREA_SELECTOR)

    if not date_area:
        return []

    texts: list[str] = []
    seen: set[str] = set()

    for el in date_area.select("span, a, div"):
        text = get_text(el)

        if not text:
            continue

        if text in seen:
            continue

        seen.add(text)
        texts.append(text)

    return texts


def extract_paper_info(card: Tag, published_text: str = "") -> str:
    """
    Profile subtexts 영역에서 날짜가 아닌 나머지 텍스트를 그대로 가져온다.

    예:
    ["A5면 1단", "2주 전"] -> "A5면 1단"
    ["2주 전"] -> ""
    """
    subtexts = extract_profile_subtexts(card)

    if not subtexts:
        return ""

    extras: list[str] = []

    for text in subtexts:
        # 이미 날짜로 잡힌 텍스트는 제외
        if published_text and text == published_text:
            continue

        # 날짜 패턴이 들어간 텍스트는 제외
        if DATE_TEXT_RE.search(text):
            continue

        # 네이버 UI 텍스트 제외
        if text in {
            "네이버뉴스",
            "언론사 선정",
            "구독",
            "Keep에 저장",
            "Keep에 바로가기",
            "새 창 열림",
            "새창 열림",
            "새창열림",
        }:
            continue

        extras.append(text)

    return " | ".join(extras)


def extract_profile_extra_text(card: Tag, published_text: str = "") -> str:
    """
    Profile의 subtexts 영역에서 날짜를 제외한 나머지 텍스트를 그대로 가져온다.

    예:
    subtexts = ["A5면 1단", "2주 전"]
    published_text = "2주 전"

    반환:
    "A5면 1단"

    없으면 빈 문자열 반환.
    """
    subtexts = extract_profile_subtexts(card)

    if not subtexts:
        return ""

    extras: list[str] = []

    for text in subtexts:
        # 날짜 텍스트는 제외
        if published_text and text == published_text:
            continue

        # 날짜 패턴이 들어간 텍스트도 제외
        if DATE_TEXT_RE.search(text):
            continue

        # 불필요한 버튼/상태 텍스트 제외
        if text in {"네이버뉴스", "언론사 선정", "구독", "Keep에 저장", "Keep에 바로가기"}:
            continue

        extras.append(text)

    return " | ".join(extras)

def extract_naver_news_url(card: Tag) -> str:
    nav_a = card.select_one('a[data-heatmap-target=".nav"]')

    if nav_a and nav_a.get("href"):
        return normalize_href(nav_a["href"])

    # 구형 구조 fallback
    for a in card.select("a[href]"):
        href = a.get("href", "")
        text = get_text(a)

        if "n.news.naver.com" in href or text == "네이버뉴스":
            return normalize_href(href)

    return ""


def extract_summary(card: Tag) -> str:
    body_a = card.select_one('a[data-heatmap-target=".body"]')

    if body_a:
        return get_text(body_a)

    # 구형 구조 fallback
    selectors = [
        ".api_txt_lines.dsc_txt_wrap",
        ".news_dsc",
        ".dsc_wrap",
        "a.api_txt_lines",
    ]

    for selector in selectors:
        el = card.select_one(selector)
        text = get_text(el)
        if text:
            return text

    return ""


def normalize_published_date(
    published_text: str,
    fallback_date: date | str | None = None,
) -> tuple[str, str]:
    """
    반환:
    - published_date: YYYY-MM-DD
    - source:
      - naver_text        : 네이버 화면 날짜 텍스트에 정확 날짜가 있었음
      - search_filter     : 하루 단위 검색 날짜를 사용
      - relative_estimate : '3시간 전' 등을 현재시각 기준으로 추정
      - empty             : 날짜를 못 잡음
    """
    text = clean_text(published_text)

    exact = EXACT_DATE_RE.search(text)
    if exact:
        year, month, day = map(int, exact.groups())
        return date(year, month, day).isoformat(), "naver_text"

    fallback = coerce_date(fallback_date)
    if fallback:
        return fallback.isoformat(), "search_filter"

    now = now_kst()

    if "오늘" in text:
        return now.date().isoformat(), "relative_estimate"

    if "어제" in text:
        return (now.date() - timedelta(days=1)).isoformat(), "relative_estimate"

    if "그제" in text:
        return (now.date() - timedelta(days=2)).isoformat(), "relative_estimate"

    rel = RELATIVE_DATE_RE.search(text)
    if rel:
        amount = int(rel.group(1))
        unit = rel.group(2)

        if unit == "초":
            dt = now - timedelta(seconds=amount)
        elif unit == "분":
            dt = now - timedelta(minutes=amount)
        elif unit == "시간":
            dt = now - timedelta(hours=amount)
        elif unit == "일":
            dt = now - timedelta(days=amount)
        elif unit == "주":
            dt = now - timedelta(days=amount * 7)
        elif unit == "개월":
            dt = now - timedelta(days=amount * 30)
        elif unit == "년":
            dt = now - timedelta(days=amount * 365)
        else:
            dt = now

        return dt.date().isoformat(), "relative_estimate"

    return "", "empty"


def parse_naver_news_html(
    html: str,
    keyword: str,
    search_page_url: str = "",
    fallback_date: date | str | None = None,
    search_mode: str = "",
    period_start: str = "",
    period_end: str = "",
    page_start: int = 1,
) -> list[dict]:
    soup = BeautifulSoup(html, "html.parser")

    rows: list[dict] = []
    seen_urls: set[str] = set()

    title_links = soup.select(TITLE_SELECTOR)

    for title_a in title_links:
        if not isinstance(title_a, Tag):
            continue

        raw_href = title_a.get("href", "")
        url = normalize_href(raw_href)
        title = get_text(title_a)

        if not title or not url:
            continue

        if url in seen_urls:
            continue

        seen_urls.add(url)

        card = closest_news_card(title_a)

        press = extract_press(card)
        press_url = extract_press_url(card)

        published_text = extract_published_text(card)
        paper_info = extract_paper_info(
            card=card,
            published_text=published_text,
        )

        published_date, published_date_source = normalize_published_date(
            published_text=published_text,
            fallback_date=fallback_date,
        )

        naver_news_url = extract_naver_news_url(card)
        summary = extract_summary(card)

        rows.append(
            {
                "keyword": keyword,
                "press": press,
                "title": title,
                "published_date": published_date,
                "published_text": published_text,
                "paper_info": paper_info,
                "article_hyperlink": title,
                "url": url,
                "naver_news_url": naver_news_url,
                "press_url": press_url,
                "summary": summary,
                "search_mode": search_mode,
                "period_start": period_start,
                "period_end": period_end,
                "page_start": page_start,
                "search_page_url": search_page_url,
                "collected_at": now_kst().strftime("%Y-%m-%d %H:%M:%S"),
                "published_date_source": published_date_source,
            }
        )

    return rows
# ============================================================
# 7. 크롤링 본체
# ============================================================

def build_periods(mode: str, start_date: str, end_date: str):
    if mode == "last_1_day":
        yield None
        return

    if mode == "daily":
        yield from iter_dates(start_date, end_date)
        return

    raise ValueError(f"지원하지 않는 mode입니다: {mode}")


def crawl_naver_news(
    keyword: str,
    mode: str,
    start_date: str,
    end_date: str,
    sort: str = "2",
    max_pages_per_period: int = 200,
    sleep_min: float = 0.8,
    sleep_max: float = 1.8,
    max_empty_pages: int = 2,
) -> pd.DataFrame:
    session = requests.Session()

    all_rows: list[dict] = []
    seen_urls: set[str] = set()

    for target_date in build_periods(mode, start_date, end_date):
        if mode == "daily":
            assert isinstance(target_date, date)
            period_start = target_date.isoformat()
            period_end = target_date.isoformat()
            fallback_date = target_date
            label = target_date.isoformat()
        else:
            period_start = ""
            period_end = ""
            fallback_date = None
            label = "최근 1일"

        print(f"\n[수집 시작] keyword={keyword} / mode={mode} / period={label}")

        start = 1
        page_count = 0
        empty_streak = 0

        while page_count < max_pages_per_period:
            page_count += 1

            try:
                html, source_url = fetch_result_html(
                    session=session,
                    keyword=keyword,
                    mode=mode,
                    sort=sort,
                    start=start,
                    target_date=target_date if isinstance(target_date, date) else None,
                )

                rows = parse_naver_news_html(
                    html=html,
                    keyword=keyword,
                    search_page_url=source_url,
                    fallback_date=fallback_date,
                    search_mode=mode,
                    period_start=period_start,
                    period_end=period_end,
                    page_start=start,
                )

            except Exception as exc:
                print(f"  ! 파싱/요청 실패 start={start}: {exc}")
                empty_streak += 1

                if empty_streak >= max_empty_pages:
                    print("  - 연속 실패/빈 페이지가 많아 다음 기간으로 넘어갑니다.")
                    break

                start += 10
                time.sleep(random.uniform(sleep_min, sleep_max))
                continue

            if not rows:
                empty_streak += 1
                print(f"  - 결과 없음 start={start}")

                if empty_streak >= max_empty_pages:
                    print("  - 더 이상 결과가 없는 것으로 판단하고 다음 기간으로 넘어갑니다.")
                    break

            else:
                new_count = 0

                for row in rows:
                    dedup_key = row["url"]

                    if dedup_key in seen_urls:
                        continue

                    seen_urls.add(dedup_key)
                    all_rows.append(row)
                    new_count += 1

                print(
                    f"  - start={start}, 파싱={len(rows)}건, 신규={new_count}건"
                )

                if new_count == 0:
                    empty_streak += 1

                    if empty_streak >= max_empty_pages:
                        print("  - 신규 URL이 없어 다음 기간으로 넘어갑니다.")
                        break
                else:
                    empty_streak = 0

            start += 10
            time.sleep(random.uniform(sleep_min, sleep_max))

    df = pd.DataFrame(all_rows)

    if df.empty:
        return pd.DataFrame(columns=EXCEL_COLUMNS)

    for col in EXCEL_COLUMNS:
        if col not in df.columns:
            df[col] = ""

    df = df[EXCEL_COLUMNS]
    df = df.drop_duplicates(subset=["url"])

    df = df.sort_values(
        by=["keyword", "published_date", "press", "title"],
        ascending=[True, True, True, True],
    ).reset_index(drop=True)

    return df


def crawl_keywords() -> pd.DataFrame:
    dfs = []

    for keyword in KEYWORDS:
        df = crawl_naver_news(
            keyword=keyword,
            mode=MODE,
            start_date=START_DATE,
            end_date=END_DATE,
            sort=SORT,
            max_pages_per_period=MAX_PAGES_PER_PERIOD,
            sleep_min=SLEEP_MIN,
            sleep_max=SLEEP_MAX,
        )
        dfs.append(df)

    if not dfs:
        return pd.DataFrame(columns=EXCEL_COLUMNS)

    combined = pd.concat(dfs, ignore_index=True)

    if combined.empty:
        return pd.DataFrame(columns=EXCEL_COLUMNS)

    combined = combined.drop_duplicates(subset=["url"])
    combined = combined.reset_index(drop=True)

    return combined


# ============================================================
# 8. 엑셀 저장
# ============================================================

def make_media_value(paper_info) -> str:
    """
    paper_info에 값이 있으면 지면 기사로 판단.
    """
    if pd.isna(paper_info):
        return "Online"

    if str(paper_info).strip():
        return "Online/Printed"

    return "Online"


def convert_published_date_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    """
    published_date를 Excel 날짜 셀로 들어가게 변환.
    표시 형식은 나중에 yyyy/mm/dd로 지정한다.
    """
    result = df.copy()

    if "published_date" not in result.columns:
        return result

    parsed_dates = pd.to_datetime(result["published_date"], errors="coerce")

    result["published_date"] = [
        value.date() if not pd.isna(value) else ""
        for value in parsed_dates
    ]

    return result


def apply_date_format_and_header(ws, source_header: str = "published_date", display_header: str = "날짜"):
    """
    Excel 시트에서 published_date 헤더를 '날짜'로 바꾸고,
    날짜 셀 표시 형식을 yyyy/mm/dd로 지정한다.
    """
    if ws.max_row < 1:
        return

    header_to_col = {
        cell.value: cell.column
        for cell in ws[1]
    }

    date_col = header_to_col.get(source_header) or header_to_col.get(display_header)

    if not date_col:
        return

    ws.cell(row=1, column=date_col).value = display_header

    for row_idx in range(2, ws.max_row + 1):
        cell = ws.cell(row=row_idx, column=date_col)

        if cell.value not in (None, ""):
            cell.number_format = "yyyy/mm/dd"


def apply_article_hyperlinks(ws):
    """
    article_hyperlink 컬럼에 title을 표시하고 url로 하이퍼링크를 건다.
    """
    if ws.max_row < 1:
        return

    header_to_col = {
        cell.value: cell.column
        for cell in ws[1]
    }

    article_link_col = header_to_col.get("article_hyperlink")
    title_col = header_to_col.get("title")
    url_col = header_to_col.get("url")

    if not (article_link_col and title_col and url_col):
        return

    for row_idx in range(2, ws.max_row + 1):
        title_value = ws.cell(row=row_idx, column=title_col).value
        url_value = ws.cell(row=row_idx, column=url_col).value

        link_cell = ws.cell(row=row_idx, column=article_link_col)

        if title_value and url_value:
            link_cell.value = title_value
            link_cell.hyperlink = url_value
            link_cell.style = "Hyperlink"
        else:
            link_cell.value = title_value or ""

def format_worksheet(writer: pd.ExcelWriter, sheet_name: str):
    ws = writer.sheets[sheet_name]

    try:
        from openpyxl.utils import get_column_letter
    except Exception:
        return

    ws.freeze_panes = "A2"

    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = ws.dimensions

    for col_idx, column_cells in enumerate(ws.columns, start=1):
        max_length = 0

        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(value))

        width = min(max(max_length + 2, 10), 80)
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def save_to_excel(df: pd.DataFrame, output_path: str | Path):
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    if df.empty:
        df_to_save = pd.DataFrame(columns=EXCEL_COLUMNS)
    else:
        df_to_save = df.copy()

        # URL 기준 중복 제거
        if "url" in df_to_save.columns:
            df_to_save = df_to_save.drop_duplicates(subset=["url"])

        # 하이퍼링크 표시 컬럼 생성
        if "article_hyperlink" not in df_to_save.columns:
            df_to_save["article_hyperlink"] = df_to_save.get("title", "")

        # 지면 정보 컬럼 생성
        if "paper_info" not in df_to_save.columns:
            df_to_save["paper_info"] = ""

        # media 컬럼 생성
        df_to_save["media"] = df_to_save["paper_info"].apply(make_media_value)

        for col in EXCEL_COLUMNS:
            if col not in df_to_save.columns:
                df_to_save[col] = ""

        # 컬럼 순서 고정
        df_to_save = df_to_save[EXCEL_COLUMNS]

        # Excel 날짜 셀로 들어가도록 변환
        df_to_save = convert_published_date_for_excel(df_to_save)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df_to_save.to_excel(writer, index=False, sheet_name="articles")

        ws = writer.sheets["articles"]

        # articles 시트: 날짜 헤더/표시 형식, 하이퍼링크 적용
        apply_date_format_and_header(ws)
        apply_article_hyperlinks(ws)

        if df_to_save.empty:
            daily_summary = pd.DataFrame(columns=["published_date", "article_count"])
            press_summary = pd.DataFrame(columns=["press", "article_count"])
            keyword_summary = pd.DataFrame(columns=["keyword", "article_count"])
        else:
            daily_summary = (
                df_to_save.groupby("published_date", dropna=False)
                .size()
                .reset_index(name="article_count")
            )

            # 날짜 정렬용 보조 컬럼
            daily_summary["_sort_date"] = pd.to_datetime(
                daily_summary["published_date"],
                errors="coerce",
            )
            daily_summary = (
                daily_summary
                .sort_values("_sort_date")
                .drop(columns=["_sort_date"])
            )

            press_summary = (
                df_to_save.groupby("press", dropna=False)
                .size()
                .reset_index(name="article_count")
                .sort_values("article_count", ascending=False)
            )

            keyword_summary = (
                df_to_save.groupby("keyword", dropna=False)
                .size()
                .reset_index(name="article_count")
                .sort_values("article_count", ascending=False)
            )

        daily_summary.to_excel(writer, index=False, sheet_name="daily_summary")
        press_summary.to_excel(writer, index=False, sheet_name="press_summary")
        keyword_summary.to_excel(writer, index=False, sheet_name="keyword_summary")

        # daily_summary도 날짜 형식 적용
        apply_date_format_and_header(
            writer.sheets["daily_summary"],
            source_header="published_date",
            display_header="날짜",
        )

        format_worksheet(writer, "articles")
        format_worksheet(writer, "daily_summary")
        format_worksheet(writer, "press_summary")
        format_worksheet(writer, "keyword_summary")

    print(f"\n[엑셀 저장 완료] {output_path.resolve()}")
# ============================================================
# 9. 로컬 HTML 테스트
# ============================================================

def run_local_html_test():
    html_path = Path(LOCAL_HTML_TEST_PATH)

    if not html_path.exists():
        raise FileNotFoundError(f"로컬 HTML 파일을 찾을 수 없습니다: {html_path}")

    html = html_path.read_text(encoding="utf-8", errors="ignore")

    keyword = KEYWORDS[0] if KEYWORDS else "TEST"

    rows = parse_naver_news_html(
        html=html,
        keyword=keyword,
        search_page_url=str(html_path),
        fallback_date=None,
        search_mode="local_html",
        period_start="",
        period_end="",
        page_start=1,
    )

    df = pd.DataFrame(rows)

    if df.empty:
        df = pd.DataFrame(columns=EXCEL_COLUMNS)
    else:
        for col in EXCEL_COLUMNS:
            if col not in df.columns:
                df[col] = ""
        df = df[EXCEL_COLUMNS]

    output_path = Path(OUTPUT_DIR) / f"local_html_test_{safe_filename(keyword)}.xlsx"
    save_to_excel(df, output_path)

    print(f"[로컬 HTML 파싱 건수] {len(df)}")
    if not df.empty:
        print(df[["press", "published_text", "title", "url"]].head(10).to_string(index=False))


# ============================================================
# 10. 실행부
# ============================================================

def main():
    if LOCAL_HTML_TEST_PATH:
        run_local_html_test()
        return

    df = crawl_keywords()

    keyword_part = safe_filename("_".join(KEYWORDS))

    if MODE == "daily":
        date_part = f"{START_DATE}_to_{END_DATE}"
    else:
        date_part = "last_1_day"

    output_path = Path(OUTPUT_DIR) / f"naver_news_{keyword_part}_{date_part}.xlsx"

    save_to_excel(df, output_path)

    print(f"[전체 수집 건수] {len(df)}")

    if not df.empty:
        preview_cols = ["keyword","press","published_date","published_text","paper_info","title","url"]
        print("\n[미리보기]")
        print(df[preview_cols].head(10).to_string(index=False))


if __name__ == "__main__":
    main()