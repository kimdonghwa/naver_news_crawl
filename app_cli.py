from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path

import pandas as pd

from naver_news_crawler import (
    crawl_naver_news,
    save_to_excel,
    safe_filename,
)


SORT_OPTIONS = {
    "0": "관련도순",
    "1": "최신순",
    "2": "오래된순",
}

SORT_ALIASES = {
    "0": "0",
    "관련도": "0",
    "관련도순": "0",

    "1": "1",
    "최신": "1",
    "최신순": "1",

    "2": "2",
    "오래된": "2",
    "오래된순": "2",
    "old": "2",
}

DEFAULT_MAX_PAGES_PER_PERIOD = 200
DEFAULT_SLEEP_MIN = 0.8
DEFAULT_SLEEP_MAX = 1.8
OUTPUT_DIR = "output"


def print_header():
    print("=" * 70)
    print("네이버 뉴스 검색 크롤러")
    print("수집 항목: 키워드, 언론사, 기사제목, 날짜, URL")
    print("저장 형식: Excel .xlsx")
    print("=" * 70)


def input_required(prompt: str) -> str:
    while True:
        value = input(prompt).strip()
        if value:
            return value
        print("값을 입력해 주세요.")


def normalize_date_text(value: str) -> str:
    """
    허용 입력:
    - 2026-05-22
    - 2026.05.22
    - 20260522
    - 2026/05/22
    """
    value = value.strip()
    value = value.replace("/", "-").replace(".", "-")
    value = re.sub(r"-+$", "", value)

    if re.fullmatch(r"\d{8}", value):
        value = f"{value[:4]}-{value[4:6]}-{value[6:8]}"

    try:
        parsed = datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError as exc:
        raise ValueError(
            f"날짜 형식이 올바르지 않습니다: {value} "
            f"/ 예: 2026-05-22"
        ) from exc

    return parsed.isoformat()


def parse_keywords(raw: str) -> list[str]:
    """
    허용 입력:
    - ASML
    - ASML, 삼성전자, SK하이닉스
    """
    keywords = [
        keyword.strip()
        for keyword in raw.split(",")
        if keyword.strip()
    ]

    unique_keywords = list(dict.fromkeys(keywords))

    if not unique_keywords:
        raise ValueError("키워드를 1개 이상 입력해야 합니다.")

    return unique_keywords


def ask_keywords() -> list[str]:
    while True:
        raw = input_required(
            "\n키워드를 입력하세요. 여러 개면 쉼표로 구분하세요.\n"
            "예: ASML 또는 ASML, 삼성전자, SK하이닉스\n"
            "입력: "
        )

        try:
            return parse_keywords(raw)
        except ValueError as exc:
            print(exc)


def ask_period() -> tuple[str, str, str, str]:
    """
    반환:
    - mode
    - start_date
    - end_date
    - period_label

    허용 입력:
    - Enter                    → 최근 1일
    - 2026-05-22               → 하루만
    - 2026-05-22~2026-06-11    → 날짜 범위
    """
    print("\n날짜를 입력하세요.")
    print("- 최근 1일: 그냥 Enter")
    print("- 하루만: 2026-05-22")
    print("- 범위: 2026-05-22~2026-06-11")

    while True:
        raw = input("입력: ").strip()

        if raw == "":
            return "last_1_day", "", "", "최근_1일"

        raw = re.sub(r"\s+", "", raw)

        try:
            if "~" in raw:
                start_raw, end_raw = raw.split("~", 1)
                start_date = normalize_date_text(start_raw)
                end_date = normalize_date_text(end_raw)

                if start_date > end_date:
                    start_date, end_date = end_date, start_date

                return "daily", start_date, end_date, f"{start_date}_to_{end_date}"

            target_date = normalize_date_text(raw)
            return "daily", target_date, target_date, target_date

        except ValueError as exc:
            print(exc)
            print("다시 입력해 주세요.")


def ask_sort() -> str:
    print("\n정렬 방식을 선택하세요.")
    print("0: 관련도순")
    print("1: 최신순")
    print("2: 오래된순")
    print("그냥 Enter를 누르면 오래된순입니다.")

    while True:
        raw = input("정렬 선택 [2]: ").strip()

        if raw == "":
            return "2"

        if raw in SORT_ALIASES:
            return SORT_ALIASES[raw]

        print("정렬 값은 0, 1, 2 또는 관련도순/최신순/오래된순으로 입력해 주세요.")


def parse_exclude_words(raw: str) -> list[str]:
    """
    기사 제목 제외어 파싱.

    허용 입력:
    - 주가, 부동산, ETF
    - 주가; 부동산; ETF
    - 주가 | 부동산 | ETF
    """
    if not raw.strip():
        return []

    words = [
        word.strip()
        for word in re.split(r"[,，;；|]+", raw)
        if word.strip()
    ]

    unique_words = list(dict.fromkeys(words))
    return unique_words


def ask_title_exclude_words() -> list[str]:
    print("\n기사 제목 제외어를 입력하세요.")
    print("- 제목에 제외어가 포함된 기사는 articles 시트에서 제외됩니다.")
    print("- 제외된 기사는 excluded_by_title 시트에 따로 저장됩니다.")
    print("- 여러 개면 쉼표로 구분하세요.")
    print("- 제외어가 없으면 그냥 Enter를 누르세요.")
    print("예: 주가, 부동산, ETF, IPO")

    raw = input("제외어 입력 [없음]: ").strip()
    return parse_exclude_words(raw)


def normalize_for_exclude_match(value) -> str:
    """
    제외어 비교용 정규화.
    - 대소문자 무시
    - 공백 무시

    예:
    '스페이스 X'와 '스페이스X'를 같은 것으로 봄.
    """
    if pd.isna(value):
        return ""

    text = str(value).casefold()
    text = re.sub(r"\s+", "", text)
    return text


def find_matched_exclude_word(title, exclude_words: list[str]) -> str:
    """
    제목에 포함된 제외어를 찾는다.
    없으면 빈 문자열 반환.
    """
    normalized_title = normalize_for_exclude_match(title)

    if not normalized_title:
        return ""

    for word in exclude_words:
        normalized_word = normalize_for_exclude_match(word)

        if normalized_word and normalized_word in normalized_title:
            return word

    return ""


def split_excluded_articles(
    df: pd.DataFrame,
    exclude_words: list[str],
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    제목 제외어 기준으로 저장 대상 / 제외 대상을 분리한다.

    반환:
    - kept_df: articles 시트에 저장할 기사
    - excluded_df: excluded_by_title 시트에 저장할 기사
    """
    if df.empty:
        excluded_empty = df.copy()
        excluded_empty["matched_exclude_word"] = ""
        excluded_empty["excluded_reason"] = ""
        return df.copy(), excluded_empty

    if not exclude_words or "title" not in df.columns:
        excluded_empty = df.iloc[0:0].copy()
        excluded_empty["matched_exclude_word"] = ""
        excluded_empty["excluded_reason"] = ""
        return df.copy(), excluded_empty

    match_series = df["title"].apply(
        lambda title: find_matched_exclude_word(title, exclude_words)
    )

    exclude_mask = match_series != ""

    kept_df = df.loc[~exclude_mask].copy().reset_index(drop=True)
    excluded_df = df.loc[exclude_mask].copy().reset_index(drop=True)

    if excluded_df.empty:
        excluded_df["matched_exclude_word"] = ""
        excluded_df["excluded_reason"] = ""
    else:
        excluded_df["matched_exclude_word"] = match_series.loc[exclude_mask].values
        excluded_df["excluded_reason"] = "기사 제목에 제외어 포함"

    return kept_df, excluded_df


def ask_int(prompt: str, default: int, min_value: int = 1) -> int:
    while True:
        raw = input(f"{prompt} [{default}]: ").strip()

        if raw == "":
            return default

        try:
            value = int(raw)
        except ValueError:
            print("숫자로 입력해 주세요.")
            continue

        if value < min_value:
            print(f"{min_value} 이상의 숫자를 입력해 주세요.")
            continue

        return value


def ask_output_path(
    keywords: list[str],
    period_label: str,
    sort: str,
) -> Path:
    keyword_part = safe_filename("_".join(keywords))
    sort_part = safe_filename(SORT_OPTIONS.get(sort, sort))
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    default_filename = (
        f"naver_news_{keyword_part}_{period_label}_{sort_part}_{timestamp}.xlsx"
    )

    default_path = Path(OUTPUT_DIR) / default_filename

    print("\n저장 파일명을 입력하세요.")
    print("그냥 Enter를 누르면 자동 파일명으로 저장합니다.")
    print(f"자동 파일명: {default_path}")

    raw = input("저장 경로: ").strip()

    if raw == "":
        return default_path

    output_path = Path(raw)

    if output_path.suffix.lower() != ".xlsx":
        output_path = output_path.with_suffix(".xlsx")

    return output_path


def run_crawling(
    keywords: list[str],
    mode: str,
    start_date: str,
    end_date: str,
    sort: str,
    max_pages_per_period: int,
) -> pd.DataFrame:
    all_dfs: list[pd.DataFrame] = []

    for keyword in keywords:
        print("\n" + "-" * 70)
        print(f"키워드 수집 시작: {keyword}")
        print("-" * 70)

        df = crawl_naver_news(
            keyword=keyword,
            mode=mode,
            start_date=start_date,
            end_date=end_date,
            sort=sort,
            max_pages_per_period=max_pages_per_period,
            sleep_min=DEFAULT_SLEEP_MIN,
            sleep_max=DEFAULT_SLEEP_MAX,
        )

        all_dfs.append(df)

    if not all_dfs:
        return pd.DataFrame()

    result_df = pd.concat(all_dfs, ignore_index=True)

    if not result_df.empty and "url" in result_df.columns:
        result_df = result_df.drop_duplicates(subset=["url"])
        result_df = result_df.reset_index(drop=True)

    return result_df

def make_media_value(paper_info) -> str:
    if pd.isna(paper_info):
        return "Online"

    if str(paper_info).strip():
        return "Online/Printed"

    return "Online"


def convert_published_date_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    result = df.copy()

    if "published_date" not in result.columns:
        return result

    parsed_dates = pd.to_datetime(result["published_date"], errors="coerce")

    result["published_date"] = [
        value.date() if not pd.isna(value) else ""
        for value in parsed_dates
    ]

    return result


def prepare_output_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """
    excluded_by_title 같은 추가 시트도 articles와 비슷한 컬럼 순서로 저장하기 위한 함수.
    """
    result = df.copy()

    if "paper_info" not in result.columns:
        result["paper_info"] = ""

    if "article_hyperlink" not in result.columns:
        result["article_hyperlink"] = result.get("title", "")

    result["media"] = result["paper_info"].apply(make_media_value)

    first_columns = [
        "keyword",
        "published_date",
        "press",
        "media",
        "article_hyperlink",
    ]

    for col in first_columns:
        if col not in result.columns:
            result[col] = ""

    other_columns = [
        col for col in result.columns
        if col not in first_columns
    ]

    result = result[first_columns + other_columns]
    result = convert_published_date_for_excel(result)

    return result

def format_appended_worksheet(writer: pd.ExcelWriter, sheet_name: str):
    """
    app_cli.py에서 추가로 붙이는 시트용 서식.
    """
    ws = writer.sheets.get(sheet_name)

    if ws is None:
        return

    try:
        from openpyxl.utils import get_column_letter
    except Exception:
        return

    ws.freeze_panes = "A2"

    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = ws.dimensions

    header_to_col = {
        cell.value: cell.column
        for cell in ws[1]
    }

    # 날짜 헤더/표시 형식
    date_col = header_to_col.get("published_date") or header_to_col.get("날짜")

    if date_col:
        ws.cell(row=1, column=date_col).value = "날짜"

        for row_idx in range(2, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=date_col)

            if cell.value not in (None, ""):
                cell.number_format = "yyyy/mm/dd"

    # article_hyperlink에 실제 링크 걸기
    article_link_col = header_to_col.get("article_hyperlink")
    title_col = header_to_col.get("title")
    url_col = header_to_col.get("url")

    if article_link_col and title_col and url_col:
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

    # 열 너비 조정
    for col_idx, column_cells in enumerate(ws.columns, start=1):
        max_length = 0

        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(value))

        width = min(max(max_length + 2, 10), 80)
        ws.column_dimensions[get_column_letter(col_idx)].width = width

def append_exclusion_sheets(
    output_path: Path,
    excluded_df: pd.DataFrame,
    exclude_words: list[str],
    raw_count: int,
    kept_count: int,
):
    """
    save_to_excel()이 만든 엑셀 파일에 제외어 관련 시트를 추가한다.
    """
    if not exclude_words:
        return

    output_path = Path(output_path)

    excluded_count = len(excluded_df)

    summary_rows = [
        {"항목": "입력 제외어", "값": ", ".join(exclude_words)},
        {"항목": "제외 적용 전 기사 수", "값": raw_count},
        {"항목": "제외된 기사 수", "값": excluded_count},
        {"항목": "최종 articles 저장 기사 수", "값": kept_count},
    ]

    exclude_summary = pd.DataFrame(summary_rows)

    if excluded_df.empty:
        exclude_word_summary = pd.DataFrame(
            columns=["matched_exclude_word", "excluded_article_count"]
        )
    else:
        exclude_word_summary = (
            excluded_df.groupby("matched_exclude_word", dropna=False)
            .size()
            .reset_index(name="excluded_article_count")
            .sort_values("excluded_article_count", ascending=False)
        )

    excluded_to_save = prepare_output_dataframe(excluded_df)
    with pd.ExcelWriter(
        output_path,
        engine="openpyxl",
        mode="a",
        if_sheet_exists="replace",
    ) as writer:
        excluded_to_save.to_excel(
            writer,
            index=False,
            sheet_name="excluded_by_title",
        )

        exclude_summary.to_excel(
            writer,
            index=False,
            sheet_name="exclude_summary",
        )

        exclude_word_summary.to_excel(
            writer,
            index=False,
            sheet_name="exclude_word_summary",
        )

        format_appended_worksheet(writer, "excluded_by_title")
        format_appended_worksheet(writer, "exclude_summary")
        format_appended_worksheet(writer, "exclude_word_summary")


def print_summary(df: pd.DataFrame):
    print("\n" + "=" * 70)
    print("수집 요약")
    print("=" * 70)

    if df.empty:
        print("최종 저장 대상 기사가 없습니다.")
        return

    print(f"최종 저장 기사 수: {len(df)}건")

    if "keyword" in df.columns:
        print("\n[키워드별 기사 수]")
        print(
            df.groupby("keyword")
            .size()
            .reset_index(name="article_count")
            .sort_values("article_count", ascending=False)
            .to_string(index=False)
        )

    if "published_date" in df.columns:
        print("\n[날짜별 기사 수]")
        print(
            df.groupby("published_date")
            .size()
            .reset_index(name="article_count")
            .sort_values("published_date")
            .to_string(index=False)
        )

    preview_cols = [
        col
        for col in [
            "keyword",
            "press",
            "published_date",
            "published_text",
            "paper_info",
            "title",
            "url",
        ]
        if col in df.columns
    ]

    if preview_cols:
        print("\n[최종 저장 기사 미리보기]")
        print(df[preview_cols].head(10).to_string(index=False))


def print_exclusion_summary(
    raw_df: pd.DataFrame,
    kept_df: pd.DataFrame,
    excluded_df: pd.DataFrame,
    exclude_words: list[str],
):
    if not exclude_words:
        print("\n[제목 제외어] 없음")
        return

    print("\n" + "=" * 70)
    print("제목 제외어 적용 결과")
    print("=" * 70)
    print(f"입력 제외어: {', '.join(exclude_words)}")
    print(f"제외 적용 전 기사 수: {len(raw_df)}건")
    print(f"제외된 기사 수: {len(excluded_df)}건")
    print(f"최종 저장 기사 수: {len(kept_df)}건")

    if not excluded_df.empty and "matched_exclude_word" in excluded_df.columns:
        print("\n[제외어별 제외 건수]")
        print(
            excluded_df.groupby("matched_exclude_word")
            .size()
            .reset_index(name="excluded_article_count")
            .sort_values("excluded_article_count", ascending=False)
            .to_string(index=False)
        )

        preview_cols = [
            col
            for col in [
                "matched_exclude_word",
                "keyword",
                "press",
                "published_date",
                "title",
                "url",
            ]
            if col in excluded_df.columns
        ]

        if preview_cols:
            print("\n[제외된 기사 미리보기]")
            print(excluded_df[preview_cols].head(10).to_string(index=False))


def main():
    print_header()

    try:
        keywords = ask_keywords()
        mode, start_date, end_date, period_label = ask_period()
        sort = ask_sort()
        title_exclude_words = ask_title_exclude_words()

        max_pages_per_period = ask_int(
            prompt="\n날짜별 최대 페이지 수를 입력하세요. 보통 200이면 충분합니다",
            default=DEFAULT_MAX_PAGES_PER_PERIOD,
            min_value=1,
        )

        output_path = ask_output_path(
            keywords=keywords,
            period_label=period_label,
            sort=sort,
        )

        print("\n" + "=" * 70)
        print("입력값 확인")
        print("=" * 70)
        print(f"키워드: {', '.join(keywords)}")
        print(f"검색 모드: {mode}")
        print(f"시작일: {start_date if start_date else '-'}")
        print(f"종료일: {end_date if end_date else '-'}")
        print(f"정렬: {SORT_OPTIONS.get(sort, sort)}")
        print(
            "제목 제외어: "
            + (", ".join(title_exclude_words) if title_exclude_words else "없음")
        )
        print(f"날짜별 최대 페이지: {max_pages_per_period}")
        print(f"저장 경로: {output_path}")

        raw_df = run_crawling(
            keywords=keywords,
            mode=mode,
            start_date=start_date,
            end_date=end_date,
            sort=sort,
            max_pages_per_period=max_pages_per_period,
        )

        kept_df, excluded_df = split_excluded_articles(
            df=raw_df,
            exclude_words=title_exclude_words,
        )

        save_to_excel(kept_df, output_path)

        append_exclusion_sheets(
            output_path=output_path,
            excluded_df=excluded_df,
            exclude_words=title_exclude_words,
            raw_count=len(raw_df),
            kept_count=len(kept_df),
        )

        print_exclusion_summary(
            raw_df=raw_df,
            kept_df=kept_df,
            excluded_df=excluded_df,
            exclude_words=title_exclude_words,
        )

        print_summary(kept_df)

        print("\n완료되었습니다.")

    except KeyboardInterrupt:
        print("\n사용자가 프로그램을 중단했습니다.")

    except Exception as exc:
        print("\n오류가 발생했습니다.")
        print(exc)


if __name__ == "__main__":
    main()