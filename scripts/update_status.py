#!/usr/bin/env python3
"""
西多摩地域 感染症流行状況サイネージ用
data/status.json 生成スクリプト

取得対象
・西多摩保健所管内 インフルエンザ定点当たり報告数
・西多摩保健所管内 新型コロナ定点当たり報告数
・東京都全体 インフルエンザ定点当たり報告数
・東京都全体 新型コロナ定点当たり報告数

取得失敗時は前回の有効値を維持する。
取得できなかった値を0.00として出力しない。

西多摩PDFの抽出処理を修正。
感染症名、週番号、報告人数、定点当たり報告数を
対応させて抽出する。
"""

import gzip
import io
import json
import re
import time
import urllib.request
from datetime import date, datetime, timedelta, timezone
from html import unescape
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import urljoin, urlparse

from openpyxl import load_workbook
from pypdf import PdfReader


# ============================================================
# 基本設定
# ============================================================

JST = timezone(timedelta(hours=9))

ROOT_DIR = Path(__file__).resolve().parents[1]
STATUS_FILE = ROOT_DIR / "data" / "status.json"

NISHITAMA_WEEKLY_PAGE_URL = (
    "https://www.hokeniryo.metro.tokyo.lg.jp/"
    "shisetsu/jigyosyo/hokenjyo/nisitama/"
    "kansen/byouki/nishitama"
)

TOKYO_FLU_TOP_URL = (
    "https://idsc.tmiph.metro.tokyo.lg.jp/"
    "diseases/flu/flu/"
)

TOKYO_WEEKLY_PAGE_URL = (
    "https://idsc.tmiph.metro.tokyo.lg.jp/"
    "weekly/"
)

TOKYO_WEEKLY_PDF_BASE_URL = (
    "https://idsc.tmiph.metro.tokyo.lg.jp/"
    "assets/weekly"
)

USER_AGENT = (
    "Mozilla/5.0 "
    "Nishitama-Infection-Signage/4.1"
)


# ============================================================
# HTMLリンク解析
# ============================================================

class LinkParser(HTMLParser):

    def __init__(self):
        super().__init__()
        self.links = []
        self.current_href = None
        self.current_text = []

    def handle_starttag(self, tag, attrs):

        if tag.lower() != "a":
            return

        attributes = dict(attrs)

        self.current_href = attributes.get("href")
        self.current_text = []

    def handle_data(self, data):

        if self.current_href is not None:
            self.current_text.append(data)

    def handle_endtag(self, tag):

        if tag.lower() == "a" and self.current_href is not None:

            self.links.append({
                "href": self.current_href,
                "text": " ".join(self.current_text),
            })

            self.current_href = None
            self.current_text = []


# ============================================================
# 通信処理
# ============================================================

def fetch_bytes(url, retries=3):

    last_error = None

    for attempt in range(1, retries + 1):

        try:

            separator = "&" if "?" in url else "?"

            cache_buster = int(
                datetime.now(timezone.utc).timestamp()
            )

            request = urllib.request.Request(
                f"{url}{separator}_={cache_buster}",
                headers={
                    "User-Agent": USER_AGENT,
                    "Accept": (
                        "application/pdf,"
                        "application/vnd.openxmlformats-officedocument."
                        "spreadsheetml.sheet,"
                        "application/vnd.ms-excel,"
                        "text/html,*/*"
                    ),
                    "Cache-Control": "no-cache",
                    "Pragma": "no-cache",
                },
            )

            with urllib.request.urlopen(
                request,
                timeout=45,
            ) as response:

                raw = response.read()

                if raw[:2] == b"\x1f\x8b":
                    return gzip.decompress(raw)

                return raw

        except Exception as error:

            last_error = error

            print(
                f"通信失敗 {attempt}/{retries}: "
                f"{url}: {error}"
            )

            if attempt < retries:
                time.sleep(5 * attempt)

    raise last_error


def decode_html(raw):

    for encoding in (
        "utf-8",
        "cp932",
        "shift_jis",
    ):

        try:
            return raw.decode(encoding)

        except UnicodeDecodeError:
            continue

    return raw.decode(
        "utf-8",
        errors="replace",
    )


def fetch_text(url):

    return decode_html(
        fetch_bytes(url)
    )


# ============================================================
# 共通処理
# ============================================================

def normalize_text(value):

    if value is None:
        return ""

    text = str(value)

    replacements = {
        "\u3000": " ",
        "（": "(",
        "）": ")",
        "－": "-",
        "―": "-",
        "〜": "～",
        "／": "/",
    }

    for before, after in replacements.items():
        text = text.replace(before, after)

    return re.sub(
        r"[ \t\r\f\v]+",
        " ",
        text,
    ).strip()


def compact_text(value):

    return re.sub(
        r"\s+",
        "",
        normalize_text(value),
    )


def extract_links(html, base_url):

    parser = LinkParser()
    parser.feed(html)

    results = []

    for item in parser.links:

        href = item.get("href")

        if not href:
            continue

        results.append({
            "url": urljoin(
                base_url,
                unescape(href),
            ),
            "label": normalize_text(
                unescape(item.get("text", ""))
            ),
        })

    return results


def number(value):

    if value is None or isinstance(value, bool):
        return None

    if isinstance(value, (int, float)):
        return float(value)

    text = compact_text(value)

    text = (
        text
        .replace(",", "")
        .replace("人/定点", "")
        .replace("人", "")
    )

    if not re.fullmatch(
        r"-?\d+(?:\.\d+)?",
        text,
    ):
        return None

    return float(text)


def iso_week_period(year, week):

    monday = date.fromisocalendar(
        year, week, 1
    )

    sunday = date.fromisocalendar(
        year, week, 7
    )

    return (
        f"{monday.month}月{monday.day}日～"
        f"{sunday.month}月{sunday.day}日"
    )


def previous_iso_week(year, week):

    monday = date.fromisocalendar(
        year, week, 1
    )

    previous = (
        monday - timedelta(days=7)
    ).isocalendar()

    return previous.year, previous.week


def determine_level(value):

    if value is None:
        return "確認中"

    if value >= 30:
        return "警報レベル"

    if value >= 10:
        return "注意報レベル"

    if value >= 1:
        return "流行中"

    return "非流行"


def make_record(
    value,
    previous_value,
    year,
    week,
    period,
    source_name,
    source_url,
):

    difference = None

    if value is not None and previous_value is not None:

        difference = round(
            value - previous_value,
            2,
        )

    return {
        "level": determine_level(value),
        "year": year,
        "week": f"第{week}週",
        "weekNumber": week,
        "period": period,
        "perSentinel": value,
        "previousPerSentinel": previous_value,
        "difference": difference,
        "trend": source_name,
        "provisional": True,
        "dataStatus": "取得成功",
        "sourceUrl": source_url,
    }


def extract_pdf_text(pdf_bytes):

    if not pdf_bytes.startswith(b"%PDF"):
        raise ValueError(
            "取得したデータがPDFではありません"
        )

    reader = PdfReader(
        io.BytesIO(pdf_bytes)
    )

    pages = []

    for page_number, page in enumerate(
        reader.pages,
        start=1,
    ):

        try:
            text = page.extract_text() or ""

        except Exception as error:

            print(
                f"PDF {page_number}ページ目の"
                f"テキスト抽出エラー: {error}"
            )

            text = ""

        if text.strip():
            pages.append(text)

    if not pages:
        raise ValueError(
            "PDFからテキストを抽出できません"
        )

    return "\n".join(pages)


# ============================================================
# 前回データ
# ============================================================

def empty_status():

    return {
        "nishitama": {
            "influenza": {},
            "covid19": {},
        },
        "tokyo": {
            "influenza": {},
            "covid19": {},
        },
    }


def load_previous_status():

    if not STATUS_FILE.exists():
        return empty_status()

    try:

        value = json.loads(
            STATUS_FILE.read_text(
                encoding="utf-8"
            )
        )

        if isinstance(value, dict):
            return value

    except Exception as error:

        print(
            "前回status.json読込エラー:",
            repr(error),
        )

    return empty_status()


def get_previous_record(
    previous,
    group_name,
    infection_name,
):

    group = previous.get(
        group_name,
        {},
    )

    if not isinstance(group, dict):
        return {}

    record = group.get(
        infection_name,
        {},
    )

    if isinstance(record, dict):
        return record

    return {}


def fallback_record(
    previous,
    group_name,
    infection_name,
    source_url,
):

    old = get_previous_record(
        previous,
        group_name,
        infection_name,
    )

    if old.get("perSentinel") is not None:

        return {
            **old,
            "dataStatus": "取得失敗・前回値を維持",
        }

    return {
        "level": "確認中",
        "year": None,
        "week": "最新発表",
        "weekNumber": None,
        "period": "確認中",
        "perSentinel": None,
        "previousPerSentinel": None,
        "difference": None,
        "trend": "公式情報を確認中",
        "provisional": True,
        "dataStatus": "取得失敗",
        "sourceUrl": source_url,
    }


# ============================================================
# 西多摩保健所
# ============================================================

def calculate_link_score(label, url):

    text = compact_text(
        f"{label} {url}"
    ).lower()

    score = 0

    if "感染症週報" in text:
        score += 100

    if "西多摩" in text:
        score += 50

    if "感染症" in text:
        score += 20

    if "週報" in text:
        score += 20

    if ".pdf" in text:
        score += 10

    if "/documents/" in text:
        score += 5

    return score


def find_latest_nishitama_report_url(page_html):

    candidates = []

    for position, link in enumerate(
        extract_links(
            page_html,
            NISHITAMA_WEEKLY_PAGE_URL,
        )
    ):

        url = link["url"]
        label = link["label"]

        score = calculate_link_score(
            label,
            url,
        )

        if score < 40:
            continue

        combined = normalize_text(
            f"{label} {url}"
        )

        week_match = re.search(
            r"第?\s*(\d{1,2})\s*週",
            combined,
        )

        year_match = re.search(
            r"(20\d{2})",
            combined,
        )

        week = (
            int(week_match.group(1))
            if week_match
            else -1
        )

        year = (
            int(year_match.group(1))
            if year_match
            else -1
        )

        candidates.append({
            "score": score,
            "year": year,
            "week": week,
            "position": position,
            "url": url,
            "label": label,
        })

    if not candidates:
        raise ValueError(
            "西多摩保健所ページから"
            "感染症週報リンクを検出できません"
        )

    candidates.sort(
        key=lambda item: (
            item["year"],
            item["week"],
            item["score"],
            -item["position"],
        ),
        reverse=True,
    )

    selected = candidates[0]

    print(
        "採用した西多摩週報リンク:",
        json.dumps(
            selected,
            ensure_ascii=False,
        ),
    )

    return selected["url"]


def resolve_pdf_bytes(report_url):

    first_bytes = fetch_bytes(
        report_url
    )

    if first_bytes.startswith(b"%PDF"):
        return first_bytes, report_url

    first_html = decode_html(
        first_bytes
    )

    pdf_candidates = []

    for link in extract_links(
        first_html,
        report_url,
    ):

        url = link["url"]
        label = link["label"]

        search_text = compact_text(
            f"{label} {url}"
        ).lower()

        if (
            ".pdf" in search_text
            or "ダウンロード" in search_text
            or "感染症週報" in search_text
        ):
            pdf_candidates.append(url)

    for pdf_url in pdf_candidates:

        try:

            pdf_bytes = fetch_bytes(
                pdf_url
            )

            if pdf_bytes.startswith(b"%PDF"):
                return pdf_bytes, pdf_url

        except Exception as error:

            print(
                "PDF候補取得失敗:",
                pdf_url,
                repr(error),
            )

    raise ValueError(
        "西多摩週報リンクからPDF本体を取得できません"
    )


def extract_week_information(pdf_text):

    normalized = normalize_text(
        pdf_text
    )

    compact = compact_text(
        pdf_text
    )

    week_patterns = [
        r"(20\d{2})年第?(\d{1,2})週",
        r"(20\d{2})年.*?第?(\d{1,2})週",
    ]

    year = None
    week = None

    for pattern in week_patterns:

        match = re.search(
            pattern,
            compact,
        )

        if match:

            year = int(match.group(1))
            week = int(match.group(2))

            break

    if year is None or week is None:
        raise ValueError(
            "西多摩週報から年・週番号を取得できません"
        )

    period = iso_week_period(
        year,
        week,
    )

    complete_match = re.search(
        r"(\d{1,2})\s*月\s*(\d{1,2})\s*日"
        r"\s*[～\-]\s*"
        r"(\d{1,2})\s*月\s*(\d{1,2})\s*日",
        normalized,
    )

    if complete_match:

        period = (
            f"{int(complete_match.group(1))}月"
            f"{int(complete_match.group(2))}日～"
            f"{int(complete_match.group(3))}月"
            f"{int(complete_match.group(4))}日"
        )

    return year, week, period


# ============================================================
# 西多摩 定点当たり報告数抽出（修正版）
# ============================================================

NISHITAMA_DISEASE_NAMES = [
    "インフルエンザ",
    "新型コロナウイルス感染症",
    "RSウイルス感染症",
    "咽頭結膜熱",
    "A群溶血性レンサ球菌咽頭炎",
    "感染性胃腸炎",
    "水痘",
    "手足口病",
    "伝染性紅斑",
    "突発性発しん",
    "ヘルパンギーナ",
    "流行性耳下腺炎",
    "流行性角結膜炎",
    "マイコプラズマ肺炎",
    "急性呼吸器感染症",
]


def extract_nishitama_week_headers(
    pdf_text,
    latest_week,
):
    """
    PDF内の週番号を取得する。

    最新週と前週が連続している表を探す。
    """

    lines = [
        normalize_text(line)
        for line in pdf_text.splitlines()
        if normalize_text(line)
    ]

    candidates = []

    for index, line in enumerate(lines):

        nearby = " ".join(
            lines[index:index + 4]
        )

        weeks = [
            int(value)
            for value in re.findall(
                r"(?<!\d)(\d{1,2})\s*週",
                nearby,
            )
        ]

        if len(weeks) < 2:
            continue

        for end in range(1, len(weeks)):

            if (
                weeks[end] == latest_week
                and weeks[end - 1] == latest_week - 1
            ):

                start = end - 1

                while (
                    start > 0
                    and weeks[start - 1] == weeks[start] - 1
                ):
                    start -= 1

                sequence = weeks[start:end + 1]

                if len(sequence) >= 2:
                    candidates.append(sequence)

    if not candidates:
        raise ValueError(
            "西多摩週報の表から"
            "最新週と前週の列見出しを確認できません"
        )

    selected = max(
        candidates,
        key=len,
    )

    print(
        "西多摩週報・表の週番号:",
        selected,
    )

    return selected


def extract_nishitama_table_section(
    pdf_text,
    week_headers,
):
    """
    週別表の範囲を特定する。

    PDF全体から感染症名を検索するのではなく、
    週番号が並んだ表を起点にする。
    """

    lines = [
        normalize_text(line)
        for line in pdf_text.splitlines()
        if normalize_text(line)
    ]

    latest_week = week_headers[-1]
    previous_week = week_headers[-2]

    candidates = []

    for index, line in enumerate(lines):

        nearby = " ".join(
            lines[index:index + 4]
        )

        found_weeks = [
            int(value)
            for value in re.findall(
                r"(?<!\d)(\d{1,2})\s*週",
                nearby,
            )
        ]

        if (
            latest_week not in found_weeks
            or previous_week not in found_weeks
        ):
            continue

        # 表見出しより後ろに感染症名が存在するか確認
        following = "\n".join(
            lines[index + 1:index + 100]
        )

        if (
            "インフルエンザ" not in following
            or "新型コロナウイルス感染症" not in following
        ):
            continue

        candidates.append({
            "index": index,
            "text": following,
        })

    if not candidates:
        raise ValueError(
            "西多摩週報の週別表を特定できません"
        )

    # 表見出しと感染症名の両方を含む範囲を採用
    selected = candidates[-1]

    print(
        "西多摩週別表の開始行:",
        selected["index"],
    )

    return selected["text"]


def extract_nishitama_rate_row(
    table_text,
    disease_patterns,
    week_headers,
):
    """
    指定した感染症の行から週別値を取得する。

    PDF表記例：

    新型コロナウイルス感染症
    24 (1.71) 13 (0.93) ... 14 (1.00)

    括弧外：報告人数
    括弧内：定点当たり報告数

    感染症名から次の感染症名までを
    1行分のデータとして扱う。
    """

    compact = compact_text(
        table_text
    )

    disease_match = None

    for pattern in disease_patterns:

        match = re.search(
            pattern,
            compact,
            flags=re.IGNORECASE,
        )

        if match:
            disease_match = match
            break

    if disease_match is None:
        raise ValueError(
            "週別表に対象感染症名がありません"
        )

    start_position = disease_match.end()

    # 次の感染症名の開始位置を探す
    end_position = len(compact)

    for disease_name in NISHITAMA_DISEASE_NAMES:

        match = re.search(
            re.escape(disease_name),
            compact[start_position:],
        )

        if match:

            candidate_end = (
                start_position + match.start()
            )

            if candidate_end < end_position:
                end_position = candidate_end

    row_text = compact[
        start_position:end_position
    ]

    print(
        "西多摩・対象感染症行:",
        row_text[:300],
    )

    # 報告人数（定点当たり報告数）の組を抽出
    pair_pattern = (
        r"(?<![\d.])"
        r"(\d+)"
        r"\s*\("
        r"(\d+(?:\.\d+)?)"
        r"\)"
    )

    pairs = re.findall(
        pair_pattern,
        row_text,
    )

    required_count = len(
        week_headers
    )

    # 週数と数値の組数が一致することを必須とする
    if len(pairs) != required_count:

        raise ValueError(
            "西多摩週報の感染症行と週番号の"
            "対応が一致しません。"
            f"必要週数={required_count}, "
            f"検出数={len(pairs)}, "
            f"対象行={row_text[:200]}"
        )

    values = {}

    for week, pair in zip(
        week_headers,
        pairs,
    ):

        reported_cases = int(
            pair[0]
        )

        per_sentinel = float(
            pair[1]
        )

        if (
            reported_cases < 0
            or per_sentinel < 0
            or per_sentinel > 500
        ):
            raise ValueError(
                "西多摩週報の数値が想定範囲外です"
            )

        # 報告人数0なのに定点値が正の場合は不整合
        if (
            reported_cases == 0
            and per_sentinel > 0
        ):
            raise ValueError(
                "報告人数と定点当たり報告数が不整合です"
            )

        values[week] = {
            "reportedCases": reported_cases,
            "perSentinel": round(
                per_sentinel,
                2,
            ),
        }

    print(
        "西多摩・週別抽出結果:",
        json.dumps(
            values,
            ensure_ascii=False,
        ),
    )

    return values


def extract_nishitama_value_pair(
    table_text,
    disease_patterns,
    latest_week,
    week_headers,
):
    """
    最新週と前週の定点当たり報告数を返す。
    """

    values = extract_nishitama_rate_row(
        table_text,
        disease_patterns,
        week_headers,
    )

    previous_week = latest_week - 1

    if latest_week not in values:
        raise ValueError(
            f"第{latest_week}週の定点値がありません"
        )

    if previous_week not in values:
        raise ValueError(
            f"第{previous_week}週の定点値がありません"
        )

    current = values[
        latest_week
    ]["perSentinel"]

    previous = values[
        previous_week
    ]["perSentinel"]

    return current, previous


def get_nishitama_data():

    page_html = fetch_text(
        NISHITAMA_WEEKLY_PAGE_URL
    )

    report_url = find_latest_nishitama_report_url(
        page_html
    )

    pdf_bytes, actual_pdf_url = resolve_pdf_bytes(
        report_url
    )

    pdf_text = extract_pdf_text(
        pdf_bytes
    )

    year, week, period = extract_week_information(
        pdf_text
    )

    week_headers = extract_nishitama_week_headers(
        pdf_text,
        week,
    )

    table_text = extract_nishitama_table_section(
        pdf_text,
        week_headers,
    )

    influenza_value, influenza_previous = (
        extract_nishitama_value_pair(
            table_text,
            [
                r"インフルエンザ",
            ],
            week,
            week_headers,
        )
    )

    covid_value, covid_previous = (
        extract_nishitama_value_pair(
            table_text,
            [
                r"新型コロナウイルス感染症",
                r"新型コロナ感染症",
                r"新型コロナ",
                r"COVID-?19",
            ],
            week,
            week_headers,
        )
    )

    print(
        "西多摩インフルエンザ:",
        influenza_value,
        "前週:",
        influenza_previous,
    )

    print(
        "西多摩新型コロナ:",
        covid_value,
        "前週:",
        covid_previous,
    )

    influenza = make_record(
        value=influenza_value,
        previous_value=influenza_previous,
        year=year,
        week=week,
        period=period,
        source_name="西多摩保健所感染症週報",
        source_url=actual_pdf_url,
    )

    covid19 = make_record(
        value=covid_value,
        previous_value=covid_previous,
        year=year,
        week=week,
        period=period,
        source_name="西多摩保健所感染症週報",
        source_url=actual_pdf_url,
    )

    return {
        "influenza": influenza,
        "covid19": covid19,
        "debug": {
            "reportPageUrl": report_url,
            "sourceUrl": actual_pdf_url,
            "year": year,
            "week": week,
            "period": period,
            "weekHeaders": week_headers,
            "influenzaValue": influenza_value,
            "influenzaPrevious": influenza_previous,
            "covid19Value": covid_value,
            "covid19Previous": covid_previous,
        },
    }


# ============================================================
# 東京都インフルエンザ
# ============================================================

def find_tokyo_flu_excel_url(top_html):

    candidates = []

    for link in extract_links(
        top_html,
        TOKYO_FLU_TOP_URL,
    ):

        url = link["url"]
        label = link["label"]
        lower_url = url.lower()

        is_excel = (
            ".xlsx" in lower_url
            or ".xls" in lower_url
        )

        is_report_file = (
            "hasseidoko" in lower_url
            or "患者報告数" in label
        )

        if is_excel and is_report_file:
            candidates.append(url)

    if not candidates:
        raise ValueError(
            "東京都公式ページから"
            "インフルエンザ患者報告数Excelを"
            "取得できません"
        )

    return candidates[0]


def parse_week_header(value):

    text = compact_text(
        value
    ).lower()

    match = re.fullmatch(
        r"(?:第)?(\d{1,2})(?:w|週)",
        text,
    )

    if not match:
        return None

    week = int(
        match.group(1)
    )

    if 1 <= week <= 53:
        return week

    return None


def find_tokyo_flu_records(workbook):

    now = datetime.now(JST)
    candidates = []

    for sheet in workbook.worksheets:

        print(
            "東京都Excel解析シート:",
            sheet.title,
        )

        header_row = None
        week_columns = {}

        for row in range(
            1,
            min(sheet.max_row, 40) + 1,
        ):

            found = {}

            for column in range(
                1,
                sheet.max_column + 1,
            ):

                week = parse_week_header(
                    sheet.cell(
                        row=row,
                        column=column,
                    ).value
                )

                if week is not None:
                    found[column] = week

            if len(found) > len(week_columns):

                header_row = row
                week_columns = found

        if not header_row or not week_columns:
            continue

        total_row = None
        sentinel_row = None

        for row in range(
            header_row + 1,
            sheet.max_row + 1,
        ):

            labels = [
                compact_text(
                    sheet.cell(
                        row=row,
                        column=column,
                    ).value
                ).lower()
                for column in range(
                    1,
                    min(sheet.max_column, 10) + 1,
                )
            ]

            if any(
                label in {
                    "total",
                    "合計",
                    "東京都計",
                }
                for label in labels
            ):
                total_row = row

            if any(
                (
                    "定点数" in label
                    or "テイテンスウ" in label
                )
                for label in labels
            ):
                sentinel_row = row

        if total_row is None or sentinel_row is None:
            continue

        sheet_text = " ".join(
            normalize_text(
                sheet.cell(
                    row=row,
                    column=column,
                ).value
            )
            for row in range(
                1,
                min(sheet.max_row, 12) + 1,
            )
            for column in range(
                1,
                min(sheet.max_column, 15) + 1,
            )
        )

        season_match = re.search(
            r"(20\d{2})\s*[-－]",
            sheet_text,
        )

        if season_match:

            season_start_year = int(
                season_match.group(1)
            )

        else:

            season_start_year = (
                now.year
                if now.month >= 8
                else now.year - 1
            )

        for column, week in week_columns.items():

            total = number(
                sheet.cell(
                    row=total_row,
                    column=column,
                ).value
            )

            sentinel_count = number(
                sheet.cell(
                    row=sentinel_row,
                    column=column,
                ).value
            )

            if (
                total is None
                or sentinel_count is None
                or sentinel_count <= 0
            ):
                continue

            year = (
                season_start_year
                if week >= 36
                else season_start_year + 1
            )

            try:

                week_end = date.fromisocalendar(
                    year,
                    week,
                    7,
                )

            except ValueError:
                continue

            if week_end > now.date():
                continue

            candidates.append({
                "year": year,
                "week": week,
                "value": round(
                    total / sentinel_count,
                    2,
                ),
                "reportedCases": int(total),
                "sentinelCount": int(sentinel_count),
                "sheet": sheet.title,
            })

    if not candidates:
        raise ValueError(
            "東京都インフルエンザExcelから"
            "最新週を抽出できません"
        )

    unique_records = {}

    for item in candidates:

        key = (
            item["year"],
            item["week"],
        )

        unique_records[key] = item

    records = sorted(
        unique_records.values(),
        key=lambda item: (
            item["year"],
            item["week"],
        ),
    )

    latest = records[-1]

    previous = (
        records[-2]
        if len(records) >= 2
        else None
    )

    print(
        "東京都インフルエンザ最新週:",
        latest,
    )

    print(
        "東京都インフルエンザ前週:",
        previous,
    )

    return latest, previous


def get_tokyo_influenza_data():

    top_html = fetch_text(
        TOKYO_FLU_TOP_URL
    )

    excel_url = find_tokyo_flu_excel_url(
        top_html
    )

    print(
        "東京都インフルエンザExcel:",
        excel_url,
    )

    excel_bytes = fetch_bytes(
        excel_url
    )

    if not excel_bytes.startswith(b"PK"):
        raise ValueError(
            "取得した東京都ファイルが"
            "有効なxlsx形式ではありません"
        )

    workbook = load_workbook(
        io.BytesIO(excel_bytes),
        data_only=True,
        read_only=True,
    )

    try:

        latest, previous = find_tokyo_flu_records(
            workbook
        )

    finally:
        workbook.close()

    previous_value = (
        previous["value"]
        if previous
        else None
    )

    record = make_record(
        value=latest["value"],
        previous_value=previous_value,
        year=latest["year"],
        week=latest["week"],
        period=iso_week_period(
            latest["year"],
            latest["week"],
        ),
        source_name="東京都感染症情報センター",
        source_url=excel_url,
    )

    record["reportedCases"] = latest["reportedCases"]
    record["sentinelCount"] = latest["sentinelCount"]

    record["previousReportedCases"] = (
        previous["reportedCases"]
        if previous
        else None
    )

    record["_latestRaw"] = latest
    record["_previousRaw"] = previous

    return record


# ============================================================
# 東京都新型コロナ
# ============================================================

def find_latest_tokyo_weekly_pdf(page_html):

    now = datetime.now(JST)
    candidates = []

    for link in extract_links(
        page_html,
        TOKYO_WEEKLY_PAGE_URL,
    ):

        url = link["url"]
        label = link["label"]

        parsed = urlparse(url)

        match = re.search(
            r"/assets/weekly/(20\d{2})/(\d{1,2})\.pdf$",
            parsed.path,
            flags=re.IGNORECASE,
        )

        if not match:
            continue

        year = int(match.group(1))
        week = int(match.group(2))

        try:

            week_end = date.fromisocalendar(
                year,
                week,
                7,
            )

        except ValueError:
            continue

        if week_end > now.date():
            continue

        candidates.append({
            "year": year,
            "week": week,
            "url": url,
            "label": label,
        })

    if not candidates:
        raise ValueError(
            "東京都感染症週報ページから"
            "最新週報PDFを検出できません"
        )

    candidates.sort(
        key=lambda item: (
            item["year"],
            item["week"],
        )
    )

    selected = candidates[-1]

    print(
        "採用した東京都感染症週報:",
        json.dumps(
            selected,
            ensure_ascii=False,
        ),
    )

    return selected


def make_tokyo_weekly_pdf_url(year, week):

    return (
        f"{TOKYO_WEEKLY_PDF_BASE_URL}/"
        f"{year}/{week}.pdf"
    )


def extract_table_row_values(
    pdf_text,
    row_label,
    require_decimals,
):

    lines = [
        normalize_text(line)
        for line in pdf_text.splitlines()
        if normalize_text(line)
    ]

    candidates = []

    for index, line in enumerate(lines):

        if row_label not in line:
            continue

        if (
            row_label == "東京都"
            and "東京都合計" in line
        ):
            continue

        nearby = " ".join(
            lines[
                index:min(
                    index + 3,
                    len(lines),
                )
            ]
        )

        cleaned = (
            nearby
            .replace("|", " ")
            .replace("\u3000", " ")
        )

        if require_decimals:

            values = [
                float(value)
                for value in re.findall(
                    r"(?<![\d.])"
                    r"(\d+\.\d+)"
                    r"(?![\d.])",
                    cleaned,
                )
            ]

        else:

            values = [
                int(
                    value.replace(",", "")
                )
                for value in re.findall(
                    r"(?<![\d.])"
                    r"(\d{1,3}(?:,\d{3})+|\d+)"
                    r"(?![\d.])",
                    cleaned,
                )
            ]

        if len(values) < 2:
            continue

        candidates.append({
            "index": index,
            "line": nearby,
            "values": values,
        })

    if not candidates:
        raise ValueError(
            "東京都感染症週報から"
            f"{row_label}行を取得できません"
        )

    return candidates


def select_tokyo_respiratory_row(
    candidates,
    influenza_reference=None,
):

    if influenza_reference is not None:

        matched = [
            candidate
            for candidate in candidates
            if (
                candidate["values"]
                and abs(
                    candidate["values"][0]
                    - influenza_reference
                ) < 0.02
            )
        ]

        if matched:
            return matched[-1]

    return candidates[-1]


def extract_tokyo_covid_rate(
    pdf_text,
    influenza_reference=None,
):

    candidates = extract_table_row_values(
        pdf_text=pdf_text,
        row_label="東京都",
        require_decimals=True,
    )

    candidates = [
        candidate
        for candidate in candidates
        if len(candidate["values"]) >= 3
    ]

    if not candidates:
        raise ValueError(
            "東京都感染症週報から"
            "東京都行の定点当たり報告数を"
            "取得できません"
        )

    selected = select_tokyo_respiratory_row(
        candidates,
        influenza_reference=influenza_reference,
    )

    values = selected["values"]

    influenza_value = round(
        values[0],
        2,
    )

    covid_value = round(
        values[1],
        2,
    )

    ari_value = round(
        values[2],
        2,
    )

    if not (
        0 <= influenza_value <= 500
        and 0 <= covid_value <= 100
        and 0 <= ari_value <= 1000
    ):
        raise ValueError(
            "東京都の定点値が想定範囲外です: "
            f"{values[:3]}"
        )

    if (
        influenza_reference is not None
        and abs(
            influenza_value
            - influenza_reference
        ) >= 0.02
    ):
        raise ValueError(
            "東京都感染症週報の"
            "インフルエンザ値がExcelと一致しません: "
            f"PDF={influenza_value}, "
            f"Excel={influenza_reference}"
        )

    print(
        "東京都定点値・採用行:",
        selected["line"],
    )

    print(
        "東京都インフルエンザ:",
        influenza_value,
    )

    print(
        "東京都新型コロナ:",
        covid_value,
    )

    print(
        "東京都ARI:",
        ari_value,
    )

    return covid_value


def extract_tokyo_covid_reported_cases(
    pdf_text,
    influenza_reference=None,
):

    try:

        candidates = extract_table_row_values(
            pdf_text=pdf_text,
            row_label="東京都合計",
            require_decimals=False,
        )

    except ValueError as error:

        print(
            "東京都新型コロナ報告数取得エラー:",
            repr(error),
        )

        return None

    candidates = [
        candidate
        for candidate in candidates
        if len(candidate["values"]) >= 3
    ]

    if not candidates:
        return None

    selected = select_tokyo_respiratory_row(
        candidates,
        influenza_reference=influenza_reference,
    )

    values = selected["values"]

    influenza_count = values[0]
    covid_count = values[1]
    ari_count = values[2]

    if not (
        0 <= influenza_count <= 1000000
        and 0 <= covid_count <= 1000000
        and 0 <= ari_count <= 1000000
    ):

        print(
            "東京都報告数が想定範囲外:",
            values[:3],
        )

        return None

    if (
        influenza_reference is not None
        and influenza_count != influenza_reference
    ):

        print(
            "東京都インフル報告数の照合不一致:",
            {
                "PDF": influenza_count,
                "Excel": influenza_reference,
            },
        )

    print(
        "東京都報告数・採用行:",
        selected["line"],
    )

    print(
        "東京都インフルエンザ報告数:",
        influenza_count,
    )

    print(
        "東京都新型コロナ報告数:",
        covid_count,
    )

    print(
        "東京都ARI報告数:",
        ari_count,
    )

    return covid_count


def get_tokyo_covid19_data(
    current_flu_value,
    previous_flu_value,
    current_flu_cases=None,
):

    page_html = fetch_text(
        TOKYO_WEEKLY_PAGE_URL
    )

    latest_report = find_latest_tokyo_weekly_pdf(
        page_html
    )

    latest_pdf_bytes = fetch_bytes(
        latest_report["url"]
    )

    latest_pdf_text = extract_pdf_text(
        latest_pdf_bytes
    )

    current_value = extract_tokyo_covid_rate(
        pdf_text=latest_pdf_text,
        influenza_reference=current_flu_value,
    )

    reported_cases = extract_tokyo_covid_reported_cases(
        pdf_text=latest_pdf_text,
        influenza_reference=current_flu_cases,
    )

    previous_year, previous_week = previous_iso_week(
        latest_report["year"],
        latest_report["week"],
    )

    previous_url = make_tokyo_weekly_pdf_url(
        previous_year,
        previous_week,
    )

    print(
        "東京都新型コロナ前週PDF:",
        previous_url,
    )

    previous_pdf_bytes = fetch_bytes(
        previous_url
    )

    previous_pdf_text = extract_pdf_text(
        previous_pdf_bytes
    )

    previous_value = extract_tokyo_covid_rate(
        pdf_text=previous_pdf_text,
        influenza_reference=previous_flu_value,
    )

    record = make_record(
        value=current_value,
        previous_value=previous_value,
        year=latest_report["year"],
        week=latest_report["week"],
        period=iso_week_period(
            latest_report["year"],
            latest_report["week"],
        ),
        source_name="東京都感染症週報",
        source_url=latest_report["url"],
    )

    record["reportedCases"] = reported_cases

    record["previousSourceUrl"] = previous_url

    return record


# ============================================================
# status.json生成
# ============================================================

def main():

    previous = load_previous_status()

    errors = []
    debug = {}

    now_text = datetime.now(
        JST
    ).strftime(
        "%Y-%m-%d %H:%M"
    )

    # --------------------------------------------------------
    # 西多摩
    # --------------------------------------------------------

    try:

        nishitama_result = get_nishitama_data()

        nishitama_influenza = (
            nishitama_result["influenza"]
        )

        nishitama_covid19 = (
            nishitama_result["covid19"]
        )

        debug["nishitama"] = (
            nishitama_result["debug"]
        )

    except Exception as error:

        print(
            "西多摩感染症情報取得エラー:",
            repr(error),
        )

        errors.append(
            "西多摩感染症情報"
        )

        nishitama_influenza = fallback_record(
            previous=previous,
            group_name="nishitama",
            infection_name="influenza",
            source_url=NISHITAMA_WEEKLY_PAGE_URL,
        )

        nishitama_covid19 = fallback_record(
            previous=previous,
            group_name="nishitama",
            infection_name="covid19",
            source_url=NISHITAMA_WEEKLY_PAGE_URL,
        )

        debug["nishitama"] = {
            "errorType": type(error).__name__,
            "errorMessage": str(error),
            "fallback": "previousStatus",
        }

    # --------------------------------------------------------
    # 東京都インフルエンザ
    # --------------------------------------------------------

    tokyo_flu_current_value = None
    tokyo_flu_previous_value = None
    tokyo_flu_current_cases = None

    try:

        tokyo_influenza = get_tokyo_influenza_data()

        tokyo_flu_current_value = (
            tokyo_influenza.get("perSentinel")
        )

        tokyo_flu_previous_value = (
            tokyo_influenza.get("previousPerSentinel")
        )

        tokyo_flu_current_cases = (
            tokyo_influenza.get("reportedCases")
        )

        tokyo_influenza.pop(
            "_latestRaw",
            None,
        )

        tokyo_influenza.pop(
            "_previousRaw",
            None,
        )

    except Exception as error:

        print(
            "東京都インフルエンザ取得エラー:",
            repr(error),
        )

        errors.append(
            "東京都インフルエンザ"
        )

        tokyo_influenza = fallback_record(
            previous=previous,
            group_name="tokyo",
            infection_name="influenza",
            source_url=TOKYO_FLU_TOP_URL,
        )

        tokyo_flu_current_value = (
            tokyo_influenza.get("perSentinel")
        )

        tokyo_flu_previous_value = (
            tokyo_influenza.get("previousPerSentinel")
        )

        tokyo_flu_current_cases = (
            tokyo_influenza.get("reportedCases")
        )

        debug["tokyoInfluenza"] = {
            "errorType": type(error).__name__,
            "errorMessage": str(error),
            "fallback": "previousStatus",
        }

    # --------------------------------------------------------
    # 東京都新型コロナ
    # --------------------------------------------------------

    try:

        if tokyo_flu_current_value is None:
            raise ValueError(
                "東京都コロナ抽出の照合に必要な"
                "東京都インフルエンザ最新値がありません"
            )

        if tokyo_flu_previous_value is None:
            raise ValueError(
                "東京都コロナ前週抽出の照合に必要な"
                "東京都インフルエンザ前週値がありません"
            )

        tokyo_covid19 = get_tokyo_covid19_data(
            current_flu_value=float(
                tokyo_flu_current_value
            ),
            previous_flu_value=float(
                tokyo_flu_previous_value
            ),
            current_flu_cases=(
                int(tokyo_flu_current_cases)
                if tokyo_flu_current_cases is not None
                else None
            ),
        )

        debug["tokyoCovid19"] = {
            "sourceUrl": tokyo_covid19.get(
                "sourceUrl"
            ),
            "previousSourceUrl": tokyo_covid19.get(
                "previousSourceUrl"
            ),
            "year": tokyo_covid19.get(
                "year"
            ),
            "week": tokyo_covid19.get(
                "week"
            ),
            "value": tokyo_covid19.get(
                "perSentinel"
            ),
            "previousValue": tokyo_covid19.get(
                "previousPerSentinel"
            ),
            "reportedCases": tokyo_covid19.get(
                "reportedCases"
            ),
            "fluReference": tokyo_flu_current_value,
            "previousFluReference": tokyo_flu_previous_value,
        }

    except Exception as error:

        print(
            "東京都新型コロナ取得エラー:",
            repr(error),
        )

        errors.append(
            "東京都新型コロナ"
        )

        tokyo_covid19 = fallback_record(
            previous=previous,
            group_name="tokyo",
            infection_name="covid19",
            source_url=TOKYO_WEEKLY_PAGE_URL,
        )

        debug["tokyoCovid19"] = {
            "errorType": type(error).__name__,
            "errorMessage": str(error),
            "fallback": "previousStatus",
            "fluReference": tokyo_flu_current_value,
            "previousFluReference": tokyo_flu_previous_value,
        }

    # --------------------------------------------------------
    # status.json
    # --------------------------------------------------------

    status = {
        "updated": now_text,
        "sourceStatus": (
            "正常"
            if not errors
            else (
                "一部取得失敗："
                + "・".join(errors)
            )
        ),
        "area": {
            "displayName": "西多摩地域",
            "dataArea": "西多摩保健所管内",
        },
        "nishitama": {
            "influenza": nishitama_influenza,
            "covid19": nishitama_covid19,
        },
        "tokyo": {
            "influenza": tokyo_influenza,
            "covid19": tokyo_covid19,
        },
        "debug": debug,
    }

    STATUS_FILE.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    temporary_file = STATUS_FILE.with_suffix(
        ".tmp"
    )

    temporary_file.write_text(
        json.dumps(
            status,
            ensure_ascii=False,
            indent=2,
        ) + "\n",
        encoding="utf-8",
    )

    json.loads(
        temporary_file.read_text(
            encoding="utf-8"
        )
    )

    temporary_file.replace(
        STATUS_FILE
    )

    print(
        json.dumps(
            status,
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
