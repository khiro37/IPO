import argparse
import io
import json
import os
import re
import time
import zipfile
from datetime import date, datetime, timedelta
from html.parser import HTMLParser
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen
from xml.etree import ElementTree as ET

import pandas as pd
from lockup import LOCKUPS, format_lockup, original_ratios


BASE_DIR = Path(__file__).resolve().parent
PROJECT_DIR = BASE_DIR.parent
OUTPUT_CSV = BASE_DIR / "ipo_watch_results.csv"
OUTPUT_XLSX = BASE_DIR / "ipo_watch_results.xlsx"
RAW_OUTPUT_CSV = BASE_DIR / "ipo_watch_raw.csv"
MANUAL_INPUT_CSV = BASE_DIR / "ipo_manual_inputs.csv"
CORP_CODE_CACHE = BASE_DIR / "corp_codes.csv"

NAVER_IPO_API_URL = "https://stock.naver.com/api/domestic/market/ipo/progress"
DART_API_BASE = "https://opendart.fss.or.kr/api"
DART_VIEWER_BASE = "https://dart.fss.or.kr/dsaf001/main.do?rcpNo="
INTERNAL_COLUMNS = [
    "작업일",
    "회사",
    "업종",
    "개인청약_시작일",
    "개인청약_종료일",
    "상장일",
    "네이버_일정열",
    "네이버_종목코드",
    "DART회사명",
    "DART법인코드",
    "공시일",
    "공시명",
    "접수번호",
    "DART_URL",
    "공모가",
    "증권사",
    "수요예측_경쟁률",
    "일반청약_경쟁률",
    "의무확약비율_전",
    "의무확약비율_후",
    "의무보유확약_계",
    "의무보유확약_미확약",
    "의무보유확약_후_계",
    "의무보유확약_후_미확약",
    "시가총액_억원",
    "유통가능주식수",
    "유통가능비율",
    "유통가능비율_후",
    "시초가",
    "첫날_종가",
    "시초가_수익률",
    "종가_수익률",
    "환매청구권",
    "공모가_근거",
    "수요예측_근거",
    "의무확약_근거",
    "발행실적_접수번호",
    "발행실적_URL",
    "발행실적_근거",
    "시가총액_근거",
    "유통가능_근거",
    "가격_근거",
    "공모상태",
    "네이버_원자료",
    "오류",
]
EXCEL_COLUMNS = [
    "번호",
    "구분",
    "종목",
    "업종",
    "증권사",
    "청약일",
    "상장일",
    "수요예측\n경쟁률",
    "일반청약\n경쟁률",
    "의무확약비율(전)",
    "의무확약비율(후)",
    "유통주식수 비율",
    "유통주식 비율(후)",
    "시가총액",
    "환매청구권",
    "공모가",
    "시초가",
    "시초가 수익률",
    "첫날 종가",
    "종가 수익률",
    "평균 매도가",
    "수익률",
    "수익금",
    "세금 고려",
]

MANUAL_RESULT_COLUMNS = ["평균 매도가", "수익금"]
RESULT_KEY_COLUMNS = ["종목", "상장일", "공모가", "증권사"]
MANUAL_INPUT_COLUMNS = ["_row_id", *MANUAL_RESULT_COLUMNS, *RESULT_KEY_COLUMNS]


class TextExtractor(HTMLParser):
    def __init__(self):
        super().__init__()
        self.parts = []

    def handle_data(self, data):
        text = str(data).strip()
        if text:
            self.parts.append(text)

    def handle_starttag(self, tag, attrs):
        if tag.lower() in ("br", "p", "tr", "td", "th", "div"):
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag.lower() in ("p", "tr", "td", "th", "div", "table"):
            self.parts.append("\n")

    def text(self):
        text = " ".join(self.parts)
        text = re.sub(r"[ \t\r\f\v]+", " ", text)
        text = re.sub(r" *\n+ *", "\n", text)
        return text.strip()


def compact_text(value):
    return re.sub(r"\s+", " ", str(value)).strip()


def normalize_name(value):
    text = str(value)
    text = re.sub(r"\(.*?\)", "", text)
    text = re.sub(r"[\s㈜주식회사·\-_]", "", text)
    return text.lower()


def decode_bytes(raw):
    for encoding in ("cp949", "euc-kr", "utf-8"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def fetch_url(url, params=None, timeout=40, retries=3, retry_delay=3):
    request_url = url if not params else f"{url}?{urlencode(params)}"
    request = Request(
        request_url,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126 Safari/537.36"
            )
        },
    )
    last_error = None
    for attempt in range(1, retries + 1):
        try:
            with urlopen(request, timeout=timeout) as response:
                return response.read()
        except HTTPError as error:
            last_error = error
            if 400 <= error.code < 500 and error.code not in {408, 429}:
                raise RuntimeError(f"HTTP 오류: {error.code} {error.reason} ({url})") from error
        except URLError as error:
            last_error = error
        if attempt < retries:
            time.sleep(retry_delay * attempt)
    if isinstance(last_error, HTTPError):
        raise RuntimeError(f"HTTP 오류: {last_error.code} {last_error.reason} ({url})") from last_error
    raise RuntimeError(f"네트워크 오류: {getattr(last_error, 'reason', last_error)} ({url})") from last_error


def load_dart_api_key():
    key = os.getenv("DART_API_KEY", "").strip()
    if key:
        return key

    return ""


def parse_dart_error(raw):
    try:
        root = ET.fromstring(raw.decode("utf-8", errors="ignore"))
    except ET.ParseError:
        return None
    status = root.findtext("status")
    message = root.findtext("message")
    if status in ("000", "013"):
        return None
    if status or message:
        return f"DART API 오류(status={status or 'unknown'}): {message or '알 수 없는 오류'}"
    return None


def dart_fetch(api_key, endpoint, params):
    full_params = {"crtfc_key": api_key, **params}
    raw = fetch_url(f"{DART_API_BASE}/{endpoint}", full_params)
    error = parse_dart_error(raw)
    if error:
        raise RuntimeError(error)
    return raw


def load_corp_codes(api_key, refresh=False):
    if CORP_CODE_CACHE.exists() and not refresh:
        return pd.read_csv(CORP_CODE_CACHE, dtype=str).fillna("")

    raw = dart_fetch(api_key, "corpCode.xml", {})
    if not zipfile.is_zipfile(io.BytesIO(raw)):
        raise RuntimeError(f"corpCode.xml 응답이 ZIP이 아닙니다: {raw[:200]!r}")

    with zipfile.ZipFile(io.BytesIO(raw)) as zipped:
        xml = zipped.read(zipped.namelist()[0])
    root = ET.fromstring(xml)
    rows = []
    for item in root.findall("list"):
        rows.append({
            "corp_code": item.findtext("corp_code", ""),
            "corp_name": item.findtext("corp_name", ""),
            "stock_code": item.findtext("stock_code", ""),
        })
    df = pd.DataFrame(rows)
    df.to_csv(CORP_CODE_CACHE, index=False, encoding="utf-8-sig")
    return df


def resolve_corp_candidates(corp_codes, company_name, stock_code="", preferred_corp_code=""):
    wanted = normalize_name(company_name)
    if not wanted:
        return []

    work = corp_codes.copy()
    work["normalized"] = work["corp_name"].map(normalize_name)

    matched = work[work["normalized"].eq(wanted)]
    if matched.empty:
        matched = work[
            work["normalized"].map(lambda name: wanted in name or name in wanted if name else False)
        ]
    if matched.empty:
        return []

    stock_code = compact_text(stock_code)
    preferred_corp_code = compact_text(preferred_corp_code)
    rows = matched.drop_duplicates(subset=["corp_code"]).to_dict("records")
    rows.sort(
        key=lambda row: (
            str(row.get("corp_code", "")) != preferred_corp_code if preferred_corp_code else True,
            str(row.get("stock_code", "")).strip() != stock_code if stock_code else True,
        )
    )
    return [(str(row["corp_code"]), str(row["corp_name"])) for row in rows]


def resolve_corp(corp_codes, company_name, stock_code="", preferred_corp_code=""):
    candidates = resolve_corp_candidates(
        corp_codes,
        company_name,
        stock_code=stock_code,
        preferred_corp_code=preferred_corp_code,
    )
    return candidates[0] if candidates else ("", "")


def stock_code_for_corp(corp_codes, corp_code):
    if not corp_code:
        return ""
    matched = corp_codes[corp_codes["corp_code"].astype(str).eq(str(corp_code))]
    if matched.empty:
        return ""
    return str(matched.iloc[0].get("stock_code", "")).strip()


def fetch_naver_stock_code_by_name(company_name):
    company_name = compact_text(company_name)
    if not company_name:
        return ""
    try:
        raw = fetch_url(
            "https://ac.finance.naver.com/ac",
            {
                "q": company_name,
                "q_enc": "UTF-8",
                "st": "111",
                "r_format": "json",
                "r_enc": "UTF-8",
                "r_unicode": "0",
                "t_koreng": "1",
                "r_lt": "111",
            },
            timeout=20,
            retries=2,
            retry_delay=1,
        )
    except Exception:
        return ""
    text = decode_bytes(raw)
    wanted = normalize_name(company_name)
    candidates = re.findall(r'"code"\s*:\s*"([A-Za-z0-9]{6})".{0,500}?"name"\s*:\s*"([^"]+)"', text)
    if not candidates:
        candidates = re.findall(r'"name"\s*:\s*"([^"]+)".{0,500}?"code"\s*:\s*"([A-Za-z0-9]{6})"', text)
        candidates = [(code, name) for name, code in candidates]
    for code, name in candidates:
        normalized = normalize_name(name)
        if wanted and (wanted == normalized or wanted in normalized or normalized in wanted):
            return str(code).strip()
    if candidates:
        return candidates[0][0].strip()

    try:
        raw = fetch_url(
            "https://finance.naver.com/search/searchList.naver",
            {"query": company_name},
            timeout=20,
            retries=2,
            retry_delay=1,
        )
    except Exception:
        return ""
    html = decode_bytes(raw)
    matches = re.findall(r"itemcode=([A-Za-z0-9]{6}).{0,300}?>([^<]*?)</a>", html, re.IGNORECASE | re.DOTALL)
    for code, name in matches:
        normalized = normalize_name(re.sub(r"<.*?>", "", name))
        if wanted and (wanted == normalized or wanted in normalized or normalized in wanted):
            return str(code).strip()
    return matches[0][0].strip() if matches else ""


def normalize_column_name(value):
    if isinstance(value, tuple):
        value = " ".join([str(v) for v in value if str(v) != "nan"])
    return compact_text(value)


def clean_naver_company_name(value):
    text = compact_text(value)
    text = re.sub(r"^(코스닥|코스피|유가증권|코넥스)", "", text)
    text = re.split(r"\s+공모가\s+", text, maxsplit=1)[0]
    return compact_text(text)


def is_spac_company(value):
    return bool(re.search(r"스팩|스펙|spec|spac|기업인수목적|키움히어로", str(value), re.IGNORECASE))


SPAC_EXCLUDED_FIELDS = [
    "의무확약비율_전", "의무확약비율_후", "의무보유확약_계", "의무보유확약_미확약",
    "의무보유확약_후_계", "의무보유확약_후_미확약", "유통가능주식수", "유통가능비율",
    "유통가능비율_후", "의무확약_근거", "유통가능_근거",
]


def without_spac_ratios(df):
    df = df.copy()
    mask = df["회사"].map(is_spac_company)
    df.loc[mask, df.columns.intersection(SPAC_EXCLUDED_FIELDS)] = pd.NA
    if "발행실적_근거" in df:
        df.loc[mask, "발행실적_근거"] = df.loc[mask, "발행실적_근거"].fillna("").map(
            lambda value: value.partition(" / ")[0].strip(" /"))
    return df


NAVER_INFO_LABELS = [
    "공모가",
    "업종",
    "주관사",
    "개인청약경쟁률",
    "진행상태",
    "개인청약",
    "상장일",
    "PDF",
    "팁",
    "STEP1",
]


def extract_naver_field(info, label):
    text = compact_text(info)
    labels = [re.escape(item) for item in NAVER_INFO_LABELS if item != label]
    pattern = rf"{re.escape(label)}\s+(.+?)(?=\s+(?:{'|'.join(labels)})\b|$)"
    match = re.search(pattern, text)
    if not match:
        return ""
    return compact_text(match.group(1))


def parse_short_date(value, base_year):
    value = compact_text(value)
    if not value or value == "미정":
        return None
    match = re.search(r"(\d{4})[./-](\d{1,2})[./-](\d{1,2})", value)
    if match:
        return date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
    match = re.search(r"(\d{2})[./-](\d{1,2})[./-](\d{1,2})", value)
    if match:
        year = 2000 + int(match.group(1))
        return date(year, int(match.group(2)), int(match.group(3)))
    match = re.search(r"(\d{1,2})[./-](\d{1,2})", value)
    if match:
        return date(base_year, int(match.group(1)), int(match.group(2)))
    return None


def parse_naver_date_range(value, base_year):
    value = compact_text(value)
    if "~" not in value:
        parsed = parse_short_date(value, base_year)
        return parsed, parsed
    left, right = value.split("~", 1)
    start = parse_short_date(left, base_year)
    if not start:
        return None, None
    right = compact_text(right)
    if re.match(r"^\d{1,2}[./-]\d{1,2}$", right):
        end = parse_short_date(f"{start.year}.{right}", base_year)
    else:
        end = parse_short_date(right, base_year)
    return start, end


def parse_naver_competition(value):
    match = re.search(r"([\d,.]+)\s*:?\s*1?", str(value))
    return parse_money_number(match.group(1)) if match else pd.NA


def parse_naver_offer_price(value):
    match = re.search(r"([\d,]+)", str(value))
    return parse_money_number(match.group(1)) if match else pd.NA


def parse_naver_ipo_row(row, run_date):
    raw_company = row.get("종목", "") or row.get("회사", "")
    info = compact_text(f"{row.get('종목', '')} {row.get('투자정보', '')}")
    company = clean_naver_company_name(raw_company)
    subscription_start, subscription_end = parse_naver_date_range(extract_naver_field(info, "개인청약"), run_date.year)
    listing_date = parse_short_date(extract_naver_field(info, "상장일"), run_date.year)
    return {
        "회사": company,
        "업종": extract_naver_field(info, "업종"),
        "증권사": extract_naver_field(info, "주관사"),
        "개인청약_시작일": subscription_start.isoformat() if subscription_start else "",
        "개인청약_종료일": subscription_end.isoformat() if subscription_end else "",
        "상장일": listing_date.isoformat() if listing_date else "",
        "네이버_공모가": parse_naver_offer_price(extract_naver_field(info, "공모가")),
        "일반청약_경쟁률": parse_naver_competition(extract_naver_field(info, "개인청약경쟁률")),
        "네이버_원자료": " | ".join(f"{k}: {v}" for k, v in row.items() if v and v != "nan"),
    }


def flatten_naver_ipo_tables(tables):
    rows = []
    for table in tables:
        if table.empty:
            continue
        table = table.copy()
        table.columns = [normalize_column_name(col) for col in table.columns]
        table = table.dropna(how="all")
        for _, row in table.iterrows():
            item = {col: compact_text(row.get(col, "")) for col in table.columns}
            joined = " ".join(item.values())
            if not joined or "종목" in joined and len(item) <= 2:
                continue
            rows.append(item)
    return rows


def naver_ipo_stock_code_lookup(html):
    lookup = {}
    pattern = re.compile(
        r'<div\s+class="item_area"\s+id="A([A-Za-z0-9]{6})".*?'
        r'<h4\s+class="item_name".*?<a\s+[^>]*>(.*?)</a>',
        re.IGNORECASE | re.DOTALL,
    )
    for stock_code, company_html in pattern.findall(html):
        company = compact_text(re.sub(r"<[^>]+>", " ", company_html))
        if company:
            lookup[normalize_name(company)] = stock_code
    return lookup


NAVER_IPO_LIST_KEYS = [
    "examinationList",
    "demandForecastingList",
    "forecastingCompleteList",
    "subscriptionList",
    "subscriptionCompleteList",
    "listingList",
]


def parse_naver_ipo_api_item(item):
    def api_text(key):
        value = item.get(key)
        return compact_text(value) if value is not None else ""

    ipo_code = api_text("ipoCode")
    if ipo_code.startswith("A") and len(ipo_code) == 7:
        ipo_code = ipo_code[1:]

    offer_price = item.get("fixPubPrice")
    competition = item.get("fnlCmptRatio")
    return {
        "회사": api_text("compName"),
        "업종": api_text("compUpjong"),
        "증권사": api_text("orgNm"),
        "개인청약_시작일": api_text("poStartDate"),
        "개인청약_종료일": api_text("poEndDate"),
        "상장일": api_text("lcalDate"),
        "네이버_공모가": parse_money_number(offer_price) if has_value(offer_price) else pd.NA,
        "일반청약_경쟁률": parse_money_number(competition) if has_value(competition) else pd.NA,
        "네이버_종목코드": ipo_code,
        "공모상태": api_text("ipoStatus"),
        "네이버_원자료": json.dumps(item, ensure_ascii=False, separators=(",", ":")),
    }


def naver_ipo_api_rows(include_listed=False):
    requests = [{"startIdx": 0, "pageSize": 101}]
    if include_listed:
        requests.append({"IpoProgressType": "LISTING", "startIdx": 0, "pageSize": 100})

    rows = {}
    for params in requests:
        payload = json.loads(decode_bytes(fetch_url(NAVER_IPO_API_URL, params)))
        if not isinstance(payload, dict):
            raise ValueError("Unexpected Naver IPO API response")
        for key in NAVER_IPO_LIST_KEYS:
            for item in payload.get(key) or []:
                parsed = parse_naver_ipo_api_item(item)
                if parsed["회사"]:
                    rows[normalize_name(parsed["회사"])] = parsed
    return list(rows.values())


def find_key_by_keywords(row, keywords):
    for key in row.keys():
        key_norm = re.sub(r"\s+", "", key)
        if any(keyword in key_norm for keyword in keywords):
            return key
    return ""


def extract_dates(text, base_year):
    text = str(text)
    found = []
    for year, month, day in re.findall(r"(\d{4})[./-]\s*(\d{1,2})[./-]\s*(\d{1,2})", text):
        found.append(date(int(year), int(month), int(day)))

    text_without_year_dates = re.sub(r"\d{4}[./-]\s*\d{1,2}[./-]\s*\d{1,2}", " ", text)
    for month, day in re.findall(r"(?<!\d)(\d{1,2})[./-]\s*(\d{1,2})(?!\d)", text_without_year_dates):
        month_i = int(month)
        day_i = int(day)
        if 1 <= month_i <= 12 and 1 <= day_i <= 31:
            found.append(date(base_year, month_i, day_i))
    return found


def find_subscription_start(row, run_date):
    personal_col = find_key_by_keywords(row, ["개인청약", "청약일정", "청약일"])
    if personal_col:
        dates = extract_dates(row.get(personal_col, ""), run_date.year)
        if dates:
            return dates[0], personal_col

    joined = " ".join(row.values())
    dates = extract_dates(joined, run_date.year)
    return (dates[0], "전체행") if dates else (None, "")


def naver_ipo_candidates(run_date):
    rows = naver_ipo_api_rows()
    target_date = run_date + timedelta(days=1)
    candidates = []
    for row in rows:
        parsed = dict(row)
        if not parsed["회사"] or parsed.get("공모상태") == "공모철회":
            continue
        subscription_start = datetime.strptime(parsed["개인청약_시작일"], "%Y-%m-%d").date() if parsed["개인청약_시작일"] else None
        subscription_end = datetime.strptime(parsed["개인청약_종료일"], "%Y-%m-%d").date() if parsed["개인청약_종료일"] else None
        is_starting_tomorrow = subscription_start == target_date
        is_currently_open = (
            subscription_start is not None
            and subscription_start <= run_date
            and (subscription_end is None or run_date <= subscription_end)
        )
        if not (is_starting_tomorrow or is_currently_open):
            continue
        parsed["네이버_일정열"] = "개인청약"
        candidates.append(parsed)
    return candidates


def naver_ipo_lookup(run_date):
    lookup = {}
    for parsed in naver_ipo_api_rows(include_listed=True):
        if parsed["회사"]:
            lookup[normalize_name(parsed["회사"])] = parsed
    return lookup


def update_existing_naver_fields(df, run_date):
    if df.empty:
        return df

    lookup = naver_ipo_lookup(run_date)
    rows = []
    for source_row in df.to_dict("records"):
        row = dict(source_row)
        naver_info = lookup.get(normalize_name(row.get("회사", "")), {})
        if not naver_info:
            rows.append(row)
            continue

        for target, source in [
            ("공모상태", "공모상태"),
            ("업종", "업종"),
            ("증권사", "증권사"),
            ("개인청약_시작일", "개인청약_시작일"),
            ("개인청약_종료일", "개인청약_종료일"),
            ("상장일", "상장일"),
            ("일반청약_경쟁률", "일반청약_경쟁률"),
            ("네이버_종목코드", "네이버_종목코드"),
            ("네이버_원자료", "네이버_원자료"),
        ]:
            value = naver_info.get(source, pd.NA)
            if has_value(value):
                row[target] = value

        if row.get("공모상태") in ("공모철회", "증권신고서제출"):
            row["상장일"] = ""
        if is_spac_company(row.get("회사")):
            offer_price = naver_info.get("네이버_공모가", pd.NA)
            if has_value(offer_price):
                row["공모가"] = offer_price
                row["공모가_근거"] = "네이버 금융 IPO 일정"
        rows.append(row)

    updated = pd.DataFrame(rows)
    for col in INTERNAL_COLUMNS:
        if col not in updated.columns:
            updated[col] = ""
    return updated[INTERNAL_COLUMNS]


def search_investment_prospectus(api_key, corp_code, start_date, end_date):
    rows = []
    page = 1
    while True:
        raw = dart_fetch(
            api_key,
            "list.xml",
            {
                "corp_code": corp_code,
                "bgn_de": start_date.strftime("%Y%m%d"),
                "end_de": end_date.strftime("%Y%m%d"),
                "page_no": page,
                "page_count": 100,
                "sort": "date",
                "sort_mth": "desc",
            },
        )
        root = ET.fromstring(raw)
        status = root.findtext("status")
        if status == "013":
            return []
        if status != "000":
            raise RuntimeError(f"DART list 오류(status={status}): {root.findtext('message')}")
        for item in root.findall("list"):
            report_name = item.findtext("report_nm", "")
            if "투자설명서" in report_name:
                rows.append({
                    "공시일": item.findtext("rcept_dt", ""),
                    "공시명": report_name,
                    "접수번호": item.findtext("rcept_no", ""),
                    "DART_URL": f"{DART_VIEWER_BASE}{item.findtext('rcept_no', '')}",
                })
        total_page = int(root.findtext("total_page", "1") or "1")
        if page >= total_page:
            break
        page += 1
    return rows


def resolve_corp_with_prospectus(
    api_key,
    corp_codes,
    company_name,
    start_date,
    end_date,
    stock_code="",
    preferred_corp_code="",
):
    candidates = resolve_corp_candidates(
        corp_codes,
        company_name,
        stock_code=stock_code,
        preferred_corp_code=preferred_corp_code,
    )
    first_candidate = candidates[0] if candidates else ("", "")
    successful_search = False
    last_error = None
    for corp_code, dart_name in candidates:
        try:
            filings = search_investment_prospectus(api_key, corp_code, start_date, end_date)
            successful_search = True
        except Exception as error:
            last_error = error
            continue
        if filings:
            return corp_code, dart_name, filings
    if not successful_search and last_error:
        raise last_error
    return first_candidate[0], first_candidate[1], []


def search_filings_by_keyword(api_key, corp_code, start_date, end_date, keyword):
    rows = []
    page = 1
    while True:
        raw = dart_fetch(
            api_key,
            "list.xml",
            {
                "corp_code": corp_code,
                "bgn_de": start_date.strftime("%Y%m%d"),
                "end_de": end_date.strftime("%Y%m%d"),
                "page_no": page,
                "page_count": 100,
                "sort": "date",
                "sort_mth": "desc",
            },
        )
        root = ET.fromstring(raw)
        status = root.findtext("status")
        if status == "013":
            return []
        if status != "000":
            raise RuntimeError(f"DART list 오류(status={status}): {root.findtext('message')}")
        for item in root.findall("list"):
            report_name = item.findtext("report_nm", "")
            if keyword in report_name:
                rcept_no = item.findtext("rcept_no", "")
                rows.append({
                    "공시일": item.findtext("rcept_dt", ""),
                    "공시명": report_name,
                    "접수번호": rcept_no,
                    "DART_URL": f"{DART_VIEWER_BASE}{rcept_no}",
                })
        total_page = int(root.findtext("total_page", "1") or "1")
        if page >= total_page:
            break
        page += 1
    return rows


def download_document_text(api_key, rcept_no):
    raw = dart_fetch(api_key, "document.xml", {"rcept_no": rcept_no})
    texts = []
    if zipfile.is_zipfile(io.BytesIO(raw)):
        with zipfile.ZipFile(io.BytesIO(raw)) as zipped:
            for name in zipped.namelist():
                parser = TextExtractor()
                parser.feed(decode_bytes(zipped.read(name)))
                texts.append(parser.text())
    else:
        parser = TextExtractor()
        parser.feed(decode_bytes(raw))
        texts.append(parser.text())
    return "\n".join(texts)


def extract_general_subscription_competition(text):
    flat = compact_text(text)
    rows = re.findall(r"일반투자자\s+([\d,.%\s]+)\s+(?:합\s*)?계\s+", flat)
    for row in reversed(rows):
        amounts = numbers_from_line(row)
        if len(amounts) == 10 and amounts[0] > 0:
            return round(amounts[3] / amounts[0], 2), "일반투자자 " + row
    context = find_forward_context(text, ["청약 및 배정현황"], 6000)
    if not context:
        return pd.NA, ""
    match = re.search(r"일반투자자\s+(.{0,800}?)(?:\s+계\s+|\s+주1\)|\s+4\.\s*일반투자자|$)", context)
    if not match:
        return pd.NA, ""
    row_text = compact_text(match.group(1))
    values = numbers_from_line(row_text)
    if len(values) >= 4 and values[0]:
        competition = values[3] / values[0]
        return round(competition, 2), compact_text(f"일반투자자 {row_text}")
    return pd.NA, compact_text(f"일반투자자 {row_text}")


def extract_final_lockup_ratio(text):
    flat = compact_text(text)
    # 정정 전 표가 함께 실리는 경우 본문 쪽의 마지막 유효 표를 사용한다.
    headings = list(re.finditer(r"의무\s*보유\s*확약\s*기간\s*별\s*배정\s*현황", flat))
    for heading in reversed(headings):
        section = flat[heading.end():heading.end() + 5000]
        section = re.split(r"Ⅲ\.|\s+6\.\s+[가-힣]|주\s*1\)", section)[0]
        rows = re.search(r"미\s*확약\s+([\d,.%\-\s]+?)\s+(?:합\s*)?계\s+([\d,.%\-\s]+)", section)
        if not rows:
            continue
        uncommitted_line = '미확약 ' + rows[1].strip()
        total_line = '계 ' + rows[2].strip()
        uncommitted = aggregate_quantity_from_row(uncommitted_line)
        total = aggregate_quantity_from_row(total_line)
        if total_line.endswith("-") and numbers_from_line(total_line) and numbers_from_line(total_line)[-1] > 101:
            total = numbers_from_line(total_line)[-1] if numbers_from_line(total_line) else pd.NA
        if pd.isna(total) or pd.isna(uncommitted) or not 0 <= uncommitted <= total or total <= 0:
            continue
        if not total_line.endswith("-") and not 99 <= numbers_from_line(total_line)[-1] <= 101:
            continue
        ratio = (total - uncommitted) / total
        break
    else:
        return pd.NA, pd.NA, pd.NA, ""
    return ratio, total, uncommitted, compact_text(f"{total_line} / {uncommitted_line}")


def parse_issuance_report_metrics(text, existing_metrics):
    general_competition, general_source = extract_general_subscription_competition(text)
    if is_spac_company(existing_metrics.get("회사")):
        return {"일반청약_경쟁률": general_competition, "발행실적_근거": general_source}
    final_lockup_ratio, final_total, final_uncommitted, final_source = extract_final_lockup_ratio(text)
    metrics = {
        "일반청약_경쟁률": general_competition,
        "의무확약비율_후": final_lockup_ratio,
        "의무보유확약_후_계": final_total,
        "의무보유확약_후_미확약": final_uncommitted,
        "발행실적_근거": compact_text(f"{general_source} / {final_source}"),
    }

    float_shares = safe_float(existing_metrics.get("유통가능주식수", pd.NA))
    market_cap = safe_float(existing_metrics.get("시가총액_억원", pd.NA))
    offer_price = safe_float(existing_metrics.get("공모가", pd.NA))
    if all(pd.notna(v) and v > 0 for v in (float_shares, market_cap, offer_price, final_total)) and pd.notna(final_uncommitted):
        total_shares = market_cap * 100_000_000 / offer_price
        final_locked_shares = float(final_total) - float(final_uncommitted)
        final_float_shares = float(float_shares) - final_locked_shares
        if 0 <= final_float_shares <= total_shares:
            metrics["유통가능비율_후"] = final_float_shares / total_shares
    return metrics


def apply_issuance_report(api_key, corp_code, row, run_date):
    listing_date = parse_short_date(row.get("상장일", ""), run_date.year)
    search_end = min(run_date, listing_date) if listing_date else run_date
    search_start = search_end - timedelta(days=365)
    reports = search_filings_by_keyword(api_key, corp_code, search_start, search_end, "증권발행실적보고서")
    if not reports:
        return row
    report = reports[0]
    text = download_document_text(api_key, report["접수번호"])
    row.update({k: v for k, v in parse_issuance_report_metrics(text, row).items() if has_value(v)})
    row["발행실적_접수번호"] = report["접수번호"]
    row["발행실적_URL"] = report["DART_URL"]
    return row


def fetch_listing_price(stock_code, listing_date):
    if not stock_code or not listing_date:
        return {}
    ymd = listing_date.strftime("%Y%m%d")
    raw = fetch_url(
        "https://api.finance.naver.com/siseJson.naver",
        {
            "symbol": stock_code,
            "requestType": "1",
            "startTime": ymd,
            "endTime": ymd,
            "timeframe": "day",
        },
    )
    text = decode_bytes(raw)
    numbers = re.findall(
        r"\[(?:'|\")?(\d{8})(?:'|\")?,\s*([\d.,]+),\s*([\d.,]+),\s*([\d.,]+),\s*([\d.,]+),",
        text,
    )
    if not numbers:
        return {}
    _, open_price, high_price, low_price, close_price = numbers[-1]
    return {
        "시초가": float(str(open_price).replace(",", "")),
        "첫날_종가": float(str(close_price).replace(",", "")),
        "가격_근거": f"네이버 일별시세 {stock_code} {ymd}",
    }


def apply_listing_price(row, stock_code, run_date, force=False):
    listing_date = parse_short_date(row.get("상장일", ""), run_date.year)
    if not listing_date or run_date <= listing_date:
        return row
    if not force and has_value(row.get("시초가")) and has_value(row.get("첫날_종가")):
        return row
    prices = fetch_listing_price(stock_code, listing_date)
    if not prices:
        return row
    row.update(prices)
    offer_price = safe_float(row.get("공모가", pd.NA))
    open_price = safe_float(row.get("시초가", pd.NA))
    close_price = safe_float(row.get("첫날_종가", pd.NA))
    if pd.notna(offer_price) and offer_price:
        if pd.notna(open_price):
            row["시초가_수익률"] = open_price / offer_price - 1
        if pd.notna(close_price) and pd.notna(open_price) and open_price:
            row["종가_수익률"] = close_price / open_price - 1
    return row


def update_existing_listing_prices(df, run_date, refresh_corp_codes=False):
    if df.empty:
        return df

    api_key = load_dart_api_key()
    if not api_key:
        raise RuntimeError("DART API 키가 없습니다. DART_API_KEY 환경변수를 설정하세요.")

    corp_codes = load_corp_codes(api_key, refresh=refresh_corp_codes)
    refreshed_corp_codes = False
    rows = []

    for source_row in df.to_dict("records"):
        row = dict(source_row)
        if row.get("공모상태") in ("공모철회", "증권신고서제출"):
            rows.append(row)
            continue
        listing_date = parse_short_date(row.get("상장일", ""), run_date.year)
        if not listing_date or run_date <= listing_date:
            rows.append(row)
            continue
        company_name = row.get("DART회사명") or row.get("회사")
        dart_name = ""
        corp_code = ""
        if is_spac_company(row.get("회사") or company_name):
            stock_code = compact_text(row.get("네이버_종목코드", ""))
            if not stock_code:
                stock_code = fetch_naver_stock_code_by_name(row.get("회사") or company_name)
        else:
            stock_code = compact_text(row.get("네이버_종목코드", ""))
            corp_code = compact_text(row.get("DART법인코드", ""))
            dart_name = compact_text(row.get("DART회사명", ""))
            if not corp_code:
                corp_code, dart_name = resolve_corp(corp_codes, company_name, stock_code=stock_code)
            if not stock_code:
                stock_code = stock_code_for_corp(corp_codes, corp_code)
            if not stock_code and not refreshed_corp_codes:
                corp_codes = load_corp_codes(api_key, refresh=True)
                refreshed_corp_codes = True
                corp_code, dart_name = resolve_corp(
                    corp_codes,
                    company_name,
                    stock_code=row.get("네이버_종목코드", ""),
                    preferred_corp_code=corp_code,
                )
                stock_code = stock_code_for_corp(corp_codes, corp_code)
            if not stock_code:
                stock_code = fetch_naver_stock_code_by_name(row.get("회사") or company_name)

        if not stock_code:
            row["오류"] = compact_text(
                f"{row.get('오류', '')} / 상장일 시세 조회용 종목코드를 찾지 못했습니다."
            ).strip(" /")
            rows.append(row)
            continue

        try:
            row = apply_listing_price(row, stock_code, run_date, force=True)
            if dart_name and not has_value(row.get("DART회사명")):
                row["DART회사명"] = dart_name
            if corp_code:
                row["DART법인코드"] = corp_code
        except Exception as error:
            row["오류"] = compact_text(f"{row.get('오류', '')} / 상장일 시세 조회 실패: {error}").strip(" /")
        rows.append(row)

    updated = pd.DataFrame(rows)
    for col in INTERNAL_COLUMNS:
        if col not in updated.columns:
            updated[col] = ""
    return updated[INTERNAL_COLUMNS]


def update_existing_issuance_reports(df, run_date, refresh_corp_codes=False):
    if df.empty:
        return df

    api_key = load_dart_api_key()
    if not api_key:
        raise RuntimeError("DART API 키가 없습니다. DART_API_KEY 환경변수를 설정하세요.")

    corp_codes = load_corp_codes(api_key, refresh=refresh_corp_codes)
    refreshed_corp_codes = False
    rows = []

    for source_row in df.to_dict("records"):
        row = dict(source_row)
        if row.get("공모상태") in ("공모철회", "증권신고서제출"):
            rows.append(row)
            continue
        required = ["일반청약_경쟁률"]
        if not is_spac_company(row.get("회사")):
            required.extend(["발행실적_접수번호", "의무확약비율_후", "유통가능비율_후"])
        if all(has_value(row.get(k)) for k in required):
            rows.append(row)
            continue

        listing_date = parse_short_date(row.get("상장일", ""), run_date.year)
        if listing_date and run_date < listing_date - timedelta(days=7):
            rows.append(row)
            continue

        company_name = row.get("DART회사명") or row.get("회사")
        corp_code = compact_text(row.get("DART법인코드", ""))
        dart_name = compact_text(row.get("DART회사명", ""))
        if not corp_code:
            corp_code, dart_name = resolve_corp(
                corp_codes,
                company_name,
                stock_code=row.get("네이버_종목코드", ""),
            )
        if not corp_code and not refreshed_corp_codes:
            corp_codes = load_corp_codes(api_key, refresh=True)
            refreshed_corp_codes = True
            corp_code, dart_name = resolve_corp(
                corp_codes,
                company_name,
                stock_code=row.get("네이버_종목코드", ""),
                preferred_corp_code=corp_code,
            )

        if not corp_code:
            row["오류"] = compact_text(
                f"{row.get('오류', '')} / 증권발행실적보고서 조회용 corp_code를 찾지 못했습니다."
            ).strip(" /")
            rows.append(row)
            continue

        try:
            row = apply_issuance_report(api_key, corp_code, row, run_date)
            if dart_name and not has_value(row.get("DART회사명")):
                row["DART회사명"] = dart_name
            row["DART법인코드"] = corp_code
        except Exception as error:
            row["오류"] = compact_text(f"{row.get('오류', '')} / 증권발행실적보고서 조회 실패: {error}").strip(" /")
        rows.append(row)

    updated = pd.DataFrame(rows)
    for col in INTERNAL_COLUMNS:
        if col not in updated.columns:
            updated[col] = ""
    return updated[INTERNAL_COLUMNS]


def update_existing_prospectuses(df, run_date, refresh_corp_codes=False):
    if df.empty:
        return df

    api_key = load_dart_api_key()
    if not api_key:
        raise RuntimeError("DART API 키가 없습니다. DART_API_KEY 환경변수를 설정하세요.")

    corp_codes = load_corp_codes(api_key, refresh=refresh_corp_codes)
    refreshed_corp_codes = False
    rows = []
    for source_row in df.to_dict("records"):
        row = dict(source_row)
        if row.get("공모상태") in ("공모철회", "증권신고서제출"):
            rows.append(row)
            continue

        listing_date = parse_short_date(row.get("상장일", ""), run_date.year)
        subscription_date = parse_short_date(row.get("개인청약_시작일", ""), run_date.year)
        if listing_date and run_date > listing_date + timedelta(days=45):
            rows.append(row)
            continue
        if not listing_date and subscription_date and run_date > subscription_date + timedelta(days=30):
            rows.append(row)
            continue

        company_name = row.get("DART회사명") or row.get("회사")
        try:
            search_start = run_date - timedelta(days=365)
            corp_code, dart_name, filings = resolve_corp_with_prospectus(
                api_key,
                corp_codes,
                company_name,
                search_start,
                run_date,
                stock_code=row.get("네이버_종목코드", ""),
                preferred_corp_code=row.get("DART법인코드", ""),
            )
            if (not corp_code or not filings) and not refreshed_corp_codes:
                corp_codes = load_corp_codes(api_key, refresh=True)
                refreshed_corp_codes = True
                corp_code, dart_name, filings = resolve_corp_with_prospectus(
                    api_key,
                    corp_codes,
                    company_name,
                    search_start,
                    run_date,
                    stock_code=row.get("네이버_종목코드", ""),
                    preferred_corp_code=row.get("DART법인코드", ""),
                )
            if not corp_code:
                raise RuntimeError("투자설명서 갱신용 corp_code를 찾지 못했습니다.")
            if not filings:
                raise RuntimeError("최근 1년 투자설명서 공시를 찾지 못했습니다.")

            filing = filings[0]
            spac = is_spac_company(row["회사"])
            required = ["공모가", "수요예측_경쟁률", "시가총액_억원"]
            if not spac:
                required.extend(["의무확약비율_전", "유통가능주식수", "유통가능비율"])
            if row.get("접수번호") == filing["접수번호"] and all(has_value(row.get(k)) for k in required):
                rows.append(row)
                continue
            row.update(filing)
            row["DART회사명"] = dart_name
            row["DART법인코드"] = corp_code
            text = download_document_text(api_key, filing["접수번호"])
            metrics = parse_prospectus_metrics(text, spac=spac)
            info = json.loads(row.get("네이버_원자료") or "{}")
            fixed = safe_float(info.get("fixPubPrice"))
            if pd.notna(fixed) and fixed > 0:
                metrics["공모가"] = fixed
                metrics["공모가_근거"] = "네이버 금융 확정공모가"
                metrics["시가총액_억원"], metrics["시가총액_근거"] = extract_market_cap(
                    text, fixed, metrics["유통가능주식수"], metrics["유통가능비율"])
            existing_underwriters = [
                name.strip()
                for name in re.split(r"[,/]", str(row.get("증권사", "")))
                if is_valid_underwriter(name)
            ]
            parsed_underwriters = [
                name.strip()
                for name in re.split(r"[,/]", str(metrics.get("증권사", "")))
                if is_valid_underwriter(name)
            ]
            if existing_underwriters and len(existing_underwriters) > len(parsed_underwriters):
                metrics["증권사"] = row["증권사"]
            elif not parsed_underwriters and row.get("증권사"):
                metrics["증권사"] = row["증권사"]
            if spac:
                for field in ["공모가", "증권사", "공모가_근거"]:
                    metrics.pop(field, None)
            for key, value in metrics.items():
                if has_value(value):
                    row[key] = value
            existing_lockup_total = safe_float(row.get("의무보유확약_계", pd.NA))
            if pd.notna(existing_lockup_total) and existing_lockup_total < 1_000:
                for key in ["의무확약비율_전", "의무보유확약_계", "의무보유확약_미확약", "의무확약_근거"]:
                    row[key] = pd.NA
            error_parts = re.split(r"\s*/\s*", str(row.get("오류", "")))
            row["오류"] = " / ".join(
                part for part in error_parts if part and "투자설명서" not in part and "corp_code" not in part
            )
        except Exception as error:
            row["오류"] = compact_text(f"{row.get('오류', '')} / 투자설명서 갱신 실패: {error}").strip(" /")
        rows.append(row)

    updated = pd.DataFrame(rows)
    for col in INTERNAL_COLUMNS:
        if col not in updated.columns:
            updated[col] = ""
    return updated[INTERNAL_COLUMNS]


def find_context(text, keywords, window=3500):
    compact = re.sub(r"\r\n?", "\n", text)
    flat = compact_text(compact)
    positions = []
    for keyword in keywords:
        idx = flat.find(keyword)
        if idx >= 0:
            positions.append(idx)
    if not positions:
        return ""
    idx = min(positions)
    return flat[max(0, idx - 400): idx + window]


def find_forward_context(text, keywords, window=3500):
    compact = re.sub(r"\r\n?", "\n", text)
    flat = compact_text(compact)
    positions = []
    for keyword in keywords:
        idx = flat.find(keyword)
        if idx >= 0:
            positions.append(idx)
    if not positions:
        return ""
    idx = min(positions)
    return flat[idx: idx + window]


def parse_money_number(value):
    if value is None:
        return pd.NA
    cleaned = re.sub(r"[^\d.]", "", str(value))
    if not cleaned:
        return pd.NA
    try:
        return float(cleaned)
    except ValueError:
        return pd.NA


def safe_float(value):
    if pd.isna(value):
        return pd.NA
    try:
        return float(str(value).replace(",", ""))
    except ValueError:
        return pd.NA


def has_value(value):
    if pd.isna(value):
        return False
    text = str(value).strip()
    return bool(text) and text.lower() not in {"nan", "none", "<na>"}


def round_to_integer(value):
    value = safe_float(value)
    if pd.isna(value):
        return pd.NA
    return int(round(float(value), 0))


def extract_first(patterns, text):
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            value = match.group(1)
            return value, compact_text(text[max(0, match.start() - 120): match.end() + 180])
    return pd.NA, ""


def extract_last(patterns, text):
    best = None
    best_pattern = ""
    for pattern in patterns:
        matches = list(re.finditer(pattern, text, re.IGNORECASE))
        if matches:
            best = matches[-1]
            best_pattern = pattern
    if not best:
        return pd.NA, ""
    value = best.group(1)
    return value, compact_text(text[max(0, best.start() - 120): best.end() + 180])


def extract_offer_price(text):
    context = find_context(text, ["주당공모가액", "공모가액", "공모가격"], 2200)
    value, source = extract_last(
        [
            r"확정\s*공모\s*가액.{0,120}?([\d,]+)\s*원\s*으로",
            r"확정\s*공모\s*가액\s*인\s*([\d,]+)\s*원",
            r"확정공모가액.{0,120}?([\d,]+)\s*원",
        ],
        text,
    )
    if pd.notna(value):
        return parse_money_number(value), source

    value, source = extract_first(
        [
            r"주당\s*공모\s*가액.{0,120}?([\d,]+)\s*원",
            r"공모\s*가액.{0,120}?([\d,]+)\s*원",
            r"확정\s*공모\s*가.{0,120}?([\d,]+)\s*원",
            r"공모\s*가격.{0,120}?([\d,]+)\s*원",
        ],
        context or text,
    )
    return parse_money_number(value), source


def demand_rows(text):
    """수요예측 표의 마지막 열(합계)과 직전 행의 신청 주식 수를 함께 읽는다."""
    flat = compact_text(text)
    pattern = r"([\d,]+)\s+경쟁[률율]\s*(?:\(?주\s*\d+\))?\s+([\d,.\s:：\-]+)"
    for match in reversed(list(re.finditer(pattern, flat))):
        tokens = re.sub(r"[:：]\s*1\b", "", match[2]).strip().split()
        if len(tokens) < 4 or not re.fullmatch(r"[\d,]+(?:\.\d+)?", tokens[-1]):
            continue
        shares = int(match[1].replace(",", ""))
        if shares >= 1000:
            yield float(tokens[-1].replace(",", "")), shares, flat[match.start()-110:match.end()], flat[match.end():match.end()+18000]


def extract_demand_competition(text):
    for competition, _, source, _ in demand_rows(text):
        return competition, source
    return pd.NA, ""


def numbers_from_line(line):
    values = []
    for token in re.findall(r"[-+]?\d{1,3}(?:,\d{3})+(?:\.\d+)?|[-+]?\d+(?:\.\d+)?", line):
        try:
            values.append(float(token.replace(",", "")))
        except ValueError:
            pass
    return values


def pick_largest_count(line):
    values = [value for value in numbers_from_line(line) if value >= 1]
    return max(values) if values else pd.NA


def aggregate_quantity_from_row(row_text):
    values = numbers_from_line(row_text)
    if len(values) >= 2:
        return values[-2]
    return pd.NA


def extract_lockup_ratio(text):
    # 일부 증권사는 미확약을 맨 앞에 두거나 합계를 별도 표로 이어 쓴다.
    for _, shares, _, body in demand_rows(text):
        body = re.split(r"\(라\)\s*주당|4\.\s*모집 또는 매출절차", body)[0]
        for m in reversed(list(re.finditer(r"미\s*확약\s+([\d,.\s-]+)", body))):
            fields = re.sub(r"\s+\d+\.\s*$", "", m[1]).split()
            tail = body[m.end():m.end()+1800]
            if len(fields) > 1 and tail.startswith(("일", "개월")):
                fields.pop()
                if fields and fields[-1].endswith("."):
                    fields.pop()
            total = re.search(r"(?:합\s*)?계\s+([\d,.\s-]+)", tail)
            if not total or len(fields) < 2:
                continue
            totals = total[1].split()
            share_text = str(shares)
            clean = lambda value: value.replace(",", "")
            if len(totals) >= 3 and clean(totals[-2]) == share_text:
                value = fields[-2]
            elif totals and clean(totals[-1]) == share_text:
                value = fields[-1]
            else:
                split = re.search(r"(?:외국|해외)\s*기관투자자\s+합\s*계.{0,170}?(?:거래실적\s*무|신청가격)\s*(?:건수 수량 신청가격\s*)*([\d,.\s-]+)", tail)
                if not split:
                    continue
                cells = split[1].split()
                if len(cells) < 18 or clean(cells[-2]) != share_text:
                    continue
                first = re.search(r"(?:15일|[136]개월)\s*확약", tail[:total.start()])
                if not first and len(cells) % 9:
                    continue
                value = cells[7 if first else -11]
            if not clean(value).isdigit():
                continue
            uncommitted = int(clean(value))
            if 0 <= uncommitted <= shares:
                return (shares-uncommitted)/shares, shares, uncommitted, f"합계 {shares} / 미확약 {uncommitted} (수요예측 신청수량 대조)"
        break
    return pd.NA, pd.NA, pd.NA, ""


def extract_market_cap(text, offer_price, float_shares=pd.NA, float_ratio=pd.NA):
    offer_price = safe_float(offer_price)
    if pd.isna(offer_price):
        return pd.NA, ""

    flat_text = compact_text(text)
    changed = list(re.finditer(r"상장예정주식수는\s*([\d,]+)주로\s*변경되었습니다", flat_text))
    if changed:
        return int(changed[-1][1].replace(",", "")) * offer_price / 1e8, changed[-1][0]
    share_patterns = [
        r"(?:총\s*)?상장\s*예정\s*(?:주식|증권)\s*(?:총\s*)?수"
        r"(?:\s*\([^)]{0,60}\))?\s*(?:는|은|가|인)?\s*(?:총\s*)?"
        r"([\d,]+)\s*(?:주|DR)",
        r"공모\s*후\s*주식수\s*(?:\([A-Z]\))?\s*(?:는|은)?\s*"
        r"([\d,]+)\s*(?:주|DR)",
    ]
    candidates = {}
    for pattern in share_patterns:
        for match in re.finditer(pattern, flat_text, re.IGNORECASE):
            shares = parse_money_number(match.group(1))
            if pd.isna(shares) or float(shares) < 10_000:
                continue
            candidates.setdefault(float(shares), []).append(match)

    parsed_float_shares = safe_float(float_shares)
    parsed_float_ratio = safe_float(float_ratio)
    if pd.notna(parsed_float_shares):
        candidates = {
            shares: matches
            for shares, matches in candidates.items()
            if shares >= float(parsed_float_shares)
        }

    if candidates:
        expected_total = None
        if (
            pd.notna(parsed_float_shares)
            and pd.notna(parsed_float_ratio)
            and 0 < float(parsed_float_ratio) <= 100
        ):
            expected_total = float(parsed_float_shares) * 100 / float(parsed_float_ratio)

        def candidate_score(item):
            shares, matches = item
            ratio_error = abs(shares - expected_total) / expected_total if expected_total else 0
            return ratio_error, -len(matches), matches[0].start()

        shares, matches = min(candidates.items(), key=candidate_score)
        match = matches[0]
        source = compact_text(flat_text[max(0, match.start() - 120): match.end() + 180])
        return shares * float(offer_price) / 100_000_000, f"{source} * 주당공모가액"

    explicit_match = re.search(
        r"(?:상장\s*(?:후|예정)\s*시가\s*총액|"
        r"(?:확정\s*)?공모가(?:액)?\s*기준\s*시가\s*총액)"
        r"\s*[:：]?\s*([\d,]+(?:\.\d+)?)\s*(억원|백만원)",
        flat_text,
        re.IGNORECASE,
    )
    if explicit_match:
        amount = parse_money_number(explicit_match.group(1))
        if explicit_match.group(2) == "백만원" and pd.notna(amount):
            amount = amount / 100
        source = compact_text(flat_text[max(0, explicit_match.start() - 120): explicit_match.end() + 180])
        return amount, source
    return pd.NA, ""


def extract_float_shares(text):
    context = find_context(text, ["유통가능", "상장직후 유통", "상장 후 유통"], 7000)
    source_text = compact_text(text)

    immediate = list(re.finditer(r"(?:제외한|주식수)\s*([\d,]+)\s*주\s*\(\s*공모 후\s*([\d.]+)\s*%\s*\)는\s*상장\s*직후\s*시장에서\s*유통\s*가능|상장일\s*출회가능\s+([\d,]+)\s+([\d.]+)%", source_text))
    if immediate:
        m = immediate[-1]
        return int((m[1] or m[3]).replace(",", "")), float(m[2] or m[4]), m[0]
    updated = list(re.finditer(r"주식수\s*([\d,]+)\s*주\s*\(\s*([\d.]+)\s*%\s*\)는\s*상장\s*직후\s*시장에서\s*유통가능", source_text))
    if updated:
        return int(updated[-1][1].replace(",", "")), float(updated[-1][2]), updated[-1][0]
    spac = re.search(r"([\d,]+)주\s*중\s*(?:약\s*)?([\d.]+)%에\s*해당하는\s*([\d,]+)주는\s*상장\s*직후\s*유통\s*가능", source_text)
    if spac:
        return int(spac[3].replace(",", "")), float(spac[2]), spac[0]
    direct = list(re.finditer(r"누적\s*비율\s*상장\s*직후\s+([\d,]+)\s+([\d.]+)%?\s+\1\s+\2", source_text))
    if direct:
        match = direct[-1]
        return int(match[1].replace(",", "")), float(match[2]), match[0]
    listing_day_matches = list(
        re.finditer(
            r"(?:상장일|상장\s*직후|상장직후)\s*유통가능\s*"
            r"([\d,]+)\s*(?:주|DR)?\s*([\d.]+)\s*%",
            source_text,
            re.IGNORECASE,
        )
    )
    if listing_day_matches:
        listing_day_row = listing_day_matches[-1]
        source = compact_text(source_text[max(0, listing_day_row.start() - 120): listing_day_row.end() + 180])
        return parse_money_number(listing_day_row.group(1)), parse_money_number(listing_day_row.group(2)), source

    # Some prospectuses state the ratio before the share count. Use the last
    # occurrence so amended documents prefer the corrected/current section.
    ratio_first_matches = list(
        re.finditer(
            r"상장\s*예정\s*(?:주식|증권)\s*수\s*[\d,]+\s*(?:주|DR)?\s*중\s*"
            r"([\d.]+)\s*%\s*에\s*해당하는\s*([\d,]+)\s*(?:주|DR)(?:는|은)?"
            r".{0,100}?상장\s*(?:직후|일)\s*유통가능",
            source_text,
            re.IGNORECASE,
        )
    )
    if ratio_first_matches:
        ratio_first_row = ratio_first_matches[-1]
        source = compact_text(source_text[max(0, ratio_first_row.start() - 120): ratio_first_row.end() + 180])
        return parse_money_number(ratio_first_row.group(2)), parse_money_number(ratio_first_row.group(1)), source

    special_sentence = re.search(
        r"(?:이를\s*제외한|합산하여\s*총|출회가\s*가능한\s*유통가능물량.{0,80}?)\s*([\d,]+)\s*(?:주|DR)\s*\(\s*공모\s*후\s*기준\s*([\d.]+)\s*%\s*\).{0,220}?유통가능",
        source_text,
    )
    if not special_sentence:
        special_sentence = re.search(
            r"유통가능[^.!?\n]{0,220}?([\d,]+)\s*(?:주|DR)\s*\(\s*공모\s*후\s*기준\s*([\d.]+)\s*%\s*\)",
            source_text,
        )
    if not special_sentence and source_text != text:
        source_text = compact_text(text)
        special_sentence = re.search(
            r"(?:이를\s*제외한|합산하여\s*총|출회가\s*가능한\s*유통가능물량.{0,80}?)\s*([\d,]+)\s*(?:주|DR)\s*\(\s*공모\s*후\s*기준\s*([\d.]+)\s*%\s*\).{0,220}?유통가능",
            source_text,
        )
        if not special_sentence:
            special_sentence = re.search(
                r"유통가능[^.!?\n]{0,220}?([\d,]+)\s*(?:주|DR)\s*\(\s*공모\s*후\s*기준\s*([\d.]+)\s*%\s*\)",
                source_text,
            )
    if special_sentence:
        source = compact_text(source_text[max(0, special_sentence.start() - 120): special_sentence.end() + 180])
        return parse_money_number(special_sentence.group(1)), parse_money_number(special_sentence.group(2)), source

    special = re.search(
        r"의무보유\s*수량을\s*제외한\s*주식수\s*([\d,]+)\s*주\s*\(\s*([\d.]+)\s*%\s*\).{0,120}?유통가능",
        source_text,
    )
    if special:
        source = compact_text(source_text[max(0, special.start() - 120): special.end() + 180])
        return parse_money_number(special.group(1)), parse_money_number(special.group(2)), source

    shares, source = extract_first(
        [
            r"유통가능(?:주식수|물량|주식).{0,180}?([\d,]+)\s*(?:주|DR)",
            r"상장\s*(?:직후|후).{0,80}?유통가능.{0,180}?([\d,]+)\s*(?:주|DR)",
        ],
        source_text,
    )
    ratio, ratio_source = extract_first(
        [
            r"유통가능.{0,220}?([\d.]+)\s*%",
            r"상장\s*(?:직후|후).{0,80}?유통가능.{0,220}?([\d.]+)\s*%",
        ],
        context or text,
    )
    source = compact_text(f"{source} {ratio_source}")
    return parse_money_number(shares), parse_money_number(ratio), source


def extract_putback_option(text):
    context = find_context(text, ["환매청구권"], 1800)
    if not context:
        return ""
    if re.search(r"환매청구권.{0,220}부여하지\s*않|환매청구권.{0,220}해당하는\s*사항이\s*존재하지\s*않", context):
        return "무"
    if re.search(r"환매청구권.{0,300}(부여|행사|권리)", context):
        return "유"
    return ""


def extract_underwriter(text):
    context = find_context(text, ["대표주관회사", "인수인", "인수회사"], 3500)
    source_text = context or text
    role_matches = re.findall(
        r"(?:대표\s*주관\s*회사|대표주관회사|공동\s*주관\s*회사|공동주관회사)\s+([가-힣A-Za-z0-9&().㈜]+)",
        source_text,
        re.IGNORECASE,
    )
    if role_matches:
        names = []
        for value in role_matches:
            value = clean_underwriter_name(value)
            if is_valid_underwriter(value) and value not in names:
                names.append(value)
        if names:
            return ", ".join(names)

    value, _ = extract_last(
        [
            r"대표\s*주관\s*회사\s+([가-힣A-Za-z0-9&().㈜\s]+?)(?:\s+보통주|\s+기명식|\s+증권의종류|\s+인수수량|\s+주관|\s+공동|\s|$)",
            r"대표주관회사\s+([가-힣A-Za-z0-9&().㈜\s]+?)(?:\s+보통주|\s+기명식|\s+증권의종류|\s+인수수량|\s|$)",
        ],
        context or text,
    )
    if pd.isna(value):
        return ""
    return clean_underwriter_name(value)


def clean_underwriter_name(value):
    value = compact_text(value)
    value = re.sub(r"㈜|주식회사|\(주\)", "", value)
    value = re.split(r"\s{2,}|[,/]", value)[0]
    value = value.strip(" ,")
    replacements = {
        "케이비증권": "KB증권",
        "KB증권": "KB증권",
        "아이비케이투자증권": "IBK투자증권",
        "IBK투자증권": "IBK투자증권",
    }
    return replacements.get(value, compact_text(value))


def is_valid_underwriter(value):
    value = compact_text(value)
    if not value or value in {"및", "-", "해당사항없음"}:
        return False
    return bool(re.search(r"증권|투자", value))


def parse_prospectus_metrics(text, spac=False):
    offer_price, offer_source = extract_offer_price(text)
    competition, competition_source = extract_demand_competition(text)
    if spac:
        lockup_ratio, lockup_total, lockup_uncommitted, lockup_source = pd.NA, pd.NA, pd.NA, ""
        float_shares, float_ratio, float_source = pd.NA, pd.NA, ""
    else:
        lockup_ratio, lockup_total, lockup_uncommitted, lockup_source = extract_lockup_ratio(text)
        float_shares, float_ratio, float_source = extract_float_shares(text)
    market_cap, market_cap_source = extract_market_cap(text, offer_price, float_shares, float_ratio)
    if "주는 상장 직후 유통" in float_source and has_value(offer_price):
        market_cap = numbers_from_line(float_source)[0] * offer_price / 100_000_000
        market_cap_source = float_source
    underwriter = extract_underwriter(text)
    return {
        "공모가": offer_price,
        "증권사": underwriter,
        "수요예측_경쟁률": competition,
        "의무확약비율_전": lockup_ratio,
        "의무보유확약_계": lockup_total,
        "의무보유확약_미확약": lockup_uncommitted,
        "시가총액_억원": market_cap,
        "유통가능주식수": float_shares,
        "유통가능비율": float_ratio,
        "환매청구권": extract_putback_option(text),
        "공모가_근거": offer_source,
        "수요예측_근거": competition_source,
        "의무확약_근거": lockup_source,
        "시가총액_근거": market_cap_source,
        "유통가능_근거": float_source,
    }


def collect_ipo_watch(run_date, refresh_corp_codes=False):
    candidates = naver_ipo_candidates(run_date)
    general_candidates = [candidate for candidate in candidates if not is_spac_company(candidate["회사"])]
    api_key = load_dart_api_key() if general_candidates else ""
    if general_candidates and not api_key:
        raise RuntimeError("DART API 키가 없습니다. DART_API_KEY 환경변수를 설정하세요.")
    corp_codes = (
        load_corp_codes(api_key, refresh=refresh_corp_codes)
        if general_candidates
        else pd.DataFrame(columns=["corp_code", "corp_name", "stock_code"])
    )
    rows = []
    for candidate in candidates:
        row = {
            "작업일": run_date.isoformat(),
            **candidate,
            "DART회사명": "",
            "접수번호": "",
            "공시일": "",
            "공시명": "",
            "DART_URL": "",
            "오류": "",
        }
        if is_spac_company(candidate["회사"]):
            row["공모가"] = candidate.get("네이버_공모가", pd.NA)
            row["공모가_근거"] = "네이버 금융 IPO 일정"
            if not has_value(row["공모가"]):
                row["오류"] = "네이버 금융에서 공모가를 찾지 못했습니다."
            rows.append(row)
            continue
        try:
            search_start = run_date - timedelta(days=365)
            corp_code, dart_name, filings = resolve_corp_with_prospectus(
                api_key,
                corp_codes,
                candidate["회사"],
                search_start,
                run_date,
                stock_code=candidate.get("네이버_종목코드", ""),
            )
            row["DART회사명"] = dart_name
            row["DART법인코드"] = corp_code
            if not corp_code:
                raise RuntimeError("DART corp_code를 찾지 못했습니다.")
            if not filings:
                raise RuntimeError("최근 1년 투자설명서 공시를 찾지 못했습니다.")

            filing = filings[0]
            row.update(filing)
            text = download_document_text(api_key, filing["접수번호"])
            prospectus_metrics = parse_prospectus_metrics(text)
            fixed = safe_float(candidate.get("네이버_공모가"))
            if pd.notna(fixed) and fixed > 0:
                prospectus_metrics["공모가"] = fixed
                prospectus_metrics["공모가_근거"] = "네이버 금융 확정공모가"
                prospectus_metrics["시가총액_억원"], prospectus_metrics["시가총액_근거"] = extract_market_cap(
                    text, fixed, prospectus_metrics["유통가능주식수"], prospectus_metrics["유통가능비율"])
            if not is_valid_underwriter(prospectus_metrics.get("증권사")) and row.get("증권사"):
                prospectus_metrics["증권사"] = row["증권사"]
            row.update(prospectus_metrics)
            row = apply_issuance_report(api_key, corp_code, row, run_date)
            row = apply_listing_price(row, stock_code_for_corp(corp_codes, corp_code), run_date)
        except Exception as error:
            row["오류"] = str(error)
        rows.append(row)
    return pd.DataFrame(rows, columns=INTERNAL_COLUMNS)


def collect_company_prospectuses(company_names, run_date, search_start, search_end, refresh_corp_codes=False):
    naver_lookup = naver_ipo_lookup(run_date)
    general_companies = [company for company in company_names if not is_spac_company(company)]
    api_key = load_dart_api_key() if general_companies else ""
    if general_companies and not api_key:
        raise RuntimeError("DART API 키가 없습니다. DART_API_KEY 환경변수를 설정하세요.")
    corp_codes = (
        load_corp_codes(api_key, refresh=refresh_corp_codes)
        if general_companies
        else pd.DataFrame(columns=["corp_code", "corp_name", "stock_code"])
    )
    rows = []
    for company_name in company_names:
        company_name = compact_text(company_name)
        naver_info = naver_lookup.get(normalize_name(company_name), {})
        row = {
            "작업일": run_date.isoformat(),
            "회사": company_name,
            "업종": naver_info.get("업종", ""),
            "개인청약_시작일": naver_info.get("개인청약_시작일", ""),
            "상장일": naver_info.get("상장일", ""),
            "네이버_일정열": "회사명 직접입력",
            "네이버_종목코드": naver_info.get("네이버_종목코드", ""),
            "네이버_원자료": naver_info.get("네이버_원자료", ""),
            "증권사": naver_info.get("증권사", ""),
            "일반청약_경쟁률": naver_info.get("일반청약_경쟁률", pd.NA),
            "DART회사명": "",
            "접수번호": "",
            "공시일": "",
            "공시명": "",
            "DART_URL": "",
            "오류": "",
        }
        if is_spac_company(company_name):
            row["공모가"] = naver_info.get("네이버_공모가", pd.NA)
            row["공모가_근거"] = "네이버 금융 IPO 일정"
            if not has_value(row["공모가"]):
                row["오류"] = "네이버 금융에서 공모가를 찾지 못했습니다."
            rows.append(row)
            continue
        try:
            corp_code, dart_name, filings = resolve_corp_with_prospectus(
                api_key,
                corp_codes,
                company_name,
                search_start,
                search_end,
                stock_code=row.get("네이버_종목코드", ""),
            )
            row["DART회사명"] = dart_name
            row["DART법인코드"] = corp_code
            if not corp_code:
                raise RuntimeError("DART corp_code를 찾지 못했습니다.")
            if not filings:
                raise RuntimeError(f"{search_start:%Y-%m-%d}~{search_end:%Y-%m-%d} 투자설명서 공시를 찾지 못했습니다.")

            filing = filings[0]
            row.update(filing)
            text = download_document_text(api_key, filing["접수번호"])
            prospectus_metrics = parse_prospectus_metrics(text)
            if not is_valid_underwriter(prospectus_metrics.get("증권사")) and row.get("증권사"):
                prospectus_metrics["증권사"] = row["증권사"]
            row.update(prospectus_metrics)
            row = apply_issuance_report(api_key, corp_code, row, run_date)
            row = apply_listing_price(row, stock_code_for_corp(corp_codes, corp_code), run_date)
        except Exception as error:
            row["오류"] = str(error)
        rows.append(row)
    return pd.DataFrame(rows, columns=INTERNAL_COLUMNS)


def merge_with_existing(new_df, output_csv):
    if output_csv.exists():
        old_df = pd.read_csv(output_csv, dtype=str).fillna("")
        combined = pd.concat([old_df, new_df.astype(str).fillna("")], ignore_index=True)
    else:
        combined = new_df.astype(str).fillna("")
    key_cols = ["회사", "상장일", "개인청약_시작일", "접수번호"]
    for col in key_cols + INTERNAL_COLUMNS:
        if col not in combined.columns:
            combined[col] = ""
    combined["_dedupe_company"] = combined["회사"].astype(str).str.strip()
    combined["_dedupe_event"] = (
        combined["상장일"].astype(str).str.strip()
        .where(combined["상장일"].astype(str).str.strip().ne(""), combined["개인청약_시작일"].astype(str).str.strip())
        .where(lambda value: value.ne(""), combined["접수번호"].astype(str).str.strip())
    )
    combined["_dedupe_key"] = combined["_dedupe_company"] + "|" + combined["_dedupe_event"]
    combined["_complete_score"] = combined[INTERNAL_COLUMNS].astype(str).apply(lambda row: row.str.strip().ne("").sum(), axis=1)
    combined = (
        combined.sort_values(["_dedupe_key", "_complete_score", "작업일"])
        .drop_duplicates(subset=["_dedupe_key"], keep="last")
        .drop(columns=["_dedupe_company", "_dedupe_event", "_dedupe_key", "_complete_score"])
    )
    return combined[INTERNAL_COLUMNS]


def normalize_ratio_for_excel(value):
    value = safe_float(value)
    if pd.isna(value):
        return pd.NA
    return float(value) / 100 if float(value) > 1 else float(value)


def format_percent(value):
    value = normalize_ratio_for_excel(value)
    if pd.isna(value):
        return ""
    return f"{float(value) * 100:.5f}%" if 0 < value < 0.00005 else f"{float(value) * 100:.2f}%"


def format_return_percent(value):
    value = safe_float(value)
    if pd.isna(value):
        return ""
    return f"{float(value) * 100:.2f}%"


def format_market_cap(value):
    value = round_to_integer(value)
    if pd.isna(value):
        return ""
    return f"{value}억"


def classify_ipo_type(company_name):
    if is_spac_company(company_name):
        return "스펙"
    return "일반"


def stable_result_numbers(df, output_csv=OUTPUT_CSV):
    existing_numbers = {}
    next_number = 0
    if output_csv.exists():
        try:
            old_df = pd.read_csv(output_csv, dtype=str).fillna("")
        except Exception:
            old_df = pd.DataFrame()
        if {"종목", "번호"}.issubset(old_df.columns):
            for _, row in old_df.iterrows():
                company = normalize_name(row.get("종목", ""))
                number = safe_float(row.get("번호", pd.NA))
                if company and pd.notna(number):
                    existing_numbers[company] = int(number)
                    next_number = max(next_number, int(number))

    numbers = []
    for company in df["회사"]:
        company_key = normalize_name(company)
        number = existing_numbers.get(company_key)
        if number is None:
            next_number += 1
            number = next_number
            existing_numbers[company_key] = number
        numbers.append(number)
    return numbers


def subscription_dates(start, end):
    if not has_value(start):
        return ""
    first = str(start).strip()
    if not has_value(end) or first == str(end).strip():
        return first
    last = str(end).strip()
    return first + " ~ " + (last[5:] if first[:5] == last[:5] else last)


def to_excel_shape(df):
    df = without_spac_ratios(df)
    for col in INTERNAL_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    shaped = pd.DataFrame()
    shaped["번호"] = stable_result_numbers(df)
    shaped["구분"] = df["회사"].map(classify_ipo_type)
    shaped["종목"] = df["회사"]
    shaped["업종"] = df["업종"]
    shaped["증권사"] = df["증권사"]
    shaped["청약일"] = [subscription_dates(a, b) for a, b in zip(df["개인청약_시작일"], df["개인청약_종료일"])]
    shaped["상장일"] = df["상장일"]
    shaped["수요예측\n경쟁률"] = df["수요예측_경쟁률"].map(safe_float)
    shaped["일반청약\n경쟁률"] = df["일반청약_경쟁률"].map(safe_float)
    ratios = original_ratios(df)
    for col in LOCKUPS:
        shaped[col] = ratios[col].map(format_lockup)
    shaped["유통주식수 비율"] = df["유통가능비율"].map(format_percent)
    shaped["유통주식 비율(후)"] = df["유통가능비율_후"].map(format_percent)
    shaped["시가총액"] = df["시가총액_억원"].map(format_market_cap)
    shaped["환매청구권"] = df["환매청구권"]
    shaped["공모가"] = df["공모가"].map(round_to_integer)
    shaped["시초가"] = df["시초가"].map(round_to_integer)
    shaped["시초가 수익률"] = df["시초가_수익률"].map(format_return_percent)
    shaped["첫날 종가"] = df["첫날_종가"].map(round_to_integer)
    shaped["종가 수익률"] = df["종가_수익률"].map(format_return_percent)
    shaped["평균 매도가"] = ""
    shaped["수익률"] = ""
    shaped["수익금"] = ""
    shaped["세금 고려"] = ""
    return shaped[EXCEL_COLUMNS]


def normalize_key_value(value):
    if pd.isna(value):
        return ""
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return text.replace(",", "")


def result_row_key(row):
    parts = [normalize_key_value(row.get(col, "")) for col in RESULT_KEY_COLUMNS]
    return "|".join(parts)


def apply_existing_manual_result_values(excel_df, output_csv=OUTPUT_CSV):
    """Keep manually entered sell price/profit when auto collection refreshes rows."""
    if excel_df.empty:
        return excel_df
    manual_rows = {}
    if output_csv.exists():
        try:
            old_df = pd.read_csv(output_csv, dtype=str).fillna("")
        except Exception:
            old_df = pd.DataFrame()
        if not old_df.empty:
            for col in EXCEL_COLUMNS:
                if col not in old_df.columns:
                    old_df[col] = ""
            for _, row in old_df.iterrows():
                values = {
                    col: str(row.get(col, "")).strip()
                    for col in MANUAL_RESULT_COLUMNS
                    if str(row.get(col, "")).strip()
                }
                if values:
                    manual_rows[result_row_key(row)] = values
    if MANUAL_INPUT_CSV.exists():
        try:
            manual_df = pd.read_csv(MANUAL_INPUT_CSV, dtype=str).fillna("")
        except Exception:
            manual_df = pd.DataFrame()
        if not manual_df.empty:
            for col in MANUAL_INPUT_COLUMNS:
                if col not in manual_df.columns:
                    manual_df[col] = ""
            for _, row in manual_df.iterrows():
                values = {
                    col: str(row.get(col, "")).strip()
                    for col in MANUAL_RESULT_COLUMNS
                    if str(row.get(col, "")).strip()
                }
                row_id = str(row.get("_row_id", "")).strip()
                if row_id and values:
                    manual_rows[row_id] = values
                if values:
                    manual_rows[result_row_key(row)] = values
    if not manual_rows:
        return excel_df

    restored = excel_df.copy()
    for idx, row in restored.iterrows():
        values = manual_rows.get(result_row_key(row), {})
        if not values:
            name, day, _, broker = result_row_key(row).split("|")
            matches = [v for key, v in manual_rows.items() if day and key.startswith(f"{name}|{day}|") and key.endswith("|" + broker)]
            if len(matches) == 1:
                values = matches[0]
        for col, value in values.items():
            restored.at[idx, col] = value
    restored = recalculate_manual_return_columns(restored)
    return restored


def recalculate_manual_return_columns(excel_df):
    updated = excel_df.copy()
    if not {"공모가", "평균 매도가", "수익률"}.issubset(updated.columns):
        return updated
    offer = updated["공모가"].map(safe_float)
    avg_sell = updated["평균 매도가"].map(safe_float)
    has_avg = offer.notna() & avg_sell.notna() & offer.ne(0)
    updated.loc[has_avg, "수익률"] = ((avg_sell[has_avg] - offer[has_avg]) / offer[has_avg]).map(format_return_percent)
    return updated


def sync_manual_inputs_from_excel(excel_df):
    if excel_df.empty:
        return
    rows = []
    for _, row in excel_df.iterrows():
        values = {
            col: str(row.get(col, "")).strip()
            for col in MANUAL_RESULT_COLUMNS
            if str(row.get(col, "")).strip()
        }
        if not values:
            continue
        row_id = result_row_key(row)
        if not row_id.strip("|"):
            continue
        rows.append({
            "_row_id": row_id,
            **{col: values.get(col, "") for col in MANUAL_RESULT_COLUMNS},
            **{col: normalize_key_value(row.get(col, "")) for col in RESULT_KEY_COLUMNS},
        })
    if not rows:
        return

    new_manual = pd.DataFrame(rows)
    if MANUAL_INPUT_CSV.exists():
        try:
            old_manual = pd.read_csv(MANUAL_INPUT_CSV, dtype=str).fillna("")
        except Exception:
            old_manual = pd.DataFrame()
    else:
        old_manual = pd.DataFrame()

    combined = pd.concat([old_manual, new_manual], ignore_index=True).fillna("")
    for col in MANUAL_INPUT_COLUMNS:
        if col not in combined.columns:
            combined[col] = ""
    combined = combined[combined["_row_id"].fillna("").astype(str).str.strip().ne("")]
    combined = (
        combined.sort_values("_row_id")
        .drop_duplicates(subset=["_row_id"], keep="last")
    )
    combined[MANUAL_INPUT_COLUMNS].to_csv(
        MANUAL_INPUT_CSV,
        index=False,
        encoding="utf-8-sig",
    )


def save_outputs(df, output_csv=OUTPUT_CSV, output_xlsx=OUTPUT_XLSX, raw_output_csv=RAW_OUTPUT_CSV):
    output_csv.parent.mkdir(parents=True, exist_ok=True)
    for col in INTERNAL_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    raw_df = without_spac_ratios(df[INTERNAL_COLUMNS])
    raw_df.to_csv(raw_output_csv, index=False, encoding="utf-8-sig")
    # 철회·다음 해로 연기된 건은 원자료에 보존하고 집계에서 분리한다.
    active = raw_df["공모상태"].ne("공모철회") & ~(raw_df["공모상태"].eq("증권신고서제출") & raw_df["상장일"].fillna("").eq(""))
    excel_df = to_excel_shape(raw_df.loc[active].reset_index(drop=True))
    excel_df = apply_existing_manual_result_values(excel_df, output_csv)
    for col in ["수요예측_경쟁률", "의무확약비율_전", "일반청약_경쟁률", "의무확약비율_후", "유통가능비율_후"]:
        required = active & ~raw_df["회사"].map(is_spac_company) if col in SPAC_EXCLUDED_FIELDS else active
        missing = raw_df.loc[required & ~raw_df[col].map(has_value), "회사"].tolist()
        if missing:
            print(f"::warning::{col} 미확인 {', '.join(missing)}")
    sync_manual_inputs_from_excel(excel_df)
    excel_df.to_csv(output_csv, index=False, encoding="utf-8-sig")
    with pd.ExcelWriter(output_xlsx, engine="openpyxl") as writer:
        excel_df.to_excel(writer, index=False, sheet_name="IPO자동수집")
        write_lockup_cells(writer.sheets["IPO자동수집"], raw_df.loc[active])


def write_lockup_cells(sheet, raw):
    """엑셀은 원본 비율로 계산하고 셀 서식으로만 작은 수를 구분한다."""
    ratios = original_ratios(raw)
    headers = {cell.value: cell.column for cell in sheet[1]}
    for col in LOCKUPS:
        for i, ratio in enumerate(ratios[col], start=2):
            cell = sheet.cell(i, headers[col])
            cell.value = float(ratio) if pd.notna(ratio) else None
            cell.number_format = '[>=0.0001]0.00%;[>0]"<0.01%";0.00%'


def parse_args():
    parser = argparse.ArgumentParser(description="네이버 IPO 일정과 DART 투자설명서 기반 공모주 핵심지표 자동수집")
    parser.add_argument("--date", default=date.today().isoformat(), help="작업일 YYYY-MM-DD. 기본값은 오늘")
    parser.add_argument("--companies", nargs="*", default=[], help="네이버 일정 대신 회사명을 직접 입력해 투자설명서를 검색합니다.")
    parser.add_argument("--search-start", default="2020-01-01", help="--companies 검색 시작일 YYYY-MM-DD")
    parser.add_argument("--search-end", default=date.today().isoformat(), help="--companies 검색 종료일 YYYY-MM-DD")
    parser.add_argument("--refresh-corp-codes", action="store_true", help="DART corpCode 캐시를 새로 받습니다.")
    parser.add_argument("--no-merge", action="store_true", help="기존 결과와 병합하지 않고 이번 실행 결과만 저장합니다.")
    parser.add_argument("--dry-run", action="store_true", help="파일 저장 없이 결과를 출력합니다.")
    return parser.parse_args()


def main():
    args = parse_args()
    run_date = datetime.strptime(args.date, "%Y-%m-%d").date()
    if args.companies:
        search_start = datetime.strptime(args.search_start, "%Y-%m-%d").date()
        search_end = datetime.strptime(args.search_end, "%Y-%m-%d").date()
        result = collect_company_prospectuses(
            args.companies,
            run_date,
            search_start,
            search_end,
            refresh_corp_codes=args.refresh_corp_codes,
        )
    else:
        result = collect_ipo_watch(run_date, refresh_corp_codes=args.refresh_corp_codes)
    output = result if args.no_merge else merge_with_existing(result, RAW_OUTPUT_CSV)
    output = update_existing_naver_fields(output, run_date)
    output = update_existing_prospectuses(output, run_date, refresh_corp_codes=args.refresh_corp_codes)
    output = update_existing_issuance_reports(output, run_date, refresh_corp_codes=args.refresh_corp_codes)
    output = update_existing_listing_prices(output, run_date, refresh_corp_codes=args.refresh_corp_codes)

    if args.dry_run:
        if output.empty:
            print("내일 개인청약 시작 종목이 없습니다.")
        else:
            print(to_excel_shape(output).to_string(index=False))
        return

    save_outputs(output)
    print(f"저장 완료: {OUTPUT_CSV} ({len(output)}행)")
    print(f"저장 완료: {OUTPUT_XLSX}")


if __name__ == "__main__":
    main()
