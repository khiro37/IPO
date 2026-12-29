from pathlib import Path
import base64
import json
import os
import re
from datetime import date
from urllib.error import HTTPError
from urllib.parse import quote
from urllib.request import Request, urlopen

import altair as alt
import pandas as pd
import streamlit as st
from lockup import LOCKUPS, format_lockup, original_ratios


BASE_DIR = Path(__file__).resolve().parent
HISTORY_FILE = BASE_DIR / "ipo_history.csv"
WATCH_FILE = BASE_DIR / "ipo_watch_results.csv"
WATCH_XLSX_FILE = BASE_DIR / "ipo_watch_results.xlsx"
MANUAL_INPUT_FILE = BASE_DIR / "ipo_manual_inputs.csv"
GITHUB_MANUAL_INPUT_PATH = "ipo_manual_inputs.csv"


st.set_page_config(page_title="공모주 투자 대시보드 (By 워렌넝구)", layout="wide")


WATCH_COLUMNS = [
    "번호",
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
    "종가",
    "종가 수익률",
    "평균 매도가",
    "수익률",
    "수익금",
]
WATCH_AMOUNT_COLUMNS = ["공모가", "시초가", "종가", "평균 매도가", "수익금"]
MANUAL_KEY_COLUMNS = ["종목", "상장일", "공모가", "증권사"]
MANUAL_VALUE_COLUMNS = ["평균 매도가", "수익금"]
MANUAL_INPUT_COLUMNS = ["_row_id", *MANUAL_KEY_COLUMNS, *MANUAL_VALUE_COLUMNS]
WATCH_STATS_COLUMNS = [
    "번호",
    "구분",
    "종목",
    "수요예측\n경쟁률",
    "일반청약\n경쟁률",
    "의무확약비율(전)",
    "의무확약비율(후)",
    "유통주식수 비율",
    "유통주식 비율(후)",
    "시가총액",
    "시초가 수익률",
    "종가 수익률",
    "수익률",
    "수익금",
]
PROTECTED_COLUMNS = ["수익금"]
WATCH_HIGHER_BETTER_COLUMNS = ["수요예측\n경쟁률", "일반청약\n경쟁률", "의무확약비율(전)", "의무확약비율(후)"]
WATCH_LOWER_BETTER_COLUMNS = ["유통주식수 비율", "유통주식 비율(후)"]
WATCH_COMPETITION_COLUMNS = ["수요예측\n경쟁률", "일반청약\n경쟁률"]
WATCH_PERCENT_DISPLAY_COLUMNS = [
    "의무확약비율(전)",
    "의무확약비율(후)",
    "유통주식수 비율",
    "유통주식 비율(후)",
    "시초가 수익률",
    "종가 수익률",
    "수익률",
]


st.markdown(
    """
    <style>
    .blur-value {
        filter: blur(7px);
        user-select: none;
        display: inline-block;
    }
    .protected-metric-label {
        color: #6b7280;
        font-size: 0.9rem;
        margin-bottom: 0.25rem;
    }
    .protected-metric-value {
        font-size: 2.2rem;
        line-height: 1.2;
        font-weight: 500;
    }
    .protected-panel {
        min-height: 330px;
        border: 1px solid #e5e7eb;
        border-radius: 8px;
        display: flex;
        align-items: center;
        justify-content: center;
        color: #6b7280;
        background: #f9fafb;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def to_number(series):
    return pd.to_numeric(series, errors="coerce")


def pct(value, digits=1):
    if pd.isna(value):
        return "-"
    return f"{value * 100:.{digits}f}%"


def money(value, unit="원", digits=0):
    if pd.isna(value):
        return "-"
    return f"{value:,.{digits}f}{unit}"


def admin_password():
    secret_password = ""
    try:
        secret_password = st.secrets.get("IPO_ADMIN_PASSWORD", "")
    except Exception:
        secret_password = ""
    return os.getenv("IPO_ADMIN_PASSWORD") or secret_password or "admin"


def protected_metric_card(label, value, is_admin):
    if is_admin:
        metric_card(label, value)
    else:
        st.markdown(
            f"""
            <div class="protected-metric-label">{label}</div>
            <div class="protected-metric-value"><span class="blur-value">{value}</span></div>
            """,
            unsafe_allow_html=True,
        )


def mask_public_columns(df, columns=PROTECTED_COLUMNS):
    masked = df.copy()
    for col in columns:
        if col in masked.columns:
            masked[col] = "••••"
    return masked


def value_or_blank(value):
    if pd.isna(value):
        return ""
    return value


def rounded_number_or_blank(value):
    if pd.isna(value):
        return ""
    try:
        number = float(value)
    except (TypeError, ValueError):
        return value
    return int(round(number)) if number.is_integer() else round(number, 2)


def parse_number(value):
    if isinstance(value, (int, float)) and pd.notna(value):
        return value
    if pd.isna(value):
        return pd.NA
    text = str(value).strip()
    if not text:
        return pd.NA
    text = re.sub(r"[^0-9.\-]", "", text)
    if not text:
        return pd.NA
    return pd.to_numeric(text, errors="coerce")


def parse_percent_value(value):
    number = parse_number(value)
    if pd.isna(number):
        return pd.NA
    number = float(number)
    return number / 100 if "%" in str(value) or abs(number) > 1 else number


def comma_number_string(value, digits=0):
    number = parse_number(value)
    if pd.isna(number):
        return ""
    return f"{float(number):,.{digits}f}"


def percent_string(value, digits=2):
    if pd.isna(value):
        return ""
    try:
        if digits == 2 and 0 < abs(float(value)) < 0.00005:
            digits = 5
        return f"{float(value) * 100:.{digits}f}%"
    except (TypeError, ValueError):
        return value


def market_cap_string(value):
    if pd.isna(value):
        return ""
    try:
        return f"{round(float(value)):,}억"
    except (TypeError, ValueError):
        return value


def percent_display_from_display_values(values, digits=1):
    numbers = values.map(parse_number).dropna()
    if numbers.empty:
        return ""
    return f"{numbers.mean():.{digits}f}%"


def average_display_number(values, digits=0):
    numbers = values.map(parse_number).dropna()
    if numbers.empty:
        return ""
    return comma_number_string(numbers.mean(), digits=digits)


def sum_display_number(values):
    numbers = values.map(parse_number).dropna()
    if numbers.empty:
        return ""
    return comma_number_string(numbers.sum())


def rows_with_numeric_value(table, column):
    if column not in table.columns:
        return table.iloc[0:0]
    return table[table[column].map(parse_number).notna()]


def build_watch_stats(table, group_label="전체"):
    stats_rows = []
    current_year = date.today().year
    for label, year in [("올해", current_year), ("작년", current_year - 1)]:
        year_table = table[pd.to_numeric(table["_연도"], errors="coerce").eq(year)]
        row = {col: "" for col in WATCH_STATS_COLUMNS}
        row["번호"] = label
        row["구분"] = group_label
        row["종목"] = f"{len(year_table):,}건"
        if not year_table.empty:
            for col in ["수요예측\n경쟁률", "일반청약\n경쟁률"]:
                row[col] = average_display_number(year_table[col], digits=2)
            row["시가총액"] = market_cap_string(year_table["시가총액"].map(parse_number).dropna().mean())
            for col in [
                "의무확약비율(전)",
                "의무확약비율(후)",
                "유통주식수 비율",
                "유통주식 비율(후)",
            ]:
                if col in LOCKUPS:
                    row[col] = format_lockup(pd.to_numeric(year_table[col], errors="coerce").mean())
                else:
                    row[col] = percent_display_from_display_values(year_table[col])
            open_price_table = rows_with_numeric_value(year_table, "시초가")
            close_price_table = rows_with_numeric_value(year_table, "종가")
            avg_sell_price_table = rows_with_numeric_value(year_table, "평균 매도가")
            row["시초가 수익률"] = percent_display_from_display_values(open_price_table["시초가 수익률"])
            row["종가 수익률"] = percent_display_from_display_values(close_price_table["종가 수익률"])
            row["수익률"] = percent_display_from_display_values(avg_sell_price_table["수익률"])
            row["수익금"] = sum_display_number(avg_sell_price_table["수익금"])
        stats_rows.append(row)
    return pd.DataFrame(stats_rows, columns=WATCH_STATS_COLUMNS)


def current_year_watch_averages(table):
    current_year = date.today().year
    current_table = table[pd.to_numeric(table["_연도"], errors="coerce").eq(current_year)]
    averages = {}
    for col in [*WATCH_HIGHER_BETTER_COLUMNS, *WATCH_LOWER_BETTER_COLUMNS]:
        if col in current_table.columns:
            values = current_table[col].map(parse_number).dropna()
            if not values.empty:
                averages[col] = values.mean()
    return averages


def compare_to_average_style(value, average, higher_is_better=True):
    number = parse_number(value)
    if pd.isna(number) or pd.isna(average) or average == 0:
        return ""

    ratio = float(number) / float(average)
    if higher_is_better:
        if ratio >= 1.2:
            return "color: #B91C1C; font-weight: 800;"
        if ratio >= 1.05:
            return "color: #EF4444; font-weight: 600;"
        if ratio <= 0.8:
            return "color: #1D4ED8; font-weight: 800;"
        if ratio <= 0.95:
            return "color: #60A5FA; font-weight: 600;"
    else:
        if ratio <= 0.8:
            return "color: #B91C1C; font-weight: 800;"
        if ratio <= 0.95:
            return "color: #EF4444; font-weight: 600;"
        if ratio >= 1.2:
            return "color: #1D4ED8; font-weight: 800;"
        if ratio >= 1.05:
            return "color: #60A5FA; font-weight: 600;"
    return ""


def market_cap_style(value):
    number = parse_number(value)
    if pd.isna(number):
        return ""
    if number < 1000:
        return "color: #B91C1C; font-weight: 800;"
    if number <= 1500:
        return "color: #EF4444; font-weight: 600;"
    if number > 30000:
        return "color: #1D4ED8; font-weight: 800;"
    if number > 10000:
        return "color: #60A5FA; font-weight: 600;"
    return ""


def style_watch_table(display_table, full_table):
    averages = current_year_watch_averages(full_table)

    def style_cell(value, col):
        if col in WATCH_HIGHER_BETTER_COLUMNS and col in averages:
            return compare_to_average_style(value, averages[col], higher_is_better=True)
        if col in WATCH_LOWER_BETTER_COLUMNS and col in averages:
            return compare_to_average_style(value, averages[col], higher_is_better=False)
        if col == "시가총액":
            return market_cap_style(value)
        return ""

    styles = pd.DataFrame("", index=display_table.index, columns=display_table.columns)
    for col in display_table.columns:
        if col in [*WATCH_HIGHER_BETTER_COLUMNS, *WATCH_LOWER_BETTER_COLUMNS, "시가총액"]:
            styles[col] = display_table[col].map(lambda value, col=col: style_cell(value, col))
    formats = {col: format_lockup for col in LOCKUPS}
    for col in WATCH_LOWER_BETTER_COLUMNS:
        formats[col] = lambda value: "" if pd.isna(value) else f"{value:.2f}%"
    return display_table.style.apply(lambda _: styles, axis=None).format(formats)


def prepare_watch_display_table(table):
    display_table = table.copy()
    if "시가총액" in display_table.columns:
        display_table["시가총액"] = display_table["시가총액"].map(parse_number)
    for col in WATCH_COMPETITION_COLUMNS:
        if col in display_table.columns:
            display_table[col] = display_table[col].map(parse_number)
    for col in WATCH_PERCENT_DISPLAY_COLUMNS:
        if col in display_table.columns:
            display_table[col] = display_table[col].map(parse_number)
    return display_table


def prepare_watch_editor_table(table):
    editor_table = table[MANUAL_INPUT_COLUMNS].copy()
    for col in ["공모가", *MANUAL_VALUE_COLUMNS]:
        editor_table[col] = pd.to_numeric(editor_table[col].map(parse_number), errors="coerce")
    return editor_table


def watch_column_config():
    config = {"_row_id": None, "청약일": st.column_config.TextColumn("청약일", width=157, help="일반투자자 청약 시작일과 종료일")}
    config["시가총액"] = st.column_config.NumberColumn("시가총액", format="%,.0f억")
    for col in WATCH_COMPETITION_COLUMNS:
        config[col] = st.column_config.NumberColumn(col, format="%,.2f")
    for col in WATCH_PERCENT_DISPLAY_COLUMNS:
        if col in LOCKUPS:
            config[col] = st.column_config.NumberColumn(col, help="수량 기준 · 0보다 크고 0.01% 미만이면 <0.01%로 표시")
        elif col in WATCH_LOWER_BETTER_COLUMNS:
            config[col] = st.column_config.NumberColumn(col)
        else:
            config[col] = st.column_config.NumberColumn(col, format="%.2f%%")
    return config


def market_cap_axis_values(max_value):
    if pd.isna(max_value) or max_value <= 0:
        return [0, 1000, 2000, 3000, 4000, 5000, 6000, 7000, 8000, 9000, 10000]

    max_value = min(float(max_value), 1_000_000)
    if max_value <= 10_000:
        max_tick = int(((max_value + 999) // 1000) * 1000)
        return list(range(0, max_tick + 1000, 1000))

    max_tick = int(((max_value + 9999) // 10000) * 10000)
    return [*range(0, 10_001, 1000), *range(20_000, max_tick + 10_000, 10_000)]


MARKET_CAP_COMPRESSION_BASE = 10_000
MARKET_CAP_COMPRESSION_RATIO = 50


def compress_market_cap(value):
    if pd.isna(value):
        return pd.NA
    value = float(value)
    if value <= MARKET_CAP_COMPRESSION_BASE:
        return value
    return MARKET_CAP_COMPRESSION_BASE + ((value - MARKET_CAP_COMPRESSION_BASE) / MARKET_CAP_COMPRESSION_RATIO)


def compressed_market_cap_axis_values(max_value):
    return [compress_market_cap(value) for value in market_cap_axis_values(max_value)]


PERCENT_TABLE_COLUMNS = [
    "밴드상단_초과비율",
    "의무확약비율_전",
    "의무확약비율_후",
    "유통주식수_비율",
    "유통주식_비율_후",
    "시초가_수익률",
    "종가_수익률",
    "수익률",
]


def format_ratio_cell(value, digits=1):
    if pd.isna(value):
        return ""
    try:
        if digits == 2 and 0 < abs(float(value)) < 0.00005:
            digits = 5
        return f"{float(value) * 100:.{digits}f}%"
    except (TypeError, ValueError):
        return value


def display_table(df):
    table = df.copy()
    for col in PERCENT_TABLE_COLUMNS:
        if col in table.columns:
            table[col] = table[col].map(format_ratio_cell)
    return table


def normalize_watch_columns(df):
    table = df.copy()
    if "종가" not in table.columns and "첫날 종가" in table.columns:
        table["종가"] = table["첫날 종가"]
    for col in WATCH_COLUMNS:
        if col not in table.columns:
            table[col] = ""
    return table[WATCH_COLUMNS]


def column_or_blank(df, col):
    if col in df.columns:
        return df[col]
    return pd.Series([""] * len(df), index=df.index)


def history_to_watch_table(df):
    df = apply_spec_normalization(df)
    table = pd.DataFrame(index=df.index)
    table["_연도"] = column_or_blank(df, "연도")
    table["_row_id"] = make_row_id(
        column_or_blank(df, "종목"),
        pd.Series([""] * len(df), index=df.index),
        column_or_blank(df, "공모가"),
        column_or_blank(df, "증권사"),
    )
    table["번호"] = column_or_blank(df, "번호")
    table["종목"] = column_or_blank(df, "종목")
    table["업종"] = column_or_blank(df, "업종")
    spec_mask = is_spec_row(column_or_blank(df, "구분"), table["종목"])
    table.loc[spec_mask, "업종"] = "스펙"
    table["증권사"] = column_or_blank(df, "증권사")
    table["청약일"] = column_or_blank(df, "청약일").fillna("")
    table["상장일"] = column_or_blank(df, "상장일").fillna("")
    table["수요예측\n경쟁률"] = column_or_blank(df, "수요예측_경쟁률").map(rounded_number_or_blank)
    table["일반청약\n경쟁률"] = column_or_blank(df, "일반청약_경쟁률").map(rounded_number_or_blank)
    table[list(LOCKUPS)] = original_ratios(df)
    table["유통주식수 비율"] = column_or_blank(df, "유통주식수_비율").map(percent_string)
    table["유통주식 비율(후)"] = column_or_blank(df, "유통주식_비율_후").map(percent_string)
    table["시가총액"] = column_or_blank(df, "시가총액_억원").map(market_cap_string)
    table["환매청구권"] = column_or_blank(df, "환매청구권").map(value_or_blank)
    table["공모가"] = column_or_blank(df, "공모가").map(rounded_number_or_blank)
    table["시초가"] = column_or_blank(df, "시초가").map(rounded_number_or_blank)
    table["시초가 수익률"] = column_or_blank(df, "시초가_수익률").map(percent_string)
    table["종가"] = column_or_blank(df, "첫날_종가").map(rounded_number_or_blank)
    table["종가 수익률"] = column_or_blank(df, "종가_수익률").map(percent_string)
    table["평균 매도가"] = column_or_blank(df, "평균_매도가").map(rounded_number_or_blank)
    table["수익률"] = column_or_blank(df, "수익률").map(percent_string)
    table["수익금"] = column_or_blank(df, "수익금").map(rounded_number_or_blank)
    return table[["_연도", "_row_id", *WATCH_COLUMNS]]


def watch_file_to_table(df):
    df = apply_spec_normalization(df)
    raw_type = column_or_blank(df, "구분")
    raw_name = column_or_blank(df, "종목")
    table = normalize_watch_columns(df)
    # 결과 CSV의 퍼센트 문자열은 표시 전용이다. 계산은 대응하는 원자료로만 한다.
    raw = pd.read_csv(BASE_DIR / "ipo_watch_raw.csv", dtype=str, keep_default_na=False)
    ratios = original_ratios(raw)
    ratios.index = pd.MultiIndex.from_frame(raw[["회사", "상장일"]])
    keys = pd.MultiIndex.from_frame(table[["종목", "상장일"]].fillna(""))
    matched = ratios[~ratios.index.duplicated(keep="last")].reindex(keys)
    for col in LOCKUPS:
        table[col] = matched[col].to_numpy()
    spec_mask = is_spec_row(raw_type, raw_name)
    table.loc[spec_mask, "업종"] = "스펙"
    table.loc[spec_mask, [*LOCKUPS, *WATCH_LOWER_BETTER_COLUMNS]] = pd.NA
    listed_dates = pd.to_datetime(table["상장일"], errors="coerce")
    table.insert(0, "_연도", listed_dates.dt.year.fillna(date.today().year))
    table.insert(
        1,
        "_row_id",
        make_row_id(table["종목"], table["상장일"], table["공모가"], table["증권사"]),
    )
    table["_complete_score"] = table.astype(str).apply(lambda row: row.str.strip().ne("").sum(), axis=1)
    table = (
        table.sort_values(["_row_id", "_complete_score"])
        .drop_duplicates("_row_id", keep="last")
        .drop(columns=["_complete_score"])
    )
    return table


def merge_watch_and_history(watch_df, history_df):
    history_table = history_to_watch_table(history_df.sort_values(["연도", "번호"], ascending=[False, True]))
    if watch_df is None or watch_df.empty:
        return history_table

    watch_table = watch_file_to_table(watch_df)
    history_number_by_name = (
        history_table[["종목", "번호"]]
        .dropna(subset=["종목"])
        .drop_duplicates("종목", keep="first")
        .set_index("종목")["번호"]
        .to_dict()
    )
    next_number_by_year = {}
    for _, row in history_table.iterrows():
        year = parse_number(row.get("_연도"))
        number = parse_number(row.get("번호"))
        if pd.isna(year) or pd.isna(number):
            continue
        year = int(year)
        next_number_by_year[year] = max(next_number_by_year.get(year, 0), int(number))

    watch_order = watch_table.assign(
        _watch_number=watch_table["번호"].map(parse_number)
    ).sort_values(["_연도", "_watch_number"], na_position="last")
    assigned_numbers = {}
    for index, row in watch_order.iterrows():
        company = row["종목"]
        if company in history_number_by_name:
            assigned_numbers[index] = history_number_by_name[company]
            continue
        year = parse_number(row.get("_연도"))
        year = int(year) if pd.notna(year) else date.today().year
        next_number_by_year[year] = next_number_by_year.get(year, 0) + 1
        assigned_numbers[index] = next_number_by_year[year]
    watch_table["번호"] = watch_table.index.map(assigned_numbers)
    duplicate_names = set(watch_table["종목"].dropna().astype(str))
    history_table = history_table[~history_table["종목"].astype(str).isin(duplicate_names)]
    combined = pd.concat([watch_table, history_table], ignore_index=True)
    for _, year_rows in combined.groupby("_연도", dropna=False):
        ordered_indexes = year_rows.assign(
            _number_order=year_rows["번호"].map(parse_number)
        ).sort_values("_number_order", na_position="last").index
        combined.loc[ordered_indexes, "번호"] = range(1, len(ordered_indexes) + 1)
    return combined


def sort_watch_table(table):
    sorted_table = table.copy()
    sorted_table["_상장일_정렬"] = pd.to_datetime(sorted_table["상장일"], errors="coerce")
    sorted_table["_연도_정렬"] = pd.to_numeric(sorted_table["_연도"], errors="coerce")
    sorted_table["_번호_정렬"] = pd.to_numeric(sorted_table["번호"].map(parse_number), errors="coerce")
    return (
        sorted_table.sort_values(
            ["_상장일_정렬", "_연도_정렬", "_번호_정렬"],
            ascending=[False, False, True],
            na_position="last",
        )
        .drop(columns=["_상장일_정렬", "_연도_정렬", "_번호_정렬"])
        .reset_index(drop=True)
    )


def watch_table_to_history_frame(table):
    source = table.copy().fillna("")
    out = pd.DataFrame(index=source.index)
    listed_dates = pd.to_datetime(column_or_blank(source, "상장일"), errors="coerce")
    out["청약일"] = column_or_blank(source, "청약일")
    out["상장일"] = column_or_blank(source, "상장일")
    out["연도"] = pd.to_numeric(column_or_blank(source, "_연도"), errors="coerce")
    out["연도"] = out["연도"].fillna(listed_dates.dt.year)
    out["번호"] = pd.to_numeric(column_or_blank(source, "번호").map(parse_number), errors="coerce")
    out["구분"] = "일반"
    out["종목"] = column_or_blank(source, "종목").astype(str)
    out["업종"] = column_or_blank(source, "업종").astype(str)
    out.loc[is_spec_row(out["구분"], out["종목"]) | out["업종"].eq("스펙"), "구분"] = "스펙"
    out["증권사"] = column_or_blank(source, "증권사").astype(str).str.strip().replace("", "미기재")
    out["수요예측_경쟁률"] = column_or_blank(source, "수요예측\n경쟁률").map(parse_number)
    out["일반청약_경쟁률"] = column_or_blank(source, "일반청약\n경쟁률").map(parse_number)
    out["의무확약비율_전"] = pd.to_numeric(column_or_blank(source, "의무확약비율(전)"), errors="coerce")
    out["의무확약비율_후"] = pd.to_numeric(column_or_blank(source, "의무확약비율(후)"), errors="coerce")
    out["유통주식수_비율"] = column_or_blank(source, "유통주식수 비율").map(parse_percent_value)
    out["유통주식_비율_후"] = column_or_blank(source, "유통주식 비율(후)").map(parse_percent_value)
    out["시가총액_억원"] = column_or_blank(source, "시가총액").map(parse_number)
    out["환매청구권"] = column_or_blank(source, "환매청구권").astype(str)
    out["공모가"] = column_or_blank(source, "공모가").map(parse_number)
    out["시초가"] = column_or_blank(source, "시초가").map(parse_number)
    out["시초가_수익률"] = column_or_blank(source, "시초가 수익률").map(parse_percent_value)
    out["첫날_종가"] = column_or_blank(source, "종가").map(parse_number)
    out["종가_수익률"] = column_or_blank(source, "종가 수익률").map(parse_percent_value)
    out["평균_매도가"] = column_or_blank(source, "평균 매도가").map(parse_number)
    out["수익률"] = column_or_blank(source, "수익률").map(parse_percent_value)
    out["수익금"] = column_or_blank(source, "수익금").map(parse_number)
    has_avg = out["공모가"].notna() & out["평균_매도가"].notna() & out["공모가"].ne(0)
    out.loc[has_avg, "수익률"] = (out.loc[has_avg, "평균_매도가"] - out.loc[has_avg, "공모가"]) / out.loc[has_avg, "공모가"]
    return out


def is_spec_row(type_series, name_series):
    text = type_series.fillna("").astype(str) + " " + name_series.fillna("").astype(str)
    return text.str.contains("스팩|스펙|spec|spac|히어로|기업인수목적", case=False, regex=True, na=False)


def read_ipo_history():
    history = pd.read_csv(HISTORY_FILE, float_precision="round_trip")
    counts = pd.read_csv(BASE_DIR / "ipo_lockup_counts.csv").set_index("종목", verify_integrity=True)
    evidence = counts.reindex(history["종목"]).set_axis(history.index)
    for col in evidence:
        history[col] = evidence[col].combine_first(column_or_blank(history, col))
    for label, ratios in original_ratios(history).items():
        history[LOCKUPS[label]] = ratios
    return apply_spec_normalization(history)


def apply_spec_normalization(df):
    normalized = df.copy()
    if "종목" in normalized.columns:
        normalized["종목"] = normalized["종목"].replace({"키움히어로2호": "키움히어로스펙2호"})
    if "구분" in normalized.columns and "종목" in normalized.columns:
        spec_mask = is_spec_row(normalized["구분"], normalized["종목"])
        normalized.loc[spec_mask, "구분"] = "스펙"
        excluded = [*LOCKUPS.values(), "유통주식수_비율", "유통주식_비율_후"]
        normalized.loc[spec_mask, normalized.columns.intersection(excluded)] = pd.NA
        if "업종" in normalized.columns:
            normalized.loc[spec_mask, "업종"] = "스펙"
    return normalized


def classify_industry_group(industry):
    text = str(industry or "").strip()
    compact = re.sub(r"\s+", "", text).lower()
    if not compact:
        return ""
    if any(keyword in compact for keyword in ["스팩", "스펙", "spec"]):
        return "스펙"
    if any(keyword in compact for keyword in ["바이오", "제약", "의약", "의료", "진단", "치과", "항암", "유전체", "생명", "cmo", "cro"]):
        return "바이오/헬스케어"
    if any(keyword in compact for keyword in ["반도체", "팹리스", "비메모리", "전력반도체", "oled", "디스플레이"]):
        return "반도체/디스플레이"
    if any(keyword in compact for keyword in ["2차전지", "이차전지", "배터리", "폐배터리", "ess", "전기차"]):
        return "2차전지/전기차"
    if any(keyword in compact for keyword in ["ai", "소프트웨어", "sw", "it", "dx", "데이터", "빅데이터", "플랫폼", "보안", "디지털", "인터넷", "클라우드", "xr", "메타버스"]):
        return "AI/소프트웨어"
    if any(keyword in compact for keyword in ["로봇", "자동화", "스마트팩토리", "모터", "감속기", "라이다", "자율주행"]):
        return "로봇/자동화"
    if any(keyword in compact for keyword in ["게임", "엔터", "콘텐츠", "드라마", "영상", "웹툰", "광고", "미술품", "옥션"]):
        return "콘텐츠/엔터"
    if any(keyword in compact for keyword in ["금융", "은행", "보험", "벤처캐피", "리츠", "페이"]):
        return "금융"
    if any(keyword in compact for keyword in ["조선", "방산", "항공", "우주", "위성", "드론", "케이블"]):
        return "조선/방산/항공"
    if any(keyword in compact for keyword in ["자동차", "모빌리티", "차량", "전장", "렌터", "렌트"]):
        return "자동차/모빌리티"
    if any(keyword in compact for keyword in ["화학", "소재", "플라스틱", "철강", "금속", "복합소재", "화장품소재", "화장품원료", "마감재"]):
        return "소재/화학"
    if any(keyword in compact for keyword in ["기계", "장비", "부품", "모듈", "센서", "검사", "계측", "프린터", "현미경", "필터", "전자부품", "정밀", "유압", "공작", "금형"]):
        return "기계/장비/부품"
    if any(keyword in compact for keyword in ["화장품", "미용", "뷰티", "식품", "맥주", "의류", "봉제", "가구", "유아", "완구", "사료", "마스크", "도매", "서점", "정수기"]):
        return "소비재"
    if any(keyword in compact for keyword in ["에너지", "전력", "가스", "수소", "원자력", "풍력", "신재생", "스마트그리드", "충전", "epc"]):
        return "에너지/전력/인프라"
    if any(keyword in compact for keyword in ["건설", "건자재", "모듈러", "물류", "시스템엔지니어링", "시뮬레이터"]):
        return "산업/인프라"
    return "기타"


def filter_by_industry_group(df, selected_group):
    if selected_group == "전체" or "업종" not in df.columns:
        return df
    if selected_group == "일반":
        return df[df["업종"].ne("스펙")]
    if selected_group == "스펙":
        return df[df["업종"].eq("스펙")]
    return df


def make_row_id(name_series, listed_date_series, offer_price_series, broker_series):
    parts = [
        name_series.fillna("").astype(str).str.strip(),
        listed_date_series.fillna("").astype(str).str.strip(),
        offer_price_series.fillna("").astype(str).str.strip(),
        broker_series.fillna("").astype(str).str.strip(),
    ]
    return parts[0] + "|" + parts[1] + "|" + parts[2] + "|" + parts[3]


def load_manual_inputs():
    if not MANUAL_INPUT_FILE.exists():
        return pd.DataFrame(columns=MANUAL_INPUT_COLUMNS)
    manual = pd.read_csv(MANUAL_INPUT_FILE, dtype=str).fillna("")
    for col in MANUAL_INPUT_COLUMNS:
        if col not in manual.columns:
            manual[col] = ""
    manual = manual[manual["_row_id"].fillna("").astype(str).str.strip().ne("")]
    manual = manual.drop_duplicates("_row_id", keep="last")
    return manual[MANUAL_INPUT_COLUMNS]


def apply_manual_inputs(table):
    manual = load_manual_inputs()
    if manual.empty:
        return table
    merged = table.merge(manual, on="_row_id", how="left", suffixes=("", "_manual"))
    for col in MANUAL_VALUE_COLUMNS:
        manual_col = f"{col}_manual"
        if manual_col in merged.columns:
            has_manual = merged[manual_col].fillna("").astype(str).str.strip() != ""
            merged.loc[has_manual, col] = merged.loc[has_manual, manual_col]
            merged = merged.drop(columns=[manual_col])
    drop_cols = [f"{col}_manual" for col in MANUAL_KEY_COLUMNS if f"{col}_manual" in merged.columns]
    if drop_cols:
        merged = merged.drop(columns=drop_cols)
    return merged


def save_manual_inputs_from_editor(edited_table):
    manual = load_manual_inputs()
    manual = manual[~manual["_row_id"].isin(edited_table["_row_id"])]
    updates = edited_table[MANUAL_INPUT_COLUMNS].copy()
    has_value = (
        updates["평균 매도가"].fillna("").astype(str).str.strip().ne("")
        | updates["수익금"].fillna("").astype(str).str.strip().ne("")
    )
    updates = updates[has_value]
    manual = pd.concat([manual, updates], ignore_index=True)
    manual = manual[manual["_row_id"].fillna("").astype(str).str.strip().ne("")]
    manual = manual.drop_duplicates("_row_id", keep="last")
    manual[MANUAL_INPUT_COLUMNS].to_csv(MANUAL_INPUT_FILE, index=False, encoding="utf-8-sig")
    persist_manual_inputs_to_watch_file(updates)
    return persist_manual_inputs_to_github(MANUAL_INPUT_FILE)


def app_secret(name, default=""):
    try:
        value = st.secrets.get(name, default)
    except Exception:
        value = os.getenv(name, default)
    return str(value).strip() if value is not None else default


def persist_manual_inputs_to_github(path):
    token = (
        app_secret("IPO_GITHUB_TOKEN")
        or app_secret("GITHUB_TOKEN")
        or app_secret("GH_TOKEN")
    )
    if not path.exists():
        return {"ok": False, "message": "수동 입력 파일을 찾지 못했습니다."}
    if not token:
        return {
            "ok": False,
            "message": (
                "GitHub 저장 실패: Streamlit Secrets에 IPO_GITHUB_TOKEN이 없습니다. "
                "GitHub Personal Access Token을 만들고 Streamlit Cloud의 App settings > Secrets에 "
                'IPO_GITHUB_TOKEN = "토큰값" 형태로 추가해야 합니다.'
            ),
        }
    try:
        token.encode("ascii")
    except UnicodeEncodeError:
        return {
            "ok": False,
            "message": (
                "GitHub 저장 실패: IPO_GITHUB_TOKEN에 한글/공백 설명문이 들어가 있습니다. "
                "Streamlit Secrets에는 실제 GitHub 토큰 문자열만 넣어야 합니다. "
                '예: IPO_GITHUB_TOKEN = "github_pat_..." 또는 "ghp_..."'
            ),
        }
    if not (token.startswith("ghp_") or token.startswith("github_pat_")):
        return {
            "ok": False,
            "message": (
                "GitHub 저장 실패: IPO_GITHUB_TOKEN이 GitHub 토큰 형식이 아닙니다. "
                'Streamlit Secrets에 "네 GitHub Personal Access Token" 같은 설명문이 아니라 '
                '실제 토큰값(ghp_... 또는 github_pat_...)을 넣어주세요.'
            ),
        }

    repo = app_secret("IPO_GITHUB_REPO", "khiro37/IPO")
    branch = app_secret("IPO_GITHUB_BRANCH", "main")
    repo_path = app_secret("IPO_MANUAL_INPUT_PATH", GITHUB_MANUAL_INPUT_PATH)
    target_label = f"{repo}/{repo_path} ({branch})"
    encoded_path = "/".join(quote(part) for part in repo_path.split("/"))
    api_url = f"https://api.github.com/repos/{repo}/contents/{encoded_path}"
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "ipo-dashboard",
    }

    sha = None
    try:
        get_request = Request(f"{api_url}?ref={quote(branch)}", headers=headers)
        with urlopen(get_request, timeout=20) as response:
            sha = json.loads(response.read().decode("utf-8")).get("sha")
    except HTTPError as error:
        if error.code != 404:
            return {"ok": False, "message": f"GitHub 파일 조회 실패: {target_label} HTTP {error.code}"}
    except Exception as error:
        return {"ok": False, "message": f"GitHub 파일 조회 실패: {target_label} {error}"}

    content = base64.b64encode(path.read_bytes()).decode("ascii")
    payload = {
        "message": "Update IPO manual inputs",
        "content": content,
        "branch": branch,
    }
    if sha:
        payload["sha"] = sha
    try:
        put_request = Request(
            api_url,
            data=json.dumps(payload).encode("utf-8"),
            headers={**headers, "Content-Type": "application/json"},
            method="PUT",
        )
        with urlopen(put_request, timeout=20):
            return {"ok": True, "message": f"입력값을 저장하고 GitHub에도 반영했습니다. 대상: {target_label}"}
    except HTTPError as error:
        detail = ""
        try:
            detail = error.read().decode("utf-8")
        except Exception:
            detail = str(error)
        return {"ok": False, "message": f"GitHub 저장 실패: {target_label} HTTP {error.code} {detail}"}
    except Exception as error:
        return {"ok": False, "message": f"GitHub 저장 실패: {target_label} {error}"}


def persist_manual_inputs_to_watch_file(updates):
    if updates.empty or not WATCH_FILE.exists():
        return
    try:
        watch = pd.read_csv(WATCH_FILE, dtype=str).fillna("")
    except Exception:
        return
    required = {"종목", "상장일", "공모가", "증권사"}
    if not required.issubset(watch.columns):
        return

    watch["_row_id"] = make_row_id(watch["종목"], watch["상장일"], watch["공모가"], watch["증권사"])
    for col in MANUAL_INPUT_COLUMNS:
        if col not in updates.columns:
            updates[col] = ""
    update_map = updates.set_index("_row_id")[MANUAL_VALUE_COLUMNS].fillna("").astype(str).to_dict("index")
    for idx, row in watch.iterrows():
        values = update_map.get(row["_row_id"])
        if not values:
            continue
        for col in MANUAL_VALUE_COLUMNS:
            value = str(values.get(col, "")).strip()
            if value and value.lower() != "nan":
                watch.at[idx, col] = value

    offer_price = watch["공모가"].map(parse_number)
    avg_price = watch["평균 매도가"].map(parse_number)
    has_avg = offer_price.notna() & avg_price.notna() & offer_price.ne(0)
    watch.loc[has_avg, "수익률"] = ((avg_price[has_avg] - offer_price[has_avg]) / offer_price[has_avg]).map(percent_string)
    watch = watch.drop(columns=["_row_id"])
    watch.to_csv(WATCH_FILE, index=False, encoding="utf-8-sig")
    try:
        with pd.ExcelWriter(WATCH_XLSX_FILE, engine="openpyxl") as writer:
            watch.to_excel(writer, index=False, sheet_name="IPO자동수집")
    except Exception:
        pass


def format_watch_table(table):
    formatted = table.copy()
    for col in WATCH_AMOUNT_COLUMNS:
        if col in formatted.columns:
            formatted[col] = formatted[col].map(comma_number_string)
    offer_price = formatted["공모가"].map(parse_number)
    avg_price = formatted["평균 매도가"].map(parse_number)
    has_avg = offer_price.notna() & avg_price.notna() & offer_price.ne(0)
    formatted.loc[has_avg, "수익률"] = ((avg_price[has_avg] - offer_price[has_avg]) / offer_price[has_avg]).map(percent_string)
    return formatted


def load_history():
    if not HISTORY_FILE.exists():
        st.error("ipo_history.csv가 없습니다. 먼저 `.venv/bin/python ipo/build_ipo_history.py`를 실행하세요.")
        st.stop()
    df = read_ipo_history()
    if "연도" in df.columns:
        df = df[pd.to_numeric(df["연도"], errors="coerce").ne(2020)].copy()
    numeric_cols = [
        "연도",
        "번호",
        "수요예측_경쟁률",
        "밴드상단_초과비율",
        "일반청약_경쟁률",
        "의무확약비율_전",
        "의무확약비율_후",
        "유통주식수_비율",
        "유통주식_비율_후",
        "시가총액_억원",
        "공모가",
        "시초가",
        "시초가_수익률",
        "첫날_종가",
        "종가_수익률",
        "평균_매도가",
        "수익률",
        "수익금",
    ]
    for col in numeric_cols:
        if col in df.columns:
            df[col] = to_number(df[col])
    for col in ["구분", "종목", "업종", "증권사", "환매청구권", "특이점"]:
        if col in df.columns:
            df[col] = df[col].fillna("").astype(str)
    if "구분" in df.columns:
        df["구분"] = df["구분"].str.strip().replace("", "일반")
    if "증권사" in df.columns:
        df["증권사"] = df["증권사"].str.strip().replace("", "미기재")
    if "업종" in df.columns:
        df["업종"] = df["업종"].str.strip()
    df = apply_spec_normalization(df)
    if "업종" in df.columns:
        df["업종그룹"] = df["업종"].map(classify_industry_group)
    if WATCH_FILE.exists():
        try:
            watch_df = pd.read_csv(WATCH_FILE)
        except Exception:
            watch_df = pd.DataFrame()
        if not watch_df.empty:
            merged_table = merge_watch_and_history(watch_df, df).fillna("")
            merged_table = apply_manual_inputs(merged_table)
            df = watch_table_to_history_frame(merged_table)
            df = apply_spec_normalization(df)
            if "업종" in df.columns:
                df["업종"] = df["업종"].fillna("").astype(str).str.strip()
                df["업종그룹"] = df["업종"].map(classify_industry_group)
    return df


def metric_card(label, value, delta=None):
    st.metric(label, value, delta)


def bar_chart(df, x, y, title, color="#2D9CDB", height=330):
    return (
        alt.Chart(df)
        .mark_bar(color=color, opacity=0.82)
        .encode(
            x=alt.X(x, title=""),
            y=alt.Y(y, title=title),
            tooltip=list(df.columns),
        )
        .properties(height=height)
    )


def line_chart(df, x, y, title, color="#EB5757", height=330):
    return (
        alt.Chart(df)
        .mark_line(point=True, color=color, strokeWidth=3)
        .encode(
            x=alt.X(x, title=""),
            y=alt.Y(y, title=title),
            tooltip=list(df.columns),
        )
        .properties(height=height)
    )


def scatter_chart(df, x, y, color_field, x_title, y_title, x_is_percent=False, show_profit=True):
    base = df.dropna(subset=[x, y]).copy()
    lockup_axis = x in LOCKUPS.values()
    if lockup_axis:
        base["확약비율표시"] = base[x].map(format_lockup)
    x_axis = alt.Axis(format=".2%" if lockup_axis else ".1%") if x_is_percent else alt.Axis()
    x_tooltip_format = ".1%" if x_is_percent else ",.2f"
    tooltip = [
        alt.Tooltip("연도:O"),
        alt.Tooltip("종목:N"),
        alt.Tooltip("업종:N"),
        alt.Tooltip("증권사:N"),
        alt.Tooltip("확약비율표시:N", title=x_title) if lockup_axis else alt.Tooltip(f"{x}:Q", title=x_title, format=x_tooltip_format),
        alt.Tooltip(f"{y}:Q", title=y_title, format=".1%"),
    ]
    if show_profit:
        tooltip.append(alt.Tooltip("수익금:Q", title="수익금", format=",.0f"))
    return (
        alt.Chart(base)
        .mark_circle(size=80, opacity=0.72)
        .encode(
            x=alt.X(f"{x}:Q", title=x_title, axis=x_axis),
            y=alt.Y(f"{y}:Q", title=y_title, axis=alt.Axis(format="%")),
            color=alt.Color(f"{color_field}:N", title=color_field),
            tooltip=tooltip,
        )
        .properties(height=390)
    )


RETURN_METRIC_OPTIONS = {
    "시초가 수익률": ("시초가_수익률", "시초가"),
    "종가 수익률": ("종가_수익률", "첫날_종가"),
    "수익률": ("수익률", "평균_매도가"),
}


def build_return_metric_data(df, selected_metrics, required_columns=None):
    required_columns = required_columns or []
    frames = []
    for metric_name in selected_metrics:
        value_col, price_col = RETURN_METRIC_OPTIONS[metric_name]
        if value_col not in df.columns or price_col not in df.columns:
            continue
        metric_df = df.dropna(subset=[*required_columns, value_col, price_col]).copy()
        if metric_df.empty:
            continue
        metric_df["수익률구분"] = metric_name
        metric_df["표시수익률"] = metric_df[value_col]
        frames.append(metric_df)
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True)


def metric_dropdown_selector(label, options, default, key):
    dropdown_options = ["전체", *options]
    selected = st.selectbox(
        label,
        dropdown_options,
        index=dropdown_options.index(default) if default in dropdown_options else 0,
        key=key,
    )
    if selected == "전체":
        return list(options)
    return [selected]


history = load_history()

st.title("공모주 투자 대시보드 (By 워렌넝구)")
st.caption("공모주 청약 지표와 상장 후 수익률을 한눈에 비교하는 투자 기록 대시보드입니다.")
manual_save_status = st.session_state.pop("manual_save_status", None)
if manual_save_status:
    if manual_save_status.get("ok"):
        st.success(manual_save_status.get("message", "입력값을 저장했습니다."))
    else:
        st.warning(manual_save_status.get("message", "입력값 저장 상태를 확인하지 못했습니다."))

with st.sidebar:
    st.header("접속 모드")
    access_mode = st.radio("모드", ["일반", "관리자"], horizontal=True)
    is_admin = False
    if access_mode == "관리자":
        password = st.text_input("관리자 비밀번호", type="password")
        is_admin = password == admin_password()
        if not is_admin:
            st.warning("비밀번호가 맞아야 관리자 데이터가 표시됩니다.")
    st.divider()
    st.header("필터")
    years = sorted(history["연도"].dropna().astype(int).unique().tolist())
    selected_years = st.slider("연도", min_value=min(years), max_value=max(years), value=(min(years), max(years)))
    selected_industry_group = st.selectbox("업종 구분", ["전체", "일반", "스펙"], index=0)
    broker_options = sorted([v for v in history["증권사"].unique() if v])
    selected_brokers = st.multiselect("증권사", broker_options, default=broker_options)

view = history[history["연도"].between(selected_years[0], selected_years[1])].copy()
view = filter_by_industry_group(view, selected_industry_group).copy()
if selected_brokers:
    view = view[view["증권사"].isin(selected_brokers)]

result_view = view[view["수익률"].notna() & view["평균_매도가"].notna()].copy()

total_count = len(view)
profit_count = len(result_view)
avg_return = result_view["수익률"].mean()
win_rate = (result_view["수익률"] > 0).mean() if not result_view.empty else pd.NA
total_profit = result_view["수익금"].sum(min_count=1)

cols = st.columns(4)
with cols[0]:
    metric_card("공모주 수", f"{total_count:,}건")
with cols[1]:
    metric_card("성과 입력 종목", f"{profit_count:,}건")
with cols[2]:
    metric_card("평균 수익률", pct(avg_return, 1))
with cols[3]:
    protected_metric_card("누적 수익금", money(total_profit, "원", 0), is_admin)

tab_overview, tab_factor, tab_watch = st.tabs(
    ["성과 요약", "투자 지표", "공모주 청약 지표"]
)

with tab_overview:
    yearly = (
        result_view.groupby("연도", as_index=False)
        .agg(
            종목수=("종목", "count"),
            평균수익률=("수익률", "mean"),
            승률=("수익률", lambda s: (s > 0).mean()),
            수익금=("수익금", "sum"),
            평균수요예측=("수요예측_경쟁률", "mean"),
            평균일반청약=("일반청약_경쟁률", "mean"),
        )
        .sort_values("연도")
    )
    yearly["평균수익률_pct"] = yearly["평균수익률"] * 100
    yearly["승률_pct"] = yearly["승률"] * 100
    yearly["누적수익금"] = yearly["수익금"].cumsum()
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("연도별 평균 수익률")
        yearly_return_tooltip = [
            alt.Tooltip("연도:O"),
            alt.Tooltip("종목수:Q", title="종목 수"),
            alt.Tooltip("평균수익률_pct:Q", title="평균 수익률(%)", format=".0f"),
        ]
        if is_admin:
            yearly_return_tooltip.append(alt.Tooltip("수익금:Q", title="수익금", format=",.0f"))
        st.altair_chart(
            alt.Chart(yearly)
            .mark_line(point=True, color="#EB5757", strokeWidth=3)
            .encode(
                x=alt.X("연도:O", title=""),
                y=alt.Y(
                    "평균수익률_pct:Q",
                    title="평균 수익률(%)",
                    axis=alt.Axis(labelExpr="format(datum.value, '.0f') + '%'"),
                ),
                tooltip=yearly_return_tooltip,
            )
            .properties(height=330),
            width="stretch",
        )
    with c2:
        st.subheader("연도별 수익금")
        if is_admin:
            profit_bar = (
                alt.Chart(yearly)
                .mark_bar(color="#27AE60", opacity=0.78)
                .encode(
                    x=alt.X("연도:O", title=""),
                    y=alt.Y("수익금:Q", title="수익금(원)", axis=alt.Axis(format=",.0f")),
                    tooltip=[
                        alt.Tooltip("연도:O"),
                        alt.Tooltip("수익금:Q", title="연도별 수익금", format=",.0f"),
                        alt.Tooltip("누적수익금:Q", title="누적 수익금", format=",.0f"),
                    ],
                )
            )
            cumulative_line = (
                alt.Chart(yearly)
                .mark_line(point=True, color="#F2994A", strokeWidth=3)
                .encode(
                    x=alt.X("연도:O", title=""),
                    y=alt.Y(
                        "누적수익금:Q",
                        title="누적 수익금(원)",
                        axis=alt.Axis(format=",.0f", orient="right"),
                    ),
                    tooltip=[
                        alt.Tooltip("연도:O"),
                        alt.Tooltip("누적수익금:Q", title="누적 수익금", format=",.0f"),
                    ],
                )
            )
            st.altair_chart(
                (profit_bar + cumulative_line).resolve_scale(y="independent").properties(height=330),
                width="stretch",
            )
        else:
            st.markdown(
                '<div class="protected-panel"><span class="blur-value">관리자 전용 수익금 차트</span></div>',
                unsafe_allow_html=True,
            )

    c3, c4 = st.columns(2)
    with c3:
        st.subheader("수익률 분포")
        st.altair_chart(
            alt.Chart(result_view.dropna(subset=["수익률"]))
            .mark_bar(color="#56CCF2", opacity=0.82)
            .encode(
                x=alt.X("수익률:Q", bin=alt.Bin(maxbins=24), title="수익률", axis=alt.Axis(format="%")),
                y=alt.Y("count():Q", title="종목 수"),
                tooltip=[alt.Tooltip("count():Q", title="종목 수")],
            )
            .properties(height=320),
            width="stretch",
        )
    with c4:
        st.subheader("연도별 승률")
        st.altair_chart(
            alt.Chart(yearly)
            .mark_line(point=True, color="#9B51E0", strokeWidth=3)
            .encode(
                x=alt.X("연도:O", title=""),
                y=alt.Y(
                    "승률_pct:Q",
                    title="승률(%)",
                    axis=alt.Axis(labelExpr="format(datum.value, '.0f') + '%'"),
                    scale=alt.Scale(zero=False),
                ),
                tooltip=[
                    alt.Tooltip("연도:O"),
                    alt.Tooltip("종목수:Q", title="종목 수"),
                    alt.Tooltip("승률_pct:Q", title="승률(%)", format=".0f"),
                ],
            )
            .properties(height=320),
            width="stretch",
        )

with tab_factor:
    factor_years = sorted(view["연도"].dropna().astype(int).unique().tolist())
    if factor_years:
        selected_factor_year = st.selectbox(
            "투자지표 연도",
            ["전체", *sorted(factor_years, reverse=True)],
            key="factor_year",
        )
        factor_view = view.copy() if selected_factor_year == "전체" else view[view["연도"].eq(selected_factor_year)].copy()
    else:
        factor_view = view.copy()

    st.subheader("수요예측 경쟁률과 수익률")
    selected_return_metrics = metric_dropdown_selector(
        "표시할 수익률",
        list(RETURN_METRIC_OPTIONS.keys()),
        "전체",
        "return_metric_selector",
    )
    return_metric_data = build_return_metric_data(
        factor_view,
        selected_return_metrics,
        required_columns=["수요예측_경쟁률"],
    )
    if return_metric_data.empty:
        st.info("선택한 수익률을 표시할 수 있는 가격 데이터가 없습니다.")
    else:
        st.altair_chart(
            alt.Chart(return_metric_data)
            .mark_circle(size=78, opacity=0.72)
            .encode(
                x=alt.X("수요예측_경쟁률:Q", title="수요예측 경쟁률"),
                y=alt.Y("표시수익률:Q", title="수익률", axis=alt.Axis(format="%")),
                color=alt.Color(
                    "수익률구분:N",
                    title="수익률 구분",
                    scale=alt.Scale(
                        domain=["시초가 수익률", "종가 수익률", "수익률"],
                        range=["#2F80ED", "#F2994A", "#EB5757"],
                    ),
                ),
                tooltip=[
                    alt.Tooltip("연도:O"),
                    alt.Tooltip("종목:N"),
                    alt.Tooltip("업종:N"),
                    alt.Tooltip("증권사:N"),
                    alt.Tooltip("수익률구분:N", title="수익률 구분"),
                    alt.Tooltip("수요예측_경쟁률:Q", title="수요예측 경쟁률", format=",.2f"),
                    alt.Tooltip("표시수익률:Q", title="수익률", format=".1%"),
                    alt.Tooltip("시초가:Q", title="시초가", format=",.0f"),
                    alt.Tooltip("첫날_종가:Q", title="첫날 종가", format=",.0f"),
                    alt.Tooltip("평균_매도가:Q", title="평균 매도가", format=",.0f"),
                ],
            )
            .properties(height=430),
            width="stretch",
        )

    c1, c2 = st.columns(2)
    with c1:
        st.subheader("의무확약비율(후)과 수익률")
        st.altair_chart(
            scatter_chart(
                factor_view.dropna(subset=["평균_매도가"]),
                "의무확약비율_후",
                "수익률",
                "구분",
                "의무확약비율(후)",
                "수익률",
                x_is_percent=True,
                show_profit=is_admin,
            ),
            width="stretch",
        )
    with c2:
        st.subheader("유통주식수 비율과 수익률")
        st.altair_chart(
            scatter_chart(
                factor_view.dropna(subset=["평균_매도가"]),
                "유통주식수_비율",
                "수익률",
                "구분",
                "유통주식수 비율",
                "수익률",
                x_is_percent=True,
                show_profit=is_admin,
            ),
            width="stretch",
        )

    st.subheader("상장일 기준 시가총액과 수익률")
    market_cap_metric_data = build_return_metric_data(
        factor_view,
        selected_return_metrics,
        required_columns=["시가총액_억원"],
    )
    if market_cap_metric_data.empty:
        st.info("시가총액과 선택한 수익률을 함께 표시할 수 있는 데이터가 없습니다.")
    else:
        market_cap_metric_data = market_cap_metric_data.copy()
        market_cap_metric_data["시가총액_압축축"] = market_cap_metric_data["시가총액_억원"].map(compress_market_cap)
        market_cap_ticks = compressed_market_cap_axis_values(market_cap_metric_data["시가총액_억원"].max())
        market_cap_tooltip = [
            alt.Tooltip("연도:O"),
            alt.Tooltip("종목:N"),
            alt.Tooltip("업종:N"),
            alt.Tooltip("증권사:N"),
            alt.Tooltip("수익률구분:N", title="수익률 구분"),
            alt.Tooltip("시가총액_억원:Q", title="상장일 기준 시가총액(억원)", format=",.0f"),
            alt.Tooltip("표시수익률:Q", title="수익률", format=".1%"),
        ]
        if is_admin:
            market_cap_tooltip.append(alt.Tooltip("수익금:Q", title="수익금", format=",.0f"))
        st.altair_chart(
            alt.Chart(market_cap_metric_data)
            .mark_circle(size=78, opacity=0.72)
            .encode(
                x=alt.X(
                    "시가총액_압축축:Q",
                    title="상장일 기준 시가총액: 0~1조 확대, 1조 초과 압축",
                    axis=alt.Axis(
                        values=market_cap_ticks,
                        labelExpr=(
                            "datum.value >= 10000 ? "
                            "format(((datum.value - 10000) * 50 + 10000) / 10000, '.0f') + '조' : "
                            "format(datum.value, ',.0f') + '억'"
                        ),
                    ),
                    scale=alt.Scale(zero=True),
                ),
                y=alt.Y("표시수익률:Q", title="수익률", axis=alt.Axis(format="%")),
                color=alt.Color(
                    "수익률구분:N",
                    title="수익률 구분",
                    scale=alt.Scale(
                        domain=["시초가 수익률", "종가 수익률", "수익률"],
                        range=["#2F80ED", "#F2994A", "#EB5757"],
                    ),
                ),
                tooltip=market_cap_tooltip,
            )
            .properties(height=430),
            width="stretch",
        )
        st.caption("시가총액 1조원 초과 구간은 차트 가독성을 위해 압축해서 표시합니다.")

    st.subheader("업종그룹별 평균 수익률")
    selected_industry_metrics = metric_dropdown_selector(
        "업종별 수익률 기준",
        list(RETURN_METRIC_OPTIONS.keys()),
        "수익률",
        "industry_return_metric_selector",
    )
    industry_metric_data = build_return_metric_data(factor_view, selected_industry_metrics)
    if not industry_metric_data.empty:
        industry_metric_data = industry_metric_data[
            industry_metric_data["업종그룹"].fillna("").astype(str).str.strip().ne("")
            & industry_metric_data["업종그룹"].fillna("").astype(str).str.strip().ne("미기재")
        ].copy()
    if industry_metric_data.empty:
        st.info("선택한 수익률을 집계할 수 있는 가격 데이터가 없습니다.")
    else:
        industry = (
            industry_metric_data.groupby(["업종그룹", "수익률구분"], as_index=False)
            .agg(
                종목수=("종목", "count"),
                세부업종수=("업종", "nunique"),
                평균수익률=("표시수익률", "mean"),
                수익금=("수익금", "sum"),
            )
        )
        industry_tooltip = [
            alt.Tooltip("업종그룹:N", title="업종그룹"),
            alt.Tooltip("수익률구분:N", title="수익률 구분"),
            alt.Tooltip("종목수:Q"),
            alt.Tooltip("세부업종수:Q", title="세부 업종 수"),
            alt.Tooltip("평균수익률:Q", title="평균 수익률", format=".1%"),
        ]
        if is_admin:
            industry_tooltip.append(alt.Tooltip("수익금:Q", format=",.0f"))
        st.altair_chart(
            alt.Chart(industry)
            .mark_bar(opacity=0.82)
            .encode(
                x=alt.X("평균수익률:Q", title="평균 수익률", axis=alt.Axis(format="%")),
                y=alt.Y("업종그룹:N", sort=alt.SortField("평균수익률", order="descending"), title=""),
                color=alt.Color(
                    "수익률구분:N",
                    title="수익률 구분",
                    scale=alt.Scale(
                        domain=["시초가 수익률", "종가 수익률", "수익률"],
                        range=["#2F80ED", "#F2994A", "#EB5757"],
                    ),
                ),
                tooltip=industry_tooltip,
            )
            .properties(height=max(460, industry["업종그룹"].nunique() * 34)),
            width="stretch",
        )

with tab_watch:
    st.subheader("공모주 청약 지표")
    watch_df = pd.read_csv(WATCH_FILE) if WATCH_FILE.exists() else pd.DataFrame()
    watch_table = merge_watch_and_history(watch_df, read_ipo_history()).fillna("")
    watch_table = apply_manual_inputs(watch_table)
    watch_table = format_watch_table(watch_table)
    watch_table = filter_by_industry_group(watch_table, selected_industry_group).copy()
    watch_table_for_style = watch_table.copy()
    watch_stats = build_watch_stats(watch_table, selected_industry_group).astype(str)
    watch_years = sorted(
        pd.to_numeric(watch_table["_연도"], errors="coerce").dropna().astype(int).unique().tolist(),
        reverse=True,
    )
    watch_year_options = ["전체", *watch_years]
    default_watch_index = watch_year_options.index(date.today().year) if date.today().year in watch_year_options else 0
    selected_watch_year = st.selectbox("연도", watch_year_options, index=default_watch_index, key="watch_year")
    if selected_watch_year != "전체":
        watch_table = watch_table[pd.to_numeric(watch_table["_연도"], errors="coerce").eq(selected_watch_year)]
    watch_table = sort_watch_table(watch_table)
    watch_editor_table = prepare_watch_editor_table(watch_table)
    watch_table = prepare_watch_display_table(watch_table[["_row_id", *WATCH_COLUMNS]])
    st.caption("의무확약비율은 수요예측 신청 수량(전)과 기관 배정 수량(후)을 기준으로 합니다. 확약이 없으면 0.00%, 0% 초과 0.01% 미만은 <0.01%로 표시합니다.")
    watch_stats_display = watch_stats if is_admin else mask_public_columns(watch_stats, ["수익금"])
    st.dataframe(watch_stats_display, width="stretch", hide_index=True, placeholder=" ")
    visible_watch_table = (watch_table if is_admin else mask_public_columns(watch_table)).copy()
    def collection_status(row):
        listed = pd.to_datetime(row.get("상장일"), errors="coerce")
        today = pd.Timestamp.now(tz="Asia/Seoul").tz_localize(None).normalize()
        if pd.notna(listed) and listed > today:
            return "상장 예정"
        if pd.notna(listed) and listed == today:
            return "상장 당일"
        required = WATCH_COMPETITION_COLUMNS if row.get("업종") == "스펙" else [*WATCH_COMPETITION_COLUMNS, *LOCKUPS]
        if any(pd.isna(row.get(col)) for col in required):
            return "일부 미확인"
        return "청약 지표 확인"
    visible_watch_table.insert(len(visible_watch_table.columns), "수집 상태", watch_table.apply(collection_status, axis=1))
    st.caption("상장일 시세는 다음 날부터 반영합니다. 스팩은 확약·유통 비율을 비우고 해당 평균과 차트에서 제외합니다. 미확인 값은 평균에서 제외하며, 매도가와 수익금은 직접 입력한 기록입니다.")
    st.dataframe(
        style_watch_table(visible_watch_table, watch_table_for_style),
        width="stretch",
        hide_index=True,
        column_config=watch_column_config(),
        placeholder=" ",
    )
    if is_admin:
        with st.expander("평균 매도가/수익금 입력"):
            edited_watch_table = st.data_editor(
                watch_editor_table,
                width="stretch",
                hide_index=True,
                disabled=["종목", "상장일", "공모가"],
                column_config={
                    "_row_id": None,
                    "증권사": None,
                    "공모가": st.column_config.NumberColumn("공모가", format="%,.0f"),
                    "평균 매도가": st.column_config.NumberColumn("평균 매도가", format="%,.0f"),
                    "수익금": st.column_config.NumberColumn("수익금", format="%,.0f"),
                },
                num_rows="fixed",
                key="watch_manual_input_editor",
            )
            if st.button("평균 매도가/수익금 저장"):
                save_status = save_manual_inputs_from_editor(edited_watch_table)
                if save_status.get("ok"):
                    st.session_state["manual_save_status"] = save_status
                else:
                    st.session_state["manual_save_status"] = {
                        "ok": False,
                        "message": (
                            "입력값은 현재 실행 중인 앱에는 저장했지만, GitHub 영구 저장은 실패했습니다.\n\n"
                            + save_status.get("message", "원인을 알 수 없습니다.")
                        ),
                    }
                if save_status.get("ok"):
                    st.success(save_status.get("message", "입력값을 저장하고 GitHub에도 반영했습니다."))
                else:
                    st.warning(
                        "입력값은 현재 실행 중인 앱에는 저장했지만, GitHub 영구 저장은 실패했습니다.\n\n"
                        + save_status.get("message", "원인을 알 수 없습니다.")
                    )
                st.rerun()
