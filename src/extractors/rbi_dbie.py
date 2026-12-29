"""
India Macro Pulse — Wave 2 Extractor: RBI Monthly Bulletin & Current Statistics (DBIE Primary Excel)
Primary Source: Reserve Bank of India (https://www.rbi.org.in/Scripts/BS_ViewBulletin.aspx)
Extracts official unblocked RBI Excel workbooks:
  - Table 4A: RBI Net FX Forward Book (Total & maturity buckets, US$ Mn)
  - Table 6:  Money Stock Measures (Currency with Public, Demand Deposits, Time Deposits, M1, M3)
  - Table 11: Reserve Money (M0) & Currency in Circulation (CIC)
  - Table 15: Sectoral Deployment of Gross Bank Credit (Non-food, Industry, MSME, Services, NBFCs, Personal)
  - Table 33: Weekly Foreign Exchange Reserves (Total, FCA, Gold, SDRs in US$ Mn)
  - Table 37: 40-Currency Trade-Weighted & Export-Weighted NEER / REER (Base 2015-16=100)
  - Table 40: Quarterly Overall Balance of Payments (Current Account Balance, Services Exports/Net, US$ Mn)
"""

from __future__ import annotations

import datetime as dt
import io
import logging
import re
import time
from typing import Any

import openpyxl
from lxml import html as lhtml

from src.extractors.base import (
    ExtractorBundle,
    ObservationRecord,
    PartialExtractionError,
    build_session,
    fetch_with_retry,
)

logger = logging.getLogger(__name__)

RBI_BULLETIN_URL = "https://www.rbi.org.in/Scripts/BS_ViewBulletin.aspx"
RBI_OBICUS_INDEX_URL = (
    "https://www.rbi.org.in/Scripts/QuarterlyPublications.aspx"
    "?head=Quarterly%20Order%20Books,%20Inventories%20and%20Capacity%20Utilisation%20Survey"
)
RBI_UCCS_INDEX_URL = (
    "https://www.rbi.org.in/Scripts/BimonthlyPublications.aspx"
    "?head=Urban%20Consumer%20Confidence%20Survey%20-%20Bi-monthly"
)
RBI_SPF_INDEX_URL = (
    "https://www.rbi.org.in/Scripts/BimonthlyPublications.aspx"
    "?head=Survey%20of%20Professional%20Forecasters%20-%20Bi-monthly"
)
RBI_ECB_INDEX_URL = "https://www.rbi.org.in/Scripts/ECBView.aspx"
FRED_INDIA_POLICY_RATE_URL = "https://fred.stlouisfed.org/graph/fredgraph.csv?id=IRSTCI01INM156N"


def _parse_float(val: Any) -> float | None:
    if val is None:
        return None
    s = str(val).replace(",", "").strip()
    if not s or s.lower() in {"-", "na", "n/a", "nil", ".."}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _month_end(year: int, month: int) -> dt.date:
    if month == 12:
        return dt.date(year, 12, 31)
    return dt.date(year, month + 1, 1) - dt.timedelta(days=1)


def _find_table_url(bulletin_html: str, table_prefix: str) -> str:
    pat = rf"https?://rbidocs\.rbi\.org\.in/rdocs/Bulletin/DOCs/{re.escape(table_prefix)}T_[^\s\"'<>]+\.xlsx"
    m = re.search(pat, bulletin_html, re.I)
    if not m:
        raise ValueError(f"RBI Bulletin Table {table_prefix} XLSX link not found")
    return m.group(0)


def _has_bulletin_xlsx_tables(bulletin_html: str) -> bool:
    return bool(
        re.search(
            r"https?://rbidocs\.rbi\.org\.in/rdocs/Bulletin/DOCs/\d+[A-Z]?T_[^\s\"'<>]+\.xlsx",
            bulletin_html,
            re.I,
        )
    )


def _resolve_latest_bulletin_html(session: Any, base_html: str) -> tuple[str, int, int]:
    """
    Return (html, year, month) for the most recent RBI Bulletin issue that contains
    Current Statistics XLSX tables. When the newest monthly bulletin is posted with
    only its PDF before Excel tables are uploaded, walks back up to 3 months.
    """
    today = dt.date.today()
    yr, mo = today.year, today.month
    if _has_bulletin_xlsx_tables(base_html):
        return base_html, yr, mo

    for _ in range(3):
        mo -= 1
        if mo == 0:
            mo = 12
            yr -= 1
        try:
            cand_html = _fetch_rbi_bulletin_month_html(session, base_html, yr, mo)
            if _has_bulletin_xlsx_tables(cand_html):
                logger.info(
                    "RBI Bulletin latest page has no Current Statistics XLSX tables yet; using %04d-%02d issue",
                    yr,
                    mo,
                )
                return cand_html, yr, mo
        except Exception as exc:
            logger.warning("RBI Bulletin fallback %04d-%02d failed: %s", yr, mo, exc)
    return base_html, today.year, today.month


def _load_rows(raw_bytes: bytes) -> list[tuple[Any, ...]]:
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        return list(ws.iter_rows(values_only=True))
    finally:
        wb.close()


def _detect_latest_month_date(rows: list[tuple[Any, ...]]) -> dt.date:
    header_text = " ".join(str(c) for r in rows[:7] for c in r if c is not None)
    m_full = re.search(r"As on\s+([A-Za-z]+\s+\d{1,2},\s*20\d{2})", header_text, re.I)
    if m_full:
        try:
            return dt.datetime.strptime(m_full.group(1).replace("  ", " "), "%B %d, %Y").date()
        except ValueError:
            pass
    max_yr = dt.date.today().year
    yrs = [int(y) for y in re.findall(r"\b(20\d{2})\b", header_text) if 1990 <= int(y) <= max_yr]
    mons = re.findall(r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\.?\b", header_text)
    if yrs and mons:
        try:
            d = dt.datetime.strptime(f"{mons[-1]} {max(yrs)}", "%b %Y").date()
            cand = _month_end(d.year, d.month)
            if cand <= dt.date.today():
                return cand
        except ValueError:
            pass
    return dt.date.today().replace(day=1) - dt.timedelta(days=1)


def _extract_t4a_forwards(session: Any, html: str) -> ExtractorBundle:
    url = _find_table_url(html, "4A")
    resp = fetch_with_retry(url, session=session, timeout=30)
    rows = _load_rows(resp.content)
    obs_date = _detect_latest_month_date(rows)

    records: list[ObservationRecord] = []
    for row in rows:
        lbl = next((str(c).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        if lbl.startswith("total"):
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if len(nums) >= 3:
                records.append({"series_id": "RBI_NET_FX_FORWARD_BOOK", "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                records.append({"series_id": "RBI_FX_FORWARD_LONG_USD_MN", "obs_date": obs_date, "value": nums[-3], "base_year": "NA"})
                records.append({"series_id": "RBI_FX_FORWARD_SHORT_USD_MN", "obs_date": obs_date, "value": nums[-2], "base_year": "NA"})
            break

    if not records:
        raise ValueError("RBI Table 4A (Forward Book) parsed zero rows")
    return {
        "filename": f"rbi_t4a_forwards_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": url,
    }


def _extract_t6_money_stock(session: Any, html: str) -> ExtractorBundle:
    url = _find_table_url(html, "6")
    resp = fetch_with_retry(url, session=session, timeout=30)
    rows = _load_rows(resp.content)
    obs_date = _detect_latest_month_date(rows)

    targets = [
        ("1. currency with the public", "RBI_CURRENCY_WITH_PUBLIC_CR"),
        ("2.1 demand deposits", "RBI_DEMAND_DEPOSITS_CR"),
        ("time deposits with banks", "RBI_TIME_DEPOSITS_CR"),
        ("3. m1", "RBI_M1_MONEY_SUPPLY"),
        ("7. m3", "RBI_M3_MONEY_SUPPLY"),
    ]
    records: list[ObservationRecord] = []
    seen: set[str] = set()
    # Table 6 cols: [Mar31, PrevYrSep19, Aug31, Sep15, Sep30]
    col_dates = [
        dt.date(obs_date.year - 1, obs_date.month, min(19, obs_date.day)),
        _month_end(obs_date.year if obs_date.month > 1 else obs_date.year - 1, obs_date.month - 1 if obs_date.month > 1 else 12),
        dt.date(obs_date.year, obs_date.month, 15),
        obs_date,
    ]
    for row in rows:
        lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        for prefix, s_id in targets:
            if (lbl.startswith(prefix) or (prefix == "time deposits with banks" and prefix in lbl)) and s_id not in seen:
                nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
                if len(nums) >= 5:
                    for d_pt, val in zip(col_dates, nums[-4:]):
                        records.append({"series_id": s_id, "obs_date": d_pt, "value": val, "base_year": "NA"})
                    seen.add(s_id)
                    if s_id == "RBI_M1_MONEY_SUPPLY" and nums[1] > 0:
                        yoy = round(((nums[-1] / nums[1]) - 1.0) * 100.0, 3)
                        records.append({"series_id": "RBI_M1_YOY", "obs_date": obs_date, "value": yoy, "base_year": "NA"})
                elif nums:
                    records.append({"series_id": s_id, "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                    seen.add(s_id)
                break

    if not records:
        raise ValueError("RBI Table 6 (Money Stock) parsed zero rows")
    return {
        "filename": f"rbi_t6_money_stock_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "F",
        "records": records,
        "source_url": url,
    }


def _extract_t11_reserve_money(session: Any, html: str) -> ExtractorBundle:
    url = _find_table_url(html, "11")
    resp = fetch_with_retry(url, session=session, timeout=30)
    rows = _load_rows(resp.content)
    obs_date = _detect_latest_month_date(rows)

    targets = [
        ("reserve money", "RBI_M0_RESERVE_MONEY_CR"),
        ("1.1 currency in circulation", "RBI_CIC_WEEKLY"),
        ("1.2 bankers", "RBI_BANKERS_DEPOSITS_CR"),
    ]
    records: list[ObservationRecord] = []
    seen: set[str] = set()
    for row in rows:
        lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        for prefix, s_id in targets:
            if lbl.startswith(prefix) and s_id not in seen:
                nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
                if nums:
                    records.append({"series_id": s_id, "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                    seen.add(s_id)
                    if s_id == "RBI_CIC_WEEKLY" and len(nums) >= 5 and nums[1] > 0:
                        yoy = round(((nums[-1] / nums[1]) - 1.0) * 100.0, 3)
                        records.append({"series_id": "RBI_CIC_YOY", "obs_date": obs_date, "value": yoy, "base_year": "NA"})
                break

    if not records:
        raise ValueError("RBI Table 11 (Reserve Money / CIC) parsed zero rows")
    return {
        "filename": f"rbi_t11_reserve_money_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "W",
        "records": records,
        "source_url": url,
    }


def _extract_t15_sectoral_credit(session: Any, html: str) -> ExtractorBundle:
    url = _find_table_url(html, "15")
    resp = fetch_with_retry(url, session=session, timeout=30)
    rows = _load_rows(resp.content)
    obs_date = _detect_latest_month_date(rows)

    # Row nums: [Mar31, PrevYrSep, Aug, Sep, FY_growth%, YoY_growth%]
    targets = [
        ("i. bank credit", "RBI_TOTAL_BANK_CREDIT_CR", "RBI_TOTAL_BANK_CREDIT_YOY"),
        ("iii. non-food credit", "RBI_NON_FOOD_CREDIT_CR", "RBI_NON_FOOD_CREDIT_YOY"),
        ("2. industry", "RBI_CREDIT_MANUFACTURING", "RBI_CREDIT_INDUSTRY_YOY"),
        ("2.1 micro and small", "RBI_CREDIT_MICRO_SMALL_CR", "RBI_CREDIT_MICRO_SMALL_YOY"),
        ("3. services", "RBI_CREDIT_SERVICES_CR", "RBI_CREDIT_SERVICES_YOY"),
        ("non-banking financial", "RBI_CREDIT_NBFC_CR", "RBI_CREDIT_NBFC_YOY"),
        ("4. personal loans", "RBI_CREDIT_PERSONAL_CR", "RBI_CREDIT_PERSONAL_YOY"),
    ]
    records: list[ObservationRecord] = []
    seen: set[str] = set()
    non_food_yoy: float | None = None
    personal_yoy: float | None = None

    for row in rows:
        lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        for prefix, cr_id, yoy_id in targets:
            if (lbl.startswith(prefix) or (prefix == "non-banking financial" and prefix in lbl)) and cr_id not in seen:
                nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
                if len(nums) >= 6:
                    records.append({"series_id": cr_id, "obs_date": obs_date, "value": nums[3], "base_year": "NA"})
                    records.append({"series_id": yoy_id, "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                    seen.add(cr_id)
                    if cr_id == "RBI_NON_FOOD_CREDIT_CR":
                        non_food_yoy = nums[-1]
                    elif cr_id == "RBI_CREDIT_PERSONAL_CR":
                        personal_yoy = nums[-1]
                break

    if non_food_yoy is not None and personal_yoy is not None:
        records.append(
            {
                "series_id": "RBI_UNSECURED_RETAIL_GAP",
                "obs_date": obs_date,
                "value": round((personal_yoy - non_food_yoy) * 100.0, 2),  # bps
                "base_year": "NA",
            }
        )

    if not records:
        raise ValueError("RBI Table 15 (Sectoral Credit) parsed zero rows")
    return {
        "filename": f"rbi_t15_sectoral_credit_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": url,
    }


def _extract_t33_fx_reserves(session: Any, html: str) -> ExtractorBundle:
    url = _find_table_url(html, "33")
    resp = fetch_with_retry(url, session=session, timeout=30)
    rows = _load_rows(resp.content)
    obs_date = _detect_latest_month_date(rows)

    records: list[ObservationRecord] = []
    current_section: str | None = None
    seen: set[str] = set()
    for row in rows:
        non_empty = [str(c).strip() for c in row[:4] if c is not None and str(c).strip()]
        if not non_empty:
            continue
        first_l = non_empty[0].lower()
        if first_l.startswith("1. total reserves"):
            current_section = "RBI_FX_RESERVES_USD_BN"
        elif first_l.startswith("1.1 foreign currency"):
            current_section = "RBI_FX_FCA_USD_BN"
        elif first_l.startswith("1.2 gold"):
            current_section = "RBI_FX_GOLD_USD_BN"

        if current_section and current_section not in seen and any("us $ million" in x.lower() for x in non_empty):
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if nums:
                # Convert US$ Million -> US$ Billion
                records.append({"series_id": current_section, "obs_date": obs_date, "value": round(nums[-1] / 1000.0, 3), "base_year": "NA"})
                seen.add(current_section)
                current_section = None

    if not records:
        raise ValueError("RBI Table 33 (FX Reserves) parsed zero rows")
    return {
        "filename": f"rbi_t33_fx_reserves_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "W",
        "records": records,
        "source_url": url,
    }


def _extract_t37_reer_neer(session: Any, html: str) -> ExtractorBundle:
    url = _find_table_url(html, "37")
    resp = fetch_with_retry(url, session=session, timeout=30)
    rows = _load_rows(resp.content)
    obs_date = _detect_latest_month_date(rows)

    records: list[ObservationRecord] = []
    seen: set[str] = set()
    for row in rows:
        lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        if lbl.startswith("1.1 neer") and "RBI_NEER_40CCY" not in seen:
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if nums:
                records.append({"series_id": "RBI_NEER_40CCY", "obs_date": obs_date, "value": nums[-1], "base_year": "2015-16"})
                seen.add("RBI_NEER_40CCY")
        elif lbl.startswith("1.2 reer") and "RBI_REER_40CCY" not in seen:
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if nums:
                records.append({"series_id": "RBI_REER_40CCY", "obs_date": obs_date, "value": nums[-1], "base_year": "2015-16"})
                seen.add("RBI_REER_40CCY")

    if not records:
        raise ValueError("RBI Table 37 (REER/NEER) parsed zero rows")
    return {
        "filename": f"rbi_t37_reer_neer_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": url,
    }


def _extract_t40_bop(session: Any, html: str) -> ExtractorBundle:
    url = _find_table_url(html, "40")
    resp = fetch_with_retry(url, session=session, timeout=30)
    rows = _load_rows(resp.content)
    obs_date = _detect_latest_month_date(rows)

    records: list[ObservationRecord] = []
    seen: set[str] = set()
    for row in rows:
        lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        if lbl.startswith("1. current account") and "RBI_CAD_USD_MN" not in seen:
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if nums:
                records.append({"series_id": "RBI_CAD_USD_MN", "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                seen.add("RBI_CAD_USD_MN")
        elif lbl.startswith("1.2.1 services") and "RBI_SERVICES_EXPORTS_USD_MN" not in seen:
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if len(nums) >= 6:
                records.append({"series_id": "RBI_SERVICES_EXPORTS_USD_MN", "obs_date": obs_date, "value": nums[3], "base_year": "NA"})
                records.append({"series_id": "RBI_SERVICES_NET_USD_MN", "obs_date": obs_date, "value": nums[5], "base_year": "NA"})
                seen.add("RBI_SERVICES_EXPORTS_USD_MN")

    if not records:
        raise ValueError("RBI Table 40 (BoP) parsed zero rows")
    return {
        "filename": f"rbi_t40_bop_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "Q",
        "records": records,
        "source_url": url,
    }


def _extract_t19c_cpi_2024(session: Any, html: str) -> ExtractorBundle:
    """Parse RBI Bulletin Table 19(c): All-India Combined CPI (Base 2024=100) for 2025-2026 freshness."""
    url = _find_table_url(html, "19C")
    resp = fetch_with_retry(url, session=session, timeout=30)
    rows = _load_rows(resp.content)
    obs_date = _detect_latest_month_date(rows)
    prev_m = _month_end(obs_date.year if obs_date.month > 1 else obs_date.year - 1, obs_date.month - 1 if obs_date.month > 1 else 12)
    prev_yr = _month_end(obs_date.year - 1, obs_date.month)
    prev_yr_m = _month_end(prev_m.year - 1, prev_m.month)

    records: list[ObservationRecord] = []
    for row in rows:
        lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        if "all india general cpi" in lbl:
            # nums: [Weight(100), FY25-26, Sep25, Oct25, Sep26, Oct26, YoY_Sep26, YoY_Oct26]
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if len(nums) >= 6:
                for d_pt, val in zip((prev_yr_m, prev_yr, prev_m, obs_date), nums[2:6]):
                    records.append({"series_id": "MOSPI_CPI_COMBINED_GENERAL", "obs_date": d_pt, "value": val, "base_year": "2024"})
                if len(nums) >= 8:
                    records.append({"series_id": "MOSPI_CPI_YOY_COMBINED_GENERAL", "obs_date": prev_m, "value": nums[6], "base_year": "2024"})
                    records.append({"series_id": "MOSPI_CPI_YOY_COMBINED_GENERAL", "obs_date": obs_date, "value": nums[7], "base_year": "2024"})
                elif nums[3] > 0:
                    yoy = round(((nums[5] / nums[3]) - 1.0) * 100.0, 2)
                    records.append({"series_id": "MOSPI_CPI_YOY_COMBINED_GENERAL", "obs_date": obs_date, "value": yoy, "base_year": "2024"})
            break

    if not records:
        raise ValueError("RBI Table 19(c) (CPI 2024=100) parsed zero rows")
    return {
        "filename": f"rbi_t19c_cpi2024_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": url,
    }


def _extract_t20_other_cpi(session: Any, html: str) -> ExtractorBundle:
    """Parse RBI Bulletin Table 20: Labour Bureau CPI-IW, CPI-AL, CPI-RL (2025-2026)."""
    url = _find_table_url(html, "20")
    resp = fetch_with_retry(url, session=session, timeout=30)
    rows = _load_rows(resp.content)
    obs_date = _detect_latest_month_date(rows)
    prev_m = _month_end(obs_date.year if obs_date.month > 1 else obs_date.year - 1, obs_date.month - 1 if obs_date.month > 1 else 12)
    prev_yr = _month_end(obs_date.year - 1, obs_date.month)

    targets = [
        ("1. consumer price index for industrial workers", "LABOUR_CPI_IW_ALL_INDIA", "2016", "LABOUR_CPI_IW_YOY"),
        ("2. consumer price index for agricultural labourers", "LABOUR_CPI_AL_ALL_INDIA", "2019", "LABOUR_CPI_AL_YOY"),
        ("3. consumer price index for rural labourers", "LABOUR_CPI_RL_ALL_INDIA", "2019", "LABOUR_CPI_RL_YOY"),
    ]
    records: list[ObservationRecord] = []
    for row in rows:
        lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        for prefix, s_id, base_y, yoy_id in targets:
            if lbl.startswith(prefix):
                # nums: [BaseYear, LinkFactor, FY25-26, Sep25, Aug26, Sep26]
                nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
                if len(nums) >= 6:
                    for d_pt, val in zip((prev_yr, prev_m, obs_date), nums[-3:]):
                        records.append({"series_id": s_id, "obs_date": d_pt, "value": val, "base_year": base_y})
                    if nums[-3] > 0:
                        yoy = round(((nums[-1] / nums[-3]) - 1.0) * 100.0, 2)
                        records.append({"series_id": yoy_id, "obs_date": obs_date, "value": yoy, "base_year": base_y})
                break

    if not records:
        raise ValueError("RBI Table 20 (Labour Bureau CPI-IW/AL/RL) parsed zero rows")
    return {
        "filename": f"rbi_t20_labour_cpi_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": url,
    }


def _extract_t22_wpi_2022(session: Any, html: str) -> ExtractorBundle:
    """Parse RBI Bulletin Table 22: WPI Base 2022-23=100 (All Commodities & Manufactured Products)."""
    url = _find_table_url(html, "22")
    resp = fetch_with_retry(url, session=session, timeout=30)
    rows = _load_rows(resp.content)
    obs_date = _detect_latest_month_date(rows)
    m_1 = _month_end(obs_date.year if obs_date.month > 1 else obs_date.year - 1, obs_date.month - 1 if obs_date.month > 1 else 12)
    m_2 = _month_end(m_1.year if m_1.month > 1 else m_1.year - 1, m_1.month - 1 if m_1.month > 1 else 12)
    prev_yr = _month_end(obs_date.year - 1, obs_date.month)

    records: list[ObservationRecord] = []
    for row in rows:
        lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        if lbl == "all commodities":
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if len(nums) >= 6:
                for d_pt, val in zip((prev_yr, m_2, m_1, obs_date), nums[-4:]):
                    records.append({"series_id": "EAI_WPI_ALL_COMMODITIES", "obs_date": d_pt, "value": val, "base_year": "2022-23"})
        elif lbl.startswith("iii. manufactured products"):
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if len(nums) >= 6:
                for d_pt, val in zip((prev_yr, m_2, m_1, obs_date), nums[-4:]):
                    records.append({"series_id": "EAI_WPI_MANUFACTURED", "obs_date": d_pt, "value": val, "base_year": "2022-23"})
                if nums[-4] > 0:
                    yoy = round(((nums[-1] / nums[-4]) - 1.0) * 100.0, 2)
                    records.append({"series_id": "EAI_WPI_MFG_YOY", "obs_date": obs_date, "value": yoy, "base_year": "2022-23"})

    if not records:
        raise ValueError("RBI Table 22 (WPI 2022-23=100) parsed zero rows")
    return {
        "filename": f"rbi_t22_wpi2022_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": url,
    }


def _parse_obicus_quarter(q_str: str) -> tuple[dt.date, str] | None:
    """Parse 'Q1:2026-27' -> (2026-06-30, 'Q1 FY27')."""
    m = re.match(r"^Q([1-4])\s*[:\-]\s*(20\d{2})-(\d{2})", str(q_str or "").strip(), re.I)
    if not m:
        return None
    q_num = int(m.group(1))
    start_yr = int(m.group(2))
    q_map = {1: (0, 6, 30), 2: (0, 9, 30), 3: (0, 12, 31), 4: (1, 3, 31)}
    yr_off, mon, day = q_map[q_num]
    return dt.date(start_yr + yr_off, mon, day), f"Q{q_num} FY{m.group(3)}"


def _extract_rbi_obicus(session: Any) -> ExtractorBundle:
    """
    2-hop RBI OBICUS fetch:
      Hop 1: QuarterlyPublications.aspx -> PublicationsView.aspx?id=...
      Hop 2: Follow release page -> download OBICUS*.xlsx (or fallback to HTML Table 1).
    """
    idx_resp = fetch_with_retry(RBI_OBICUS_INDEX_URL, session=session, timeout=25)
    pub_ids = list(dict.fromkeys(re.findall(r"PublicationsView\.aspx\?id=(\d+)", idx_resp.text, re.I)))
    if not pub_ids:
        raise ValueError("RBI OBICUS index page returned zero PublicationsView links")

    pub_url = f"https://www.rbi.org.in/Scripts/PublicationsView.aspx?id={pub_ids[0]}"
    pub_resp = fetch_with_retry(pub_url, session=session, timeout=25)
    xls_links = re.findall(r"https?://[^\s\"'<>]+\.xlsx?", pub_resp.text, re.I)
    obicus_xls = [u for u in xls_links if "obicus" in u.lower()] or xls_links

    records: list[ObservationRecord] = []
    if obicus_xls:
        xls_url = obicus_xls[0]
        xls_resp = fetch_with_retry(xls_url, session=session, timeout=35)
        wb = openpyxl.load_workbook(io.BytesIO(xls_resp.content), read_only=True, data_only=True)
        try:
            sheet_name = next((s for s in wb.sheetnames if "capacity" in s.lower()), wb.sheetnames[0])
            ws = wb[sheet_name]
            for row in ws.iter_rows(values_only=True):
                if not row or len(row) < 4:
                    continue
                parsed = _parse_obicus_quarter(str(row[1] or ""))
                if not parsed:
                    continue
                obs_date, fy_label = parsed
                cu = _parse_float(row[3])
                cu_sa = _parse_float(row[4]) if len(row) > 4 else None
                if cu is not None:
                    records.append(
                        {
                            "series_id": "RBI_OBICUS_CAP_UTIL",
                            "obs_date": obs_date,
                            "value": cu,
                            "base_year": "NA",
                            "fy_label": fy_label,
                        }
                    )
                if cu_sa is not None:
                    records.append(
                        {
                            "series_id": "RBI_OBICUS_CAP_UTIL_SA",
                            "obs_date": obs_date,
                            "value": cu_sa,
                            "base_year": "NA",
                            "fy_label": fy_label,
                        }
                    )
        finally:
            wb.close()
        if records:
            logger.info("RBI OBICUS Excel (%s) -> %d quarterly rows", xls_url.split("/")[-1], len(records))
            return {
                "filename": xls_url.split("/")[-1],
                "raw_bytes": xls_resp.content,
                "native_freq": "Q",
                "records": records,
                "source_url": xls_url,
            }

    raise ValueError(f"RBI OBICUS release ({pub_url}) yielded zero Capacity Utilisation observations")


def _extract_india_policy_rate_history() -> ExtractorBundle:
    """Fetch full multi-decade monthly India central bank policy rate history (OECD/RBI via FRED)."""
    sess = build_session({"User-Agent": "IndiaMacroPulse/0.1 (Python requests)"})
    try:
        resp = fetch_with_retry(FRED_INDIA_POLICY_RATE_URL, session=sess, timeout=40)
        records: list[ObservationRecord] = []
        for ln in resp.text.splitlines()[1:]:
            parts = ln.split(",")
            if len(parts) < 2 or not parts[1].strip() or parts[1].strip() == ".":
                continue
            try:
                d = dt.date.fromisoformat(parts[0].strip())
                obs_date = _month_end(d.year, d.month)
                val = float(parts[1].strip())
            except ValueError:
                continue
            records.append({"series_id": "RBI_POLICY_REPO_RATE", "obs_date": obs_date, "value": val, "base_year": "NA"})
        if not records:
            raise ValueError("FRED India policy rate history returned zero observations")
        return {
            "filename": "rbi_policy_rate_monthly_history.csv",
            "raw_bytes": resp.content,
            "native_freq": "M",
            "records": records,
            "source_url": FRED_INDIA_POLICY_RATE_URL,
        }
    finally:
        sess.close()


def _extract_t29_commercial_paper(session: Any, html: str) -> ExtractorBundle:
    url = _find_table_url(html, "29")
    resp = fetch_with_retry(url, session=session, timeout=30)
    rows = _load_rows(resp.content)
    obs_date = _detect_latest_month_date(rows)

    records: list[ObservationRecord] = []
    for row in rows:
        lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        if lbl.startswith("1. amount outstanding"):
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if nums:
                records.append({"series_id": "RBI_CP_OUTSTANDING_CR", "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
            break

    if not records:
        raise ValueError("RBI Table 29 (Commercial Paper) parsed zero rows")
    return {
        "filename": f"rbi_t29_cp_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "F",
        "records": records,
        "source_url": url,
    }


def _fetch_rbi_bulletin_month_html(session: Any, base_html: str, year: int, month: int) -> str:
    """POST to RBI BS_ViewBulletin.aspx with hdnYear/hdnMonth to retrieve an archived monthly bulletin."""
    doc = lhtml.fromstring(base_html)
    form_data: dict[str, str] = {}
    for inp in doc.xpath("//input[@name]"):
        form_data[inp.get("name")] = inp.get("value", "")
    for sel in doc.xpath("//select[@name]"):
        form_data[sel.get("name")] = "0"
    form_data["hdnYear"] = str(year)
    form_data["hdnMonth"] = str(month)
    form_data["__EVENTTARGET"] = ""
    form_data["__EVENTARGUMENT"] = ""
    resp = session.post(RBI_BULLETIN_URL, data=form_data, timeout=30)
    resp.raise_for_status()
    return resp.text


def _extract_bulletin_issue(
    session: Any,
    bulletin_html: str,
    *,
    seen_urls: set[str],
    is_latest: bool,
) -> tuple[list[ExtractorBundle], list[str]]:
    """Run all RBI Monthly Bulletin table parsers on a single issue's HTML + derive CD Ratio & Liquidity % NDTL."""
    issue_bundles: list[ExtractorBundle] = []
    issue_errors: list[str] = []
    tasks = [
        ("RBI T4A Forwards", "4A", _extract_t4a_forwards),
        ("RBI T6 Money Stock", "6", _extract_t6_money_stock),
        ("RBI T11 Reserve Money", "11", _extract_t11_reserve_money),
        ("RBI T15 Sectoral Credit", "15", _extract_t15_sectoral_credit),
        ("RBI T19C CPI 2024=100", "19C", _extract_t19c_cpi_2024),
        ("RBI T20 Labour CPI-IW/AL/RL", "20", _extract_t20_other_cpi),
        ("RBI T22 WPI 2022-23=100", "22", _extract_t22_wpi_2022),
        ("RBI T29 Commercial Paper", "29", _extract_t29_commercial_paper),
        ("RBI T33 FX Reserves", "33", _extract_t33_fx_reserves),
        ("RBI T37 REER/NEER", "37", _extract_t37_reer_neer),
        ("RBI T40 Balance of Payments", "40", _extract_t40_bop),
    ]
    for name, tbl_code, fn in tasks:
        try:
            url = _find_table_url(bulletin_html, tbl_code)
            if url in seen_urls:
                continue
            seen_urls.add(url)
            b = fn(session, bulletin_html)
            issue_bundles.append(b)
            logger.info("%s -> %d rows", name, len(b["records"]))
        except Exception as exc:
            if is_latest:
                logger.error("rbi_dbie sub-feed FAILED [%s]: %s", name, exc)
                issue_errors.append(f"{name}: {exc}")
            else:
                logger.debug("rbi_dbie historical skip [%s]: %s", name, exc)

    # Derive System CD Ratio & Bankers' Liquidity % NDTL from this issue's Tables 6, 11, 15
    vals: dict[str, tuple[dt.date, float]] = {}
    for b in issue_bundles:
        for rec in b["records"]:
            if rec["series_id"] in {
                "RBI_TOTAL_BANK_CREDIT_CR",
                "RBI_DEMAND_DEPOSITS_CR",
                "RBI_TIME_DEPOSITS_CR",
                "RBI_BANKERS_DEPOSITS_CR",
            }:
                d_obj = rec["obs_date"] if isinstance(rec["obs_date"], dt.date) else dt.date.fromisoformat(str(rec["obs_date"]))
                # Keep latest date within this bulletin issue for each series
                if rec["series_id"] not in vals or d_obj >= vals[rec["series_id"]][0]:
                    vals[rec["series_id"]] = (d_obj, float(rec["value"]))
    if {"RBI_TOTAL_BANK_CREDIT_CR", "RBI_DEMAND_DEPOSITS_CR", "RBI_TIME_DEPOSITS_CR"} <= vals.keys():
        dep = vals["RBI_DEMAND_DEPOSITS_CR"][1] + vals["RBI_TIME_DEPOSITS_CR"][1]
        if dep > 0:
            cd_ratio = round((vals["RBI_TOTAL_BANK_CREDIT_CR"][1] / dep) * 100.0, 2)
            cd_date = vals["RBI_TOTAL_BANK_CREDIT_CR"][0]
            derived_recs: list[ObservationRecord] = [
                {"series_id": "RBI_SCB_CD_RATIO", "obs_date": cd_date, "value": cd_ratio, "base_year": "NA"}
            ]
            if "RBI_BANKERS_DEPOSITS_CR" in vals:
                liq_pct = round((vals["RBI_BANKERS_DEPOSITS_CR"][1] / dep) * 100.0, 2)
                derived_recs.append(
                    {"series_id": "RBI_DURABLE_LIQUIDITY_PCT_NDTL", "obs_date": cd_date, "value": liq_pct, "base_year": "NA"}
                )
            issue_bundles.append(
                {
                    "filename": f"rbi_scb_cd_ratio_{cd_date.isoformat()}.json",
                    "raw_bytes": f'{{"cd_ratio_pct": {cd_ratio}, "obs_date": "{cd_date.isoformat()}"}}'.encode("utf-8"),
                    "native_freq": "M",
                    "records": derived_recs,
                    "source_url": RBI_BULLETIN_URL,
                }
            )
    return issue_bundles, issue_errors


def _parse_rbi_uccs_html(html_text: str) -> list[ObservationRecord]:
    """Parse RBI Urban Consumer Confidence Survey (UCCS) HTML Tables 1, 2, 3, 5, 6 into official CSI & FEI."""
    # Extract the 5 core index component tables (General Econ, Employment, Price Level, Income, Spending)
    # Each round row: "Nov-25 37.2 23.1 39.7 -2.5 58.5 15.8 25.7 32.9" -> col[4]=Current Net, col[8]=Future Net
    plain = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", html_text.replace("&nbsp;", " ")))
    section_headers = [
        r"Table\s+1:\s*Perceptions\s+and\s+Expectations\s+on\s+the\s+General\s+Economic",
        r"Table\s+2:\s*Perceptions\s+and\s+Expectations\s+on\s+Employment",
        r"Table\s+3:\s*Perceptions\s+and\s+Expectations\s+on\s+Price\s+Level",
        r"Table\s+5:\s*Perceptions\s+and\s+Expectations\s+on\s+Income",
        r"Table\s+6:\s*Perceptions\s+and\s+Expectations\s+on\s+Spending",
    ]
    row_re = re.compile(
        r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)-(\d{2})\s+"
        r"(-?\d+\.\d+)\s+(-?\d+\.\d+)\s+(-?\d+\.\d+)\s+(-?\d+\.\d+)\s+"
        r"(-?\d+\.\d+)\s+(-?\d+\.\d+)\s+(-?\d+\.\d+)\s+(-?\d+\.\d+)"
    )

    cur_by_date: dict[dt.date, list[float]] = {}
    fut_by_date: dict[dt.date, list[float]] = {}

    for pat in section_headers:
        m_sec = re.search(pat, plain, re.I)
        if not m_sec:
            continue
        chunk = plain[m_sec.start() : m_sec.start() + 2500]
        # Stop before next Table header
        next_tbl = re.search(r"Table\s+\d+:", chunk[20:], re.I)
        if next_tbl:
            chunk = chunk[: 20 + next_tbl.start()]
        for m in row_re.finditer(chunk):
            try:
                d = dt.datetime.strptime(f"{m.group(1)} 20{m.group(2)}", "%b %Y").date()
                obs_date = _month_end(d.year, d.month)
            except ValueError:
                continue
            cur_net = float(m.group(6))
            fut_net = float(m.group(10))
            cur_by_date.setdefault(obs_date, []).append(cur_net)
            fut_by_date.setdefault(obs_date, []).append(fut_net)

    records: list[ObservationRecord] = []
    for obs_date in sorted(fut_by_date.keys()):
        if len(fut_by_date[obs_date]) >= 4:
            fei = round(100.0 + sum(fut_by_date[obs_date]) / len(fut_by_date[obs_date]), 2)
            records.append({"series_id": "RBI_UCCS_FEI", "obs_date": obs_date, "value": fei, "base_year": "NA"})
        if obs_date in cur_by_date and len(cur_by_date[obs_date]) >= 4:
            csi = round(100.0 + sum(cur_by_date[obs_date]) / len(cur_by_date[obs_date]), 2)
            records.append({"series_id": "RBI_UCCS_CSI", "obs_date": obs_date, "value": csi, "base_year": "NA"})
    return records


def _extract_rbi_uccs(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """2-hop RBI Urban Consumer Confidence Survey (UCCS) fetch across bi-monthly releases."""
    idx_resp = fetch_with_retry(RBI_UCCS_INDEX_URL, session=session, timeout=25)
    pub_ids = list(dict.fromkeys(re.findall(r"PublicationsView\.aspx\?id=(\d+)", idx_resp.text, re.I)))
    if not pub_ids:
        raise ValueError("RBI UCCS index page returned zero PublicationsView links")

    target_ids = pub_ids[:6] if mode == "backfill" else pub_ids[:1]
    bundles: list[ExtractorBundle] = []
    for pid in target_ids:
        pub_url = f"https://www.rbi.org.in/Scripts/PublicationsView.aspx?id={pid}"
        pub_resp = fetch_with_retry(pub_url, session=session, timeout=25)
        records = _parse_rbi_uccs_html(pub_resp.text)
        if records:
            bundles.append(
                {
                    "filename": f"rbi_uccs_{pid}.html",
                    "raw_bytes": pub_resp.content,
                    "native_freq": "Bi-M",
                    "records": records,
                    "source_url": pub_url,
                }
            )
    if not bundles:
        raise ValueError("RBI UCCS releases parsed zero FEI/CSI observations")
    return bundles


def _parse_rbi_spf_html(html_text: str) -> list[ObservationRecord]:
    """Parse RBI Survey of Professional Forecasters (SPF) Annex 4 for 1Y-ahead Median Headline & Core CPI."""
    plain = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", html_text.replace("&nbsp;", " ")))
    m_date = re.search(r"Date\s*:\s*([A-Za-z]{3,9}\s+\d{1,2},\s*20\d{2})", plain, re.I)
    obs_date = dt.date.today().replace(day=1) - dt.timedelta(days=1)
    if m_date:
        for fmt in ("%b %d, %Y", "%B %d, %Y"):
            try:
                obs_date = dt.datetime.strptime(m_date.group(1), fmt).date()
                break
            except ValueError:
                continue

    m_annex = re.search(r"Annex\s+4:\s*Forecasts\s+of\s+CPI\s+Combined\s+Inflation", plain, re.I)
    if not m_annex:
        return []
    chunk = plain[m_annex.start() : m_annex.start() + 1800]
    next_a = re.search(r"Annex\s+5:", chunk, re.I)
    if next_a:
        chunk = chunk[: next_a.start()]

    # Rows like: "Q2:2027-28 4.9 5.0 6.5 3.8 4.3 4.2 5.1 3.5" (Mean, Median, Max, Min for Headline & Core)
    q_rows = re.findall(
        r"Q[1-4]:20\d{2}-\d{2}\s+(\d+\.\d+)\s+(\d+\.\d+)\s+(\d+\.\d+)\s+(\d+\.\d+)"
        r"(?:\s+(\d+\.\d+)\s+(\d+\.\d+)\s+(\d+\.\d+)\s+(\d+\.\d+))?",
        chunk,
    )
    if not q_rows:
        return []
    # Last row in Annex 4 is the 4-quarter-ahead (1Y-ahead) horizon
    last_q = q_rows[-1]
    records: list[ObservationRecord] = [
        {"series_id": "RBI_SPF_1Y_CPI", "obs_date": obs_date, "value": float(last_q[1]), "base_year": "NA"}
    ]
    if last_q[5]:
        records.append(
            {"series_id": "RBI_SPF_1Y_CORE_CPI", "obs_date": obs_date, "value": float(last_q[5]), "base_year": "NA"}
        )
    return records


def _extract_rbi_spf(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """2-hop RBI Survey of Professional Forecasters (SPF) fetch across bi-monthly releases."""
    idx_resp = fetch_with_retry(RBI_SPF_INDEX_URL, session=session, timeout=25)
    pub_ids = list(dict.fromkeys(re.findall(r"PublicationsView\.aspx\?id=(\d+)", idx_resp.text, re.I)))
    if not pub_ids:
        raise ValueError("RBI SPF index page returned zero PublicationsView links")

    target_ids = pub_ids[:6] if mode == "backfill" else pub_ids[:1]
    bundles: list[ExtractorBundle] = []
    for pid in target_ids:
        pub_url = f"https://www.rbi.org.in/Scripts/PublicationsView.aspx?id={pid}"
        pub_resp = fetch_with_retry(pub_url, session=session, timeout=25)
        records = _parse_rbi_spf_html(pub_resp.text)
        if records:
            bundles.append(
                {
                    "filename": f"rbi_spf_{pid}.html",
                    "raw_bytes": pub_resp.content,
                    "native_freq": "Bi-M",
                    "records": records,
                    "source_url": pub_url,
                }
            )
    if not bundles:
        raise ValueError("RBI SPF releases parsed zero 1Y CPI forecast observations")
    return bundles


def _extract_rbi_ecb_filings(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """Fetch official monthly RBI ECB/FCCB Registration Excel workbooks from ECBView.aspx."""
    idx_resp = fetch_with_retry(RBI_ECB_INDEX_URL, session=session, timeout=25)
    xls_urls = list(
        dict.fromkeys(
            re.findall(r"https?://rbidocs\.rbi\.org\.in/rdocs/ECB/DOCs/[^\s\"'<>]+\.xlsx?", idx_resp.text, re.I)
        )
    )
    if not xls_urls:
        raise ValueError("RBI ECBView.aspx returned zero ECB/FCCB Excel links")

    target_urls = xls_urls[:12] if mode == "backfill" else xls_urls[:1]
    bundles: list[ExtractorBundle] = []
    for xls_url in target_urls:
        try:
            rx = fetch_with_retry(xls_url, session=session, timeout=30)
            if rx.content[:2] != b"PK":
                continue
            rows = _load_rows(rx.content)
            # Determine obs_date from header ("for the Month of October 2026") or filename DDMMYYYY
            header_text = " ".join(str(c) for r in rows[:4] for c in r if c is not None)
            obs_date: dt.date | None = None
            m_hdr = re.search(
                r"\b(January|February|March|April|May|June|July|August|September|October|November|December)\s+(20\d{2})\b",
                header_text,
                re.I,
            )
            if m_hdr:
                d = dt.datetime.strptime(f"{m_hdr.group(1)} {m_hdr.group(2)}", "%B %Y").date()
                obs_date = _month_end(d.year, d.month)
            else:
                m_fn = re.search(r"(\d{2})(\d{2})(20\d{2})", xls_url.split("/")[-1])
                if m_fn:
                    pub_d = dt.date(int(m_fn.group(3)), int(m_fn.group(2)), int(m_fn.group(1)))
                    # Published ~1 month after reporting month
                    obs_date = pub_d.replace(day=1) - dt.timedelta(days=1)
            if not obs_date:
                continue

            usd_col_idx: int | None = None
            total_usd = 0.0
            deal_count = 0
            for row in rows:
                if usd_col_idx is None:
                    for idx_c, cell in enumerate(row):
                        if cell is not None and "equivalent amount in usd" in str(cell).lower():
                            usd_col_idx = idx_c
                            break
                    continue
                if usd_col_idx < len(row):
                    v = _parse_float(row[usd_col_idx])
                    if v is not None and v > 0:
                        total_usd += v
                        deal_count += 1

            if total_usd > 0:
                usd_mn = round(total_usd / 1_000_000.0, 2)
                bundles.append(
                    {
                        "filename": xls_url.split("/")[-1],
                        "raw_bytes": rx.content,
                        "native_freq": "M",
                        "records": [
                            {
                                "series_id": "RBI_ECB_REGISTRATIONS_USD_MN",
                                "obs_date": obs_date,
                                "value": usd_mn,
                                "base_year": "NA",
                            },
                            {
                                "series_id": "RBI_ECB_DEALS_COUNT",
                                "obs_date": obs_date,
                                "value": float(deal_count),
                                "base_year": "NA",
                            },
                        ],
                        "source_url": xls_url,
                    }
                )
        except Exception as exc:
            logger.debug("Skipping RBI ECB Excel %s: %s", xls_url, exc)

    if not bundles:
        raise ValueError("RBI ECBView.aspx parsed zero monthly ECB/FCCB workbooks")
    return bundles


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Extract all core RBI Monthly Bulletin Excel workbooks (4A, 6, 11, 15, 19C, 20, 22, 29, 33, 37, 40) + OBICUS + Policy Rate."""
    session = build_session()
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []
    seen_urls: set[str] = set()

    try:
        base_html = fetch_with_retry(RBI_BULLETIN_URL, session=session, timeout=25).text
        latest_html, start_yr, start_mo = _resolve_latest_bulletin_html(session, base_html)
        b_latest, e_latest = _extract_bulletin_issue(session, latest_html, seen_urls=seen_urls, is_latest=True)
        bundles.extend(b_latest)
        errors.extend(e_latest)

        if mode == "backfill":
            # Backfill prior 18 monthly RBI Bulletin issues via official ASP.NET archive POST
            yr, mo = start_yr, start_mo
            for _ in range(18):
                mo -= 1
                if mo == 0:
                    mo = 12
                    yr -= 1
                try:
                    time.sleep(0.25)
                    hist_html = _fetch_rbi_bulletin_month_html(session, base_html, yr, mo)
                    b_hist, _ = _extract_bulletin_issue(session, hist_html, seen_urls=seen_urls, is_latest=False)
                    bundles.extend(b_hist)
                    logger.info("RBI Bulletin archive %04d-%02d -> %d bundles", yr, mo, len(b_hist))
                except Exception as exc:
                    logger.warning("RBI Bulletin archive %04d-%02d skipped: %s", yr, mo, exc)

        for name, fn in [
            ("RBI OBICUS Capacity Utilisation", lambda: [_extract_rbi_obicus(session)]),
            ("RBI UCCS Consumer Confidence", lambda: _extract_rbi_uccs(session, mode=mode)),
            ("RBI SPF 1Y CPI Forecast", lambda: _extract_rbi_spf(session, mode=mode)),
            ("RBI Monthly ECB/FCCB Filings", lambda: _extract_rbi_ecb_filings(session, mode=mode)),
            ("RBI Policy Rate History (OECD/FRED)", lambda: [_extract_india_policy_rate_history()]),
        ]:
            try:
                bs = fn()
                bundles.extend(bs)
                logger.info("%s -> %d rows", name, sum(len(x["records"]) for x in bs))
            except Exception as exc:
                logger.error("rbi_dbie sub-feed FAILED [%s]: %s", name, exc)
                errors.append(f"{name}: {exc}")
    finally:
        session.close()

    if errors:
        raise PartialExtractionError(
            f"rbi_dbie failed on {len(errors)} table(s): " + " | ".join(errors),
            bundles=bundles,
        )
    return bundles
