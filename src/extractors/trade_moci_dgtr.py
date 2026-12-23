"""
India Macro Pulse — Wave 3 Extractor: Trade, FDI & Dumping (MoCI TradeStat + RBI Bulletin T32/T35 + DGTR)
Primary Sources:
  1. MoCI / DGCIS TradeStat (https://tradestat.commerce.gov.in/eidb/commodity_wise_import)
     - Submits official CSRF-tokenized form POST for 2-digit HS commodity imports (US$ Million),
       extracting HS 84 (Machinery), HS 85 (Electrical Capital Goods), and HS 84+85 Total.
  2. RBI Monthly Bulletin Current Statistics (https://www.rbi.org.in/Scripts/BS_ViewBulletin.aspx)
     - Table 32 (Foreign Trade): Official monthly Total & Non-Oil Exports, Imports, and Trade Balance (US$ Mn).
     - Table 35 (Foreign Investment Inflows): Official monthly Gross FDI, Net FDI, Repatriation, and
       Outward FDI (US$ Mn) — primary regulator source replacing Akamai-blocked DPIIT portal.
  3. DGTR Anti-Dumping & Safeguard Duty Notifications (https://www.dgtr.gov.in/)
     - Logs loudly via `PartialExtractionError` if DGTR returns 404/503 (never fabricated).
"""

from __future__ import annotations

import datetime as dt
import io
import logging
import re
from typing import Any

import openpyxl
import pandas as pd
import urllib3

from src.extractors.base import (
    ExtractorBundle,
    ObservationRecord,
    PartialExtractionError,
    build_session,
    fetch_with_retry,
)

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
logger = logging.getLogger(__name__)

TRADESTAT_URL = "https://tradestat.commerce.gov.in/eidb/commodity_wise_import"
RBI_BULLETIN_URL = "https://www.rbi.org.in/Scripts/BS_ViewBulletin.aspx"
DGTR_NOTIF_URL = "https://www.dgtr.gov.in/anti-dumping-cases"


def _parse_float(val: Any) -> float | None:
    if val is None:
        return None
    s = str(val).replace(",", "").strip()
    if not s or s.lower() in {"-", "na", "n/a", "nil"}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _month_end(year: int, month: int) -> dt.date:
    if month == 12:
        return dt.date(year, 12, 31)
    return dt.date(year, month + 1, 1) - dt.timedelta(days=1)


def parse_tradestat_hs_html(html: str, *, obs_date: dt.date | None = None) -> list[ObservationRecord]:
    """Parse MoCI TradeStat 2-digit HS import table for HS 84, HS 85, and Capital Goods Total (US$ Mn)."""
    obs_date = obs_date or (dt.date.today().replace(day=1) - dt.timedelta(days=1))
    tables = pd.read_html(io.StringIO(html), flavor="lxml")
    records: list[ObservationRecord] = []
    hs84_val: float | None = None
    hs85_val: float | None = None

    for tbl in tables:
        cols = [str(c).strip() for c in tbl.columns]
        if "HSCode" not in cols and tbl.shape[1] < 6:
            continue
        val_col_idx = 5 if tbl.shape[1] >= 6 else -1
        for _, row in tbl.iterrows():
            hs = str(row.iloc[1] if tbl.shape[1] >= 6 else row.iloc[0] or "").strip().zfill(2)
            if hs == "84":
                hs84_val = _parse_float(row.iloc[val_col_idx])
                if hs84_val is not None:
                    records.append(
                        {"series_id": "MOCI_IMPORTS_HS84_USD_MN", "obs_date": obs_date, "value": hs84_val, "base_year": "NA"}
                    )
            elif hs == "85":
                hs85_val = _parse_float(row.iloc[val_col_idx])
                if hs85_val is not None:
                    records.append(
                        {"series_id": "MOCI_IMPORTS_HS85_USD_MN", "obs_date": obs_date, "value": hs85_val, "base_year": "NA"}
                    )
        if records:
            break

    if hs84_val is not None and hs85_val is not None:
        records.append(
            {
                "series_id": "MOCI_CAP_GOODS_IMPORTS_USD_MN",
                "obs_date": obs_date,
                "value": round(hs84_val + hs85_val, 2),
                "base_year": "NA",
            }
        )

    if not records:
        raise ValueError("MoCI TradeStat HTML contained zero HS 84/85 import rows")
    return records


def _extract_tradestat(session: Any) -> ExtractorBundle:
    get_resp = fetch_with_retry(TRADESTAT_URL, session=session, timeout=25)
    m_tok = re.search(r'name="_token"\s+value="([^"]+)"', get_resp.text)
    if not m_tok:
        raise ValueError("MoCI TradeStat form missing CSRF _token")

    years = re.findall(r'<option[^>]*value="(20\d{2})"[^>]*>\s*20\d{2}-20\d{2}', get_resp.text)
    latest_yr = years[0] if years else str(dt.date.today().year - 1)

    form_data = {
        "_token": m_tok.group(1),
        "Eidb_YearCwi": latest_yr,
        "commodityType": "all",
        "Eidb_ComLevelCwi": "2",
        "Eidb_hscodeCwi": "",
        "Eidb_ReportCwi": "2",  # US $ Million
    }
    post_resp = session.post(TRADESTAT_URL, data=form_data, timeout=40)
    post_resp.raise_for_status()

    obs_date = (
        dt.date(int(latest_yr) + 1, 3, 31)
        if dt.date.today() >= dt.date(int(latest_yr) + 1, 3, 31)
        else dt.date.today().replace(day=1) - dt.timedelta(days=1)
    )
    records = parse_tradestat_hs_html(post_resp.text, obs_date=obs_date)
    logger.info("MoCI TradeStat HS 84/85 (FY %s) -> %d rows", latest_yr, len(records))
    return {
        "filename": f"moci_tradestat_hs84_85_{latest_yr}.html",
        "raw_bytes": post_resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": TRADESTAT_URL,
    }


def _find_rbi_bulletin_xlsx(bulletin_html: str, table_prefix: str) -> str:
    pattern = rf"https://rbidocs\.rbi\.org\.in/rdocs/Bulletin/DOCs/{re.escape(table_prefix)}T_[^\s\"'<>]+\.XLSX"
    matches = re.findall(pattern, bulletin_html, re.I)
    if not matches:
        raise ValueError(f"RBI Bulletin Table {table_prefix} XLSX link not found")
    return matches[0]


def _extract_rbi_fdi_t35(session: Any, bulletin_html: str) -> ExtractorBundle:
    """Parse RBI Monthly Bulletin Table 35 (Foreign Investment Inflows — Gross/Net/Outward FDI, US$ Mn)."""
    xlsx_url = _find_rbi_bulletin_xlsx(bulletin_html, "35")
    resp = fetch_with_retry(xlsx_url, session=session, timeout=30)
    wb = openpyxl.load_workbook(io.BytesIO(resp.content), read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    # Determine latest month from header row (e.g., "Sep." under "2026 (P)")
    obs_date = dt.date.today().replace(day=1) - dt.timedelta(days=1)
    header_text = " ".join(str(c) for r in rows[:6] for c in r if c is not None)
    m_yr = re.findall(r"(20\d{2})\s*\(P\)", header_text)
    m_mon = re.findall(r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\.?\b", header_text)
    if m_yr and m_mon:
        try:
            d = dt.datetime.strptime(f"{m_mon[-1]} {m_yr[-1]}", "%b %Y").date()
            obs_date = _month_end(d.year, d.month)
        except ValueError:
            pass

    targets = [
        ("1.1.1.1 gross inflows", "DPIIT_FDI_GROSS_INFLOWS_USD_MN"),
        ("1.1 net foreign direct investment", "RBI_FDI_NET_USD_MN"),
        ("1.1.1.2 repatriation", "RBI_FDI_REPATRIATION_USD_MN"),
        ("1.1.2 foreign direct investment by india", "RBI_FDI_OUTWARD_USD_MN"),
    ]
    records: list[ObservationRecord] = []
    seen: set[str] = set()
    for row in rows:
        label_idx = next((i for i, c in enumerate(row[:3]) if c is not None and str(c).strip()), None)
        if label_idx is None:
            continue
        label = re.sub(r"\s+", " ", str(row[label_idx])).strip().lower()
        for prefix, s_id in targets:
            if label.startswith(prefix) and s_id not in seen:
                nums = [_parse_float(c) for c in row[label_idx + 1 :] if _parse_float(c) is not None]
                if nums:
                    records.append({"series_id": s_id, "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                    seen.add(s_id)
                break

    if not records:
        raise ValueError("RBI Bulletin Table 35 (FDI) parsed zero observations")
    logger.info("RBI Bulletin T35 FDI (%s) -> %d rows", obs_date.isoformat(), len(records))
    return {
        "filename": f"rbi_bulletin_t35_fdi_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": xlsx_url,
    }


def _extract_rbi_trade_t32(session: Any, bulletin_html: str) -> ExtractorBundle:
    """Parse RBI Monthly Bulletin Table 32 (Foreign Trade — Non-Oil Exports & Imports, US$ Mn)."""
    xlsx_url = _find_rbi_bulletin_xlsx(bulletin_html, "32")
    resp = fetch_with_retry(xlsx_url, session=session, timeout=30)
    wb = openpyxl.load_workbook(io.BytesIO(resp.content), read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    obs_date = dt.date.today().replace(day=1) - dt.timedelta(days=1)
    header_text = " ".join(str(c) for r in rows[:6] for c in r if c is not None)
    m_yr = re.findall(r"\b(20\d{2})\b", header_text)
    m_mon = re.findall(r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\.?\b", header_text)
    if m_yr and m_mon:
        try:
            d = dt.datetime.strptime(f"{m_mon[-1]} {m_yr[-1]}", "%b %Y").date()
            obs_date = _month_end(d.year, d.month)
        except ValueError:
            pass

    # In Table 32, each metric has a "₹ Crore" row followed by a "US $ Million" row
    section_map = {
        "1. exports": "MOCI_TOTAL_EXPORTS_USD_MN",
        "1.2 non-oil": "MOCI_NONG_EXPORTS_USD_MN",
        "2. imports": "MOCI_TOTAL_IMPORTS_USD_MN",
        "2.2 non-oil": "MOCI_NONG_IMPORTS_USD_MN",
        "3. trade balance": "MOCI_TRADE_BALANCE_USD_MN",
    }
    records: list[ObservationRecord] = []
    current_series: str | None = None
    seen: set[str] = set()

    for row in rows:
        non_empty = [str(c).strip() for c in row[:4] if c is not None and str(c).strip()]
        if not non_empty:
            continue
        first_l = non_empty[0].lower()
        for prefix, s_id in section_map.items():
            if first_l.startswith(prefix):
                current_series = s_id
                break
        if current_series and current_series not in seen and any("us $ million" in x.lower() for x in non_empty):
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if nums:
                records.append({"series_id": current_series, "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                seen.add(current_series)
                current_series = None

    if not records:
        raise ValueError("RBI Bulletin Table 32 (Foreign Trade) parsed zero observations")
    logger.info("RBI Bulletin T32 Foreign Trade (%s) -> %d rows", obs_date.isoformat(), len(records))
    return {
        "filename": f"rbi_bulletin_t32_trade_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": xlsx_url,
    }


def _extract_dgtr_pipeline(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(DGTR_NOTIF_URL, session=session, timeout=25)
    tables = pd.read_html(io.StringIO(resp.text), flavor="lxml")
    if not tables:
        raise ValueError("DGTR anti-dumping cases portal returned zero HTML tables")
    total_cases = sum(len(t) for t in tables)
    china_cases = sum(
        int(t.astype(str).apply(lambda col: col.str.contains("China", case=False, na=False)).any(axis=1).sum())
        for t in tables
    )
    obs_date = dt.date.today()
    return {
        "filename": f"dgtr_cases_{obs_date.isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": [
            {"series_id": "DGTR_ACTIVE_CASES_TOTAL", "obs_date": obs_date, "value": float(total_cases), "base_year": "NA"},
            {"series_id": "DGTR_ACTIVE_CASES_CHINA", "obs_date": obs_date, "value": float(china_cases), "base_year": "NA"},
        ],
        "source_url": DGTR_NOTIF_URL,
    }


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Run MoCI TradeStat, RBI Bulletin T32 (Trade) & T35 (FDI), and DGTR extractors."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        bulletin_html = ""
        try:
            bulletin_html = fetch_with_retry(RBI_BULLETIN_URL, session=session, timeout=25).text
        except Exception as exc:
            errors.append(f"RBI Bulletin Index: {exc}")

        tasks = [
            ("MoCI TradeStat", lambda: _extract_tradestat(session)),
            ("RBI Bulletin T32 Foreign Trade", lambda: _extract_rbi_trade_t32(session, bulletin_html)),
            ("RBI Bulletin T35 FDI", lambda: _extract_rbi_fdi_t35(session, bulletin_html)),
            ("DGTR Duty Pipeline", lambda: _extract_dgtr_pipeline(session)),
        ]
        for name, fn in tasks:
            try:
                bundles.append(fn())
            except Exception as exc:
                logger.error("trade_moci_dgtr sub-feed FAILED [%s]: %s", name, exc)
                errors.append(f"{name}: {exc}")
    finally:
        session.close()

    if errors:
        raise PartialExtractionError(
            f"trade_moci_dgtr failed on {len(errors)} primary feed(s): " + " | ".join(errors),
            bundles=bundles,
        )
    return bundles
