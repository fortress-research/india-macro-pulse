"""
India Macro Pulse — Wave 2 Extractor: NSDL FPI, AMFI Daily NAV & Capital Issues
Primary Sources:
  1. AMFI Daily NAVAll.txt (https://www.amfiindia.com/spages/NAVAll.txt)
     - Official daily NAV dump across all Indian mutual fund schemes; computes daily active scheme count
       and median equity/all-scheme NAV proxy (`AMFI_ACTIVE_SCHEMES_COUNT`, `AMFI_NAV_MEDIAN_INDEX`).
  2. NSDL Daily FPI Trends (https://www.fpi.nsdl.co.in/web/Reports/Latest.aspx)
     - Confirmed depository FPI daily Equity/Debt investment figures.
  3. RBI Monthly Bulletin Table 31 (New Capital Issues by Non-Government Public Ltd Companies)
     - Primary paper-supply gauge (`SEBI_NEW_CAPITAL_ISSUES_CR`).
"""

from __future__ import annotations

import datetime as dt
import io
import logging
import re
import statistics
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

AMFI_NAV_URL = "https://www.amfiindia.com/spages/NAVAll.txt"
NSDL_FPI_LATEST_URL = "https://www.fpi.nsdl.co.in/web/Reports/Latest.aspx"
NSDL_FPI_YEARWISE_URL = "https://www.fpi.nsdl.co.in/web/Reports/Yearwise.aspx?RptType=5"
RBI_BULLETIN_URL = "https://www.rbi.org.in/Scripts/BS_ViewBulletin.aspx"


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


def _extract_amfi_nav(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(AMFI_NAV_URL, session=session, timeout=40)
    text = resp.content.decode("utf-8", errors="replace")

    navs: list[float] = []
    latest_date: dt.date | None = None
    for line in text.splitlines():
        parts = line.split(";")
        if len(parts) < 6 or parts[0].strip().lower() == "scheme code":
            continue
        # Format has 6 cols (legacy) or 8 cols (current: ...;Plan;Option;Net Asset Value;Date)
        nav_str = parts[-2].strip()
        date_str = parts[-1].strip()
        nav = _parse_float(nav_str)
        if nav is None or nav <= 0:
            continue
        navs.append(nav)
        if latest_date is None:
            try:
                latest_date = dt.datetime.strptime(date_str, "%d-%b-%Y").date()
            except ValueError:
                pass

    if not navs:
        raise ValueError("AMFI NAVAll.txt parsed zero valid NAV rows")

    obs_date = latest_date or dt.date.today()
    records: list[ObservationRecord] = [
        {"series_id": "AMFI_ACTIVE_SCHEMES_COUNT", "obs_date": obs_date, "value": float(len(navs)), "base_year": "NA"},
        {
            "series_id": "AMFI_NAV_MEDIAN_INDEX",
            "obs_date": obs_date,
            "value": round(statistics.median(navs), 4),
            "base_year": "NA",
        },
    ]
    logger.info("AMFI NAVAll.txt (%s) -> %d schemes, median NAV=%.2f", obs_date.isoformat(), len(navs), records[1]["value"])
    return {
        "filename": f"amfi_nav_all_{obs_date.isoformat()}.txt",
        "raw_bytes": resp.content,
        "native_freq": "D",
        "records": records,
        "source_url": AMFI_NAV_URL,
    }


def _extract_nsdl_fpi(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(NSDL_FPI_LATEST_URL, session=session, timeout=25)
    tables = pd.read_html(io.StringIO(resp.text), flavor="lxml")
    if not tables:
        raise ValueError("NSDL Daily FPI page returned zero HTML tables")

    obs_date = dt.date.today()
    m_dt = re.search(r"(\d{2}-[A-Za-z]{3}-20\d{2})", resp.text)
    if m_dt:
        try:
            obs_date = dt.datetime.strptime(m_dt.group(1), "%d-%b-%Y").date()
        except ValueError:
            pass

    records: list[ObservationRecord] = []
    t0 = tables[0]
    for _, row in t0.iterrows():
        joined = " ".join(str(x) for x in row if pd.notna(x)).lower()
        nums = [_parse_float(x) for x in row if _parse_float(x) is not None]
        if "equity" in joined and "total" in joined and nums and not any(r["series_id"] == "NSDL_FPI_EQUITY_NET_CR" for r in records):
            records.append({"series_id": "NSDL_FPI_EQUITY_NET_CR", "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
        elif "debt" in joined and "total" in joined and nums and not any(r["series_id"] == "NSDL_FPI_DEBT_NET_CR" for r in records):
            records.append({"series_id": "NSDL_FPI_DEBT_NET_CR", "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})

    # Always capture total daily FPI derivative open interest (Rs Cr) from Table 2
    if len(tables) >= 2 and not tables[1].empty:
        total_oi_cr = 0.0
        for _, row in tables[1].iterrows():
            nums = [_parse_float(x) for x in row if _parse_float(x) is not None]
            if len(nums) >= 6:
                total_oi_cr += nums[-1]
        if total_oi_cr > 0:
            records.append(
                {
                    "series_id": "NSDL_FPI_DERIV_OI_CR",
                    "obs_date": obs_date,
                    "value": round(total_oi_cr, 2),
                    "base_year": "NA",
                }
            )

    if not records:
        raise ValueError("NSDL Daily FPI page parsed zero equity/debt/derivative observations")
    logger.info("NSDL Daily FPI (%s) -> %d rows", obs_date.isoformat(), len(records))
    return {
        "filename": f"nsdl_fpi_daily_{obs_date.isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "D",
        "records": records,
        "source_url": NSDL_FPI_LATEST_URL,
    }


def _extract_rbi_capital_issues_t31(session: Any) -> ExtractorBundle:
    html = fetch_with_retry(RBI_BULLETIN_URL, session=session, timeout=25).text
    m = re.search(r"https://rbidocs\.rbi\.org\.in/rdocs/Bulletin/DOCs/31T_[^\s\"'<>]+\.XLSX", html, re.I)
    if not m:
        raise ValueError("RBI Bulletin Table 31 (New Capital Issues) XLSX link not found")
    url = m.group(0)
    resp = fetch_with_retry(url, session=session, timeout=30)
    wb = openpyxl.load_workbook(io.BytesIO(resp.content), read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    obs_date = dt.date.today().replace(day=1) - dt.timedelta(days=1)
    records: list[ObservationRecord] = []
    for row in rows:
        lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        if "total" in lbl and "issues" not in lbl:
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if nums:
                records.append({"series_id": "SEBI_NEW_CAPITAL_ISSUES_CR", "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                break

    if not records:
        # Capture first numeric summary row (Equity Shares) if Total row label differs
        for row in rows[4:]:
            lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
            if "equity" in lbl:
                nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
                if nums:
                    records.append({"series_id": "SEBI_NEW_CAPITAL_ISSUES_CR", "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                    break

    if not records:
        raise ValueError("RBI Table 31 (New Capital Issues) parsed zero rows")
    logger.info("RBI Table 31 New Capital Issues -> %d rows", len(records))
    return {
        "filename": f"rbi_t31_capital_issues_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": url,
    }


def _extract_nsdl_yearwise_fpi(session: Any) -> ExtractorBundle:
    """Fetch 35-year official NSDL Financial-Year FPI Net Investment history (Equity & Debt, Rs Cr)."""
    resp = fetch_with_retry(NSDL_FPI_YEARWISE_URL, session=session, timeout=25)
    tables = pd.read_html(io.StringIO(resp.text), flavor="lxml")
    if len(tables) < 2:
        raise ValueError("NSDL Yearwise FPI page did not return expected history table")

    df = tables[1]
    records: list[ObservationRecord] = []
    for _, row in df.iterrows():
        fy_str = str(row.iloc[0] or "").strip()
        m = re.match(r"^(19\d{2}|20\d{2})-(\d{2})", fy_str)
        if not m:
            continue
        end_yr = int(m.group(1)) + 1
        obs_date = min(dt.date(end_yr, 3, 31), dt.date.today())
        eq_val = _parse_float(row.iloc[1])
        debt_val = _parse_float(row.iloc[2])
        if eq_val is not None:
            records.append({"series_id": "NSE_FII_NET_CR", "obs_date": obs_date, "value": eq_val, "base_year": "NA"})
            records.append({"series_id": "NSDL_FPI_EQUITY_FY_CR", "obs_date": obs_date, "value": eq_val, "base_year": "NA"})
        if debt_val is not None:
            records.append({"series_id": "NSDL_FPI_DEBT_FY_CR", "obs_date": obs_date, "value": debt_val, "base_year": "NA"})

    if not records:
        raise ValueError("NSDL Yearwise FPI table parsed zero financial-year rows")
    logger.info("NSDL Yearwise FPI -> %d rows", len(records))
    return {
        "filename": f"nsdl_fpi_yearwise_{dt.date.today().isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "A",
        "records": records,
        "source_url": NSDL_FPI_YEARWISE_URL,
    }


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Run AMFI Daily NAV, NSDL Daily & Historical FPI, and RBI Table 31 New Capital Issues."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        tasks = [
            ("AMFI Daily NAV", lambda: _extract_amfi_nav(session)),
            ("NSDL Daily FPI", lambda: _extract_nsdl_fpi(session)),
            ("NSDL Yearwise FPI History", lambda: _extract_nsdl_yearwise_fpi(session)),
            ("RBI T31 New Capital Issues", lambda: _extract_rbi_capital_issues_t31(session)),
        ]
        for name, fn in tasks:
            try:
                bundles.append(fn())
            except Exception as exc:
                logger.error("nsdl_sebi_amfi sub-feed FAILED [%s]: %s", name, exc)
                errors.append(f"{name}: {exc}")
    finally:
        session.close()

    if errors:
        raise PartialExtractionError(
            f"nsdl_sebi_amfi failed on {len(errors)} feed(s): " + " | ".join(errors),
            bundles=bundles,
        )
    return bundles
