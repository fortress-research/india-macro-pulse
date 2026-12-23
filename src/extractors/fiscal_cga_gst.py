"""
India Macro Pulse — Wave 2 Extractor: Fiscal, CGA Monthly Accounts & State Borrowings
Primary Sources:
  1. Controller General of Accounts (CGA), Ministry of Finance — Union Government Accounts at a Glance
     published via RBI Monthly Bulletin Table 24 (`https://www.rbi.org.in/Scripts/BS_ViewBulletin.aspx`):
     - Central Capital Expenditure (Rs Cr & % of BE)
     - Revenue Expenditure, Interest Payments, and Capex-to-Revex Ratio
     - Fiscal Deficit (Rs Cr & % of BE), Primary Deficit, Net Tax Revenue, Revenue Receipts
  2. State Government Market Borrowings via RBI Monthly Bulletin Table 51.
"""

from __future__ import annotations

import datetime as dt
import io
import logging
import re
from typing import Any

import openpyxl

from src.extractors.base import (
    ExtractorBundle,
    ObservationRecord,
    PartialExtractionError,
    build_session,
    fetch_with_retry,
)

logger = logging.getLogger(__name__)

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


def _month_end(year: int, month: int) -> dt.date:
    if month == 12:
        return dt.date(year, 12, 31)
    return dt.date(year, month + 1, 1) - dt.timedelta(days=1)


def _find_table_url(bulletin_html: str, table_prefix: str) -> str:
    pat = rf"https://rbidocs\.rbi\.org\.in/rdocs/Bulletin/DOCs/{re.escape(table_prefix)}T_[^\s\"'<>]+\.XLSX"
    m = re.search(pat, bulletin_html, re.I)
    if not m:
        raise ValueError(f"RBI Bulletin Table {table_prefix} XLSX link not found")
    return m.group(0)


def _extract_cga_union_accounts_t24(session: Any, html: str) -> ExtractorBundle:
    url = _find_table_url(html, "24")
    resp = fetch_with_retry(url, session=session, timeout=30)
    wb = openpyxl.load_workbook(io.BytesIO(resp.content), read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    # Header: "April – September" and "2026-27 (Actuals)" -> Sep 30, 2026
    obs_date = dt.date.today().replace(day=1) - dt.timedelta(days=1)
    header_text = " ".join(str(c) for r in rows[:6] for c in r if c is not None)
    m_fy = re.search(r"(20\d{2})-(\d{2})\s*\(Actuals\)", header_text)
    m_span = re.search(r"April\s*[–-]\s*([A-Za-z]+)", header_text, re.I)
    if m_fy and m_span:
        start_yr = int(m_fy.group(1))
        try:
            mon = dt.datetime.strptime(m_span.group(1)[:3], "%b").month
            yr = start_yr if mon >= 4 else start_yr + 1
            obs_date = _month_end(yr, mon)
        except ValueError:
            pass

    # Row nums: [BE, CurrFY_Actuals, PrevFY_Actuals, CurrFY_%BE, PrevFY_%BE]
    targets = [
        ("1. revenue receipts", "CGA_REVENUE_RECEIPTS_CR", None),
        ("1.1 tax revenue", "CGA_NET_TAX_REVENUE_CR", None),
        ("4. revenue expenditure", "CGA_REVENUE_EXPENDITURE_CR", None),
        ("4.1 interest payments", "CGA_INTEREST_PAYMENTS_CR", None),
        ("5. capital expenditure", "CGA_CENTRAL_CAPEX_CR", "CGA_CENTRAL_CAPEX_PCT_BE"),
        ("8. fiscal deficit", "CGA_FISCAL_DEFICIT_CR", "CGA_FISCAL_DEFICIT_PCT_BE"),
        ("9. gross primary deficit", "CGA_PRIMARY_DEFICIT_CR", None),
    ]
    records: list[ObservationRecord] = []
    seen: set[str] = set()
    capex_val: float | None = None
    revex_val: float | None = None

    for row in rows:
        lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        for prefix, abs_id, pct_id in targets:
            if lbl.startswith(prefix) and abs_id not in seen:
                nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
                if len(nums) >= 4:
                    records.append({"series_id": abs_id, "obs_date": obs_date, "value": nums[1], "base_year": "NA"})
                    seen.add(abs_id)
                    if pct_id:
                        records.append({"series_id": pct_id, "obs_date": obs_date, "value": nums[3], "base_year": "NA"})
                    if abs_id == "CGA_CENTRAL_CAPEX_CR":
                        capex_val = nums[1]
                    elif abs_id == "CGA_REVENUE_EXPENDITURE_CR":
                        revex_val = nums[1]
                    elif abs_id == "CGA_NET_TAX_REVENUE_CR" and nums[2] > 0:
                        tax_yoy = round(((nums[1] / nums[2]) - 1.0) * 100.0, 2)
                        records.append({"series_id": "CGA_DIRECT_TAX_BUOYANCY", "obs_date": obs_date, "value": tax_yoy, "base_year": "NA"})
                break

    if capex_val is not None and revex_val and revex_val > 0:
        records.append(
            {
                "series_id": "CGA_CAPEX_REVEX_RATIO",
                "obs_date": obs_date,
                "value": round(capex_val / revex_val, 4),
                "base_year": "NA",
            }
        )

    if not records:
        raise ValueError("CGA Union Government Accounts (RBI Table 24) parsed zero rows")
    logger.info("CGA Union Accounts T24 (%s) -> %d rows", obs_date.isoformat(), len(records))
    return {
        "filename": f"cga_union_accounts_t24_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": url,
    }


def _extract_rbi_combined_govt_t48(session: Any, html: str) -> ExtractorBundle:
    """Parse RBI Bulletin Table 48 (Combined Central & State Government Disbursements & Capex)."""
    url = _find_table_url(html, "48")
    resp = fetch_with_retry(url, session=session, timeout=30)
    wb = openpyxl.load_workbook(io.BytesIO(resp.content), read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    obs_date = dt.date(2025, 3, 31)
    records: list[ObservationRecord] = []
    for row in rows:
        lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
        if lbl.startswith("1.1.2 capital") and nums:
            records.append({"series_id": "CAG_STATE_CAPEX_CR", "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
        elif lbl.startswith("1. total disbursements") and nums:
            records.append({"series_id": "RBI_GEN_GOVT_DISBURSEMENTS_CR", "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})

    if not records:
        raise ValueError("RBI Table 48 (Combined Govt Finances) parsed zero rows")
    return {
        "filename": f"rbi_t48_combined_govt_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "A",
        "records": records,
        "source_url": url,
    }


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Extract CGA Union Government Accounts (Table 24) and Combined Govt Finances (Table 48)."""
    session = build_session()
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        bulletin_html = fetch_with_retry(RBI_BULLETIN_URL, session=session, timeout=25).text
        for name, fn in (
            ("CGA Union Accounts T24", lambda: _extract_cga_union_accounts_t24(session, bulletin_html)),
            ("RBI Combined Govt T48", lambda: _extract_rbi_combined_govt_t48(session, bulletin_html)),
        ):
            try:
                bundles.append(fn())
            except Exception as exc:
                logger.error("fiscal_cga_gst sub-feed FAILED [%s]: %s", name, exc)
                errors.append(f"{name}: {exc}")
    finally:
        session.close()

    if errors:
        raise PartialExtractionError(
            f"fiscal_cga_gst failed on {len(errors)} feed(s): " + " | ".join(errors),
            bundles=bundles,
        )
    return bundles
