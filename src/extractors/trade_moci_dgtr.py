"""
India Macro Pulse — Wave 3 Extractor: Trade, FDI & Dumping (MoCI TradeStat + DPIIT + DGTR)
Primary Sources:
  1. MoCI / DGCIS TradeStat (https://tradestat.commerce.gov.in/eidb/commodity_wise_import)
     - Submits official CSRF-tokenized form POST for 2-digit HS commodity imports (US$ Million),
       extracting HS 84 (Machinery), HS 85 (Electrical Capital Goods), and Total Imports.
  2. DPIIT Quarterly FDI Fact Sheet (https://dpiit.gov.in/publications/fdi-statistics)
  3. DGTR Anti-Dumping & Safeguard Duty Notifications (https://www.dgtr.gov.in/)

Strict Reliability Rule:
  - Never bypasses WAFs or fabricates numbers. TradeStat ingests live while any WAF/503 portal
    raises via `PartialExtractionError` so failures remain loud in `pipeline_runs`.
"""

from __future__ import annotations

import datetime as dt
import io
import logging
import re
from typing import Any
from urllib.parse import urljoin

import pandas as pd
import pdfplumber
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
DPIIT_FDI_URL = "https://dpiit.gov.in/publications/fdi-statistics"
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


def parse_tradestat_hs_html(html: str, *, obs_date: dt.date | None = None) -> list[ObservationRecord]:
    """Parse MoCI TradeStat 2-digit HS import table for HS 84, HS 85, and Total Imports (US$ Mn)."""
    obs_date = obs_date or (dt.date.today().replace(day=1) - dt.timedelta(days=1))
    tables = pd.read_html(io.StringIO(html), flavor="lxml")
    records: list[ObservationRecord] = []
    hs84_val: float | None = None
    hs85_val: float | None = None

    for tbl in tables:
        cols = [str(c).strip() for c in tbl.columns]
        if "HSCode" not in cols and tbl.shape[1] < 6:
            continue
        # TradeStat table columns: S.No., HSCode, Commodity, PrevFY, %Share, CurrFY, %Share, %Growth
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

    # Select latest available financial year option from Eidb_YearCwi dropdown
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

    obs_date = dt.date(int(latest_yr) + 1, 3, 31) if dt.date.today() >= dt.date(int(latest_yr) + 1, 3, 31) else dt.date.today().replace(day=1) - dt.timedelta(days=1)
    records = parse_tradestat_hs_html(post_resp.text, obs_date=obs_date)
    logger.info("MoCI TradeStat HS 84/85 (FY %s) -> %d rows", latest_yr, len(records))
    return {
        "filename": f"moci_tradestat_hs84_85_{latest_yr}.html",
        "raw_bytes": post_resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": TRADESTAT_URL,
    }


def _extract_dpiit_fdi(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(DPIIT_FDI_URL, session=session, timeout=25)
    pdfs = re.findall(r'href=["\']([^"\']+\.pdf[^"\']*)["\']', resp.text, re.I)
    if not pdfs:
        raise ValueError("DPIIT FDI Statistics page returned zero PDF links (or WAF blocked)")
    pdf_url = urljoin(DPIIT_FDI_URL, pdfs[0])
    pdf_resp = fetch_with_retry(pdf_url, session=session, timeout=35)

    text_chunks: list[str] = []
    with pdfplumber.open(io.BytesIO(pdf_resp.content)) as pdf:
        for page in pdf.pages[:4]:
            text_chunks.append(page.extract_text() or "")
    full_text = "\n".join(text_chunks)

    m_fdi = re.search(r"Total\s+FDI\s+Inflows[^\d]{0,40}([\d,]+(?:\.\d+)?)", full_text, re.I)
    if not m_fdi:
        raise ValueError(f"DPIIT FDI Fact Sheet PDF ({pdf_url}) did not match Total FDI Inflows")
    val = _parse_float(m_fdi.group(1))
    if val is None:
        raise ValueError("DPIIT FDI value unparseable")

    return {
        "filename": f"dpiit_fdi_{dt.date.today().isoformat()}.pdf",
        "raw_bytes": pdf_resp.content,
        "native_freq": "Q",
        "records": [
            {
                "series_id": "DPIIT_FDI_GROSS_INFLOWS_USD_MN",
                "obs_date": dt.date.today().replace(day=1) - dt.timedelta(days=1),
                "value": val,
                "base_year": "NA",
            }
        ],
        "source_url": pdf_url,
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
    """Run MoCI TradeStat, DPIIT FDI, and DGTR extractors; log upstream WAF/503 loudly."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        for name, fn in (
            ("MoCI TradeStat", lambda: _extract_tradestat(session)),
            ("DPIIT FDI Fact Sheet", lambda: _extract_dpiit_fdi(session)),
            ("DGTR Duty Pipeline", lambda: _extract_dgtr_pipeline(session)),
        ):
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
