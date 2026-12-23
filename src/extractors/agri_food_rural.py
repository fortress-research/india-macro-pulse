"""
India Macro Pulse — Wave 3 Extractor: Agriculture, Food Prices & Rural (Hard-Source PDF + Web)
Primary Sources:
  1. CWC Weekly Reservoir Storage Bulletin PDF (https://cwc.gov.in/en/reservoir-level-storage-bulletin)
     - Selects newest dated `bulletin-*.pdf` / `fb-*.pdf` (ignoring administrative PDFs),
       parses Page 3 Brief Note for All-India live storage (BCM), % of total live capacity (FRL),
       % of Normal (10Y avg), and % of Last Year via `pdfplumber`.
  2. Dept. of Consumer Affairs (DCA Price Monitoring Cell, https://fcainfoweb.nic.in/)
     - Daily retail food prices (Tomato, Onion, Potato, Tur Dal, Mustard Oil).
  3. FCI Central Pool Stocks (https://fci.gov.in/stocks.php?view=46) — fails loudly if FCI SPA
     does not expose public HTML stock tables (never fabricated).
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

CWC_RESERVOIR_URLS = (
    "https://cwc.gov.in/en/reservoir-level-storage-bulletin",
    "https://cwc.gov.in/reservoir-level-storage-bulletin",
)
DCA_FOOD_URL = "https://fcainfoweb.nic.in/reports/report_menu_web.aspx"
FCI_STOCKS_URL = "https://fci.gov.in/stocks.php?view=46"


def _parse_float(val: Any) -> float | None:
    if val is None:
        return None
    s = str(val).replace(",", "").replace("%", "").strip()
    if not s or s.lower() in {"-", "na", "n/a", "nil"}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def parse_cwc_reservoir_pdf(raw_bytes: bytes, *, obs_date: dt.date | None = None) -> list[ObservationRecord]:
    """Parse CWC Weekly Reservoir Storage PDF (Brief Note on pages 1-4) for All-India storage metrics."""
    text_chunks: list[str] = []
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        for page in pdf.pages[:4]:
            text_chunks.append(page.extract_text() or "")
    full_text = re.sub(r"\s+", " ", " ".join(text_chunks))

    if obs_date is None:
        m_dt = re.search(r"dated\s+(\d{1,2}\.\d{1,2}\.\d{4})", full_text, re.I)
        if not m_dt:
            m_dt = re.search(r"AS ON\s+(\d{1,2}\.\d{1,2}\.\d{4})", full_text, re.I)
        if m_dt:
            obs_date = dt.datetime.strptime(m_dt.group(1), "%d.%m.%Y").date()
        else:
            obs_date = dt.date.today()

    records: list[ObservationRecord] = []

    m_bcm = re.search(r"live\s+storage\s+available\s+in\s+these\s+reservoirs\s+is\s+([\d.]+)\s*BCM", full_text, re.I)
    if m_bcm:
        val = _parse_float(m_bcm.group(1))
        if val is not None:
            records.append({"series_id": "CWC_RESERVOIR_LIVE_BCM", "obs_date": obs_date, "value": val, "base_year": "NA"})

    m_frl = re.search(r"which\s+is\s+([\d.]+)\s*%\s+of\s+total\s+live\s+storage\s+capacity", full_text, re.I)
    if not m_frl:
        m_frl = re.search(r"live\s+storage\s+available[^\d]{0,30}([\d.]+)\s*%", full_text, re.I)
    if m_frl:
        val = _parse_float(m_frl.group(1))
        if val is not None:
            records.append(
                {"series_id": "CWC_RESERVOIR_LIVE_PCT_FRL", "obs_date": obs_date, "value": val, "base_year": "NA"}
            )

    m_norm = re.search(r"([\d.]+)\s*%\s+of\s+(?:the\s+)?Normal\s+storage", full_text, re.I)
    if m_norm:
        val = _parse_float(m_norm.group(1))
        if val is not None:
            records.append(
                {"series_id": "CWC_RESERVOIR_PCT_10Y_AVG", "obs_date": obs_date, "value": val, "base_year": "NA"}
            )

    m_ly = re.search(r"([\d.]+)\s*%\s+of\s+the\s+live\s+storage\s+of\s+corresponding\s+period\s+of\s+last\s+year", full_text, re.I)
    if m_ly:
        val = _parse_float(m_ly.group(1))
        if val is not None:
            records.append(
                {"series_id": "CWC_RESERVOIR_PCT_LAST_YR", "obs_date": obs_date, "value": val, "base_year": "NA"}
            )

    if not records:
        raise ValueError("CWC Reservoir Bulletin PDF did not match live storage % fields")
    return records


def _extract_cwc_reservoir(session: Any) -> ExtractorBundle:
    last_err: Exception | None = None
    for url in CWC_RESERVOIR_URLS:
        try:
            resp = fetch_with_retry(url, session=session, timeout=25)
            pdfs = re.findall(r'href=["\']([^"\']+\.pdf[^"\']*)["\']', resp.text, re.I)
            dated: list[tuple[str, str]] = []
            for p_link in pdfs:
                fname = p_link.split("/")[-1].lower()
                if "bulletin" not in fname and not fname.startswith("fb-"):
                    continue
                m = re.search(r"(\d{2})-?(\d{2})-?(\d{4})", fname)
                if m:
                    dated.append((f"{m.group(3)}{m.group(2)}{m.group(1)}", urljoin(url, p_link)))
            dated.sort(reverse=True)
            if not dated:
                raise ValueError(f"No dated CWC reservoir bulletin PDF found on {url}")

            pdf_url = dated[0][1]
            pdf_resp = fetch_with_retry(pdf_url, session=session, timeout=35)
            records = parse_cwc_reservoir_pdf(pdf_resp.content)
            obs_tag = records[0]["obs_date"].isoformat() if isinstance(records[0]["obs_date"], dt.date) else dt.date.today().isoformat()
            logger.info("CWC Reservoir Bulletin (%s) -> %d rows", obs_tag, len(records))
            return {
                "filename": f"cwc_reservoir_{obs_tag}.pdf",
                "raw_bytes": pdf_resp.content,
                "native_freq": "W",
                "records": records,
                "source_url": pdf_url,
            }
        except Exception as exc:
            last_err = exc
    raise RuntimeError(f"CWC Reservoir Bulletin failed: {last_err}")


def _extract_fci_stocks(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(FCI_STOCKS_URL, session=session, timeout=25)
    tables = pd.read_html(io.StringIO(resp.text), flavor="lxml")
    records: list[ObservationRecord] = []
    obs_date = dt.date.today().replace(day=1) - dt.timedelta(days=1)

    for tbl in tables:
        for _, row in tbl.iterrows():
            label = str(row.iloc[0] or "").strip().lower()
            if "total" in label and len(row) >= 3:
                rice = _parse_float(row.iloc[1])
                wheat = _parse_float(row.iloc[2])
                if rice is not None:
                    records.append(
                        {"series_id": "FCI_CENTRAL_POOL_RICE_LMT", "obs_date": obs_date, "value": rice, "base_year": "NA"}
                    )
                if wheat is not None:
                    records.append(
                        {"series_id": "FCI_CENTRAL_POOL_WHEAT_LMT", "obs_date": obs_date, "value": wheat, "base_year": "NA"}
                    )
                break
        if records:
            break

    if not records:
        raise ValueError("FCI Central Pool Stocks page parsed zero rice/wheat stock rows")
    return {
        "filename": f"fci_stocks_{dt.date.today().isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": FCI_STOCKS_URL,
    }


def _extract_dca_food(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(DCA_FOOD_URL, session=session, timeout=25)
    tables = pd.read_html(io.StringIO(resp.text), flavor="lxml")
    targets = {
        "tomato": "DCA_RETAIL_TOMATO_INR_KG",
        "onion": "DCA_RETAIL_ONION_INR_KG",
        "potato": "DCA_RETAIL_POTATO_INR_KG",
        "tur": "DCA_RETAIL_TUR_DAL_INR_KG",
        "mustard oil": "DCA_RETAIL_MUSTARD_OIL_INR_KG",
    }
    records: list[ObservationRecord] = []
    obs_date = dt.date.today()

    for tbl in tables:
        for _, row in tbl.iterrows():
            label = str(row.iloc[0] or "").strip().lower()
            for kw, s_id in targets.items():
                if kw in label:
                    val = _parse_float(row.iloc[-1])
                    if val is not None:
                        records.append({"series_id": s_id, "obs_date": obs_date, "value": val, "base_year": "NA"})
                    break

    if not records:
        raise ValueError("DCA Price Monitoring portal returned zero retail food price rows")
    return {
        "filename": f"dca_retail_food_{obs_date.isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "D",
        "records": records,
        "source_url": DCA_FOOD_URL,
    }


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Run CWC Reservoir PDF, DCA Retail Food, and FCI Central Pool Stocks extractors."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        for name, fn in (
            ("CWC Reservoir PDF", lambda: _extract_cwc_reservoir(session)),
            ("DCA Daily Retail Food", lambda: _extract_dca_food(session)),
            ("FCI Foodgrain Stocks", lambda: _extract_fci_stocks(session)),
        ):
            try:
                bundles.append(fn())
            except Exception as exc:
                logger.error("agri_food_rural sub-feed FAILED [%s]: %s", name, exc)
                errors.append(f"{name}: {exc}")
    finally:
        session.close()

    if errors:
        raise PartialExtractionError(
            f"agri_food_rural failed on {len(errors)} primary feed(s): " + " | ".join(errors),
            bundles=bundles,
        )
    return bundles
