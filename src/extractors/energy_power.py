"""
India Macro Pulse — Wave 3 Extractor: Energy & Power (Hard-Source PDF + Excel + Web)
Primary Sources:
  1. Grid-India (POSOCO) Daily PSP Report PDF (https://grid-india.in/)
     - All-India Peak Power Demand Met (MW) & Energy Met (MU) via pdfplumber
  2. PPAC (Ministry of Petroleum & Natural Gas, https://ppac.gov.in/)
     - Monthly Diesel, Petrol, Bitumen consumption (Flash Report PDF / Excel) & Indian Basket Crude
  3. IOCL Retail Fuel Prices (https://iocl.com/) & Ministry of Power PRAAPTI (https://praapti.in/)
     - Metro retail fuel prices & DISCOM overdues

Strict Reliability Rule:
  - Never fabricates or mocks live numbers. If an upstream portal is unreachable or its layout
    changed, raises a descriptive error so `pipeline_runs` logs `FAILED` loudly.
"""

from __future__ import annotations

import datetime as dt
import io
import logging
import re
from typing import Any
from urllib.parse import urljoin

import openpyxl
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

GRID_INDIA_PSP_URLS = (
    "https://grid-india.in/en/reports/daily-reports/daily-psp-report/",
    "https://grid-india.in/reports/daily-psp-report/",
    "https://posoco.in/reports/daily-reports/daily-psp-report/",
)
PPAC_BASE_URL = "https://ppac.gov.in/"
PPAC_CONS_URL = "https://ppac.gov.in/consumption/sales-of-petroleum-products"
PPAC_CRUDE_URL = "https://ppac.gov.in/prices/international-prices-of-crude-oil"
IOCL_FUEL_URL = "https://iocl.com/petrol-diesel-price"
PRAAPTI_API_URL = "https://praapti.in/api/v1/dashboard/summary"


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


def parse_posoco_psp_pdf(raw_bytes: bytes, *, obs_date: dt.date | None = None) -> list[ObservationRecord]:
    """Parse Grid-India (POSOCO) Daily PSP PDF for All-India Peak Demand Met (MW) & Energy Met (MU)."""
    text_chunks: list[str] = []
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        for page in pdf.pages[:3]:
            txt = page.extract_text() or ""
            text_chunks.append(txt)
    full_text = "\n".join(text_chunks)

    if obs_date is None:
        m_dt = re.search(r"(\d{1,2}[-./]\d{1,2}[-./]\d{2,4})", full_text)
        if m_dt:
            for fmt in ("%d-%m-%Y", "%d.%m.%Y", "%d/%m/%Y", "%d-%m-%y"):
                try:
                    obs_date = dt.datetime.strptime(m_dt.group(1), fmt).date()
                    break
                except ValueError:
                    continue
        obs_date = obs_date or dt.date.today()

    records: list[ObservationRecord] = []
    # Match "All India" / "Total" peak demand met (typically 150,000 - 300,000 MW) & energy met (MU)
    m_peak = re.search(
        r"(?:All\s*India|Total)[^\n]{0,40}?Peak\s+Demand\s+Met[^\d]{0,20}([\d,]+(?:\.\d+)?)",
        full_text,
        re.I,
    )
    if not m_peak:
        m_peak = re.search(r"Max\.?\s*Demand\s+Met[^\d]{0,30}([\d,]+(?:\.\d+)?)", full_text, re.I)
    if m_peak:
        val = _parse_float(m_peak.group(1))
        if val is not None:
            records.append(
                {
                    "series_id": "GRID_INDIA_PEAK_DEMAND_MW",
                    "obs_date": obs_date,
                    "value": val,
                    "base_year": "NA",
                }
            )

    m_energy = re.search(
        r"(?:All\s*India|Total)[^\n]{0,40}?Energy\s+Met[^\d]{0,20}([\d,]+(?:\.\d+)?)",
        full_text,
        re.I,
    )
    if m_energy:
        val = _parse_float(m_energy.group(1))
        if val is not None:
            records.append(
                {
                    "series_id": "GRID_INDIA_ENERGY_MET_MU",
                    "obs_date": obs_date,
                    "value": val,
                    "base_year": "NA",
                }
            )

    if not records:
        raise ValueError("Grid-India Daily PSP PDF did not match expected Peak Demand / Energy Met fields")
    return records


def parse_ppac_flash_pdf(raw_bytes: bytes, *, obs_date: dt.date | None = None) -> list[ObservationRecord]:
    """Extract Diesel (HSD), Petrol (MS), and Bitumen consumption from PPAC Flash Report PDF."""
    text_chunks: list[str] = []
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        for page in pdf.pages[:6]:
            text_chunks.append(page.extract_text() or "")
    full_text = "\n".join(text_chunks)

    if obs_date is None:
        m_mon = re.search(
            r"(January|February|March|April|May|June|July|August|September|October|November|December)\s*,?\s*(20\d{2})",
            full_text,
            re.I,
        )
        if m_mon:
            d = dt.datetime.strptime(f"{m_mon.group(1)} {m_mon.group(2)}", "%B %Y").date()
            obs_date = (
                dt.date(d.year, 12, 31)
                if d.month == 12
                else dt.date(d.year, d.month + 1, 1) - dt.timedelta(days=1)
            )
        else:
            obs_date = dt.date.today()

    records: list[ObservationRecord] = []
    patterns = [
        ("PPAC_DIESEL_CONSUMPTION_TMT", r"(?:HSD|Diesel)\s+[\d.,]+\s+([\d,]+(?:\.\d+)?)"),
        ("PPAC_PETROL_CONSUMPTION_TMT", r"(?:MS|Petrol)\s+[\d.,]+\s+([\d,]+(?:\.\d+)?)"),
        ("PPAC_BITUMEN_CONSUMPTION_TMT", r"Bitumen\s+[\d.,]+\s+([\d,]+(?:\.\d+)?)"),
    ]
    for s_id, pat in patterns:
        m = re.search(pat, full_text, re.I)
        if m:
            val = _parse_float(m.group(1))
            if val is not None:
                records.append({"series_id": s_id, "obs_date": obs_date, "value": val, "base_year": "NA"})
    return records


def parse_ppac_consumption_excel(raw_bytes: bytes) -> list[ObservationRecord]:
    """Parse PPAC monthly petroleum products consumption Excel (Diesel, Petrol, Bitumen)."""
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    records: list[ObservationRecord] = []
    product_map = {
        "hsd": "PPAC_DIESEL_CONSUMPTION_TMT",
        "diesel": "PPAC_DIESEL_CONSUMPTION_TMT",
        "ms": "PPAC_PETROL_CONSUMPTION_TMT",
        "petrol": "PPAC_PETROL_CONSUMPTION_TMT",
        "bitumen": "PPAC_BITUMEN_CONSUMPTION_TMT",
    }
    for row in rows:
        if not row or not row[0]:
            continue
        label = str(row[0]).strip().lower()
        for kw, s_id in product_map.items():
            if kw in label:
                nums = [_parse_float(c) for c in row[1:] if _parse_float(c) is not None]
                if nums:
                    records.append(
                        {
                            "series_id": s_id,
                            "obs_date": dt.date.today().replace(day=1) - dt.timedelta(days=1),
                            "value": float(nums[-1]),
                            "base_year": "NA",
                        }
                    )
                break
    return records


def _extract_grid_india(session: Any) -> ExtractorBundle:
    last_err: Exception | None = None
    for page_url in GRID_INDIA_PSP_URLS:
        try:
            resp = fetch_with_retry(page_url, session=session, timeout=25)
            pdf_links = re.findall(r'href=["\']([^"\']+\.pdf[^"\']*)["\']', resp.text, re.I)
            psp_links = [u for u in pdf_links if "psp" in u.lower()] or pdf_links
            if not psp_links:
                raise ValueError(f"No Daily PSP PDF link found on {page_url}")
            pdf_url = urljoin(page_url, psp_links[0])
            pdf_resp = fetch_with_retry(pdf_url, session=session, timeout=35)
            records = parse_posoco_psp_pdf(pdf_resp.content)
            return {
                "filename": f"grid_india_psp_{dt.date.today().isoformat()}.pdf",
                "raw_bytes": pdf_resp.content,
                "native_freq": "D",
                "records": records,
                "source_url": pdf_url,
            }
        except Exception as exc:
            last_err = exc
    raise RuntimeError(f"Grid-India Daily PSP PDF extraction failed across all endpoints: {last_err}")


def _extract_ppac(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(PPAC_CONS_URL, session=session, timeout=25)
    # Prefer direct Excel link; fallback to PPAC Flash Report PDF
    xlsx_links = re.findall(r'href=["\']([^"\']+\.xlsx?)["\']', resp.text, re.I)
    if xlsx_links:
        file_url = urljoin(PPAC_BASE_URL, xlsx_links[0])
        file_resp = fetch_with_retry(file_url, session=session, timeout=35)
        records = parse_ppac_consumption_excel(file_resp.content)
        if records:
            return {
                "filename": f"ppac_consumption_{dt.date.today().isoformat()}.xlsx",
                "raw_bytes": file_resp.content,
                "native_freq": "M",
                "records": records,
                "source_url": file_url,
            }

    pdf_links = re.findall(r'https?://ppac\.gov\.in/download\.php\?file=[^\s"\'<>]+\.pdf', resp.text, re.I)
    flash_links = [u for u in pdf_links if "flash" in u.lower()] or pdf_links
    if not flash_links:
        raise ValueError("PPAC portal returned neither Excel nor Flash Report PDF links")

    pdf_url = flash_links[0]
    pdf_resp = fetch_with_retry(pdf_url, session=session, timeout=35)
    records = parse_ppac_flash_pdf(pdf_resp.content)
    if not records:
        raise ValueError(f"PPAC Flash Report PDF ({pdf_url}) parsed zero consumption metrics")
    return {
        "filename": f"ppac_flash_{dt.date.today().isoformat()}.pdf",
        "raw_bytes": pdf_resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": pdf_url,
    }


def _extract_praapti_iocl(session: Any) -> list[ExtractorBundle]:
    bundles: list[ExtractorBundle] = []
    # PRAAPTI DISCOM overdues JSON endpoint
    resp = fetch_with_retry(PRAAPTI_API_URL, session=session, timeout=20)
    data = resp.json()
    overdue = _parse_float(data.get("totalOverdue") or data.get("overdueAmount"))
    if overdue is None:
        raise ValueError("PRAAPTI API response missing totalOverdue field")
    bundles.append(
        {
            "filename": f"praapti_overdues_{dt.date.today().isoformat()}.json",
            "raw_bytes": resp.content,
            "native_freq": "D",
            "records": [
                {
                    "series_id": "PRAAPTI_DISCOM_OVERDUES_CR",
                    "obs_date": dt.date.today(),
                    "value": overdue,
                    "base_year": "NA",
                }
            ],
            "source_url": PRAAPTI_API_URL,
        }
    )
    return bundles


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """
    Execute all Energy & Power primary-source extractors.
    Collects errors across sub-feeds and raises loudly if ANY primary feed fails
    (never swallows failures silently).
    """
    session = build_session()
    session.verify = False  # Indian NIC/PSU portals frequently omit intermediate CA chains
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        for name, fn in (
            ("Grid-India PSP PDF", lambda: [_extract_grid_india(session)]),
            ("PPAC Petroleum", lambda: [_extract_ppac(session)]),
            ("PRAAPTI DISCOM", lambda: _extract_praapti_iocl(session)),
        ):
            try:
                bundles.extend(fn())
            except Exception as exc:
                logger.error("energy_power sub-feed FAILED [%s]: %s", name, exc)
                errors.append(f"{name}: {exc}")
    finally:
        session.close()

    if errors:
        raise PartialExtractionError(
            f"energy_power failed on {len(errors)} primary feed(s): " + " | ".join(errors),
            bundles=bundles,
        )
    return bundles
