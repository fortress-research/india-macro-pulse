"""
India Macro Pulse — Wave 3 Extractor: Infrastructure Clearances, RERA, EPFO & CRA Rating Actions
Primary Sources:
  1. MOEFCC Parivesh Public JSON API (https://parivesh.nic.in/ua/parivesh/StatePortal/GetStatePortalData/ALL/)
     - Official Environmental / Forest / CRZ clearance order records (total & rolling 30-day counts).
  2. CRA Public Rating Rationale Feeds (CRISIL) — Upgrade/Downgrade ratio & INC count.
  3. EPFO Provisional Payroll (https://www.epfindia.gov.in/) — logs loudly if CloudFront returns 403.

Strict Reliability Rule:
  - Never bypasses WAFs or fabricates numbers. Working feeds persist while blocked portals log `FAILED`.
"""

from __future__ import annotations

import datetime as dt
import io
import logging
import re
from typing import Any
from urllib.parse import urljoin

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

PARIVESH_API_URL = "https://parivesh.nic.in/ua/parivesh/StatePortal/GetStatePortalData/ALL/"
EPFO_PAYROLL_URL = "https://www.epfindia.gov.in/site_en/Estimate_of_Payroll.php"
CRISIL_RATINGS_URL = "https://www.crisilratings.com/en/home/our-business/ratings/rating-rationale.html"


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


def parse_epfo_payroll_pdf(raw_bytes: bytes, *, obs_date: dt.date | None = None) -> list[ObservationRecord]:
    """Extract net monthly formal payroll additions from EPFO Provisional Payroll PDF."""
    text_chunks: list[str] = []
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        for page in pdf.pages[:3]:
            text_chunks.append(page.extract_text() or "")
    full_text = "\n".join(text_chunks)
    obs_date = obs_date or (dt.date.today().replace(day=1) - dt.timedelta(days=1))

    m_net = re.search(r"net\s+(?:addition|payroll)[^\d]{0,30}([\d,]+(?:\.\d+)?)\s*(lakh|crore)?", full_text, re.I)
    if not m_net:
        raise ValueError("EPFO Payroll PDF did not match net payroll addition figure")
    val = _parse_float(m_net.group(1))
    if val is None:
        raise ValueError("EPFO Payroll value unparseable")
    unit = (m_net.group(2) or "").lower()
    if unit == "crore":
        val *= 100.0
    elif not unit and val > 10_000:
        val /= 100_000.0

    return [
        {
            "series_id": "EPFO_NET_PAYROLL_LAKHS",
            "obs_date": obs_date,
            "value": round(val, 4),
            "base_year": "NA",
        }
    ]


def parse_cra_actions_html(html: str, *, obs_date: dt.date | None = None) -> list[ObservationRecord]:
    """Count daily rating upgrades, downgrades, and Issuer Not Cooperating (INC) tags from CRA HTML."""
    obs_date = obs_date or dt.date.today()
    upgrades = len(re.findall(r"\bupgraded\b|\bupgrade\b", html, re.I))
    downgrades = len(re.findall(r"\bdowngraded\b|\bdowngrade\b", html, re.I))
    inc_count = len(re.findall(r"issuer\s+not\s+cooperating|\bINC\b", html, re.I))

    if upgrades == 0 and downgrades == 0 and inc_count == 0:
        raise ValueError("CRA rating actions HTML returned zero recognized upgrade/downgrade/INC tags")

    ratio = round(upgrades / max(downgrades, 1), 4)
    return [
        {"series_id": "CRA_UPGRADES_COUNT", "obs_date": obs_date, "value": float(upgrades), "base_year": "NA"},
        {"series_id": "CRA_DOWNGRADES_COUNT", "obs_date": obs_date, "value": float(downgrades), "base_year": "NA"},
        {"series_id": "CRA_UPGRADE_DOWNGRADE_RATIO", "obs_date": obs_date, "value": ratio, "base_year": "NA"},
        {"series_id": "CRA_INC_COUNT", "obs_date": obs_date, "value": float(inc_count), "base_year": "NA"},
    ]


def _extract_parivesh(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(PARIVESH_API_URL, session=session, timeout=30)
    data = resp.json()
    if not isinstance(data, list) or not data:
        raise ValueError("Parivesh API returned empty or non-list JSON payload")

    today = dt.date.today()
    cutoff_30d = today - dt.timedelta(days=30)
    recent_30d = 0
    for item in data:
        raw_dt = str(item.get("uploadedOn") or item.get("orderDate") or "")[:10]
        try:
            d = dt.date.fromisoformat(raw_dt)
            if d >= cutoff_30d:
                recent_30d += 1
        except ValueError:
            continue

    records: list[ObservationRecord] = [
        {"series_id": "PARIVESH_EC_CLEARANCES_COUNT", "obs_date": today, "value": float(len(data)), "base_year": "NA"},
        {"series_id": "PARIVESH_CLEARANCES_30D", "obs_date": today, "value": float(recent_30d), "base_year": "NA"},
    ]
    logger.info("MOEFCC Parivesh JSON -> total=%d, recent_30d=%d", len(data), recent_30d)
    return {
        "filename": f"parivesh_clearances_{today.isoformat()}.json",
        "raw_bytes": resp.content,
        "native_freq": "W",
        "records": records,
        "source_url": PARIVESH_API_URL,
    }


def _extract_epfo(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(EPFO_PAYROLL_URL, session=session, timeout=25)
    pdfs = re.findall(r'href=["\']([^"\']+\.pdf[^"\']*)["\']', resp.text, re.I)
    if not pdfs:
        raise ValueError("EPFO Payroll page returned zero PDF links")
    pdf_url = urljoin(EPFO_PAYROLL_URL, pdfs[0])
    pdf_resp = fetch_with_retry(pdf_url, session=session, timeout=35)
    records = parse_epfo_payroll_pdf(pdf_resp.content)
    return {
        "filename": f"epfo_payroll_{dt.date.today().isoformat()}.pdf",
        "raw_bytes": pdf_resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": pdf_url,
    }


def _extract_cra(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(CRISIL_RATINGS_URL, session=session, timeout=25)
    records = parse_cra_actions_html(resp.text)
    return {
        "filename": f"cra_crisil_actions_{dt.date.today().isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "D",
        "records": records,
        "source_url": CRISIL_RATINGS_URL,
    }


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Run Parivesh JSON, CRISIL CRA, and EPFO extractors; log blocked feeds loudly."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        for name, fn in (
            ("MOEFCC Parivesh", lambda: _extract_parivesh(session)),
            ("CRA Rating Actions", lambda: _extract_cra(session)),
            ("EPFO Provisional Payroll", lambda: _extract_epfo(session)),
        ):
            try:
                bundles.append(fn())
            except Exception as exc:
                logger.error("infra_rera_cra sub-feed FAILED [%s]: %s", name, exc)
                errors.append(f"{name}: {exc}")
    finally:
        session.close()

    if errors:
        raise PartialExtractionError(
            f"infra_rera_cra failed on {len(errors)} primary feed(s): " + " | ".join(errors),
            bundles=bundles,
        )
    return bundles
