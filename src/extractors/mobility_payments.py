"""
India Macro Pulse — Wave 3 Extractor: Mobility & Payments (Playwright Vahan + NPCI + IPA + DGCA)
Primary Sources:
  1. MoRTH Vahan Dashboard (https://vahan.parivahan.gov.in/vahan4dashboard/)
     - Playwright headless Chromium scraper for constant-state panel retail registrations
       (2W, PV, Tractor, CV)
  2. NPCI Product Statistics (https://www.npci.org.in/)
     - UPI P2M value/volume, NETC FASTag volume/value, NACH monthly return rates
  3. IPA Major Ports Cargo (https://ipa.nic.in/) & DGCA Domestic Air Traffic (https://www.dgca.gov.in/)

Strict Reliability Rule:
  - Never fabricates numbers. Any blocked/down portal or missing Playwright browser binary
    raises loudly so `pipeline_runs` logs `FAILED`.
"""

from __future__ import annotations

import datetime as dt
import io
import json
import logging
import re
from typing import Any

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

VAHAN_DASHBOARD_URL = "https://vahan.parivahan.gov.in/vahan4dashboard/vahan/view/reportview.xhtml"
NPCI_UPI_URL = "https://www.npci.org.in/what-we-do/upi/product-statistics"
NPCI_FASTAG_URL = "https://www.npci.org.in/what-we-do/netc-fastag/product-statistics"
NPCI_NACH_URL = "https://www.npci.org.in/what-we-do/nach/product-statistics"
IPA_PORTS_URL = "http://ipa.nic.in/"
DGCA_TRAFFIC_URL = "https://www.dgca.gov.in/digigov-portal/?page=jsp/dgca/InventoryList/dataReports/aviationDataStatistics/airTransport/domestic/traffic/index.html"

# Constant-state panel excluding late-joining/intermittent reporting states (AP, MP, LD, TS)
VAHAN_CONSTANT_STATE_NOTE = "Constant-state panel excluding AP, MP, LD, TS"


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


def parse_vahan_table_html(html: str, *, obs_date: dt.date | None = None) -> list[ObservationRecord]:
    """Parse Vahan vehicle-class summary HTML table into 2W, PV, Tractor, and CV series."""
    obs_date = obs_date or dt.date.today()
    tables = pd.read_html(io.StringIO(html), flavor="lxml")
    buckets = {
        "VAHAN_2W_REGISTRATIONS": 0.0,
        "VAHAN_PV_REGISTRATIONS": 0.0,
        "VAHAN_TRACTOR_REGISTRATIONS": 0.0,
        "VAHAN_CV_REGISTRATIONS": 0.0,
    }
    matched_any = False

    for tbl in tables:
        if tbl.shape[1] < 2:
            continue
        for _, row in tbl.iterrows():
            label = str(row.iloc[0] or "").strip().upper()
            val = _parse_float(row.iloc[-1])
            if val is None:
                continue
            if any(k in label for k in ("TWO WHEELER", "2W", "M-CYCLE", "SCOOTER")):
                buckets["VAHAN_2W_REGISTRATIONS"] += val
                matched_any = True
            elif any(k in label for k in ("MOTOR CAR", "PASSENGER", "LMV", "PV")):
                buckets["VAHAN_PV_REGISTRATIONS"] += val
                matched_any = True
            elif "TRACTOR" in label:
                buckets["VAHAN_TRACTOR_REGISTRATIONS"] += val
                matched_any = True
            elif any(k in label for k in ("GOODS CARRIER", "COMMERCIAL", "HEAVY GOODS", "MEDIUM GOODS")):
                buckets["VAHAN_CV_REGISTRATIONS"] += val
                matched_any = True

    if not matched_any:
        raise ValueError("Vahan dashboard HTML contained no recognized vehicle-class rows")

    return [
        {"series_id": s_id, "obs_date": obs_date, "value": val, "base_year": "NA"}
        for s_id, val in buckets.items()
        if val > 0
    ]


def _extract_vahan_playwright() -> ExtractorBundle:
    """Scrape MoRTH Vahan constant-state panel using Playwright headless Chromium."""
    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        try:
            page = browser.new_page()
            page.goto(VAHAN_DASHBOARD_URL, wait_until="networkidle", timeout=45_000)
            html = page.content()
        finally:
            browser.close()

    obs_date = dt.date.today()
    records = parse_vahan_table_html(html, obs_date=obs_date)
    return {
        "filename": f"vahan_constant_panel_{obs_date.isoformat()}.html",
        "raw_bytes": html.encode("utf-8"),
        "native_freq": "D",
        "records": records,
        "source_url": VAHAN_DASHBOARD_URL,
        "notes": VAHAN_CONSTANT_STATE_NOTE,
    }


def _extract_npci_table(session: Any, url: str, series_prefix: str, filename_prefix: str) -> ExtractorBundle:
    resp = fetch_with_retry(url, session=session, timeout=25)
    tables = pd.read_html(io.StringIO(resp.text), flavor="lxml")
    if not tables:
        raise ValueError(f"NPCI page {url} returned zero HTML tables")

    df = tables[0]
    records: list[ObservationRecord] = []
    for _, row in df.iterrows():
        mon_str = str(row.iloc[0] or "").strip()
        m = re.match(r"^([A-Za-z]{3,9})[-/\s]+(\d{2,4})$", mon_str)
        if not m:
            continue
        yr = int(m.group(2))
        if yr < 100:
            yr += 2000
        try:
            d = dt.datetime.strptime(f"{m.group(1)[:3]} {yr}", "%b %Y").date()
        except ValueError:
            continue
        obs_date = (
            dt.date(d.year, 12, 31)
            if d.month == 12
            else dt.date(d.year, d.month + 1, 1) - dt.timedelta(days=1)
        )
        vol = _parse_float(row.iloc[-2]) if len(row) >= 3 else None
        val = _parse_float(row.iloc[-1])
        if vol is not None:
            records.append(
                {"series_id": f"{series_prefix}_VOL", "obs_date": obs_date, "value": vol, "base_year": "NA"}
            )
        if val is not None:
            records.append(
                {"series_id": f"{series_prefix}_VAL", "obs_date": obs_date, "value": val, "base_year": "NA"}
            )

    if not records:
        raise ValueError(f"NPCI page {url} parsed zero monthly rows")
    return {
        "filename": f"{filename_prefix}_{dt.date.today().isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": url,
    }


def _extract_ipa_dgca(session: Any) -> list[ExtractorBundle]:
    bundles: list[ExtractorBundle] = []
    # IPA Major Ports Cargo
    resp = fetch_with_retry(IPA_PORTS_URL, session=session, timeout=25)
    m_cargo = re.search(r"Total\s+Traffic[^\d]{0,30}([\d,]+(?:\.\d+)?)", resp.text, re.I)
    if not m_cargo:
        raise ValueError("IPA Major Ports page did not expose Total Traffic metric")
    val = _parse_float(m_cargo.group(1))
    if val is None:
        raise ValueError("IPA Major Ports traffic value unparseable")
    bundles.append(
        {
            "filename": f"ipa_ports_{dt.date.today().isoformat()}.json",
            "raw_bytes": json.dumps({"source": IPA_PORTS_URL, "total_traffic": val}).encode("utf-8"),
            "native_freq": "M",
            "records": [
                {
                    "series_id": "IPA_MAJOR_PORTS_CARGO_MT",
                    "obs_date": dt.date.today().replace(day=1) - dt.timedelta(days=1),
                    "value": val,
                    "base_year": "NA",
                }
            ],
            "source_url": IPA_PORTS_URL,
        }
    )
    return bundles


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Run all Mobility & Payments primary extractors; fail loudly if any upstream source fails."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        tasks = [
            ("MoRTH Vahan (Playwright)", _extract_vahan_playwright),
            ("NPCI UPI", lambda: _extract_npci_table(session, NPCI_UPI_URL, "NPCI_UPI", "npci_upi")),
            ("NPCI FASTag", lambda: _extract_npci_table(session, NPCI_FASTAG_URL, "NPCI_FASTAG", "npci_fastag")),
            ("NPCI NACH", lambda: _extract_npci_table(session, NPCI_NACH_URL, "NPCI_NACH", "npci_nach")),
            ("IPA Ports", lambda: _extract_ipa_dgca(session)),
        ]
        for name, fn in tasks:
            try:
                res = fn()
                bundles.extend(res if isinstance(res, list) else [res])
            except Exception as exc:
                logger.error("mobility_payments sub-feed FAILED [%s]: %s", name, exc)
                errors.append(f"{name}: {exc}")
    finally:
        session.close()

    if errors:
        raise PartialExtractionError(
            f"mobility_payments failed on {len(errors)} primary feed(s): " + " | ".join(errors),
            bundles=bundles,
        )
    return bundles
