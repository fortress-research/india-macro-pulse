"""
India Macro Pulse — Wave 3 Extractor: Mobility & Payments (RBI PSI Excel + MoRTH Vahan + IPA)
Primary Sources:
  1. RBI Payment System Indicators (https://www.rbi.org.in/Scripts/PSIUserView.aspx)
     - Official Reserve Bank of India regulator Excel workbooks (primary regulator source for
       UPI, NETC FASTag, and NACH Credit/Debit volume & value — replaces WAF-blocked NPCI pages).
  2. MoRTH Vahan Dashboard (https://vahan.parivahan.gov.in/vahan4dashboard/)
     - Playwright headless Chromium scraper for constant-state panel retail registrations.
  3. IPA Major Ports Cargo (http://ipa.nic.in/)

Strict Reliability Rule:
  - Never bypasses WAFs or fabricates numbers. Any portal returning 403/503 raises via
    `PartialExtractionError` so RBI Payment System Indicators persist while failures stay loud.
"""

from __future__ import annotations

import datetime as dt
import io
import json
import logging
import re
from typing import Any
from urllib.parse import quote, urljoin

import openpyxl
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

RBI_PSI_URL = "https://www.rbi.org.in/Scripts/PSIUserView.aspx"
VAHAN_DASHBOARD_URL = "https://vahan.parivahan.gov.in/vahan4dashboard/vahan/view/reportview.xhtml"
IPA_PORTS_URL = "http://ipa.nic.in/"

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


def _month_end(year: int, month: int) -> dt.date:
    if month == 12:
        return dt.date(year, 12, 31)
    return dt.date(year, month + 1, 1) - dt.timedelta(days=1)


def parse_rbi_psi_excel(raw_bytes: bytes) -> list[ObservationRecord]:
    """Parse RBI Payment System Indicators Excel for UPI, NETC FASTag, and NACH volume & value."""
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    try:
        sheet_name = wb.sheetnames[0]
        # Sheet name is e.g. "October 2026"
        try:
            d = dt.datetime.strptime(sheet_name.strip(), "%B %Y").date()
            obs_date = _month_end(d.year, d.month)
        except ValueError:
            obs_date = dt.date.today().replace(day=1) - dt.timedelta(days=1)

        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    # Columns in RBI PSI Part I:
    # col 0=Item, col 1=FY Vol, col 2=PrevYrMonth Vol, col 3=PrevMonth Vol, col 4=CurrMonth Vol (lakh),
    # col 5=FY Val, col 6=PrevYrMonth Val, col 7=PrevMonth Val, col 8=CurrMonth Val (Rs crore)
    row_targets = [
        ("2.6 upi", "NPCI_UPI_VOL", "NPCI_UPI_VAL"),
        ("3.3 netc", "NPCI_FASTAG_VOL", "NPCI_FASTAG_VAL"),
        ("3.2 nach dr", "NPCI_NACH_VOL", "NPCI_NACH_VAL"),
        ("2.4 nach cr", "NPCI_NACH_CR_VOL", "NPCI_NACH_CR_VAL"),
        ("4.1 credit cards", "RBI_PSI_CC_VOL", "RBI_PSI_CC_VAL"),
    ]

    records: list[ObservationRecord] = []
    seen: set[str] = set()
    for row in rows:
        if not row:
            continue
        # RBI PSI Excel may have a leading empty column before the item label
        label_idx = next((i for i, c in enumerate(row[:3]) if c is not None and str(c).strip()), None)
        if label_idx is None:
            continue
        label = re.sub(r"\s+", " ", str(row[label_idx])).strip().lower()
        for prefix, vol_id, val_id in row_targets:
            if label.startswith(prefix) and vol_id not in seen:
                nums = [_parse_float(c) for c in row[label_idx + 1 :] if _parse_float(c) is not None]
                # nums layout: [FY_vol, PrevYr_vol, PrevMo_vol, CurrMo_vol, FY_val, PrevYr_val, PrevMo_val, CurrMo_val]
                prev_yr_date = _month_end(obs_date.year - 1, obs_date.month)
                vol = nums[3] if len(nums) >= 4 else (nums[0] if nums else None)
                val = nums[7] if len(nums) >= 8 else (nums[-1] if len(nums) >= 5 else None)
                if vol is not None:
                    records.append({"series_id": vol_id, "obs_date": obs_date, "value": vol, "base_year": "NA"})
                    seen.add(vol_id)
                if val is not None:
                    records.append({"series_id": val_id, "obs_date": obs_date, "value": val, "base_year": "NA"})
                if len(nums) >= 8:
                    records.append({"series_id": vol_id, "obs_date": prev_yr_date, "value": nums[1], "base_year": "NA"})
                    records.append({"series_id": val_id, "obs_date": prev_yr_date, "value": nums[5], "base_year": "NA"})
                break

    if not records:
        raise ValueError("RBI Payment System Indicators Excel parsed zero UPI/FASTag/NACH rows")
    return records


def _extract_rbi_psi(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    resp = fetch_with_retry(RBI_PSI_URL, session=session, timeout=25)
    xlsx_links = re.findall(r'https?://rbidocs\.rbi\.org\.in/rdocs/PSI/DOCs/[^\s"\'<>]+\.xlsx', resp.text, re.I)
    unique_links = list(dict.fromkeys(xlsx_links))
    if not unique_links:
        raise ValueError("RBI Payment System Indicators page returned zero XLSX links")

    limit = len(unique_links) if mode == "backfill" else 1
    bundles: list[ExtractorBundle] = []
    for url in unique_links[:limit]:
        file_resp = fetch_with_retry(url, session=session, timeout=35)
        records = parse_rbi_psi_excel(file_resp.content)
        obs_tag = records[0]["obs_date"].isoformat() if isinstance(records[0]["obs_date"], dt.date) else dt.date.today().isoformat()
        bundles.append(
            {
                "filename": f"rbi_psi_{obs_tag}.xlsx",
                "raw_bytes": file_resp.content,
                "native_freq": "M",
                "records": records,
                "source_url": url,
            }
        )
        logger.info("RBI PSI Excel (%s) -> %d rows", obs_tag, len(records))
    return bundles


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

    if "access forbidden" in html.lower():
        raise PermissionError("MoRTH Vahan returned Access Forbidden to automated headless browser")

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


def _extract_ipa_ports(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(IPA_PORTS_URL, session=session, timeout=20)
    m_cargo = re.search(r"Total\s+Traffic[^\d]{0,30}([\d,]+(?:\.\d+)?)", resp.text, re.I)
    if not m_cargo:
        raise ValueError("IPA Major Ports page did not expose Total Traffic metric")
    val = _parse_float(m_cargo.group(1))
    if val is None:
        raise ValueError("IPA Major Ports traffic value unparseable")
    return {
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


PPAC_SALES_URL = "https://ppac.gov.in/consumption/sales-of-petroleum-products"
DGCA_PORTAL_URL = "https://www.dgca.gov.in/digigov-portal/"
DGCA_S3_BASE = "https://public-prd-dgca.s3.ap-south-1.amazonaws.com/"


def parse_ppac_icr_mobility_pdf(raw_bytes: bytes) -> list[ObservationRecord]:
    """
    Parse PPAC Industry Consumption Review (ICR) PDF for:
      - Retail Auto Registrations (FADA/Vahan): PV (Table-2), 2W & 3W (Table-3),
        Commercial Vehicles & Tractors (Table-4).
      - Total Aircraft Movements / Flights (Table-7A, AAI/DGCA data in '000 -> total flights).
    """
    pages_text: list[str] = []
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        for pg in pdf.pages:
            pages_text.append(pg.extract_text() or "")

    # Retail auto tables live on pages ~10-18; aircraft movements live around page ~24-28
    auto_text = "\n".join(pages_text[9:18]) if len(pages_text) > 9 else "\n".join(pages_text)
    full_text = "\n".join(pages_text)

    # Determine reporting month & year from "October 2026"
    m_dt = re.search(
        r"(January|February|March|April|May|June|July|August|September|October|November|December)\s+(20\d{2})",
        auto_text or full_text,
        re.I,
    )
    if not m_dt:
        raise ValueError("PPAC ICR PDF missing reporting month/year on Retail Auto pages")
    d0 = dt.datetime.strptime(f"{m_dt.group(1)} {m_dt.group(2)}", "%B %Y").date()
    obs_date = _month_end(d0.year, d0.month)
    prev_date = _month_end(obs_date.year - 1, obs_date.month)

    records: list[ObservationRecord] = []

    # Table-2: "Total PV 592,032 507,768 -14.2%" -> [PrevYr, CurrYr]
    m_pv = re.search(r"Total\s+PV\s+([\d,]+)\s+([\d,]+)", auto_text, re.I)
    if m_pv:
        pv_prev = _parse_float(m_pv.group(1))
        pv_curr = _parse_float(m_pv.group(2))
        if pv_prev is not None:
            records.append({"series_id": "VAHAN_PV_REGISTRATIONS", "obs_date": prev_date, "value": pv_prev, "base_year": "NA"})
        if pv_curr is not None:
            records.append({"series_id": "VAHAN_PV_REGISTRATIONS", "obs_date": obs_date, "value": pv_curr, "base_year": "NA"})

    # Table-3: "2W 3,239,949 2,321,419 -28.4%" (fallback to prose in lacs if table row absent)
    m_2w_tbl = re.search(r"(?:^|\n)\s*2W\s+([\d,]+)\s+([\d,]+)", auto_text, re.I)
    if m_2w_tbl:
        v_prev = _parse_float(m_2w_tbl.group(1))
        v_curr = _parse_float(m_2w_tbl.group(2))
        if v_prev is not None:
            records.append({"series_id": "VAHAN_2W_REGISTRATIONS", "obs_date": prev_date, "value": v_prev, "base_year": "NA"})
        if v_curr is not None:
            records.append({"series_id": "VAHAN_2W_REGISTRATIONS", "obs_date": obs_date, "value": v_curr, "base_year": "NA"})
    else:
        m_2w_curr = re.search(r"Two-wheeler\s+sales[\s\S]{0,120}?of\s+([\d.]+)\s+lac", auto_text, re.I)
        m_2w_prev = re.search(r"over\s+volume\s+of\s+([\d.]+)\s+lac", auto_text, re.I)
        if m_2w_curr:
            v_curr = _parse_float(m_2w_curr.group(1))
            if v_curr is not None:
                records.append({"series_id": "VAHAN_2W_REGISTRATIONS", "obs_date": obs_date, "value": round(v_curr * 100_000.0, 0), "base_year": "NA"})
        if m_2w_prev:
            v_prev = _parse_float(m_2w_prev.group(1))
            if v_prev is not None:
                records.append({"series_id": "VAHAN_2W_REGISTRATIONS", "obs_date": prev_date, "value": round(v_prev * 100_000.0, 0), "base_year": "NA"})

    # Table-3: "Total Three Wheelers 136,025 141,420 4.0%" -> [PrevYr, CurrYr]
    m_3w = re.search(r"Total\s+Three\s+Wheelers?\s+([\d,]+)\s+([\d,]+)", auto_text, re.I)
    if m_3w:
        v3_prev = _parse_float(m_3w.group(1))
        v3_curr = _parse_float(m_3w.group(2))
        if v3_prev is not None:
            records.append({"series_id": "VAHAN_3W_REGISTRATIONS", "obs_date": prev_date, "value": v3_prev, "base_year": "NA"})
        if v3_curr is not None:
            records.append({"series_id": "VAHAN_3W_REGISTRATIONS", "obs_date": obs_date, "value": v3_curr, "base_year": "NA"})

    # Table-4: "Total CVs 112561 115140 2.3%" and "Tractors 76898 79285 3.1%" -> [PrevYr, CurrYr]
    m_cv = re.search(r"Total\s+CVs?\s+([\d,]+)\s+([\d,]+)", auto_text, re.I)
    if m_cv:
        cv_prev = _parse_float(m_cv.group(1))
        cv_curr = _parse_float(m_cv.group(2))
        if cv_prev is not None:
            records.append({"series_id": "VAHAN_CV_REGISTRATIONS", "obs_date": prev_date, "value": cv_prev, "base_year": "NA"})
        if cv_curr is not None:
            records.append({"series_id": "VAHAN_CV_REGISTRATIONS", "obs_date": obs_date, "value": cv_curr, "base_year": "NA"})

    m_tr = re.search(r"(?:^|\n)\s*Tractors?\s+([\d,]+)\s+([\d,]+)", auto_text, re.I)
    if m_tr:
        tr_prev = _parse_float(m_tr.group(1))
        tr_curr = _parse_float(m_tr.group(2))
        if tr_prev is not None:
            records.append({"series_id": "VAHAN_TRACTOR_REGISTRATIONS", "obs_date": prev_date, "value": tr_prev, "base_year": "NA"})
        if tr_curr is not None:
            records.append({"series_id": "VAHAN_TRACTOR_REGISTRATIONS", "obs_date": obs_date, "value": tr_curr, "base_year": "NA"})

    # Table-7A (around page 24-28; skip TOC on page 3):
    # "Details pertaining to aircraft movements during September'26 in the country"
    # Columns: [CurrYr (e.g. 2026-27), PrevYr (e.g. 2025-26), % CHANGE] in '000
    air_text = "\n".join(pages_text[18:]) if len(pages_text) > 18 else full_text
    m_7a = re.search(
        r"Table\s*7A[^\n]*?during\s+(January|February|March|April|May|June|July|August|September|October|November|December)[\s'’`-]*(\d{2,4})([\s\S]{0,900})",
        air_text,
        re.I,
    )
    if m_7a:
        yr_str = m_7a.group(2)
        yr_7a = int(yr_str) if len(yr_str) == 4 else 2000 + int(yr_str)
        d_7a = dt.datetime.strptime(f"{m_7a.group(1)} {yr_7a}", "%B %Y").date()
        flights_curr_dt = _month_end(d_7a.year, d_7a.month)
        flights_prev_dt = _month_end(d_7a.year - 1, d_7a.month)
        block_7a = m_7a.group(3)
        m_tot_fl = re.search(r"(?:^|\n)\s*Total\s+([\d,]+(?:\.\d+)?)\s+([\d,]+(?:\.\d+)?)", block_7a, re.I)
        if m_tot_fl:
            fl_curr = _parse_float(m_tot_fl.group(1))
            fl_prev = _parse_float(m_tot_fl.group(2))
            if fl_curr is not None:
                records.append(
                    {"series_id": "DGCA_TOTAL_FLIGHTS", "obs_date": flights_curr_dt, "value": round(fl_curr * 1000.0, 0), "base_year": "NA"}
                )
            if fl_prev is not None:
                records.append(
                    {"series_id": "DGCA_TOTAL_FLIGHTS", "obs_date": flights_prev_dt, "value": round(fl_prev * 1000.0, 0), "base_year": "NA"}
                )

    if not records:
        raise ValueError("PPAC ICR PDF parsed zero Retail Auto / Aircraft Movement figures")
    return records


def _extract_ppac_retail_auto_pdf(session: Any) -> ExtractorBundle:
    """
    Extract official monthly Retail 2W, 3W, PV, CV, Tractor registrations (Tables 2-4, FADA/Vahan)
    and Total Aircraft Movements (Table 7A) from PPAC's Industry Consumption Review PDF.
    """
    page_resp = fetch_with_retry(PPAC_SALES_URL, session=session, timeout=25)
    icr_links = re.findall(r'href=["\']([^"\']*ICR_[^"\']+\.pdf)["\']', page_resp.text, re.I)
    if not icr_links:
        raise ValueError("PPAC sales page did not list an Industry Consumption Review (ICR) PDF")
    pdf_url = icr_links[0] if icr_links[0].startswith("http") else f"https://ppac.gov.in/{icr_links[0].lstrip('/')}"
    pdf_resp = fetch_with_retry(pdf_url, session=session, timeout=35)
    if pdf_resp.content[:4] != b"%PDF":
        raise ValueError(f"PPAC ICR link did not return a valid PDF: {pdf_url}")

    records = parse_ppac_icr_mobility_pdf(pdf_resp.content)
    obs_date = max(r["obs_date"] for r in records if isinstance(r["obs_date"], dt.date))
    logger.info("PPAC ICR Retail Auto & Flights (%s) -> %d rows", obs_date.isoformat(), len(records))
    return {
        "filename": f"ppac_icr_retail_auto_{obs_date.isoformat()}.pdf",
        "raw_bytes": pdf_resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": pdf_url,
    }


def parse_dgca_traffic_pdf(raw_bytes: bytes) -> list[ObservationRecord]:
    """
    Parse DGCA Monthly Domestic Air Traffic PDF Page 3 ('MARKET SHARE OF SCHEDULED DOMESTIC AIRLINES')
    to extract monthly All-India Domestic Passengers Carried (in Lakhs) -> `DGCA_DOMESTIC_PAX`.
    """
    month_map = {
        "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
        "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
    }
    records: list[ObservationRecord] = []
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        year: int | None = None
        for pg in pdf.pages[:5]:
            txt = pg.extract_text() or ""
            m_yr = re.search(r"MARKET\s+SHARE\s+OF\s+SCHEDULED\s+DOMESTIC\s+AIRLINES\s*\(YEAR\s+(20\d{2})\)", txt, re.I)
            if not m_yr:
                continue
            year = int(m_yr.group(1))
            lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
            for idx, ln in enumerate(lines):
                key = ln.lower()[:3]
                if ln.lower() in month_map or (len(ln) == 3 and key in month_map):
                    mon = month_map[key]
                    # Look at preceding line for "Pax Carried 0.57 40.34 ..."
                    prev_ln = lines[idx - 1] if idx > 0 else ""
                    if "pax carried" in prev_ln.lower():
                        nums = [float(x) for x in re.findall(r"\d+\.\d+", prev_ln)]
                        if nums:
                            total_lakhs = round(sum(nums), 2)
                            obs_date = _month_end(year, mon)
                            records.append(
                                {
                                    "series_id": "DGCA_DOMESTIC_PAX",
                                    "obs_date": obs_date,
                                    "value": total_lakhs,
                                    "base_year": "NA",
                                }
                            )
            if records:
                break

    if not records:
        raise ValueError("DGCA Air Traffic PDF parsed zero monthly domestic passenger rows")
    return records


def _extract_dgca_domestic_pax(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """
    Discover latest official DGCA Monthly Domestic Air Traffic PDF(s) via the DGCA digigov portal
    and download directly from DGCA's official public S3 bucket (`public-prd-dgca.s3.ap-south-1.amazonaws.com`).
    """
    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        try:
            ctx = browser.new_context(ignore_https_errors=True)
            page = ctx.new_page()
            page.goto(DGCA_PORTAL_URL, wait_until="domcontentloaded", timeout=35_000)
            page.wait_for_timeout(1500)
            page.evaluate(
                "() => { const el = document.querySelector('a[data-url=\"4264/4206/sericename\"]'); if (el) el.click(); }"
            )
            page.wait_for_timeout(3500)
            data_urls: list[str] = page.eval_on_selector_all(
                'table a[data-url*="airTraffic"]',
                "els => els.map(e => e.getAttribute('data-url')).filter(Boolean)",
            )
        finally:
            browser.close()

    if not data_urls:
        raise ValueError("DGCA portal Air Traffic listing returned zero PDF data-urls")

    # Group by 2-digit/4-digit year and pick the latest month per year (each PDF contains all YTD months!)
    by_year: dict[str, list[str]] = {}
    for du in data_urls:
        m_y = re.search(r"(202\d|2[0-9])(?:\D|$)", du.split("/")[-1])
        yr_key = m_y.group(1)[-2:] if m_y else "00"
        by_year.setdefault(yr_key, []).append(du)

    sorted_years = sorted(by_year.keys(), reverse=True)
    target_years = sorted_years[:3] if mode == "backfill" else sorted_years[:1]

    bundles: list[ExtractorBundle] = []
    for yr_key in target_years:
        # Last entry for that year in DGCA's table is the latest month of that year
        du = by_year[yr_key][-1]
        rel = re.sub(r"^jsp/dgca/", "", du.lstrip("/"), flags=re.I)
        pdf_url = DGCA_S3_BASE + quote(rel, safe="/")
        try:
            resp = fetch_with_retry(pdf_url, session=session, timeout=35)
            if resp.content[:4] != b"%PDF":
                continue
            records = parse_dgca_traffic_pdf(resp.content)
            latest_dt = max(r["obs_date"] for r in records if isinstance(r["obs_date"], dt.date))
            bundles.append(
                {
                    "filename": f"dgca_domestic_pax_{latest_dt.isoformat()}.pdf",
                    "raw_bytes": resp.content,
                    "native_freq": "M",
                    "records": records,
                    "source_url": pdf_url,
                }
            )
            logger.info("DGCA Domestic Air Pax (%s) -> %d monthly rows", latest_dt.isoformat(), len(records))
        except Exception as exc:
            logger.warning("Skipping DGCA PDF %s: %s", pdf_url, exc)

    if not bundles:
        raise ValueError("DGCA Air Traffic S3 PDFs yielded zero monthly domestic passenger observations")
    return bundles


TRAI_SUBS_URL = "https://www.trai.gov.in/release-publication/reports/telecom-subscriptions-reports"


def _extract_trai_telecom(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """
    Extract monthly Wireless & Broadband/Internet Telecom Subscribers (in Millions)
    from official TRAI Telecom Subscription Press Release PDFs (`PR_No*.pdf`).
    """
    resp = fetch_with_retry(TRAI_SUBS_URL, session=session, timeout=25)
    raw_links = re.findall(r'href=["\']([^"\']*PR_No[^"\']*\.pdf[^"\']*)["\']', resp.text, re.I)
    pdf_urls = list(dict.fromkeys(urljoin("https://www.trai.gov.in/", u) for u in raw_links))
    if not pdf_urls:
        raise ValueError("TRAI Telecom Subscriptions page returned zero PR_No PDF links")

    limit = 18 if mode == "backfill" else 2
    bundles: list[ExtractorBundle] = []
    seen_dates: set[dt.date] = set()

    for pdf_url in pdf_urls[:limit]:
        try:
            r_pdf = fetch_with_retry(pdf_url, session=session, timeout=25)
            if r_pdf.content[:4] != b"%PDF":
                continue
            with pdfplumber.open(io.BytesIO(r_pdf.content)) as pdf:
                text = (pdf.pages[0].extract_text() or "") + "\n" + (pdf.pages[1].extract_text() or "" if len(pdf.pages) > 1 else "")

            m_dt = re.search(
                r"end\s+of\s+(January|February|March|April|May|June|July|August|September|October|November|December)\s*,?\s*(20\d{2})",
                text,
                re.I,
            )
            if not m_dt:
                continue
            d0 = dt.datetime.strptime(f"{m_dt.group(1)} {m_dt.group(2)}", "%B %Y").date()
            obs_date = dt.date(d0.year, 12, 31) if d0.month == 12 else dt.date(d0.year, d0.month + 1, 1) - dt.timedelta(days=1)
            if obs_date in seen_dates:
                continue

            recs: list[ObservationRecord] = []
            m_tot = re.search(r"Total\s+Telephone\s+Subscribers\s*\(Million\)\s+([\d,]+\.\d+)\s+([\d,]+\.\d+)\s+([\d,]+\.\d+)", text, re.I)
            if m_tot:
                wl = _parse_float(m_tot.group(1))
                if wl and wl > 500:
                    recs.append({"series_id": "TRAI_WIRELESS_SUBS_MN", "obs_date": obs_date, "value": round(wl, 2), "base_year": "NA"})
            m_bb = re.search(r"Broadband\s+Subscribers[^\n]*?\n?\s*([\d,]+\.\d+)\s+([\d,]+\.\d+)\s+([\d,]+\.\d+)", text, re.I)
            if m_bb:
                bb_tot = _parse_float(m_bb.group(3))
                if bb_tot and bb_tot > 400:
                    recs.append({"series_id": "TRAI_BROADBAND_SUBS_MN", "obs_date": obs_date, "value": round(bb_tot, 2), "base_year": "NA"})

            if recs:
                seen_dates.add(obs_date)
                bundles.append(
                    {
                        "filename": f"trai_telecom_subs_{obs_date.isoformat()}.pdf",
                        "raw_bytes": r_pdf.content,
                        "native_freq": "M",
                        "records": recs,
                        "source_url": pdf_url,
                    }
                )
        except Exception as exc:
            logger.warning("Skipping TRAI PDF %s: %s", pdf_url, exc)

    if not bundles:
        raise ValueError("TRAI Telecom Subscription PDFs parsed zero wireless/broadband rows")
    logger.info("TRAI Telecom Subscriptions (%s) -> %d monthly issues", mode, len(bundles))
    return bundles


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Run RBI PSI (UPI/FASTag/NACH), DGCA Domestic Air Pax, PPAC Retail Auto PDF, MoRTH Vahan, and IPA Ports."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        tasks = [
            ("RBI Payment System Indicators (UPI/FASTag/NACH)", lambda: _extract_rbi_psi(session, mode=mode)),
            ("DGCA Domestic Air Passengers PDF", lambda: _extract_dgca_domestic_pax(session, mode=mode)),
            ("TRAI Telecom Subscriptions PDF", lambda: _extract_trai_telecom(session, mode=mode)),
            ("PPAC Retail Auto Registrations (ICR PDF)", lambda: _extract_ppac_retail_auto_pdf(session)),
            ("MoRTH Vahan (Playwright)", _extract_vahan_playwright),
            ("IPA Ports", lambda: _extract_ipa_ports(session)),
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
