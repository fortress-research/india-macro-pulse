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

RBI_BULLETIN_URL = "https://www.rbi.org.in/Scripts/BS_ViewBulletin.aspx"
GST_NEWS_API_URL = "https://www.gst.gov.in/fomessage/newsupdates"
GST_KNOWN_PDFS = (
    "https://tutorial.gst.gov.in/downloads/news/final_monthly_gst_data_for_nov_2026_for_publishing.pdf",
    "https://tutorial.gst.gov.in/downloads/news/gst_revenue_report_final_for_publishing_oct_2026.pdf",
    "https://tutorial.gst.gov.in/downloads/news/final_gst_revenue_report_for_publishing_monthly_sep_2026.pdf",
    "https://tutorial.gst.gov.in/downloads/news/final_monthly_gst_data_for_may_2026_for_publishing.pdf",
)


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


def _clean_indian_pdf_num(token: str) -> float | None:
    """Fix pdfplumber digit-spacing artifacts like '1 2,761' or '1 ,37,996' -> 12761.0."""
    cleaned = re.sub(r"\s+", "", token).replace(",", "")
    try:
        return float(cleaned)
    except ValueError:
        return None


def parse_gst_monthly_pdf(raw_bytes: bytes) -> list[ObservationRecord]:
    """Parse official GST Gross & Net Collections PDF Page 1 for Monthly Current & Prior-Year values."""
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        page1 = pdf.pages[0].extract_text() or ""

    # Header: "GST Gross and Net Collections as on 31/10/2026" (or MM/DD/YYYY in some releases)
    m_dt = re.search(r"as\s+on\s+(\d{1,2})/(\d{1,2})/(20\d{2})", page1, re.I)
    if not m_dt:
        raise ValueError("GST monthly PDF Page 1 missing 'as on DD/MM/YYYY' date header")
    part1, part2, yr = int(m_dt.group(1)), int(m_dt.group(2)), int(m_dt.group(3))
    month = part1 if part2 > 12 else part2
    obs_date = _month_end(yr, month)
    prev_yr_date = _month_end(obs_date.year - 1, obs_date.month)

    row_patterns = [
        ("GST_GROSS_DOMESTIC_CR", r"Gross\s+Domestic\s+Revenue\s+([^\n]+)"),
        ("GST_IMPORT_IGST_CR", r"Gross\s+Import\s+Revenue\s+([^\n]+)"),
        ("GST_TOTAL_GROSS_CR", r"Total\s+Gross\s+GST\s+Revenue\s+([^\n]+)"),
        ("GST_DOMESTIC_REFUNDS_CR", r"Refund\s*-\s*Domestic\s+([^\n]+)"),
        ("GST_NET_DOMESTIC_CR", r"Net\s+Domestic\s+Revenue\s+([^\n]+)"),
        ("GST_TOTAL_NET_CR", r"Total\s+Net\s+GST\s+Revenue\s+([^\n]+)"),
    ]

    records: list[ObservationRecord] = []
    for s_id, pat in row_patterns:
        m = re.search(pat, page1, re.I)
        if not m:
            continue
        # Extract the two monthly numbers before the first '%' (PrevYrMonth, CurrMonth)
        line_tail = m.group(1).split("%")[0]
        # Collapse single-space OCR split inside Indian comma-grouped numbers (e.g., '1 ,25,334' or '5 0,796')
        # Fix PDF digit-spacing artifacts like "1 ,25,334" or "5 2,031" without merging adjacent columns
        normalized = re.sub(r"(?<!\d)(\d)\s+(?=,|\d,)", r"\1", line_tail)
        tokens = re.findall(r"\d[\d,]*\d|\d+", normalized)
        nums = [_clean_indian_pdf_num(t) for t in tokens]
        nums = [n for n in nums if n is not None and n > 100]
        if len(nums) >= 2:
            records.append({"series_id": s_id, "obs_date": prev_yr_date, "value": nums[0], "base_year": "NA"})
            records.append({"series_id": s_id, "obs_date": obs_date, "value": nums[1], "base_year": "NA"})

    if not records:
        raise ValueError("GST monthly PDF Page 1 parsed zero Net/Gross GST revenue rows")
    return records


def _extract_gst_monthly_pdfs(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """Discover and parse official monthly GST revenue PDFs from gst.gov.in / tutorial.gst.gov.in."""
    pdf_urls: list[str] = []
    try:
        resp = fetch_with_retry(GST_NEWS_API_URL, session=session, timeout=20)
        found = re.findall(
            r"https?://tutorial\.gst\.gov\.in/downloads/news/[A-Za-z0-9_.\-%]+\.pdf",
            resp.text,
            re.I,
        )
        for u in found:
            low = u.lower()
            if ("gst_revenue" in low or "monthly_gst" in low) and u not in pdf_urls:
                pdf_urls.append(u)
    except Exception as exc:
        logger.warning("GST news API discovery warning: %s", exc)

    for fallback_u in GST_KNOWN_PDFS:
        if fallback_u not in pdf_urls:
            pdf_urls.append(fallback_u)

    target_urls = pdf_urls if mode == "backfill" else pdf_urls[:1]
    bundles: list[ExtractorBundle] = []
    for pdf_url in target_urls:
        try:
            pdf_resp = fetch_with_retry(pdf_url, session=session, timeout=30)
            records = parse_gst_monthly_pdf(pdf_resp.content)
            fname = pdf_url.split("/")[-1]
            bundles.append(
                {
                    "filename": fname,
                    "raw_bytes": pdf_resp.content,
                    "native_freq": "M",
                    "records": records,
                    "source_url": pdf_url,
                }
            )
            logger.info("GST Monthly PDF (%s) -> %d rows", fname, len(records))
        except Exception as exc:
            logger.warning("Skipping GST PDF %s: %s", pdf_url, exc)

    if not bundles:
        raise ValueError("No official monthly GST revenue PDFs could be parsed from gst.gov.in")
    return bundles


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Extract CGA Union Accounts (T24), Combined Govt Finances (T48), and GST Monthly PDFs."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        bulletin_html = fetch_with_retry(RBI_BULLETIN_URL, session=session, timeout=25).text
        tasks = [
            ("CGA Union Accounts T24", lambda: [_extract_cga_union_accounts_t24(session, bulletin_html)]),
            ("RBI Combined Govt T48", lambda: [_extract_rbi_combined_govt_t48(session, bulletin_html)]),
            ("GST.gov.in Monthly PDFs", lambda: _extract_gst_monthly_pdfs(session, mode=mode)),
        ]
        for name, fn in tasks:
            try:
                bundles.extend(fn())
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
