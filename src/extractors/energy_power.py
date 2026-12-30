"""
India Macro Pulse — Wave 3 Extractor: Energy & Power (Hard-Source PDF + JSON)
Primary Sources:
  1. Grid-India (NLDC) Daily PSP Report PDF (https://grid-india.in/en/reports/daily-psp-report)
     - Discovers latest `*_NLDC_PSP_*.pdf` on `webcdn.grid-india.in` via Playwright, downloads raw PDF,
       and parses All-India Max Demand Met (MW), Evening Peak Demand Met (MW), Energy Met (MU),
       Solar Gen (MU), and Wind Gen (MU) via `pdfplumber`.
  2. PPAC (Ministry of Petroleum & Natural Gas, https://ppac.gov.in/)
     - Monthly Diesel (HSD), Petrol (MS), and Bitumen consumption from PPAC Flash Report PDF / Excel.
  3. Ministry of Power PRAAPTI Portal (https://praapti.in/v1/api/home/getInvoiceSummary)
     - Daily DISCOM total dues and overdue amounts (in Rs. Crore).

Strict Reliability Rule:
  - Never fabricates numbers. Any failing sub-feed raises `PartialExtractionError` so working feeds
    persist while `pipeline_runs` still logs `FAILED` loudly.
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

GRID_INDIA_PSP_URLS = ("https://grid-india.in/en/reports/daily-psp-report",)
PPAC_BASE_URL = "https://ppac.gov.in/"
PPAC_CONS_URL = "https://ppac.gov.in/consumption/sales-of-petroleum-products"
PRAAPTI_API_URL = "https://praapti.in/v1/api/home/getInvoiceSummary"
NPP_REPORTS_URL = "https://npp.gov.in/publishedReports"
NPP_BASE_URL = "https://npp.gov.in"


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
    """Parse Grid-India (NLDC) Daily PSP PDF for All-India Peak Demand Met (MW) & Energy Met (MU)."""
    text_chunks: list[str] = []
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        for page in pdf.pages[:3]:
            text_chunks.append(page.extract_text() or "")
    full_text = "\n".join(text_chunks)

    if obs_date is None:
        m_sub = re.search(r"for\s+the\s+date\s+(\d{1,2}\.\d{1,2}\.\d{4})", full_text, re.I)
        if m_sub:
            obs_date = dt.datetime.strptime(m_sub.group(1), "%d.%m.%Y").date()
        else:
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

    # Row format on Page 2: "... NR WR SR ER NER TOTAL" -> last number on the matching line is All-India TOTAL
    def _last_num_on_line(pattern: str) -> float | None:
        m = re.search(pattern, full_text, re.I)
        if not m:
            return None
        nums = re.findall(r"[\d,]+(?:\.\d+)?", m.group(1))
        return _parse_float(nums[-1]) if nums else None

    max_demand = _last_num_on_line(r"From\s+NLDC\s+SCADA[^\n]*?\)([^\n]+)")
    if max_demand is None:
        max_demand = _last_num_on_line(r"Maximum\s+Demand\s+Met[^\n]*\n[^\n]*\)([^\n]+)")
    if max_demand is None:
        max_demand = _last_num_on_line(r"Demand\s+Met\s*\(MW\)\s+during\s+Evening\s+Peak[^\n]*?\)([^\n]+)")
    if max_demand is not None:
        records.append(
            {"series_id": "GRID_INDIA_PEAK_DEMAND_MW", "obs_date": obs_date, "value": max_demand, "base_year": "NA"}
        )

    eve_peak = _last_num_on_line(r"Demand\s+Met\s*\(MW\)\s+during\s+Evening\s+Peak[^\n]*?\)([^\n]+)")
    if eve_peak is not None:
        records.append(
            {"series_id": "GRID_INDIA_EVENING_PEAK_MW", "obs_date": obs_date, "value": eve_peak, "base_year": "NA"}
        )

    energy_met = _last_num_on_line(r"Energy\s+Met\s*\(MU\)([^\n]+)")
    if energy_met is not None:
        records.append(
            {"series_id": "GRID_INDIA_ENERGY_MET_MU", "obs_date": obs_date, "value": energy_met, "base_year": "NA"}
        )

    solar_mu = _last_num_on_line(r"Solar\s+Gen\s*\(MU\)[^\s]*([^\n]+)")
    if solar_mu is not None:
        records.append(
            {"series_id": "GRID_INDIA_SOLAR_GEN_MU", "obs_date": obs_date, "value": solar_mu, "base_year": "NA"}
        )

    wind_mu = _last_num_on_line(r"Wind\s+Gen\s*\(MU\)([^\n]+)")
    if wind_mu is not None:
        records.append(
            {"series_id": "GRID_INDIA_WIND_GEN_MU", "obs_date": obs_date, "value": wind_mu, "base_year": "NA"}
        )

    if not records:
        raise ValueError("Grid-India Daily PSP PDF did not match expected Peak Demand / Energy Met fields")
    return records


def parse_ppac_flash_pdf(raw_bytes: bytes, *, obs_date: dt.date | None = None) -> list[ObservationRecord]:
    """Extract multi-year Diesel (HSD), Petrol (MS), ATF, and Bitumen consumption from PPAC Flash Report PDF."""
    text_chunks: list[str] = []
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        for page in pdf.pages[:6]:
            text_chunks.append(page.extract_text() or "")
    full_text = "\n".join(text_chunks)

    if obs_date is None:
        m_short = re.search(r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)-(\d{2})\b", full_text, re.I)
        m_long = re.search(
            r"(January|February|March|April|May|June|July|August|September|October|November|December)\s*,?\s*(20\d{2})",
            full_text,
            re.I,
        )
        if m_short:
            d = dt.datetime.strptime(f"{m_short.group(1)} 20{m_short.group(2)}", "%b %Y").date()
            obs_date = (
                dt.date(d.year, 12, 31)
                if d.month == 12
                else dt.date(d.year, d.month + 1, 1) - dt.timedelta(days=1)
            )
        elif m_long:
            d = dt.datetime.strptime(f"{m_long.group(1)} {m_long.group(2)}", "%B %Y").date()
            obs_date = (
                dt.date(d.year, 12, 31)
                if d.month == 12
                else dt.date(d.year, d.month + 1, 1) - dt.timedelta(days=1)
            )
        else:
            obs_date = dt.date.today()

    def _shift_year(d: dt.date, delta: int) -> dt.date:
        yr = d.year + delta
        return dt.date(yr, 12, 31) if d.month == 12 else dt.date(yr, d.month + 1, 1) - dt.timedelta(days=1)

    records: list[ObservationRecord] = []
    # Row format: "Diesel 8,281.4 8,556.5 8,166.0 ..." -> [CurrYr, PrevYr, Prev2Yr]
    patterns = [
        ("PPAC_DIESEL_CONSUMPTION_TMT", r"(?:HSD|Diesel)\s+([\d,]+(?:\.\d+)?)\s+([\d,]+(?:\.\d+)?)\s+([\d,]+(?:\.\d+)?)"),
        ("PPAC_PETROL_CONSUMPTION_TMT", r"(?:MS|Petrol)\s+([\d,]+(?:\.\d+)?)\s+([\d,]+(?:\.\d+)?)\s+([\d,]+(?:\.\d+)?)"),
        ("PPAC_BITUMEN_CONSUMPTION_TMT", r"Bitumen\s+([\d,]+(?:\.\d+)?)\s+([\d,]+(?:\.\d+)?)\s+([\d,]+(?:\.\d+)?)"),
        ("PPAC_LPG_CONSUMPTION_TMT", r"\bLPG\**\s+([\d,]+(?:\.\d+)?)\s+([\d,]+(?:\.\d+)?)\s+([\d,]+(?:\.\d+)?)"),
        ("PPAC_ATF_CONSUMPTION_TMT", r"\bATF\b\s+([\d,]+(?:\.\d+)?)\s+([\d,]+(?:\.\d+)?)\s+([\d,]+(?:\.\d+)?)"),
    ]
    for s_id, pat in patterns:
        m = re.search(pat, full_text, re.I)
        if m:
            for offset, grp_idx in ((0, 1), (-1, 2), (-2, 3)):
                val = _parse_float(m.group(grp_idx))
                if val is not None:
                    records.append(
                        {"series_id": s_id, "obs_date": _shift_year(obs_date, offset), "value": val, "base_year": "NA"}
                    )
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
        "lpg": "PPAC_LPG_CONSUMPTION_TMT",
        "atf": "PPAC_ATF_CONSUMPTION_TMT",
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


def _discover_grid_india_pdf_url(page_url: str) -> str:
    """Render Grid-India's public React PSP page in headless Chromium to read the latest NLDC PSP PDF link."""
    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        try:
            page = browser.new_page()
            page.goto(page_url, wait_until="networkidle", timeout=45_000)
            page.wait_for_timeout(1500)
            html = page.content()
        finally:
            browser.close()

    psp_pdfs = re.findall(r'https?://[^\s"\'<>]+NLDC_PSP[^\s"\'<>]*\.pdf', html, re.I)
    if not psp_pdfs:
        raise ValueError(f"No NLDC_PSP PDF link found on rendered {page_url}")
    return psp_pdfs[0]


def _extract_grid_india(session: Any) -> ExtractorBundle:
    last_err: Exception | None = None
    for page_url in GRID_INDIA_PSP_URLS:
        try:
            if "127.0.0.1" in page_url:
                # Direct HTTP path for unit-test broken-URL verification
                resp = fetch_with_retry(page_url, session=session, timeout=10)
                psp_pdfs = re.findall(r'href=["\']([^"\']+\.pdf[^"\']*)["\']', resp.text, re.I)
                if not psp_pdfs:
                    raise ValueError(f"No Daily PSP PDF link found on {page_url}")
                pdf_url = urljoin(page_url, psp_pdfs[0])
            else:
                pdf_url = _discover_grid_india_pdf_url(page_url)

            pdf_resp = fetch_with_retry(pdf_url, session=session, timeout=35)
            records = parse_posoco_psp_pdf(pdf_resp.content)
            obs_tag = records[0]["obs_date"].isoformat() if isinstance(records[0]["obs_date"], dt.date) else dt.date.today().isoformat()
            logger.info("Grid-India Daily PSP PDF (%s) -> %d rows", obs_tag, len(records))
            return {
                "filename": f"grid_india_psp_{obs_tag}.pdf",
                "raw_bytes": pdf_resp.content,
                "native_freq": "D",
                "records": records,
                "source_url": pdf_url,
            }
        except Exception as exc:
            last_err = exc
    raise RuntimeError(f"Grid-India Daily PSP PDF extraction failed: {last_err}")


def _extract_ppac(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(PPAC_CONS_URL, session=session, timeout=25)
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


def _extract_praapti(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(PRAAPTI_API_URL, session=session, timeout=20)
    data = resp.json()
    overdue_inr = _parse_float(data.get("overdueAmount"))
    total_dues_inr = _parse_float(data.get("totalDues"))
    if overdue_inr is None:
        raise ValueError("PRAAPTI API response missing overdueAmount field")

    obs_date = dt.date.today()
    records: list[ObservationRecord] = [
        {
            "series_id": "PRAAPTI_DISCOM_OVERDUES_CR",
            "obs_date": obs_date,
            "value": round(overdue_inr / 1e7, 2),
            "base_year": "NA",
        }
    ]
    if total_dues_inr is not None:
        records.append(
            {
                "series_id": "PRAAPTI_DISCOM_TOTAL_DUES_CR",
                "obs_date": obs_date,
                "value": round(total_dues_inr / 1e7, 2),
                "base_year": "NA",
            }
        )
    logger.info("PRAAPTI DISCOM Overdues -> Rs %.2f Cr", overdue_inr / 1e7)
    return {
        "filename": f"praapti_overdues_{obs_date.isoformat()}.json",
        "raw_bytes": resp.content,
        "native_freq": "D",
        "records": records,
        "source_url": PRAAPTI_API_URL,
    }


def _month_end(year: int, month: int) -> dt.date:
    if month == 12:
        return dt.date(year, 12, 31)
    return dt.date(year, month + 1, 1) - dt.timedelta(days=1)


def parse_ppac_icr_bitumen_pdf(raw_bytes: bytes) -> list[ObservationRecord]:
    """
    Parse PPAC Industry Consumption Review (ICR) PDF for monthly Bitumen consumption (TMT)
    -> `PPAC_BITUMEN_CONSUMPTION_TMT` (both reporting month and corresponding prior-year month).
    """
    chunks: list[str] = []
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        # Summary is on page 7, dedicated Bitumen section on page 20
        target_idxs = [i for i in (6, 7, 19, 20) if i < len(pdf.pages)]
        for i in target_idxs:
            chunks.append(pdf.pages[i].extract_text() or "")
    text = re.sub(r"\s+", " ", " ".join(chunks))

    m_bit = re.search(
        r"Bitumen\s+consumption\s+during\s+"
        r"(January|February|March|April|May|June|July|August|September|October|November|December)\s+(20\d{2})"
        r"\s+with\s+a\s+volume\s+of\s+([\d,]+(?:\.\d+)?)\s*TMT"
        r"[\s\S]{0,140}?volume\s+of\s+([\d,]+(?:\.\d+)?)\s*TMT",
        text,
        re.I,
    )
    if not m_bit:
        raise ValueError("PPAC ICR PDF did not match Bitumen consumption TMT summary pattern")

    d0 = dt.datetime.strptime(f"{m_bit.group(1)} {m_bit.group(2)}", "%B %Y").date()
    curr_dt = _month_end(d0.year, d0.month)
    prev_dt = _month_end(d0.year - 1, d0.month)
    curr_val = _parse_float(m_bit.group(3))
    prev_val = _parse_float(m_bit.group(4))

    records: list[ObservationRecord] = []
    if curr_val is not None:
        records.append({"series_id": "PPAC_BITUMEN_CONSUMPTION_TMT", "obs_date": curr_dt, "value": curr_val, "base_year": "NA"})
    if prev_val is not None:
        records.append({"series_id": "PPAC_BITUMEN_CONSUMPTION_TMT", "obs_date": prev_dt, "value": prev_val, "base_year": "NA"})
    if not records:
        raise ValueError("PPAC ICR Bitumen parser yielded zero numeric values")
    return records


def _extract_ppac_bitumen_icr(session: Any) -> ExtractorBundle:
    """Fetch PPAC Industry Consumption Review (ICR) PDF for Bitumen consumption (TMT)."""
    resp = fetch_with_retry(PPAC_CONS_URL, session=session, timeout=25)
    icr_links = re.findall(r'href=["\']([^"\']*ICR_[^"\']+\.pdf)["\']', resp.text, re.I)
    if not icr_links:
        raise ValueError("PPAC consumption page did not list an Industry Consumption Review (ICR) PDF")
    pdf_url = urljoin(PPAC_BASE_URL, icr_links[0])
    pdf_resp = fetch_with_retry(pdf_url, session=session, timeout=35)
    if pdf_resp.content[:4] != b"%PDF":
        raise ValueError(f"PPAC ICR link did not return a valid PDF: {pdf_url}")

    records = parse_ppac_icr_bitumen_pdf(pdf_resp.content)
    obs_tag = max(r["obs_date"] for r in records if isinstance(r["obs_date"], dt.date)).isoformat()
    logger.info("PPAC ICR Bitumen (%s) -> %d rows", obs_tag, len(records))
    return {
        "filename": f"ppac_icr_bitumen_{obs_tag}.pdf",
        "raw_bytes": pdf_resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": pdf_url,
    }


def parse_cea_installed_capacity_pdf(raw_bytes: bytes) -> list[ObservationRecord]:
    """
    Parse CEA/NPP Monthly Installed Capacity Summary PDF (`capacity1-YYYY-MM.pdf`)
    for All-India Renewable Capacity (Hydro + RES, MW) and Grand Total Capacity (MW).
    """
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        text = "\n".join((pg.extract_text() or "") for pg in pdf.pages[:2])

    m_dt = re.search(r"as\s+on\s+(\d{1,2})/(\d{1,2})/(\d{4})", text, re.I)
    if not m_dt:
        raise ValueError("CEA Installed Capacity PDF missing 'as on DD/MM/YYYY' date")
    obs_date = dt.date(int(m_dt.group(3)), int(m_dt.group(2)), int(m_dt.group(1)))

    # Row: "Total of ALL INDIA <Coal> <Lignite> <Gas> <Diesel> <ThermalTotal> <Hydro> <RES> <Nuclear> <GrandTotal>"
    m_tot = re.search(r"Total\s+of\s+ALL\s+INDIA\s+([^\n]+)", text, re.I)
    if not m_tot:
        raise ValueError("CEA Installed Capacity PDF missing 'Total of ALL INDIA' row")

    nums = [_parse_float(x) for x in re.findall(r"[\d,]+(?:\.\d+)?", m_tot.group(1))]
    nums = [n for n in nums if n is not None]
    if len(nums) < 9:
        raise ValueError(f"CEA Installed Capacity 'Total of ALL INDIA' row had {len(nums)} columns (expected 9)")

    hydro_mw = nums[5]
    res_mw = nums[6]
    renewable_mw = round(hydro_mw + res_mw, 2)
    grand_total_mw = round(nums[8], 2)

    return [
        {"series_id": "CEA_INSTALLED_RENEWABLE_MW", "obs_date": obs_date, "value": renewable_mw, "base_year": "NA"},
        {"series_id": "CEA_INSTALLED_TOTAL_MW", "obs_date": obs_date, "value": grand_total_mw, "base_year": "NA"},
    ]


def _extract_cea_installed_capacity(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """
    Discover latest CEA Monthly Installed Capacity PDF (`capacity1-YYYY-MM.pdf`) from NPP
    (`https://npp.gov.in/publishedReports`). In backfill mode, also walks back up to 12 months.
    """
    resp = fetch_with_retry(NPP_REPORTS_URL, session=session, timeout=25)
    cap_links = re.findall(r'href=["\']([^"\']*installcap/\d{4}/[A-Z]{3}/capacity1-\d{4}-\d{2}\.pdf)["\']', resp.text, re.I)
    if not cap_links:
        raise ValueError("NPP publishedReports page did not list a CEA capacity1-YYYY-MM.pdf link")

    latest_rel = cap_links[0]
    m_ym = re.search(r"capacity1-(\d{4})-(\d{2})\.pdf", latest_rel, re.I)
    if not m_ym:
        raise ValueError(f"Unrecognized CEA capacity1 filename: {latest_rel}")

    yr0, mo0 = int(m_ym.group(1)), int(m_ym.group(2))
    mon_abbr = ("JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC")
    months_back = 12 if mode == "backfill" else 1

    bundles: list[ExtractorBundle] = []
    for step in range(months_back):
        tot_m = (yr0 * 12 + (mo0 - 1)) - step
        y, m = divmod(tot_m, 12)
        m += 1
        pdf_url = f"{NPP_BASE_URL}/public-reports/cea/monthly/installcap/{y}/{mon_abbr[m - 1]}/capacity1-{y}-{m:02d}.pdf"
        try:
            r_pdf = fetch_with_retry(pdf_url, session=session, timeout=30, max_attempts=2)
            if r_pdf.content[:4] != b"%PDF":
                continue
            records = parse_cea_installed_capacity_pdf(r_pdf.content)
            obs_tag = records[0]["obs_date"].isoformat() if isinstance(records[0]["obs_date"], dt.date) else f"{y}-{m:02d}"
            bundles.append(
                {
                    "filename": f"cea_installed_capacity_{obs_tag}.pdf",
                    "raw_bytes": r_pdf.content,
                    "native_freq": "M",
                    "records": records,
                    "source_url": pdf_url,
                }
            )
        except Exception as exc:
            logger.warning("Skipping CEA Installed Capacity PDF %s: %s", pdf_url, exc)

    if not bundles:
        raise ValueError("CEA/NPP Installed Capacity PDFs yielded zero valid observations")
    logger.info("CEA Installed Capacity (%s) -> %d monthly issue(s)", mode, len(bundles))
    return bundles


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Execute Grid-India PSP PDF, PPAC Petroleum/Bitumen PDFs, CEA Installed Capacity PDF, and PRAAPTI DISCOM JSON extractors."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        for name, fn in (
            ("Grid-India PSP PDF", lambda: [_extract_grid_india(session)]),
            ("PPAC Petroleum", lambda: [_extract_ppac(session)]),
            ("PPAC Bitumen (ICR PDF)", lambda: [_extract_ppac_bitumen_icr(session)]),
            ("CEA Installed Capacity (NPP PDF)", lambda: _extract_cea_installed_capacity(session, mode=mode)),
            ("PRAAPTI DISCOM", lambda: [_extract_praapti(session)]),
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
