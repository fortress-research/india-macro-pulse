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
import html as html_lib
import io
import logging
import re
from typing import Any

import openpyxl
import pandas as pd
import pdfplumber
import urllib3
from lxml import html as lhtml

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
RBI_HBSIE_URL = (
    "https://www.rbi.org.in/Scripts/AnnualPublications.aspx"
    "?head=Handbook%20of%20Statistics%20on%20Indian%20Economy"
)
GST_NEWS_API_URL = "https://www.gst.gov.in/fomessage/newsupdates"
GST_KNOWN_PDFS = (
    "https://tutorial.gst.gov.in/downloads/news/final_monthly_gst_data_for_nov_2026_for_publishing.pdf",
    "https://tutorial.gst.gov.in/downloads/news/gst_revenue_report_final_for_publishing_oct_2026.pdf",
    "https://tutorial.gst.gov.in/downloads/news/final_gst_revenue_report_for_publishing_monthly_sep_2026.pdf",
    "https://tutorial.gst.gov.in/downloads/news/final_monthly_gst_data_for_may_2026_for_publishing.pdf",
)

# Official CGA Ministry / Sector mapping for Inflection Signal #1 (Sectoral Budget Utilisation)
CGA_SECTOR_MINISTRIES: list[tuple[str, str, str]] = [
    ("RAILWAYS", "MINISTRY OF RAILWAYS", "Railways"),
    ("ROADS", "MINISTRY OF ROAD TRANSPORT AND HIGHWAYS", "Roads & Highways (MoRTH)"),
    ("DEFENCE", "MINISTRY OF DEFENCE", "Defence"),
    ("RURAL_DEV", "MINISTRY OF RURAL DEVELOPMENT", "Rural Development"),
    ("AGRICULTURE", "MINISTRY OF AGRICULTURE AND FARMERS WELFARE", "Agriculture & Farmers Welfare"),
    ("FERTILISERS", "MINISTRY OF CHEMICALS AND FERTILISERS", "Chemicals & Fertilisers"),
    ("FOOD_PD", "MINISTRY OF CONSUMER AFFAIRS, FOOD AND PUBLIC DISTRIBUTION", "Food & Public Distribution"),
    ("POWER", "MINISTRY OF POWER", "Power"),
    ("MNRE", "MINISTRY OF NEW AND RENEWABLE ENERGY", "New & Renewable Energy (MNRE)"),
    ("URBAN", "MINISTRY OF HOUSING AND URBAN AFFAIRS", "Housing & Urban Affairs"),
    ("JAL_SHAKTI", "MINISTRY OF JAL SHAKTI", "Jal Shakti"),
    ("HEALTH", "MINISTRY OF HEALTH AND FAMILY WELFARE", "Health & Family Welfare"),
    ("EDUCATION", "MINISTRY OF EDUCATION", "Education"),
    ("TELECOM", "MINISTRY OF COMMUNICATIONS", "Communications & Telecom"),
    ("MEITY", "MINISTRY OF ELECTRONICS AND INFORMATION TECHNOLOGY", "Electronics & IT (MeitY)"),
    ("PETROLEUM", "MINISTRY OF PETROLEUM AND NATURAL GAS", "Petroleum & Natural Gas"),
    ("COMMERCE", "MINISTRY OF COMMERCE AND INDUSTRY", "Commerce & Industry"),
    ("MSME", "MINISTRY OF MICRO, SMALL AND MEDIUM ENTERPRISES", "MSME"),
    ("TOTAL_UNION", "TOTAL EXPENDITURE", "Total Union Government"),
]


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


def parse_cga_ministry_expenditure_html(html_text: str, obs_date: dt.date) -> list[ObservationRecord]:
    """Parse CGA TotalExpenditure{YY}{MM}.HTM table into Ministry-wise BE, Actuals, Util%, and COPPY%."""
    tables = pd.read_html(io.StringIO(html_text), flavor="lxml")
    if not tables:
        raise ValueError("CGA TotalExpenditure HTML contains no tables")
    df = tables[0]
    lookup = {official.upper(): slug for slug, official, _ in CGA_SECTOR_MINISTRIES}

    records: list[ObservationRecord] = []
    seen_slugs: set[str] = set()
    for idx, row in df.iterrows():
        if idx < 2:
            continue
        grant = str(row[0]).strip() if pd.notna(row[0]) else ""
        raw_name = re.sub(r"\s+", " ", str(row[1])).strip() if pd.notna(row[1]) else ""
        upper_name = raw_name.upper()
        if grant or upper_name not in lookup or lookup[upper_name] in seen_slugs:
            continue

        be_val = _parse_float(row[2])
        act_val = _parse_float(row[4])
        pct_val = _parse_float(str(row[6]).replace("%", "")) if len(row) > 6 and pd.notna(row[6]) else None
        coppy_val = _parse_float(str(row[7]).replace("%", "")) if len(row) > 7 and pd.notna(row[7]) else None
        if be_val is None or act_val is None or be_val <= 0:
            continue

        util_pct = round((act_val / be_val) * 100.0, 2) if pct_val is None else round(pct_val, 2)
        slug = lookup[upper_name]
        seen_slugs.add(slug)
        records.append({"series_id": f"CGA_MIN_{slug}_BE_CR", "obs_date": obs_date, "value": round(be_val, 2), "base_year": "NA"})
        records.append({"series_id": f"CGA_MIN_{slug}_ACTUAL_CR", "obs_date": obs_date, "value": round(act_val, 2), "base_year": "NA"})
        records.append({"series_id": f"CGA_MIN_{slug}_UTIL_PCT", "obs_date": obs_date, "value": util_pct, "base_year": "NA"})
        if coppy_val is not None:
            records.append({"series_id": f"CGA_MIN_{slug}_COPPY_PCT", "obs_date": obs_date, "value": round(coppy_val, 2), "base_year": "NA"})

    if not records:
        raise ValueError(f"CGA TotalExpenditure HTML ({obs_date}) parsed zero ministry rows")
    return records


def _extract_cga_ministry_budget_utilisation(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """
    Fetch official CGA Ministry-wise Monthly Accounts (`TotalExpenditure{YY}{MM}.HTM`) via 2-hop
    discovery from `https://cga.nic.in/MonthlyReport/Published/{month}/{fy}.aspx`.
    In backfill mode, pulls quarterly snapshots (Q1=Jun, Q2=Sep, Q3=Dec, Q4=Mar) + latest published month.
    """
    today = dt.date.today()
    cur_fy_start = today.year if today.month >= 4 else today.year - 1
    cur_fy = f"{cur_fy_start}-{cur_fy_start + 1}"

    # Discover latest published month of current FY from the monthly report sidebar
    latest_month: int | None = None
    probe_resp = fetch_with_retry(
        f"https://cga.nic.in/MonthlyReport/Published/10/{cur_fy}.aspx",
        session=session,
        timeout=25,
    )
    avail_months = [
        int(m)
        for m in re.findall(rf"/MonthlyReport/Published/(\d+)/{re.escape(cur_fy)}\.aspx", probe_resp.text, re.I)
    ]
    if avail_months:
        # Fiscal year order: 4..12 then 1..3
        fy_order = [4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3]
        ordered = [m for m in fy_order if m in avail_months]
        latest_month = ordered[-1] if ordered else max(avail_months)

    targets: list[tuple[int, str]] = []
    if mode == "backfill":
        for fy_yr in range(2018, cur_fy_start):
            fy_str = f"{fy_yr}-{fy_yr + 1}"
            targets.extend([(6, fy_str), (9, fy_str), (12, fy_str), (3, fy_str)])
        for qm in (6, 9, 12, 3):
            if qm in avail_months:
                targets.append((qm, cur_fy))
        if latest_month and (latest_month, cur_fy) not in targets:
            targets.append((latest_month, cur_fy))
    else:
        if latest_month:
            targets.append((latest_month, cur_fy))

    bundles: list[ExtractorBundle] = []
    for month, fy in targets:
        fy_start = int(fy.split("-")[0])
        cal_yr = fy_start if month >= 4 else fy_start + 1
        obs_date = _month_end(cal_yr, month)
        try:
            page_url = f"https://cga.nic.in/MonthlyReport/Published/{month}/{fy}.aspx"
            page_resp = fetch_with_retry(page_url, session=session, timeout=25)
            m_dir = re.search(r"(/writereaddata/MonthAccount/[^/]+/)", page_resp.text, re.I)
            m_exp = re.search(r'href=["\']([^"\']*TotalExpenditure[^"\']*\.HTM)["\']', page_resp.text, re.I)
            if not (m_dir and m_exp):
                continue
            exp_url = f"https://cga.nic.in{m_dir.group(1)}{m_exp.group(1)}"
            exp_resp = fetch_with_retry(exp_url, session=session, timeout=30)
            records = parse_cga_ministry_expenditure_html(exp_resp.text, obs_date)
            bundles.append(
                {
                    "filename": f"cga_ministry_expenditure_{obs_date.isoformat()}.htm",
                    "raw_bytes": exp_resp.content,
                    "native_freq": "M",
                    "records": records,
                    "source_url": exp_url,
                }
            )
            logger.info("CGA Ministry Budget Utilisation (%s) -> %d rows", obs_date.isoformat(), len(records))
        except Exception as exc:
            logger.warning("Skipping CGA Ministry Expenditure %s m=%02d: %s", fy, month, exc)

    if not bundles:
        raise ValueError("No CGA Ministry-wise TotalExpenditure HTML reports could be fetched")
    return bundles


def parse_cga_union_accounts_html(html_text: str, obs_date: dt.date) -> list[ObservationRecord]:
    """Parse CGA MonthlyReport/Published/{month}/{fy}.aspx Union Accounts at a Glance table."""
    doc = lhtml.fromstring(html_text)
    target_rows: list[list[str]] = []
    for tbl in doc.xpath("//table"):
        rows = [
            [re.sub(r"\s+", " ", td.text_content()).strip() for td in tr.xpath("./th|./td")]
            for tr in tbl.xpath(".//tr")
        ]
        rows = [r for r in rows if any(r)]
        if len(rows) >= 8 and any("Capital Expenditure" in " ".join(r) for r in rows):
            target_rows = rows
            break

    if not target_rows:
        raise ValueError(f"CGA Union Accounts HTML ({obs_date}) missing summary table")

    row_map = [
        ("revenue receipts", "CGA_REVENUE_RECEIPTS_CR", None),
        ("tax revenue (net)", "CGA_NET_TAX_REVENUE_CR", None),
        ("non-tax revenue", "CGA_NON_TAX_REVENUE_CR", None),
        ("non-debt capital receipts", "CGA_NON_DEBT_CAP_RECEIPTS_CR", None),
        ("revenue expenditure", "CGA_REVENUE_EXPENDITURE_CR", None),
        ("interest payments", "CGA_INTEREST_PAYMENTS_CR", None),
        ("capital expenditure", "CGA_CENTRAL_CAPEX_CR", "CGA_CENTRAL_CAPEX_PCT_BE"),
        ("loans disbursed", "CGA_LOANS_DISBURSED_CR", None),
        ("total expenditure", "CGA_TOTAL_EXPENDITURE_CR", None),
        ("fiscal deficit", "CGA_FISCAL_DEFICIT_CR", "CGA_FISCAL_DEFICIT_PCT_BE"),
        ("primary deficit", "CGA_PRIMARY_DEFICIT_CR", None),
    ]

    records: list[ObservationRecord] = []
    seen: set[str] = set()
    capex_val: float | None = None
    revex_val: float | None = None
    loans_val: float | None = None

    for row in target_rows:
        label = " ".join(row[:3]).lower()
        for key, abs_id, pct_id in row_map:
            if key in label and abs_id not in seen:
                # Extract numeric columns: [BE, Actuals, %BE, (COPPY %BE)]
                raw_nums: list[float] = []
                pct_vals: list[float] = []
                for cell in row[2:]:
                    c = cell.strip()
                    if "%" in c:
                        v = _parse_float(c.replace("%", "").replace("(", "").replace(")", ""))
                        if v is not None:
                            pct_vals.append(v)
                    else:
                        v = _parse_float(c)
                        if v is not None:
                            raw_nums.append(v)
                if len(raw_nums) >= 2:
                    be_val, act_val = raw_nums[0], raw_nums[1]
                    records.append({"series_id": abs_id, "obs_date": obs_date, "value": act_val, "base_year": "NA"})
                    seen.add(abs_id)
                    pct_be = pct_vals[0] if pct_vals else (round((act_val / be_val) * 100.0, 2) if be_val > 0 else None)
                    if pct_id and pct_be is not None:
                        records.append({"series_id": pct_id, "obs_date": obs_date, "value": pct_be, "base_year": "NA"})
                    if abs_id == "CGA_CENTRAL_CAPEX_CR":
                        capex_val = act_val
                    elif abs_id == "CGA_REVENUE_EXPENDITURE_CR":
                        revex_val = act_val
                    elif abs_id == "CGA_LOANS_DISBURSED_CR":
                        loans_val = act_val
                    elif abs_id == "CGA_NET_TAX_REVENUE_CR" and len(pct_vals) >= 2 and pct_vals[1] > 0:
                        # Proxy YoY buoyancy differential from Current %BE vs COPPY %BE
                        buoy = round(((pct_vals[0] / pct_vals[1]) - 1.0) * 100.0, 2)
                        records.append({"series_id": "CGA_DIRECT_TAX_BUOYANCY", "obs_date": obs_date, "value": buoy, "base_year": "NA"})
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
    if capex_val is not None and loans_val is not None:
        records.append(
            {
                "series_id": "CGA_CAPEX_EX_LOANS_CR",
                "obs_date": obs_date,
                "value": round(capex_val - loans_val, 2),
                "base_year": "NA",
            }
        )

    if not records:
        raise ValueError(f"CGA Union Accounts HTML ({obs_date}) parsed zero rows")
    return records


def _extract_cga_union_accounts_history(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """Backfill monthly CGA Union Accounts at a Glance across FY24-25, FY25-26, and FY26-27."""
    today = dt.date.today()
    cur_fy_start = today.year if today.month >= 4 else today.year - 1
    fy_order = [4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3]

    fys = (
        [f"{y}-{y + 1}" for y in range(2017, cur_fy_start + 1)]
        if mode == "backfill"
        else [f"{cur_fy_start}-{cur_fy_start + 1}"]
    )

    bundles: list[ExtractorBundle] = []
    for fy in fys:
        fy_start = int(fy.split("-")[0])
        months_to_try = fy_order
        if mode != "backfill":
            # Probe current FY sidebar for latest published month only
            probe = fetch_with_retry(f"https://cga.nic.in/MonthlyReport/Published/10/{fy}.aspx", session=session, timeout=20)
            avail = [int(m) for m in re.findall(rf"/MonthlyReport/Published/(\d+)/{re.escape(fy)}\.aspx", probe.text, re.I)]
            ordered = [m for m in fy_order if m in avail]
            months_to_try = [ordered[-1]] if ordered else [10]

        for month in months_to_try:
            cal_yr = fy_start if month >= 4 else fy_start + 1
            obs_date = _month_end(cal_yr, month)
            if obs_date > today:
                continue
            url = f"https://cga.nic.in/MonthlyReport/Published/{month}/{fy}.aspx"
            try:
                resp = session.get(url, verify=False, timeout=20)
                if resp.status_code != 200 or "Capital Expenditure" not in resp.text:
                    continue
                records = parse_cga_union_accounts_html(resp.text, obs_date)
                bundles.append(
                    {
                        "filename": f"cga_union_accounts_{obs_date.isoformat()}.html",
                        "raw_bytes": resp.content,
                        "native_freq": "M",
                        "records": records,
                        "source_url": url,
                    }
                )
            except Exception as exc:
                logger.debug("Skipping CGA Union Accounts %s m=%02d: %s", fy, month, exc)

    if not bundles:
        raise ValueError("No CGA Union Accounts monthly HTML pages could be parsed")
    logger.info("CGA Union Accounts history (%s) -> %d monthly issues", mode, len(bundles))
    return bundles


def _parse_cga_dtl_tables(
    html_text: str,
    title_to_series: list[tuple[str, str]],
    *,
    use_ytd: bool = False,
) -> list[ObservationRecord]:
    """Parse CGA DTL3 (Tax Revenue) or DTL2 (Financing / Market Borrowings) multi-table HTML."""
    month_lookup = {
        "april": 4, "may": 5, "june": 6, "july": 7, "august": 8, "september": 9,
        "october": 10, "november": 11, "december": 12, "january": 1, "february": 2, "march": 3,
    }
    parts = re.split(r"<table\b", html_text, flags=re.I)
    if len(parts) < 2:
        return []

    records: list[ObservationRecord] = []
    for i in range(1, len(parts)):
        heading = html_lib.unescape(re.sub(r"<[^>]+>", " ", parts[i - 1]))
        heading = re.sub(r"\s+", " ", heading).strip()[-180:].lower()
        matched_sid: str | None = None
        for key, sid in title_to_series:
            if key in heading:
                matched_sid = sid
                break
        if not matched_sid:
            continue

        tbl_html = "<table" + parts[i].split("</table>", 1)[0] + "</table>"
        try:
            dfs = pd.read_html(io.StringIO(tbl_html), flavor="lxml")
        except Exception:
            continue
        if not dfs or dfs[0].shape[0] < 4 or dfs[0].shape[1] < 5:
            continue
        df = dfs[0]

        # Header row 0 has FY labels in cols 1/2 (curr FY) and 3/4 (prev FY)
        fy_cols: list[tuple[int, int]] = []
        for col_idx in (1, 3):
            m_fy = re.search(r"(20\d{2})\s*[-–]\s*\d{2}", str(df.iloc[0, col_idx]))
            if m_fy:
                val_col = col_idx + 1 if use_ytd else col_idx
                fy_cols.append((int(m_fy.group(1)), val_col))
        if not fy_cols:
            continue

        for r_idx in range(2, len(df)):
            m_name = re.sub(r"[^a-z]", "", str(df.iloc[r_idx, 0]).lower())
            mon = next((m_num for k, m_num in month_lookup.items() if m_name.startswith(k)), None)
            if not mon:
                continue
            for fy_start, val_col in fy_cols:
                val = _parse_float(df.iloc[r_idx, val_col])
                if val is None:
                    continue
                cal_yr = fy_start if mon >= 4 else fy_start + 1
                obs_date = _month_end(cal_yr, mon)
                records.append(
                    {
                        "series_id": matched_sid,
                        "obs_date": obs_date,
                        "value": round(val, 2),
                        "base_year": "NA",
                    }
                )
    return records


def _extract_cga_tax_and_borrowings(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """
    Extract CGA monthly Tax Revenue breakdown (DTL3: Gross Tax, Corp Tax, PIT, Customs, Excise)
    and Central Net Market Borrowings (DTL2) via 2-hop discovery from MonthlyReport pages.
    Each DTL file contains 24 months (curr + prev FY), so sampling alternate FYs backfills 2017-2026 cleanly.
    """
    today = dt.date.today()
    cur_fy_start = today.year if today.month >= 4 else today.year - 1
    cur_fy = f"{cur_fy_start}-{cur_fy_start + 1}"

    # Find latest month of current FY
    probe = fetch_with_retry(f"https://cga.nic.in/MonthlyReport/Published/10/{cur_fy}.aspx", session=session, timeout=20)
    fy_order = [4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3]
    avail = [int(m) for m in re.findall(rf"/MonthlyReport/Published/(\d+)/{re.escape(cur_fy)}\.aspx", probe.text, re.I)]
    ordered = [m for m in fy_order if m in avail]
    latest_m = ordered[-1] if ordered else 10

    targets: list[tuple[int, str]] = [(latest_m, cur_fy)]
    if mode == "backfill":
        for fy_yr in range(cur_fy_start - 2, 2017, -2):
            targets.append((3, f"{fy_yr}-{fy_yr + 1}"))

    dtl3_map = [
        ("gross tax revenue", "CGA_GROSS_TAX_REVENUE_CR"),
        ("income other than corporate", "CGA_INCOME_TAX_CR"),
        ("corporate tax", "CGA_CORP_TAX_CR"),
        ("(customs)", "CGA_CUSTOMS_DUTY_CR"),
        ("union excise duties", "CGA_EXCISE_DUTY_CR"),
    ]
    dtl2_map = [
        ("(market borrowings)", "CGA_CENTRAL_NET_MARKET_BORROWINGS_CR"),
    ]

    bundles: list[ExtractorBundle] = []
    for month, fy in targets:
        try:
            page_url = f"https://cga.nic.in/MonthlyReport/Published/{month}/{fy}.aspx"
            page_resp = session.get(page_url, verify=False, timeout=20)
            if page_resp.status_code != 200:
                continue
            m_dir = re.search(r"(/writereaddata/MonthAccount/[^/]+/)", page_resp.text, re.I)
            if not m_dir:
                continue
            base_dir = m_dir.group(1)

            m_dtl3 = re.search(r'href=["\'](DTL3[^"\'/\\]*\.htm[l]?)["\']', page_resp.text, re.I)
            if m_dtl3:
                u3 = f"https://cga.nic.in{base_dir}{m_dtl3.group(1)}"
                r3 = session.get(u3, verify=False, timeout=25)
                if r3.status_code == 200:
                    recs = _parse_cga_dtl_tables(r3.text, dtl3_map, use_ytd=False)
                    # Derive Direct Tax Total (Corp + PIT) & Indirect Tax Total (Gross - Direct)
                    by_d: dict[dt.date, dict[str, float]] = {}
                    for rec in recs:
                        by_d.setdefault(rec["obs_date"], {})[rec["series_id"]] = float(rec["value"])
                    for d_obs, vals in sorted(by_d.items()):
                        if "CGA_CORP_TAX_CR" in vals and "CGA_INCOME_TAX_CR" in vals:
                            direct = round(vals["CGA_CORP_TAX_CR"] + vals["CGA_INCOME_TAX_CR"], 2)
                            recs.append({"series_id": "CGA_DIRECT_TAX_TOTAL_CR", "obs_date": d_obs, "value": direct, "base_year": "NA"})
                            if "CGA_GROSS_TAX_REVENUE_CR" in vals:
                                indirect = round(vals["CGA_GROSS_TAX_REVENUE_CR"] - direct, 2)
                                recs.append({"series_id": "CGA_INDIRECT_TAX_TOTAL_CR", "obs_date": d_obs, "value": indirect, "base_year": "NA"})
                    if recs:
                        bundles.append(
                            {
                                "filename": f"cga_dtl3_tax_{fy}_{month:02d}.htm",
                                "raw_bytes": r3.content,
                                "native_freq": "M",
                                "records": recs,
                                "source_url": u3,
                            }
                        )

            m_dtl2 = re.search(r'href=["\'](DTL2[^"\'/\\]*\.htm[l]?)["\']', page_resp.text, re.I)
            if m_dtl2:
                u2 = f"https://cga.nic.in{base_dir}{m_dtl2.group(1)}"
                r2 = session.get(u2, verify=False, timeout=25)
                if r2.status_code == 200:
                    recs2 = _parse_cga_dtl_tables(r2.text, dtl2_map, use_ytd=True)
                    if recs2:
                        bundles.append(
                            {
                                "filename": f"cga_dtl2_borrowings_{fy}_{month:02d}.htm",
                                "raw_bytes": r2.content,
                                "native_freq": "M",
                                "records": recs2,
                                "source_url": u2,
                            }
                        )
        except Exception as exc:
            logger.warning("Skipping CGA DTL %s m=%02d: %s", fy, month, exc)

    if not bundles:
        raise ValueError("No CGA DTL3/DTL2 tax & borrowing tables could be parsed")
    logger.info("CGA Tax & Borrowings DTL (%s) -> %d files", mode, len(bundles))
    return bundles


def _hbsie_fy_end_date(fy_cell: Any) -> dt.date | None:
    s = str(fy_cell or "").strip()
    m = re.match(r"^(19\d{2}|20\d{2})\s*[-–]\s*(\d{2})", s)
    if not m:
        return None
    end_yr = int(m.group(1)) + 1
    if end_yr < 2000:
        return None
    return dt.date(end_yr, 3, 31)


def _extract_rbi_hbsie_central_finances(session: Any) -> list[ExtractorBundle]:
    """
    Backfill Central Government Finances (2000-2017 annual FY-end actuals) from RBI HBSIE
    Tables 86 (Key Deficit Indicators), 87 (Receipts), and 89 (Major Heads of Expenditure).
    Emits only pre-2017-04 March-31 annual prints so they never collide with monthly FYTD CGA
    actuals from 2017-04 onward.
    """
    cutoff = dt.date(2017, 4, 1)
    resp = fetch_with_retry(RBI_HBSIE_URL, session=session, timeout=25)
    table_urls: dict[int, str] = {}
    for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", resp.text, re.S | re.I):
        m_x = re.search(r'https?://rbidocs\.rbi\.org\.in/[^\s"\'<>]+\.xlsx?', tr, re.I)
        if not m_x:
            continue
        txt = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", tr)).strip()
        m_t = re.search(r"Table\s+(\d+)\s*:", txt, re.I)
        if m_t:
            table_urls[int(m_t.group(1))] = m_x.group(0)

    def _load_hbsie_rows(tnum: int) -> tuple[str, bytes, list[tuple[Any, ...]]]:
        u = table_urls[tnum]
        r = fetch_with_retry(u, session=session, timeout=30)
        wb = openpyxl.load_workbook(io.BytesIO(r.content), read_only=True, data_only=True)
        try:
            ws = wb[wb.sheetnames[0]]
            return u, r.content, list(ws.iter_rows(values_only=True))
        finally:
            wb.close()

    bundles: list[ExtractorBundle] = []

    # Table 86: Key Deficit Indicators of the Central Government (GFD, Gross Primary Deficit)
    if 86 in table_urls:
        u, raw, rows = _load_hbsie_rows(86)
        recs: list[ObservationRecord] = []
        for row in rows:
            obs_d = _hbsie_fy_end_date(row[1] if len(row) > 1 else None)
            if not obs_d or obs_d >= cutoff or len(row) < 5:
                continue
            gfd = _parse_float(row[2])
            gpd = _parse_float(row[4])
            if gfd is not None:
                recs.append({"series_id": "CGA_FISCAL_DEFICIT_CR", "obs_date": obs_d, "value": round(gfd, 2), "base_year": "NA"})
            if gpd is not None:
                recs.append({"series_id": "CGA_PRIMARY_DEFICIT_CR", "obs_date": obs_d, "value": round(gpd, 2), "base_year": "NA"})
        if recs:
            bundles.append({"filename": "rbi_hbsie_t86_central_deficits.xlsx", "raw_bytes": raw, "native_freq": "A", "records": recs, "source_url": u})

    # Table 87: Central Government Receipts - Major Components (Net Tax Revenue, Revenue Receipts)
    if 87 in table_urls:
        u, raw, rows = _load_hbsie_rows(87)
        recs = []
        for row in rows:
            obs_d = _hbsie_fy_end_date(row[1] if len(row) > 1 else None)
            if not obs_d or obs_d >= cutoff or len(row) < 13:
                continue
            net_tax = _parse_float(row[2])
            rev_rec = _parse_float(row[12])
            if net_tax is not None:
                recs.append({"series_id": "CGA_NET_TAX_REVENUE_CR", "obs_date": obs_d, "value": round(net_tax, 2), "base_year": "NA"})
            if rev_rec is not None:
                recs.append({"series_id": "CGA_REVENUE_RECEIPTS_CR", "obs_date": obs_d, "value": round(rev_rec, 2), "base_year": "NA"})
        if recs:
            bundles.append({"filename": "rbi_hbsie_t87_central_receipts.xlsx", "raw_bytes": raw, "native_freq": "A", "records": recs, "source_url": u})

    # Table 89: Major Heads of Expenditure of the Central Government (Revex, Interest, Capex)
    if 89 in table_urls:
        u, raw, rows = _load_hbsie_rows(89)
        recs = []
        for row in rows:
            obs_d = _hbsie_fy_end_date(row[1] if len(row) > 1 else None)
            if not obs_d or obs_d >= cutoff or len(row) < 7:
                continue
            revex = _parse_float(row[2])
            interest = _parse_float(row[4])
            capex = _parse_float(row[6])
            if revex is not None:
                recs.append({"series_id": "CGA_REVENUE_EXPENDITURE_CR", "obs_date": obs_d, "value": round(revex, 2), "base_year": "NA"})
            if interest is not None:
                recs.append({"series_id": "CGA_INTEREST_PAYMENTS_CR", "obs_date": obs_d, "value": round(interest, 2), "base_year": "NA"})
            if capex is not None:
                recs.append({"series_id": "CGA_CENTRAL_CAPEX_CR", "obs_date": obs_d, "value": round(capex, 2), "base_year": "NA"})
            if capex is not None and revex and revex > 0:
                recs.append({"series_id": "CGA_CAPEX_REVEX_RATIO", "obs_date": obs_d, "value": round(capex / revex, 4), "base_year": "NA"})
        if recs:
            bundles.append({"filename": "rbi_hbsie_t89_central_expenditure.xlsx", "raw_bytes": raw, "native_freq": "A", "records": recs, "source_url": u})

    if not bundles:
        raise ValueError("RBI HBSIE Central Government Finances (T86/T87/T89) parsed zero workbooks")
    logger.info("RBI HBSIE Central Finances (T86/T87/T89) -> %d rows", sum(len(b["records"]) for b in bundles))
    return bundles


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Extract CGA Union Accounts (monthly history + T24 + DTL tax/borrowings), Ministry Budget Utilisation, Combined Govt (T48), and GST PDFs."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        bulletin_html = fetch_with_retry(RBI_BULLETIN_URL, session=session, timeout=25).text
        tasks = [
            ("CGA Union Accounts History", lambda: _extract_cga_union_accounts_history(session, mode=mode)),
            ("CGA Tax & Borrowings DTL", lambda: _extract_cga_tax_and_borrowings(session, mode=mode)),
            ("CGA Union Accounts T24", lambda: [_extract_cga_union_accounts_t24(session, bulletin_html)]),
            ("RBI HBSIE Central Finances (2000-2017)", lambda: _extract_rbi_hbsie_central_finances(session)),
            ("CGA Ministry Budget Utilisation", lambda: _extract_cga_ministry_budget_utilisation(session, mode=mode)),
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
