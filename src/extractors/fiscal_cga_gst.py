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
    prev_fy = f"{cur_fy_start - 1}-{cur_fy_start}"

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
        targets.extend([(6, prev_fy), (9, prev_fy), (12, prev_fy), (3, prev_fy)])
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
        ("revenue expenditure", "CGA_REVENUE_EXPENDITURE_CR", None),
        ("interest payments", "CGA_INTEREST_PAYMENTS_CR", None),
        ("capital expenditure", "CGA_CENTRAL_CAPEX_CR", "CGA_CENTRAL_CAPEX_PCT_BE"),
        ("fiscal deficit", "CGA_FISCAL_DEFICIT_CR", "CGA_FISCAL_DEFICIT_PCT_BE"),
        ("primary deficit", "CGA_PRIMARY_DEFICIT_CR", None),
    ]

    records: list[ObservationRecord] = []
    seen: set[str] = set()
    capex_val: float | None = None
    revex_val: float | None = None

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

    if not records:
        raise ValueError(f"CGA Union Accounts HTML ({obs_date}) parsed zero rows")
    return records


def _extract_cga_union_accounts_history(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """Backfill monthly CGA Union Accounts at a Glance across FY24-25, FY25-26, and FY26-27."""
    today = dt.date.today()
    cur_fy_start = today.year if today.month >= 4 else today.year - 1
    fy_order = [4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3]

    fys = (
        [f"{cur_fy_start - 2}-{cur_fy_start - 1}", f"{cur_fy_start - 1}-{cur_fy_start}", f"{cur_fy_start}-{cur_fy_start + 1}"]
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


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Extract CGA Union Accounts (monthly history + T24), Ministry Budget Utilisation, Combined Govt (T48), and GST PDFs."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        bulletin_html = fetch_with_retry(RBI_BULLETIN_URL, session=session, timeout=25).text
        tasks = [
            ("CGA Union Accounts History", lambda: _extract_cga_union_accounts_history(session, mode=mode)),
            ("CGA Union Accounts T24", lambda: [_extract_cga_union_accounts_t24(session, bulletin_html)]),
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
