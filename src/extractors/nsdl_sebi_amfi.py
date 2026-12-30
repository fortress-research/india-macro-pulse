"""
India Macro Pulse — Wave 2 Extractor: NSDL FPI, AMFI Daily NAV & Capital Issues
Primary Sources:
  1. AMFI Daily NAVAll.txt (https://www.amfiindia.com/spages/NAVAll.txt)
     - Official daily NAV dump across all Indian mutual fund schemes; computes daily active scheme count
       and median equity/all-scheme NAV proxy (`AMFI_ACTIVE_SCHEMES_COUNT`, `AMFI_NAV_MEDIAN_INDEX`).
  2. NSDL Daily FPI Trends (https://www.fpi.nsdl.co.in/web/Reports/Latest.aspx)
     - Confirmed depository FPI daily Equity/Debt investment figures.
  3. RBI Monthly Bulletin Table 31 (New Capital Issues by Non-Government Public Ltd Companies)
     - Primary paper-supply gauge (`SEBI_NEW_CAPITAL_ISSUES_CR`).
"""

from __future__ import annotations

import datetime as dt
import io
import logging
import re
import statistics
from typing import Any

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

AMFI_NAV_URL = "https://www.amfiindia.com/spages/NAVAll.txt"
AMFI_MONTHLY_URL = "https://www.amfiindia.com/research-information/amfi-monthly"
NSDL_FPI_LATEST_URL = "https://www.fpi.nsdl.co.in/web/Reports/Latest.aspx"
NSDL_FPI_YEARWISE_URL = "https://www.fpi.nsdl.co.in/web/Reports/Yearwise.aspx?RptType=5"
RBI_BULLETIN_URL = "https://www.rbi.org.in/Scripts/BS_ViewBulletin.aspx"
SEBI_BULLETIN_LIST_URL = "https://www.sebi.gov.in/sebiweb/home/HomeAction.do?doListing=yes&sid=4&ssid=80&smid=107"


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


def _extract_amfi_nav(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(AMFI_NAV_URL, session=session, timeout=40)
    text = resp.content.decode("utf-8", errors="replace")

    navs: list[float] = []
    latest_date: dt.date | None = None
    for line in text.splitlines():
        parts = line.split(";")
        if len(parts) < 6 or parts[0].strip().lower() == "scheme code":
            continue
        # Format has 6 cols (legacy) or 8 cols (current: ...;Plan;Option;Net Asset Value;Date)
        nav_str = parts[-2].strip()
        date_str = parts[-1].strip()
        nav = _parse_float(nav_str)
        if nav is None or nav <= 0:
            continue
        navs.append(nav)
        if latest_date is None:
            try:
                latest_date = dt.datetime.strptime(date_str, "%d-%b-%Y").date()
            except ValueError:
                pass

    if not navs:
        raise ValueError("AMFI NAVAll.txt parsed zero valid NAV rows")

    obs_date = latest_date or dt.date.today()
    records: list[ObservationRecord] = [
        {"series_id": "AMFI_ACTIVE_SCHEMES_COUNT", "obs_date": obs_date, "value": float(len(navs)), "base_year": "NA"},
        {
            "series_id": "AMFI_NAV_MEDIAN_INDEX",
            "obs_date": obs_date,
            "value": round(statistics.median(navs), 4),
            "base_year": "NA",
        },
    ]
    logger.info("AMFI NAVAll.txt (%s) -> %d schemes, median NAV=%.2f", obs_date.isoformat(), len(navs), records[1]["value"])
    return {
        "filename": f"amfi_nav_all_{obs_date.isoformat()}.txt",
        "raw_bytes": resp.content,
        "native_freq": "D",
        "records": records,
        "source_url": AMFI_NAV_URL,
    }


def _extract_nsdl_fpi(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(NSDL_FPI_LATEST_URL, session=session, timeout=25)
    tables = pd.read_html(io.StringIO(resp.text), flavor="lxml")
    if not tables:
        raise ValueError("NSDL Daily FPI page returned zero HTML tables")

    obs_date = dt.date.today()
    m_dt = re.search(r"(\d{2}-[A-Za-z]{3}-20\d{2})", resp.text)
    if m_dt:
        try:
            obs_date = dt.datetime.strptime(m_dt.group(1), "%d-%b-%Y").date()
        except ValueError:
            pass

    records: list[ObservationRecord] = []
    t0 = tables[0]
    for _, row in t0.iterrows():
        joined = " ".join(str(x) for x in row if pd.notna(x)).lower()
        nums = [_parse_float(x) for x in row if _parse_float(x) is not None]
        if "equity" in joined and "total" in joined and nums and not any(r["series_id"] == "NSDL_FPI_EQUITY_NET_CR" for r in records):
            records.append({"series_id": "NSDL_FPI_EQUITY_NET_CR", "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
        elif "debt" in joined and "total" in joined and nums and not any(r["series_id"] == "NSDL_FPI_DEBT_NET_CR" for r in records):
            records.append({"series_id": "NSDL_FPI_DEBT_NET_CR", "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})

    # Always capture total daily FPI derivative open interest (Rs Cr) from Table 2
    if len(tables) >= 2 and not tables[1].empty:
        total_oi_cr = 0.0
        for _, row in tables[1].iterrows():
            nums = [_parse_float(x) for x in row if _parse_float(x) is not None]
            if len(nums) >= 6:
                total_oi_cr += nums[-1]
        if total_oi_cr > 0:
            records.append(
                {
                    "series_id": "NSDL_FPI_DERIV_OI_CR",
                    "obs_date": obs_date,
                    "value": round(total_oi_cr, 2),
                    "base_year": "NA",
                }
            )

    if not records:
        raise ValueError("NSDL Daily FPI page parsed zero equity/debt/derivative observations")
    logger.info("NSDL Daily FPI (%s) -> %d rows", obs_date.isoformat(), len(records))
    return {
        "filename": f"nsdl_fpi_daily_{obs_date.isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "D",
        "records": records,
        "source_url": NSDL_FPI_LATEST_URL,
    }


def _extract_rbi_capital_issues_t31(session: Any) -> ExtractorBundle:
    html = fetch_with_retry(RBI_BULLETIN_URL, session=session, timeout=25).text
    m = re.search(r"https://rbidocs\.rbi\.org\.in/rdocs/Bulletin/DOCs/31T_[^\s\"'<>]+\.XLSX", html, re.I)
    if not m:
        raise ValueError("RBI Bulletin Table 31 (New Capital Issues) XLSX link not found")
    url = m.group(0)
    resp = fetch_with_retry(url, session=session, timeout=30)
    wb = openpyxl.load_workbook(io.BytesIO(resp.content), read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    obs_date = dt.date.today().replace(day=1) - dt.timedelta(days=1)
    records: list[ObservationRecord] = []
    for row in rows:
        lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
        if "total" in lbl and "issues" not in lbl:
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if nums:
                records.append({"series_id": "SEBI_NEW_CAPITAL_ISSUES_CR", "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                break

    if not records:
        # Capture first numeric summary row (Equity Shares) if Total row label differs
        for row in rows[4:]:
            lbl = next((re.sub(r"\s+", " ", str(c)).strip().lower() for c in row[:3] if c is not None and str(c).strip()), "")
            if "equity" in lbl:
                nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
                if nums:
                    records.append({"series_id": "SEBI_NEW_CAPITAL_ISSUES_CR", "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                    break

    if not records:
        raise ValueError("RBI Table 31 (New Capital Issues) parsed zero rows")
    logger.info("RBI Table 31 New Capital Issues -> %d rows", len(records))
    return {
        "filename": f"rbi_t31_capital_issues_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": url,
    }


def _extract_nsdl_yearwise_fpi(session: Any) -> ExtractorBundle:
    """Fetch 35-year official NSDL Financial-Year FPI Net Investment history (Equity & Debt, Rs Cr)."""
    resp = fetch_with_retry(NSDL_FPI_YEARWISE_URL, session=session, timeout=25)
    tables = pd.read_html(io.StringIO(resp.text), flavor="lxml")
    if len(tables) < 2:
        raise ValueError("NSDL Yearwise FPI page did not return expected history table")

    df = tables[1]
    records: list[ObservationRecord] = []
    for _, row in df.iterrows():
        fy_str = str(row.iloc[0] or "").strip()
        m = re.match(r"^(19\d{2}|20\d{2})-(\d{2})", fy_str)
        if not m:
            continue
        end_yr = int(m.group(1)) + 1
        obs_date = min(dt.date(end_yr, 3, 31), dt.date.today())
        eq_val = _parse_float(row.iloc[1])
        debt_val = _parse_float(row.iloc[2])
        if eq_val is not None:
            records.append({"series_id": "NSE_FII_NET_CR", "obs_date": obs_date, "value": eq_val, "base_year": "NA"})
            records.append({"series_id": "NSDL_FPI_EQUITY_FY_CR", "obs_date": obs_date, "value": eq_val, "base_year": "NA"})
        if debt_val is not None:
            records.append({"series_id": "NSDL_FPI_DEBT_FY_CR", "obs_date": obs_date, "value": debt_val, "base_year": "NA"})

    if not records:
        raise ValueError("NSDL Yearwise FPI table parsed zero financial-year rows")
    logger.info("NSDL Yearwise FPI -> %d rows", len(records))
    return {
        "filename": f"nsdl_fpi_yearwise_{dt.date.today().isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "A",
        "records": records,
        "source_url": NSDL_FPI_YEARWISE_URL,
    }


def _month_end(year: int, month: int) -> dt.date:
    if month == 12:
        return dt.date(year, 12, 31)
    return dt.date(year, month + 1, 1) - dt.timedelta(days=1)


def _clean_pdf_num(val: Any) -> float | None:
    """Parse PDF numbers that may contain internal spacing artifacts like '1 ,09,621.41' or '- 30,598.76'."""
    if val is None:
        return None
    s = re.sub(r"\s+", "", str(val)).replace(",", "")
    if not s or s.lower() in {"-", "na", "n/a", "nil", ".."}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _extract_amfi_monthly_aum_pdf(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """
    Extract official monthly AMFI Mutual Fund Summary PDFs (`am{mon}{yyyy}repo.pdf`):
      - `AMFI_ACTIVE_MF_CASH_PCT`: (Overnight + Liquid + Money Market AUM) / Grand Total AUM * 100
      - `AMFI_SMID_EQUITY_SHARE_PCT`: (Mid Cap + Small Cap AUM) / Sub Total II Equity AUM * 100
      - `AMFI_EQUITY_NET_INFLOW_CR`: Sub Total II Equity Net Inflow (Rs Cr)
      - `AMFI_DEBT_MF_NET_INFLOW_CR`: Sub Total I Debt Net Inflow (Rs Cr)
      - `AMFI_EQUITY_REDEMPTION_SALES_RATIO`: Sub Total II Equity Redemption / Funds Mobilized * 100
      - `AMFI_TOTAL_AUM_CR`: Grand Total Industry AUM (Rs Cr)
    """
    page_resp = fetch_with_retry(AMFI_MONTHLY_URL, session=session, timeout=25)
    pdf_urls = list(
        dict.fromkeys(
            re.findall(r"https?://portal\.amfiindia\.com/spages/am[a-z]{3}20\d{2}repo\.pdf", page_resp.text, re.I)
        )
    )
    if mode == "backfill":
        today = dt.date.today()
        y, m = today.year, today.month
        for _ in range(96):  # Back to ~2019 (standardized AMFI category format)
            m -= 1
            if m == 0:
                m = 12
                y -= 1
            if y < 2019 or (y == 2019 and m < 4):
                break
            mon_abbr = dt.date(y, m, 1).strftime("%b").lower()
            cand = f"https://portal.amfiindia.com/spages/am{mon_abbr}{y}repo.pdf"
            if cand.lower() not in {u.lower() for u in pdf_urls}:
                pdf_urls.append(cand)
    if not pdf_urls:
        raise ValueError("AMFI monthly research page did not list any am{mon}{yyyy}repo.pdf links")

    target_urls = pdf_urls if mode == "backfill" else pdf_urls[:1]
    bundles: list[ExtractorBundle] = []

    for pdf_url in target_urls:
        m_fn = re.search(r"am([a-z]{3})(20\d{2})repo\.pdf", pdf_url, re.I)
        if not m_fn:
            continue
        try:
            d0 = dt.datetime.strptime(f"{m_fn.group(1)} {m_fn.group(2)}", "%b %Y").date()
            obs_date = _month_end(d0.year, d0.month)
        except ValueError:
            continue

        try:
            resp = session.get(pdf_url, verify=False, timeout=25)
            if resp.status_code != 200 or resp.content[:4] != b"%PDF":
                continue
            with pdfplumber.open(io.BytesIO(resp.content)) as pdf:
                tables = pdf.pages[0].extract_tables() or []
            if not tables:
                continue

            cash_aum = 0.0
            smid_aum = 0.0
            equity_aum: float | None = None
            equity_net_inflow: float | None = None
            equity_mobilized: float | None = None
            equity_redemption: float | None = None
            debt_net_inflow: float | None = None
            grand_total_aum: float | None = None

            for tbl in tables:
                for row in tbl:
                    if not row or len(row) < 7:
                        continue
                    label = re.sub(r"\s+", " ", str(row[1] or row[0] or "")).strip().lower()
                    # Col 4 = Funds Mobilized, Col 5 = Repurchase/Redemption, Col 6 = Net Inflow, Col 7 = Net AUM
                    mobilized = _clean_pdf_num(row[4]) if len(row) > 4 else None
                    redemption = _clean_pdf_num(row[5]) if len(row) > 5 else None
                    net_flow = _clean_pdf_num(row[6]) if len(row) > 6 else None
                    aum = _clean_pdf_num(row[7]) if len(row) > 7 else None
                    if aum is None and len(row) == 7:
                        aum = _clean_pdf_num(row[6])
                        net_flow = _clean_pdf_num(row[5])

                    if label in {"overnight fund", "liquid fund", "money market fund"} and aum is not None:
                        cash_aum += aum
                    elif label in {"mid cap fund", "small cap fund"} and aum is not None:
                        smid_aum += aum
                    elif label.startswith("sub total - i") and not label.startswith("sub total - ii") and not label.startswith("sub total - iv") and debt_net_inflow is None:
                        if net_flow is not None:
                            debt_net_inflow = net_flow
                    elif label.startswith("sub total - ii") and equity_aum is None and aum is not None:
                        equity_aum = aum
                        equity_net_inflow = net_flow
                        equity_mobilized = mobilized
                        equity_redemption = redemption
                    elif label == "grand total" and aum is not None:
                        grand_total_aum = aum

            records: list[ObservationRecord] = []
            if grand_total_aum and grand_total_aum > 0:
                records.append(
                    {"series_id": "AMFI_TOTAL_AUM_CR", "obs_date": obs_date, "value": round(grand_total_aum, 2), "base_year": "NA"}
                )
                if cash_aum > 0:
                    records.append(
                        {
                            "series_id": "AMFI_ACTIVE_MF_CASH_PCT",
                            "obs_date": obs_date,
                            "value": round((cash_aum / grand_total_aum) * 100.0, 2),
                            "base_year": "NA",
                        }
                    )
            if equity_aum and equity_aum > 0 and smid_aum > 0:
                records.append(
                    {
                        "series_id": "AMFI_SMID_EQUITY_SHARE_PCT",
                        "obs_date": obs_date,
                        "value": round((smid_aum / equity_aum) * 100.0, 2),
                        "base_year": "NA",
                    }
                )
            if equity_net_inflow is not None:
                records.append(
                    {
                        "series_id": "AMFI_EQUITY_NET_INFLOW_CR",
                        "obs_date": obs_date,
                        "value": round(equity_net_inflow, 2),
                        "base_year": "NA",
                    }
                )
            if debt_net_inflow is not None:
                records.append(
                    {
                        "series_id": "AMFI_DEBT_MF_NET_INFLOW_CR",
                        "obs_date": obs_date,
                        "value": round(debt_net_inflow, 2),
                        "base_year": "NA",
                    }
                )
            if equity_mobilized and equity_mobilized > 0 and equity_redemption is not None:
                records.append(
                    {
                        "series_id": "AMFI_EQUITY_REDEMPTION_SALES_RATIO",
                        "obs_date": obs_date,
                        "value": round((equity_redemption / equity_mobilized) * 100.0, 2),
                        "base_year": "NA",
                    }
                )

            if records:
                bundles.append(
                    {
                        "filename": f"amfi_monthly_aum_{obs_date.isoformat()}.pdf",
                        "raw_bytes": resp.content,
                        "native_freq": "M",
                        "records": records,
                        "source_url": pdf_url,
                    }
                )
                logger.info("AMFI Monthly AUM PDF (%s) -> %d rows", obs_date.isoformat(), len(records))
        except Exception as exc:
            logger.warning("Skipping AMFI monthly PDF %s: %s", pdf_url, exc)

    if not bundles:
        raise ValueError("AMFI monthly summary PDFs parsed zero cash/SMID/AUM observations")
    return bundles


def _extract_sebi_demat_accounts(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """
    Extract official monthly Demat account net additions (`CDSL_NSDL_DEMAT_ADDITIONS` in lakhs)
    and total depository tally (`SEBI_DEMAT_ACCOUNTS_CRORE`) from SEBI Monthly Bulletin PDFs.
    """
    list_resp = fetch_with_retry(SEBI_BULLETIN_LIST_URL, session=session, timeout=25)
    bul_pages = list(
        dict.fromkeys(
            re.findall(
                r"https://www\.sebi\.gov\.in/reports-and-statistics/publications/[^\"']+sebi-bulletin[^\"']+\.html",
                list_resp.text,
                re.I,
            )
        )
    )
    if not bul_pages:
        raise ValueError("SEBI Monthly Bulletin listing page returned zero bulletin links")

    limit = 12 if mode == "backfill" else 1
    bundles: list[ExtractorBundle] = []

    for bp in bul_pages[:limit]:
        try:
            rp = fetch_with_retry(bp, session=session, timeout=25)
            m_pdf = re.search(r"https://www\.sebi\.gov\.in/sebi_data/attachdocs/[^\s\"'&<>]+\.pdf", rp.text, re.I)
            if not m_pdf:
                continue
            pdf_url = m_pdf.group(0)
            rpdf = fetch_with_retry(pdf_url, session=session, timeout=40)
            if rpdf.content[:4] != b"%PDF":
                continue

            obs_date: dt.date | None = None
            additions_lakh: float | None = None
            total_crore: float | None = None

            with pdfplumber.open(io.BytesIO(rpdf.content)) as pdf:
                for pg in pdf.pages[4:]:
                    txt = re.sub(r"\s+", " ", pg.extract_text() or "")
                    if "trends in demat accounts" not in txt.lower():
                        continue
                    pos = txt.lower().find("trends in demat accounts")
                    sec = txt[pos : pos + 900]

                    # Reporting month ("in November 2026" / "In October 2026")
                    m_mo = re.search(
                        r"\bin\s+(January|February|March|April|May|June|July|August|September|October|November|December)\s+(20\d{2})",
                        sec,
                        re.I,
                    )
                    if m_mo:
                        d0 = dt.datetime.strptime(f"{m_mo.group(1)} {m_mo.group(2)}", "%B %Y").date()
                        obs_date = _month_end(d0.year, d0.month)

                    # Pattern A: "addition of 25.7 lakh new demat accounts"
                    m_tot_add = re.search(r"addition\s+of\s+([\d.]+)\s+lakh\s+new\s+demat\s+accounts", sec, re.I)
                    if m_tot_add:
                        additions_lakh = _parse_float(m_tot_add.group(1))
                    else:
                        # Pattern B: "5.1 lakh net demat accounts were added with NSDL while CDSL added 28.5 lakh"
                        m_split = re.search(
                            r"([\d.]+)\s+lakh\s+net\s+demat\s+accounts\s+were\s+added\s+with\s+NSDL\s+while\s+CDSL\s+added\s+([\d.]+)\s+lakh",
                            sec,
                            re.I,
                        )
                        if m_split:
                            n_val = _parse_float(m_split.group(1))
                            c_val = _parse_float(m_split.group(2))
                            if n_val is not None and c_val is not None:
                                additions_lakh = round(n_val + c_val, 2)
                        else:
                            # Pattern C: "NSDL and CDSL added 4.0 lakh and 21.6 lakh"
                            m_both = re.search(
                                r"NSDL\s+and\s+CDSL\s+added\s+([\d.]+)\s+lakh\s+and\s+([\d.]+)\s+lakh",
                                sec,
                                re.I,
                            )
                            if m_both:
                                n_val = _parse_float(m_both.group(1))
                                c_val = _parse_float(m_both.group(2))
                                if n_val is not None and c_val is not None:
                                    additions_lakh = round(n_val + c_val, 2)

                    m_tally = re.search(r"(?:stood at|reached|tally of)\s+([\d.]+)\s+crore", sec, re.I)
                    if m_tally:
                        total_crore = _parse_float(m_tally.group(1))
                    break

            if obs_date is None or (additions_lakh is None and total_crore is None):
                continue

            records: list[ObservationRecord] = []
            if additions_lakh is not None:
                records.append(
                    {
                        "series_id": "CDSL_NSDL_DEMAT_ADDITIONS",
                        "obs_date": obs_date,
                        "value": additions_lakh,
                        "base_year": "NA",
                    }
                )
            if total_crore is not None:
                records.append(
                    {
                        "series_id": "SEBI_DEMAT_ACCOUNTS_CRORE",
                        "obs_date": obs_date,
                        "value": total_crore,
                        "base_year": "NA",
                    }
                )

            bundles.append(
                {
                    "filename": f"sebi_bulletin_demat_{obs_date.isoformat()}.pdf",
                    "raw_bytes": rpdf.content,
                    "native_freq": "M",
                    "records": records,
                    "source_url": pdf_url,
                }
            )
            logger.info("SEBI Bulletin Demat (%s) -> add=%.2fL, total=%sCr", obs_date.isoformat(), additions_lakh or 0.0, total_crore)
        except Exception as exc:
            logger.warning("Skipping SEBI Bulletin %s: %s", bp, exc)

    if not bundles:
        raise ValueError("SEBI Monthly Bulletin PDFs parsed zero Demat account observations")
    return bundles


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Run AMFI Daily NAV, AMFI Monthly AUM/Cash/SMID, SEBI Monthly Demat, NSDL Daily & Historical FPI, and RBI Table 31."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        tasks = [
            ("AMFI Daily NAV", lambda: [_extract_amfi_nav(session)]),
            ("AMFI Monthly AUM/Cash/SMID PDF", lambda: _extract_amfi_monthly_aum_pdf(session, mode=mode)),
            ("SEBI Bulletin Demat Accounts", lambda: _extract_sebi_demat_accounts(session, mode=mode)),
            ("NSDL Daily FPI", lambda: [_extract_nsdl_fpi(session)]),
            ("NSDL Yearwise FPI History", lambda: [_extract_nsdl_yearwise_fpi(session)]),
            ("RBI T31 New Capital Issues", lambda: [_extract_rbi_capital_issues_t31(session)]),
        ]
        for name, fn in tasks:
            try:
                bundles.extend(fn())
            except Exception as exc:
                logger.error("nsdl_sebi_amfi sub-feed FAILED [%s]: %s", name, exc)
                errors.append(f"{name}: {exc}")
    finally:
        session.close()

    if errors:
        raise PartialExtractionError(
            f"nsdl_sebi_amfi failed on {len(errors)} feed(s): " + " | ".join(errors),
            bundles=bundles,
        )
    return bundles
