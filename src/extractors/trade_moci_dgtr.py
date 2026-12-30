"""
India Macro Pulse — Wave 3 Extractor: Trade, FDI & Dumping (MoCI TradeStat + RBI Bulletin T32/T35 + DGTR)
Primary Sources:
  1. MoCI / DGCIS TradeStat (https://tradestat.commerce.gov.in/eidb/commodity_wise_import)
     - Submits official CSRF-tokenized form POST for 2-digit HS commodity imports (US$ Million),
       extracting HS 84 (Machinery), HS 85 (Electrical Capital Goods), and HS 84+85 Total.
  2. RBI Monthly Bulletin Current Statistics (https://www.rbi.org.in/Scripts/BS_ViewBulletin.aspx)
     - Table 32 (Foreign Trade): Official monthly Total & Non-Oil Exports, Imports, and Trade Balance (US$ Mn).
     - Table 35 (Foreign Investment Inflows): Official monthly Gross FDI, Net FDI, Repatriation, and
       Outward FDI (US$ Mn) — primary regulator source replacing Akamai-blocked DPIIT portal.
  3. DGTR Anti-Dumping & Safeguard Duty Notifications (https://www.dgtr.gov.in/)
     - Logs loudly via `PartialExtractionError` if DGTR returns 404/503 (never fabricated).
"""

from __future__ import annotations

import datetime as dt
import io
import logging
import re
import time
from typing import Any

import openpyxl
import pandas as pd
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

TRADESTAT_URL = "https://tradestat.commerce.gov.in/eidb/commodity_wise_import"
TRADESTAT_CHINA_URL = "https://tradestat.commerce.gov.in/eidb/country_wise_import"
RBI_BULLETIN_URL = "https://www.rbi.org.in/Scripts/BS_ViewBulletin.aspx"
DGTR_NOTIF_URL = "https://www.dgtr.gov.in/anti-dumping-cases"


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


def parse_tradestat_hs_html(html: str, *, obs_date: dt.date | None = None) -> list[ObservationRecord]:
    """Parse MoCI TradeStat 2-digit HS import table for HS 15 (Edible Oils), HS 84, HS 85, and Capital Goods Total (US$ Mn)."""
    obs_date = obs_date or (dt.date.today().replace(day=1) - dt.timedelta(days=1))
    tables = pd.read_html(io.StringIO(html), flavor="lxml")
    records: list[ObservationRecord] = []
    hs15_val: float | None = None
    hs84_val: float | None = None
    hs85_val: float | None = None

    for tbl in tables:
        cols = [str(c).strip() for c in tbl.columns]
        if "HSCode" not in cols and tbl.shape[1] < 6:
            continue
        val_col_idx = 5 if tbl.shape[1] >= 6 else -1
        for _, row in tbl.iterrows():
            hs = str(row.iloc[1] if tbl.shape[1] >= 6 else row.iloc[0] or "").strip().zfill(2)
            if hs == "15":
                hs15_val = _parse_float(row.iloc[val_col_idx])
                if hs15_val is not None:
                    records.append(
                        {"series_id": "MOCI_EDIBLE_OIL_IMPORTS_USD_MN", "obs_date": obs_date, "value": hs15_val, "base_year": "NA"}
                    )
            elif hs == "84":
                hs84_val = _parse_float(row.iloc[val_col_idx])
                if hs84_val is not None:
                    records.append(
                        {"series_id": "MOCI_IMPORTS_HS84_USD_MN", "obs_date": obs_date, "value": hs84_val, "base_year": "NA"}
                    )
            elif hs == "85":
                hs85_val = _parse_float(row.iloc[val_col_idx])
                if hs85_val is not None:
                    records.append(
                        {"series_id": "MOCI_IMPORTS_HS85_USD_MN", "obs_date": obs_date, "value": hs85_val, "base_year": "NA"}
                    )
        if records:
            break

    if hs84_val is not None and hs85_val is not None:
        records.append(
            {
                "series_id": "MOCI_CAP_GOODS_IMPORTS_USD_MN",
                "obs_date": obs_date,
                "value": round(hs84_val + hs85_val, 2),
                "base_year": "NA",
            }
        )

    if not records:
        raise ValueError("MoCI TradeStat HTML contained zero HS 84/85 import rows")
    return records


def _extract_tradestat(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    get_resp = fetch_with_retry(TRADESTAT_URL, session=session, timeout=25)
    m_tok = re.search(r'name="_token"\s+value="([^"]+)"', get_resp.text)
    if not m_tok:
        raise ValueError("MoCI TradeStat form missing CSRF _token")

    years = list(dict.fromkeys(re.findall(r'<option[^>]*value="(20\d{2})"[^>]*>\s*20\d{2}-20\d{2}', get_resp.text)))
    target_years = years[:5] if mode == "backfill" and years else ([years[0]] if years else [str(dt.date.today().year - 1)])

    bundles: list[ExtractorBundle] = []
    token = m_tok.group(1)
    for yr in target_years:
        form_data = {
            "_token": token,
            "Eidb_YearCwi": yr,
            "commodityType": "all",
            "Eidb_ComLevelCwi": "2",
            "Eidb_hscodeCwi": "",
            "Eidb_ReportCwi": "2",  # US $ Million
        }
        try:
            post_resp = session.post(TRADESTAT_URL, data=form_data, timeout=40)
            post_resp.raise_for_status()
            m_next = re.search(r'name="_token"\s+value="([^"]+)"', post_resp.text)
            if m_next:
                token = m_next.group(1)
            obs_date = (
                dt.date(int(yr) + 1, 3, 31)
                if dt.date.today() >= dt.date(int(yr) + 1, 3, 31)
                else dt.date.today().replace(day=1) - dt.timedelta(days=1)
            )
            records = parse_tradestat_hs_html(post_resp.text, obs_date=obs_date)
            logger.info("MoCI TradeStat HS 84/85 (FY %s) -> %d rows", yr, len(records))
            bundles.append(
                {
                    "filename": f"moci_tradestat_hs84_85_{yr}.html",
                    "raw_bytes": post_resp.content,
                    "native_freq": "M",
                    "records": records,
                    "source_url": TRADESTAT_URL,
                }
            )
        except Exception as exc:
            logger.warning("Skipping TradeStat FY %s: %s", yr, exc)
    if not bundles:
        raise ValueError("MoCI TradeStat returned zero parseable FY tables")
    return bundles


def _extract_tradestat_china_imports(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """Fetch official MoCI TradeStat Country-wise Imports from China P RP (US$ Mn & % Share of Total Imports)."""
    get_resp = fetch_with_retry(TRADESTAT_CHINA_URL, session=session, timeout=25)
    m_tok = re.search(r'name="_token"\s+value="([^"]+)"', get_resp.text)
    if not m_tok:
        raise ValueError("MoCI TradeStat Country-wise Import form missing CSRF _token")

    years = list(dict.fromkeys(re.findall(r'<option[^>]*value="(20\d{2})"[^>]*>\s*20\d{2}-20\d{2}', get_resp.text)))
    target_years = years[:6] if mode == "backfill" and years else ([years[0]] if years else [str(dt.date.today().year - 1)])

    bundles: list[ExtractorBundle] = []
    token = m_tok.group(1)
    for yr in target_years:
        form_data = {
            "_token": token,
            "ddYearddCountryimp": yr,
            "ddCountryimp": "77",  # CHINA P RP
            "ddReportValCountryimp": "2",  # US $ Million
        }
        try:
            post_resp = session.post(TRADESTAT_CHINA_URL, data=form_data, timeout=35)
            post_resp.raise_for_status()
            m_next = re.search(r'name="_token"\s+value="([^"]+)"', post_resp.text)
            if m_next:
                token = m_next.group(1)
            tables = pd.read_html(io.StringIO(post_resp.text), flavor="lxml")
            if not tables:
                continue
            df = tables[0]
            china_row = df[df.astype(str).apply(lambda r: r.str.contains("CHINA", case=False, na=False)).any(axis=1)]
            if china_row.empty:
                continue
            r0 = china_row.iloc[0]
            fy_end = dt.date(int(yr) + 1, 3, 31)
            obs_date = fy_end if dt.date.today() >= fy_end else (dt.date.today().replace(day=1) - dt.timedelta(days=1))
            # Columns: [S.No., Country, PrevFY_Val, PrevFY_%Share, CurrFY_Val, CurrFY_%Share, %Growth]
            curr_val = _parse_float(r0.iloc[4]) if len(r0) > 4 else None
            curr_share = _parse_float(r0.iloc[5]) if len(r0) > 5 else None
            records: list[ObservationRecord] = []
            if curr_val is not None:
                records.append({"series_id": "MOCI_CHINA_IMPORTS_USD_MN", "obs_date": obs_date, "value": round(curr_val, 2), "base_year": "NA"})
            if curr_share is not None:
                records.append({"series_id": "MOCI_CHINA_IMPORT_SHARE_PCT", "obs_date": obs_date, "value": round(curr_share, 2), "base_year": "NA"})
            if records:
                logger.info("MoCI TradeStat China Imports (FY %s) -> %d rows", yr, len(records))
                bundles.append(
                    {
                        "filename": f"moci_tradestat_china_{yr}.html",
                        "raw_bytes": post_resp.content,
                        "native_freq": "A",
                        "records": records,
                        "source_url": TRADESTAT_CHINA_URL,
                    }
                )
        except Exception as exc:
            logger.warning("Skipping TradeStat China FY %s: %s", yr, exc)

    if not bundles:
        raise ValueError("MoCI TradeStat China Imports returned zero parseable FY tables")
    return bundles


def _prev_month_end(d: dt.date, months_back: int = 1) -> dt.date:
    yr, mo = d.year, d.month
    for _ in range(months_back):
        mo -= 1
        if mo == 0:
            mo = 12
            yr -= 1
    return _month_end(yr, mo)


def _normalize_row_label(raw: Any) -> str:
    s = re.sub(r"\s+", " ", str(raw)).strip().lower()
    return re.sub(r"^(\d+)\s+", r"\1. ", s)


def _detect_bulletin_obs_date(rows: list[tuple[Any, ...]]) -> dt.date:
    header_parts: list[str] = []
    for r in rows[:6]:
        for c in r:
            if c is None:
                continue
            if isinstance(c, (dt.datetime, dt.date)):
                header_parts.append(c.strftime("%b"))
            else:
                header_parts.append(str(c))
    header_text = " ".join(header_parts)
    max_yr = dt.date.today().year
    yrs = [int(y) for y in re.findall(r"\b(20\d{2})\b", header_text) if 1990 <= int(y) <= max_yr]
    mons = re.findall(
        r"\b(January|February|March|April|May|June|July|August|September|October|November|December"
        r"|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\.?\b",
        header_text,
        re.I,
    )
    if yrs and mons:
        mon_abbr = mons[-1][:3].title()
        try:
            d = dt.datetime.strptime(f"{mon_abbr} {max(yrs)}", "%b %Y").date()
            cand = _month_end(d.year, d.month)
            if cand <= dt.date.today():
                return cand
        except ValueError:
            pass
    return dt.date.today().replace(day=1) - dt.timedelta(days=1)


def _find_rbi_bulletin_xlsx(
    bulletin_html: str,
    table_prefix: str,
    *,
    title_keywords: tuple[str, ...] = (),
    fallback_prefixes: tuple[str, ...] = (),
) -> str:
    """Locate an RBI Bulletin XLSX link by row title first (handles 2022-2025 vs 2026 renumbering), then by prefix."""
    if title_keywords:
        try:
            doc = lhtml.fromstring(bulletin_html)
            for tr in doc.xpath("//tr"):
                hrefs = tr.xpath(
                    ".//a[contains(@href, 'rbidocs.rbi.org.in/rdocs/Bulletin/DOCs/') "
                    "and (contains(@href, '.XLSX') or contains(@href, '.xlsx'))]/@href"
                )
                if not hrefs:
                    continue
                row_txt = re.sub(r"\s+", " ", " ".join(tr.xpath(".//text()"))).strip().lower()
                if all(k in row_txt for k in title_keywords):
                    return hrefs[0]
        except Exception:
            pass

    for pref in (table_prefix, *fallback_prefixes):
        pattern = rf"https?://rbidocs\.rbi\.org\.in/rdocs/Bulletin/DOCs/{re.escape(pref)}T_[^\s\"'<>]+\.xlsx"
        matches = re.findall(pattern, bulletin_html, re.I)
        if matches:
            return matches[0]
    raise ValueError(f"RBI Bulletin Table {table_prefix} XLSX link not found")


def _has_rbi_bulletin_xlsx(bulletin_html: str) -> bool:
    return bool(
        re.search(
            r"https?://rbidocs\.rbi\.org\.in/rdocs/Bulletin/DOCs/\d+[A-Z]?T_[^\s\"'<>]+\.xlsx",
            bulletin_html,
            re.I,
        )
    )


def _resolve_latest_bulletin_html(session: Any, base_html: str) -> tuple[str, int, int]:
    """Return (html, year, month) for the latest RBI Bulletin issue that has Current Statistics XLSX tables."""
    today = dt.date.today()
    yr, mo = today.year, today.month
    if _has_rbi_bulletin_xlsx(base_html):
        return base_html, yr, mo

    for _ in range(3):
        mo -= 1
        if mo == 0:
            mo = 12
            yr -= 1
        try:
            cand_html = _fetch_rbi_bulletin_month_html(session, base_html, yr, mo)
            if _has_rbi_bulletin_xlsx(cand_html):
                logger.info(
                    "RBI Bulletin latest page has no Current Statistics XLSX tables yet; using %04d-%02d issue",
                    yr,
                    mo,
                )
                return cand_html, yr, mo
        except Exception as exc:
            logger.warning("RBI Bulletin fallback %04d-%02d failed: %s", yr, mo, exc)
    return base_html, today.year, today.month


def _extract_rbi_fdi_t35(session: Any, bulletin_html: str, *, table_url: str | None = None) -> ExtractorBundle:
    """Parse RBI Monthly Bulletin Table 35 (or 34 in 2022-2025): Foreign Investment Inflows (Gross/Net/Outward FDI, US$ Mn)."""
    xlsx_url = table_url or _find_rbi_bulletin_xlsx(
        bulletin_html, "35", title_keywords=("foreign investment inflows",), fallback_prefixes=("34",)
    )
    resp = fetch_with_retry(xlsx_url, session=session, timeout=30)
    wb = openpyxl.load_workbook(io.BytesIO(resp.content), read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    obs_date = _detect_bulletin_obs_date(rows)
    prev_m = _prev_month_end(obs_date, 1)
    prev_yr = _month_end(obs_date.year - 1, obs_date.month)

    targets = [
        ("1.1.1.1 gross inflows", "DPIIT_FDI_GROSS_INFLOWS_USD_MN"),
        ("1.1 net foreign direct investment", "RBI_FDI_NET_USD_MN"),
        ("1.1.1.2 repatriation", "RBI_FDI_REPATRIATION_USD_MN"),
        ("1.1.2 foreign direct investment by india", "RBI_FDI_OUTWARD_USD_MN"),
    ]
    records: list[ObservationRecord] = []
    seen: set[str] = set()
    for row in rows:
        label_idx = next((i for i, c in enumerate(row[:3]) if c is not None and str(c).strip()), None)
        if label_idx is None:
            continue
        label = _normalize_row_label(row[label_idx])
        for prefix, s_id in targets:
            if label.startswith(prefix) and s_id not in seen:
                nums = [_parse_float(c) for c in row[label_idx + 1 :] if _parse_float(c) is not None]
                if len(nums) >= 6:
                    # Cols: [PrevFY, PrevFY_YTD, CurrFY_YTD, PrevYrMon, PrevMon, CurrMon]
                    for d_pt, val in zip((prev_yr, prev_m, obs_date), nums[-3:]):
                        records.append({"series_id": s_id, "obs_date": d_pt, "value": val, "base_year": "NA"})
                    seen.add(s_id)
                elif nums:
                    records.append({"series_id": s_id, "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                    seen.add(s_id)
                break

    if not records:
        raise ValueError("RBI Bulletin Table 35 (FDI) parsed zero observations")
    logger.info("RBI Bulletin T35 FDI (%s) -> %d rows", obs_date.isoformat(), len(records))
    return {
        "filename": f"rbi_bulletin_t35_fdi_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": xlsx_url,
    }


def _extract_rbi_trade_t32(session: Any, bulletin_html: str, *, table_url: str | None = None) -> ExtractorBundle:
    """Parse RBI Monthly Bulletin Table 32 (or 31 in 2022-2025): Foreign Trade (Exports, Imports, Trade Balance, US$ Mn)."""
    xlsx_url = table_url or _find_rbi_bulletin_xlsx(
        bulletin_html, "32", title_keywords=("foreign trade",), fallback_prefixes=("31",)
    )
    resp = fetch_with_retry(xlsx_url, session=session, timeout=30)
    wb = openpyxl.load_workbook(io.BytesIO(resp.content), read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    obs_date = _detect_bulletin_obs_date(rows)
    # T32/T31 carries 5 consecutive trailing monthly columns: [m-4, m-3, m-2, m-1, obs_date]
    trailing_5 = [_prev_month_end(obs_date, k) for k in (4, 3, 2, 1, 0)]

    # In Table 32/31, each metric has a "₹ Crore" row followed by a "US $ Million" row
    section_map = {
        "1. exports": "MOCI_TOTAL_EXPORTS_USD_MN",
        "1.2 non-oil": "MOCI_NONG_EXPORTS_USD_MN",
        "2. imports": "MOCI_TOTAL_IMPORTS_USD_MN",
        "2.2 non-oil": "MOCI_NONG_IMPORTS_USD_MN",
        "3. trade balance": "MOCI_TRADE_BALANCE_USD_MN",
    }
    records: list[ObservationRecord] = []
    current_series: str | None = None
    seen: set[str] = set()

    for row in rows:
        non_empty = [str(c).strip() for c in row[:4] if c is not None and str(c).strip()]
        if not non_empty:
            continue
        first_l = _normalize_row_label(non_empty[0])
        for prefix, s_id in section_map.items():
            if first_l.startswith(prefix):
                current_series = s_id
                break
        if current_series and current_series not in seen and any("us $ million" in x.lower() for x in non_empty):
            nums = [_parse_float(c) for c in row if _parse_float(c) is not None]
            if len(nums) >= 7:
                for d_pt, val in zip(trailing_5, nums[-5:]):
                    records.append({"series_id": current_series, "obs_date": d_pt, "value": val, "base_year": "NA"})
                seen.add(current_series)
                current_series = None
            elif nums:
                records.append({"series_id": current_series, "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                seen.add(current_series)
                current_series = None

    if not records:
        raise ValueError("RBI Bulletin Table 32 (Foreign Trade) parsed zero observations")
    logger.info("RBI Bulletin T32 Foreign Trade (%s) -> %d rows", obs_date.isoformat(), len(records))
    return {
        "filename": f"rbi_bulletin_t32_trade_{obs_date.isoformat()}.xlsx",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": xlsx_url,
    }


def _extract_dgtr_pipeline(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(DGTR_NOTIF_URL, session=session, timeout=25)
    tables = pd.read_html(io.StringIO(resp.text), flavor="lxml")
    if not tables:
        raise ValueError("DGTR anti-dumping cases portal returned zero HTML tables")
    total_cases = sum(len(t) for t in tables)
    china_cases = sum(
        int(t.astype(str).apply(lambda col: col.str.contains("China", case=False, na=False)).any(axis=1).sum())
        for t in tables
    )
    obs_date = dt.date.today()
    return {
        "filename": f"dgtr_cases_{obs_date.isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": [
            {"series_id": "DGTR_ACTIVE_CASES_TOTAL", "obs_date": obs_date, "value": float(total_cases), "base_year": "NA"},
            {"series_id": "DGTR_ACTIVE_CASES_CHINA", "obs_date": obs_date, "value": float(china_cases), "base_year": "NA"},
        ],
        "source_url": DGTR_NOTIF_URL,
    }


def _fetch_rbi_bulletin_month_html(session: Any, base_html: str, year: int, month: int) -> str:
    doc = lhtml.fromstring(base_html)
    form_data: dict[str, str] = {}
    for inp in doc.xpath("//input[@name]"):
        form_data[inp.get("name")] = inp.get("value", "")
    for sel in doc.xpath("//select[@name]"):
        form_data[sel.get("name")] = "0"
    form_data["hdnYear"] = str(year)
    form_data["hdnMonth"] = str(month)
    form_data["__EVENTTARGET"] = ""
    form_data["__EVENTARGUMENT"] = ""
    resp = session.post(RBI_BULLETIN_URL, data=form_data, timeout=30)
    resp.raise_for_status()
    return resp.text


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Run MoCI TradeStat (5-FY backfill), RBI Bulletin T32 (Trade) & T35 (FDI, 5Y archive), and DGTR extractors."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        base_bulletin_html = ""
        bulletin_html = ""
        start_yr, start_mo = dt.date.today().year, dt.date.today().month
        try:
            base_bulletin_html = fetch_with_retry(RBI_BULLETIN_URL, session=session, timeout=25).text
            bulletin_html, start_yr, start_mo = _resolve_latest_bulletin_html(session, base_bulletin_html)
        except Exception as exc:
            errors.append(f"RBI Bulletin Index: {exc}")

        tasks = [
            ("MoCI TradeStat", lambda: _extract_tradestat(session, mode=mode)),
            ("MoCI TradeStat China Imports", lambda: _extract_tradestat_china_imports(session, mode=mode)),
            ("RBI Bulletin T32 Foreign Trade", lambda: [_extract_rbi_trade_t32(session, bulletin_html)]),
            ("RBI Bulletin T35 FDI", lambda: [_extract_rbi_fdi_t35(session, bulletin_html)]),
            ("DGTR Duty Pipeline", lambda: [_extract_dgtr_pipeline(session)]),
        ]
        for name, fn in tasks:
            try:
                bundles.extend(fn())
            except Exception as exc:
                logger.error("trade_moci_dgtr sub-feed FAILED [%s]: %s", name, exc)
                errors.append(f"{name}: {exc}")

        if mode == "backfill" and base_bulletin_html:
            # Backfill 5 years (60 months) of RBI Bulletin T32/T31 Foreign Trade (5 trailing months/sheet)
            # & T35/T34 FDI (2 trailing months + prev_yr/sheet) using stride=2 (30 archive POSTs -> all 60 months).
            seen_urls: set[str] = set()
            for months_back in range(2, 62, 2):
                total_mo = (start_yr * 12 + (start_mo - 1)) - months_back
                yr, mo = divmod(total_mo, 12)
                mo += 1
                try:
                    time.sleep(0.15)
                    hist_html = _fetch_rbi_bulletin_month_html(session, base_bulletin_html, yr, mo)
                    for tbl, title_kw, fb_codes, fn in (
                        ("32", ("foreign trade",), ("31",), _extract_rbi_trade_t32),
                        ("35", ("foreign investment inflows",), ("34",), _extract_rbi_fdi_t35),
                    ):
                        try:
                            u = _find_rbi_bulletin_xlsx(
                                hist_html, tbl, title_keywords=title_kw, fallback_prefixes=fb_codes
                            )
                            if u in seen_urls:
                                continue
                            seen_urls.add(u)
                            bundles.append(fn(session, hist_html, table_url=u))
                        except Exception:
                            pass
                except Exception as exc:
                    logger.debug("RBI Bulletin trade/FDI archive %04d-%02d skipped: %s", yr, mo, exc)
    finally:
        session.close()

    if errors:
        raise PartialExtractionError(
            f"trade_moci_dgtr failed on {len(errors)} primary feed(s): " + " | ".join(errors),
            bundles=bundles,
        )
    return bundles
