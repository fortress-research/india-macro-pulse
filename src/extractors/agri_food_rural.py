"""
India Macro Pulse — Wave 3 Extractor: Agriculture, Food Prices & Rural (Hard-Source PDF + Web)
Primary Sources:
  1. CWC Weekly Reservoir Storage Bulletin PDF (https://cwc.gov.in/en/reservoir-level-storage-bulletin)
     - Selects newest dated `bulletin-*.pdf` / `fb-*.pdf` (ignoring administrative PDFs),
       parses Page 3 Brief Note for All-India live storage (BCM), % of total live capacity (FRL),
       % of Normal (10Y avg), and % of Last Year via `pdfplumber`.
  2. Dept. of Consumer Affairs (DCA Price Monitoring Cell, https://fcainfoweb.nic.in/)
     - Daily retail food prices (Tomato, Onion, Potato, Tur Dal, Mustard Oil).
  3. FCI Central Pool Stocks (https://fci.gov.in/stocks.php?view=46) — fails loudly if FCI SPA
     does not expose public HTML stock tables (never fabricated).
"""

from __future__ import annotations

import datetime as dt
import io
import logging
import re
from typing import Any
from urllib.parse import urljoin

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

CWC_RESERVOIR_URLS = (
    "https://cwc.gov.in/en/reservoir-level-storage-bulletin",
    "https://cwc.gov.in/reservoir-level-storage-bulletin",
)
DCA_FOOD_URL = "https://fcainfoweb.nic.in/reports/report_menu_web.aspx"
FCI_STOCKS_URL = "https://fci.gov.in/statistical-data/stock"
IMD_ISMR_URL = "https://mausam.imd.gov.in/responsive/ismr_departure.php"
AGRIWELFARE_CROP_URL = "https://agriwelfare.gov.in/cwwg/crop-situation"
AGRIWELFARE_BASE_URL = "https://agriwelfare.gov.in"


def _parse_float(val: Any) -> float | None:
    if val is None:
        return None
    s = str(val).replace(",", "").replace("%", "").strip()
    if not s or s.lower() in {"-", "na", "n/a", "nil"}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def parse_cwc_reservoir_pdf(raw_bytes: bytes, *, obs_date: dt.date | None = None) -> list[ObservationRecord]:
    """Parse CWC Weekly Reservoir Storage PDF (Brief Note on pages 1-4) for All-India storage metrics."""
    text_chunks: list[str] = []
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        for page in pdf.pages[:4]:
            text_chunks.append(page.extract_text() or "")
    full_text = re.sub(r"\s+", " ", " ".join(text_chunks))

    if obs_date is None:
        m_dt = re.search(r"dated\s+(\d{1,2}\.\d{1,2}\.\d{4})", full_text, re.I)
        if not m_dt:
            m_dt = re.search(r"AS ON\s+(\d{1,2}\.\d{1,2}\.\d{4})", full_text, re.I)
        if m_dt:
            obs_date = dt.datetime.strptime(m_dt.group(1), "%d.%m.%Y").date()
        else:
            obs_date = dt.date.today()

    records: list[ObservationRecord] = []

    m_bcm = re.search(r"live\s+storage\s+available\s+in\s+these\s+reservoirs\s+is\s+([\d.]+)\s*BCM", full_text, re.I)
    if m_bcm:
        val = _parse_float(m_bcm.group(1))
        if val is not None:
            records.append({"series_id": "CWC_RESERVOIR_LIVE_BCM", "obs_date": obs_date, "value": val, "base_year": "NA"})

    m_frl = re.search(r"which\s+is\s+([\d.]+)\s*%\s+of\s+total\s+live\s+storage\s+capacity", full_text, re.I)
    if not m_frl:
        m_frl = re.search(r"live\s+storage\s+available[^\d]{0,30}([\d.]+)\s*%", full_text, re.I)
    if m_frl:
        val = _parse_float(m_frl.group(1))
        if val is not None:
            records.append(
                {"series_id": "CWC_RESERVOIR_LIVE_PCT_FRL", "obs_date": obs_date, "value": val, "base_year": "NA"}
            )

    m_norm = re.search(r"([\d.]+)\s*%\s+of\s+(?:the\s+)?Normal\s+storage", full_text, re.I)
    if m_norm:
        val = _parse_float(m_norm.group(1))
        if val is not None:
            records.append(
                {"series_id": "CWC_RESERVOIR_PCT_10Y_AVG", "obs_date": obs_date, "value": val, "base_year": "NA"}
            )

    m_ly = re.search(r"([\d.]+)\s*%\s+of\s+the\s+live\s+storage\s+of\s+corresponding\s+period\s+of\s+last\s+year", full_text, re.I)
    if m_ly:
        val = _parse_float(m_ly.group(1))
        if val is not None:
            records.append(
                {"series_id": "CWC_RESERVOIR_PCT_LAST_YR", "obs_date": obs_date, "value": val, "base_year": "NA"}
            )

    if not records:
        raise ValueError("CWC Reservoir Bulletin PDF did not match live storage % fields")
    return records


def _extract_cwc_reservoir(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    last_err: Exception | None = None
    for url in CWC_RESERVOIR_URLS:
        try:
            resp = fetch_with_retry(url, session=session, timeout=25)
            pdfs = re.findall(r'href=["\']([^"\']+\.pdf[^"\']*)["\']', resp.text, re.I)
            dated: list[tuple[str, str]] = []
            seen_u: set[str] = set()
            for p_link in pdfs:
                fname = p_link.split("/")[-1].lower()
                if "bulletin" not in fname and not fname.startswith("fb-"):
                    continue
                m = re.search(r"(\d{2})-?(\d{2})-?(\d{4})", fname)
                if m:
                    full_u = urljoin(url, p_link)
                    if full_u not in seen_u:
                        seen_u.add(full_u)
                        dated.append((f"{m.group(3)}{m.group(2)}{m.group(1)}", full_u))
            dated.sort(reverse=True)
            if not dated:
                raise ValueError(f"No dated CWC reservoir bulletin PDF found on {url}")

            limit = 26 if mode == "backfill" else 1
            bundles: list[ExtractorBundle] = []
            for _, pdf_url in dated[:limit]:
                try:
                    pdf_resp = fetch_with_retry(pdf_url, session=session, timeout=35)
                    records = parse_cwc_reservoir_pdf(pdf_resp.content)
                    obs_tag = records[0]["obs_date"].isoformat() if isinstance(records[0]["obs_date"], dt.date) else dt.date.today().isoformat()
                    bundles.append(
                        {
                            "filename": f"cwc_reservoir_{obs_tag}.pdf",
                            "raw_bytes": pdf_resp.content,
                            "native_freq": "W",
                            "records": records,
                            "source_url": pdf_url,
                        }
                    )
                except Exception as exc:
                    logger.warning("Skipping CWC PDF %s: %s", pdf_url, exc)
            if bundles:
                logger.info("CWC Reservoir Bulletin (%s) -> %d weekly issues", mode, len(bundles))
                return bundles
        except Exception as exc:
            last_err = exc
    raise RuntimeError(f"CWC Reservoir Bulletin failed: {last_err}")


def _extract_fci_stocks(session: Any, *, mode: str = "daily") -> ExtractorBundle:
    """
    Extract official All-India Central Pool Foodgrain Stocks (Rice, Wheat, Total in LMT)
    from FCI's public statistical portal (`https://fci.gov.in/statistical-data/stock`) via Playwright.
    Sums state-wise Central Pool columns (cols 10, 11, 12) across all paginated rows for each date.
    """
    from playwright.sync_api import sync_playwright

    by_date: dict[dt.date, list[float]] = {}
    first_date: dt.date | None = None
    max_pages = 30 if mode == "backfill" else 5

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        try:
            ctx = browser.new_context(ignore_https_errors=True)
            page = ctx.new_page()
            page.goto(FCI_STOCKS_URL, wait_until="networkidle", timeout=40_000)
            page.wait_for_timeout(2500)

            for pg_idx in range(max_pages):
                rows: list[list[str]] = page.eval_on_selector_all(
                    "table tbody tr",
                    "trs => trs.map(tr => Array.from(tr.querySelectorAll('td')).map(td => td.innerText.trim()))",
                )
                if not rows:
                    break
                saw_older_date = False
                for r in rows:
                    if len(r) < 13:
                        continue
                    try:
                        obs_date = dt.datetime.strptime(r[3].strip(), "%d/%m/%Y").date()
                    except ValueError:
                        continue
                    if first_date is None:
                        first_date = obs_date
                    if mode != "backfill" and obs_date != first_date:
                        saw_older_date = True
                        continue
                    rice = _parse_float(r[10]) or 0.0
                    wheat = _parse_float(r[11]) or 0.0
                    total = _parse_float(r[12]) or (rice + wheat)
                    acc = by_date.setdefault(obs_date, [0.0, 0.0, 0.0])
                    acc[0] += rice
                    acc[1] += wheat
                    acc[2] += total

                if mode != "backfill" and saw_older_date:
                    break

                # Advance to next pagination page if available
                next_clicked = page.evaluate(
                    """() => {
                        const btn = document.querySelector('li.pagination-next:not(.disabled) a, a[aria-label*="Next"]');
                        if (btn) { btn.click(); return true; }
                        return false;
                    }"""
                )
                if not next_clicked:
                    break
                page.wait_for_timeout(600)
        finally:
            browser.close()

    records: list[ObservationRecord] = []
    for obs_date, (rice_lmt, wheat_lmt, total_lmt) in sorted(by_date.items()):
        if rice_lmt > 0:
            records.append(
                {"series_id": "FCI_CENTRAL_POOL_RICE_LMT", "obs_date": obs_date, "value": round(rice_lmt, 2), "base_year": "NA"}
            )
        if wheat_lmt > 0:
            records.append(
                {"series_id": "FCI_CENTRAL_POOL_WHEAT_LMT", "obs_date": obs_date, "value": round(wheat_lmt, 2), "base_year": "NA"}
            )
        if total_lmt > 0:
            records.append(
                {"series_id": "FCI_CENTRAL_POOL_TOTAL_LMT", "obs_date": obs_date, "value": round(total_lmt, 2), "base_year": "NA"}
            )

    if not records:
        raise ValueError("FCI Central Pool Stocks SPA parsed zero rice/wheat stock rows")

    latest_dt = max(by_date.keys())
    logger.info(
        "FCI Central Pool Stocks (%d dates, latest=%s) -> Rice=%.2f, Wheat=%.2f, Total=%.2f LMT",
        len(by_date),
        latest_dt.isoformat(),
        by_date[latest_dt][0],
        by_date[latest_dt][1],
        by_date[latest_dt][2],
    )
    summary_payload = {
        d.isoformat(): {"rice_lmt": round(v[0], 2), "wheat_lmt": round(v[1], 2), "total_lmt": round(v[2], 2)}
        for d, v in sorted(by_date.items())
    }
    import json

    return {
        "filename": f"fci_central_pool_stocks_{latest_dt.isoformat()}.json",
        "raw_bytes": json.dumps(summary_payload, indent=2).encode("utf-8"),
        "native_freq": "M",
        "records": records,
        "source_url": FCI_STOCKS_URL,
    }


def _extract_dca_food(session: Any) -> ExtractorBundle:
    """
    Use Playwright to open DCA Price Monitoring Cell (`Report_Menu_web.aspx`),
    select Retail -> Price report, submit, and parse All-India retail TOP/pulses/oil prices.
    """
    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        try:
            page = browser.new_page()
            page.goto(DCA_FOOD_URL, wait_until="networkidle", timeout=45_000)
            # Select Retail and Daily Price Report radio button
            if page.locator("select[name='ctl00$MainContent$Ddl_Rpt_type']").count():
                page.select_option("select[name='ctl00$MainContent$Ddl_Rpt_type']", "Retail")
            if page.locator("input[value='Price report']").count():
                page.locator("input[value='Price report']").click()
                page.wait_for_timeout(1500)
            if page.locator("input[name*='Captcha'], input[id*='Captcha']").count():
                raise RuntimeError(
                    "DCA Price Monitoring portal (fcainfoweb.nic.in) is gated by a CAPTCHA "
                    "on Report_Menu_web.aspx; requires CAPTCHA-free official API or lead-approved manual upload"
                )
            # Select Daily Prices option if dropdown appeared and click Get Data
            if page.locator("select[name='ctl00$MainContent$Ddl_Rpt_Option0']").count():
                page.select_option("select[name='ctl00$MainContent$Ddl_Rpt_Option0']", "Daily Prices")
                page.wait_for_timeout(1000)
            for btn_sel in ("input[type='submit']", "button:has-text('Get Data')", "input[value*='Get Data']"):
                if page.locator(btn_sel).count():
                    page.locator(btn_sel).first.click()
                    page.wait_for_timeout(3000)
                    break
            html = page.content()
        finally:
            browser.close()

    tables = pd.read_html(io.StringIO(html), flavor="lxml")
    targets = {
        "tomato": "DCA_RETAIL_TOMATO_INR_KG",
        "onion": "DCA_RETAIL_ONION_INR_KG",
        "potato": "DCA_RETAIL_POTATO_INR_KG",
        "tur": "DCA_RETAIL_TUR_DAL_INR_KG",
        "arhar": "DCA_RETAIL_TUR_DAL_INR_KG",
        "mustard oil": "DCA_RETAIL_MUSTARD_OIL_INR_KG",
    }
    records: list[ObservationRecord] = []
    seen: set[str] = set()
    obs_date = dt.date.today()

    for tbl in tables:
        # Look for All-India Average row or commodity columns
        cols_lower = [str(c).strip().lower() for c in tbl.columns]
        for _, row in tbl.iterrows():
            first_cell = str(row.iloc[0] or "").strip().lower()
            if "average" in first_cell or "all india" in first_cell:
                for col_idx, col_name in enumerate(cols_lower):
                    for kw, s_id in targets.items():
                        if kw in col_name and s_id not in seen:
                            val = _parse_float(row.iloc[col_idx])
                            if val is not None and val > 0:
                                records.append({"series_id": s_id, "obs_date": obs_date, "value": val, "base_year": "NA"})
                                seen.add(s_id)
            else:
                for kw, s_id in targets.items():
                    if kw in first_cell and s_id not in seen:
                        nums = [_parse_float(c) for c in row.iloc[1:] if _parse_float(c) is not None and _parse_float(c) > 0]
                        if nums:
                            records.append({"series_id": s_id, "obs_date": obs_date, "value": nums[-1], "base_year": "NA"})
                            seen.add(s_id)

    if not records:
        raise ValueError("DCA Price Monitoring portal returned zero retail food price rows after form submit")
    logger.info("DCA Daily Retail Food (%s) -> %d commodities", obs_date.isoformat(), len(records))
    return {
        "filename": f"dca_retail_food_{obs_date.isoformat()}.html",
        "raw_bytes": html.encode("utf-8"),
        "native_freq": "D",
        "records": records,
        "source_url": DCA_FOOD_URL,
    }


def parse_imd_ismr_html(html: str, *, min_year: int = 2015) -> list[ObservationRecord]:
    """
    Parse IMD All-India Monsoon Rainfall % Departure HTML table (`ismr_departure.php`)
    for monthly monsoon departure % (JUN, JUL, AUG, SEP) -> `IMD_RAINFALL_DEP_PCT`.
    """
    tables = pd.read_html(io.StringIO(html), flavor="lxml")
    if not tables:
        raise ValueError("IMD ISMR departure page returned zero HTML tables")

    df = tables[0]
    cols = {str(c).strip().upper(): idx for idx, c in enumerate(df.columns)}
    if "YEAR" not in cols:
        raise ValueError("IMD ISMR departure table missing YEAR column")

    month_cols = [(6, 30, "JUN"), (7, 31, "JUL"), (8, 31, "AUG"), (9, 30, "SEP")]
    records: list[ObservationRecord] = []
    for _, row in df.iterrows():
        yr_raw = str(row.iloc[cols["YEAR"]]).strip()
        if not re.fullmatch(r"(?:19|20)\d{2}", yr_raw):
            continue
        yr = int(yr_raw)
        if yr < min_year:
            continue
        for mon, day, cname in month_cols:
            if cname not in cols:
                continue
            val = _parse_float(row.iloc[cols[cname]])
            if val is not None:
                records.append(
                    {
                        "series_id": "IMD_RAINFALL_DEP_PCT",
                        "obs_date": dt.date(yr, mon, day),
                        "value": round(val, 2),
                        "base_year": "1971-2020",
                    }
                )

    if not records:
        raise ValueError("IMD ISMR departure table parsed zero rainfall departure observations")
    return records


def _extract_imd_rainfall(session: Any, *, mode: str = "daily") -> ExtractorBundle:
    """Fetch IMD All-India Monsoon Rainfall % Departure HTML table (`mausam.imd.gov.in`)."""
    resp = fetch_with_retry(IMD_ISMR_URL, session=session, timeout=25)
    min_year = 1901 if mode == "backfill" else 2015
    records = parse_imd_ismr_html(resp.text, min_year=min_year)
    latest_dt = max(r["obs_date"] for r in records if isinstance(r["obs_date"], dt.date))
    logger.info("IMD ISMR Rainfall Departure (%s, latest=%s) -> %d rows", mode, latest_dt.isoformat(), len(records))
    return {
        "filename": f"imd_ismr_departure_{latest_dt.isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": IMD_ISMR_URL,
    }


def parse_moa_sowing_pdf(raw_bytes: bytes) -> list[ObservationRecord]:
    """
    Parse DA&FW CWWG Weekly Crop Area Sown PDF (`agriwelfare.gov.in`)
    for All-India Total Progressive Crop Area Sown (in Lakh Hectares) -> `MOA_SOWING_AREA_LH`.
    """
    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
        text = "\n".join((pg.extract_text() or "") for pg in pdf.pages[:2])

    obs_date: dt.date | None = None
    m_iso = re.search(r"as\s+on\s+(\d{4})-(\d{1,2})-(\d{1,2})", text, re.I)
    m_dmy = re.search(r"as\s+on\s+(\d{1,2})[./-](\d{1,2})[./-](\d{4})", text, re.I)
    if m_iso:
        obs_date = dt.date(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3)))
    elif m_dmy:
        obs_date = dt.date(int(m_dmy.group(3)), int(m_dmy.group(2)), int(m_dmy.group(1)))
    if obs_date is None:
        raise ValueError("MoA Crop Sowing PDF missing 'as on' report date")

    # Match "Grand Total 659.72 689.42 582.53 630.70 -48.18" or "Total Crops 647.61 690.68 18.02 28.26 -10.25"
    # Columns: [Normal Area, Final Est PrevYr, Area Sown CurrYr, Area Sown PrevYr Corresp, Diff]
    m_tot = re.search(r"(?:Grand\s+Total|Total\s+Crops)\s+([^\n]+)", text, re.I)
    if not m_tot:
        raise ValueError("MoA Crop Sowing PDF missing Grand Total / Total Crops row")

    nums = [_parse_float(x) for x in re.findall(r"-?[\d,]+(?:\.\d+)?", m_tot.group(1))]
    nums = [n for n in nums if n is not None]
    if len(nums) < 4:
        raise ValueError(f"MoA Crop Sowing total row had {len(nums)} numeric columns (expected >= 4)")

    curr_lh = round(nums[2], 2)
    prev_lh = round(nums[3], 2)
    try:
        prev_date = obs_date.replace(year=obs_date.year - 1)
    except ValueError:
        prev_date = obs_date.replace(year=obs_date.year - 1, day=28)

    records: list[ObservationRecord] = []
    if curr_lh > 0:
        records.append({"series_id": "MOA_SOWING_AREA_LH", "obs_date": obs_date, "value": curr_lh, "base_year": "NA"})
    if prev_lh > 0:
        records.append({"series_id": "MOA_SOWING_AREA_LH", "obs_date": prev_date, "value": prev_lh, "base_year": "NA"})
    if not records:
        raise ValueError("MoA Crop Sowing PDF parsed zero positive sowing area values")
    return records


def _extract_moa_sowing(session: Any, *, mode: str = "daily") -> list[ExtractorBundle]:
    """
    Discover latest DA&FW CWWG Weekly Crop Situation PDFs via Playwright on
    `https://agriwelfare.gov.in/cwwg/crop-situation` and extract Total Sown Area (Lakh Ha).
    """
    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        try:
            ctx = browser.new_context(ignore_https_errors=True)
            page = ctx.new_page()
            page.goto(AGRIWELFARE_CROP_URL, wait_until="networkidle", timeout=35_000)
            page.wait_for_timeout(2000)
            raw_hrefs: list[str] = page.eval_on_selector_all(
                "a[href$='.pdf']",
                "els => els.map(e => e.getAttribute('href')).filter(Boolean)",
            )
        finally:
            browser.close()

    pdf_urls = list(
        dict.fromkeys(
            urljoin(AGRIWELFARE_BASE_URL, h)
            for h in raw_hrefs
            if "crop" in h.lower() or "/agriwelfare/" in h.lower()
        )
    )
    if not pdf_urls:
        raise ValueError("AgriWelfare Crop Situation page returned zero weekly Crop PDF links")

    limit = 10 if mode == "backfill" else 2
    bundles: list[ExtractorBundle] = []
    seen_dates: set[dt.date] = set()

    for pdf_url in pdf_urls[:limit]:
        try:
            r_pdf = fetch_with_retry(pdf_url, session=session, timeout=30)
            if r_pdf.content[:4] != b"%PDF":
                continue
            records = parse_moa_sowing_pdf(r_pdf.content)
            obs_date = max(r["obs_date"] for r in records if isinstance(r["obs_date"], dt.date))
            if obs_date in seen_dates:
                continue
            seen_dates.add(obs_date)
            bundles.append(
                {
                    "filename": f"moa_crop_sowing_{obs_date.isoformat()}.pdf",
                    "raw_bytes": r_pdf.content,
                    "native_freq": "W",
                    "records": records,
                    "source_url": pdf_url,
                }
            )
        except Exception as exc:
            logger.warning("Skipping MoA Crop Sowing PDF %s: %s", pdf_url, exc)

    if not bundles:
        raise ValueError("MoA Crop Situation PDFs yielded zero valid sowing area observations")
    logger.info("MoA Crop Sowing (%s) -> %d weekly report(s)", mode, len(bundles))
    return bundles


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Run CWC Reservoir PDF, IMD Rainfall Departure, MoA Crop Sowing, DCA Retail Food, and FCI Stocks extractors."""
    session = build_session()
    session.verify = False
    bundles: list[ExtractorBundle] = []
    errors: list[str] = []

    try:
        for name, fn in (
            ("CWC Reservoir PDF", lambda: _extract_cwc_reservoir(session, mode=mode)),
            ("IMD ISMR Rainfall Departure", lambda: [_extract_imd_rainfall(session, mode=mode)]),
            ("MoA Weekly Crop Sowing PDF", lambda: _extract_moa_sowing(session, mode=mode)),
            ("DCA Daily Retail Food", lambda: [_extract_dca_food(session)]),
            ("FCI Foodgrain Stocks", lambda: [_extract_fci_stocks(session, mode=mode)]),
        ):
            try:
                bundles.extend(fn())
            except Exception as exc:
                logger.error("agri_food_rural sub-feed FAILED [%s]: %s", name, exc)
                errors.append(f"{name}: {exc}")
    finally:
        session.close()

    if errors:
        raise PartialExtractionError(
            f"agri_food_rural failed on {len(errors)} primary feed(s): " + " | ".join(errors),
            bundles=bundles,
        )
    return bundles
