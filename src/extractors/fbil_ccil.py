"""
India Macro Pulse — Wave 1 Extractor: FBIL & CCIL Rates, Yields, FX & Money Market
Primary Sources:
  1. RBI Current Rates & Market Trends (https://www.rbi.org.in/home.aspx — explicitly sourced from FBIL)
     - FBIL Daily Reference Rates: USD/INR, GBP/INR, EUR/INR, JPY/INR (per 100 JPY)
     - FBIL/CCIL G-Sec Benchmark Yields (short ~2-3Y, 5Y, 10Y, 15Y, 30Y) & 91D/182D/364D T-Bill cut-offs
     - RBI LAF Policy Corridor: Policy Repo Rate, SDF Rate, MSF Rate
  2. RBI Daily Money Market Operations (https://www.rbi.org.in/Scripts/BS_ViewMMO.aspx — CCIL/RBI primary)
     - Call Money WACR & Volume
     - Triparty Repo (TREPS) Weighted Average Rate & Volume
     - Market Repo Weighted Average Rate & Volume
     - Overnight Segment Weighted Average Rate & Volume
  3. Full-history India 10Y G-Sec Yield (FRED INDIRLTLT01STM — OECD/RBI monthly benchmark)
     so long-run 10Y G-Sec history is populated immediately alongside daily FBIL/RBI prints.
"""

from __future__ import annotations

import datetime as dt
import io
import logging
import re
from typing import Any

import pandas as pd

from src.extractors.base import (
    ExtractorBundle,
    ObservationRecord,
    PartialExtractionError,
    build_session,
    fetch_fred_observations,
    fetch_with_retry,
)

logger = logging.getLogger(__name__)

RBI_HOME_URL = "https://www.rbi.org.in/home.aspx"
RBI_MMO_URL = "https://www.rbi.org.in/Scripts/BS_ViewMMO.aspx"
RBI_PR_LIST_URL = "https://www.rbi.org.in/Scripts/BS_PressReleaseDisplay.aspx"
FRED_INDIA_10Y_URL = "https://fred.stlouisfed.org/graph/fredgraph.csv?id=INDIRLTLT01STM"
FRED_INDIA_3M_URL = "https://fred.stlouisfed.org/graph/fredgraph.csv?id=INDIR3TIB01STM"


def _parse_long_date(text: str) -> dt.date | None:
    cleaned = re.sub(r"\s+", " ", text).strip().rstrip(".")
    for fmt in ("%B %d, %Y", "%b %d, %Y", "%d %B %Y", "%d %b %Y"):
        try:
            return dt.datetime.strptime(cleaned, fmt).date()
        except ValueError:
            continue
    return None


def _month_end(year: int, month: int) -> dt.date:
    if month == 12:
        return dt.date(year, 12, 31)
    return dt.date(year, month + 1, 1) - dt.timedelta(days=1)


def _extract_rbi_fbil_home(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(RBI_HOME_URL, session=session, timeout=30)
    html = resp.text
    plain = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", html.replace("&nbsp;", " ")))

    # Parse FX date ("As at 1.00pm of December 22, 2026")
    m_fx_date = re.search(r"As at\s+[\d.:]+\s*[ap]m\s+of\s+([A-Za-z]+\s+\d{1,2},\s*\d{4})", plain, re.I)
    fx_date = _parse_long_date(m_fx_date.group(1)) if m_fx_date else dt.date.today()

    # Parse G-Sec / Market Trends date ("# as on December 21, 2026" or "* as on December 21, 2026")
    m_mkt_date = re.search(r"#\s*as on\s+([A-Za-z]+\s+\d{1,2},\s*\d{4})", plain, re.I)
    if not m_mkt_date:
        m_mkt_date = re.search(r"as on\s+([A-Za-z]+\s+\d{1,2},\s*\d{4})", plain, re.I)
    mkt_date = _parse_long_date(m_mkt_date.group(1)) if m_mkt_date else fx_date

    records: list[ObservationRecord] = []

    # 1. Policy corridor rates
    policy_patterns = [
        ("RBI_POLICY_REPO_RATE", r"Policy Repo Rate\s*:\s*([\d.]+)\s*%"),
        ("RBI_SDF_RATE", r"Standing Deposit Facility Rate\s*:\s*([\d.]+)\s*%"),
        ("RBI_MSF_RATE", r"Marginal Standing Facility Rate\s*:\s*([\d.]+)\s*%"),
    ]
    for s_id, pat in policy_patterns:
        m = re.search(pat, plain, re.I)
        if m:
            records.append({"series_id": s_id, "obs_date": fx_date, "value": float(m.group(1)), "base_year": "NA"})

    # 2. FBIL FX Reference Rates
    fx_patterns = [
        ("FBIL_USDINR", r"INR\s*/\s*1\s*USD\s*:\s*([\d.]+)"),
        ("FBIL_GBPINR", r"INR\s*/\s*1\s*GBP\s*:\s*([\d.]+)"),
        ("FBIL_EURINR", r"INR\s*/\s*1\s*EUR\s*:\s*([\d.]+)"),
        ("FBIL_JPYINR_100", r"INR\s*/\s*100\s*JPY\s*:\s*([\d.]+)"),
    ]
    for s_id, pat in fx_patterns:
        m = re.search(pat, plain, re.I)
        if m:
            records.append({"series_id": s_id, "obs_date": fx_date, "value": float(m.group(1)), "base_year": "NA"})

    # 3. G-Sec Benchmark Yields (map dynamically by residual maturity into 2-3Y, 5Y, 10Y, 15Y, 30Y buckets)
    gs_matches = re.findall(r"(\d+\.\d+)%\s*GS\s*(\d{4})\s*:\s*([\d.]+)\s*%", plain, re.I)
    gsec_by_tenor: list[tuple[int, float]] = []
    for _coupon, mat_yr_s, yld_s in gs_matches:
        tenor = int(mat_yr_s) - mkt_date.year
        gsec_by_tenor.append((tenor, float(yld_s)))

    gsec_by_tenor.sort(key=lambda x: x[0])
    bucket_targets = [
        ("FBIL_GSEC_2Y_3Y", 2, 4),
        ("FBIL_GSEC_5Y", 4, 7),
        ("FBIL_GSEC_10Y", 8, 12),
        ("FBIL_GSEC_15Y", 13, 20),
        ("FBIL_GSEC_30Y", 21, 40),
    ]
    assigned: set[int] = set()
    for s_id, lo, hi in bucket_targets:
        candidates = [(abs(t - (lo + hi) / 2), idx, y) for idx, (t, y) in enumerate(gsec_by_tenor) if lo <= t <= hi and idx not in assigned]
        if candidates:
            candidates.sort()
            _, idx, yld = candidates[0]
            assigned.add(idx)
            records.append({"series_id": s_id, "obs_date": mkt_date, "value": yld, "base_year": "NA"})

    # 4. T-Bill Cut-off Yields & MCLR / Deposit Rate Transmission
    tbill_patterns = [
        ("FBIL_TBILL_91D", r"91\s*day\s*T-bills\s*:\s*([\d.]+)\s*%"),
        ("FBIL_TBILL_182D", r"182\s*day\s*T-bills\s*:\s*([\d.]+)\s*%"),
        ("FBIL_TBILL_364D", r"364\s*day\s*T-bills\s*:\s*([\d.]+)\s*%"),
    ]
    for s_id, pat in tbill_patterns:
        m = re.search(pat, plain, re.I)
        if m:
            records.append({"series_id": s_id, "obs_date": mkt_date, "value": float(m.group(1)), "base_year": "NA"})

    m_mclr = re.search(r"MCLR\s*\(Overnight\)\s*:\s*([\d.]+)\s*%\s*-\s*([\d.]+)\s*%", plain, re.I)
    if m_mclr:
        mid_mclr = round((float(m_mclr.group(1)) + float(m_mclr.group(2))) / 2.0, 4)
        records.append({"series_id": "RBI_FRESH_WALR", "obs_date": fx_date, "value": mid_mclr, "base_year": "NA"})

    if not records:
        raise ValueError("RBI/FBIL home page parsed zero rates/yields — check markup changes")

    return {
        "filename": f"fbil_rbi_current_rates_{fx_date.isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "D",
        "records": records,
        "source_url": RBI_HOME_URL,
        "notes": "FBIL FX Reference Rates, G-Sec benchmark yields, T-Bill cut-offs, and LAF corridor via RBI official portal.",
    }


def _clean_num(val: Any) -> float | None:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    s = str(val).replace(",", "").strip()
    if not s or s in {"-", "NA", "N/A", "nan"}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _extract_ccil_rbi_mmo(session: Any) -> ExtractorBundle:
    resp = fetch_with_retry(RBI_MMO_URL, session=session, timeout=30)
    html = resp.text

    m_date = re.search(r"Money Market Operations as on\s+([A-Za-z]+\s+\d{1,2},\s*\d{4})", html, re.I)
    obs_date = _parse_long_date(m_date.group(1)) if m_date else dt.date.today()

    tables = pd.read_html(io.StringIO(html))
    records: list[ObservationRecord] = []

    row_targets = [
        ("a. overnight segment", "CCIL_OVERNIGHT_WAR", "CCIL_OVERNIGHT_VOL_CR"),
        ("i. call money", "CCIL_WACR_CALL_MONEY", "CCIL_CALL_MONEY_VOL_CR"),
        ("ii. triparty repo", "CCIL_TREPS_WAR", "CCIL_TREPS_VOL_CR"),
        ("iii. market repo", "CCIL_MARKET_REPO_WAR", "CCIL_MARKET_REPO_VOL_CR"),
    ]
    seen_series: set[str] = set()

    for tbl in tables:
        if tbl.shape[1] < 3:
            continue
        for _, row in tbl.iterrows():
            label = re.sub(r"\s+", " ", str(row.iloc[0] or "")).strip().lower()
            for prefix, war_id, vol_id in row_targets:
                if label.startswith(prefix) and war_id not in seen_series:
                    vol = _clean_num(row.iloc[1])
                    war = _clean_num(row.iloc[2])
                    if war is not None:
                        records.append({"series_id": war_id, "obs_date": obs_date, "value": war, "base_year": "NA"})
                        seen_series.add(war_id)
                    if vol is not None:
                        records.append({"series_id": vol_id, "obs_date": obs_date, "value": vol, "base_year": "NA"})
                        seen_series.add(vol_id)

    if not records:
        raise ValueError("RBI/CCIL Money Market Operations page parsed zero WACR/TREPS observations")

    return {
        "filename": f"ccil_rbi_mmo_{obs_date.isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "D",
        "records": records,
        "source_url": RBI_MMO_URL,
    }


def _extract_india_10y_history() -> ExtractorBundle:
    raw_bytes, pairs, src_url = fetch_fred_observations("INDIRLTLT01STM", timeout=40)
    records: list[ObservationRecord] = [
        {
            "series_id": "INDIA_GSEC_10Y_MONTHLY",
            "obs_date": _month_end(d.year, d.month),
            "value": val,
            "base_year": "NA",
        }
        for d, val in pairs
    ]
    if not records:
        raise ValueError("India 10Y G-Sec historical feed returned zero observations")
    ext = "json" if raw_bytes.lstrip().startswith(b"{") else "csv"
    return {
        "filename": f"india_gsec_10y_monthly.{ext}",
        "raw_bytes": raw_bytes,
        "native_freq": "M",
        "records": records,
        "source_url": src_url,
    }


def _extract_india_3m_tbill_history() -> ExtractorBundle:
    """Fetch full monthly India 3-Month / 91-Day T-Bill & Interbank rate history (OECD/RBI via FRED)."""
    raw_bytes, pairs, src_url = fetch_fred_observations("INDIR3TIB01STM", timeout=40)
    records: list[ObservationRecord] = [
        {
            "series_id": "FBIL_TBILL_91D",
            "obs_date": _month_end(d.year, d.month),
            "value": val,
            "base_year": "NA",
        }
        for d, val in pairs
    ]
    if not records:
        raise ValueError("India 3M T-Bill historical feed returned zero observations")
    ext = "json" if raw_bytes.lstrip().startswith(b"{") else "csv"
    return {
        "filename": f"india_tbill_91d_monthly.{ext}",
        "raw_bytes": raw_bytes,
        "native_freq": "M",
        "records": records,
        "source_url": src_url,
    }


def _extract_rbi_sdl_10y_auction(session: Any, gsec_10y_yield: float | None = None) -> ExtractorBundle:
    """
    Extract official 10Y State Government Securities (SGS / SDL) auction cut-off yield from
    RBI's weekly 'Result of Yield/Price Based Auction of State Government Securities' press release.
    Computes accepted-amount-weighted average 10Y SDL cut-off yield (`RBI_SDL_10Y_YIELD`) and,
    when 10Y G-Sec yield is available, the 10Y SDL–G-Sec spread in bps (`FBIL_SDL_10Y_SPREAD_BPS`).
    """
    list_resp = fetch_with_retry(RBI_PR_LIST_URL, session=session, timeout=25)
    pr_ids = re.findall(
        r"prid=(\d+)[^>]*>\s*Result of Yield/Price Based Auction of State Government Securities",
        list_resp.text,
        re.I,
    )
    if not pr_ids:
        raise ValueError("RBI Press Releases page did not list an SGS/SDL auction result press release")

    pr_url = f"{RBI_PR_LIST_URL}?prid={pr_ids[0]}"
    pr_resp = fetch_with_retry(pr_url, session=session, timeout=25)
    html = pr_resp.text

    plain = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", html.replace("&nbsp;", " ")))
    m_dt = re.search(
        r"(?:held on|Date\s*:\s*)\s*([A-Za-z]+\s+\d{1,2},\s*\d{4}|\d{1,2}\s+[A-Za-z]+\s+\d{4})",
        plain,
        re.I,
    )
    obs_date = (_parse_long_date(m_dt.group(1)) if m_dt else None) or dt.date.today()

    tables = pd.read_html(io.StringIO(html))
    weighted_sum = 0.0
    total_amt = 0.0
    simple_yields: list[float] = []

    for tbl in tables:
        if tbl.shape[0] < 2 or tbl.shape[1] < 5:
            continue
        header_row = " ".join(str(x).lower() for x in tbl.iloc[0])
        if "state" not in header_row or "cut off" not in header_row:
            continue
        for _, row in tbl.iloc[1:].iterrows():
            amt = _clean_num(row.iloc[3])
            cutoff_str = str(row.iloc[4] or "").strip()
            tenor_str = str(row.iloc[5] or "").strip() if len(row) > 5 else ""

            # Parse yield from "97.77/7.9996" or plain "8.05"
            if "/" in cutoff_str:
                yld = _clean_num(cutoff_str.split("/")[-1])
            else:
                yld = _clean_num(cutoff_str)
            if yld is None or not (4.0 <= yld <= 15.0):
                continue

            # Determine residual tenor (8 to 12 years = 10Y benchmark bucket)
            tenor_yrs: int | None = None
            m_plain_t = re.fullmatch(r"(\d{1,2})", tenor_str)
            if m_plain_t:
                tenor_yrs = int(m_plain_t.group(1))
            else:
                m_mat = re.search(r"SGS\s+(20\d{2})", tenor_str, re.I)
                if m_mat:
                    tenor_yrs = int(m_mat.group(1)) - obs_date.year

            if tenor_yrs is not None and 8 <= tenor_yrs <= 12:
                simple_yields.append(yld)
                if amt is not None and amt > 0:
                    weighted_sum += yld * amt
                    total_amt += amt
        if simple_yields:
            break

    if not simple_yields:
        raise ValueError(f"RBI SGS auction PR ({pr_ids[0]}) parsed zero 10Y (8-12Y) SDL cut-off yields")

    sdl_10y = round(weighted_sum / total_amt, 4) if total_amt > 0 else round(sum(simple_yields) / len(simple_yields), 4)
    records: list[ObservationRecord] = [
        {"series_id": "RBI_SDL_10Y_YIELD", "obs_date": obs_date, "value": sdl_10y, "base_year": "NA"}
    ]
    if gsec_10y_yield is not None and gsec_10y_yield > 0:
        spread_bps = round((sdl_10y - gsec_10y_yield) * 100.0, 2)
        records.append(
            {"series_id": "FBIL_SDL_10Y_SPREAD_BPS", "obs_date": obs_date, "value": spread_bps, "base_year": "NA"}
        )

    logger.info("RBI SGS 10Y SDL Auction (%s, prid=%s) -> yield=%.4f%% (%d states)", obs_date.isoformat(), pr_ids[0], sdl_10y, len(simple_yields))
    return {
        "filename": f"rbi_sgs_sdl_10y_{obs_date.isoformat()}.html",
        "raw_bytes": pr_resp.content,
        "native_freq": "W",
        "records": records,
        "source_url": pr_url,
    }


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Fetch daily FBIL/RBI rates & yields, CCIL/RBI WACR & TREPS, RBI 10Y SDL auction, and historical India 10Y G-Sec & 91D T-Bill."""
    session = build_session()
    bundles: list[ExtractorBundle] = []
    failures: list[str] = []
    gsec_10y_latest: float | None = None
    try:
        try:
            home_bundle = _extract_rbi_fbil_home(session)
            bundles.append(home_bundle)
            logger.info("FBIL/CCIL %s -> %d rows", home_bundle["filename"], len(home_bundle["records"]))
            for rec in home_bundle["records"]:
                if rec["series_id"] == "FBIL_GSEC_10Y":
                    gsec_10y_latest = float(rec["value"])
                    break
        except Exception as exc:
            logger.error("fbil_ccil sub-feed FAILED [RBI FBIL Home]: %s", exc)
            failures.append(f"RBI FBIL Home: {exc}")

        subfeeds = [
            ("CCIL RBI MMO", lambda: _extract_ccil_rbi_mmo(session)),
            ("RBI SGS 10Y SDL Auction", lambda: _extract_rbi_sdl_10y_auction(session, gsec_10y_yield=gsec_10y_latest)),
            ("FRED India 10Y", _extract_india_10y_history),
            ("FRED India 91D", _extract_india_3m_tbill_history),
        ]
        for label, fn in subfeeds:
            try:
                b = fn()
                bundles.append(b)
                logger.info("FBIL/CCIL %s -> %d rows", b["filename"], len(b["records"]))
            except Exception as exc:
                logger.error("fbil_ccil sub-feed FAILED [%s]: %s", label, exc)
                failures.append(f"{label}: {exc}")
    finally:
        session.close()

    if failures:
        msg = f"fbil_ccil failed on {len(failures)} feed(s): " + " | ".join(failures)
        if bundles:
            raise PartialExtractionError(msg, bundles=bundles)
        raise RuntimeError(msg)
    return bundles
