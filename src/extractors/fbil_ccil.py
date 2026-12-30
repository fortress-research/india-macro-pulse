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
import time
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
RBI_SGS_PR_PATTERN = re.compile(
    r"prid=(\d+)[^>]*>\s*Result of Yield/Price Based Auction of State Government Securities",
    re.I,
)
RBI_SGS_BACKFILL_MAX_AUCTIONS = 24
RBI_SGS_POLITE_DELAY_SECONDS = 0.2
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


def _extract_hidden_form_fields(html: str) -> dict[str, str]:
    """Extract hidden ASP.NET form inputs (e.g., __VIEWSTATE, __EVENTVALIDATION) for RBI archive POSTs."""
    fields: dict[str, str] = {}
    for m in re.finditer(r'<input\b[^>]*>', html, re.I):
        tag = m.group(0)
        m_name = re.search(r'name=["\']([^"\']+)["\']', tag, re.I)
        if not m_name:
            continue
        m_val = re.search(r'value=["\']([^"\']*)["\']', tag, re.I)
        fields[m_name.group(1)] = m_val.group(1) if m_val else ""
    return fields


def _fetch_rbi_sgs_pr_ids(session: Any, *, max_count: int) -> list[str]:
    """
    Collect up to `max_count` recent RBI SGS/SDL auction result press release IDs (newest first).
    Starts with the default Press Releases listing page; if more are needed (backfill mode),
    queries the RBI Press Release archive by year via ASP.NET postback (`hdnYear`, `hdnMonth="0"`).
    """
    list_resp = fetch_with_retry(RBI_PR_LIST_URL, session=session, timeout=25)
    html = list_resp.text
    seen: set[str] = set()
    pr_ids: list[str] = []

    def _add_ids(page_html: str) -> None:
        for pid in RBI_SGS_PR_PATTERN.findall(page_html):
            if pid not in seen:
                seen.add(pid)
                pr_ids.append(pid)

    _add_ids(html)
    if len(pr_ids) >= max_count:
        return pr_ids[:max_count]

    # Walk current and prior calendar year archives to collect up to `max_count` weekly auctions
    today = dt.date.today()
    cur_html = html
    for yr in (today.year, today.year - 1):
        if len(pr_ids) >= max_count:
            break
        form_data = _extract_hidden_form_fields(cur_html)
        if "__VIEWSTATE" not in form_data:
            break
        form_data["hdnYear"] = str(yr)
        form_data["hdnMonth"] = "0"
        try:
            post_resp = session.post(RBI_PR_LIST_URL, data=form_data, timeout=30)
            post_resp.raise_for_status()
            cur_html = post_resp.text
            _add_ids(cur_html)
            time.sleep(RBI_SGS_POLITE_DELAY_SECONDS)
        except Exception as exc:
            logger.warning("RBI Press Release archive POST failed for year=%d: %s", yr, exc)
            break

    return pr_ids[:max_count]


def _lookup_nearest_prior_yield(
    obs_date: dt.date,
    gsec_10y_series: list[tuple[dt.date, float]] | None,
    fallback_yield: float | None,
) -> float | None:
    """Match an auction date to the nearest prior (or same-day) 10Y G-Sec yield from FRED/FBIL."""
    if gsec_10y_series:
        prior = [y for d, y in gsec_10y_series if d <= obs_date]
        if prior:
            return prior[-1]
        return gsec_10y_series[0][1]
    return fallback_yield


def _parse_rbi_sdl_pr(html: str) -> tuple[dt.date, float, int] | None:
    """Parse an RBI SGS/SDL auction result HTML page for (auction_date, weighted_10y_yield, state_count)."""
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
        return None

    sdl_10y = round(weighted_sum / total_amt, 4) if total_amt > 0 else round(sum(simple_yields) / len(simple_yields), 4)
    return obs_date, sdl_10y, len(simple_yields)


def _extract_rbi_sdl_10y_auction(
    session: Any,
    *,
    mode: str = "daily",
    gsec_10y_series: list[tuple[dt.date, float]] | None = None,
    gsec_10y_yield: float | None = None,
) -> ExtractorBundle:
    """
    Extract official 10Y State Government Securities (SGS / SDL) auction cut-off yields from
    RBI's weekly 'Result of Yield/Price Based Auction of State Government Securities' press releases.
      - `daily` mode: pulls the single latest auction press release.
      - `backfill` mode: walks up to 24 recent weekly auction press releases from RBI's archive.
    Computes accepted-amount-weighted average 10Y SDL cut-off yield (`RBI_SDL_10Y_YIELD`) and,
    matching each auction date to the nearest prior 10Y G-Sec yield from FRED/FBIL, the 10Y
    SDL–G-Sec spread in bps (`FBIL_SDL_10Y_SPREAD_BPS`).
    """
    max_auctions = RBI_SGS_BACKFILL_MAX_AUCTIONS if mode == "backfill" else 1
    pr_ids = _fetch_rbi_sgs_pr_ids(session, max_count=max_auctions)
    if not pr_ids:
        raise ValueError("RBI Press Releases page did not list an SGS/SDL auction result press release")

    sorted_gsec = sorted(gsec_10y_series, key=lambda x: x[0]) if gsec_10y_series else None
    records: list[ObservationRecord] = []
    seen_dates: set[dt.date] = set()
    latest_raw: bytes | None = None
    latest_url = f"{RBI_PR_LIST_URL}?prid={pr_ids[0]}"
    latest_date: dt.date | None = None
    auctions_parsed = 0

    for idx, pid in enumerate(pr_ids):
        pr_url = f"{RBI_PR_LIST_URL}?prid={pid}"
        try:
            pr_resp = fetch_with_retry(pr_url, session=session, timeout=25)
            parsed = _parse_rbi_sdl_pr(pr_resp.text)
            if parsed is None:
                logger.warning("RBI SGS auction PR (prid=%s) parsed zero 10Y (8-12Y) SDL cut-off yields", pid)
                continue
            obs_date, sdl_10y, n_states = parsed
            if obs_date in seen_dates:
                continue
            seen_dates.add(obs_date)
            auctions_parsed += 1
            if latest_raw is None:
                latest_raw = pr_resp.content
                latest_url = pr_url
                latest_date = obs_date

            records.append({"series_id": "RBI_SDL_10Y_YIELD", "obs_date": obs_date, "value": sdl_10y, "base_year": "NA"})
            matched_gsec = _lookup_nearest_prior_yield(obs_date, sorted_gsec, gsec_10y_yield)
            if matched_gsec is not None and matched_gsec > 0:
                spread_bps = round((sdl_10y - matched_gsec) * 100.0, 2)
                records.append(
                    {"series_id": "FBIL_SDL_10Y_SPREAD_BPS", "obs_date": obs_date, "value": spread_bps, "base_year": "NA"}
                )
            logger.info(
                "RBI SGS 10Y SDL Auction (%s, prid=%s) -> yield=%.4f%% (%d states)",
                obs_date.isoformat(),
                pid,
                sdl_10y,
                n_states,
            )
        except Exception as exc:
            logger.warning("RBI SGS auction PR fetch/parse failed (prid=%s): %s", pid, exc)
        if idx + 1 < len(pr_ids):
            time.sleep(RBI_SGS_POLITE_DELAY_SECONDS)

    if not records or latest_raw is None:
        raise ValueError(f"RBI SGS auction PRs ({pr_ids[:3]}) parsed zero 10Y (8-12Y) SDL cut-off yields")

    tag = (latest_date or dt.date.today()).isoformat()
    logger.info("RBI SGS 10Y SDL total auctions parsed=%d (%d records)", auctions_parsed, len(records))
    return {
        "filename": f"rbi_sgs_sdl_10y_{tag}.html",
        "raw_bytes": latest_raw,
        "native_freq": "W",
        "records": records,
        "source_url": latest_url,
    }


SBI_FD_URL = "https://sbi.co.in/web/interest-rates/deposit-rates/retail-domestic-term-deposits"


def _extract_sbi_fd_rates(session: Any) -> ExtractorBundle:
    """Extract SBI Retail Domestic Term Deposit Card Rates (1-2Y, 3-5Y, >5Y) from sbi.co.in."""
    import io

    import pandas as pd

    resp = fetch_with_retry(SBI_FD_URL, session=session, timeout=25)
    tbls = pd.read_html(io.StringIO(resp.text), flavor="lxml")
    if not tbls:
        raise ValueError("SBI FD page returned zero HTML tables")

    obs_date = dt.date.today()
    records: list[ObservationRecord] = []
    # Table 0 has MultiIndex columns: (Tenor, Public, Senior Citizen)
    t0 = tbls[0]
    tenors = [str(c).lower() for c in t0.columns[0]] if hasattr(t0.columns[0], "__iter__") and not isinstance(t0.columns[0], str) else []
    pub_vals = list(t0.columns[1]) if len(t0.columns) > 1 and hasattr(t0.columns[1], "__iter__") and not isinstance(t0.columns[1], str) else []

    if tenors and len(tenors) == len(pub_vals):
        for tenor, raw_v in zip(tenors, pub_vals):
            try:
                v = float(str(raw_v).replace("%", "").replace("*", "").strip())
            except ValueError:
                continue
            if "1 year to less than 2" in tenor:
                records.append({"series_id": "SBI_FD_1_2Y_PCT", "obs_date": obs_date, "value": v, "base_year": "NA"})
            elif "3 years to less than 5" in tenor:
                records.append({"series_id": "SBI_FD_3_5Y_PCT", "obs_date": obs_date, "value": v, "base_year": "NA"})
            elif "5 years and up to 10" in tenor:
                records.append({"series_id": "SBI_FD_GT5Y_PCT", "obs_date": obs_date, "value": v, "base_year": "NA"})

    if not records:
        raise ValueError("SBI Retail Term Deposit table parsed zero card rates")
    return {
        "filename": f"sbi_fd_rates_{obs_date.isoformat()}.html",
        "raw_bytes": resp.content,
        "native_freq": "M",
        "records": records,
        "source_url": SBI_FD_URL,
    }


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Fetch daily FBIL/RBI rates & yields, CCIL/RBI WACR & TREPS, RBI 10Y SDL auctions, and historical India 10Y G-Sec & 91D T-Bill."""
    session = build_session()
    bundles: list[ExtractorBundle] = []
    failures: list[str] = []
    gsec_10y_latest: float | None = None
    gsec_10y_series: list[tuple[dt.date, float]] = []
    try:
        try:
            home_bundle = _extract_rbi_fbil_home(session)
            bundles.append(home_bundle)
            logger.info("FBIL/CCIL %s -> %d rows", home_bundle["filename"], len(home_bundle["records"]))
            for rec in home_bundle["records"]:
                if rec["series_id"] == "FBIL_GSEC_10Y":
                    gsec_10y_latest = float(rec["value"])
                    obs_d = rec["obs_date"] if isinstance(rec["obs_date"], dt.date) else dt.date.fromisoformat(str(rec["obs_date"]))
                    gsec_10y_series.append((obs_d, gsec_10y_latest))
                    break
        except Exception as exc:
            logger.error("fbil_ccil sub-feed FAILED [RBI FBIL Home]: %s", exc)
            failures.append(f"RBI FBIL Home: {exc}")

        try:
            fred_10y_bundle = _extract_india_10y_history()
            bundles.append(fred_10y_bundle)
            logger.info("FBIL/CCIL %s -> %d rows", fred_10y_bundle["filename"], len(fred_10y_bundle["records"]))
            for rec in fred_10y_bundle["records"]:
                obs_d = rec["obs_date"] if isinstance(rec["obs_date"], dt.date) else dt.date.fromisoformat(str(rec["obs_date"]))
                gsec_10y_series.append((obs_d, float(rec["value"])))
        except Exception as exc:
            logger.error("fbil_ccil sub-feed FAILED [FRED India 10Y]: %s", exc)
            failures.append(f"FRED India 10Y: {exc}")

        subfeeds = [
            ("CCIL RBI MMO", lambda: _extract_ccil_rbi_mmo(session)),
            (
                "RBI SGS 10Y SDL Auction",
                lambda: _extract_rbi_sdl_10y_auction(
                    session,
                    mode=mode,
                    gsec_10y_series=gsec_10y_series,
                    gsec_10y_yield=gsec_10y_latest,
                ),
            ),
            ("FRED India 91D", _extract_india_3m_tbill_history),
            ("SBI Retail FD Rates", lambda: _extract_sbi_fd_rates(session)),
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
