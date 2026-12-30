"""
India Macro Pulse — Wave 1 Extractor: NSE Public Daily Archives + Pluggable Internal NSE Adapter
Cleanly separated into two components:
  (a) Public NSE Daily Archives (runs live now):
      - FII/DII Daily Provisional Activity (https://www.nseindia.com/api/fiidiiTradeReact)
      - Daily Block Deals aggregate (https://www.nseindia.com/api/block-deal)
      - F&O Participant-wise Open Interest CSV (https://nsearchives.nseindia.com/content/nsccl/fao_participant_oi_{ddmmyyyy}.csv)
      - MTF Margin Trading Report ZIP (https://nsearchives.nseindia.com/content/equities/mrg_trading_{ddmmyy}.zip)
      Backfill is bounded to the last 30 trading days with polite request throttling; daily mode checks
      the latest 5 weekdays to handle exchange holidays seamlessly.
  (b) Pluggable Internal NSE Market-Data Connector Adapter (InternalNSEConnectorAdapter):
      - Configured via `.env` (template in `.env.example`).
      - If internal credentials are not configured, logs a clear WARNING and skips ONLY the internal
        adapter without failing any public NSE downloads.
"""

from __future__ import annotations

import csv
import datetime as dt
import io
import logging
import os
import re
import time
import zipfile
from typing import Any

import requests

from src.extractors.base import (
    ExtractorBundle,
    ObservationRecord,
    build_session,
    fetch_with_retry,
    load_env_file,
    recent_weekdays,
)

logger = logging.getLogger(__name__)

NSE_FIIDII_URL = "https://www.nseindia.com/api/fiidiiTradeReact"
NSE_BLOCK_DEAL_URL = "https://www.nseindia.com/api/block-deal"
NSE_ALL_INDICES_URL = "https://www.nseindia.com/api/allIndices"
NSE_MARKET_STATUS_URL = "https://www.nseindia.com/api/marketStatus"
NSE_SAST_REG29_URL = "https://www.nseindia.com/api/corporate-sast-reg29"
NSE_FO_OI_URL_TMPL = "https://nsearchives.nseindia.com/content/nsccl/fao_participant_oi_{ddmmyyyy}.csv"
NSE_MTF_URL_TMPL = "https://nsearchives.nseindia.com/content/equities/mrg_trading_{ddmmyy}.zip"
NSE_IND_CLOSE_URL_TMPL = "https://nsearchives.nseindia.com/content/indices/ind_close_all_{ddmmyyyy}.csv"
NSE_MA_URL_TMPL = "https://nsearchives.nseindia.com/archives/equities/mkt/MA{ddmmyy}.csv"

POLITE_DELAY_SECONDS = 0.4
ARCHIVE_POLITE_DELAY_SECONDS = 0.15
NSE_ARCHIVE_TIMEOUT_SECONDS = 15
NSE_HISTORY_START_YEAR = 2016


def _month_end_candidate_weekdays(year: int, month: int, limit: int = 4) -> list[dt.date]:
    """Return up to the last `limit` weekdays of (year, month) in descending order."""
    if month == 12:
        cur = dt.date(year, 12, 31)
    else:
        cur = dt.date(year, month + 1, 1) - dt.timedelta(days=1)
    out: list[dt.date] = []
    while len(out) < limit and cur.month == month:
        if cur.weekday() < 5:
            out.append(cur)
        cur -= dt.timedelta(days=1)
    return out


def _historical_month_range(start_year: int, end_before_date: dt.date) -> list[tuple[int, int]]:
    """Return (year, month) tuples from Jan `start_year` through the month before `end_before_date`."""
    end_ym = (end_before_date.year, end_before_date.month)
    months: list[tuple[int, int]] = []
    yr, mo = start_year, 1
    while (yr, mo) < end_ym:
        months.append((yr, mo))
        if mo == 12:
            yr += 1
            mo = 1
        else:
            mo += 1
    return months


def _parse_nse_date(date_str: str) -> dt.date | None:
    s = str(date_str).strip()
    for fmt in ("%d-%b-%Y", "%d-%B-%Y", "%b %d, %Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def _parse_float(val: Any) -> float | None:
    if val is None:
        return None
    s = str(val).replace(",", "").strip()
    if not s or s in {"-", "NA", "N/A"}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


# =============================================================================
# (a) Public NSE Daily Archives
# =============================================================================

def _extract_public_fiidii(session: requests.Session) -> ExtractorBundle:
    resp = fetch_with_retry(
        NSE_FIIDII_URL,
        headers={"Referer": "https://www.nseindia.com/"},
        session=session,
        timeout=25,
    )
    payload = resp.json()
    if not isinstance(payload, list) or not payload:
        raise ValueError("NSE FII/DII endpoint returned empty or unexpected JSON")

    records: list[ObservationRecord] = []
    latest_date: dt.date | None = None
    for row in payload:
        cat = str(row.get("category") or "").upper()
        obs_date = _parse_nse_date(str(row.get("date") or ""))
        if not obs_date:
            continue
        latest_date = obs_date
        prefix = "NSE_DII" if "DII" in cat else "NSE_FII" if "FII" in cat or "FPI" in cat else None
        if not prefix:
            continue
        for field, suffix in (("buyValue", "BUY_CR"), ("sellValue", "SELL_CR"), ("netValue", "NET_CR")):
            val = _parse_float(row.get(field))
            if val is not None:
                records.append(
                    {
                        "series_id": f"{prefix}_{suffix}",
                        "obs_date": obs_date,
                        "value": val,
                        "base_year": "NA",
                    }
                )

    if not records:
        raise ValueError("NSE FII/DII payload contained zero parseable rows")
    tag = (latest_date or dt.date.today()).isoformat()
    return {
        "filename": f"nse_fiidii_{tag}.json",
        "raw_bytes": resp.content,
        "native_freq": "D",
        "records": records,
        "source_url": NSE_FIIDII_URL,
    }


def _extract_public_block_deals(session: requests.Session) -> ExtractorBundle:
    resp = fetch_with_retry(
        NSE_BLOCK_DEAL_URL,
        headers={"Referer": "https://www.nseindia.com/"},
        session=session,
        timeout=25,
    )
    payload = resp.json()
    ts_str = str(payload.get("timestamp") or "")
    m_date = re.match(r"^(\d{2}-[A-Za-z]{3}-\d{4})", ts_str)
    obs_date = _parse_nse_date(m_date.group(1)) if m_date else dt.date.today()

    deals = payload.get("data") or []
    total_val_inr = 0.0
    for d in deals:
        v = _parse_float(d.get("totalTradedValue"))
        if v is not None:
            total_val_inr += v

    records: list[ObservationRecord] = [
        {
            "series_id": "NSE_BLOCK_DEALS_VAL_CR",
            "obs_date": obs_date,
            "value": round(total_val_inr / 1e7, 4),
            "base_year": "NA",
        },
        {
            "series_id": "NSE_BLOCK_DEALS_COUNT",
            "obs_date": obs_date,
            "value": float(len(deals)),
            "base_year": "NA",
        },
    ]
    return {
        "filename": f"nse_block_deals_{obs_date.isoformat()}.json",
        "raw_bytes": resp.content,
        "native_freq": "D",
        "records": records,
        "source_url": NSE_BLOCK_DEAL_URL,
    }


def _parse_fo_participant_oi_csv(raw_bytes: bytes, fallback_date: dt.date) -> list[ObservationRecord]:
    text = raw_bytes.decode("utf-8", errors="replace")
    lines = text.splitlines()
    if len(lines) < 3:
        return []

    obs_date = fallback_date
    m_dt = re.search(r"as on\s+([A-Za-z]+\s+\d{1,2},\s*\d{4})", lines[0], re.I)
    if m_dt:
        parsed = _parse_nse_date(m_dt.group(1))
        if parsed:
            obs_date = parsed

    reader = csv.DictReader(io.StringIO("\n".join(lines[1:])))
    records: list[ObservationRecord] = []
    for row in reader:
        cleaned = {str(k).strip(): str(v).strip() for k, v in row.items() if k is not None}
        client = cleaned.get("Client Type", "").upper()
        if client not in {"CLIENT", "DII", "FII", "PRO"}:
            continue
        fut_idx_l = _parse_float(cleaned.get("Future Index Long"))
        fut_idx_s = _parse_float(cleaned.get("Future Index Short"))
        fut_stk_l = _parse_float(cleaned.get("Future Stock Long"))
        fut_stk_s = _parse_float(cleaned.get("Future Stock Short"))
        tot_l = _parse_float(cleaned.get("Total Long Contracts"))
        tot_s = _parse_float(cleaned.get("Total Short Contracts"))

        if fut_idx_l is not None and fut_idx_s is not None:
            records.append(
                {
                    "series_id": f"NSE_FO_OI_{client}_IDX_FUT_NET",
                    "obs_date": obs_date,
                    "value": fut_idx_l - fut_idx_s,
                    "base_year": "NA",
                }
            )
        if fut_stk_l is not None and fut_stk_s is not None:
            records.append(
                {
                    "series_id": f"NSE_FO_OI_{client}_STK_FUT_NET",
                    "obs_date": obs_date,
                    "value": fut_stk_l - fut_stk_s,
                    "base_year": "NA",
                }
            )
        if tot_l is not None and tot_s is not None:
            records.append(
                {
                    "series_id": f"NSE_FO_OI_{client}_TOTAL_NET",
                    "obs_date": obs_date,
                    "value": tot_l - tot_s,
                    "base_year": "NA",
                }
            )
    return records


def _month_end_weekdays(start_year: int, start_month: int) -> list[list[dt.date]]:
    """Return candidate last 4 weekdays of each completed month from (start_year, start_month) up to last month."""
    today = dt.date.today()
    groups: list[list[dt.date]] = []
    y, m = start_year, start_month
    while (y, m) < (today.year, today.month):
        last_day = (dt.date(y + 1, 1, 1) if m == 12 else dt.date(y, m + 1, 1)) - dt.timedelta(days=1)
        cands: list[dt.date] = []
        d = last_day
        while len(cands) < 4:
            if d.weekday() < 5:
                cands.append(d)
            d -= dt.timedelta(days=1)
        groups.append(cands)
        m += 1
        if m > 12:
            m = 1
            y += 1
    return groups


def _extract_public_fo_participant_oi(session: requests.Session, *, mode: str) -> list[ExtractorBundle]:
    lookback = 10 if mode == "backfill" else 5
    bundles: list[ExtractorBundle] = []
    seen_dates: set[dt.date] = set()

    for day in recent_weekdays(lookback):
        ddmmyyyy = day.strftime("%d%m%Y")
        url = NSE_FO_OI_URL_TMPL.format(ddmmyyyy=ddmmyyyy)
        try:
            resp = session.get(url, timeout=20)
            if resp.status_code == 404:
                continue  # Market holiday or not yet published
            resp.raise_for_status()
            records = _parse_fo_participant_oi_csv(resp.content, fallback_date=day)
            if records:
                seen_dates.add(day)
                bundles.append(
                    {
                        "filename": f"fao_participant_oi_{ddmmyyyy}.csv",
                        "raw_bytes": resp.content,
                        "native_freq": "D",
                        "records": records,
                        "source_url": url,
                    }
                )
                if mode == "daily":
                    break  # Latest available trading day captured
        except requests.RequestException as exc:
            logger.warning("NSE F&O OI fetch failed for %s: %s", day.isoformat(), exc)
        time.sleep(POLITE_DELAY_SECONDS)

    if mode == "backfill":
        for cands in _month_end_weekdays(2015, 1):
            for day in cands:
                if day in seen_dates:
                    break
                ddmmyyyy = day.strftime("%d%m%Y")
                url = NSE_FO_OI_URL_TMPL.format(ddmmyyyy=ddmmyyyy)
                try:
                    resp = session.get(url, timeout=15)
                    if resp.status_code != 200:
                        continue
                    records = _parse_fo_participant_oi_csv(resp.content, fallback_date=day)
                    if records:
                        seen_dates.add(day)
                        bundles.append(
                            {
                                "filename": f"fao_participant_oi_{ddmmyyyy}.csv",
                                "raw_bytes": resp.content,
                                "native_freq": "D",
                                "records": records,
                                "source_url": url,
                            }
                        )
                        break
                except requests.RequestException:
                    continue
                time.sleep(0.15)

    if not bundles:
        raise ValueError("NSE F&O Participant OI archive returned zero trading days")
    return bundles


def _parse_mtf_zip(raw_bytes: bytes, fallback_date: dt.date) -> list[ObservationRecord]:
    with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
        csv_names = [n for n in zf.namelist() if n.lower().endswith(".csv")]
        if not csv_names:
            return []
        text = zf.read(csv_names[0]).decode("utf-8", errors="replace")

    lines = text.splitlines()
    obs_date = fallback_date
    if lines:
        m_dt = re.search(r"Reporting date\s+(\d{2}-[A-Za-z]{3}-\d{4})", lines[0], re.I)
        if m_dt:
            parsed = _parse_nse_date(m_dt.group(1))
            if parsed:
                obs_date = parsed

    metric_map = {
        "scripwise total outstanding on the beginning": "NSE_MTF_BOD_OUTSTANDING_CR",
        "fresh exposure taken during the day": "NSE_MTF_FRESH_EXPOSURE_CR",
        "exposure liquidated during the day": "NSE_MTF_LIQUIDATED_CR",
        "net scripwise outstanding at the end of the day": "NSE_MTF_EOD_OUTSTANDING_CR",
    }
    records: list[ObservationRecord] = []
    for row in csv.reader(io.StringIO(text)):
        if len(row) < 3:
            continue
        desc = row[1].strip().lower()
        for kw, s_id in metric_map.items():
            if kw in desc:
                lakhs = _parse_float(row[2])
                if lakhs is not None:
                    # Convert Rs. in Lakhs -> Rs. in Crores (/ 100)
                    records.append(
                        {
                            "series_id": s_id,
                            "obs_date": obs_date,
                            "value": round(lakhs / 100.0, 4),
                            "base_year": "NA",
                        }
                    )
                break
        if len(records) == len(metric_map):
            break
    return records


def _extract_public_mtf(session: requests.Session, *, mode: str) -> list[ExtractorBundle]:
    lookback = 10 if mode == "backfill" else 5
    bundles: list[ExtractorBundle] = []
    seen_dates: set[dt.date] = set()

    for day in recent_weekdays(lookback):
        ddmmyy = day.strftime("%d%m%y")
        url = NSE_MTF_URL_TMPL.format(ddmmyy=ddmmyy)
        try:
            resp = session.get(url, timeout=20)
            if resp.status_code == 404:
                continue  # Market holiday or not yet published
            resp.raise_for_status()
            records = _parse_mtf_zip(resp.content, fallback_date=day)
            if records:
                seen_dates.add(day)
                bundles.append(
                    {
                        "filename": f"mrg_trading_{ddmmyy}.zip",
                        "raw_bytes": resp.content,
                        "native_freq": "D",
                        "records": records,
                        "source_url": url,
                    }
                )
                if mode == "daily":
                    break
        except (requests.RequestException, zipfile.BadZipFile) as exc:
            logger.warning("NSE MTF fetch failed for %s: %s", day.isoformat(), exc)
        time.sleep(POLITE_DELAY_SECONDS)

    if mode == "backfill":
        for cands in _month_end_weekdays(2022, 1):
            for day in cands:
                if day in seen_dates:
                    break
                ddmmyy = day.strftime("%d%m%y")
                url = NSE_MTF_URL_TMPL.format(ddmmyy=ddmmyy)
                try:
                    resp = session.get(url, timeout=15)
                    if resp.status_code != 200:
                        continue
                    records = _parse_mtf_zip(resp.content, fallback_date=day)
                    if records:
                        seen_dates.add(day)
                        bundles.append(
                            {
                                "filename": f"mrg_trading_{ddmmyy}.zip",
                                "raw_bytes": resp.content,
                                "native_freq": "D",
                                "records": records,
                                "source_url": url,
                            }
                        )
                        break
                except (requests.RequestException, zipfile.BadZipFile):
                    continue
                time.sleep(0.15)

    if not bundles:
        raise ValueError("NSE MTF Margin Trading archive returned zero trading days")
    return bundles


# =============================================================================
# (b) Pluggable Internal NSE Market-Data Connector Adapter
# =============================================================================

class InternalNSEConnectorAdapter:
    """
    Pluggable adapter for the firm's internal NSE market-data connector
    (index history, P/E, P/B, dividend yield, total market cap).
    Configured via `.env` (see `.env.example`).
    """

    def __init__(self, env_path: str = ".env") -> None:
        load_env_file(env_path)
        self.enabled = os.environ.get("NSE_INTERNAL_ENABLED", "false").strip().lower() in {
            "1",
            "true",
            "yes",
        }
        self.base_url = os.environ.get("NSE_INTERNAL_API_BASE_URL", "").strip().rstrip("/")
        self.api_key = os.environ.get("NSE_INTERNAL_API_KEY", "").strip()
        self.client_id = os.environ.get("NSE_INTERNAL_CLIENT_ID", "").strip()
        self.timeout = int(os.environ.get("NSE_INTERNAL_TIMEOUT_SECONDS", "30") or "30")

    @property
    def is_configured(self) -> bool:
        return bool(self.enabled and self.base_url and self.api_key)

    def fetch_bundles(self, *, mode: str = "daily") -> list[ExtractorBundle]:
        if not self.is_configured:
            logger.warning(
                "Internal NSE connector credentials are not configured in .env "
                "(set NSE_INTERNAL_ENABLED=true, NSE_INTERNAL_API_BASE_URL, NSE_INTERNAL_API_KEY); "
                "skipping internal adapter while public NSE daily archives continue running."
            )
            return []

        headers = {"Authorization": f"Bearer {self.api_key}", "Accept": "application/json"}
        if self.client_id:
            headers["X-Client-Id"] = self.client_id

        url = f"{self.base_url}/v1/indices/daily"
        params = {"range": "max" if mode == "backfill" else "5d"}
        resp = fetch_with_retry(url, params=params, headers=headers, timeout=self.timeout)
        payload = resp.json()
        rows = payload.get("data", payload) if isinstance(payload, dict) else payload

        records: list[ObservationRecord] = []
        for row in rows:
            obs_date = _parse_nse_date(str(row.get("date") or ""))
            idx_code = re.sub(r"[^A-Za-z0-9]+", "_", str(row.get("index") or "NIFTY50").upper()).strip("_")
            if not obs_date:
                continue
            for field, suffix in (
                ("close", "CLOSE"),
                ("pe", "PE"),
                ("pb", "PB"),
                ("div_yield", "DIV_YIELD"),
                ("mcap_cr", "MCAP_CR"),
            ):
                val = _parse_float(row.get(field))
                if val is not None:
                    records.append(
                        {
                            "series_id": f"NSE_INT_{idx_code}_{suffix}",
                            "obs_date": obs_date,
                            "value": val,
                            "base_year": "NA",
                        }
                    )

        if not records:
            raise ValueError("Internal NSE connector returned zero parseable observations")

        return [
            {
                "filename": f"nse_internal_indices_{dt.date.today().isoformat()}.json",
                "raw_bytes": resp.content,
                "native_freq": "D",
                "records": records,
                "source_url": url,
            }
        ]


def _extract_public_all_indices(session: requests.Session) -> ExtractorBundle:
    """Fetch public NSE allIndices JSON (Nifty 50, Nifty 500, Midcap 150, Smallcap 250 Close/PE/PB/DY)."""
    resp = fetch_with_retry(
        NSE_ALL_INDICES_URL,
        headers={"Referer": "https://www.nseindia.com/"},
        session=session,
        timeout=25,
    )
    payload = resp.json()
    rows = payload.get("data") or []
    ts_str = str(payload.get("timestamp") or "")
    m_dt = re.match(r"^(\d{2}-[A-Za-z]{3}-\d{4})", ts_str)
    obs_date = _parse_nse_date(m_dt.group(1)) if m_dt else dt.date.today()

    index_map = {
        "NIFTY 50": "NSE_NIFTY50",
        "NIFTY 500": "NSE_NIFTY500",
        "NIFTY MIDCAP 150": "NSE_MIDCAP150",
        "NIFTY SMALLCAP 250": "NSE_SMALLCAP250",
        "NIFTY BANK": "NSE_BANK",
    }
    sectoral_names = {
        "NIFTY AUTO", "NIFTY BANK", "NIFTY ENERGY", "NIFTY FMCG",
        "NIFTY INFRASTRUCTURE", "NIFTY IT", "NIFTY METAL", "NIFTY PHARMA", "NIFTY REALTY",
    }
    sectoral_pchanges: list[float] = []
    records: list[ObservationRecord] = []
    for row in rows:
        idx_upper = str(row.get("index") or "").strip().upper()
        if idx_upper in sectoral_names:
            pc = _parse_float(row.get("percentChange"))
            if pc is not None:
                sectoral_pchanges.append(pc)
        prefix = index_map.get(idx_upper)
        if not prefix:
            continue
        for field, suffix in (("last", "CLOSE"), ("pe", "PE"), ("pb", "PB"), ("dy", "DIV_YIELD")):
            val = _parse_float(row.get(field))
            if val is not None:
                records.append({"series_id": f"{prefix}_{suffix}", "obs_date": obs_date, "value": val, "base_year": "NA"})
        pe_val = _parse_float(row.get("pe"))
        if pe_val and pe_val > 0 and prefix == "NSE_NIFTY50":
            records.append(
                {
                    "series_id": "NSE_NIFTY50_EARNINGS_YIELD",
                    "obs_date": obs_date,
                    "value": round(100.0 / pe_val, 4),
                    "base_year": "NA",
                }
            )
    if sectoral_pchanges:
        records.append(
            {
                "series_id": "NSE_SECTORAL_RET_PCT",
                "obs_date": obs_date,
                "value": round(sum(sectoral_pchanges) / len(sectoral_pchanges), 3),
                "base_year": "NA",
            }
        )

    if not records:
        raise ValueError("NSE allIndices API returned zero Nifty benchmark valuation rows")
    return {
        "filename": f"nse_all_indices_{obs_date.isoformat()}.json",
        "raw_bytes": resp.content,
        "native_freq": "D",
        "records": records,
        "source_url": NSE_ALL_INDICES_URL,
    }


def _extract_public_market_cap(session: requests.Session) -> ExtractorBundle:
    """Fetch official NSE Total Market Cap (Rs Cr & USD Tn) from public marketStatus API."""
    resp = fetch_with_retry(
        NSE_MARKET_STATUS_URL,
        headers={"Referer": "https://www.nseindia.com/"},
        session=session,
        timeout=25,
    )
    payload = resp.json()
    mc = payload.get("marketcap") or {}
    mcap_cr = _parse_float(mc.get("marketCapinCRRupees"))
    mcap_usd_tn = _parse_float(mc.get("marketCapinTRDollars"))
    if mcap_cr is None:
        raise ValueError("NSE marketStatus API missing marketCapinCRRupees")

    obs_date = _parse_nse_date(str(mc.get("timeStamp") or "")) or dt.date.today()
    records: list[ObservationRecord] = [
        {"series_id": "NSE_TOTAL_MCAP_CR", "obs_date": obs_date, "value": mcap_cr, "base_year": "NA"}
    ]
    if mcap_usd_tn is not None:
        records.append({"series_id": "NSE_TOTAL_MCAP_USD_TN", "obs_date": obs_date, "value": mcap_usd_tn, "base_year": "NA"})
    return {
        "filename": f"nse_market_cap_{obs_date.isoformat()}.json",
        "raw_bytes": resp.content,
        "native_freq": "D",
        "records": records,
        "source_url": NSE_MARKET_STATUS_URL,
    }


def _parse_ind_close_csv(raw_bytes: bytes, fallback_date: dt.date) -> list[ObservationRecord]:
    text = raw_bytes.decode("utf-8", errors="replace")
    reader = csv.DictReader(io.StringIO(text))
    index_map = {
        "NIFTY 50": "NSE_NIFTY50",
        "NIFTY 500": "NSE_NIFTY500",
        "NIFTY MIDCAP 150": "NSE_MIDCAP150",
        "NIFTY SMALLCAP 250": "NSE_SMALLCAP250",
    }
    records: list[ObservationRecord] = []
    for row in reader:
        cleaned = {str(k).strip(): str(v).strip() for k, v in row.items() if k is not None}
        prefix = index_map.get(cleaned.get("Index Name", "").upper())
        if not prefix:
            continue
        obs_date = _parse_nse_date(cleaned.get("Index Date", "")) or fallback_date
        for col, suffix in (
            ("Closing Index Value", "CLOSE"),
            ("P/E", "PE"),
            ("P/B", "PB"),
            ("Div Yield", "DIV_YIELD"),
        ):
            val = _parse_float(cleaned.get(col))
            if val is not None:
                records.append({"series_id": f"{prefix}_{suffix}", "obs_date": obs_date, "value": val, "base_year": "NA"})
        pe_val = _parse_float(cleaned.get("P/E"))
        if pe_val and pe_val > 0 and prefix == "NSE_NIFTY50":
            records.append(
                {
                    "series_id": "NSE_NIFTY50_EARNINGS_YIELD",
                    "obs_date": obs_date,
                    "value": round(100.0 / pe_val, 4),
                    "base_year": "NA",
                }
            )
    return records


def _extract_public_index_archive(session: requests.Session, *, mode: str) -> list[ExtractorBundle]:
    """
    Fetch official NSE index close/PE/PB/DY CSVs (`ind_close_all_{ddmmyyyy}.csv`).
      - `daily` mode: latest trading day (checks up to 5 recent weekdays).
      - `backfill` mode: ~250 recent trading days (~1Y daily) PLUS a 10-year month-end
        historical archive loop (Jan 2016 through the month prior to the recent window).
    """
    lookback = 250 if mode == "backfill" else 5
    recent_days = recent_weekdays(lookback)
    bundles: list[ExtractorBundle] = []
    seen_dates: set[dt.date] = set()

    for day in recent_days:
        ddmmyyyy = day.strftime("%d%m%Y")
        url = NSE_IND_CLOSE_URL_TMPL.format(ddmmyyyy=ddmmyyyy)
        try:
            resp = session.get(url, timeout=NSE_ARCHIVE_TIMEOUT_SECONDS)
            if resp.status_code == 404:
                continue
            resp.raise_for_status()
            records = _parse_ind_close_csv(resp.content, fallback_date=day)
            if records:
                seen_dates.add(day)
                bundles.append(
                    {
                        "filename": f"ind_close_all_{ddmmyyyy}.csv",
                        "raw_bytes": resp.content,
                        "native_freq": "D",
                        "records": records,
                        "source_url": url,
                    }
                )
                if mode == "daily":
                    break
        except requests.RequestException as exc:
            logger.warning("NSE ind_close_all fetch failed for %s: %s", day.isoformat(), exc)
        time.sleep(ARCHIVE_POLITE_DELAY_SECONDS)

    if mode == "backfill" and recent_days:
        earliest_recent = min(recent_days)
        start_year = max(NSE_HISTORY_START_YEAR, dt.date.today().year - 10)
        hist_months = _historical_month_range(start_year, earliest_recent)
        hist_count = 0
        for yr, mo in hist_months:
            for day in _month_end_candidate_weekdays(yr, mo, limit=4):
                if day in seen_dates:
                    break
                ddmmyyyy = day.strftime("%d%m%Y")
                url = NSE_IND_CLOSE_URL_TMPL.format(ddmmyyyy=ddmmyyyy)
                try:
                    resp = session.get(url, timeout=NSE_ARCHIVE_TIMEOUT_SECONDS)
                    time.sleep(ARCHIVE_POLITE_DELAY_SECONDS)
                    if resp.status_code == 404:
                        continue
                    resp.raise_for_status()
                    records = _parse_ind_close_csv(resp.content, fallback_date=day)
                    if records:
                        seen_dates.add(day)
                        bundles.append(
                            {
                                "filename": f"ind_close_all_{ddmmyyyy}.csv",
                                "raw_bytes": resp.content,
                                "native_freq": "D",
                                "records": records,
                                "source_url": url,
                            }
                        )
                        hist_count += 1
                        break
                except requests.RequestException as exc:
                    logger.warning("NSE historical ind_close_all fetch failed for %s: %s", day.isoformat(), exc)
                    time.sleep(ARCHIVE_POLITE_DELAY_SECONDS)
        logger.info("NSE historical ind_close_all month-end archive captured %d/%d months", hist_count, len(hist_months))

    return bundles


def _parse_ma_mcap_csv(raw_bytes: bytes, fallback_date: dt.date) -> list[ObservationRecord]:
    """Parse official NSE Daily Market Activity CSV (MA{ddmmyy}.csv) for Total Market Cap (Rs. Crores)."""
    text = raw_bytes.decode("utf-8", errors="replace")
    m = re.search(r"Total\s+Market\s+Capitalisation\s*\(Rs\.\s*Crores\)\s*,\s*([\d,]+(?:\.\d+)?)", text, re.I)
    if not m:
        return []
    val = _parse_float(m.group(1))
    if val is None or val <= 0:
        return []
    return [{"series_id": "NSE_TOTAL_MCAP_CR", "obs_date": fallback_date, "value": val, "base_year": "NA"}]


def _extract_public_mcap_archive(session: requests.Session, *, mode: str) -> list[ExtractorBundle]:
    """
    Fetch official NSE Total Market Cap (Rs Cr) from `MA{ddmmyy}.csv`.
      - `daily` mode: latest trading day (checks up to 5 recent weekdays).
      - `backfill` mode: ~250 recent trading days (~1Y daily) PLUS a 10-year month-end
        historical archive loop (Jan 2016 through the month prior to the recent window).
    """
    lookback = 250 if mode == "backfill" else 5
    recent_days = recent_weekdays(lookback)
    bundles: list[ExtractorBundle] = []
    seen_dates: set[dt.date] = set()

    for day in recent_days:
        ddmmyy = day.strftime("%d%m%y")
        url = NSE_MA_URL_TMPL.format(ddmmyy=ddmmyy)
        try:
            resp = session.get(url, timeout=NSE_ARCHIVE_TIMEOUT_SECONDS)
            if resp.status_code == 404:
                continue
            resp.raise_for_status()
            records = _parse_ma_mcap_csv(resp.content, fallback_date=day)
            if records:
                seen_dates.add(day)
                bundles.append(
                    {
                        "filename": f"MA{ddmmyy}.csv",
                        "raw_bytes": resp.content,
                        "native_freq": "D",
                        "records": records,
                        "source_url": url,
                    }
                )
                if mode == "daily":
                    break
        except requests.RequestException as exc:
            logger.warning("NSE MA mcap fetch failed for %s: %s", day.isoformat(), exc)
        time.sleep(ARCHIVE_POLITE_DELAY_SECONDS)

    if mode == "backfill" and recent_days:
        earliest_recent = min(recent_days)
        start_year = max(NSE_HISTORY_START_YEAR, dt.date.today().year - 10)
        hist_months = _historical_month_range(start_year, earliest_recent)
        hist_count = 0
        for yr, mo in hist_months:
            for day in _month_end_candidate_weekdays(yr, mo, limit=4):
                if day in seen_dates:
                    break
                ddmmyy = day.strftime("%d%m%y")
                url = NSE_MA_URL_TMPL.format(ddmmyy=ddmmyy)
                try:
                    resp = session.get(url, timeout=NSE_ARCHIVE_TIMEOUT_SECONDS)
                    time.sleep(ARCHIVE_POLITE_DELAY_SECONDS)
                    if resp.status_code == 404:
                        continue
                    resp.raise_for_status()
                    records = _parse_ma_mcap_csv(resp.content, fallback_date=day)
                    if records:
                        seen_dates.add(day)
                        bundles.append(
                            {
                                "filename": f"MA{ddmmyy}.csv",
                                "raw_bytes": resp.content,
                                "native_freq": "D",
                                "records": records,
                                "source_url": url,
                            }
                        )
                        hist_count += 1
                        break
                except requests.RequestException as exc:
                    logger.warning("NSE historical MA mcap fetch failed for %s: %s", day.isoformat(), exc)
                    time.sleep(ARCHIVE_POLITE_DELAY_SECONDS)
        logger.info("NSE historical MA mcap month-end archive captured %d/%d months", hist_count, len(hist_months))

    return bundles


def _extract_public_sast_promoter_buys(session: requests.Session, *, mode: str = "daily") -> ExtractorBundle:
    """
    Fetch official NSE SEBI SAST Regulation 29 corporate filings (`corporate-sast-reg29`)
    and aggregate monthly Promoter Buying Clusters:
      - `NSE_PROMOTER_BUY_CLUSTERS`: unique NSE-listed companies with promoter acquisitions in each month
      - `NSE_PROMOTER_BUY_FILINGS`: total promoter acquisition filings in each month
    """
    # Warm up NSE session cookies cleanly
    session.get("https://www.nseindia.com/", timeout=15)

    today = dt.date.today()
    n_chunks = 6 if mode == "backfill" else 1
    by_month_symbols: dict[dt.date, set[str]] = {}
    by_month_filings: dict[dt.date, int] = {}
    last_raw: bytes = b"{}"

    for chunk_idx in range(n_chunks):
        end_dt = today - dt.timedelta(days=30 * chunk_idx)
        start_dt = end_dt - dt.timedelta(days=29)
        params = {
            "index": "equities",
            "from_date": start_dt.strftime("%d-%m-%Y"),
            "to_date": end_dt.strftime("%d-%m-%Y"),
        }
        resp = fetch_with_retry(
            NSE_SAST_REG29_URL,
            params=params,
            headers={"Referer": "https://www.nseindia.com/companies-listing/corporate-filings-regulation-29"},
            session=session,
            timeout=25,
        )
        last_raw = resp.content
        payload = resp.json()
        rows = payload.get("data") or []
        for row in rows:
            if str(row.get("promoterType") or "").strip().upper() != "Y":
                continue
            acq_sale = str(row.get("acqSaleType") or "").strip().lower()
            if "acqui" not in acq_sale and "buy" not in acq_sale:
                continue
            sym = str(row.get("symbol") or "").strip().upper()
            if not sym:
                continue
            ts_str = str(row.get("timestamp") or "").split(" ")[0]
            obs_dt = _parse_nse_date(ts_str) or end_dt
            month_end = (
                dt.date(obs_dt.year, 12, 31)
                if obs_dt.month == 12
                else dt.date(obs_dt.year, obs_dt.month + 1, 1) - dt.timedelta(days=1)
            )
            by_month_symbols.setdefault(month_end, set()).add(sym)
            by_month_filings[month_end] = by_month_filings.get(month_end, 0) + 1
        if n_chunks > 1:
            time.sleep(POLITE_DELAY_SECONDS)

    records: list[ObservationRecord] = []
    for m_end in sorted(by_month_symbols.keys()):
        records.append(
            {
                "series_id": "NSE_PROMOTER_BUY_CLUSTERS",
                "obs_date": m_end,
                "value": float(len(by_month_symbols[m_end])),
                "base_year": "NA",
            }
        )
        records.append(
            {
                "series_id": "NSE_PROMOTER_BUY_FILINGS",
                "obs_date": m_end,
                "value": float(by_month_filings.get(m_end, 0)),
                "base_year": "NA",
            }
        )

    if not records:
        raise ValueError("NSE SAST Reg 29 API parsed zero promoter acquisition filings")

    latest_m = max(by_month_symbols.keys())
    logger.info(
        "NSE SAST Promoter Buy Clusters (%d months, latest=%s) -> %d unique cos",
        len(by_month_symbols),
        latest_m.isoformat(),
        len(by_month_symbols[latest_m]),
    )
    return {
        "filename": f"nse_sast_promoter_buys_{latest_m.isoformat()}.json",
        "raw_bytes": last_raw,
        "native_freq": "M",
        "records": records,
        "source_url": NSE_SAST_REG29_URL,
    }


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Run public NSE daily archives plus SAST Promoter Buy Clusters and optional internal NSE connector adapter."""
    bundles: list[ExtractorBundle] = []
    session = build_session()
    try:
        bundles.append(_extract_public_fiidii(session))
        bundles.append(_extract_public_block_deals(session))
        bundles.append(_extract_public_all_indices(session))
        bundles.append(_extract_public_market_cap(session))
        try:
            bundles.append(_extract_public_sast_promoter_buys(session, mode=mode))
        except Exception as exc:
            logger.error("nse_connector sub-feed FAILED [SAST Promoter Buy Clusters]: %s", exc)
        bundles.extend(_extract_public_mcap_archive(session, mode=mode))
        bundles.extend(_extract_public_index_archive(session, mode=mode))
        bundles.extend(_extract_public_fo_participant_oi(session, mode=mode))
        bundles.extend(_extract_public_mtf(session, mode=mode))
    finally:
        session.close()

    internal_adapter = InternalNSEConnectorAdapter()
    bundles.extend(internal_adapter.fetch_bundles(mode=mode))

    logger.info("NSE connector total bundles=%d", len(bundles))
    return bundles
