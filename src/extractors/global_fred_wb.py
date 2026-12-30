"""
India Macro Pulse — Wave 1 Extractor: Global FRED CSVs + World Bank Commodity Pink Sheet
Primary Sources:
  1. Federal Reserve Economic Data (FRED, St. Louis Fed) — Direct public CSV downloads
     - DFII10 (US 10Y TIPS Real Yield, D)
     - DTWEXBGS (Nominal Broad US Dollar Index / DXY proxy, D)
     - BAMLH0A0HYM2 (ICE BofA US High Yield OAS, D)
     - NFCI (Chicago Fed National Financial Conditions Index, W)
     - DCOILBRENTEU (Brent Crude Oil Spot, D)
     - DEXINUS (USD/INR Spot Exchange Rate, D)
     - DEXCHUS (USD/CNY Spot Exchange Rate, D)
     - DGS10 (US 10Y Treasury Constant Maturity Yield, D — input for FX-hedged carry)
  2. World Bank Commodity Markets Outlook ("The Pink Sheet") — Monthly Historical Excel
     - Monthly commodity prices (Brent, Gold, Copper, Aluminum, Iron ore, Coal, LNG)
     - Monthly commodity price indices (Energy, Non-energy, Agriculture, Food, Metals & Minerals)
"""

from __future__ import annotations

import csv
import datetime as dt
import io
import logging
import re
from typing import Any

import openpyxl

from src.extractors.base import (
    ExtractorBundle,
    ObservationRecord,
    PartialExtractionError,
    build_session,
    fetch_fred_observations,
    fetch_with_retry,
)

logger = logging.getLogger(__name__)

FRED_CSV_URL = "https://fred.stlouisfed.org/graph/fredgraph.csv"
WB_COMMODITY_PAGE_URL = "https://www.worldbank.org/en/research/commodity-markets"
WB_FALLBACK_XLSX_URL = (
    "https://thedocs.worldbank.org/en/doc/"
    "74e8be41ceb20fa0da750cda2f6b9e4e-0050012026/related/CMO-Historical-Data-Monthly.xlsx"
)

# (fred_id, canonical_series_id, native_freq)
FRED_SERIES: tuple[tuple[str, str, str], ...] = (
    # Global macro & market plumbing
    ("DFII10", "FRED_DFII10", "D"),
    ("DTWEXBGS", "FRED_DTWEXBGS", "D"),
    ("BAMLH0A0HYM2", "FRED_BAMLH0A0HYM2", "D"),
    ("NFCI", "FRED_NFCI", "W"),
    ("DCOILBRENTEU", "FRED_DCOILBRENTEU", "D"),
    ("DEXINUS", "FRED_DEXINUS", "D"),
    ("DEXCHUS", "FRED_DEXCHUS", "D"),
    ("DGS10", "FRED_DGS10", "D"),
    # Official IMF / OECD / BIS India 2000-2026 historical macro regime series
    ("INDGDPNQDSMEI", "FRED_INDIA_GDP_NOM_Q", "Q"),
    ("INDPROINDMISMEI", "FRED_INDIA_IIP_M", "M"),
    ("INDCPIALLMINMEI", "FRED_INDIA_CPI_M", "M"),
    ("MANMM101INM189S", "FRED_INDIA_M1_M", "M"),
    ("IRSTCI01INM156N", "FRED_INDIA_CALL_RATE_M", "M"),
    ("TRESEGINM052N", "FRED_INDIA_FX_RES_M", "M"),
    ("RBINBIS", "FRED_INDIA_REER_M", "M"),
    ("XTEXVA01INM667S", "FRED_INDIA_EXPORTS_M", "M"),
    ("XTIMVA01INM667S", "FRED_INDIA_IMPORTS_M", "M"),
    ("QINPAM770A", "FRED_INDIA_PRIV_CREDIT_GDP_Q", "Q"),
    ("INDB6BLTT02STSAQ", "FRED_INDIA_CAD_PCT_GDP_Q", "Q"),
    ("QINN628BIS", "FRED_INDIA_HPI_NOM_Q", "Q"),
    # Global Macro Releases, FX & Yields (2000-2026)
    ("PAYEMS", "FRED_US_NONFARM_PAYROLLS", "M"),
    ("ICSA", "FRED_US_INITIAL_CLAIMS", "W"),
    ("INDPRO", "FRED_US_INDPRO", "M"),
    ("DEXUSEU", "FRED_EURUSD", "D"),
    ("DEXJPUS", "FRED_USDJPY", "D"),
    ("IRLTLT01EZM156N", "FRED_EU_10Y_YIELD", "M"),
)

# Canonical World Bank series mapped by case-insensitive substring match on column header
WB_PRICE_TARGETS: dict[str, str] = {
    "crude oil, brent": "WB_CMO_BRENT_USD",
    "crude oil, average": "WB_CMO_CRUDE_AVG_USD",
    "gold": "WB_CMO_GOLD_USD",
    "aluminum": "WB_CMO_ALUMINUM_USD",
    "copper": "WB_CMO_COPPER_USD",
    "iron ore": "WB_CMO_IRON_ORE_USD",
    "coal, australian": "WB_CMO_COAL_AUS_USD",
    "natural gas, us": "WB_CMO_NATGAS_US_USD",
}

WB_INDEX_TARGETS: dict[str, str] = {
    "energy": "WB_CMO_IDX_ENERGY",
    "non-energy": "WB_CMO_IDX_NON_ENERGY",
    "agriculture": "WB_CMO_IDX_AGRICULTURE",
    "food": "WB_CMO_IDX_FOOD",
    "metals and minerals": "WB_CMO_IDX_METALS",
    "metals & minerals": "WB_CMO_IDX_METALS",
    "fertilizers": "WB_CMO_IDX_FERTILIZERS",
}

_PERIOD_RE = re.compile(r"^(\d{4})M(\d{2})$")


def _parse_fred_csv(raw_bytes: bytes, series_id: str) -> list[ObservationRecord]:
    text = raw_bytes.decode("utf-8", errors="replace")
    reader = csv.reader(io.StringIO(text))
    header = next(reader, None)
    if not header or len(header) < 2:
        raise ValueError(f"Unexpected FRED CSV header for {series_id}: {header!r}")

    records: list[ObservationRecord] = []
    for row in reader:
        if len(row) < 2:
            continue
        date_str = row[0].strip()
        val_str = row[1].strip()
        if not date_str or not val_str or val_str == ".":
            continue
        try:
            obs_date = dt.date.fromisoformat(date_str)
            val = float(val_str)
        except ValueError:
            continue
        records.append(
            {
                "series_id": series_id,
                "obs_date": obs_date,
                "value": val,
                "base_year": "NA",
            }
        )
    if not records:
        raise ValueError(f"FRED CSV for {series_id} contained zero valid observations")
    return records


def _discover_wb_xlsx_url(session: Any) -> str:
    try:
        resp = fetch_with_retry(WB_COMMODITY_PAGE_URL, session=session, timeout=25)
        matches = re.findall(
            r'https?://[^\s"\'<>]+CMO-Historical-Data-Monthly\.xlsx[^\s"\'<>]*',
            resp.text,
            flags=re.IGNORECASE,
        )
        if matches:
            return matches[0]
    except Exception as exc:
        logger.warning("World Bank page discovery failed (%s); falling back to known URL", exc)
    return WB_FALLBACK_XLSX_URL


def _month_end_date(year: int, month: int) -> dt.date:
    if month == 12:
        return dt.date(year, 12, 31)
    return dt.date(year, month + 1, 1) - dt.timedelta(days=1)


def _clean_header(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val).replace("*", "").strip()).lower()


def _parse_wb_sheet(
    ws: Any,
    targets: dict[str, str],
    *,
    header_scan_rows: int = 12,
    base_year: str = "2010",
) -> list[ObservationRecord]:
    rows = list(ws.iter_rows(values_only=True))
    col_map: dict[int, str] = {}
    data_start_idx: int | None = None

    for r_idx, row in enumerate(rows[:header_scan_rows]):
        first_cell = str(row[0]).strip() if row and row[0] is not None else ""
        if _PERIOD_RE.match(first_cell):
            data_start_idx = r_idx
            break
        for c_idx, cell in enumerate(row):
            if c_idx == 0 or cell is None:
                continue
            label = _clean_header(cell)
            for pattern, series_id in targets.items():
                if pattern == label or (pattern in label and c_idx not in col_map):
                    if series_id not in col_map.values():
                        col_map[c_idx] = series_id

    if data_start_idx is None:
        for r_idx, row in enumerate(rows):
            first_cell = str(row[0]).strip() if row and row[0] is not None else ""
            if _PERIOD_RE.match(first_cell):
                data_start_idx = r_idx
                break

    if data_start_idx is None or not col_map:
        return []

    records: list[ObservationRecord] = []
    for row in rows[data_start_idx:]:
        if not row or row[0] is None:
            continue
        m = _PERIOD_RE.match(str(row[0]).strip())
        if not m:
            continue
        obs_date = _month_end_date(int(m.group(1)), int(m.group(2)))
        for c_idx, series_id in col_map.items():
            if c_idx >= len(row):
                continue
            raw_val = row[c_idx]
            if raw_val is None or isinstance(raw_val, str) and not raw_val.strip():
                continue
            try:
                val = float(raw_val)
            except (TypeError, ValueError):
                continue
            records.append(
                {
                    "series_id": series_id,
                    "obs_date": obs_date,
                    "value": val,
                    "base_year": base_year,
                }
            )
    return records


def _parse_wb_workbook(raw_bytes: bytes) -> list[ObservationRecord]:
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    try:
        records: list[ObservationRecord] = []
        if "Monthly Prices" in wb.sheetnames:
            records.extend(
                _parse_wb_sheet(wb["Monthly Prices"], WB_PRICE_TARGETS, base_year="NA")
            )
        if "Monthly Indices" in wb.sheetnames:
            records.extend(
                _parse_wb_sheet(wb["Monthly Indices"], WB_INDEX_TARGETS, base_year="2010")
            )
    finally:
        wb.close()

    if not records:
        raise ValueError("World Bank Pink Sheet workbook parsed zero valid observations")
    return records


WB_EM_MACRO_URL = (
    "https://api.worldbank.org/v2/country/IND;CHN;BRA;IDN;MEX/indicator/NY.GDP.MKTP.KD.ZG"
    "?format=json&date=2000:2026&per_page=500"
)


def _extract_wb_em_macro(session: Any) -> ExtractorBundle:
    """Fetch 2000-2025 EM-5 (India, China, Brazil, Indonesia, Mexico) Real GDP Growth via World Bank API."""
    resp = fetch_with_retry(WB_EM_MACRO_URL, session=session, timeout=30)
    payload = resp.json()
    rows = payload[1] if isinstance(payload, list) and len(payload) > 1 and isinstance(payload[1], list) else []
    by_year: dict[int, list[float]] = {}
    for row in rows:
        yr_str = str(row.get("date") or "")
        val = row.get("value")
        if yr_str.isdigit() and val is not None:
            by_year.setdefault(int(yr_str), []).append(float(val))
    records: list[ObservationRecord] = [
        {
            "series_id": "WB_EM_GDP_GROWTH_AVG",
            "obs_date": dt.date(yr, 12, 31),
            "value": round(sum(vals) / len(vals), 2),
            "base_year": "NA",
        }
        for yr, vals in sorted(by_year.items())
        if vals
    ]
    if not records:
        raise ValueError("World Bank EM Macro Tracker API returned zero observations")
    logger.info("World Bank EM-5 GDP Growth -> %d annual rows", len(records))
    return {
        "filename": "wb_em5_gdp_growth.json",
        "raw_bytes": resp.content,
        "native_freq": "A",
        "records": records,
        "source_url": WB_EM_MACRO_URL,
    }


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """
    Fetch full-history FRED series (via FRED_API_KEY REST API when configured, else CSV)
    and World Bank Commodity Pink Sheet Excel.
    Sub-feeds are isolated so a FRED cloud-IP timeout never blocks World Bank Pink Sheet.
    """
    bundles: list[ExtractorBundle] = []
    failures: list[str] = []

    # FRED works most reliably with a clean non-browser User-Agent header
    fred_session = build_session({"User-Agent": "IndiaMacroPulse/0.1 (Python requests)"})
    try:
        for fred_id, series_id, freq in FRED_SERIES:
            try:
                raw_bytes, pairs, src_url = fetch_fred_observations(
                    fred_id, session=fred_session, timeout=40
                )
                records: list[ObservationRecord] = [
                    {
                        "series_id": series_id,
                        "obs_date": obs_d,
                        "value": val,
                        "base_year": "NA",
                    }
                    for obs_d, val in pairs
                ]
                if not records:
                    raise ValueError(f"FRED series {fred_id} returned zero valid observations")
                ext = "json" if raw_bytes.lstrip().startswith(b"{") else "csv"
                bundles.append(
                    {
                        "filename": f"fred_{fred_id}.{ext}",
                        "raw_bytes": raw_bytes,
                        "native_freq": freq,
                        "records": records,
                        "source_url": src_url,
                    }
                )
                logger.info("FRED %s -> %d rows", fred_id, len(records))
            except Exception as exc:
                logger.error("global_fred_wb sub-feed FAILED [FRED %s]: %s", fred_id, exc)
                failures.append(f"FRED {fred_id}: {exc}")
    finally:
        fred_session.close()

    wb_session = build_session()
    try:
        try:
            wb_url = _discover_wb_xlsx_url(wb_session)
            resp = fetch_with_retry(wb_url, session=wb_session, timeout=60)
            wb_records = _parse_wb_workbook(resp.content)
            bundles.append(
                {
                    "filename": "wb_cmo_historical_monthly.xlsx",
                    "raw_bytes": resp.content,
                    "native_freq": "M",
                    "records": wb_records,
                    "source_url": wb_url,
                }
            )
            logger.info("World Bank Pink Sheet -> %d rows", len(wb_records))
        except Exception as exc:
            logger.error("global_fred_wb sub-feed FAILED [World Bank Pink Sheet]: %s", exc)
            failures.append(f"World Bank Pink Sheet: {exc}")
        try:
            bundles.append(_extract_wb_em_macro(wb_session))
        except Exception as exc:
            logger.error("global_fred_wb sub-feed FAILED [World Bank EM Macro]: %s", exc)
            failures.append(f"World Bank EM Macro: {exc}")
    finally:
        wb_session.close()

    if failures:
        msg = f"global_fred_wb failed on {len(failures)} feed(s): " + " | ".join(failures[:4])
        if bundles:
            raise PartialExtractionError(msg, bundles=bundles)
        raise RuntimeError(msg)

    return bundles
