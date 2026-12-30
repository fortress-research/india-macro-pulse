"""
India Macro Pulse — Two-Tier Static JSON Exporter
Exports live DuckDB Gold indicators, macro synthesis composites, pipeline_runs health,
and config/house_views.yaml commentary into:
  - dist/data/landing.json (Tier 1: Verdict, Ticker, 10 KPIs, 9 Domains x 3 Picks, Synthesis,
    Inflections, Sectors, Themes, Risks, Data Health, House Views)
  - dist/data/domains/domain_1.json ... domain_9.json (Tier 2: Lazy-loaded full 94-indicator
    historical revised + optional first-print series)

Zero synthetic data. Strictly sanitized against NaN / Infinity (allow_nan=False).
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import logging
import math
from pathlib import Path
from typing import Any

import yaml

from src.extractors.fiscal_cga_gst import CGA_SECTOR_MINISTRIES
from src.storage.duckdb_store import MacroStore
from src.transforms.composites import (
    _load_latest_gold,
    compute_12_inflection_monitors,
    compute_cycle_probabilities,
    compute_oaktree_temperature,
    compute_regime_quadrant,
    compute_risk_watchlist,
)

logger = logging.getLogger(__name__)
IST = dt.timezone(dt.timedelta(hours=5, minutes=30))

DEFAULT_HOUSE_VIEWS_PATH = Path("config/house_views.yaml")
DEFAULT_OUT_DIR = Path("dist/data")

# Unit & formatting hints for clean institutional display (value_latest & delta_3m)
# Format tuple: (unit_type, decimals)
# unit_type: 'pct' | 'bps' | 'x' | 'inr_bbl' | 'inr_cr' | 'inr_lcr' | 'num' | 'fx'
UNIT_HINTS: dict[str, tuple[str, int]] = {
    "D1_01_GDP_GVA_DEFLATOR": ("pct", 2),
    "D1_02_CORE_HEAVY_CAPEX": ("pct", 2),
    "D1_03_IIP_USE_BASED": ("pct", 2),
    "D1_04_CAP_UTIL_OBICUS_PMI": ("pct", 1),
    "D1_05_POWER_PEAK_MET": ("num", 0),
    "D1_06_AUTO_CV_TRACTOR": ("pct", 1),
    "D1_07_FREIGHT_PULSE": ("num", 1),
    "D1_10_FORMAL_HIRING": ("pct", 1),
    "D2_01_VAHAN_RETAIL_AUTO": ("num", 0),
    "D2_02_RURAL_WAGES_MGNREGA": ("pct", 2),
    "D2_04_DIGITAL_DISCRETIONARY": ("inr_cr", 0),
    "D2_06_HOUSING_CYCLE": ("pct", 2),
    "D2_07_DISCRETIONARY_SERVICES": ("num", 2),
    "D2_08_RESERVOIR_KHARIF": ("pct", 1),
    "D3_01_CPI_HEADLINE_CORE": ("pct", 2),
    "D3_02_DAILY_FOOD_RETAIL": ("pct", 1),
    "D3_04_WPI_MFG_VS_CORE_CPI": ("bps", 0),
    "D3_06_ADMIN_ENERGY_PASSTHROUGH": ("pct", 1),
    "D3_07_DOMESTIC_IND_INPUTS": ("pct", 2),
    "D3_08_CPI_IW_AL_VS_URBAN": ("pct", 2),
    "D3_09_IMPORTED_INFLATION": ("pct", 2),
    "D3_10_FCI_FOODGRAIN_STOCKS": ("num", 1),
    "D4_01_REAL_POLICY_RATE": ("pct", 2),
    "D4_02_DURABLE_LIQUIDITY_NDTL": ("pct", 2),
    "D4_03_MONEY_SUPPLY_M0_M1_M2": ("pct", 2),
    "D4_04_GSEC_CURVE_SLOPE": ("pct", 2),
    "D4_06_WACR_TREPS_CORRIDOR": ("bps", 0),
    "D4_09_FX_HEDGED_CARRY": ("bps", 0),
    "D5_01_SCB_CREDIT_DEPOSIT_CD": ("pct", 2),
    "D5_02_SECTORAL_CREDIT_REAL_MFG": ("pct", 2),
    "D5_05_CORP_BOND_SPREADS": ("inr_cr", 0),
    "D6_01_CENTRAL_CAPEX_IEBR": ("pct", 1),
    "D6_03_FISCAL_DEFICIT_CAPEX_REVEX": ("pct", 1),
    "D6_06_NET_DOMESTIC_GST_STATE": ("inr_cr", 0),
    "D6_09_SDL_GSEC_SPREAD": ("bps", 1),
    "D7_03_EXTERNAL_SOLVENCY_COMPOSITE": ("num", 0),
    "D7_05_REER_NEER_CNYINR": ("fx", 2),
    "D7_06_INDIAN_CRUDE_INR": ("usd_bbl", 2),
    "D7_08_CHINA_DUMPING_DGTR": ("pct", 2),
    "D8_01_FPI_FLOWS_SECTOR_WT": ("inr_cr", 1),
    "D8_03_GLOBAL_RISK_APPETITE": ("pct", 2),
    "D8_04_DAILY_DII_MF_INS": ("inr_cr", 1),
    "D8_07_MF_CASH_SMID_CROWDING": ("pct", 2),
    "D8_08_NET_SECONDARY_BID": ("inr_cr", 1),
    "D8_09_RETAIL_LEVERAGE_MTF_FO": ("inr_cr", 0),
    "D8_10_DEMAT_ADDITIONS": ("num", 1),
    "D9_01_N500_CORE_EARNINGS": ("inr_cr", 0),
    "D9_06_BYEY_PB_IMPLIED_ROE": ("x", 2),
    "D9_07_VALUATION_BREADTH": ("x", 2),
    "D9_09_PROMOTER_BUY_CLUSTERS": ("num", 0),
    "D9_11_CAPE_SHILLER_PE": ("x", 2),
    "D9_12_BUFFET_MCAP_GDP": ("pct", 1),
    "D9_13_NIFTY_FWD_PE_1Y": ("x", 2),
    "D9_14_BYEY_SPREAD": ("bps", 0),
}

# Domain ordering and short labels (exact match to dim_series.domain)
DOMAIN_META: list[dict[str, Any]] = [
    {"num": 1, "slug": "domain_1", "domain": "1. Growth, Activity & Capex", "short": "Growth & Capex"},
    {"num": 2, "slug": "domain_2", "domain": "2. Consumption & Household", "short": "Consumption & Household"},
    {"num": 3, "slug": "domain_3", "domain": "3. Inflation & Prices", "short": "Inflation & Prices"},
    {"num": 4, "slug": "domain_4", "domain": "4. Monetary Policy, Liquidity & Rates", "short": "Monetary & Liquidity"},
    {"num": 5, "slug": "domain_5", "domain": "5. Banking & Credit Cycle", "short": "Banking & Credit"},
    {"num": 6, "slug": "domain_6", "domain": "6. Fiscal & Government", "short": "Fiscal & Govt"},
    {"num": 7, "slug": "domain_7", "domain": "7. External Sector & Currency", "short": "External & FX"},
    {"num": 8, "slug": "domain_8", "domain": "8. Capital Flows & Market Plumbing", "short": "Flows & Plumbing"},
    {"num": 9, "slug": "domain_9", "domain": "9. Corporate Fundamentals & Valuation", "short": "Corp. & Valuation"},
]

# 10 Landing Page KPIs directly from docs/finallist.xlsx rows 98-107
LANDING_KPI_SPECS: list[dict[str, Any]] = [
    {"kpi_id": "kpi_01", "label": "Nifty Forward PE (1Y)", "primary_id": "D9_13_NIFTY_FWD_PE_1Y", "secondary_id": None},
    {"kpi_id": "kpi_02", "label": "CAPE Ratio (Shiller P/E)", "primary_id": "D9_11_CAPE_SHILLER_PE", "secondary_id": None},
    {"kpi_id": "kpi_03", "label": "Buffet Indicator (Mcap/GDP)", "primary_id": "D9_12_BUFFET_MCAP_GDP", "secondary_id": None},
    {"kpi_id": "kpi_04", "label": "BY − EY Spread", "primary_id": "D9_14_BYEY_SPREAD", "secondary_id": None},
    {"kpi_id": "kpi_05", "label": "FII & DII Flows", "primary_id": "D8_01_FPI_FLOWS_SECTOR_WT", "secondary_id": "D8_04_DAILY_DII_MF_INS"},
    {"kpi_id": "kpi_06", "label": "Indian Basket Crude (USD)", "primary_id": "D7_06_INDIAN_CRUDE_INR", "secondary_id": None},
    {"kpi_id": "kpi_07", "label": "CPI & WPI", "primary_id": "D3_01_CPI_HEADLINE_CORE", "secondary_id": "D3_04_WPI_MFG_VS_CORE_CPI"},
    {"kpi_id": "kpi_08", "label": "Capacity Util. / PMI", "primary_id": "D1_04_CAP_UTIL_OBICUS_PMI", "secondary_id": None},
    {"kpi_id": "kpi_09", "label": "IIP (Use-Based)", "primary_id": "D1_03_IIP_USE_BASED", "secondary_id": None},
    {"kpi_id": "kpi_10", "label": "Money Supply (M0/M1/M2)", "primary_id": "D4_03_MONEY_SUPPLY_M0_M1_M2", "secondary_id": None},
]

# 6-tile persistent macro ticker strip
TICKER_SPECS: list[tuple[str, str]] = [
    ("Real Policy Rate", "D4_01_REAL_POLICY_RATE"),
    ("Headline CPI", "D3_01_CPI_HEADLINE_CORE"),
    ("10Y G-Sec Yield", "D4_04_GSEC_CURVE_SLOPE"),
    ("CNY / INR FX", "D7_05_REER_NEER_CNYINR"),
    ("Indian Crude (USD)", "D7_06_INDIAN_CRUDE_INR"),
    ("Durable Liquidity", "D4_02_DURABLE_LIQUIDITY_NDTL"),
]

# Mapping each house_views sector to real Gold indicators (zero synthetic charts)
SECTOR_INDICATOR_MAP: dict[str, list[str]] = {
    "banks": [
        "D5_01_SCB_CREDIT_DEPOSIT_CD",
        "D5_02_SECTORAL_CREDIT_REAL_MFG",
        "D4_02_DURABLE_LIQUIDITY_NDTL",
        "D4_01_REAL_POLICY_RATE",
        "D8_01_FPI_FLOWS_SECTOR_WT",
        "D9_06_BYEY_PB_IMPLIED_ROE",
    ],
    "capgoods": [
        "D6_01_CENTRAL_CAPEX_IEBR",
        "D1_02_CORE_HEAVY_CAPEX",
        "D1_03_IIP_USE_BASED",
        "D1_04_CAP_UTIL_OBICUS_PMI",
        "D1_07_FREIGHT_PULSE",
        "D9_07_VALUATION_BREADTH",
    ],
    "autos": [
        "D2_01_VAHAN_RETAIL_AUTO",
        "D2_02_RURAL_WAGES_MGNREGA",
        "D1_07_FREIGHT_PULSE",
        "D7_06_INDIAN_CRUDE_INR",
        "D3_01_CPI_HEADLINE_CORE",
        "D9_07_VALUATION_BREADTH",
    ],
    "fmcg": [
        "D2_02_RURAL_WAGES_MGNREGA",
        "D3_01_CPI_HEADLINE_CORE",
        "D3_02_DAILY_FOOD_RETAIL",
        "D3_04_WPI_MFG_VS_CORE_CPI",
        "D2_04_DIGITAL_DISCRETIONARY",
        "D9_11_CAPE_SHILLER_PE",
    ],
    "it": [
        "D8_03_GLOBAL_RISK_APPETITE",
        "D7_05_REER_NEER_CNYINR",
        "D4_09_FX_HEDGED_CARRY",
        "D8_01_FPI_FLOWS_SECTOR_WT",
        "D9_01_N500_CORE_EARNINGS",
        "D9_07_VALUATION_BREADTH",
    ],
    "amcs": [
        "D8_04_DAILY_DII_MF_INS",
        "D8_08_NET_SECONDARY_BID",
        "D8_01_FPI_FLOWS_SECTOR_WT",
        "D2_04_DIGITAL_DISCRETIONARY",
        "D9_12_BUFFET_MCAP_GDP",
        "D9_11_CAPE_SHILLER_PE",
    ],
    "realty": [
        "D4_01_REAL_POLICY_RATE",
        "D4_04_GSEC_CURVE_SLOPE",
        "D5_01_SCB_CREDIT_DEPOSIT_CD",
        "D5_02_SECTORAL_CREDIT_REAL_MFG",
        "D6_03_FISCAL_DEFICIT_CAPEX_REVEX",
        "D9_06_BYEY_PB_IMPLIED_ROE",
    ],
    "pharma": [
        "D3_04_WPI_MFG_VS_CORE_CPI",
        "D3_07_DOMESTIC_IND_INPUTS",
        "D7_05_REER_NEER_CNYINR",
        "D8_03_GLOBAL_RISK_APPETITE",
        "D9_01_N500_CORE_EARNINGS",
        "D9_14_BYEY_SPREAD",
    ],
}

# Structural themes wired to live Gold indicators
THEME_SPECS: list[dict[str, Any]] = [
    {
        "id": "fin",
        "name": "Financialisation of savings",
        "beneficiaries": [["AMCs / Cap Mkts", "amcs"], ["Banks / NBFCs", "banks"]],
        "losers": ["Physical gold"],
        "indicator_ids": ["D8_04_DAILY_DII_MF_INS", "D8_08_NET_SECONDARY_BID", "D2_04_DIGITAL_DISCRETIONARY"],
        "trend_id": "D2_04_DIGITAL_DISCRETIONARY",
    },
    {
        "id": "mfg",
        "name": "Manufacturing & PLI",
        "beneficiaries": [["Cap Goods / Infra", "capgoods"], ["Pharma / Healthcare", "pharma"]],
        "losers": ["Import traders"],
        "indicator_ids": ["D1_03_IIP_USE_BASED", "D1_04_CAP_UTIL_OBICUS_PMI", "D3_04_WPI_MFG_VS_CORE_CPI"],
        "trend_id": "D1_03_IIP_USE_BASED",
    },
    {
        "id": "infra",
        "name": "Infrastructure capex cycle",
        "beneficiaries": [["Cap Goods / Infra", "capgoods"]],
        "losers": ["Rate-sensitive levered"],
        "indicator_ids": ["D6_01_CENTRAL_CAPEX_IEBR", "D1_02_CORE_HEAVY_CAPEX", "D1_07_FREIGHT_PULSE"],
        "trend_id": "D1_07_FREIGHT_PULSE",
    },
    {
        "id": "prem",
        "name": "Consumption & Premiumisation",
        "beneficiaries": [["Autos", "autos"], ["Real Estate", "realty"]],
        "losers": ["Mass staples"],
        "indicator_ids": ["D2_04_DIGITAL_DISCRETIONARY", "D2_02_RURAL_WAGES_MGNREGA", "D2_01_VAHAN_RETAIL_AUTO"],
        "trend_id": "D2_04_DIGITAL_DISCRETIONARY",
    },
    {
        "id": "energy",
        "name": "Energy & Crude Sensitivity",
        "beneficiaries": [["Cap Goods / Infra", "capgoods"], ["Autos", "autos"]],
        "losers": ["High-crude-beta converters"],
        "indicator_ids": ["D7_06_INDIAN_CRUDE_INR", "D3_07_DOMESTIC_IND_INPUTS", "D3_09_IMPORTED_INFLATION"],
        "trend_id": "D7_06_INDIAN_CRUDE_INR",
    },
    {
        "id": "form",
        "name": "Formalisation & Tax Buoyancy",
        "beneficiaries": [["Banks / NBFCs", "banks"], ["IT Services", "it"]],
        "losers": ["Unorganised SMEs"],
        "indicator_ids": ["D6_06_NET_DOMESTIC_GST_STATE", "D6_03_FISCAL_DEFICIT_CAPEX_REVEX", "D1_01_GDP_GVA_DEFLATOR"],
        "trend_id": "D6_06_NET_DOMESTIC_GST_STATE",
    },
    {
        "id": "credit",
        "name": "Credit-to-GDP & Liquidity Cycle",
        "beneficiaries": [["Banks / NBFCs", "banks"]],
        "losers": ["Wholesale-funded NBFCs"],
        "indicator_ids": ["D5_01_SCB_CREDIT_DEPOSIT_CD", "D4_02_DURABLE_LIQUIDITY_NDTL", "D4_01_REAL_POLICY_RATE"],
        "trend_id": "D4_01_REAL_POLICY_RATE",
    },
    {
        "id": "global",
        "name": "Global Rates & External Buffer",
        "beneficiaries": [["IT Services", "it"], ["Pharma / Healthcare", "pharma"]],
        "losers": ["High-duration growth"],
        "indicator_ids": ["D8_03_GLOBAL_RISK_APPETITE", "D7_05_REER_NEER_CNYINR", "D7_03_EXTERNAL_SOLVENCY_COMPOSITE"],
        "trend_id": "D8_03_GLOBAL_RISK_APPETITE",
    },
]


def _clean_float(val: Any) -> float | None:
    if val is None:
        return None
    try:
        f = float(val)
    except (TypeError, ValueError):
        return None
    return f if math.isfinite(f) else None


def _sanitize(obj: Any) -> Any:
    """Recursively scrub NaN/Infinity and convert date/datetime objects to ISO strings."""
    if obj is None or isinstance(obj, (bool, int, str)):
        return obj
    if isinstance(obj, float):
        return obj if math.isfinite(obj) else None
    if isinstance(obj, (dt.date, dt.datetime)):
        return obj.isoformat()
    if isinstance(obj, dict):
        return {str(k): _sanitize(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [_sanitize(v) for v in obj]
    return str(obj)


def _format_value(ind_id: str, val: float | None) -> str:
    if val is None or not math.isfinite(val):
        return "—"
    unit_type, dec = UNIT_HINTS.get(ind_id, ("num", 2))
    if unit_type == "pct":
        return f"{val:.{dec}f}%"
    if unit_type == "bps":
        return f"{val:+.{dec}f} bps"
    if unit_type == "x":
        return f"{val:.{dec}f}x"
    if unit_type == "usd_bbl":
        return f"${val:,.{dec}f}/bbl"
    if unit_type == "inr_bbl":
        return f"₹{val:,.{dec}f}/bbl"
    if unit_type == "inr_cr":
        av = abs(val)
        if av >= 1e9:
            return f"₹{val / 1e7:,.1f} Cr"
        if av >= 1e5:
            return f"₹{val / 1e5:,.2f}L Cr"
        if av >= 1e3:
            return f"₹{val / 1e3:,.1f}k Cr"
        return f"₹{val:,.{dec}f} Cr"
    if unit_type == "fx":
        return f"{val:.{dec}f}"
    if abs(val) >= 1e6:
        return f"{val / 1e6:,.2f}M"
    return f"{val:,.{dec}f}"


def _format_delta(ind_id: str, delta: float | None) -> str:
    if delta is None or not math.isfinite(delta):
        return "—"
    unit_type, dec = UNIT_HINTS.get(ind_id, ("num", 2))
    sign = "+" if delta > 0 else ""
    if unit_type == "pct":
        return f"{sign}{delta:.{dec}f} pp"
    if unit_type == "bps":
        return f"{sign}{delta:.{dec}f} bps"
    if unit_type == "x":
        return f"{sign}{delta:.{dec}f}x"
    if unit_type == "usd_bbl":
        return f"{'-' if delta < 0 else ('+' if delta > 0 else '')}${abs(delta):,.{dec}f}"
    if unit_type == "inr_bbl":
        return f"{sign}₹{delta:,.0f}"
    if unit_type == "inr_cr":
        av = abs(delta)
        if av >= 1e9:
            return f"{sign}₹{delta / 1e7:,.1f} Cr"
        if av >= 1e5:
            return f"{sign}₹{delta / 1e5:,.2f}L Cr"
        if av >= 1e3:
            return f"{sign}₹{delta / 1e3:,.1f}k Cr"
        return f"{sign}₹{delta:,.1f} Cr"
    return f"{sign}{delta:,.{dec}f}"


def _short_date(iso_date: str | None) -> str:
    if not iso_date:
        return "—"
    try:
        d = dt.date.fromisoformat(str(iso_date)[:10])
        return d.strftime("%d %b %y")
    except ValueError:
        return str(iso_date)


def _load_house_views(path: Path) -> dict[str, Any]:
    if not path.exists():
        return {}
    with path.open("r", encoding="utf-8") as fh:
        return yaml.safe_load(fh) or {}


def _load_pipeline_health(store: MacroStore) -> list[dict[str, Any]]:
    rows = store.con.execute(
        """
        SELECT
            module_name,
            status,
            run_timestamp,
            rows_inserted,
            revisions_detected,
            COALESCE(revision_summary, '') AS revision_summary,
            COALESCE(error_message, '') AS error_message
        FROM pipeline_runs
        QUALIFY ROW_NUMBER() OVER (PARTITION BY module_name ORDER BY run_timestamp DESC) = 1
        ORDER BY module_name
        """
    ).fetchall()
    health: list[dict[str, Any]] = []
    for r in rows:
        ts = r[2]
        if isinstance(ts, dt.datetime):
            ts_ist = ts.replace(tzinfo=dt.UTC).astimezone(IST) if ts.tzinfo is None else ts.astimezone(IST)
            ts_str = ts_ist.strftime("%d %b %y · %H:%M IST")
        else:
            ts_str = str(ts) if ts else "—"
        health.append(
            {
                "module_name": r[0],
                "status": r[1],
                "last_run_ist": ts_str,
                "rows_inserted": int(r[3] or 0),
                "revisions_detected": int(r[4] or 0),
                "revision_summary": r[5] or "None",
                "error_message": r[6] or "",
            }
        )
    return health


def _load_dim_series(store: MacroStore) -> list[dict[str, Any]]:
    rows = store.con.execute(
        """
        SELECT
            indicator_id, domain, display_name, extractor_module, primary_source,
            source_format, native_freq, release_schedule, difficulty_rating,
            unit, expected_lag_days, polarity, is_landing_3, is_landing_kpi
        FROM dim_series
        ORDER BY domain, indicator_id
        """
    ).fetchall()
    cols = [
        "indicator_id", "domain", "display_name", "extractor_module", "primary_source",
        "source_format", "native_freq", "release_schedule", "difficulty_rating",
        "unit", "expected_lag_days", "polarity", "is_landing_3", "is_landing_kpi",
    ]
    return [dict(zip(cols, r)) for r in rows]


def _load_sectoral_budget_utilisation(store: MacroStore) -> dict[str, Any]:
    """
    Build live Signal #1 (Sectoral Budget Utilisation) from DuckDB fact_observations
    ingested directly from official CGA Ministry-wise Monthly Accounts (`TotalExpenditure*.HTM`).
    """
    rows = store.con.execute(
        """
        SELECT series_id, obs_date, arg_max(value, vintage_date) AS val
        FROM fact_observations
        WHERE series_id LIKE 'CGA_MIN_%'
        GROUP BY series_id, obs_date
        ORDER BY obs_date DESC, series_id ASC
        """
    ).fetchall()

    if not rows:
        return {"has_data": False, "periods": [], "by_date": {}}

    display_map = {slug: label for slug, _, label in CGA_SECTOR_MINISTRIES}
    order_map = {slug: idx for idx, (slug, _, _) in enumerate(CGA_SECTOR_MINISTRIES)}

    # Group raw metrics by (obs_date, slug)
    grouped: dict[str, dict[str, dict[str, float]]] = {}
    for sid, obs_dt, val in rows:
        dt_str = str(obs_dt)
        # Format: CGA_MIN_{SLUG}_{METRIC} where METRIC in (BE_CR, ACTUAL_CR, UTIL_PCT, COPPY_PCT)
        m_key = None
        for suffix in ("_BE_CR", "_ACTUAL_CR", "_UTIL_PCT", "_COPPY_PCT"):
            if sid.endswith(suffix):
                slug = sid[len("CGA_MIN_") : -len(suffix)]
                m_key = suffix[1:].lower()
                grouped.setdefault(dt_str, {}).setdefault(slug, {})[m_key] = float(val)
                break
        if m_key is None:
            continue

    today = dt.date.today()
    periods: list[dict[str, Any]] = []
    by_date: dict[str, dict[str, Any]] = {}

    for dt_str in sorted(grouped.keys(), reverse=True):
        d = dt.date.fromisoformat(dt_str)
        # Indian FY starts April 1
        fy_end_yr = (d.year + 1) if d.month >= 4 else d.year
        months_elapsed = (d.month - 3) if d.month >= 4 else (d.month + 9)
        pro_rata_pct = round((months_elapsed / 12.0) * 100.0, 1)
        q_map = {6: "Q1", 9: "Q2", 12: "Q3", 3: "Q4"}
        if d.month in q_map:
            p_label = f"{q_map[d.month]} FY{str(fy_end_yr)[2:]} ({d.strftime('%b %y')})"
        else:
            p_label = f"{d.strftime('%b')} FY{str(fy_end_yr)[2:]} ({months_elapsed}M)"

        age_days = max(0, (today - d).days)
        ministries: list[dict[str, Any]] = []
        total_union: dict[str, Any] | None = None

        for slug, metrics in grouped[dt_str].items():
            be = metrics.get("be_cr")
            act = metrics.get("actual_cr")
            util = metrics.get("util_pct")
            coppy = metrics.get("coppy_pct")
            if be is None or act is None or util is None:
                continue
            unspent = round(max(0.0, 100.0 - util), 1)
            entry = {
                "slug": slug,
                "name": display_map.get(slug, slug.replace("_", " ").title()),
                "be_cr": round(be, 1),
                "actual_cr": round(act, 1),
                "util_pct": round(util, 1),
                "unspent_pct": unspent,
                "coppy_pct": round(coppy, 1) if coppy is not None else None,
                "vs_prorata_pp": round(util - pro_rata_pct, 1),
                "vs_coppy_pp": round(util - coppy, 1) if coppy is not None else None,
            }
            if slug == "TOTAL_UNION":
                total_union = entry
            else:
                ministries.append(entry)

        ministries.sort(key=lambda x: (x["util_pct"], order_map.get(x["slug"], 99)))
        trailing_10pp = sum(1 for x in ministries if x["vs_prorata_pp"] <= -10.0)
        periods.append(
            {
                "obs_date": dt_str,
                "obs_date_short": _short_date(dt_str),
                "period_label": p_label,
                "fy_label": f"FY{str(fy_end_yr)[2:]}",
                "months_elapsed": months_elapsed,
                "pro_rata_pct": pro_rata_pct,
                "data_age_days": age_days,
                "is_stale": age_days > 65,
            }
        )
        by_date[dt_str] = {
            "meta": periods[-1],
            "total_union": total_union,
            "trailing_10pp_count": trailing_10pp,
            "ministry_count": len(ministries),
            "ministries": ministries,
        }

    return {
        "has_data": bool(periods),
        "latest_date": periods[0]["obs_date"] if periods else None,
        "source": "Controller General of Accounts (CGA), Ministry of Finance",
        "periods": periods,
        "by_date": by_date,
    }


def _load_gold_history_by_indicator(store: MacroStore) -> dict[str, list[dict[str, Any]]]:
    rows = store.con.execute(
        """
        SELECT
            indicator_id, obs_date, fy_label, value_latest, value_first_print,
            revision_delta, delta_3m, zscore_20y, pctile_20y, pctile_post2016,
            data_age_days, is_stale
        FROM fact_indicators_gold
        ORDER BY indicator_id, obs_date ASC
        """
    ).fetchall()
    by_ind: dict[str, list[dict[str, Any]]] = {}
    for r in rows:
        val = _clean_float(r[3])
        if val is None:
            continue
        by_ind.setdefault(r[0], []).append(
            {
                "obs_date": str(r[1]),
                "fy_label": r[2],
                "value_latest": val,
                "value_first_print": _clean_float(r[4]),
                "revision_delta": _clean_float(r[5]),
                "delta_3m": _clean_float(r[6]),
                "zscore_20y": _clean_float(r[7]),
                "pctile_20y": _clean_float(r[8]),
                "pctile_post2016": _clean_float(r[9]),
                "data_age_days": int(r[10]) if r[10] is not None else None,
                "is_stale": bool(r[11]) if r[11] is not None else False,
            }
        )
    return by_ind


def _compute_regime_trail(history_by_ind: dict[str, list[dict[str, Any]]]) -> list[dict[str, Any]]:
    """Compute a 12-month monthly Regime Quadrant trail from live Gold z-scores."""
    growth_ids = ["D1_01_GDP_GVA_DEFLATOR", "D1_02_CORE_HEAVY_CAPEX", "D1_03_IIP_USE_BASED"]
    inflation_ids = ["D3_01_CPI_HEADLINE_CORE", "D3_08_CPI_IW_AL_VS_URBAN", "D3_09_IMPORTED_INFLATION"]

    # Collect all month-end dates present in CPI or IIP over the last 13 months
    month_keys: set[str] = set()
    for ind_id in growth_ids + inflation_ids:
        for row in history_by_ind.get(ind_id, []):
            month_keys.add(row["obs_date"][:7])
    sorted_months = sorted(month_keys)[-13:]
    if not sorted_months:
        return []

    # For each month, carry forward the latest known zscore_20y <= month
    trail: list[dict[str, Any]] = []
    for ym in sorted_months:
        cutoff = f"{ym}-31"
        g_vals: list[float] = []
        i_vals: list[float] = []
        for ind_id in growth_ids:
            pts = [p["zscore_20y"] for p in history_by_ind.get(ind_id, []) if p["obs_date"] <= cutoff and p["zscore_20y"] is not None]
            if pts:
                g_vals.append(pts[-1])
        for ind_id in inflation_ids:
            pts = [p["zscore_20y"] for p in history_by_ind.get(ind_id, []) if p["obs_date"] <= cutoff and p["zscore_20y"] is not None]
            if pts:
                i_vals.append(pts[-1])
        if g_vals or i_vals:
            dt_obj = dt.date.fromisoformat(f"{ym}-01")
            trail.append(
                {
                    "month": dt_obj.strftime("%b %y"),
                    "ym": ym,
                    "growth_z": round(sum(g_vals) / len(g_vals), 3) if g_vals else 0.0,
                    "inflation_z": round(sum(i_vals) / len(i_vals), 3) if i_vals else 0.0,
                }
            )
    return trail


def _build_indicator_summary(
    meta: dict[str, Any],
    hist: list[dict[str, Any]],
    health_map: dict[str, dict[str, Any]],
    domain_slug: str,
) -> dict[str, Any]:
    mod_health = health_map.get(meta["extractor_module"], {})
    pipe_status = mod_health.get("status", "NOT_RUN")
    pipe_error = mod_health.get("error_message", "")

    if not hist:
        return {
            "indicator_id": meta["indicator_id"],
            "domain": meta["domain"],
            "domain_slug": domain_slug,
            "display_name": meta["display_name"],
            "primary_source": meta["primary_source"],
            "native_freq": meta["native_freq"],
            "extractor_module": meta["extractor_module"],
            "polarity": int(meta.get("polarity") or 1),
            "is_landing_3": bool(meta.get("is_landing_3")),
            "is_landing_kpi": bool(meta.get("is_landing_kpi")),
            "has_data": False,
            "obs_count": 0,
            "obs_date": None,
            "obs_date_short": "—",
            "data_age_days": None,
            "is_stale": False,
            "value_latest": None,
            "formatted_value": "No live data",
            "delta_3m": None,
            "formatted_delta": "—",
            "zscore_20y": None,
            "pctile_20y": None,
            "pctile_post2016": None,
            "direction": "neutral",
            "spark": [],
            "pipeline_status": pipe_status,
            "pipeline_error": pipe_error[:160] if pipe_error else "",
        }

    latest = hist[-1]
    val = latest["value_latest"]
    d3m = latest["delta_3m"]
    pol = int(meta.get("polarity") or 1)
    if d3m is None or d3m == 0:
        direction = "neutral"
    elif (d3m * pol) > 0:
        direction = "pos"
    else:
        direction = "neg"

    spark = [round(p["value_latest"], 4) for p in hist[-16:] if p["value_latest"] is not None]
    return {
        "indicator_id": meta["indicator_id"],
        "domain": meta["domain"],
        "domain_slug": domain_slug,
        "display_name": meta["display_name"],
        "primary_source": meta["primary_source"],
        "native_freq": meta["native_freq"],
        "extractor_module": meta["extractor_module"],
        "polarity": pol,
        "is_landing_3": bool(meta.get("is_landing_3")),
        "is_landing_kpi": bool(meta.get("is_landing_kpi")),
        "has_data": True,
        "obs_count": len(hist),
        "obs_date": latest["obs_date"],
        "obs_date_short": _short_date(latest["obs_date"]),
        "data_age_days": latest["data_age_days"],
        "is_stale": bool(latest["is_stale"]),
        "value_latest": round(val, 4),
        "formatted_value": _format_value(meta["indicator_id"], val),
        "delta_3m": round(d3m, 4) if d3m is not None else None,
        "formatted_delta": _format_delta(meta["indicator_id"], d3m),
        "zscore_20y": round(latest["zscore_20y"], 3) if latest["zscore_20y"] is not None else None,
        "pctile_20y": round(latest["pctile_20y"], 1) if latest["pctile_20y"] is not None else None,
        "pctile_post2016": round(latest["pctile_post2016"], 1) if latest["pctile_post2016"] is not None else None,
        "direction": direction,
        "spark": spark,
        "pipeline_status": pipe_status,
        "pipeline_error": pipe_error[:160] if pipe_error else "",
    }


def _build_domain_payload(
    dmeta: dict[str, Any],
    domain_indicators: list[dict[str, Any]],
    history_by_ind: dict[str, list[dict[str, Any]]],
    health_map: dict[str, dict[str, Any]],
    generated_at_ist: str,
) -> dict[str, Any]:
    items: list[dict[str, Any]] = []
    for meta in domain_indicators:
        ind_id = meta["indicator_id"]
        hist = history_by_ind.get(ind_id, [])
        summary = _build_indicator_summary(meta, hist, health_map, dmeta["slug"])

        dates = [p["obs_date"] for p in hist]
        revised = [round(p["value_latest"], 4) for p in hist]
        pol = int(meta.get("polarity") or 1)
        scores = []
        for p in hist:
            pct = p.get("pctile_20y")
            if pct is None:
                scores.append(None)
            else:
                sc = float(pct) if pol >= 0 else (100.0 - float(pct))
                scores.append(round(max(0.0, min(100.0, sc)), 1))
        first_print = [round(p["value_first_print"], 4) if p["value_first_print"] is not None else None for p in hist]
        has_fp = any(
            fp is not None and rev is not None and abs(fp - rev) > 1e-9
            for fp, rev in zip(first_print, revised)
        )
        mean_val = round(sum(revised) / len(revised), 4) if revised else None
        if len(revised) >= 2 and mean_val is not None:
            variance = sum((v - mean_val) ** 2 for v in revised) / len(revised)
            std_val = round(math.sqrt(variance), 4)
        else:
            std_val = None

        summary["min_date"] = dates[0] if dates else None
        summary["max_date"] = dates[-1] if dates else None
        summary["mean"] = mean_val
        summary["std"] = std_val
        summary["score_latest"] = scores[-1] if scores else None
        summary["series"] = {
            "dates": dates,
            "revised": revised,
            "scores": scores,
            "first_print": first_print if has_fp else [],
            "has_first_print": has_fp,
        }
        items.append(summary)

    return {
        "domain_num": dmeta["num"],
        "slug": dmeta["slug"],
        "domain": dmeta["domain"],
        "short_name": dmeta["short"],
        "generated_at_ist": generated_at_ist,
        "indicator_count": len(items),
        "loaded_count": sum(1 for x in items if x["has_data"]),
        "indicators": items,
    }


def export_all(
    store: MacroStore,
    out_dir: Path = DEFAULT_OUT_DIR,
    house_views_path: Path = DEFAULT_HOUSE_VIEWS_PATH,
) -> dict[str, Path]:
    """Export dist/data/landing.json and dist/data/domains/domain_1..9.json from DuckDB."""
    out_dir = Path(out_dir)
    domains_dir = out_dir / "domains"
    domains_dir.mkdir(parents=True, exist_ok=True)

    now_utc = dt.datetime.now(dt.UTC)
    now_ist = now_utc.astimezone(IST)
    generated_at_ist = now_ist.strftime("%d %b %Y %H:%M IST")

    dim_rows = _load_dim_series(store)
    history_by_ind = _load_gold_history_by_indicator(store)
    latest_gold = _load_latest_gold(store)
    pipeline_health = _load_pipeline_health(store)
    health_map = {h["module_name"]: h for h in pipeline_health}
    house_views = _load_house_views(house_views_path)

    # Composites directly from DuckDB Gold
    regime = compute_regime_quadrant(latest_gold)
    cycle_probs = compute_cycle_probabilities(regime, latest_gold)
    oaktree = compute_oaktree_temperature(latest_gold)
    risk_watchlist = compute_risk_watchlist(latest_gold)
    inflections_raw = compute_12_inflection_monitors(latest_gold)

    # Map domain name -> slug
    domain_slug_map = {d["domain"]: d["slug"] for d in DOMAIN_META}

    # Build summaries for all 94 indicators
    summary_by_id: dict[str, dict[str, Any]] = {}
    for meta in dim_rows:
        slug = domain_slug_map.get(meta["domain"], "domain_1")
        summary_by_id[meta["indicator_id"]] = _build_indicator_summary(
            meta, history_by_ind.get(meta["indicator_id"], []), health_map, slug
        )

    # Tier 2: Write domain_1.json ... domain_9.json & collect Tier 1 Domain Pulse cards
    written_paths: dict[str, Path] = {}
    landing_domains: list[dict[str, Any]] = []

    for dmeta in DOMAIN_META:
        dom_inds = [m for m in dim_rows if m["domain"] == dmeta["domain"]]
        dom_payload = _build_domain_payload(
            dmeta, dom_inds, history_by_ind, health_map, generated_at_ist
        )
        dom_path = domains_dir / f"{dmeta['slug']}.json"
        dom_path.write_text(
            json.dumps(_sanitize(dom_payload), allow_nan=False, indent=2),
            encoding="utf-8",
        )
        written_paths[dmeta["slug"]] = dom_path

        # Domain aggregate stats for Home 3x3 card & Macro Pillars card
        loaded_in_dom = [summary_by_id[m["indicator_id"]] for m in dom_inds if summary_by_id[m["indicator_id"]]["has_data"]]
        z_vals = [x["zscore_20y"] for x in loaded_in_dom if x["zscore_20y"] is not None]
        avg_z = round(sum(z_vals) / len(z_vals), 2) if z_vals else None
        pct_vals = [x["pctile_20y"] for x in loaded_in_dom if x["pctile_20y"] is not None]
        avg_pct = round(sum(pct_vals) / len(pct_vals), 1) if pct_vals else None
        stale_in_dom = sum(1 for x in loaded_in_dom if x["is_stale"])
        fresh_in_dom = len(loaded_in_dom) - stale_in_dom

        if avg_z is None:
            group, status_lbl, accent = "watch", "Pending", "slate"
        elif avg_z >= 0.35:
            group, status_lbl, accent = "constructive", "Constructive", "blue"
        elif avg_z <= -0.35:
            group, status_lbl, accent = "watch", "Watch / Tight", "neg"
        else:
            group, status_lbl, accent = "mixed", "Mixed / Stable", "slate"

        green_3 = [
            summary_by_id[m["indicator_id"]]
            for m in dom_inds
            if m.get("is_landing_3")
        ]

        landing_domains.append(
            {
                "domain_num": dmeta["num"],
                "slug": dmeta["slug"],
                "domain": dmeta["domain"],
                "short_name": dmeta["short"],
                "zscore": avg_z,
                "pctile_20y": avg_pct,
                "group": group,
                "status": status_lbl,
                "accent": accent,
                "total_count": len(dom_inds),
                "loaded_count": len(loaded_in_dom),
                "fresh_count": fresh_in_dom,
                "stale_count": stale_in_dom,
                "items": green_3,
            }
        )

    # 10 Landing Page KPIs (finallist.xlsx rows 98-107)
    landing_kpis: list[dict[str, Any]] = []
    for spec in LANDING_KPI_SPECS:
        prim = summary_by_id.get(spec["primary_id"])
        sec = summary_by_id.get(spec["secondary_id"]) if spec["secondary_id"] else None
        has_data = bool(prim and prim["has_data"]) or bool(sec and sec["has_data"])
        if prim and prim["has_data"] and sec and sec["has_data"]:
            display_val = f"{prim['formatted_value']} / {sec['formatted_value']}"
        elif prim and prim["has_data"]:
            display_val = prim["formatted_value"]
        elif sec and sec["has_data"]:
            display_val = sec["formatted_value"]
        else:
            display_val = "No live data"

        ref = prim if (prim and prim["has_data"]) else (sec if (sec and sec["has_data"]) else prim)
        landing_kpis.append(
            {
                "kpi_id": spec["kpi_id"],
                "label": spec["label"],
                "primary_id": spec["primary_id"],
                "secondary_id": spec["secondary_id"],
                "domain_slug": ref["domain_slug"] if ref else "domain_1",
                "has_data": has_data,
                "formatted_value": display_val,
                "value_latest": ref["value_latest"] if ref else None,
                "delta_3m": ref["delta_3m"] if ref else None,
                "formatted_delta": ref["formatted_delta"] if ref else "—",
                "pctile_20y": ref["pctile_20y"] if ref else None,
                "pctile_post2016": ref["pctile_post2016"] if ref else None,
                "direction": ref["direction"] if ref else "neutral",
                "obs_date": ref["obs_date"] if ref else None,
                "obs_date_short": ref["obs_date_short"] if ref else "—",
                "data_age_days": ref["data_age_days"] if ref else None,
                "is_stale": ref["is_stale"] if ref else False,
                "primary_source": ref["primary_source"] if ref else "—",
                "pipeline_status": ref["pipeline_status"] if ref else "NOT_RUN",
            }
        )

    # 6-tile Macro Context Ticker
    ticker_items: list[dict[str, Any]] = []
    for label, ind_id in TICKER_SPECS:
        s = summary_by_id.get(ind_id)
        if not s:
            continue
        ticker_items.append(
            {
                "label": label,
                "indicator_id": ind_id,
                "domain_slug": s["domain_slug"],
                "has_data": s["has_data"],
                "formatted_value": s["formatted_value"],
                "formatted_delta": s["formatted_delta"],
                "direction": s["direction"],
                "pctile_20y": s["pctile_20y"],
                "pctile_post2016": s["pctile_post2016"],
                "obs_date": s["obs_date"],
                "obs_date_short": s["obs_date_short"],
                "data_age_days": s["data_age_days"],
                "is_stale": s["is_stale"],
                "primary_source": s["primary_source"],
                "pipeline_status": s["pipeline_status"],
            }
        )

    # Executive Verdict Row (5 cells)
    top_phase_key = max(cycle_probs, key=lambda k: cycle_probs[k])
    phase_labels = {
        "early_expansion": "Early Expansion",
        "mid_expansion": "Mid-Cycle",
        "late_cycle": "Late Cycle",
        "contraction": "Slowdown",
    }
    val_ind = summary_by_id.get("D9_07_VALUATION_BREADTH") or summary_by_id.get("D9_11_CAPE_SHILLER_PE")
    val_pct = val_ind["pctile_20y"] if val_ind and val_ind["has_data"] else None
    val_word = (
        "Rich" if (val_pct is not None and val_pct >= 75)
        else ("Cheap" if (val_pct is not None and val_pct <= 30) else ("Reasonable" if val_pct is not None else "Pending"))
    )

    triggered_risks = [r for r in risk_watchlist if r["status"] == "RED"]
    amber_risks = [r for r in risk_watchlist if r["status"] == "AMBER"]
    top_risk = (triggered_risks + amber_risks + risk_watchlist)[0] if risk_watchlist else None

    verdict = {
        "regime": {
            "word": regime["quadrant"],
            "detail": f"{regime['growth_zscore']:+.2f}σ / {regime['inflation_zscore']:+.2f}σ",
            "tone": "pos" if regime["quadrant"] == "Goldilocks" else ("neg" if regime["quadrant"] == "Stagflation" else "warn"),
        },
        "cycle_phase": {
            "word": phase_labels.get(top_phase_key, top_phase_key),
            "detail": f"{cycle_probs[top_phase_key]:.1f}% probability",
            "tone": "pos" if top_phase_key in ("early_expansion", "mid_expansion") else "warn",
        },
        "market_temp": {
            "word": oaktree["band"],
            "detail": f"{oaktree['score']:.1f} / 100 ({oaktree['inputs_used']} live inputs)",
            "tone": "neg" if oaktree["score"] >= 75 else ("warn" if oaktree["score"] >= 55 else "pos"),
        },
        "valuation": {
            "word": val_word,
            "detail": (
                f"{val_ind['formatted_value']} · {val_pct:.0f}th %ile"
                if (val_ind and val_ind["has_data"] and val_pct is not None)
                else "Awaiting NSE P/E"
            ),
            "tone": "neg" if (val_pct is not None and val_pct >= 80) else ("warn" if (val_pct is not None and val_pct >= 65) else "pos"),
        },
        "top_risk": {
            "word": top_risk["status"] if top_risk else "CLEAR",
            "detail": f"{top_risk['rule']} ({top_risk['value']})" if (top_risk and top_risk.get("value") is not None) else "No active triggers",
            "tone": "neg" if (top_risk and top_risk["status"] == "RED") else ("warn" if (top_risk and top_risk["status"] == "AMBER") else "pos"),
        },
    }

    # Oaktree 5-factor rows backed by live Gold
    oaktree_factor_defs = [
        ("Growth & Capacity", "15%", "D1_04_CAP_UTIL_OBICUS_PMI"),
        ("Credit Tightness", "15%", "D5_01_SCB_CREDIT_DEPOSIT_CD"),
        ("Domestic Flows", "20%", "D8_04_DAILY_DII_MF_INS"),
        ("Global Risk / Rates", "25%", "D8_03_GLOBAL_RISK_APPETITE"),
        ("Equity Valuations", "25%", "D9_11_CAPE_SHILLER_PE"),
    ]
    oaktree_factors = []
    for label, weight, ind_id in oaktree_factor_defs:
        s = summary_by_id.get(ind_id)
        oaktree_factors.append(
            {
                "dimension": label,
                "weight": weight,
                "indicator_id": ind_id,
                "backing": f"{s['display_name']}: {s['formatted_value']}" if s else ind_id,
                "score": s["pctile_20y"] if (s and s["has_data"]) else None,
                "obs_date": s["obs_date"] if s else None,
                "obs_date_short": s["obs_date_short"] if s else "—",
                "data_age_days": s["data_age_days"] if s else None,
                "is_stale": s["is_stale"] if s else False,
            }
        )

    # Valuation snapshot for Home Card 4A
    val_cards = []
    for lbl, ind_id in [
        ("Nifty 50 P/E", "D9_07_VALUATION_BREADTH"),
        ("BY − EY Spread", "D9_14_BYEY_SPREAD"),
        ("Mcap / GDP", "D9_12_BUFFET_MCAP_GDP"),
        ("Nifty 50 P/B", "D9_06_BYEY_PB_IMPLIED_ROE"),
        ("CAPE (Shiller)", "D9_11_CAPE_SHILLER_PE"),
    ]:
        s = summary_by_id.get(ind_id)
        if s:
            val_cards.append(
                {
                    "label": lbl,
                    "indicator_id": ind_id,
                    "has_data": s["has_data"],
                    "formatted_value": s["formatted_value"],
                    "value_latest": s["value_latest"],
                    "pctile_20y": s["pctile_20y"],
                    "pctile_post2016": s["pctile_post2016"],
                    "obs_date": s["obs_date"],
                    "obs_date_short": s["obs_date_short"],
                    "data_age_days": s["data_age_days"],
                    "is_stale": s["is_stale"],
                }
            )

    # Flows snapshot for Home Card 4B & Chart of the Day (real FPI & DII / Nifty P/E)
    fpi_hist = history_by_ind.get("D8_01_FPI_FLOWS_SECTOR_WT", [])[-36:]
    dii_hist = history_by_ind.get("D8_04_DAILY_DII_MF_INS", [])[-36:]
    crude_hist = history_by_ind.get("D7_06_INDIAN_CRUDE_INR", [])[-60:]
    cpi_hist = history_by_ind.get("D3_01_CPI_HEADLINE_CORE", [])[-60:]
    flows_snapshot = {
        "fpi": {
            "indicator_id": "D8_01_FPI_FLOWS_SECTOR_WT",
            "dates": [p["obs_date"] for p in fpi_hist],
            "values": [round(p["value_latest"], 2) for p in fpi_hist],
            "obs_date": fpi_hist[-1]["obs_date"] if fpi_hist else None,
            "data_age_days": fpi_hist[-1]["data_age_days"] if fpi_hist else None,
            "is_stale": fpi_hist[-1]["is_stale"] if fpi_hist else False,
        },
        "dii": {
            "indicator_id": "D8_04_DAILY_DII_MF_INS",
            "dates": [p["obs_date"] for p in dii_hist],
            "values": [round(p["value_latest"], 2) for p in dii_hist],
            "obs_date": dii_hist[-1]["obs_date"] if dii_hist else None,
            "data_age_days": dii_hist[-1]["data_age_days"] if dii_hist else None,
            "is_stale": dii_hist[-1]["is_stale"] if dii_hist else False,
        },
        "crude_inr": {
            "indicator_id": "D7_06_INDIAN_CRUDE_INR",
            "dates": [p["obs_date"] for p in crude_hist],
            "values": [round(p["value_latest"], 2) for p in crude_hist],
            "obs_date": crude_hist[-1]["obs_date"] if crude_hist else None,
            "data_age_days": crude_hist[-1]["data_age_days"] if crude_hist else None,
            "is_stale": crude_hist[-1]["is_stale"] if crude_hist else False,
        },
        "cpi": {
            "indicator_id": "D3_01_CPI_HEADLINE_CORE",
            "dates": [p["obs_date"] for p in cpi_hist],
            "values": [round(p["value_latest"], 2) for p in cpi_hist],
            "obs_date": cpi_hist[-1]["obs_date"] if cpi_hist else None,
            "data_age_days": cpi_hist[-1]["data_age_days"] if cpi_hist else None,
            "is_stale": cpi_hist[-1]["is_stale"] if cpi_hist else False,
        },
    }

    # Dynamic Inflection Monitors (12 monitors from composites.py enriched with Gold Z-score & status)
    hv_inf_headlines = (house_views.get("ic_notes") or {}).get("inflection_headlines") or {}
    inflections: list[dict[str, Any]] = []
    for idx, mon in enumerate(inflections_raw, start=1):
        ind_id = mon["indicator_id"]
        s = summary_by_id.get(ind_id)
        z = s["zscore_20y"] if (s and s["has_data"]) else None
        pct = s["pctile_20y"] if (s and s["has_data"]) else None
        if not s or not s["has_data"]:
            status = "No Data"
        elif (z is not None and abs(z) >= 1.5) or (pct is not None and (pct >= 90 or pct <= 10)):
            status = "Triggered"
        elif (z is not None and abs(z) >= 0.75) or (pct is not None and (pct >= 75 or pct <= 25)):
            status = "Building"
        else:
            status = "Balanced"

        hist_tail = history_by_ind.get(ind_id, [])[-24:]
        inflections.append(
            {
                "id": f"inf-{idx}",
                "num": idx,
                "title": mon["title"],
                "indicator_id": ind_id,
                "domain": s["domain"] if s else "",
                "domain_slug": s["domain_slug"] if s else "domain_1",
                "status": status,
                "direction": mon["direction"],
                "has_data": bool(s and s["has_data"]),
                "value_latest": s["value_latest"] if s else None,
                "formatted_value": s["formatted_value"] if s else "No live data",
                "delta_3m": s["delta_3m"] if s else None,
                "formatted_delta": s["formatted_delta"] if s else "—",
                "zscore_20y": z,
                "pctile_20y": pct,
                "obs_date": s["obs_date"] if s else None,
                "obs_date_short": s["obs_date_short"] if s else "—",
                "data_age_days": s["data_age_days"] if s else None,
                "is_stale": s["is_stale"] if s else False,
                "primary_source": s["primary_source"] if s else "—",
                "pipeline_status": s["pipeline_status"] if s else "NOT_RUN",
                "analyst_note": hv_inf_headlines.get(f"inf-{idx}", ""),
                "dates": [p["obs_date"] for p in hist_tail],
                "values": [round(p["value_latest"], 4) for p in hist_tail],
            }
        )

    # What Changed feed (auto-generated from triggered risks, revisions, and house_views audit log)
    what_changed: list[dict[str, Any]] = []
    for r in risk_watchlist:
        if r["status"] in ("RED", "AMBER") and r.get("value") is not None:
            what_changed.append(
                {
                    "date": _short_date(r.get("obs_date")),
                    "tag": "Risk Trigger" if r["status"] == "RED" else "Risk Watch",
                    "scope": r["indicator_id"].split("_")[0],
                    "delta": f"{r['value']}",
                    "tone": "neg" if r["status"] == "RED" else "warn",
                    "text": f"{r['rule']} — latest print {r['value']} ({r.get('data_age_days', '?')}d ago).",
                }
            )
    for h in pipeline_health:
        if h["revisions_detected"] > 0:
            what_changed.append(
                {
                    "date": h["last_run_ist"].split("·")[0].strip(),
                    "tag": "Revision",
                    "scope": h["module_name"],
                    "delta": f"{h['revisions_detected']} rev",
                    "tone": "warn",
                    "text": f"{h['module_name']}: {h['revision_summary']}.",
                }
            )
    for entry in (house_views.get("rating_audit_log") or [])[:4]:
        what_changed.append(
            {
                "date": _short_date(entry.get("date")),
                "tag": "House Rating",
                "scope": entry.get("sector", "Desk"),
                "delta": entry.get("action", ""),
                "tone": "pos" if "Favorable" in str(entry.get("action", "")) else "neg",
                "text": f"{entry.get('sector')}: {entry.get('action')} ({entry.get('horizon')}) by {entry.get('owner')} — {entry.get('rationale')}.",
            }
        )

    # Sectors from house_views.yaml paired with live Gold indicators
    hv_sectors = house_views.get("sectors") or {}
    sectors_payload: dict[str, Any] = {}
    for sk, scfg in hv_sectors.items():
        mapped_ids = SECTOR_INDICATOR_MAP.get(sk, [])
        mapped_cards = [summary_by_id[i] for i in mapped_ids if i in summary_by_id]
        z_list = [c["zscore_20y"] for c in mapped_cards if c["has_data"] and c["zscore_20y"] is not None]
        macro_impulse = round(sum(z_list) / len(z_list), 2) if z_list else None
        sectors_payload[sk] = {
            "key": sk,
            "name": scfg.get("name", sk),
            "rating_6m": scfg.get("rating_6m", "Neutral"),
            "rating_3y": scfg.get("rating_3y", "Neutral"),
            "owner": scfg.get("owner", "IC Desk"),
            "last_changed": scfg.get("last_changed", "—"),
            "themes": scfg.get("themes", []),
            "rationale": scfg.get("rationale", ""),
            "chart_headlines": scfg.get("chart_headlines", {}),
            "macro_impulse_z": macro_impulse,
            "indicators": mapped_cards,
        }

    # Themes paired with live Gold indicators
    themes_payload: list[dict[str, Any]] = []
    for tspec in THEME_SPECS:
        t_inds = [summary_by_id[i] for i in tspec["indicator_ids"] if i in summary_by_id]
        z_list = [x["zscore_20y"] for x in t_inds if x["has_data"] and x["zscore_20y"] is not None]
        avg_z = round(sum(z_list) / len(z_list), 2) if z_list else None
        if avg_z is None:
            t_status = "Steady"
        elif avg_z >= 0.4:
            t_status = "Accelerating"
        elif avg_z <= -0.4:
            t_status = "Fading"
        else:
            t_status = "Steady"
        trend_summary = summary_by_id.get(tspec["trend_id"])
        themes_payload.append(
            {
                "id": tspec["id"],
                "name": tspec["name"],
                "status": t_status,
                "avg_zscore": avg_z,
                "beneficiaries": tspec["beneficiaries"],
                "losers": tspec["losers"],
                "trend_indicator_id": tspec["trend_id"],
                "trend_domain_slug": trend_summary["domain_slug"] if trend_summary else "domain_1",
                "indicators": t_inds,
            }
        )

    # Overall pipeline health status for Top Bar pill
    failed_modules = [h["module_name"] for h in pipeline_health if h["status"] == "FAILED"]
    partial_modules = [h["module_name"] for h in pipeline_health if h["status"] == "PARTIAL_FAILURE"]
    overall_status = "DEGRADED" if (failed_modules or partial_modules) else "LIVE"

    loaded_total = sum(1 for x in summary_by_id.values() if x["has_data"])
    landing_27_loaded = sum(
        1 for d in landing_domains for it in d["items"] if it["has_data"]
    )
    stale_total = sum(1 for x in summary_by_id.values() if x["has_data"] and x["is_stale"])

    landing_payload = {
        "meta": {
            "generated_at_ist": generated_at_ist,
            "generated_at_utc": now_utc.isoformat(),
            "overall_status": overall_status,
            "failed_modules": failed_modules,
            "partial_modules": partial_modules,
            "counts": {
                "total_indicators": len(dim_rows),
                "loaded_indicators": loaded_total,
                "landing_27_total": sum(len(d["items"]) for d in landing_domains),
                "landing_27_loaded": landing_27_loaded,
                "stale_count": stale_total,
            },
        },
        "verdict": verdict,
        "ticker": ticker_items,
        "landing_kpis": landing_kpis,
        "domains": landing_domains,
        "synthesis": {
            "regime_quadrant": {
                **regime,
                "trail": _compute_regime_trail(history_by_ind),
            },
            "cycle_probabilities": cycle_probs,
            "oaktree_temperature": {
                **oaktree,
                "factors": oaktree_factors,
            },
            "valuation_snapshot": val_cards,
            "flows_snapshot": flows_snapshot,
            "what_changed": what_changed[:8],
        },
        "inflections": [],
        "sectoral_budget_utilisation": _load_sectoral_budget_utilisation(store),
        "sectors": sectors_payload,
        "themes": themes_payload,
        "risks": risk_watchlist,
        "data_health": pipeline_health,
        "house_views": {
            "meta": house_views.get("meta") or {},
            "headlines": house_views.get("headlines") or {},
            "chart_of_the_day": house_views.get("chart_of_the_day") or {},
            "ic_notes": house_views.get("ic_notes") or {},
            "rating_audit_log": house_views.get("rating_audit_log") or [],
        },
    }

    landing_path = out_dir / "landing.json"
    landing_path.write_text(
        json.dumps(_sanitize(landing_payload), allow_nan=False, indent=2),
        encoding="utf-8",
    )
    written_paths["landing"] = landing_path

    # Tier 1B: Export live monthly 0-100 domain_indexes.json for the v5.1 Custom Weight Studio
    dom_idx_payload = _build_domain_indexes_payload(
        dim_rows=dim_rows,
        history_by_ind=history_by_ind,
        summary_by_id=summary_by_id,
        generated_at_ist=generated_at_ist,
    )
    dom_idx_path = out_dir / "domain_indexes.json"
    dom_idx_path.write_text(
        json.dumps(_sanitize(dom_idx_payload), allow_nan=False, indent=2),
        encoding="utf-8",
    )
    written_paths["domain_indexes"] = dom_idx_path

    # Tier 1C: Export Standalone (359) & Consolidated (97) catalog views for Domain Indexes sub-pages
    try:
        from src.exporters.build_catalog_views import export_catalog_views

        written_paths.update(export_catalog_views(store, out_dir=out_dir))
    except Exception as exc:
        logger.warning("Skipping catalog_views export: %s", exc)
    return written_paths


def _build_domain_indexes_payload(
    *,
    dim_rows: list[dict[str, Any]],
    history_by_ind: dict[str, list[dict[str, Any]]],
    summary_by_id: dict[str, dict[str, Any]],
    generated_at_ist: str,
) -> dict[str, Any]:
    """
    Build live monthly 0-100 polarity-adjusted score series for all 9 domains & 94 indicators
    strictly from DuckDB fact_indicators_gold (null before an indicator's first live print).
    """
    # Collect the last 120 calendar months up to current month
    today = dt.date.today()
    months: list[str] = []
    y, m = today.year, today.month
    for _ in range(120):
        months.append(f"{y:04d}-{m:02d}")
        m -= 1
        if m == 0:
            m = 12
            y -= 1
    months.reverse()

    domains_scores: dict[str, dict[str, list[float | None]]] = {}
    default_weights: dict[str, dict[str, int]] = {}
    domain_catalog: list[dict[str, Any]] = []

    for dmeta in DOMAIN_META:
        slug = dmeta["slug"]
        dom_inds = [r for r in dim_rows if r["domain"] == dmeta["domain"]]
        domains_scores[slug] = {}
        default_weights[slug] = {}

        # Default weights: 15 each for Top-3 (45 total), remaining 55 split evenly across rest
        top3_count = sum(1 for r in dom_inds if r.get("is_landing_3"))
        other_count = max(1, len(dom_inds) - top3_count)
        rem_total = max(0, 100 - 15 * top3_count)
        base_other = rem_total // other_count
        extra_other = rem_total - base_other * other_count

        ind_meta_list: list[dict[str, Any]] = []
        other_idx = 0
        for meta in dom_inds:
            ind_id = meta["indicator_id"]
            if meta.get("is_landing_3"):
                dw = 15
            else:
                dw = base_other + (1 if other_idx < extra_other else 0)
                other_idx += 1
            default_weights[slug][ind_id] = dw

            pol = int(meta.get("polarity") or 1)
            hist = history_by_ind.get(ind_id, [])
            # Carry-forward latest known polarity-adjusted percentile <= month-end
            series_out: list[float | None] = []
            h_idx = 0
            last_sc: float | None = None
            for ym in months:
                cutoff = f"{ym}-31"
                while h_idx < len(hist) and hist[h_idx]["obs_date"] <= cutoff:
                    pct = hist[h_idx].get("pctile_20y")
                    if pct is not None:
                        sc = float(pct) if pol >= 0 else (100.0 - float(pct))
                        last_sc = round(max(0.0, min(100.0, sc)), 1)
                    h_idx += 1
                series_out.append(last_sc)

            domains_scores[slug][ind_id] = series_out
            s = summary_by_id[ind_id]
            ind_meta_list.append(
                {
                    "indicator_id": ind_id,
                    "display_name": s["display_name"],
                    "is_landing_3": s["is_landing_3"],
                    "polarity": pol,
                    "default_weight": dw,
                    "has_data": s["has_data"],
                    "formatted_value": s["formatted_value"],
                    "formatted_delta": s["formatted_delta"],
                    "direction": s["direction"],
                    "pctile_20y": s["pctile_20y"],
                    "pctile_post2016": s["pctile_post2016"],
                    "obs_date": s["obs_date"],
                    "obs_date_short": s["obs_date_short"],
                    "data_age_days": s["data_age_days"],
                    "is_stale": s["is_stale"],
                    "primary_source": s["primary_source"],
                    "source_url": _resolve_source_url(ind_id, s["extractor_module"]),
                    "native_freq": s["native_freq"],
                    "extractor_module": s["extractor_module"],
                    "pipeline_status": s["pipeline_status"],
                }
            )

        domain_catalog.append(
            {
                "domain_num": dmeta["num"],
                "slug": slug,
                "domain": dmeta["domain"],
                "short_name": dmeta["short"],
                "indicators": ind_meta_list,
            }
        )

    return {
        "generated_at_ist": generated_at_ist,
        "dates": months,
        "default_weights": default_weights,
        "catalog": domain_catalog,
        "scores": domains_scores,
    }


MODULE_SOURCE_URLS: dict[str, str] = {
    "mospi_api": "https://esankhyiki.mospi.gov.in/",
    "eai_labour": "https://eaindustry.nic.in/",
    "rbi_dbie": "https://www.rbi.org.in/Scripts/BS_ViewBulletin.aspx",
    "fbil_ccil": "https://www.rbi.org.in/home.aspx",
    "fiscal_cga_gst": "https://cga.nic.in/MonthlyReport/Published/10/2026-2027.aspx",
    "nse_connector": "https://www.nseindia.com/",
    "nsdl_sebi_amfi": "https://www.fpi.nsdl.co.in/web/Reports/Latest.aspx",
    "global_fred_wb": "https://fred.stlouisfed.org/",
    "energy_power": "https://ppac.gov.in/consumption/sales-of-petroleum-products",
    "mobility_payments": "https://www.rbi.org.in/Scripts/PSIUserView.aspx",
    "agri_food_rural": "https://fcainfoweb.nic.in/reports/Report_Menu_web.aspx",
    "trade_moci_dgtr": "https://tradestat.commerce.gov.in/eidb/commodity_wise_import",
    "infra_rera_cra": "https://parivesh.nic.in/",
    "corp_xbrl_basel": "https://www.nseindia.com/companies-listing/corporate-filings-financial-results",
    "manual_intake": "data/manual_uploads/APPROVAL_LOG.md",
}

INDICATOR_SOURCE_URLS: dict[str, str] = {
    "D1_04_CAP_UTIL_OBICUS_PMI": "https://www.rbi.org.in/Scripts/QuarterlyPublications.aspx?head=Quarterly%20Order%20Books,%20Inventories%20and%20Capacity%20Utilisation%20Survey",
    "D1_05_PARIVESH_ORDER_WINS": "https://parivesh.nic.in/",
    "D1_06_PEAK_POWER_DEMAND": "https://grid-india.in/en/reports/daily-psp-report",
    "D1_10_FORMAL_HIRING": "https://api.mospi.gov.in/api/plfs/getData",
    "D2_01_VAHAN_RETAIL_AUTO": "https://ppac.gov.in/consumption/sales-of-petroleum-products",
    "D2_02_RURAL_WAGES_MGNREGA": "https://www.rbi.org.in/Scripts/BS_ViewBulletin.aspx",
    "D2_03_RESERVOIR_RAIN_SOWING": "https://cwc.gov.in/",
    "D2_05_URBAN_SENTIMENT_UCCS": "https://www.rbi.org.in/Scripts/BimonthlyPublications.aspx?head=Urban%20Consumer%20Confidence%20Survey%20-%20Bi-monthly",
    "D2_06_HOUSING_CYCLE": "https://fred.stlouisfed.org/series/QINN628BIS",
    "D2_07_DISCRETIONARY_SERVICES": "https://www.dgca.gov.in/",
    "D2_10_GOLD_LOANS_VS_PRICE": "https://www.worldbank.org/en/research/commodity-markets",
    "D3_02_DAILY_FOOD_RETAIL": "https://esankhyiki.mospi.gov.in/",
    "D3_03_MANDI_ARRIVALS_PRICES": "https://agmarknet.gov.in/",
    "D3_05_SPF_1Y_CPI_FORECAST": "https://www.rbi.org.in/Scripts/BimonthlyPublications.aspx?head=Survey%20of%20Professional%20Forecasters%20-%20Bi-monthly",
    "D3_06_ADMIN_ENERGY_PASSTHROUGH": "https://eaindustry.nic.in/",
    "D3_09_IMPORTED_INFLATION": "https://www.worldbank.org/en/research/commodity-markets",
    "D3_10_FCI_FOODGRAIN_STOCKS": "https://fci.gov.in/statistical-data/stock",
    "D4_04_GSEC_CURVE_SLOPE": "https://fred.stlouisfed.org/series/INDIRLTLT01STM",
    "D4_05_CP_CD_TBILL_SPREAD": "https://fred.stlouisfed.org/series/INDIR3TIB01STM",
    "D4_06_WACR_TREPS_CORRIDOR": "https://www.rbi.org.in/Scripts/BS_ViewMMO.aspx",
    "D5_06_RATING_ACTIONS_INC": "https://www.crisilratings.com/en/home/our-business/ratings/rating-rationale.html",
    "D6_06_NET_DOMESTIC_GST_STATE": "https://www.gst.gov.in/newsandupdates",
    "D6_09_SDL_GSEC_SPREAD": "https://www.rbi.org.in/Scripts/BS_PressReleaseDisplay.aspx",
    "D6_10_DISCOM_PRAAPTI_ACS_ARR": "https://praapti.in/",
    "D7_05_REER_NEER_CNYINR": "https://fred.stlouisfed.org/series/DEXINUS",
    "D7_06_INDIAN_CRUDE_INR": "https://fred.stlouisfed.org/series/DCOILBRENTEU",
    "D7_08_CHINA_DUMPING_DGTR": "https://tradestat.commerce.gov.in/eidb/country_wise_import",
    "D7_09_ECB_SHORT_TERM_DEBT": "https://www.rbi.org.in/Scripts/ECBView.aspx",
    "D7_10_GLOBAL_DEMAND_FREIGHT": "https://fred.stlouisfed.org/series/DTWEXBGS",
    "D8_03_GLOBAL_RISK_APPETITE": "https://fred.stlouisfed.org/series/DFII10",
    "D8_05_MF_IMPLIED_FLOWS": "https://www.amfiindia.com/spages/NAVAll.txt",
    "D8_06_SIP_STOPPAGE_REDEMPTION": "https://www.amfiindia.com/spages/NAVAll.txt",
    "D8_07_MF_CASH_SMID_CROWDING": "https://www.amfiindia.com/research-information/amfi-monthly",
    "D8_10_DEMAT_ADDITIONS": "https://www.sebi.gov.in/reports-and-statistics/publications.html",
}


def _resolve_source_url(indicator_id: str, extractor_module: str) -> str:
    return INDICATOR_SOURCE_URLS.get(indicator_id) or MODULE_SOURCE_URLS.get(extractor_module, "")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Export DuckDB Gold + house_views.yaml to static JSON")
    parser.add_argument("--db", type=str, default="data/macro.duckdb", help="DuckDB path")
    parser.add_argument("--out", type=str, default=str(DEFAULT_OUT_DIR), help="Output directory")
    parser.add_argument("--house-views", type=str, default=str(DEFAULT_HOUSE_VIEWS_PATH), help="house_views.yaml path")
    args = parser.parse_args(argv)

    store = MacroStore(args.db)
    try:
        written = export_all(store, out_dir=Path(args.out), house_views_path=Path(args.house_views))
    finally:
        store.close()
    print(f"Exported {len(written)} JSON files under {args.out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
