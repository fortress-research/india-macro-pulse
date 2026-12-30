"""
India Macro Pulse — Gold Indicator Computation Engine (All 94 Cataloged Indicators)
Reads bitemporal Silver observations (`fact_observations`) + `dim_base_links` from DuckDB,
auto-registers overlapping base-year splicing links (e.g., IIP & Core Industries 2011-12 -> 2022-23),
computes canonical Gold indicator time series (YoY, 3M delta, 20Y z-score, 20Y & Post-2016
percentiles, first-print vs latest revision delta, `data_age_days`, and `is_stale`), and writes
idempotently to `fact_indicators_gold`.
"""

from __future__ import annotations

import datetime as dt
import logging
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd
import yaml

from src.storage.duckdb_store import MacroStore, indian_fy_label

logger = logging.getLogger(__name__)

DEFAULT_CATALOG_PATH = Path("config/series_catalog.yaml")
POST_2016_START = dt.date(2016, 1, 1)


@dataclass(frozen=True)
class IndicatorSpec:
    """Declarative Silver -> Gold transformation rule for a single cataloged indicator."""

    kind: str  # level | yoy | rolling_3m_yoy | spread_level | spread_yoy | product | ratio | basket_3m_yoy | spread_yoy_asof
    series_a: str
    series_b: str | None = None
    target_base_a: str = "NA"
    target_base_b: str = "NA"
    scale: float = 1.0  # e.g., 100.0 for bps spread
    backfill_series: str | None = None  # Official pre-2016/2000+ historical series spliced strictly before primary start
    backfill_series_b: str | None = None
    backfill_kind: str = "level"  # level | yoy | spread_level_minus_yoy
    backfill_scale: float = 1.0


HIST_FLOOR_DATE = dt.date(2000, 1, 1)


# Complete 94-indicator Silver -> Gold mapping covering Domains 1 through 9
INDICATOR_SPECS: dict[str, IndicatorSpec] = {
    # Domain 1: Growth, Activity & Capex
    "D1_01_GDP_GVA_DEFLATOR": IndicatorSpec(
        "yoy", "MOSPI_GDP_NOMINAL_Q", target_base_a="2022-23",
        backfill_series="FRED_INDIA_GDP_NOM_Q", backfill_kind="yoy",
    ),
    "D1_02_CORE_HEAVY_CAPEX": IndicatorSpec("basket_3m_yoy", "EAI_CORE_STEEL", "EAI_CORE_CEMENT", "2022-23", "2022-23"),
    "D1_03_IIP_USE_BASED": IndicatorSpec(
        "yoy", "MOSPI_IIP_CAPITAL_GOODS", target_base_a="2022-23",
        backfill_series="FRED_INDIA_IIP_M", backfill_kind="yoy",
    ),
    "D1_04_CAP_UTIL_OBICUS_PMI": IndicatorSpec("level", "RBI_OBICUS_CAP_UTIL"),
    "D1_05_PARIVESH_ORDER_WINS": IndicatorSpec("level", "PARIVESH_EC_CLEARANCES_COUNT"),
    "D1_06_PEAK_POWER_DEMAND": IndicatorSpec("level", "GRID_INDIA_PEAK_DEMAND_MW"),
    "D1_07_FREIGHT_PULSE": IndicatorSpec("level", "NPCI_FASTAG_VOL"),
    "D1_08_CAP_GOODS_IMPORTS": IndicatorSpec("level", "MOCI_IMPORTS_HS84_USD_MN"),
    "D1_09_DIESEL_BITUMEN": IndicatorSpec("level", "PPAC_DIESEL_CONSUMPTION_TMT"),
    "D1_10_FORMAL_HIRING": IndicatorSpec("level", "MOSPI_PLFS_URBAN_WPR_PCT"),
    # Domain 2: Consumption & Household
    "D2_01_VAHAN_RETAIL_AUTO": IndicatorSpec("level", "VAHAN_2W_REGISTRATIONS"),
    "D2_02_RURAL_WAGES_MGNREGA": IndicatorSpec("level", "LABOUR_CPI_AL_YOY", target_base_a="2019"),
    "D2_03_RESERVOIR_RAIN_SOWING": IndicatorSpec("level", "CWC_RESERVOIR_PCT_10Y_AVG"),
    "D2_04_DIGITAL_DISCRETIONARY": IndicatorSpec("level", "NPCI_UPI_VAL"),
    "D2_05_URBAN_SENTIMENT_UCCS": IndicatorSpec("level", "RBI_UCCS_FEI"),
    "D2_06_HOUSING_CYCLE": IndicatorSpec("yoy", "FRED_INDIA_HPI_NOM_Q"),
    "D2_07_DISCRETIONARY_SERVICES": IndicatorSpec("level", "DGCA_DOMESTIC_PAX"),
    "D2_08_PETROL_CONSUMPTION": IndicatorSpec("level", "PPAC_PETROL_CONSUMPTION_TMT"),
    "D2_09_PERSONAL_INCOME_TAX": IndicatorSpec("level", "CGA_NET_TAX_REVENUE_CR"),
    "D2_10_GOLD_LOANS_VS_PRICE": IndicatorSpec("yoy", "WB_CMO_GOLD_USD"),
    # Domain 3: Inflation & Prices
    "D3_01_CPI_HEADLINE_CORE": IndicatorSpec(
        "level", "MOSPI_CPI_YOY_COMBINED_GENERAL", target_base_a="2024",
        backfill_series="FRED_INDIA_CPI_M", backfill_kind="yoy",
    ),
    "D3_02_DAILY_FOOD_RETAIL": IndicatorSpec("level", "MOSPI_CPI_YOY_COMBINED_CONSUMER_FOOD_PRICE", target_base_a="2012"),
    "D3_03_MANDI_ARRIVALS_PRICES": IndicatorSpec("level", "AGMARKNET_MODAL_PRICE"),
    "D3_04_WPI_MFG_VS_CORE_CPI": IndicatorSpec(
        "yoy_a_minus_level_b", "EAI_WPI_MANUFACTURED", "MOSPI_CPI_YOY_COMBINED_GENERAL", "2022-23", "2024", scale=100.0
    ),
    "D3_05_SPF_1Y_CPI_FORECAST": IndicatorSpec("level", "RBI_SPF_1Y_CPI"),
    "D3_06_ADMIN_ENERGY_PASSTHROUGH": IndicatorSpec(
        "spread_yoy_asof", "EAI_WPI_FUEL_POWER", "FRED_DCOILBRENTEU", "2022-23", "NA"
    ),
    "D3_07_DOMESTIC_IND_INPUTS": IndicatorSpec("yoy", "EAI_WPI_MFG_BASIC_METALS", target_base_a="2022-23"),
    "D3_08_CPI_IW_AL_VS_URBAN": IndicatorSpec(
        "level", "LABOUR_CPI_IW_YOY", target_base_a="2016",
        backfill_series="FRED_INDIA_CPI_M", backfill_kind="yoy",
    ),
    "D3_09_IMPORTED_INFLATION": IndicatorSpec("yoy", "WB_CMO_IDX_NON_ENERGY", target_base_a="2010"),
    "D3_10_FCI_FOODGRAIN_STOCKS": IndicatorSpec("level", "FCI_CENTRAL_POOL_WHEAT_LMT"),
    # Domain 4: Monetary Policy, Liquidity & Rates
    "D4_01_REAL_POLICY_RATE": IndicatorSpec(
        "spread_level", "RBI_POLICY_REPO_RATE", "MOSPI_CPI_YOY_COMBINED_GENERAL", "NA", "2012",
        backfill_series="FRED_INDIA_CALL_RATE_M", backfill_series_b="FRED_INDIA_CPI_M",
        backfill_kind="spread_level_minus_yoy",
    ),
    "D4_02_DURABLE_LIQUIDITY_NDTL": IndicatorSpec("level", "RBI_DURABLE_LIQUIDITY_PCT_NDTL"),
    "D4_03_MONEY_SUPPLY_M0_M1_M2": IndicatorSpec(
        "level", "RBI_M1_YOY",
        backfill_series="FRED_INDIA_M1_M", backfill_kind="yoy",
    ),
    "D4_04_GSEC_CURVE_SLOPE": IndicatorSpec("level", "INDIA_GSEC_10Y_MONTHLY"),
    "D4_05_CP_CD_TBILL_SPREAD": IndicatorSpec("level", "FBIL_TBILL_91D"),
    "D4_06_WACR_TREPS_CORRIDOR": IndicatorSpec(
        "spread_level",
        "CCIL_WACR_CALL_MONEY",
        "RBI_POLICY_REPO_RATE",
        scale=100.0,
        backfill_series="FRED_INDIA_CALL_RATE_M",
        backfill_kind="spread_vs_b",
        backfill_scale=100.0,
    ),
    "D4_07_RATE_TRANSMISSION": IndicatorSpec("level", "RBI_FRESH_WALR"),
    "D4_08_RBI_FWD_BOOK_OMO_M0": IndicatorSpec("level", "RBI_NET_FX_FORWARD_BOOK"),
    "D4_09_FX_HEDGED_CARRY": IndicatorSpec("spread_level", "INDIA_GSEC_10Y_MONTHLY", "FRED_DGS10"),
    "D4_10_CIC_GROWTH": IndicatorSpec("level", "RBI_CIC_YOY"),
    # Domain 5: Banking & Credit Cycle
    "D5_01_SCB_CREDIT_DEPOSIT_CD": IndicatorSpec("level", "RBI_SCB_CD_RATIO"),
    "D5_02_SECTORAL_CREDIT_REAL_MFG": IndicatorSpec("level", "RBI_CREDIT_INDUSTRY_YOY"),
    "D5_03_UNSECURED_RETAIL_GAP": IndicatorSpec("level", "RBI_UNSECURED_RETAIL_GAP"),
    "D5_04_NBFC_CREDIT_MATURITY_WALL": IndicatorSpec("level", "RBI_CREDIT_NBFC_YOY"),
    "D5_05_CORP_BOND_SPREADS": IndicatorSpec("level", "RBI_CP_OUTSTANDING_CR"),
    "D5_06_RATING_ACTIONS_INC": IndicatorSpec("level", "CRA_UPGRADE_DOWNGRADE_RATIO"),
    "D5_07_NACH_RETURN_RATES": IndicatorSpec("level", "NPCI_NACH_VAL"),
    "D5_08_BANK_ASSET_QUALITY_GNPA": IndicatorSpec("level", "BASEL_SYSTEM_GNPA_PCT"),
    "D5_09_CET1_HEADROOM": IndicatorSpec("level", "BASEL_SYSTEM_CET1_PCT"),
    "D5_10_BASEL_SECTOR_EXPOSURE": IndicatorSpec("ratio", "RBI_CREDIT_MANUFACTURING", "RBI_NON_FOOD_CREDIT_CR", scale=100.0),
    # Domain 6: Fiscal & Government
    "D6_01_CENTRAL_CAPEX_IEBR": IndicatorSpec("level", "CGA_CENTRAL_CAPEX_PCT_BE"),
    "D6_02_MINISTRY_CAPEX": IndicatorSpec("level", "CGA_CENTRAL_CAPEX_CR"),
    "D6_03_FISCAL_DEFICIT_CAPEX_REVEX": IndicatorSpec("level", "CGA_FISCAL_DEFICIT_PCT_BE"),
    "D6_04_STATE_CAPEX_COMMITTED": IndicatorSpec("level", "CAG_STATE_CAPEX_CR"),
    "D6_05_NET_DIRECT_TAX_BUOYANCY": IndicatorSpec("level", "CGA_DIRECT_TAX_BUOYANCY"),
    "D6_06_NET_DOMESTIC_GST_STATE": IndicatorSpec("level", "GST_NET_DOMESTIC_CR"),
    "D6_07_SUBSIDY_RUN_RATE": IndicatorSpec("spread_level", "CGA_REVENUE_EXPENDITURE_CR", "CGA_INTEREST_PAYMENTS_CR"),
    "D6_08_GEN_GOVT_BORROWING_GDP": IndicatorSpec("level", "RBI_GEN_GOVT_DISBURSEMENTS_CR"),
    "D6_09_SDL_GSEC_SPREAD": IndicatorSpec("level", "FBIL_SDL_10Y_SPREAD_BPS"),
    "D6_10_DISCOM_PRAAPTI_ACS_ARR": IndicatorSpec("level", "PRAAPTI_DISCOM_OVERDUES_CR"),
    # Domain 7: External Sector & Currency
    "D7_01_NONG_TRADE": IndicatorSpec(
        "level", "MOCI_NONG_EXPORTS_USD_MN",
        backfill_series="FRED_INDIA_EXPORTS_M", backfill_kind="level", backfill_scale=1e-6,
    ),
    "D7_02_SERVICES_EXPORTS_GCC": IndicatorSpec("level", "RBI_SERVICES_EXPORTS_USD_MN"),
    "D7_03_EXTERNAL_SOLVENCY_COMPOSITE": IndicatorSpec("level", "RBI_CAD_USD_MN"),
    "D7_04_WEEKLY_FX_RESERVES": IndicatorSpec(
        "level", "RBI_FX_RESERVES_USD_BN",
        backfill_series="FRED_INDIA_FX_RES_M", backfill_kind="level", backfill_scale=1e-3,
    ),
    "D7_05_REER_NEER_CNYINR": IndicatorSpec("ratio", "FRED_DEXINUS", "FRED_DEXCHUS"),
    "D7_06_INDIAN_CRUDE_INR": IndicatorSpec("level", "FRED_DCOILBRENTEU"),
    "D7_07_FDI_GROSS_NET_OUTWARD": IndicatorSpec("level", "DPIIT_FDI_GROSS_INFLOWS_USD_MN"),
    "D7_08_CHINA_DUMPING_DGTR": IndicatorSpec("level", "MOCI_CHINA_IMPORT_SHARE_PCT"),
    "D7_09_ECB_SHORT_TERM_DEBT": IndicatorSpec("level", "RBI_ECB_REGISTRATIONS_USD_MN"),
    "D7_10_GLOBAL_DEMAND_FREIGHT": IndicatorSpec("level", "FRED_DTWEXBGS"),
    # Domain 8: Capital Flows & Market Plumbing
    "D8_01_FPI_FLOWS_SECTOR_WT": IndicatorSpec("level", "NSE_FII_NET_CR"),
    "D8_02_FPI_COUNTRY_AUC": IndicatorSpec("level", "NSDL_FPI_DERIV_OI_CR"),
    "D8_03_GLOBAL_RISK_APPETITE": IndicatorSpec("level", "FRED_DFII10"),
    "D8_04_DAILY_DII_MF_INS": IndicatorSpec("level", "NSE_DII_NET_CR"),
    "D8_05_MF_IMPLIED_FLOWS": IndicatorSpec("level", "AMFI_NAV_MEDIAN_INDEX"),
    "D8_06_SIP_STOPPAGE_REDEMPTION": IndicatorSpec("level", "AMFI_ACTIVE_SCHEMES_COUNT"),
    "D8_07_MF_CASH_SMID_CROWDING": IndicatorSpec("level", "AMFI_ACTIVE_MF_CASH_PCT"),
    "D8_08_NET_SECONDARY_BID": IndicatorSpec("level", "NSE_BLOCK_DEALS_VAL_CR"),
    "D8_09_RETAIL_LEVERAGE_MTF_FO": IndicatorSpec("level", "NSE_MTF_EOD_OUTSTANDING_CR"),
    "D8_10_DEMAT_ADDITIONS": IndicatorSpec("level", "CDSL_NSDL_DEMAT_ADDITIONS"),
    # Domain 9: Corporate Fundamentals & Valuation
    "D9_01_N500_CORE_EARNINGS": IndicatorSpec("level", "XBRL_CORE_PAT_TOTAL"),
    "D9_02_PAT_GDP_MCAP_GDP": IndicatorSpec("level", "XBRL_UNIVERSE_PAT_TOTAL"),
    "D9_03_EARNINGS_QUALITY_CFO": IndicatorSpec("level", "XBRL_CORE_CFO_EBITDA"),
    "D9_04_LEVERAGE_ICR_CAPTIER": IndicatorSpec("level", "XBRL_CORE_ICR"),
    "D9_05_CAPEX_PROFIT_QUADRANT": IndicatorSpec("level", "XBRL_CWIP_PAT_RATIO"),
    "D9_06_BYEY_PB_IMPLIED_ROE": IndicatorSpec("level", "NSE_NIFTY50_PB"),
    "D9_07_VALUATION_BREADTH": IndicatorSpec("level", "NSE_NIFTY500_PE"),
    "D9_08_PROMOTER_SELL_PLEDGE": IndicatorSpec("level", "XBRL_PROMOTER_PLEDGE_PCT"),
    "D9_09_PROMOTER_BUY_CLUSTERS": IndicatorSpec("level", "NSE_PROMOTER_BUY_CLUSTERS"),
    "D9_10_CONCALL_DIFFUSION": IndicatorSpec("level", "CONCALL_DIFFUSION_NET"),
    "D9_11_CAPE_SHILLER_PE": IndicatorSpec("level", "NSE_NIFTY50_PE"),
    "D9_12_BUFFET_MCAP_GDP": IndicatorSpec("ratio_4q_sum", "NSE_TOTAL_MCAP_CR", "MOSPI_GDP_NOMINAL_Q", "NA", "2022-23", scale=100.0),
    "D9_13_NIFTY_FWD_PE_1Y": IndicatorSpec("implied_fwd_pe", "NSE_NIFTY50_PE", "RBI_SPF_1Y_CPI"),
    "D9_14_BYEY_SPREAD": IndicatorSpec("byey_spread", "NSE_NIFTY50_EARNINGS_YIELD", "INDIA_GSEC_10Y_MONTHLY", scale=100.0),
}


def auto_register_base_links(store: MacroStore) -> int:
    """
    Detect any index-level series in `fact_observations` that have overlapping dates across two
    official base years (e.g., 2011-12 -> 2022-23) and register ratio-splicing factors in
    `dim_base_links`. Excludes percentage/YoY rate series, which must never be ratio-spliced.
    """
    store.con.execute(
        """
        DELETE FROM dim_base_links
        WHERE UPPER(series_id) LIKE '%_YOY%'
           OR UPPER(series_id) LIKE '%_PCT%'
           OR UPPER(series_id) LIKE '%_RATE%'
        """
    )
    pairs = store.con.execute(
        """
        SELECT
            a.series_id,
            a.base_year AS old_base,
            b.base_year AS new_base,
            MIN(a.obs_date) AS ov_start,
            MAX(a.obs_date) AS ov_end,
            COUNT(*) AS ov_points
        FROM (
            SELECT DISTINCT series_id, obs_date, base_year
            FROM fact_observations
            WHERE base_year != 'NA'
              AND UPPER(series_id) NOT LIKE '%_YOY%'
              AND UPPER(series_id) NOT LIKE '%_PCT%'
              AND UPPER(series_id) NOT LIKE '%_RATE%'
        ) a
        JOIN (
            SELECT DISTINCT series_id, obs_date, base_year
            FROM fact_observations
            WHERE base_year != 'NA'
              AND UPPER(series_id) NOT LIKE '%_YOY%'
              AND UPPER(series_id) NOT LIKE '%_PCT%'
              AND UPPER(series_id) NOT LIKE '%_RATE%'
        ) b
          ON a.series_id = b.series_id
         AND a.obs_date = b.obs_date
         AND a.base_year < b.base_year
        GROUP BY 1, 2, 3
        HAVING COUNT(*) >= 1
        """
    ).fetchall()

    registered = 0
    for s_id, old_b, new_b, ov_start, ov_end, _cnt in pairs:
        try:
            store.register_base_link(
                series_id=s_id,
                old_base_year=old_b,
                new_base_year=new_b,
                overlap_start=ov_start,
                overlap_end=ov_end,
                method_note="Auto-registered overlap ratio splice",
            )
            registered += 1
        except ValueError as exc:
            logger.warning("Skipping base link %s (%s->%s): %s", s_id, old_b, new_b, exc)
    return registered


def _yoy_periods(freq: str) -> int:
    primary = freq.split("/")[0].strip()
    return {"Q": 4, "M": 12, "Bi-M": 6, "W": 52, "F": 26, "D": 252, "H": 2, "A": 1}.get(primary, 12)


def _delta_3m_periods(freq: str) -> int:
    primary = freq.split("/")[0].strip()
    return {"Q": 1, "M": 3, "Bi-M": 2, "W": 13, "F": 6, "D": 63, "H": 1, "A": 1}.get(primary, 3)


def _cadence_buffer_days(freq: str) -> int:
    """Natural reporting-interval buffer so an indicator is not flagged stale mid-cycle."""
    primary = freq.split("/")[0].strip()
    return {
        "D": 5,
        "W": 7,
        "F": 15,
        "M": 32,
        "Bi-M": 62,
        "Q": 92,
        "H": 185,
        "A": 366,
    }.get(primary, 32)


def _compute_raw_series(store: MacroStore, spec: IndicatorSpec, native_freq: str) -> pd.DataFrame:
    """Return DataFrame(obs_date, value_latest, value_first_print) for `spec`."""
    df_a = store.get_spliced_series(spec.series_a, target_base_year=spec.target_base_a)
    if df_a.empty:
        return pd.DataFrame(columns=["obs_date", "value_latest", "value_first_print"])
    df_a["obs_date"] = pd.to_datetime(df_a["obs_date"]).dt.date
    df_a = df_a.sort_values("obs_date").reset_index(drop=True)

    yoy_lag = _yoy_periods(native_freq)

    if spec.kind == "level":
        out = df_a[["obs_date", "value_latest", "value_first_print"]].copy()
        out["value_latest"] *= spec.scale
        out["value_first_print"] *= spec.scale
        return out

    if spec.kind == "yoy":
        out = df_a[["obs_date", "value_latest", "value_first_print"]].copy()
        out["value_latest"] = out["value_latest"].pct_change(yoy_lag) * 100.0
        out["value_first_print"] = out["value_first_print"].pct_change(yoy_lag) * 100.0
        return out.dropna(subset=["value_latest"]).reset_index(drop=True)

    if not spec.series_b:
        return pd.DataFrame(columns=["obs_date", "value_latest", "value_first_print"])

    df_b = store.get_spliced_series(spec.series_b, target_base_year=spec.target_base_b)
    if df_b.empty:
        return pd.DataFrame(columns=["obs_date", "value_latest", "value_first_print"])
    df_b["obs_date"] = pd.to_datetime(df_b["obs_date"]).dt.date
    df_b = df_b.sort_values("obs_date").reset_index(drop=True)

    if spec.kind == "basket_3m_yoy":
        merged = pd.merge(df_a, df_b, on="obs_date", suffixes=("_a", "_b")).sort_values("obs_date")
        merged["val_l"] = 0.5 * (merged["value_latest_a"] + merged["value_latest_b"])
        merged["val_f"] = 0.5 * (merged["value_first_print_a"] + merged["value_first_print_b"])
        merged["ma3_l"] = merged["val_l"].rolling(3).mean()
        merged["ma3_f"] = merged["val_f"].rolling(3).mean()
        merged["value_latest"] = merged["ma3_l"].pct_change(yoy_lag) * 100.0
        merged["value_first_print"] = merged["ma3_f"].pct_change(yoy_lag) * 100.0
        return merged[["obs_date", "value_latest", "value_first_print"]].dropna(subset=["value_latest"]).reset_index(drop=True)

    if spec.kind == "spread_yoy":
        a = df_a.copy()
        b = df_b.copy()
        a["yoy_l"] = a["value_latest"].pct_change(yoy_lag) * 100.0
        a["yoy_f"] = a["value_first_print"].pct_change(yoy_lag) * 100.0
        b["yoy_l"] = b["value_latest"].pct_change(yoy_lag) * 100.0
        b["yoy_f"] = b["value_first_print"].pct_change(yoy_lag) * 100.0
        merged = pd.merge(a[["obs_date", "yoy_l", "yoy_f"]], b[["obs_date", "yoy_l", "yoy_f"]], on="obs_date", suffixes=("_a", "_b"))
        merged["value_latest"] = (merged["yoy_l_a"] - merged["yoy_l_b"]) * spec.scale
        merged["value_first_print"] = (merged["yoy_f_a"] - merged["yoy_f_b"]) * spec.scale
        return merged[["obs_date", "value_latest", "value_first_print"]].dropna(subset=["value_latest"]).reset_index(drop=True)

    # Align on nearest prior date for mixed-frequency pairs (e.g., Monthly India 10Y vs Daily US 10Y)
    a_dt = df_a.assign(_dt=pd.to_datetime(df_a["obs_date"])).sort_values("_dt")
    b_dt = df_b.assign(_dt=pd.to_datetime(df_b["obs_date"])).sort_values("_dt")
    merged = pd.merge_asof(
        a_dt, b_dt[["_dt", "value_latest", "value_first_print"]],
        on="_dt", direction="backward", suffixes=("_a", "_b"),
    ).dropna(subset=["value_latest_a", "value_latest_b"])

    if spec.kind == "spread_level":
        merged["value_latest"] = (merged["value_latest_a"] - merged["value_latest_b"]) * spec.scale
        merged["value_first_print"] = (merged["value_first_print_a"] - merged["value_first_print_b"]) * spec.scale
    elif spec.kind == "product":
        merged["value_latest"] = merged["value_latest_a"] * merged["value_latest_b"] * spec.scale
        merged["value_first_print"] = merged["value_first_print_a"] * merged["value_first_print_b"] * spec.scale
    elif spec.kind == "yoy_a_minus_level_b":
        a_yoy = df_a.copy().sort_values("obs_date")
        a_yoy["yoy_l"] = a_yoy["value_latest"].pct_change(yoy_lag) * 100.0
        a_yoy["yoy_f"] = a_yoy["value_first_print"].pct_change(yoy_lag) * 100.0
        a_yoy = a_yoy.dropna(subset=["yoy_l"]).assign(_dt=pd.to_datetime(a_yoy["obs_date"])).sort_values("_dt")
        m_yl = pd.merge_asof(
            a_yoy, b_dt[["_dt", "value_latest", "value_first_print"]],
            on="_dt", direction="backward", suffixes=("_a", "_b"),
        ).dropna(subset=["yoy_l", "value_latest_b"])
        m_yl["value_latest"] = (m_yl["yoy_l"] - m_yl["value_latest_b"]) * spec.scale
        m_yl["value_first_print"] = (m_yl["yoy_f"] - m_yl["value_first_print_b"]) * spec.scale
        return m_yl[["obs_date", "value_latest", "value_first_print"]].reset_index(drop=True)
    elif spec.kind == "ratio":
        merged = merged[merged["value_latest_b"] != 0]
        merged["value_latest"] = (merged["value_latest_a"] / merged["value_latest_b"]) * spec.scale
        merged["value_first_print"] = (merged["value_first_print_a"] / merged["value_first_print_b"]) * spec.scale
    elif spec.kind == "ratio_4q_sum":
        b_roll = df_b.copy().sort_values("obs_date")
        b_roll["sum4_l"] = b_roll["value_latest"].rolling(4).sum()
        b_roll["sum4_f"] = b_roll["value_first_print"].rolling(4).sum()
        b_roll = b_roll.dropna(subset=["sum4_l"]).assign(_dt=pd.to_datetime(b_roll["obs_date"])).sort_values("_dt")
        m4 = pd.merge_asof(
            a_dt, b_roll[["_dt", "sum4_l", "sum4_f"]], on="_dt", direction="backward"
        ).dropna(subset=["value_latest", "sum4_l"])
        m4 = m4[m4["sum4_l"] != 0]
        m4["value_latest"] = (m4["value_latest"] / m4["sum4_l"]) * spec.scale
        m4["value_first_print"] = (m4["value_first_print"] / m4["sum4_f"]) * spec.scale
        return m4[["obs_date", "value_latest", "value_first_print"]].reset_index(drop=True)
    elif spec.kind == "implied_fwd_pe":
        # RBI-SPF Implied 1Y Forward P/E = Trailing Nifty 50 P/E / (1 + (Real GDP trend 7.0% + RBI SPF 1Y CPI) / 100)
        # Uses nearest/backward ASOF alignment so daily Nifty 50 P/E updates Forward P/E every trading day.
        m_fpe = pd.merge_asof(
            a_dt, b_dt[["_dt", "value_latest", "value_first_print"]],
            on="_dt", direction="nearest", suffixes=("_pe", "_cpi"),
        ).dropna(subset=["value_latest_pe", "value_latest_cpi"])
        g_l = 1.0 + (7.0 + m_fpe["value_latest_cpi"]) / 100.0
        g_f = 1.0 + (7.0 + m_fpe["value_first_print_cpi"]) / 100.0
        m_fpe["value_latest"] = (m_fpe["value_latest_pe"] / g_l).round(2)
        m_fpe["value_first_print"] = (m_fpe["value_first_print_pe"] / g_f).round(2)
        return m_fpe[["obs_date", "value_latest", "value_first_print"]].reset_index(drop=True)
    elif spec.kind == "byey_spread":
        # Put daily Nifty Earnings Yield on the left, ASOF-join combined G-Sec 10Y (monthly + daily FBIL)
        fbil_df = store.get_spliced_series("FBIL_GSEC_10Y", target_base_year="NA")
        gsec_frames = [df_b[["obs_date", "value_latest", "value_first_print"]]]
        if not fbil_df.empty:
            fbil_df["obs_date"] = pd.to_datetime(fbil_df["obs_date"]).dt.date
            gsec_frames.append(fbil_df[["obs_date", "value_latest", "value_first_print"]])
        gsec_all = (
            pd.concat(gsec_frames, ignore_index=True)
            .drop_duplicates(subset=["obs_date"], keep="last")
            .assign(_dt=lambda d: pd.to_datetime(d["obs_date"]))
            .sort_values("_dt")
        )
        m_byey = pd.merge_asof(
            a_dt, gsec_all[["_dt", "value_latest", "value_first_print"]],
            on="_dt", direction="backward", suffixes=("_ey", "_gsec"),
        ).dropna(subset=["value_latest_ey", "value_latest_gsec"])
        m_byey["value_latest"] = (m_byey["value_latest_gsec"] - m_byey["value_latest_ey"]) * spec.scale
        m_byey["value_first_print"] = (m_byey["value_first_print_gsec"] - m_byey["value_first_print_ey"]) * spec.scale
        return m_byey[["obs_date", "value_latest", "value_first_print"]].reset_index(drop=True)
    elif spec.kind == "spread_yoy_asof":
        # Monthly series A YoY minus daily/monthly series B YoY aligned via ASOF (e.g., WPI Fuel YoY - Brent YoY)
        a_yoy = df_a.copy().sort_values("obs_date")
        a_yoy["yoy_l"] = a_yoy["value_latest"].pct_change(yoy_lag) * 100.0
        a_yoy["yoy_f"] = a_yoy["value_first_print"].pct_change(yoy_lag) * 100.0
        a_yoy = a_yoy.dropna(subset=["yoy_l"]).assign(_dt=pd.to_datetime(a_yoy["obs_date"])).sort_values("_dt")
        # Aggregate B to month-end if denser than monthly so 12M YoY is exact
        b_m = df_b.copy()
        b_m["_ym"] = pd.to_datetime(b_m["obs_date"]).dt.to_period("M")
        b_m = b_m.sort_values("obs_date").groupby("_ym", as_index=False).last()
        b_m = b_m.sort_values("obs_date").reset_index(drop=True)
        b_m["yoy_l"] = b_m["value_latest"].pct_change(12) * 100.0
        b_m["yoy_f"] = b_m["value_first_print"].pct_change(12) * 100.0
        b_m = b_m.dropna(subset=["yoy_l"]).assign(_dt=pd.to_datetime(b_m["obs_date"])).sort_values("_dt")
        m_sy = pd.merge_asof(
            a_yoy, b_m[["_dt", "yoy_l", "yoy_f"]],
            on="_dt", direction="backward", suffixes=("_a", "_b"),
        ).dropna(subset=["yoy_l_a", "yoy_l_b"])
        m_sy["value_latest"] = (m_sy["yoy_l_a"] - m_sy["yoy_l_b"]) * spec.scale
        m_sy["value_first_print"] = (m_sy["yoy_f_a"] - m_sy["yoy_f_b"]) * spec.scale
        return m_sy[["obs_date", "value_latest", "value_first_print"]].reset_index(drop=True)
    else:
        raise ValueError(f"Unsupported indicator spec kind: {spec.kind}")

    return merged[["obs_date", "value_latest", "value_first_print"]].reset_index(drop=True)


def _attach_historical_backfill(
    store: MacroStore,
    primary_df: pd.DataFrame,
    spec: IndicatorSpec,
    native_freq: str,
) -> pd.DataFrame:
    """
    Prepend official 2000+ historical observations strictly prior to the earliest primary
    observation date so long-run regime charts span 2000-2026 without altering any current print.
    """
    if not spec.backfill_series:
        return primary_df
    df_h = store.get_spliced_series(spec.backfill_series, target_base_year="NA")
    if df_h.empty:
        return primary_df
    df_h["obs_date"] = pd.to_datetime(df_h["obs_date"]).dt.date
    df_h = df_h.sort_values("obs_date").reset_index(drop=True)
    yoy_lag = _yoy_periods(native_freq)

    if spec.backfill_kind == "yoy":
        df_h["value_latest"] = df_h["value_latest"].pct_change(yoy_lag) * 100.0
        df_h["value_first_print"] = df_h["value_first_print"].pct_change(yoy_lag) * 100.0
        hist_out = df_h[["obs_date", "value_latest", "value_first_print"]].dropna(subset=["value_latest"])
    elif spec.backfill_kind == "spread_level_minus_yoy" and spec.backfill_series_b:
        df_hb = store.get_spliced_series(spec.backfill_series_b, target_base_year="NA")
        if df_hb.empty:
            return primary_df
        df_hb["obs_date"] = pd.to_datetime(df_hb["obs_date"]).dt.date
        df_hb = df_hb.sort_values("obs_date").reset_index(drop=True)
        df_hb["yoy_l"] = df_hb["value_latest"].pct_change(12) * 100.0
        df_hb["yoy_f"] = df_hb["value_first_print"].pct_change(12) * 100.0
        df_hb = df_hb.dropna(subset=["yoy_l"]).assign(_dt=pd.to_datetime(df_hb["obs_date"])).sort_values("_dt")
        ha_dt = df_h.assign(_dt=pd.to_datetime(df_h["obs_date"])).sort_values("_dt")
        m_h = pd.merge_asof(
            ha_dt, df_hb[["_dt", "yoy_l", "yoy_f"]], on="_dt", direction="backward"
        ).dropna(subset=["value_latest", "yoy_l"])
        m_h["value_latest"] = (m_h["value_latest"] - m_h["yoy_l"]) * spec.backfill_scale
        m_h["value_first_print"] = (m_h["value_first_print"] - m_h["yoy_f"]) * spec.backfill_scale
        hist_out = m_h[["obs_date", "value_latest", "value_first_print"]]
    elif spec.backfill_kind == "spread_vs_b" and spec.series_b:
        df_b = store.get_spliced_series(spec.series_b, target_base_year=spec.target_base_b)
        if df_b.empty:
            return primary_df
        df_b["obs_date"] = pd.to_datetime(df_b["obs_date"]).dt.date
        a_dt = df_h.assign(_dt=pd.to_datetime(df_h["obs_date"])).sort_values("_dt")
        b_dt = df_b.assign(_dt=pd.to_datetime(df_b["obs_date"])).sort_values("_dt")
        m_sb = pd.merge_asof(
            a_dt,
            b_dt[["_dt", "value_latest", "value_first_print"]],
            on="_dt",
            direction="backward",
            suffixes=("_a", "_b"),
        ).dropna(subset=["value_latest_a", "value_latest_b"])
        hist_out = m_sb[["obs_date"]].copy()
        hist_out["value_latest"] = (m_sb["value_latest_a"] - m_sb["value_latest_b"]) * spec.backfill_scale
        hist_out["value_first_print"] = (m_sb["value_first_print_a"] - m_sb["value_first_print_b"]) * spec.backfill_scale
    else:
        hist_out = df_h[["obs_date", "value_latest", "value_first_print"]].copy()
        hist_out["value_latest"] *= spec.backfill_scale
        hist_out["value_first_print"] *= spec.backfill_scale

    hist_out = hist_out[hist_out["obs_date"] >= HIST_FLOOR_DATE]
    if primary_df.empty:
        return hist_out.reset_index(drop=True)
    cutoff = primary_df["obs_date"].min()
    hist_out = hist_out[hist_out["obs_date"] < cutoff]
    if hist_out.empty:
        return primary_df
    return pd.concat([hist_out, primary_df], ignore_index=True).sort_values("obs_date").reset_index(drop=True)


def _enrich_gold_stats(
    df: pd.DataFrame,
    *,
    indicator_id: str,
    native_freq: str,
    expected_lag_days: int,
    as_of_date: dt.date,
) -> pd.DataFrame:
    """Compute delta_3m, 20Y z-score, 20Y & Post-2016 percentiles, data_age_days, and is_stale."""
    if df.empty:
        return df

    out = df.copy().sort_values("obs_date").reset_index(drop=True)
    primary_freq = native_freq.split("/")[0].strip()
    out["indicator_id"] = indicator_id
    out["fy_label"] = [indian_fy_label(d, primary_freq) for d in out["obs_date"]]
    out["revision_delta"] = out["value_latest"] - out["value_first_print"]
    out["delta_3m"] = out["value_latest"] - out["value_latest"].shift(_delta_3m_periods(native_freq))

    # 20-year trailing distribution (relative to latest date in series)
    cutoff_20y = as_of_date - dt.timedelta(days=365 * 20)
    vals_20y = out.loc[out["obs_date"] >= cutoff_20y, "value_latest"].dropna()
    if len(vals_20y) < 2:
        vals_20y = out["value_latest"].dropna()
    mean_20y = float(vals_20y.mean()) if len(vals_20y) else 0.0
    std_20y = float(vals_20y.std(ddof=0)) if len(vals_20y) >= 2 else 0.0

    if std_20y > 1e-12:
        out["zscore_20y"] = (out["value_latest"] - mean_20y) / std_20y
    else:
        out["zscore_20y"] = 0.0

    vals_20y_sorted = vals_20y.sort_values().to_numpy()
    vals_p16_sorted = out.loc[out["obs_date"] >= POST_2016_START, "value_latest"].dropna().sort_values().to_numpy()

    def _pctile(v: float, arr: Any) -> float | None:
        if len(arr) == 0 or pd.isna(v):
            return None
        return round(float((arr <= v).mean() * 100.0), 2)

    out["pctile_20y"] = [_pctile(v, vals_20y_sorted) for v in out["value_latest"]]
    out["pctile_post2016"] = [_pctile(v, vals_p16_sorted) for v in out["value_latest"]]
    out["data_age_days"] = [max(0, (as_of_date - d).days) for d in out["obs_date"]]
    stale_threshold = int(expected_lag_days) + _cadence_buffer_days(native_freq)
    out["is_stale"] = out["data_age_days"] > stale_threshold

    return out[
        [
            "indicator_id",
            "obs_date",
            "fy_label",
            "value_latest",
            "value_first_print",
            "revision_delta",
            "delta_3m",
            "zscore_20y",
            "pctile_20y",
            "pctile_post2016",
            "data_age_days",
            "is_stale",
        ]
    ]


def build_gold_indicators(
    db_path: str | Path = "data/macro.duckdb",
    *,
    catalog_path: Path = DEFAULT_CATALOG_PATH,
    as_of_date: dt.date | None = None,
) -> dict[str, Any]:
    """
    Compute all available Gold indicators out of the 94 cataloged indicators and upsert
    them into `fact_indicators_gold`. Returns summary stats.
    """
    as_of = as_of_date or dt.date.today()
    with catalog_path.open("r", encoding="utf-8") as fh:
        catalog = yaml.safe_load(fh)
    indicators = catalog.get("indicators", [])

    store = MacroStore(db_path)
    computed_ids: list[str] = []
    pending_ids: list[str] = []
    total_gold_rows = 0

    try:
        links_added = auto_register_base_links(store)
        logger.info("Auto-registered %d overlap base-year splicing links", links_added)

        for ind in indicators:
            ind_id = ind["indicator_id"]
            spec = INDICATOR_SPECS.get(ind_id)
            if spec is None:
                pending_ids.append(ind_id)
                continue

            raw_df = _compute_raw_series(store, spec, ind["native_freq"])
            raw_df = _attach_historical_backfill(store, raw_df, spec, ind["native_freq"])
            if raw_df.empty:
                pending_ids.append(ind_id)
                continue

            gold_df = _enrich_gold_stats(
                raw_df,
                indicator_id=ind_id,
                native_freq=ind["native_freq"],
                expected_lag_days=int(ind["expected_lag_days"]),
                as_of_date=as_of,
            )

            store.con.register("_gold_stage", gold_df)
            try:
                store.con.execute(
                    """
                    INSERT OR REPLACE INTO fact_indicators_gold (
                        indicator_id, obs_date, fy_label, value_latest, value_first_print,
                        revision_delta, delta_3m, zscore_20y, pctile_20y, pctile_post2016,
                        data_age_days, is_stale
                    )
                    SELECT
                        indicator_id, obs_date, fy_label, value_latest, value_first_print,
                        revision_delta, delta_3m, zscore_20y, pctile_20y, pctile_post2016,
                        data_age_days, is_stale
                    FROM _gold_stage
                    """
                )
            finally:
                store.con.unregister("_gold_stage")

            computed_ids.append(ind_id)
            total_gold_rows += len(gold_df)
    finally:
        store.close()

    logger.info(
        "Gold build complete: %d/%d indicators populated (%d total Gold rows, %d pending upstream Silver feeds)",
        len(computed_ids),
        len(indicators),
        total_gold_rows,
        len(pending_ids),
    )
    return {
        "total_catalog_indicators": len(indicators),
        "computed_count": len(computed_ids),
        "pending_count": len(pending_ids),
        "computed_ids": computed_ids,
        "pending_ids": pending_ids,
        "total_gold_rows": total_gold_rows,
    }


if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)-7s | %(message)s")
    summary = build_gold_indicators()
    print(
        f"Gold Indicators Built: {summary['computed_count']}/{summary['total_catalog_indicators']} "
        f"| Rows: {summary['total_gold_rows']}"
    )
