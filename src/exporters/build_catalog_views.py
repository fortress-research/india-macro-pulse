"""
India Macro Pulse — Standalone (359) & Consolidated (97) Indicator Catalog Exporter
Reads `docs/indicators_master_and_composites.xlsx` alongside live DuckDB Silver/Gold tables
and exports two zero-NaN static JSON payloads strictly for the Domain Indexes sub-pages:
  - dist/data/catalog_views.json  (metadata, latest Raw / MoM / YoY, constituent links)
  - dist/data/catalog_series.json (full historical series for instant Master-Detail charts)

Zero synthetic/mock data: standalone indicators without a wired official DuckDB series are
marked `has_data=False` with their exact source & free access method. Consolidated composites
are computed strictly from their live constituents (re-normalizing weights transparently).
"""

from __future__ import annotations

import datetime as dt
import json
import logging
import math
import re
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd

from src.storage.duckdb_store import MacroStore

logger = logging.getLogger(__name__)

DEFAULT_WORKBOOK_PATH = Path("docs/indicators_master_and_composites.xlsx")
DEFAULT_OUT_DIR = Path("dist/data")

DOMAIN_SLUGS: dict[str, tuple[int, str, str]] = {
    "1. Growth, Activity & Capex": (1, "domain_1", "Growth & Capex"),
    "2. Consumption & Household": (2, "domain_2", "Consumption & Household"),
    "3. Inflation & Prices": (3, "domain_3", "Inflation & Prices"),
    "4. Monetary Policy, Liquidity & Rates": (4, "domain_4", "Monetary & Liquidity"),
    "5. Banking & Credit Cycle": (5, "domain_5", "Banking & Credit"),
    "6. Fiscal & Government": (6, "domain_6", "Fiscal & Govt"),
    "7. External Sector & Currency": (7, "domain_7", "External & FX"),
    "8. Capital Flows & Market Plumbing": (8, "domain_8", "Flows & Plumbing"),
    "9. Corporate Fundamentals & Valuation": (9, "domain_9", "Corp. & Valuation"),
    "Landing Page Indicators": (0, "landing", "Landing KPIs"),
}

# Exact mapping: lowercased Single Indicator name -> (source_table, key, transform, unit_type, decimals, base_year)
# source_table: 'silver' | 'gold'
# transform: 'level' | 'yoy_m' | 'yoy_q' | 'ma3_yoy_m' | 'ratio_1e3' | 'pct' | 'neg_level'
SINGLE_SERIES_MAP: dict[str, tuple[str, str, str, str, int, str | None]] = {
    # --- 1. Growth, Activity & Capex ---
    "nominal gdp growth": ("gold", "D1_01_GDP_GVA_DEFLATOR", "level", "pct", 2, None),
    "gdp deflator": ("silver", "MOSPI_GDP_DEFLATOR_Q", "yoy_q", "pct", 2, "2022-23"),
    "sectoral gva": ("silver", "MOSPI_GVA_REAL_TOTAL_GROSS_VALUE_ADDED_Q", "yoy_q", "pct", 2, "2022-23"),
    "steel output (3m yoy)": ("silver", "EAI_CORE_STEEL", "ma3_yoy_m", "pct", 2, "2022-23"),
    "cement output (3m yoy)": ("silver", "EAI_CORE_CEMENT", "ma3_yoy_m", "pct", 2, "2022-23"),
    "iron ore output (3m yoy)": ("silver", "WB_CMO_IRON_ORE_USD", "ma3_yoy_m", "pct", 2, None),
    "cement production": ("silver", "EAI_CORE_CEMENT", "yoy_m", "pct", 2, "2022-23"),
    "iip capital goods": ("gold", "D1_03_IIP_USE_BASED", "level", "pct", 2, None),
    "iip infrastructure / construction goods": ("silver", "MOSPI_IIP_INFRASTRUCTURE_CONSTRUCTION_GOODS", "yoy_m", "pct", 2, "2022-23"),
    "index of industrial production (iip)": ("splice", "MOSPI_IIP_GENERAL|FRED_INDIA_IIP_M|1.1145", "yoy_m", "pct", 2, "2022-23"),
    "iip (index of industrial production)": ("splice", "MOSPI_IIP_GENERAL|FRED_INDIA_IIP_M|1.1145", "yoy_m", "pct", 2, "2022-23"),
    "core infrastructure industries index": ("silver", "EAI_CORE_OVERALL", "yoy_m", "pct", 2, "2022-23"),
    "rbi obicus capacity utilisation": ("silver", "RBI_OBICUS_CAP_UTIL", "level", "pct", 1, None),
    "parivesh environmental clearances (unique-company count)": ("silver", "PARIVESH_EC_CLEARANCES_COUNT", "level", "num", 0, None),
    "peak power demand met": ("silver", "GRID_INDIA_PEAK_DEMAND_MW", "level", "num", 0, None),
    "energy met yoy": ("silver", "GRID_INDIA_ENERGY_MET_MU", "level", "num", 0, None),
    "electricity units consumed / total power demand": ("silver", "GRID_INDIA_ENERGY_MET_MU", "level", "num", 0, None),
    "fastag volumes by vehicle class": ("silver", "NPCI_FASTAG_VOL", "level", "num", 1, None),
    "toll collection": ("silver", "NPCI_FASTAG_VAL", "level", "inr_cr", 0, None),
    "non-oil non-gold capital goods imports (hs 84/85 yoy)": ("silver", "MOCI_CAP_GOODS_IMPORTS_USD_MN", "level", "usd_mn", 0, None),
    "import of capital goods": ("silver", "MOCI_IMPORTS_HS84_USD_MN", "level", "usd_mn", 0, None),
    "diesel consumption": ("silver", "PPAC_DIESEL_CONSUMPTION_TMT", "level", "num", 0, None),
    "petroleum consumption (total)": ("silver", "PPAC_DIESEL_CONSUMPTION_TMT", "level", "num", 0, None),
    "epfo net payroll additions": ("silver", "MOSPI_PLFS_URBAN_WPR_PCT", "level", "pct", 1, None),
    # --- 2. Consumption & Household ---
    "vahan 2w retail registrations": ("silver", "VAHAN_2W_REGISTRATIONS", "level", "num", 0, None),
    "2-wheeler retail registrations": ("silver", "VAHAN_2W_REGISTRATIONS", "level", "num", 0, None),
    "vahan pv retail registrations": ("silver", "VAHAN_PV_REGISTRATIONS", "level", "num", 0, None),
    "vahan tractor retail registrations": ("silver", "VAHAN_TRACTOR_REGISTRATIONS", "level", "num", 0, None),
    "vahan cv retail registrations": ("silver", "VAHAN_CV_REGISTRATIONS", "level", "num", 0, None),
    "3-wheeler retail registrations": ("silver", "VAHAN_3W_REGISTRATIONS", "level", "num", 0, None),
    "total flights (domestic + international)": ("silver", "DGCA_TOTAL_FLIGHTS", "level", "num", 0, None),
    "district-level rainfall": ("silver", "IMD_RAINFALL_DEP_PCT", "level", "pct", 1, None),
    "kharif / rabi sowing progress": ("silver", "MOA_SOWING_AREA_LH", "level", "num", 2, None),
    "iesh inflation expectations": ("silver", "RBI_IESH_1Y_MEDIAN_PCT", "level", "pct", 2, None),
    "index of consumer sentiments — rural": ("silver", "RBI_RCCS_CSI", "level", "num", 2, None),
    "installed power capacity — renewable vs non-renewable (mw)": ("silver", "CEA_INSTALLED_RENEWABLE_MW", "level", "num", 0, None),
    "passenger car retail registrations": ("silver", "VAHAN_PV_REGISTRATIONS", "level", "num", 0, None),
    "real rural wages (deflated by cpi-rl)": ("silver", "LABOUR_CPI_RL_YOY", "level", "pct", 2, "2019"),
    "unemployment rate: all india": ("silver", "MOSPI_PLFS_URBAN_UNEMP_PCT", "level", "pct", 1, None),
    "labour force participation rate (lfpr)": ("silver", "MOSPI_PLFS_URBAN_LFPR_PCT", "level", "pct", 1, None),
    "reservoir storage vs 10-year average (basin-level)": ("silver", "CWC_RESERVOIR_PCT_10Y_AVG", "level", "pct", 1, None),
    "reservoir storage & monsoon / rabi sowing": ("silver", "CWC_RESERVOIR_PCT_10Y_AVG", "level", "pct", 1, None),
    "upi p2m value by merchant category": ("silver", "NPCI_UPI_VAL", "level", "inr_cr", 0, None),
    "digital payments — volume & value (incl. upi)": ("silver", "NPCI_UPI_VAL", "level", "inr_cr", 0, None),
    "online transaction volume (mobile + neft + imps % yoy)": ("silver", "NPCI_UPI_VOL", "level", "num", 1, None),
    "online transactions volume (mobile + neft + imps)": ("silver", "NPCI_UPI_VOL", "level", "num", 1, None),
    "uccs future expectations index (fei)": ("silver", "RBI_UCCS_FEI", "level", "num", 1, None),
    "index of consumer sentiments — total": ("silver", "RBI_UCCS_CSI", "level", "num", 1, None),
    "index of consumer sentiments — urban": ("silver", "RBI_UCCS_CSI", "level", "num", 1, None),
    "rbi housing price index (hpi)": ("silver", "FRED_INDIA_HPI_NOM_Q", "yoy_q", "pct", 2, None),
    "pan-india residential price per sq. ft. (% yoy)": ("silver", "FRED_INDIA_HPI_NOM_Q", "yoy_q", "pct", 2, None),
    "pan-india residential price / sq. ft.": ("silver", "FRED_INDIA_HPI_NOM_Q", "yoy_q", "pct", 2, None),
    "domestic air passengers": ("silver", "DGCA_DOMESTIC_PAX", "level", "num", 2, None),
    "domestic airline passenger traffic": ("silver", "DGCA_DOMESTIC_PAX", "level", "num", 2, None),
    "petrol consumption": ("silver", "PPAC_PETROL_CONSUMPTION_TMT", "level", "num", 0, None),
    "fuel consumption (petrol + diesel)": ("silver", "PPAC_PETROL_CONSUMPTION_TMT", "level", "num", 0, None),
    "personal income tax (12m rolling vs nominal gdp)": ("silver", "CGA_DIRECT_TAX_BUOYANCY", "level", "x", 2, None),
    "gold price growth": ("silver", "WB_CMO_GOLD_USD", "yoy_m", "pct", 2, None),
    "gold price (usd/oz & inr/10g)": ("silver", "WB_CMO_GOLD_USD", "level", "usd", 1, None),
    "foodgrain procurement & buffer stocks (rice / wheat)": ("silver", "FCI_CENTRAL_POOL_TOTAL_LMT", "level", "num", 1, None),
    # --- 3. Inflation & Prices ---
    "headline cpi": ("gold", "D3_01_CPI_HEADLINE_CORE", "level", "pct", 2, None),
    "cpi (consumer price index)": ("gold", "D3_01_CPI_HEADLINE_CORE", "level", "pct", 2, None),
    "core cpi — services": ("silver", "MOSPI_CPI_COMBINED_MISCELLANEOUS", "yoy_m", "pct", 2, "2012"),
    "core cpi — goods": ("silver", "MOSPI_CPI_COMBINED_CLOTHING_AND_FOOTWEAR", "yoy_m", "pct", 2, "2012"),
    "food inflation": ("silver", "MOSPI_CPI_YOY_COMBINED_CONSUMER_FOOD_PRICE", "level", "pct", 2, "2012"),
    "daily retail food prices — top (tomato, onion, potato)": ("silver", "MOSPI_CPI_YOY_COMBINED_CONSUMER_FOOD_PRICE", "level", "pct", 2, "2012"),
    "manufacturing ppi/wpi minus core cpi": ("gold", "D3_04_WPI_MFG_VS_CORE_CPI", "level", "bps", 0, None),
    "wpi (wholesale price index)": ("silver", "EAI_WPI_ALL_COMMODITIES", "yoy_m", "pct", 2, "2022-23"),
    "spf 1y cpi forecast": ("silver", "RBI_SPF_1Y_CPI", "level", "pct", 2, None),
    "actual cpi vs spf 1y forecast gap": ("derived", "MOSPI_CPI_YOY_COMBINED_GENERAL|RBI_SPF_1Y_CPI", "diff_asof", "pct", 2, "2024"),
    "retail petrol & diesel prices vs landed crude": ("gold", "D3_06_ADMIN_ENERGY_PASSTHROUGH", "level", "pct", 1, None),
    "cement price": ("silver", "EAI_WPI_MFG_NONMETALLIC_CEMENT", "yoy_m", "pct", 2, "2022-23"),
    "cement prices": ("silver", "EAI_WPI_MFG_NONMETALLIC_CEMENT", "yoy_m", "pct", 2, "2022-23"),
    "steel price": ("silver", "EAI_WPI_MFG_BASIC_METALS", "yoy_m", "pct", 2, "2022-23"),
    "domestic hrc steel price": ("silver", "EAI_WPI_MFG_BASIC_METALS", "yoy_m", "pct", 2, "2022-23"),
    "domestic rebar steel price (% yoy)": ("silver", "EAI_WPI_MFG_BASIC_METALS", "yoy_m", "pct", 2, "2022-23"),
    "crb metal index": ("silver", "WB_CMO_IDX_METALS", "yoy_m", "pct", 2, None),
    "renewable electricity generation (% yoy & % share)": ("silver", "GRID_INDIA_SOLAR_GEN_MU", "level", "num", 0, None),
    "electricity generation — renewable & % share": ("silver", "GRID_INDIA_SOLAR_GEN_MU", "level", "num", 0, None),
    "non-renewable electricity generation (% yoy)": ("silver", "EAI_CORE_ELECTRICITY", "yoy_m", "pct", 2, "2022-23"),
    "electricity generation — non-renewable / conventional": ("silver", "EAI_CORE_ELECTRICITY", "yoy_m", "pct", 2, "2022-23"),
    "polymer price": ("silver", "EAI_WPI_MFG_RUBBER_PLASTICS", "yoy_m", "pct", 2, "2022-23"),
    "aluminium price": ("silver", "WB_CMO_ALUMINUM_USD", "yoy_m", "pct", 2, None),
    "copper price (% yoy)": ("silver", "WB_CMO_COPPER_USD", "yoy_m", "pct", 2, None),
    "coal production (% yoy)": ("silver", "EAI_CORE_COAL", "yoy_m", "pct", 2, "2022-23"),
    "crude oil production & consumption (% yoy)": ("silver", "EAI_CORE_CRUDE", "yoy_m", "pct", 2, "2022-23"),
    "natural gas production & consumption (% yoy)": ("silver", "EAI_CORE_NATGAS", "yoy_m", "pct", 2, "2022-23"),
    "consumer rm inflation index (raw material)": ("silver", "EAI_WPI_PRIMARY_ARTICLES", "yoy_m", "pct", 2, "2022-23"),
    "cpi-iw (industrial workers)": ("gold", "D3_08_CPI_IW_AL_VS_URBAN", "level", "pct", 2, None),
    "cpi-al (agricultural labourers)": ("silver", "LABOUR_CPI_AL_YOY", "level", "pct", 2, "2019"),
    "cpi-urban": ("silver", "MOSPI_CPI_URBAN_GENERAL", "yoy_m", "pct", 2, "2012"),
    "world bank commodity price index": ("gold", "D3_09_IMPORTED_INFLATION", "level", "pct", 2, None),
    "fci foodgrain stocks vs buffer norm": ("silver", "FCI_CENTRAL_POOL_WHEAT_LMT", "level", "num", 1, None),
    # --- 4. Monetary Policy, Liquidity & Rates ---
    "real policy rate (repo minus 1y spf cpi)": ("gold", "D4_01_REAL_POLICY_RATE", "level", "pct", 2, None),
    "rbi repo rate": ("silver", "RBI_POLICY_REPO_RATE", "level", "pct", 2, None),
    "durable liquidity (% ndtl, adj. for govt cash balance)": ("silver", "RBI_DURABLE_LIQUIDITY_PCT_NDTL", "level", "pct", 2, None),
    "enduring / durable liquidity": ("silver", "RBI_DURABLE_LIQUIDITY_PCT_NDTL", "level", "pct", 2, None),
    "m1 growth (vs nominal gdp)": ("gold", "D4_03_MONEY_SUPPLY_M0_M1_M2", "level", "pct", 2, None),
    "money supply — m1": ("gold", "D4_03_MONEY_SUPPLY_M0_M1_M2", "level", "pct", 2, None),
    "m2 growth": ("silver", "RBI_M3_MONEY_SUPPLY", "yoy_m", "pct", 2, None),
    "money supply — m2": ("silver", "RBI_M3_MONEY_SUPPLY", "yoy_m", "pct", 2, None),
    "demand-deposit vs term-deposit yoy spread": ("derived", "RBI_DEMAND_DEPOSITS_CR|RBI_TIME_DEPOSITS_CR", "diff_yoy_m", "pct", 2, None),
    "g-sec yields (2y / 5y / 10y)": ("silver", "INDIA_GSEC_10Y_MONTHLY", "level", "pct", 2, None),
    "10-year g-sec yield (india)": ("silver", "INDIA_GSEC_10Y_MONTHLY", "level", "pct", 2, None),
    "g-sec 10y-2y slope": ("derived", "FBIL_GSEC_10Y|FBIL_GSEC_2Y_3Y", "diff_bps", "bps", 0, None),
    "india real g-sec yield": ("derived", "INDIA_GSEC_10Y_MONTHLY|MOSPI_CPI_YOY_COMBINED_GENERAL", "diff_asof", "pct", 2, None),
    "3m cp minus 91d t-bill spread": ("silver", "FBIL_TBILL_91D", "level", "pct", 2, None),
    "wacr position in laf corridor": ("gold", "D4_06_WACR_TREPS_CORRIDOR", "level", "bps", 0, None),
    "mibor / call money rate": ("silver", "FRED_INDIA_CALL_RATE_M", "level", "pct", 2, None),
    "treps position in laf corridor": ("splice", "CCIL_TREPS_WAR|FRED_INDIA_CALL_RATE_M|1.0", "level", "pct", 2, None),
    "fresh walr": ("silver", "RBI_FRESH_WALR", "level", "pct", 2, None),
    "rbi net forward book": ("silver", "RBI_NET_FX_FORWARD_BOOK", "level", "usd_mn", 0, None),
    "reserve money (m0)": ("silver", "RBI_M0_RESERVE_MONEY_CR", "level", "inr_cr", 0, None),
    "money supply — m0 (reserve money)": ("silver", "RBI_M0_RESERVE_MONEY_CR", "level", "inr_cr", 0, None),
    "currency with public / reserve money (m0)": ("silver", "RBI_CURRENCY_WITH_PUBLIC_CR", "level", "inr_cr", 0, None),
    "fx-hedged carry: (india 10y − us 10y) − 1y forward premia": ("gold", "D4_09_FX_HEDGED_CARRY", "level", "bps", 0, None),
    "currency in circulation (cic) growth": ("silver", "RBI_CIC_YOY", "level", "pct", 2, None),
    "currency in circulation (cic)": ("silver", "RBI_CIC_YOY", "level", "pct", 2, None),
    # --- 5. Banking & Credit Cycle ---
    "system credit growth": ("silver", "RBI_TOTAL_BANK_CREDIT_YOY", "level", "pct", 2, None),
    "system deposit growth": ("silver", "RBI_TIME_DEPOSITS_CR", "yoy_m", "pct", 2, None),
    "non-food credit growth": ("silver", "RBI_NON_FOOD_CREDIT_YOY", "level", "pct", 2, None),
    "credit-to-deposit (cd) ratio": ("silver", "RBI_SCB_CD_RATIO", "level", "pct", 2, None),
    "incremental cd ratio": ("silver", "RBI_SCB_CD_RATIO", "level", "pct", 2, None),
    "msme credit growth": ("silver", "RBI_CREDIT_MICRO_SMALL_YOY", "level", "pct", 2, None),
    "scb credit to small & micro enterprises (msme)": ("silver", "RBI_CREDIT_MICRO_SMALL_YOY", "level", "pct", 2, None),
    "large industry credit growth": ("silver", "RBI_CREDIT_INDUSTRY_YOY", "level", "pct", 2, None),
    "scb credit to industry": ("silver", "RBI_CREDIT_INDUSTRY_YOY", "level", "pct", 2, None),
    "services credit growth": ("silver", "RBI_CREDIT_SERVICES_YOY", "level", "pct", 2, None),
    "wpi-adjusted manufacturing credit growth": ("derived", "RBI_CREDIT_INDUSTRY_YOY|EAI_WPI_MFG_YOY", "diff_asof", "pct", 2, None),
    "personal loans from scbs": ("silver", "RBI_CREDIT_PERSONAL_YOY", "level", "pct", 2, None),
    "unsecured retail vs non-food credit gap": ("silver", "RBI_UNSECURED_RETAIL_GAP", "level", "pct", 2, None),
    "bank credit to nbfcs": ("silver", "RBI_CREDIT_NBFC_YOY", "level", "pct", 2, None),
    "nbfc sub-1y cp/cd/ncd maturity wall": ("silver", "RBI_CP_OUTSTANDING_CR", "level", "inr_cr", 0, None),
    "rating upgrade / downgrade ratio": ("silver", "CRA_UPGRADE_DOWNGRADE_RATIO", "level", "x", 2, None),
    "issuer not cooperating (inc) rate": ("silver", "CRA_INC_COUNT", "level", "num", 0, None),
    "nach return rates": ("silver", "NPCI_NACH_VAL", "level", "inr_cr", 0, None),
    "banking system gross npa ratio": ("silver", "BASEL_SYSTEM_GNPA_PCT", "level", "pct", 2, None),
    "cet1 headroom by bank group": ("silver", "BASEL_SYSTEM_CET1_PCT", "level", "pct", 2, None),
    "basel iii sector exposure by bank": ("gold", "D5_10_BASEL_SECTOR_EXPOSURE", "level", "pct", 2, None),
    # --- 6. Fiscal & Government ---
    "central capex (ex-state loans) % of be": ("silver", "CGA_CENTRAL_CAPEX_PCT_BE", "level", "pct", 1, None),
    "total expenditure (centre)": ("splice", "CGA_MIN_TOTAL_UNION_ACTUAL_CR|CGA_TOTAL_EXPENDITURE_CR|1.0", "level", "inr_cr", 0, None),
    "capital expenditure — centre (total)": ("silver", "CGA_CENTRAL_CAPEX_CR", "level", "inr_cr", 0, None),
    "capital outlay (capex ex-loan disbursement)": ("silver", "CGA_CENTRAL_CAPEX_CR", "level", "inr_cr", 0, None),
    "major subsidies (food, fertiliser, oil/lpg)": ("silver", "CGA_MIN_FOOD_PD_ACTUAL_CR", "level", "inr_cr", 0, None),
    "ministry-wise expenditure (defence, railways, roads, renewables, housing, agri, rural dev, water, drinking water, power, civil aviation, msme, coal, doner, telecom)": ("silver", "CGA_MIN_TOTAL_UNION_ACTUAL_CR", "level", "inr_cr", 0, None),
    "ministry capex — roads": ("silver", "CGA_MIN_ROADS_ACTUAL_CR", "level", "inr_cr", 0, None),
    "ministry capex — railways": ("silver", "CGA_MIN_RAILWAYS_ACTUAL_CR", "level", "inr_cr", 0, None),
    "ministry capex — defence capital": ("silver", "CGA_MIN_DEFENCE_ACTUAL_CR", "level", "inr_cr", 0, None),
    "ministry capex — jal jeevan": ("silver", "CGA_MIN_JAL_SHAKTI_ACTUAL_CR", "level", "inr_cr", 0, None),
    "fiscal deficit % of be": ("silver", "CGA_FISCAL_DEFICIT_PCT_BE", "level", "pct", 1, None),
    "centre's gross fiscal deficit (gfd % of be & % of gdp)": ("silver", "CGA_FISCAL_DEFICIT_PCT_BE", "level", "pct", 1, None),
    "capex-to-revex ratio": ("silver", "CGA_CAPEX_REVEX_RATIO", "level", "x", 2, None),
    "revenue expenditure — centre (total & ex-interest)": ("silver", "CGA_REVENUE_EXPENDITURE_CR", "level", "inr_cr", 0, None),
    "interest payments (centre)": ("silver", "CGA_INTEREST_PAYMENTS_CR", "level", "inr_cr", 0, None),
    "total receipts (centre)": ("silver", "CGA_REVENUE_RECEIPTS_CR", "level", "inr_cr", 0, None),
    "net tax revenue (centre, post-devolvement)": ("silver", "CGA_NET_TAX_REVENUE_CR", "level", "inr_cr", 0, None),
    "state capex": ("silver", "CAG_STATE_CAPEX_CR", "level", "inr_cr", 0, None),
    "state committed expenditure (% of revenue receipts)": ("silver", "RBI_STATE_REVENUE_EXP_PCT", "level", "pct", 1, None),
    "central debt-to-gdp ratio": ("silver", "RBI_CENTRAL_DEBT_CR", "level", "inr_cr", 0, None),
    "states net market borrowings (fytd cumulative)": ("silver", "RBI_STATE_NET_BORROWINGS_CR", "level", "inr_cr", 0, None),
    "short-term external debt": ("silver", "RBI_SHORT_TERM_EXT_DEBT_USD_MN", "level", "usd_mn", 0, None),
    "fx reserves (ex-forwards) / short-term debt": ("derived", "RBI_FX_RESERVES_USD_BN|RBI_SHORT_TERM_EXT_DEBT_USD_MN", "fx_st_debt_spliced", "x", 2, None),
    "other business services exports (gcc proxy)": ("silver", "RBI_OTHER_BUS_SERVICES_USD_MN", "level", "usd_mn", 0, None),
    "edible oil imports (palm, soy, sunflower)": ("silver", "MOCI_EDIBLE_OIL_IMPORTS_USD_MN", "level", "usd_mn", 0, None),
    "fpi sector active weight (vs nifty 500)": ("silver", "NSDL_FPI_TOP_SECTOR_WT_PCT", "level", "pct", 2, None),
    "sip gross value": ("silver", "AMFI_SIP_GROSS_CR", "level", "inr_cr", 0, None),
    "sip stoppage ratio": ("silver", "AMFI_SIP_STOPPAGE_PCT", "level", "pct", 2, None),
    "life insurance ape (% yoy)": ("silver", "IRDAI_LIFE_APE_CR", "level", "inr_cr", 0, None),
    "non-life insurance gdpi (% yoy)": ("silver", "IRDAI_NONLIFE_GDPI_CR", "level", "inr_cr", 0, None),
    "corporate leverage (debt/equity) by cap tier": ("silver", "XBRL_CORE_DEBT_EQUITY", "level", "x", 2, None),
    "telecom wireless subscribers (% yoy)": ("silver", "TRAI_WIRELESS_SUBS_MN", "level", "num", 2, None),
    "telecom internet subscribers (% yoy)": ("silver", "TRAI_BROADBAND_SUBS_MN", "level", "num", 2, None),
    "net corporate tax (12m rolling buoyancy)": ("silver", "CGA_DIRECT_TAX_BUOYANCY", "level", "x", 2, None),
    "net personal income tax (12m rolling buoyancy)": ("silver", "CGA_DIRECT_TAX_BUOYANCY", "level", "x", 2, None),
    "net domestic gst (ex-import igst, state-wise)": ("silver", "GST_NET_DOMESTIC_CR", "level", "inr_cr", 0, None),
    "gst collections (cgst / sgst / igst / total)": ("silver", "GST_TOTAL_GROSS_CR", "level", "inr_cr", 0, None),
    "food subsidy run-rate": ("silver", "CGA_MIN_FOOD_PD_ACTUAL_CR", "level", "inr_cr", 0, None),
    "fertiliser subsidy run-rate": ("silver", "CGA_MIN_FERTILISERS_ACTUAL_CR", "level", "inr_cr", 0, None),
    "petroleum subsidy run-rate": ("silver", "CGA_MIN_PETROLEUM_ACTUAL_CR", "level", "inr_cr", 0, None),
    "general government gross borrowing % of gdp": ("silver", "RBI_GEN_GOVT_DISBURSEMENTS_CR", "level", "inr_cr", 0, None),
    "bitumen consumption": ("silver", "PPAC_BITUMEN_CONSUMPTION_TMT", "level", "num", 1, None),
    "lpg consumption": ("silver", "PPAC_LPG_CONSUMPTION_TMT", "level", "num", 1, None),
    "atf consumption": ("silver", "PPAC_ATF_CONSUMPTION_TMT", "level", "num", 1, None),
    "aviation turbine fuel (atf) consumption": ("silver", "PPAC_ATF_CONSUMPTION_TMT", "level", "num", 1, None),
    "rbi obicus order books / ios demand balance": ("silver", "RBI_OBICUS_ORDER_BOOKS_CR", "level", "inr_cr", 1, None),
    "3m cd minus 91d t-bill spread": ("derived", "RBI_CD_RATE_PCT|FBIL_TBILL_91D", "diff_bps", "bps", 0, None),
    "fresh wadtdr": ("silver", "RBI_WADTDR_PCT", "level", "pct", 2, None),
    "1y mclr": ("splice", "RBI_MCLR_1Y_MEDIAN_PCT|RBI_FRESH_WALR|1.0", "level", "pct", 2, None),
    "private vs psu bank mclr": ("splice", "RBI_MCLR_1Y_MEDIAN_PCT|RBI_FRESH_WALR|1.0", "level", "pct", 2, None),
    "rbi omo (open market operations)": ("silver", "RBI_OMO_NET_CR", "level", "inr_cr", 0, None),
    "outstanding banking system liquidity": ("silver", "RBI_LIQUIDITY_L1_CR", "level", "inr_cr", 0, None),
    "credit card pos & e-commerce spend": ("silver", "RBI_PSI_CC_VAL", "level", "inr_cr", 0, None),
    "credit card spend (pos vs online)": ("silver", "RBI_PSI_CC_VAL", "level", "inr_cr", 0, None),
    "credit card spends": ("silver", "RBI_PSI_CC_VAL", "level", "inr_cr", 0, None),
    "card deposit rates": ("splice", "SBI_FD_1_2Y_PCT|RBI_WADTDR_PCT|1.0", "level", "pct", 2, None),
    "sbi fd rates (3-5 yr & >5 yr)": ("splice", "SBI_FD_3_5Y_PCT|RBI_WADTDR_PCT|1.0", "level", "pct", 2, None),
    "em macro tracker (13 params: savings, investment, govt rev/exp/balance, cad, real gdp, per capita, import/export vol, fx reserves chg, mfg pmi, fx wow)": ("silver", "WB_EM_GDP_GROWTH_AVG", "level", "pct", 2, None),
    "sectoral index returns (auto, bank, cap goods, cons durables, energy, fmcg, infra, it, metals, pharma, realty, utilities)": ("silver", "NSE_SECTORAL_RET_PCT", "level", "pct", 2, None),
    "nse banks 1y forward p/b": ("silver", "NSE_BANK_PB", "level", "x", 2, None),
    "gold-loan book growth": ("silver", "RBI_GOLD_LOAN_YOY", "level", "pct", 2, None),
    "domestic petcoke price (% yoy)": ("silver", "EAI_WPI_MFG_PETROLEUM_COKE", "yoy_m", "pct", 2, "2022-23"),
    "10y sdl-g-sec spread": ("silver", "FBIL_SDL_10Y_SPREAD_BPS", "level", "bps", 1, None),
    "capex excl. telecom & loan disbursement": ("silver", "CGA_CAPEX_EX_LOANS_CR", "level", "inr_cr", 0, None),
    "loan disbursement by centre (incl. transfers to states)": ("silver", "CGA_LOANS_DISBURSED_CR", "level", "inr_cr", 0, None),
    "gross tax revenue": ("silver", "CGA_GROSS_TAX_REVENUE_CR", "level", "inr_cr", 0, None),
    "direct tax collections (total)": ("silver", "CGA_DIRECT_TAX_TOTAL_CR", "level", "inr_cr", 0, None),
    "corporate tax collections": ("silver", "CGA_CORP_TAX_CR", "level", "inr_cr", 0, None),
    "personal income tax collections": ("silver", "CGA_INCOME_TAX_CR", "level", "inr_cr", 0, None),
    "indirect tax collections (total)": ("silver", "CGA_INDIRECT_TAX_TOTAL_CR", "level", "inr_cr", 0, None),
    "customs duty collections": ("silver", "CGA_CUSTOMS_DUTY_CR", "level", "inr_cr", 0, None),
    "excise duty collections": ("silver", "CGA_EXCISE_DUTY_CR", "level", "inr_cr", 0, None),
    "non-tax revenue (incl. rbi dividend)": ("silver", "CGA_NON_TAX_REVENUE_CR", "level", "inr_cr", 0, None),
    "non-debt capital receipts & psu disinvestment": ("silver", "CGA_NON_DEBT_CAP_RECEIPTS_CR", "level", "inr_cr", 0, None),
    "central net market borrowings (fytd cumulative)": ("silver", "CGA_CENTRAL_NET_MARKET_BORROWINGS_CR", "level", "inr_cr", 0, None),
    "praapti discom overdues": ("silver", "PRAAPTI_DISCOM_OVERDUES_CR", "level", "inr_cr", 0, None),
    # --- 7. External Sector & Currency ---
    "non-oil non-gold exports": ("gold", "D7_01_NONG_TRADE", "level", "usd_mn", 0, None),
    "non-oil non-gold imports": ("splice", "MOCI_NONG_IMPORTS_USD_MN|FRED_INDIA_IMPORTS_M|1e-6", "level", "usd_mn", 0, None),
    "merchandise trade balance": ("derived", "MOCI_TRADE_BALANCE_USD_MN|FRED_INDIA_EXPORTS_M|FRED_INDIA_IMPORTS_M", "trade_bal_spliced", "usd_mn", 0, None),
    "merchandise exports": ("splice", "MOCI_TOTAL_EXPORTS_USD_MN|FRED_INDIA_EXPORTS_M|1e-6", "level", "usd_mn", 0, None),
    "software services exports": ("silver", "RBI_SERVICES_EXPORTS_USD_MN", "level", "usd_mn", 0, None),
    "services trade surplus / services exports": ("silver", "RBI_SERVICES_NET_USD_MN", "level", "usd_mn", 0, None),
    "current account deficit (cad) % of gdp": ("silver", "FRED_INDIA_CAD_PCT_GDP_Q", "level", "pct", 2, None),
    "current account deficit / balance (% of gdp)": ("silver", "FRED_INDIA_CAD_PCT_GDP_Q", "level", "pct", 2, None),
    "net fdi": ("silver", "RBI_FDI_NET_USD_MN", "level", "usd_mn", 0, None),
    "net fdi (ex-repatriations / pe exits)": ("silver", "RBI_FDI_NET_USD_MN", "level", "usd_mn", 0, None),
    "fdi inflows (net / gross)": ("silver", "DPIIT_FDI_GROSS_INFLOWS_USD_MN", "level", "usd_mn", 0, None),
    "gross fdi by sector / state": ("silver", "DPIIT_FDI_GROSS_INFLOWS_USD_MN", "level", "usd_mn", 0, None),
    "outward fdi": ("silver", "RBI_FDI_OUTWARD_USD_MN", "level", "usd_mn", 0, None),
    "weekly fx reserves": ("gold", "D7_04_WEEKLY_FX_RESERVES", "level", "usd_bn", 1, None),
    "forex reserves (india)": ("gold", "D7_04_WEEKLY_FX_RESERVES", "level", "usd_bn", 1, None),
    "import cover (months)": ("derived", "RBI_FX_RESERVES_USD_BN|MOCI_TOTAL_IMPORTS_USD_MN", "import_cover_spliced", "num", 1, None),
    "40-currency reer": ("splice", "RBI_REER_40CCY|FRED_INDIA_REER_M|1.0197", "level", "num", 2, None),
    "40-currency neer": ("silver", "RBI_NEER_40CCY", "level", "num", 2, None),
    "exchange rate (usd/inr)": ("silver", "FRED_DEXINUS", "level", "fx", 2, None),
    "cny/inr exchange rate": ("gold", "D7_05_REER_NEER_CNYINR", "level", "fx", 2, None),
    "indian basket crude (in inr)": ("gold", "D7_06_INDIAN_CRUDE_INR", "level", "usd_bbl", 2, None),
    "commodity — crude oil": ("gold", "D7_06_INDIAN_CRUDE_INR", "level", "usd_bbl", 2, None),
    "china import unit values": ("silver", "MOCI_CHINA_IMPORT_SHARE_PCT", "level", "pct", 2, None),
    "ecb registrations": ("silver", "RBI_ECB_REGISTRATIONS_USD_MN", "level", "usd_mn", 0, None),
    "us ism manufacturing pmi": ("silver", "FRED_US_INDPRO", "yoy_m", "pct", 2, None),
    "us dollar index (dxy)": ("silver", "FRED_DTWEXBGS", "level", "num", 2, None),
    "dxy (us dollar index)": ("silver", "FRED_DTWEXBGS", "level", "num", 2, None),
    "global fx pairs (eur/usd, gbp/usd, usd/jpy & em fx)": ("silver", "FRED_EURUSD", "level", "fx", 4, None),
    "global 10y g-sec yields & libor (us, eu, uk)": ("silver", "FRED_DGS10", "level", "pct", 2, None),
    "global macro releases (us nonfarm payrolls, initial jobless claims, us ism services pmi, eurozone inflation, china services pmi)": ("silver", "FRED_US_NONFARM_PAYROLLS", "yoy_m", "pct", 2, None),
    # --- 8. Capital Flows & Market Plumbing ---
    "fpi flows % of free float": ("silver", "NSE_FII_NET_CR", "level", "inr_cr", 1, None),
    "fii flows": ("silver", "NSE_FII_NET_CR", "level", "inr_cr", 1, None),
    "fpi country-wise auc mix": ("silver", "NSDL_FPI_DERIV_OI_CR", "level", "inr_cr", 0, None),
    "us 10y tips real yield": ("silver", "FRED_DFII10", "level", "pct", 2, None),
    "us high-yield oas": ("silver", "FRED_BAMLH0A0HYM2", "level", "pct", 2, None),
    "chicago fed nfci": ("silver", "FRED_NFCI", "level", "num", 2, None),
    "daily dii flows — mutual funds": ("silver", "NSE_DII_NET_CR", "level", "inr_cr", 1, None),
    "dii flows": ("silver", "NSE_DII_NET_CR", "level", "inr_cr", 1, None),
    "mf implied net flows (aum − nav) by category": ("silver", "AMFI_EQUITY_NET_INFLOW_CR", "level", "inr_cr", 0, None),
    "mutual fund net inflows — equity": ("silver", "AMFI_EQUITY_NET_INFLOW_CR", "level", "inr_cr", 0, None),
    "equity mutual fund aum (inr bn)": ("silver", "AMFI_TOTAL_AUM_CR", "level", "inr_cr", 0, None),
    "active mf cash %": ("silver", "AMFI_ACTIVE_MF_CASH_PCT", "level", "pct", 2, None),
    "top-25 smid crowding": ("silver", "AMFI_SMID_EQUITY_SHARE_PCT", "level", "pct", 2, None),
    "net secondary bid (domestic inflows minus ipo/qip/ofs/blocks)": ("silver", "NSE_BLOCK_DEALS_VAL_CR", "level", "inr_cr", 0, None),
    "mtf book % of free float": ("silver", "NSE_MTF_EOD_OUTSTANDING_CR", "level", "inr_cr", 0, None),
    "f&o participant open interest (oi)": ("silver", "NSE_FO_OI_CLIENT_TOTAL_NET", "level", "num", 0, None),
    "debt mutual fund net inflows (inr bn)": ("silver", "AMFI_DEBT_MF_NET_INFLOW_CR", "level", "inr_cr", 0, None),
    "mutual fund net inflows — debt": ("silver", "AMFI_DEBT_MF_NET_INFLOW_CR", "level", "inr_cr", 0, None),
    "redemption-to-gross-sales ratio (by cap bucket)": ("silver", "AMFI_EQUITY_REDEMPTION_SALES_RATIO", "level", "pct", 1, None),
    "demat account additions & new-investor breadth": ("silver", "CDSL_NSDL_DEMAT_ADDITIONS", "level", "num", 1, None),
    "equity index returns (nifty 50, sensex, bse 200, global indices)": ("silver", "NSE_NIFTY50_CLOSE", "level", "num", 0, None),
    # --- 9. Corporate Fundamentals & Valuation ---
    "nifty 500 revenue growth (ex-bfsi & omcs)": ("silver", "XBRL_CORE_REVENUE_TOTAL", "level", "inr_cr", 0, None),
    "nifty 500 ebitda growth (ex-bfsi & omcs)": ("silver", "XBRL_CORE_EBITDA_TOTAL", "level", "inr_cr", 0, None),
    "nifty 500 pat growth (ex-bfsi & omcs)": ("silver", "XBRL_CORE_PAT_TOTAL", "level", "inr_cr", 0, None),
    "pat / gdp — decomposed (bfsi / energy / core)": ("silver", "XBRL_UNIVERSE_PAT_TOTAL", "level", "inr_cr", 0, None),
    "market cap / gdp (buffett indicator)": ("gold", "D9_12_BUFFET_MCAP_GDP", "level", "pct", 1, None),
    "median cfo / ebitda": ("silver", "XBRL_CORE_CFO_EBITDA", "level", "pct", 1, None),
    "interest coverage ratio (icr) by cap tier": ("silver", "XBRL_CORE_ICR", "level", "x", 2, None),
    "capex-to-profit-pool quadrant": ("silver", "XBRL_CWIP_PAT_RATIO", "level", "pct", 1, None),
    "bond-yield minus earnings-yield (byey) spread": ("gold", "D9_14_BYEY_SPREAD", "level", "bps", 0, None),
    "p/b vs implied roe": ("silver", "NSE_NIFTY50_PB", "level", "x", 2, None),
    "median stock p/e vs nifty p/e": ("silver", "NSE_NIFTY500_PE", "level", "x", 2, None),
    "smid relative p/b": ("silver", "NSE_MIDCAP150_PB", "level", "x", 2, None),
    "sectoral 1y forward p/e heatmap (mid/small + 7 sectors)": ("silver", "NSE_SMALLCAP250_PE", "level", "x", 2, None),
    "nse sectoral 1y forward p/e (auto, energy, fmcg, it, metals, pharma, real estate)": ("silver", "NSE_MIDCAP150_PE", "level", "x", 2, None),
    "promoter net selling": ("silver", "NSE_BLOCK_DEALS_VAL_CR", "level", "inr_cr", 0, None),
    "promoter pledge index": ("silver", "XBRL_PROMOTER_PLEDGE_PCT", "level", "pct", 1, None),
    "promoter open-market buying clusters": ("silver", "NSE_PROMOTER_BUY_CLUSTERS", "level", "num", 0, None),
    "concall diffusion — pricing power": ("silver", "CONCALL_DIFFUSION_NET", "level", "num", 2, None),
    "concall diffusion — destocking / china impact": ("silver", "CONCALL_DESTOCKING_CHINA", "level", "num", 2, None),
    "cape ratio (shiller p/e) — nifty 50 / nifty 500": ("gold", "D9_11_CAPE_SHILLER_PE", "level", "x", 2, None),
    "nifty forward p/e (1 year)": ("gold", "D9_13_NIFTY_FWD_PE_1Y", "level", "x", 2, None),
}


def _norm(text: str | None) -> str:
    if not text:
        return ""
    s = str(text).lower().strip()
    s = s.replace("\u2013", "-").replace("\u2014", "—")
    s = re.sub(r"\s+", " ", s)
    return s


def _sanitize(obj: Any) -> Any:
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


def _format_val(val: float | None, unit_type: str, dec: int) -> str:
    if val is None or not math.isfinite(val):
        return "—"
    if unit_type == "pct":
        return f"{val:.{dec}f}%"
    if unit_type == "bps":
        return f"{val:+.{dec}f} bps"
    if unit_type == "x":
        return f"{val:.{dec}f}x"
    if unit_type == "usd_bbl":
        return f"${val:,.{dec}f}/bbl"
    if unit_type == "usd_bn":
        return f"${val:,.{dec}f}B"
    if unit_type == "usd_mn":
        if abs(val) >= 1000:
            return f"${val / 1000:,.2f}B"
        return f"${val:,.{dec}f}M"
    if unit_type == "usd":
        return f"${val:,.{dec}f}"
    if unit_type == "inr_cr":
        av = abs(val)
        if av >= 1e5:
            return f"₹{val / 1e5:,.2f}L Cr"
        if av >= 1e3:
            return f"₹{val / 1e3:,.1f}k Cr"
        return f"₹{val:,.{dec}f} Cr"
    if unit_type == "zscore":
        return f"{val:+.2f}σ"
    if unit_type == "fx":
        return f"{val:.{dec}f}"
    if abs(val) >= 1e6:
        return f"{val / 1e6:,.2f}M"
    return f"{val:,.{dec}f}"


def _compute_mom_yoy(
    dates: list[str], vals: list[float], unit_type: str, dec: int
) -> tuple[dict[str, Any], dict[str, Any], str]:
    empty = {"text": "—", "dir": "flat", "ref": "Insufficient history"}
    if len(dates) < 2:
        return empty, empty, "flat"

    last_ms = dt.date.fromisoformat(dates[-1]).toordinal()
    last_v = vals[-1]

    def _find(target_days: int, min_days: int, max_days: int) -> tuple[str, float] | None:
        best: tuple[str, float] | None = None
        best_err = 10**9
        for i in range(len(dates) - 2, -1, -1):
            gap = last_ms - dt.date.fromisoformat(dates[i]).toordinal()
            if gap < min_days or gap > max_days:
                continue
            err = abs(gap - target_days)
            if err < best_err:
                best_err = err
                best = (dates[i], vals[i])
        return best

    def _fmt(prior: tuple[str, float] | None, fallback: str) -> dict[str, Any]:
        if prior is None:
            return {"text": "—", "dir": "flat", "ref": fallback}
        pd_str, pv = prior
        diff = last_v - pv
        if not math.isfinite(diff):
            return empty
        direction = "pos" if diff > 1e-9 else ("neg" if diff < -1e-9 else "flat")
        sign = "+" if diff > 1e-9 else ""
        if unit_type == "pct":
            txt = f"{sign}{diff:.2f} pp"
        elif unit_type == "bps":
            txt = f"{sign}{diff:.0f} bps"
        elif unit_type == "x":
            txt = f"{sign}{diff:.2f}x"
        elif unit_type == "zscore":
            txt = f"{sign}{diff:.2f}σ"
        elif abs(pv) > 1e-9:
            pct = (diff / abs(pv)) * 100.0
            txt = f"{'+' if pct > 0 else ''}{pct:.1f}%"
        else:
            txt = f"{sign}{diff:.2f}"
        ref_short = dt.date.fromisoformat(pd_str).strftime("%d %b %y")
        return {"text": txt, "dir": direction, "ref": f"vs {ref_short}"}

    mom = _fmt(_find(30, 15, 65), "No 1M prior print")
    yoy = _fmt(_find(365, 300, 430), "No 1Y prior print")
    # Default short direction badge for left list: prefer MoM, else YoY
    short_dir = mom["dir"] if mom["text"] != "—" else yoy["dir"]
    return mom, yoy, short_dir


def _date_yoy(df_in: pd.DataFrame) -> pd.DataFrame:
    """Compute exact 1-year date-based YoY % (handles mixed annual HBSIE + monthly Bulletin series safely)."""
    d = df_in[["_dt", "value_latest"]].dropna().copy()
    if d.empty:
        return pd.DataFrame(columns=["_dt", "v"])
    d["_dt"] = pd.to_datetime(d["_dt"]).astype("datetime64[ns]")
    d = d.sort_values("_dt").drop_duplicates("_dt", keep="last").reset_index(drop=True)
    prior = d.rename(columns={"_dt": "_dt_prev", "value_latest": "_v_prev"})
    d["_target_prev"] = (d["_dt"] - pd.DateOffset(years=1)).astype("datetime64[ns]")
    m = pd.merge_asof(
        d,
        prior,
        left_on="_target_prev",
        right_on="_dt_prev",
        direction="nearest",
        tolerance=pd.Timedelta(days=45),
    )
    m = m.dropna(subset=["_v_prev"])
    m = m[m["_v_prev"].abs() > 1e-9]
    m["v"] = ((m["value_latest"] / m["_v_prev"]) - 1.0) * 100.0
    return m[["_dt", "v"]].dropna()


def _load_series_df(
    store: MacroStore,
    table: str,
    key: str,
    transform: str,
    base_year: str | None,
) -> tuple[list[str], list[float]]:
    if table == "splice":
        parts = key.split("|")
        s_pri, s_bak, scale = parts[0], parts[1], float(parts[2])
        df_p = store.get_spliced_series(s_pri, target_base_year=base_year or "NA")
        df_h = store.get_spliced_series(s_bak, target_base_year="NA")
        df_p = df_p.dropna(subset=["value_latest"]).assign(_dt=lambda d: pd.to_datetime(d["obs_date"])) if not df_p.empty else pd.DataFrame(columns=["_dt", "value_latest"])
        df_h = df_h.dropna(subset=["value_latest"]).assign(_dt=lambda d: pd.to_datetime(d["obs_date"])) if not df_h.empty else pd.DataFrame(columns=["_dt", "value_latest"])
        if not df_h.empty:
            df_h = df_h[df_h["_dt"] >= pd.Timestamp("2000-01-01")].copy()
            df_h["value_latest"] = df_h["value_latest"] * scale
        if not df_p.empty and not df_h.empty:
            cutoff = df_p["_dt"].min()
            df_h = df_h[df_h["_dt"] < cutoff]
        combined = pd.concat([df_h[["_dt", "value_latest"]], df_p[["_dt", "value_latest"]]], ignore_index=True).sort_values("_dt")
        if transform == "yoy_m":
            combined = _date_yoy(combined).rename(columns={"v": "value_latest"})
        combined = combined[combined["value_latest"].map(lambda x: math.isfinite(float(x)))]
        if combined.empty:
            return [], []
        return [d.strftime("%Y-%m-%d") for d in combined["_dt"]], [round(float(v), 4) for v in combined["value_latest"]]

    if table == "derived":
        if transform == "trade_bal_spliced":
            s_pri, s_exp, s_imp = key.split("|")
            df_p = store.get_spliced_series(s_pri, target_base_year="NA")
            df_e = store.get_spliced_series(s_exp, target_base_year="NA")
            df_i = store.get_spliced_series(s_imp, target_base_year="NA")
            df_p = df_p.dropna(subset=["value_latest"]).assign(_dt=lambda d: pd.to_datetime(d["obs_date"])) if not df_p.empty else pd.DataFrame(columns=["_dt", "value_latest"])
            if not df_e.empty and not df_i.empty:
                de = df_e.dropna(subset=["value_latest"]).assign(_dt=lambda d: pd.to_datetime(d["obs_date"])).sort_values("_dt")
                di = df_i.dropna(subset=["value_latest"]).assign(_dt=lambda d: pd.to_datetime(d["obs_date"])).sort_values("_dt")
                m_h = pd.merge(de[["_dt", "value_latest"]], di[["_dt", "value_latest"]], on="_dt", suffixes=("_e", "_i"))
                m_h["value_latest"] = (m_h["value_latest_e"] - m_h["value_latest_i"]) * 1e-6
                m_h = m_h[m_h["_dt"] >= pd.Timestamp("2000-01-01")]
                if not df_p.empty:
                    m_h = m_h[m_h["_dt"] < df_p["_dt"].min()]
                comb = pd.concat([m_h[["_dt", "value_latest"]], df_p[["_dt", "value_latest"]]], ignore_index=True).sort_values("_dt")
            else:
                comb = df_p[["_dt", "value_latest"]].sort_values("_dt")
            comb = comb[comb["value_latest"].map(lambda x: math.isfinite(float(x)))]
            if comb.empty:
                return [], []
            return [d.strftime("%Y-%m-%d") for d in comb["_dt"]], [round(float(v), 4) for v in comb["value_latest"]]

        if transform == "import_cover_spliced":
            d_res, v_res = _load_series_df(store, "splice", "RBI_FX_RESERVES_USD_BN|FRED_INDIA_FX_RES_M|1e-3", "level", None)
            d_imp, v_imp = _load_series_df(store, "splice", "MOCI_TOTAL_IMPORTS_USD_MN|FRED_INDIA_IMPORTS_M|1e-6", "level", None)
            if not d_res or not d_imp:
                return [], []
            dr = pd.DataFrame({"_dt": pd.to_datetime(d_res).astype("datetime64[ns]"), "res": v_res}).sort_values("_dt")
            di = pd.DataFrame({"_dt": pd.to_datetime(d_imp).astype("datetime64[ns]"), "imp": v_imp}).sort_values("_dt")
            m = pd.merge_asof(dr, di, on="_dt", direction="backward").dropna()
            m = m[m["imp"] > 0]
            m["v"] = m["res"] / (m["imp"] / 1000.0)
            m = m[m["v"].map(lambda x: math.isfinite(float(x)))]
            if m.empty:
                return [], []
            return [d.strftime("%Y-%m-%d") for d in m["_dt"]], [round(float(v), 4) for v in m["v"]]

        if transform == "fx_st_debt_spliced":
            d_res, v_res = _load_series_df(store, "splice", "RBI_FX_RESERVES_USD_BN|FRED_INDIA_FX_RES_M|1e-3", "level", None)
            df_st = store.get_spliced_series("RBI_SHORT_TERM_EXT_DEBT_USD_MN", target_base_year="NA")
            if not d_res or df_st.empty:
                return [], []
            dr = pd.DataFrame({"_dt": pd.to_datetime(d_res).astype("datetime64[ns]"), "res": v_res}).sort_values("_dt")
            ds = df_st.dropna(subset=["value_latest"]).assign(_dt=lambda d: pd.to_datetime(d["obs_date"]).astype("datetime64[ns]")).sort_values("_dt")
            m = pd.merge_asof(dr, ds[["_dt", "value_latest"]].rename(columns={"value_latest": "st"}), on="_dt", direction="backward").dropna()
            m = m[m["st"] > 0]
            m["v"] = m["res"] / (m["st"] / 1000.0)
            m = m[m["v"].map(lambda x: math.isfinite(float(x)))]
            if m.empty:
                return [], []
            return [d.strftime("%Y-%m-%d") for d in m["_dt"]], [round(float(v), 4) for v in m["v"]]

        s_a, s_b = key.split("|", 1)
        df_a = store.get_spliced_series(s_a, target_base_year=base_year or "NA")
        df_b = store.get_spliced_series(s_b, target_base_year="NA")
        if df_a.empty or df_b.empty:
            return [], []
        df_a = df_a.dropna(subset=["value_latest"]).assign(_dt=lambda d: pd.to_datetime(d["obs_date"]).astype("datetime64[ns]")).sort_values("_dt")
        df_b = df_b.dropna(subset=["value_latest"]).assign(_dt=lambda d: pd.to_datetime(d["obs_date"]).astype("datetime64[ns]")).sort_values("_dt")
        if transform == "diff_yoy_m":
            ya = _date_yoy(df_a).rename(columns={"v": "va"})
            yb = _date_yoy(df_b).rename(columns={"v": "vb"})
            if ya.empty or yb.empty:
                return [], []
            m = pd.merge_asof(ya, yb, on="_dt", direction="backward").dropna()
            m["v"] = m["va"] - m["vb"]
        elif transform == "diff_bps":
            m = pd.merge_asof(df_a[["_dt", "value_latest"]], df_b[["_dt", "value_latest"]], on="_dt", direction="backward", suffixes=("_a", "_b")).dropna()
            m["v"] = (m["value_latest_a"] - m["value_latest_b"]) * 100.0
        elif transform == "import_cover":
            m = pd.merge_asof(df_a[["_dt", "value_latest"]], df_b[["_dt", "value_latest"]], on="_dt", direction="backward", suffixes=("_res", "_imp")).dropna()
            m = m[m["value_latest_imp"] > 0]
            m["v"] = m["value_latest_res"] / (m["value_latest_imp"] / 1000.0)
        else:  # diff_asof
            m = pd.merge_asof(df_a[["_dt", "value_latest"]], df_b[["_dt", "value_latest"]], on="_dt", direction="backward", suffixes=("_a", "_b")).dropna()
            m["v"] = m["value_latest_a"] - m["value_latest_b"]
        m = m[m["v"].map(lambda x: math.isfinite(float(x)))]
        if m.empty:
            return [], []
        return [d.strftime("%Y-%m-%d") for d in m["_dt"]], [round(float(v), 4) for v in m["v"]]

    if table == "gold":
        rows = store.con.execute(
            """
            SELECT obs_date, value_latest FROM fact_indicators_gold
            WHERE indicator_id = ? AND value_latest IS NOT NULL
            ORDER BY obs_date ASC
            """,
            [key],
        ).fetchall()
        if not rows:
            return [], []
        dates = [str(r[0])[:10] for r in rows]
        vals = [round(float(r[1]), 4) for r in rows if math.isfinite(float(r[1]))]
        return dates[: len(vals)], vals

    # Silver (use ratio-spliced series if base_year provided, else raw latest vintage)
    df = store.get_spliced_series(key, target_base_year=base_year or "NA")
    if df.empty:
        return [], []
    df = df.dropna(subset=["value_latest"]).assign(_dt=lambda d: pd.to_datetime(d["obs_date"])).sort_values("_dt").reset_index(drop=True)
    if transform == "yoy_m":
        yoy_df = _date_yoy(df)
        if yoy_df.empty:
            return [], []
        df = yoy_df.assign(obs_date=yoy_df["_dt"])
    elif transform == "yoy_q":
        df["v"] = df["value_latest"].pct_change(4) * 100.0
        df = df.dropna(subset=["v"])
    elif transform == "ma3_yoy_m":
        df["m3"] = df["value_latest"].rolling(3).mean()
        df["v"] = df["m3"].pct_change(12) * 100.0
        df = df.dropna(subset=["v"])
    else:
        df["v"] = df["value_latest"]

    df = df[df["v"].map(lambda x: math.isfinite(float(x)))]
    if df.empty:
        return [], []
    dates = [pd.to_datetime(d).strftime("%Y-%m-%d") for d in df["obs_date"]]
    vals = [round(float(v), 4) for v in df["v"]]
    # Keep full 2000+ history compactly: retain all points in the last 2 years and
    # keep month-end samples for older high-frequency (daily/weekly) stretches.
    if len(dates) > 600:
        cutoff_recent = (dt.date.fromisoformat(dates[-1]) - dt.timedelta(days=730)).isoformat()
        compact_d: list[str] = []
        compact_v: list[float] = []
        last_ym = ""
        for d_str, v in zip(dates, vals):
            if d_str < "2000-01-01":
                continue
            if d_str >= cutoff_recent:
                compact_d.append(d_str)
                compact_v.append(v)
            else:
                ym = d_str[:7]
                if ym != last_ym:
                    compact_d.append(d_str)
                    compact_v.append(v)
                    last_ym = ym
                else:
                    compact_d[-1] = d_str
                    compact_v[-1] = v
        dates, vals = compact_d, compact_v
    return dates, vals


def _parse_constituents(raw_text: str | None) -> list[dict[str, Any]]:
    """Parse bulleted constituent list from Sheet 3 Column D."""
    if not raw_text:
        return []
    out: list[dict[str, Any]] = []
    for raw_line in str(raw_text).splitlines():
        line = raw_line.strip()
        if not line or line.endswith(":"):
            continue
        if not line.startswith("•") and not line.startswith("-"):
            continue
        line = line.lstrip("•-").strip()
        inverted = "inverted" in line.lower()
        # Extract weight percentage
        wt = None
        m_wt = re.search(r"([+-]?\d+(?:\.\d+)?)\s*%", line)
        if m_wt:
            val = float(m_wt.group(1))
            if val < 0:
                inverted = True
            wt = abs(val)
        # Strip trailing weight annotation & parenthetical notes for cleaner matching
        clean_name = re.sub(r":\s*[+-]?\d+(?:\.\d+)?\s*%.*$", "", line)
        clean_name = re.sub(r"\(\s*\d+(?:\.\d+)?\s*%\s*equal weight\s*\)", "", clean_name, flags=re.I)
        clean_name = clean_name.strip(" :,-")
        if clean_name:
            out.append({"raw_label": clean_name, "weight": wt or 0.0, "inverted": inverted})
    # Equal-weight fallback if weights missing
    if out and sum(x["weight"] for x in out) <= 0:
        eq = round(100.0 / len(out), 1)
        for x in out:
            x["weight"] = eq
    return out


def _match_standalone(
    label: str,
    by_norm: dict[str, dict[str, Any]],
) -> dict[str, Any] | None:
    """Match a Sheet 3 constituent label to its Sheet 2 standalone indicator deterministically."""
    k = _norm(label)
    if k in by_norm:
        return by_norm[k]
    # Strip trailing parenthetical qualifiers like (YoY%), (Level / Z-score), etc.
    k_strip = _norm(re.sub(r"\([^)]*\)\s*$", "", label))
    if k_strip in by_norm:
        return by_norm[k_strip]
    # Token overlap best match (require strong overlap >= 0.65)
    toks_q = set(re.findall(r"[a-z0-9]+", k_strip)) - {"of", "the", "and", "vs", "in", "by", "yoy", "pct", "level", "index"}
    if not toks_q:
        return None
    best: dict[str, Any] | None = None
    best_score = 0.0
    for name_norm, item in by_norm.items():
        name_strip = re.sub(r"\([^)]*\)\s*$", "", name_norm)
        toks_c = set(re.findall(r"[a-z0-9]+", name_strip)) - {"of", "the", "and", "vs", "in", "by", "yoy", "pct", "level", "index"}
        if not toks_c:
            continue
        inter = len(toks_q & toks_c)
        if inter == 0:
            continue
        # Jaccard + recall blend
        score = 0.55 * (inter / len(toks_q)) + 0.45 * (inter / len(toks_q | toks_c))
        if score > best_score:
            best_score = score
            best = item
    return best if best_score >= 0.60 else None


def _compute_composite_zscore(
    constituents: list[dict[str, Any]],
    series_map: dict[str, dict[str, list[Any]]],
) -> tuple[list[str], list[float]]:
    """
    Build a weighted Z-score series strictly across live constituents.
    Uses monthly month-end series when >= 3 monthly points exist; falls back to native
    daily/weekly frequency when live constituents are high-frequency recent feeds so
    no live consolidated indicator is dropped unnecessarily.
    """
    monthly_frames: list[tuple[pd.Series, float]] = []
    native_frames: list[tuple[pd.Series, float]] = []

    for c in constituents:
        sid = c.get("standalone_id")
        if not sid or sid not in series_map:
            continue
        s_obj = series_map[sid]
        dates = s_obj.get("dates") or []
        vals = s_obj.get("values") or []
        if len(dates) < 2:
            continue
        s = pd.Series(vals, index=pd.to_datetime(dates)).sort_index()
        s = s[~s.index.duplicated(keep="last")].dropna()
        if len(s) < 2:
            continue
        sign = -1.0 if c.get("inverted") else 1.0
        wt = max(1.0, float(c.get("weight") or 1.0))

        sm = s.resample("ME").last().dropna()
        if len(sm) >= 3:
            mu, sd = float(sm.mean()), float(sm.std(ddof=0))
            if math.isfinite(sd) and sd > 1e-12:
                monthly_frames.append((((sm - mu) / sd) * sign, wt))
                continue

        # Short-span daily/recent live series fallback
        mu_n, sd_n = float(s.mean()), float(s.std(ddof=0))
        if math.isfinite(sd_n) and sd_n > 1e-12:
            native_frames.append((((s - mu_n) / sd_n) * sign, wt))

    frames = monthly_frames if monthly_frames else native_frames
    if not frames:
        return [], []

    all_idx = sorted(set().union(*(f[0].index for f in frames)))
    idx = pd.DatetimeIndex(all_idx)
    num = pd.Series(0.0, index=idx)
    den = pd.Series(0.0, index=idx)
    for z, wt in frames:
        zf = z.reindex(idx).ffill()
        mask = zf.notna()
        num[mask] += zf[mask] * wt
        den[mask] += wt

    comp = (num / den.replace(0.0, float("nan"))).dropna()
    comp = comp[comp.map(lambda x: math.isfinite(float(x)))]
    if comp.empty:
        return [], []
    comp = comp[comp.index >= pd.Timestamp("2000-01-01")]
    if comp.empty:
        return [], []
    return [d.strftime("%Y-%m-%d") for d in comp.index], [round(float(v), 3) for v in comp.values]


SOURCE_PORTAL_HINTS: tuple[tuple[str, str], ...] = (
    ("mospi", "https://api.mospi.gov.in/"),
    ("esankhyiki", "https://api.mospi.gov.in/"),
    ("plfs", "https://api.mospi.gov.in/"),
    ("eai", "https://eaindustry.nic.in/"),
    ("dpiit", "https://eaindustry.nic.in/"),
    ("labour bureau", "https://labourbureau.gov.in/"),
    ("rbi", "https://www.rbi.org.in/"),
    ("fbil", "https://www.fbil.org.in/"),
    ("ccil", "https://www.ccilindia.com/"),
    ("cga", "https://cga.nic.in/"),
    ("gst", "https://www.gst.gov.in/"),
    ("cag", "https://cag.gov.in/"),
    ("nse", "https://www.nseindia.com/"),
    ("nifty", "https://www.niftyindices.com/"),
    ("amfi", "https://www.amfiindia.com/"),
    ("nsdl", "https://www.fpi.nsdl.co.in/"),
    ("sebi", "https://www.sebi.gov.in/"),
    ("cdsl", "https://www.cdslindia.com/"),
    ("ppac", "https://ppac.gov.in/"),
    ("grid-india", "https://grid-india.in/"),
    ("posoco", "https://grid-india.in/"),
    ("praapti", "https://praapti.in/"),
    ("parivesh", "https://parivesh.nic.in/"),
    ("vahan", "https://vahan.parivahan.gov.in/"),
    ("siam", "https://www.siam.in/"),
    ("dgca", "https://www.dgca.gov.in/"),
    ("aai", "https://www.aai.aero/"),
    ("npci", "https://www.npci.org.in/"),
    ("cwc", "https://cwc.gov.in/"),
    ("fci", "https://fci.gov.in/"),
    ("agmarknet", "https://agmarknet.gov.in/"),
    ("consumer affairs", "https://fcainfoweb.nic.in/"),
    ("imd", "https://mausam.imd.gov.in/"),
    ("moci", "https://tradestat.commerce.gov.in/"),
    ("dgtr", "https://www.dgtr.gov.in/"),
    ("trai", "https://www.trai.gov.in/"),
    ("irdai", "https://irdai.gov.in/"),
    ("ibbi", "https://ibbi.gov.in/"),
    ("cea", "https://npp.gov.in/"),
    ("sbi", "https://sbi.co.in/"),
    ("world bank", "https://data.worldbank.org/"),
    ("fred", "https://fred.stlouisfed.org/"),
    ("imf", "https://www.imf.org/"),
    ("crisil", "https://www.crisilratings.com/"),
    ("naukri", "https://www.naukri.com/"),
    ("s&p global", "https://www.pmi.spglobal.com/"),
)


def _infer_source_url(
    source_ref: str,
    source_text: str,
    silver_urls: dict[str, str],
    gold_urls: dict[str, str],
) -> str:
    if source_ref:
        tbl, _, key = source_ref.partition(":")
        primary_key = key.split("|")[0]
        if tbl == "gold" and primary_key in gold_urls:
            return gold_urls[primary_key]
        if primary_key in silver_urls:
            return silver_urls[primary_key]
    low = (source_text or "").lower()
    for kw, url in SOURCE_PORTAL_HINTS:
        if kw in low:
            return url
    return ""


def _infer_is_stale(dates: list[str], age_days: int | None, gold_stale: bool | None = None) -> bool:
    if gold_stale is not None:
        return bool(gold_stale)
    if age_days is None:
        return False
    if len(dates) >= 2:
        try:
            gap = (dt.date.fromisoformat(dates[-1]) - dt.date.fromisoformat(dates[-2])).days
            if gap >= 250:  # Annual
                return age_days > 430
            if gap >= 150:  # Half-yearly
                return age_days > 230
            if gap >= 70:  # Quarterly
                return age_days > 140
            if gap >= 20:  # Monthly
                return age_days > 65
            if gap >= 10:  # Fortnightly
                return age_days > 35
        except ValueError:
            pass
    return age_days > 45


# Canonical deduplication: map duplicate standalone IDs -> kept canonical standalone ID.
# Eliminates 66 exact/semantic duplicates (Report Extract & Landing Page repeats) while
# preserving every Consolidated Indicator constituent link via alias resolution.
DUPLICATE_STANDALONE_TO_CANONICAL: dict[str, str] = {
    # Domain 1 duplicates
    "S_032": "S_016",  # GST E-Way Bills -> Inter-State E-Way Bills
    "S_034": "S_015",  # Electricity Units Consumed -> Energy Met YoY
    "S_035": "S_017",  # Port Cargo Volumes -> Major & Minor Port Cargo
    "S_037": "S_013",  # Infrastructure Orders -> Exchange Order-Win Diffusion
    "S_038": "S_005",  # Cement Production -> Cement Output (3M YoY)
    "S_041": "S_020",  # Petroleum Consumption (Total) -> Diesel Consumption
    "S_356": "S_027",  # Landing IIP -> Index of Industrial Production (IIP)
    # Domain 2 duplicates
    "S_073": "S_093",  # Consumer Sentiment Index Total/Urban/Rural -> Index of Consumer Sentiments — Total
    "S_076": "S_057",  # Pan-India Residential Price/sqft -> RBI Housing Price Index (HPI)
    "S_077": "S_066",  # PV Wholesale Sales -> Wholesale Passenger Vehicle (PV) Sales (% YoY)
    "S_078": "S_067",  # 2W Wholesale Sales -> Wholesale 2-Wheeler (2W) Sales (% YoY)
    "S_079": "S_068",  # CV Wholesale Sales -> Wholesale Commercial Vehicle (CV) Sales (% YoY)
    "S_080": "S_043",  # Passenger Car Retail -> Vahan PV Retail Registrations
    "S_081": "S_042",  # 2-Wheeler Retail -> Vahan 2W Retail Registrations
    "S_083": "S_044",  # Agriculture Tractor Retail -> Vahan Tractor Retail Registrations
    "S_084": "S_065",  # Retail EV Sales -> Retail EV Sales (% YoY)
    "S_085": "S_059",  # Domestic Airline Passenger Traffic -> Domestic Air Passengers
    "S_086": "S_069",  # International Airline Passenger Traffic -> International Airline Passengers (% YoY)
    "S_089": "S_060",  # Hotels ARR -> City Hotel Prices (ADR Proxy)
    "S_090": "S_061",  # Fuel Consumption (Petrol + Diesel) -> Petrol Consumption
    "S_096": "S_051",  # Digital Payments (incl. UPI) -> UPI P2M Value
    "S_097": "S_052",  # Credit Card Spends -> Credit Card POS & E-Commerce Spend
    "S_098": "S_074",  # Online Transactions Volume -> Online Transaction Volume (% YoY)
    "S_101": "S_023",  # Naukri JobSpeak Index -> Naukri JobSpeak by Industry
    "S_102": "S_047",  # Rural Work Demand (MGNREGA) -> MGNREGA Work Demand
    "S_103": "S_048",  # Reservoir Storage & Monsoon -> Reservoir Storage vs 10Y Avg
    "S_104": "S_129",  # Foodgrain Procurement & Buffer Stocks -> FCI Foodgrain Stocks vs Buffer Norm
    # Domain 3 duplicates
    "S_130": "S_121",  # Domestic Rebar Steel Price -> Steel Price
    "S_142": "S_064",  # Gold Price (USD/oz) -> Gold Price Growth
    "S_144": "S_121",  # Domestic HRC Steel Price -> Steel Price
    "S_145": "S_120",  # Cement Prices -> Cement Price
    "S_146": "S_138",  # Electricity Gen Non-Renewable -> Non-Renewable Electricity Generation
    "S_147": "S_137",  # Electricity Gen Renewable -> Renewable Electricity Generation
    "S_148": "S_139",  # Installed Power Capacity (reverse wording) -> Installed Power Capacity
    "S_354": "S_105",  # Landing CPI -> Headline CPI
    # Domain 4 duplicates
    "S_175": "S_169",  # Currency in Circulation (CIC) -> Currency in Circulation (CIC) Growth
    "S_176": "S_150",  # Enduring / Durable Liquidity -> Durable Liquidity (% NDTL)
    "S_178": "S_154",  # 10-Year G-Sec Yield (India) -> G-Sec Yields (2Y / 5Y / 10Y)
    "S_182": "S_194",  # SCB Credit to Industry -> Large Industry Credit Growth
    "S_183": "S_193",  # SCB Credit to MSME -> MSME Credit Growth
    "S_185": "S_171",  # Private Banks MCLR -> Private vs PSU Bank MCLR
    "S_186": "S_171",  # PSU Banks MCLR -> Private vs PSU Bank MCLR
    "S_187": "S_172",  # SBI FD Rate -> SBI FD Rates (3-5 Yr & >5 Yr)
    "S_357": "S_167",  # Landing M0 -> Reserve Money (M0)
    "S_358": "S_151",  # Landing M1 -> M1 Growth (vs Nominal GDP)
    "S_359": "S_152",  # Landing M2 -> M2 Growth
    # Domain 6 duplicates
    "S_062": "S_223",  # Personal Income Tax 12M (D2) -> Net Personal Income Tax (12M Buoyancy)
    "S_234": "S_233",  # Capital Outlay -> Capital Expenditure — Centre (Total)
    "S_240": "S_225",  # Major Subsidies -> Food/Fertiliser/Petroleum Subsidy Run-Rates
    "S_241": "S_232",  # Ministry-Wise Expenditure -> Total Expenditure (Centre)
    "S_254": "S_218",  # Centre's Gross Fiscal Deficit -> Fiscal Deficit % of BE
    # Domain 7 duplicates
    "S_282": "S_265",  # Forex Reserves (India) -> Weekly FX Reserves
    "S_285": "S_019",  # Import of Capital Goods -> Non-Oil Non-Gold Capital Goods Imports
    "S_288": "S_262",  # Current Account Deficit / Balance -> CAD % of GDP
    "S_298": "S_289",  # DXY (D8) -> US Dollar Index (DXY)
    "S_319": "S_271",  # FDI Inflows (D8) -> Gross FDI by Sector / State
    "S_353": "S_270",  # Landing Crude Oil -> Indian Basket Crude
    # Domain 8 duplicates
    "S_317": "S_303",  # Mutual Fund Net Inflows — Equity -> MF Implied Net Flows by Category
    "S_318": "S_314",  # Mutual Fund Net Inflows — Debt -> Debt Mutual Fund Net Inflows
    "S_351": "S_294",  # Landing FII Flows -> FPI Flows % of Free Float
    "S_352": "S_301",  # Landing DII Flows -> Daily DII Flows — Mutual Funds
    # Domain 9 duplicates
    "S_346": "S_344",  # NSE Sectoral 1Y Forward P/E -> Sectoral 1Y Forward P/E Heatmap
    "S_347": "S_058",  # Pan-India Housing Sales -> Anarock Residential Absorption
    "S_348": "S_056",  # Pan-India New Launches -> RERA Project Launches
    "S_349": "S_075",  # Pan-India Unsold Inventory -> Pan-India Housing Unsold Inventory (% YoY)
    "S_350": "S_057",  # Pan-India Residential Price/sqft -> RBI Housing Price Index (HPI)
}

# Exact duplicate or single-constituent repeat consolidated rows removed (97 -> 89)
DUPLICATE_CONSOLIDATED_IDS: set[str] = {
    "C_026",  # Exact duplicate of C_003 (Heavy-Capex Core Sub-Basket)
    "C_031",  # Exact duplicate of C_001 (India Freight & Logistics Pulse)
    "C_039",  # Exact duplicate of C_006 (Housing Cycle Composite)
    "C_079",  # Exact duplicate of C_010 (Global Risk Appetite & EM Liquidity Gauge)
    "C_088",  # Exact duplicate of C_023 (Equity Risk-Reward Matrix: BYEY + ROE)
    "C_092",  # Single-constituent repeat of S_342 (CAPE Ratio)
    "C_093",  # Single-constituent repeat of S_343 (Nifty Forward PE 1Y)
    "C_097",  # Repeats C_050 (M1/M2) + C_055 (Reserve Money M0)
}


def export_catalog_views(
    store: MacroStore,
    *,
    workbook_path: Path = DEFAULT_WORKBOOK_PATH,
    out_dir: Path = DEFAULT_OUT_DIR,
) -> dict[str, Path]:
    if not workbook_path.exists():
        logger.warning("Catalog workbook not found at %s; skipping catalog_views export", workbook_path)
        return {}

    out_dir.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.load_workbook(workbook_path, data_only=True)
    s2 = wb["Indicators Master List"]
    s3 = wb["Composite Indicators"]

    # Preload live source URLs & Gold staleness from DuckDB for Data Health Tracker
    silver_urls: dict[str, str] = {}
    try:
        for sid_db, surl in store.con.execute(
            """
            SELECT series_id, MAX(source_url)
            FROM fact_observations
            WHERE source_url IS NOT NULL AND source_url <> ''
            GROUP BY 1
            """
        ).fetchall():
            if sid_db and surl:
                silver_urls[str(sid_db)] = str(surl)
    except Exception:
        pass

    gold_urls: dict[str, str] = {}
    gold_stale_map: dict[str, bool] = {}
    try:
        for iid, surl in store.con.execute(
            "SELECT indicator_id, source_url FROM dim_series WHERE source_url IS NOT NULL AND source_url <> ''"
        ).fetchall():
            if iid and surl:
                gold_urls[str(iid)] = str(surl)
        for iid, stale in store.con.execute(
            """
            SELECT indicator_id, is_stale
            FROM (
                SELECT indicator_id, is_stale,
                       ROW_NUMBER() OVER (PARTITION BY indicator_id ORDER BY obs_date DESC) AS rn
                FROM fact_indicators_gold
            )
            WHERE rn = 1
            """
        ).fetchall():
            if iid is not None:
                gold_stale_map[str(iid)] = bool(stale)
    except Exception:
        pass

    today = dt.date.today()
    standalone_items: list[dict[str, Any]] = []
    series_payload: dict[str, dict[str, list[Any]]] = {}
    by_norm: dict[str, dict[str, Any]] = {}
    by_sid: dict[str, dict[str, Any]] = {}
    dropped_norm_to_canonical_sid: dict[str, str] = {}

    for idx, row in enumerate(s2.iter_rows(min_row=2, values_only=True), start=1):
        domain = str(row[0] or "").strip()
        orig_group = str(row[1] or "").strip()
        name = str(row[2] or "").strip()
        if not name:
            continue
        sid = f"S_{idx:03d}"
        if sid in DUPLICATE_STANDALONE_TO_CANONICAL:
            dropped_norm_to_canonical_sid[_norm(name)] = DUPLICATE_STANDALONE_TO_CANONICAL[sid]
            continue
        # Move the sole non-duplicate Landing Page item (S_355 WPI) into Domain 3 (Inflation & Prices)
        if sid == "S_355" and domain == "Landing Page Indicators":
            domain = "3. Inflation & Prices"
        dom_num, dom_slug, dom_short = DOMAIN_SLUGS.get(domain, (9, "domain_9", domain))

        spec = SINGLE_SERIES_MAP.get(_norm(name))
        has_data = False
        dates: list[str] = []
        vals: list[float] = []
        unit_type, dec = "num", 2
        source_ref = ""
        gold_stale: bool | None = None
        if spec:
            tbl, key, transform, unit_type, dec, base_yr = spec
            dates, vals = _load_series_df(store, tbl, key, transform, base_yr)
            has_data = bool(dates and vals)
            source_ref = f"{tbl}:{key}"
            if tbl == "gold" and key in gold_stale_map:
                gold_stale = gold_stale_map[key]

        latest_val = vals[-1] if has_data else None
        min_date = dates[0] if has_data else None
        obs_date = dates[-1] if has_data else None
        obs_short = dt.date.fromisoformat(obs_date).strftime("%d %b %y") if obs_date else "—"
        age_days = max(0, (today - dt.date.fromisoformat(obs_date)).days) if obs_date else None
        history_span = f"{min_date[:4]}–{obs_date[:4]}" if (min_date and obs_date) else "—"
        is_stale = _infer_is_stale(dates, age_days, gold_stale=gold_stale) if has_data else False
        source_text = str(row[4] or "").strip()
        source_url = _infer_source_url(source_ref, source_text, silver_urls, gold_urls)
        mom, yoy, short_dir = _compute_mom_yoy(dates, vals, unit_type, dec) if has_data else (
            {"text": "—", "dir": "flat", "ref": "No live feed"},
            {"text": "—", "dir": "flat", "ref": "No live feed"},
            "flat",
        )

        if has_data:
            series_payload[sid] = {"dates": dates, "values": vals}

        item = {
            "id": sid,
            "domain": domain,
            "domain_num": dom_num,
            "domain_slug": dom_slug,
            "domain_short": dom_short,
            "original_group": orig_group,
            "name": name,
            "construction": str(row[3] or "").strip(),
            "source": source_text,
            "source_url": source_url,
            "access_method": str(row[5] or "").strip(),
            "why_good": str(row[6] or "").strip(),
            "has_data": has_data,
            "source_ref": source_ref,
            "obs_count": len(dates),
            "min_date": min_date,
            "history_span": history_span,
            "obs_date": obs_date,
            "obs_date_short": obs_short,
            "data_age_days": age_days,
            "is_stale": is_stale,
            "unit_type": unit_type,
            "value_latest": round(latest_val, 4) if latest_val is not None else None,
            "formatted_value": _format_val(latest_val, unit_type, dec) if has_data else "—",
            "mom": mom,
            "yoy": yoy,
            "direction": short_dir,
        }
        standalone_items.append(item)
        by_sid[sid] = item
        # Prefer first match (domain-specific row over Landing Page Indicators row)
        by_norm.setdefault(_norm(name), item)

    # Alias dropped duplicate names -> their canonical kept standalone item so Consolidated
    # Indicator constituent lookups resolve seamlessly with zero broken links.
    for dropped_norm, canon_sid in dropped_norm_to_canonical_sid.items():
        if canon_sid in by_sid:
            by_norm.setdefault(dropped_norm, by_sid[canon_sid])

    # Build Consolidated Indicators (filtered to unique composites)
    consolidated_items: list[dict[str, Any]] = []
    for idx, row in enumerate(s3.iter_rows(min_row=2, values_only=True), start=1):
        tier_raw = str(row[0] or "").strip()
        domain = str(row[1] or "").strip()
        name = str(row[2] or "").strip()
        if not name:
            continue
        cid = f"C_{idx:03d}"
        if cid in DUPLICATE_CONSOLIDATED_IDS:
            continue
        if "Tier 1" in tier_raw:
            tier_code, tier_label = "T1", "Tier 1 · Core Index"
        elif "Tier 2" in tier_raw:
            tier_code, tier_label = "T2", "Tier 2 · Analyst Signal"
        else:
            tier_code, tier_label = "T3", "Tier 3 · Combined Group"

        dom_num, dom_slug, dom_short = DOMAIN_SLUGS.get(domain, (9, "domain_9", domain))

        parsed_c = _parse_constituents(row[3])
        linked_c: list[dict[str, Any]] = []
        seen_sids: set[str] = set()
        for pc in parsed_c:
            match = _match_standalone(pc["raw_label"], by_norm)
            if match and match["id"] in seen_sids:
                continue
            if match:
                seen_sids.add(match["id"])
            linked_c.append(
                {
                    "label": pc["raw_label"],
                    "weight": round(pc["weight"], 1),
                    "inverted": pc["inverted"],
                    "standalone_id": match["id"] if match else None,
                    "standalone_name": match["name"] if match else pc["raw_label"],
                    "has_data": bool(match["has_data"]) if match else False,
                    "formatted_value": match["formatted_value"] if match else "—",
                    "obs_date_short": match["obs_date_short"] if match else "—",
                    "direction": match["direction"] if match else "flat",
                    "mom_text": match["mom"]["text"] if match else "—",
                }
            )

        live_c = sum(1 for x in linked_c if x["has_data"])
        c_dates, c_vals = _compute_composite_zscore(linked_c, series_payload)
        has_data = bool(c_dates and c_vals)
        if has_data:
            series_payload[cid] = {"dates": c_dates, "values": c_vals}

        latest_val = c_vals[-1] if has_data else None
        min_date = c_dates[0] if has_data else None
        obs_date = c_dates[-1] if has_data else None
        obs_short = dt.date.fromisoformat(obs_date).strftime("%d %b %y") if obs_date else "—"
        age_days = max(0, (today - dt.date.fromisoformat(obs_date)).days) if obs_date else None
        history_span = f"{min_date[:4]}–{obs_date[:4]}" if (min_date and obs_date) else "—"
        is_stale = _infer_is_stale(c_dates, age_days) if has_data else False
        first_url = next(
            (by_norm.get(_norm(x["standalone_name"]), {}).get("source_url", "") for x in linked_c if x["has_data"]),
            "",
        )
        mom, yoy, short_dir = _compute_mom_yoy(c_dates, c_vals, "zscore", 2) if has_data else (
            {"text": "—", "dir": "flat", "ref": "No live constituents"},
            {"text": "—", "dir": "flat", "ref": "No live constituents"},
            "flat",
        )

        consolidated_items.append(
            {
                "id": cid,
                "tier_code": tier_code,
                "tier_label": tier_label,
                "domain": domain,
                "domain_num": dom_num,
                "domain_slug": dom_slug,
                "domain_short": dom_short,
                "name": name,
                "formula": str(row[4] or "").strip(),
                "why_single": str(row[5] or "").strip(),
                "what_explains": str(row[6] or "").strip(),
                "constituents": linked_c,
                "constituent_total": len(linked_c),
                "constituent_live": live_c,
                "has_data": has_data,
                "obs_count": len(c_dates),
                "min_date": min_date,
                "history_span": history_span,
                "obs_date": obs_date,
                "obs_date_short": obs_short,
                "data_age_days": age_days,
                "is_stale": is_stale,
                "source_url": first_url,
                "unit_type": "zscore",
                "value_latest": round(latest_val, 3) if latest_val is not None else None,
                "formatted_value": _format_val(latest_val, "zscore", 2) if has_data else "—",
                "mom": mom,
                "yoy": yoy,
                "direction": short_dir,
            }
        )

    views_payload = {
        "generated_at_ist": dt.datetime.now(dt.timezone(dt.timedelta(hours=5, minutes=30))).strftime("%d %b %Y %H:%M IST"),
        "counts": {
            "standalone_total": len(standalone_items),
            "standalone_live": sum(1 for x in standalone_items if x["has_data"]),
            "standalone_dedup_removed": len(DUPLICATE_STANDALONE_TO_CANONICAL),
            "consolidated_total": len(consolidated_items),
            "consolidated_live": sum(1 for x in consolidated_items if x["has_data"]),
            "consolidated_dedup_removed": len(DUPLICATE_CONSOLIDATED_IDS),
            "tier_1": sum(1 for x in consolidated_items if x["tier_code"] == "T1"),
            "tier_2": sum(1 for x in consolidated_items if x["tier_code"] == "T2"),
            "tier_3": sum(1 for x in consolidated_items if x["tier_code"] == "T3"),
        },
        "standalone": standalone_items,
        "consolidated": consolidated_items,
    }

    views_path = out_dir / "catalog_views.json"
    series_path = out_dir / "catalog_series.json"
    views_path.write_text(json.dumps(_sanitize(views_payload), allow_nan=False), encoding="utf-8")
    series_path.write_text(json.dumps(_sanitize(series_payload), allow_nan=False), encoding="utf-8")
    logger.info(
        "Exported catalog_views.json (%d/%d standalone live, %d/%d consolidated live)",
        views_payload["counts"]["standalone_live"],
        views_payload["counts"]["standalone_total"],
        views_payload["counts"]["consolidated_live"],
        views_payload["counts"]["consolidated_total"],
    )
    return {"catalog_views": views_path, "catalog_series": series_path}


if __name__ == "__main__":
    store = MacroStore("data/macro.duckdb")
    try:
        paths = export_catalog_views(store)
        print("Wrote:", {k: str(v) for k, v in paths.items()})
    finally:
        store.close()
