"""
India Macro Pulse — Macro Synthesis & Composite Engine
Computes top-down investment synthesis strictly from `fact_indicators_gold` in DuckDB:
  1. Regime Quadrant (Goldilocks / Reflation / Stagflation / Slowdown)
  2. Cycle Phase Probabilities (Early Expansion, Mid-Cycle Expansion, Late Cycle, Contraction -> 100%)
  3. Oaktree Market Temperature (0-100 composite percentile)
  4. Risk Watchlist (explicit threshold triggers -> GREEN / AMBER / RED)
  5. 12 Inflection Monitors (3M directional momentum across macro & market pillars)
"""

from __future__ import annotations

import math
from pathlib import Path
from typing import Any

from src.storage.duckdb_store import MacroStore


def _load_latest_gold(store: MacroStore) -> dict[str, dict[str, Any]]:
    rows = store.con.execute(
        """
        SELECT
            indicator_id,
            arg_max(obs_date, obs_date) AS obs_date,
            arg_max(fy_label, obs_date) AS fy_label,
            arg_max(value_latest, obs_date) AS value_latest,
            arg_max(delta_3m, obs_date) AS delta_3m,
            arg_max(zscore_20y, obs_date) AS zscore_20y,
            arg_max(pctile_20y, obs_date) AS pctile_20y,
            arg_max(pctile_post2016, obs_date) AS pctile_post2016,
            arg_max(data_age_days, obs_date) AS data_age_days,
            arg_max(is_stale, obs_date) AS is_stale
        FROM fact_indicators_gold
        GROUP BY indicator_id
        """
    ).fetchall()
    cols = [
        "indicator_id", "obs_date", "fy_label", "value_latest", "delta_3m",
        "zscore_20y", "pctile_20y", "pctile_post2016", "data_age_days", "is_stale",
    ]
    return {r[0]: dict(zip(cols, r)) for r in rows}


def _avg_metric(latest: dict[str, dict[str, Any]], ids: list[str], field: str) -> float:
    vals = [float(latest[i][field]) for i in ids if i in latest and latest[i].get(field) is not None and not math.isnan(float(latest[i][field]))]
    return sum(vals) / len(vals) if vals else 0.0


def compute_regime_quadrant(latest: dict[str, dict[str, Any]]) -> dict[str, Any]:
    growth_ids = ["D1_01_GDP_GVA_DEFLATOR", "D1_02_CORE_HEAVY_CAPEX", "D1_03_IIP_USE_BASED"]
    inflation_ids = ["D3_01_CPI_HEADLINE_CORE", "D3_08_CPI_IW_AL_VS_URBAN", "D3_09_IMPORTED_INFLATION"]

    growth_z = round(_avg_metric(latest, growth_ids, "zscore_20y"), 3)
    inflation_z = round(_avg_metric(latest, inflation_ids, "zscore_20y"), 3)

    if growth_z >= 0 and inflation_z < 0:
        quadrant = "Goldilocks"
    elif growth_z >= 0 and inflation_z >= 0:
        quadrant = "Reflation"
    elif growth_z < 0 and inflation_z >= 0:
        quadrant = "Stagflation"
    else:
        quadrant = "Slowdown"

    return {
        "quadrant": quadrant,
        "growth_zscore": growth_z,
        "inflation_zscore": inflation_z,
    }


def compute_cycle_probabilities(regime: dict[str, Any], latest: dict[str, dict[str, Any]]) -> dict[str, float]:
    g = regime["growth_zscore"]
    inf = regime["inflation_zscore"]
    rate_z = _avg_metric(latest, ["D4_01_REAL_POLICY_RATE", "D4_04_GSEC_CURVE_SLOPE"], "zscore_20y")

    raw_scores = {
        "early_expansion": max(0.05, 0.8 + 0.6 * g - 0.8 * inf - 0.5 * rate_z),
        "mid_expansion": max(0.05, 1.2 + 0.7 * g - 0.3 * abs(inf)),
        "late_cycle": max(0.05, 0.7 + 0.3 * g + 0.7 * inf + 0.6 * rate_z),
        "contraction": max(0.05, 0.5 - 0.9 * g + 0.4 * inf + 0.4 * rate_z),
    }
    exps = {k: math.exp(min(max(v, -5.0), 5.0)) for k, v in raw_scores.items()}
    total = sum(exps.values())
    probs = {k: round((v / total) * 100.0, 1) for k, v in exps.items()}
    # Ensure exact 100.0 sum after rounding
    diff = round(100.0 - sum(probs.values()), 1)
    top_key = max(probs, key=lambda k: probs[k])
    probs[top_key] = round(probs[top_key] + diff, 1)
    return probs


def compute_oaktree_temperature(latest: dict[str, dict[str, Any]]) -> dict[str, Any]:
    temp_ids = [
        "D8_09_RETAIL_LEVERAGE_MTF_FO",
        "D8_03_GLOBAL_RISK_APPETITE",
        "D4_04_GSEC_CURVE_SLOPE",
        "D8_04_DAILY_DII_MF_INS",
        "D9_11_CAPE_SHILLER_PE",
        "D9_12_BUFFET_MCAP_GDP",
    ]
    pcts = [float(latest[i]["pctile_20y"]) for i in temp_ids if i in latest and latest[i].get("pctile_20y") is not None]
    score = round(sum(pcts) / len(pcts), 1) if pcts else 50.0
    if score < 25:
        band = "Cold"
    elif score < 45:
        band = "Cool"
    elif score < 65:
        band = "Warm"
    elif score < 80:
        band = "Hot"
    else:
        band = "Overheated"
    return {"score": score, "band": band, "inputs_used": len(pcts)}


def compute_risk_watchlist(latest: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
    rules = [
        ("D1_01_GDP_GVA_DEFLATOR", "Nominal GDP below 9.5%", "lt", 9.5, 10.5),
        ("D3_01_CPI_HEADLINE_CORE", "Headline CPI above 5.5%", "gt", 5.5, 4.8),
        ("D3_04_WPI_MFG_VS_CORE_CPI", "WPI Mfg - CPI spread > +150 bps", "gt", 150.0, 100.0),
        ("D4_01_REAL_POLICY_RATE", "Real Policy Rate > +2.0%", "gt", 2.0, 1.5),
        ("D4_06_WACR_TREPS_CORRIDOR", "WACR above Repo by > +25 bps", "gt", 25.0, 10.0),
        ("D7_06_INDIAN_CRUDE_INR", "Indian Crude in INR > ₹7,500/bbl", "gt", 7500.0, 6500.0),
        ("D8_03_GLOBAL_RISK_APPETITE", "US 10Y TIPS Real Yield > 2.25%", "gt", 2.25, 1.90),
    ]
    watchlist: list[dict[str, Any]] = []
    for ind_id, rule_name, op, red_thr, amber_thr in rules:
        row = latest.get(ind_id)
        if not row or row["value_latest"] is None:
            watchlist.append({"indicator_id": ind_id, "rule": rule_name, "status": "PENDING", "value": None, "obs_date": None})
            continue
        val = float(row["value_latest"])
        if (op == "gt" and val > red_thr) or (op == "lt" and val < red_thr):
            status = "RED"
        elif (op == "gt" and val > amber_thr) or (op == "lt" and val < amber_thr):
            status = "AMBER"
        else:
            status = "GREEN"
        watchlist.append(
            {
                "indicator_id": ind_id,
                "rule": rule_name,
                "status": status,
                "value": round(val, 2),
                "obs_date": str(row["obs_date"]),
                "data_age_days": int(row["data_age_days"]),
            }
        )
    return watchlist


def compute_12_inflection_monitors(latest: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
    monitor_defs = [
        ("Nominal Growth Impulse", "D1_01_GDP_GVA_DEFLATOR"),
        ("Heavy Capex Core Basket", "D1_02_CORE_HEAVY_CAPEX"),
        ("Capital Goods IIP", "D1_03_IIP_USE_BASED"),
        ("Headline CPI Trajectory", "D3_01_CPI_HEADLINE_CORE"),
        ("Converter Margin Spread (WPI-CPI)", "D3_04_WPI_MFG_VS_CORE_CPI"),
        ("Industrial Input Inflation", "D3_07_DOMESTIC_IND_INPUTS"),
        ("Real Policy Rate Stance", "D4_01_REAL_POLICY_RATE"),
        ("10Y G-Sec Yield Trend", "D4_04_GSEC_CURVE_SLOPE"),
        ("FX-Hedged Carry Spread", "D4_09_FX_HEDGED_CARRY"),
        ("Indian Basket Crude (INR)", "D7_06_INDIAN_CRUDE_INR"),
        ("Global Real Yield (US 10Y TIPS)", "D8_03_GLOBAL_RISK_APPETITE"),
        ("Domestic Institutional Bid (DII)", "D8_04_DAILY_DII_MF_INS"),
    ]
    monitors: list[dict[str, Any]] = []
    for title, ind_id in monitor_defs:
        row = latest.get(ind_id)
        if not row:
            monitors.append({"title": title, "indicator_id": ind_id, "direction": "PENDING", "value": None, "delta_3m": None})
            continue
        d3m = row.get("delta_3m")
        if d3m is None or math.isnan(float(d3m)):
            direction = "FLAT"
            d3m_val = None
        elif float(d3m) > 0:
            direction = "RISING"
            d3m_val = round(float(d3m), 3)
        elif float(d3m) < 0:
            direction = "FALLING"
            d3m_val = round(float(d3m), 3)
        else:
            direction = "FLAT"
            d3m_val = 0.0
        monitors.append(
            {
                "title": title,
                "indicator_id": ind_id,
                "direction": direction,
                "value": round(float(row["value_latest"]), 3),
                "delta_3m": d3m_val,
                "obs_date": str(row["obs_date"]),
                "data_age_days": int(row["data_age_days"]),
            }
        )
    return monitors


def compute_all_composites(db_path: str | Path = "data/macro.duckdb") -> dict[str, Any]:
    """Compute all macro synthesis composites from DuckDB `fact_indicators_gold`."""
    store = MacroStore(db_path)
    try:
        latest = _load_latest_gold(store)
    finally:
        store.close()

    regime = compute_regime_quadrant(latest)
    return {
        "regime_quadrant": regime,
        "cycle_probabilities": compute_cycle_probabilities(regime, latest),
        "oaktree_temperature": compute_oaktree_temperature(latest),
        "risk_watchlist": compute_risk_watchlist(latest),
        "inflection_monitors_12": compute_12_inflection_monitors(latest),
    }
