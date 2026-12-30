"""
Milestone 6 Verification Tests — Two-Tier Static JSON Export & Live Dashboard Wiring:
  1. Generates landing.json + domains/domain_1..9.json with zero NaN/Infinity values.
  2. Asserts exactly 9 domains x 3 green flagship picks (27 total) and 10 Landing Page KPIs.
  3. Asserts every loaded tile has non-null obs_date & integer data_age_days, and every
     unloaded tile has has_data=False with explicit pipeline_status.
  4. Reconciles live JSON numbers for 3 sample indicators directly against DuckDB fact_indicators_gold.
  5. Asserts zero active genSeries() calls remain in dist/index.html.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pytest

from src.exporters.build_json import export_all
from src.storage.duckdb_store import MacroStore

REPO_ROOT = Path(__file__).resolve().parents[1]
LIVE_DB_PATH = REPO_ROOT / "data" / "macro.duckdb"
HOUSE_VIEWS_PATH = REPO_ROOT / "config" / "house_views.yaml"
DASHBOARD_HTML_PATH = REPO_ROOT / "dist" / "index.html"


def _strict_load_json(path: Path) -> Any:
    """Parse JSON while explicitly rejecting NaN / Infinity / -Infinity constants."""

    def _reject_non_finite(token: str) -> Any:
        raise ValueError(f"Non-finite JSON constant {token!r} found in {path}")

    return json.loads(path.read_text(encoding="utf-8"), parse_constant=_reject_non_finite)


def test_json_export_structure_freshness_and_strict_numbers(tmp_path: Path) -> None:
    if not LIVE_DB_PATH.exists():
        pytest.skip("Live data/macro.duckdb not yet populated")

    store = MacroStore(LIVE_DB_PATH)
    try:
        written = export_all(store, out_dir=tmp_path, house_views_path=HOUSE_VIEWS_PATH)
    finally:
        store.close()

    assert "landing" in written
    for i in range(1, 10):
        assert f"domain_{i}" in written
        assert (tmp_path / "domains" / f"domain_{i}.json").exists()

    # Strict parse (fails on any NaN/Infinity)
    landing = _strict_load_json(tmp_path / "landing.json")
    domains = landing["domains"]
    assert len(domains) == 9, f"Expected 9 domains, got {len(domains)}"

    green_items = [item for d in domains for item in d["items"]]
    assert len(green_items) == 27, f"Expected 27 flagship indicators (9x3), got {len(green_items)}"
    for d in domains:
        assert len(d["items"]) == 3, f"Domain {d['slug']} must have exactly 3 green picks"

    # 10 Landing Page KPIs
    assert len(landing["landing_kpis"]) == 10

    # Every tile must expose obs_date and data_age_days when loaded, or explicit pipeline_status when empty
    for item in green_items + landing["ticker"] + landing["landing_kpis"]:
        assert "obs_date" in item
        assert "data_age_days" in item
        if item["has_data"]:
            assert item["obs_date"] is not None
            assert isinstance(item["data_age_days"], int)
        else:
            assert item["pipeline_status"] is not None

    # Strictly parse all 9 domain JSON files and verify 94 total indicators
    total_domain_inds = 0
    for i in range(1, 10):
        dom_json = _strict_load_json(tmp_path / "domains" / f"domain_{i}.json")
        total_domain_inds += len(dom_json["indicators"])
    assert total_domain_inds == 94

    # Strictly parse domain_indexes.json for v5.1 weighted studio
    dom_idx = _strict_load_json(tmp_path / "domain_indexes.json")
    assert len(dom_idx["catalog"]) == 9
    assert len(dom_idx["dates"]) == 120
    for d in dom_idx["catalog"]:
        assert sum(dom_idx["default_weights"][d["slug"]].values()) == 100


def test_json_values_match_duckdb_gold_exactly(tmp_path: Path) -> None:
    if not LIVE_DB_PATH.exists():
        pytest.skip("Live data/macro.duckdb not yet populated")

    store = MacroStore(LIVE_DB_PATH)
    try:
        export_all(store, out_dir=tmp_path, house_views_path=HOUSE_VIEWS_PATH)
        sample_ids = [
            "D1_01_GDP_GVA_DEFLATOR",
            "D3_01_CPI_HEADLINE_CORE",
            "D4_01_REAL_POLICY_RATE",
        ]
        landing = _strict_load_json(tmp_path / "landing.json")
        by_id = {it["indicator_id"]: it for d in landing["domains"] for it in d["items"]}

        for ind_id in sample_ids:
            row = store.con.execute(
                """
                SELECT obs_date, value_latest, data_age_days
                FROM fact_indicators_gold
                WHERE indicator_id = ?
                ORDER BY obs_date DESC
                LIMIT 1
                """,
                [ind_id],
            ).fetchone()
            assert row is not None, f"Missing DuckDB Gold row for {ind_id}"
            assert ind_id in by_id, f"{ind_id} missing from landing.json flagship picks"
            item = by_id[ind_id]
            assert item["obs_date"] == str(row[0])
            assert item["value_latest"] == pytest.approx(round(float(row[1]), 4), abs=1e-4)
            assert item["data_age_days"] == int(row[2])
    finally:
        store.close()


def test_dashboard_html_has_no_active_synthetic_generators() -> None:
    html = DASHBOARD_HTML_PATH.read_text(encoding="utf-8")
    assert "genSeries(" not in html, "Synthetic genSeries() must not exist in dist/index.html"
    assert "genFirstPrint(" not in html, "Synthetic genFirstPrint() must not exist in dist/index.html"
    assert "./data/landing.json" in html
    assert "./data/domains/" in html
    assert "./data/catalog_views.json" in html
    assert "./data/catalog_series.json" in html


def test_catalog_views_standalone_and_consolidated_integrity(tmp_path: Path) -> None:
    if not LIVE_DB_PATH.exists():
        pytest.skip("Live data/macro.duckdb not yet populated")

    store = MacroStore(LIVE_DB_PATH)
    try:
        written = export_all(store, out_dir=tmp_path, house_views_path=HOUSE_VIEWS_PATH)
    finally:
        store.close()

    assert "catalog_views" in written
    assert "catalog_series" in written
    views = _strict_load_json(tmp_path / "catalog_views.json")
    series = _strict_load_json(tmp_path / "catalog_series.json")
    assert views["counts"]["standalone_total"] == 293
    assert views["counts"]["standalone_dedup_removed"] == 66
    assert views["counts"]["consolidated_total"] == 89
    assert views["counts"]["consolidated_dedup_removed"] == 8
    assert views["counts"]["tier_1"] == 13
    assert views["counts"]["tier_2"] == 11
    assert views["counts"]["tier_3"] == 65
    assert views["counts"]["standalone_live"] > 100
    assert views["counts"]["consolidated_live"] > 50
    # Every live indicator must have matching non-empty date/value arrays
    for item in views["standalone"] + views["consolidated"]:
        if item["has_data"]:
            ser = series.get(item["id"])
            assert ser and len(ser["dates"]) == len(ser["values"]) and len(ser["dates"]) >= 1
