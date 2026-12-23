"""
Milestone 2 Verification Tests — Idempotency, Bronze Raw Archival, Loud Failure Logging & NSE Adapter.
"""

from __future__ import annotations

import datetime as dt
import logging
from pathlib import Path

import pytest

from src.extractors.base import ExtractorBundle
from src.extractors.nse_connector import InternalNSEConnectorAdapter
from src.run_pipeline import ingest_bundles, run_pipeline
from src.storage.duckdb_store import MacroStore

REPO_ROOT = Path(__file__).resolve().parents[1]
LIVE_DB_PATH = REPO_ROOT / "data" / "macro.duckdb"
BRONZE_ROOT = REPO_ROOT / "data" / "bronze"
WAVE_1_MODULES = (
    "global_fred_wb",
    "fbil_ccil",
    "nse_connector",
    "mospi_api",
    "eai_labour",
)


def test_idempotent_upsert_zero_duplicates_and_revision_capture(tmp_path: Path) -> None:
    """Re-ingesting identical data inserts 0 rows and preserves COUNT(*); revisions create a new vintage."""
    db_path = tmp_path / "test_macro.duckdb"
    bronze_dir = tmp_path / "bronze"
    store = MacroStore(db_path)
    try:
        bundle_v1: list[ExtractorBundle] = [
            {
                "filename": "sample_cpi.json",
                "raw_bytes": b'{"index": 198.5}',
                "native_freq": "M",
                "records": [
                    {
                        "series_id": "MOSPI_CPI_COMBINED_GENERAL",
                        "obs_date": dt.date(2025, 12, 31),
                        "value": 198.5,
                        "base_year": "2012",
                    }
                ],
                "vintage_date": dt.date(2026, 1, 12),
            }
        ]

        ins_1, rev_1 = ingest_bundles(
            store, "run-1", "mospi_api", bundle_v1, bronze_root=bronze_dir, run_date=dt.date(2026, 1, 12)
        )
        count_after_1 = store.con.execute("SELECT COUNT(*) FROM fact_observations").fetchone()[0]
        assert ins_1 == 1
        assert rev_1 == 0
        assert count_after_1 == 1

        # Exact re-run (same raw bytes -> SHA-256 skip)
        ins_2, rev_2 = ingest_bundles(
            store, "run-2", "mospi_api", bundle_v1, bronze_root=bronze_dir, run_date=dt.date(2026, 1, 12)
        )
        count_after_2 = store.con.execute("SELECT COUNT(*) FROM fact_observations").fetchone()[0]
        assert ins_2 == 0
        assert rev_2 == 0
        assert count_after_2 == count_after_1

        # Re-run with different raw wrapper bytes but identical observation value -> still 0 inserts
        bundle_same_val: list[ExtractorBundle] = [
            {
                "filename": "sample_cpi_v2_same.json",
                "raw_bytes": b'{"index": 198.5, "refetched": true}',
                "native_freq": "M",
                "records": [
                    {
                        "series_id": "MOSPI_CPI_COMBINED_GENERAL",
                        "obs_date": dt.date(2025, 12, 31),
                        "value": 198.5,
                        "base_year": "2012",
                    }
                ],
                "vintage_date": dt.date(2026, 1, 13),
            }
        ]
        ins_3, rev_3 = ingest_bundles(
            store, "run-3", "mospi_api", bundle_same_val, bronze_root=bronze_dir, run_date=dt.date(2026, 1, 13)
        )
        count_after_3 = store.con.execute("SELECT COUNT(*) FROM fact_observations").fetchone()[0]
        assert ins_3 == 0
        assert rev_3 == 0
        assert count_after_3 == count_after_1

        # Genuine official revision on a later vintage_date -> captured cleanly without overwriting first print
        bundle_revised: list[ExtractorBundle] = [
            {
                "filename": "sample_cpi_revised.json",
                "raw_bytes": b'{"index": 198.9}',
                "native_freq": "M",
                "records": [
                    {
                        "series_id": "MOSPI_CPI_COMBINED_GENERAL",
                        "obs_date": dt.date(2025, 12, 31),
                        "value": 198.9,
                        "base_year": "2012",
                    }
                ],
                "vintage_date": dt.date(2026, 2, 12),
            }
        ]
        ins_4, rev_4 = ingest_bundles(
            store, "run-4", "mospi_api", bundle_revised, bronze_root=bronze_dir, run_date=dt.date(2026, 2, 12)
        )
        assert ins_4 == 1
        assert rev_4 == 1
        spliced = store.get_spliced_series("MOSPI_CPI_COMBINED_GENERAL", target_base_year="2012")
        assert len(spliced) == 1
        assert spliced.iloc[0]["value_first_print"] == pytest.approx(198.5)
        assert spliced.iloc[0]["value_latest"] == pytest.approx(198.9)
    finally:
        store.close()


def test_bronze_raw_files_exist_and_non_empty() -> None:
    """Every Wave 1 module must have non-empty immutable raw downloaded files under data/bronze/."""
    if not LIVE_DB_PATH.exists():
        pytest.skip("Live data/macro.duckdb not yet populated")

    for mod in WAVE_1_MODULES:
        mod_dir = BRONZE_ROOT / mod
        assert mod_dir.is_dir(), f"Missing Bronze directory for {mod}: {mod_dir}"
        files = [p for p in mod_dir.rglob("*") if p.is_file()]
        assert files, f"No Bronze raw files archived for {mod}"
        for f in files:
            assert f.stat().st_size > 0, f"Empty Bronze file archived: {f}"


def test_live_pipeline_runs_and_no_duplicates() -> None:
    """Verify live DuckDB has Wave 1 data, clean pipeline_runs audit rows, and zero duplicate keys."""
    if not LIVE_DB_PATH.exists():
        pytest.skip("Live data/macro.duckdb not yet populated")

    store = MacroStore(LIVE_DB_PATH)
    try:
        total_rows = store.con.execute("SELECT COUNT(*) FROM fact_observations").fetchone()[0]
        assert total_rows > 10_000, f"Expected multi-year Wave 1 history, got only {total_rows} rows"

        # Primary-key uniqueness & no duplicate (series_id, obs_date, base_year, vintage_date)
        distinct_rows = store.con.execute(
            """
            SELECT COUNT(*) FROM (
                SELECT DISTINCT series_id, obs_date, base_year, vintage_date
                FROM fact_observations
            )
            """
        ).fetchone()[0]
        assert total_rows == distinct_rows

        # Every Wave 1 module must have a latest run status of SUCCESS or NO_NEW_DATA (no silent failures)
        for mod in WAVE_1_MODULES:
            latest = store.con.execute(
                """
                SELECT status FROM pipeline_runs
                WHERE module_name = ?
                ORDER BY run_timestamp DESC
                LIMIT 1
                """,
                [mod],
            ).fetchone()
            assert latest is not None, f"No pipeline_runs audit row found for {mod}"
            assert latest[0] in {"SUCCESS", "NO_NEW_DATA"}, (
                f"Latest run for {mod} was {latest[0]!r}, expected SUCCESS or NO_NEW_DATA"
            )
    finally:
        store.close()


def test_pipeline_logs_failure_loudly(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """A failing extractor MUST log FAILED to pipeline_runs and return non-zero exit code."""
    import src.extractors.global_fred_wb as gfw

    def _boom(mode: str = "daily") -> list[ExtractorBundle]:
        raise RuntimeError("Simulated upstream primary source outage")

    monkeypatch.setattr(gfw, "extract", _boom)
    db_path = tmp_path / "fail_test.duckdb"
    rc = run_pipeline(
        mode="daily",
        module_filter="global_fred_wb",
        force=True,
        db_path=db_path,
        catalog_path=REPO_ROOT / "config" / "series_catalog.yaml",
        calendar_path=REPO_ROOT / "config" / "release_calendar.yaml",
    )
    assert rc == 1

    store = MacroStore(db_path)
    try:
        row = store.con.execute(
            "SELECT status, error_message FROM pipeline_runs WHERE module_name = 'global_fred_wb'"
        ).fetchone()
        assert row is not None
        assert row[0] == "FAILED"
        assert "Simulated upstream primary source outage" in (row[1] or "")
    finally:
        store.close()


def test_internal_nse_adapter_skips_cleanly_without_credentials(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    """If .env credentials are unset, InternalNSEConnectorAdapter logs a warning and returns []."""
    for var in ("NSE_INTERNAL_ENABLED", "NSE_INTERNAL_API_BASE_URL", "NSE_INTERNAL_API_KEY"):
        monkeypatch.delenv(var, raising=False)

    adapter = InternalNSEConnectorAdapter(env_path=str(tmp_path / "nonexistent.env"))
    assert not adapter.is_configured

    with caplog.at_level(logging.WARNING):
        result = adapter.fetch_bundles(mode="daily")

    assert result == []
    assert any("skipping internal adapter" in rec.message.lower() for rec in caplog.records)


def test_landing_27_history_depth() -> None:
    """Verify backfilled multi-year Landing-27 indicators have >= 12 observations in Gold."""
    if not LIVE_DB_PATH.exists():
        pytest.skip("Live data/macro.duckdb not yet populated")

    # Series currently sourced from single-month RBI Bulletin / live daily block-deal snapshot
    # (will accumulate history on daily/monthly runs or multi-bulletin archive expansion)
    single_release_allowlist = {
        "D2_02_RURAL_WAGES_MGNREGA",
        "D4_02_DURABLE_LIQUIDITY_NDTL",
        "D5_01_SCB_CREDIT_DEPOSIT_CD",
        "D5_02_SECTORAL_CREDIT_REAL_MFG",
        "D5_05_CORP_BOND_SPREADS",
        "D6_01_CENTRAL_CAPEX_IEBR",
        "D6_03_FISCAL_DEFICIT_CAPEX_REVEX",
        "D6_06_NET_DOMESTIC_GST_STATE",
        "D7_03_EXTERNAL_SOLVENCY_COMPOSITE",
        "D8_08_NET_SECONDARY_BID",
    }

    store = MacroStore(LIVE_DB_PATH)
    try:
        rows = store.con.execute(
            """
            SELECT d.indicator_id, COUNT(g.obs_date) AS gold_rows
            FROM dim_series d
            JOIN fact_indicators_gold g ON d.indicator_id = g.indicator_id
            WHERE d.is_landing_3 = TRUE
            GROUP BY 1
            """
        ).fetchall()
        assert len(rows) >= 24, f"Expected >=24 Landing-27 indicators in Gold, found {len(rows)}"

        shallow = [
            (ind_id, cnt)
            for ind_id, cnt in rows
            if cnt < 12 and ind_id not in single_release_allowlist
        ]
        assert not shallow, f"Landing-27 indicators below 12-row history threshold: {shallow}"
    finally:
        store.close()

