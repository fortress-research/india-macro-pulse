"""
Milestones 4-5 Verification Tests:
  1. Official-release reconciliation of 10 flagship Gold indicators against verified snapshot.
  2. Coverage check verifying all 94 cataloged indicators have Gold transformation specs.
  3. Loud failure logging proof: broken URLs log status='FAILED' in pipeline_runs & return exit code 1.
  4. Manual intake governance: APPROVAL_LOG.md enforcement (rejects unapproved CSVs loudly).
  5. Macro composites sanity (Regime Quadrant, Cycle Probabilities == 100%, Oaktree Temp in [0, 100], 12 monitors).
  6. XBRL INDAS XML parser verification.
"""

from __future__ import annotations

import json
from pathlib import Path

import pytest
import yaml

from src.extractors import manual_intake
from src.extractors.corp_xbrl_basel import parse_indas_xbrl_xml
from src.run_pipeline import run_pipeline
from src.storage.duckdb_store import MacroStore
from src.transforms.composites import compute_all_composites
from src.transforms.indicators import INDICATOR_SPECS

REPO_ROOT = Path(__file__).resolve().parents[1]
LIVE_DB_PATH = REPO_ROOT / "data" / "macro.duckdb"
SNAPSHOT_PATH = REPO_ROOT / "tests" / "fixtures" / "official_release_snapshot.json"
CATALOG_PATH = REPO_ROOT / "config" / "series_catalog.yaml"


def test_all_94_catalog_indicators_have_gold_specs() -> None:
    """Every indicator in config/series_catalog.yaml must be mapped in INDICATOR_SPECS."""
    catalog = yaml.safe_load(CATALOG_PATH.read_text(encoding="utf-8"))
    catalog_ids = {ind["indicator_id"] for ind in catalog["indicators"]}
    assert len(catalog_ids) == 94
    missing = catalog_ids - set(INDICATOR_SPECS.keys())
    assert not missing, f"Catalog indicators missing Gold transform specs: {sorted(missing)}"


def test_10_flagship_indicators_reconcile_to_official_snapshot() -> None:
    """Compare Gold values for 10 flagship indicators against verified official-release snapshot."""
    if not LIVE_DB_PATH.exists():
        pytest.skip("Live data/macro.duckdb not yet populated")

    snapshot = json.loads(SNAPSHOT_PATH.read_text(encoding="utf-8"))
    flagships = snapshot["flagship_indicators"]
    assert len(flagships) == 10

    store = MacroStore(LIVE_DB_PATH)
    try:
        for item in flagships:
            ind_id = item["indicator_id"]
            obs_date = item["obs_date"]
            expected = float(item["official_value"])
            tol = float(item["tolerance"])

            row = store.con.execute(
                """
                SELECT value_latest FROM fact_indicators_gold
                WHERE indicator_id = ? AND obs_date = ?
                """,
                [ind_id, obs_date],
            ).fetchone()
            assert row is not None, f"Missing Gold row for {ind_id} on {obs_date}"
            assert float(row[0]) == pytest.approx(expected, abs=tol), (
                f"Reconciliation drift for {ind_id} ({obs_date}): got {row[0]}, expected {expected} +/- {tol}"
            )
    finally:
        store.close()


def test_broken_url_logs_failed_loudly_and_exits_1(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """Broken upstream URL MUST log status='FAILED' in pipeline_runs and return exit code 1."""
    import src.extractors.energy_power as ep

    monkeypatch.setattr(ep, "GRID_INDIA_PSP_URLS", ("https://127.0.0.1:1/broken-psp",))
    monkeypatch.setattr(ep, "PPAC_CONS_URL", "https://127.0.0.1:1/broken-ppac")
    monkeypatch.setattr(ep, "PRAAPTI_API_URL", "https://127.0.0.1:1/broken-praapti")
    monkeypatch.setattr(ep, "NPP_REPORTS_URL", "https://127.0.0.1:1/broken-npp")

    # Speed up retry backoff inside the unit test
    import src.extractors.base as base_mod

    monkeypatch.setattr(base_mod, "DEFAULT_BACKOFF_SECONDS", (0.01, 0.01, 0.01))
    monkeypatch.setattr(base_mod, "DEFAULT_RETRY_ATTEMPTS", 1)

    db_path = tmp_path / "broken_url_test.duckdb"
    rc = run_pipeline(
        mode="daily",
        module_filter="energy_power",
        force=True,
        db_path=db_path,
        catalog_path=CATALOG_PATH,
        calendar_path=REPO_ROOT / "config" / "release_calendar.yaml",
    )
    assert rc == 1, "Broken URL must return non-zero exit code 1"

    store = MacroStore(db_path)
    try:
        row = store.con.execute(
            "SELECT status, error_message FROM pipeline_runs WHERE module_name = 'energy_power'"
        ).fetchone()
        assert row is not None
        assert row[0] == "FAILED"
        assert row[1] and "energy_power failed" in row[1]
    finally:
        store.close()


def test_manual_intake_enforces_approval_log(tmp_path: Path) -> None:
    """Approved CSV ingests cleanly; unapproved CSV raises PermissionError loudly."""
    upload_dir = tmp_path / "manual_uploads"
    upload_dir.mkdir()
    log_path = upload_dir / "APPROVAL_LOG.md"
    log_path.write_text(
        "| Filename | Series IDs | Source & License Status | Approved By | Approval Date | Justification |\n"
        "| :--- | :--- | :--- | :--- | :--- | :--- |\n"
        "| `approved_fwd_pe.csv` | `MANUAL_NIFTY_FWD_PE_1Y` | Consensus | Research Lead | 2026-12-23 | Lead approved |\n",
        encoding="utf-8",
    )

    approved_csv = upload_dir / "approved_fwd_pe.csv"
    approved_csv.write_text(
        "series_id,obs_date,value,base_year,native_freq\n"
        "MANUAL_NIFTY_FWD_PE_1Y,2026-12-01,20.4,NA,M\n",
        encoding="utf-8",
    )

    bundles = manual_intake.extract(upload_dir=upload_dir)
    assert len(bundles) == 1
    assert bundles[0]["filename"] == "approved_fwd_pe.csv"
    assert bundles[0]["records"][0]["value"] == pytest.approx(20.4)

    # Drop an unapproved CSV -> MUST fail loudly with PermissionError
    unapproved_csv = upload_dir / "rogue_unapproved.csv"
    unapproved_csv.write_text(
        "series_id,obs_date,value\nROGUE_SERIES,2026-12-01,99.9\n",
        encoding="utf-8",
    )
    with pytest.raises(PermissionError, match="Unapproved manual CSV drop"):
        manual_intake.extract(upload_dir=upload_dir)


def test_composites_synthesis_invariants() -> None:
    """Verify Regime Quadrant, Cycle Probabilities == 100%, Oaktree Temp in [0, 100], and 12 monitors."""
    if not LIVE_DB_PATH.exists():
        pytest.skip("Live data/macro.duckdb not yet populated")

    comp = compute_all_composites(LIVE_DB_PATH)
    assert comp["regime_quadrant"]["quadrant"] in {"Goldilocks", "Reflation", "Stagflation", "Slowdown"}
    probs = comp["cycle_probabilities"]
    assert sum(probs.values()) == pytest.approx(100.0, abs=0.15)
    assert 0.0 <= comp["oaktree_temperature"]["score"] <= 100.0
    assert len(comp["inflection_monitors_12"]) == 12
    assert len(comp["risk_watchlist"]) >= 5


def test_xbrl_indas_xml_parser() -> None:
    """Verify lxml INDAS XBRL parser extracts Revenue, EBITDA proxy, Interest, and PAT."""
    sample_xml = b"""<?xml version="1.0" encoding="UTF-8"?>
    <xbrli:xbrl xmlns:xbrli="http://www.xbrl.org/2003/instance"
                xmlns:in-bse-fin="http://www.bseindia.com/xbrl/fin/2020-03-31/in-bse-fin">
      <in-bse-fin:RevenueFromOperations contextRef="C1">250000</in-bse-fin:RevenueFromOperations>
      <in-bse-fin:ProfitBeforeFinanceCostsAndTax contextRef="C1">45000</in-bse-fin:ProfitBeforeFinanceCostsAndTax>
      <in-bse-fin:FinanceCosts contextRef="C1">5000</in-bse-fin:FinanceCosts>
      <in-bse-fin:ProfitLossForPeriod contextRef="C1">30000</in-bse-fin:ProfitLossForPeriod>
    </xbrli:xbrl>
    """
    metrics = parse_indas_xbrl_xml(sample_xml)
    assert metrics["revenue"] == pytest.approx(250000.0)
    assert metrics["ebitda_proxy"] == pytest.approx(45000.0)
    assert metrics["interest"] == pytest.approx(5000.0)
    assert metrics["pat"] == pytest.approx(30000.0)
