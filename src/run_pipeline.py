"""
India Macro Pulse — Unified Cadence-Aware Pipeline Orchestrator
Runs twice daily (07:30 IST Global, 19:30 IST India EOD) or in backfill mode.
Enforces:
  - Release-calendar polling windows (bypassed with --force or --mode backfill)
  - Immutable Bronze raw archival + SHA-256 deduplication
  - Bitemporal Silver DuckDB upserts (zero duplicates on re-run; revisions logged)
  - Loud failure logging to pipeline_runs + non-zero exit code on any failure
"""

from __future__ import annotations

import argparse
import datetime as dt
import importlib
import logging
import sys
import uuid
from pathlib import Path
from typing import Any

import yaml

from src.exporters.build_json import DEFAULT_OUT_DIR, export_all
from src.extractors.base import ExtractorBundle, PartialExtractionError, archive_bronze
from src.storage.duckdb_store import MacroStore, sha256_bytes
from src.transforms.indicators import build_gold_indicators

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(name)s | %(message)s",
)
logger = logging.getLogger("india_macro_pulse.pipeline")

DEFAULT_CATALOG_PATH = Path("config/series_catalog.yaml")
DEFAULT_CALENDAR_PATH = Path("config/release_calendar.yaml")


def load_yaml(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def sync_catalog_to_store(store: MacroStore, catalog_path: Path = DEFAULT_CATALOG_PATH) -> int:
    """Upsert all 94 indicators from series_catalog.yaml into DuckDB dim_series."""
    catalog = load_yaml(catalog_path)
    indicators = catalog.get("indicators", [])
    for ind in indicators:
        store.con.execute(
            """
            INSERT OR REPLACE INTO dim_series (
                series_id, indicator_id, domain, display_name, extractor_module,
                primary_source, source_format, native_freq, release_schedule,
                difficulty_rating, expected_lag_days, is_landing_3, is_landing_kpi
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                ind["indicator_id"],
                ind["indicator_id"],
                ind["domain"],
                ind["name"],
                ind["extractor_module"],
                ind["primary_source"],
                ind["source_format"],
                ind["native_freq"],
                ind["release_schedule"],
                ind["difficulty_rating"],
                int(ind["expected_lag_days"]),
                bool(ind.get("is_landing_3_per_domain", False)),
                bool(ind.get("is_landing_top_kpi", False)),
            ],
        )
    return len(indicators)


def is_module_due(
    module_cfg: dict[str, Any],
    *,
    today: dt.date,
    slot: str,
    mode: str,
    force: bool,
) -> bool:
    """Check whether an extractor module should poll on `today` for `slot`."""
    if force or mode == "backfill":
        return True
    if slot != "all" and slot not in module_cfg.get("run_slots", []):
        return False
    if module_cfg.get("weekdays_only", False) and today.weekday() >= 5:
        return False
    active_months = module_cfg.get("active_months")
    if active_months and today.month not in active_months:
        return False
    active_days = module_cfg.get("active_days_of_month", "all")
    if active_days != "all" and today.day not in active_days:
        return False
    return True


def ingest_bundles(
    store: MacroStore,
    run_id: str,
    module_name: str,
    bundles: list[ExtractorBundle],
    *,
    bronze_root: Path = Path("data/bronze"),
    run_date: dt.date | None = None,
    skip_hash_check: bool = False,
) -> tuple[int, int]:
    """Archive Bronze payloads and upsert observations idempotently into DuckDB."""
    total_inserted = 0
    total_revisions = 0

    for bundle in bundles:
        raw_bytes = bundle["raw_bytes"]
        file_hash = sha256_bytes(raw_bytes)
        raw_path = archive_bronze(
            module_name,
            bundle["filename"],
            raw_bytes,
            bronze_root=bronze_root,
            run_date=run_date,
        )

        if not skip_hash_check and store.has_bronze_hash(module_name, file_hash):
            store.log_run(
                run_id=run_id,
                module_name=module_name,
                status="NO_NEW_DATA",
                raw_file_path=str(raw_path),
                raw_file_hash=file_hash,
                rows_inserted=0,
                revisions_detected=0,
            )
            continue

        inserted, revisions = store.upsert_observations(
            records=bundle["records"],
            native_freq=bundle["native_freq"],
            raw_file_hash=file_hash,
            vintage_date=bundle.get("vintage_date") or run_date,
        )
        total_inserted += inserted
        total_revisions += revisions
        store.log_run(
            run_id=run_id,
            module_name=module_name,
            status="SUCCESS" if inserted > 0 else "NO_NEW_DATA",
            raw_file_path=str(raw_path),
            raw_file_hash=file_hash,
            rows_inserted=inserted,
            revisions_detected=revisions,
            revision_summary=f"{revisions} revised observations" if revisions else None,
        )

    return total_inserted, total_revisions


def run_pipeline(
    *,
    mode: str = "daily",
    slot: str = "all",
    wave: int | None = None,
    module_filter: str | None = None,
    force: bool = False,
    db_path: str | Path = "data/macro.duckdb",
    catalog_path: Path = DEFAULT_CATALOG_PATH,
    calendar_path: Path = DEFAULT_CALENDAR_PATH,
    export_json: bool = True,
    json_out_dir: Path | None = None,
) -> int:
    """Execute scheduled extractor modules; return 0 on full success, 1 on any failure."""
    run_id = f"{mode}-{dt.datetime.now(dt.UTC).strftime('%Y%m%dT%H%M%SZ')}-{uuid.uuid4().hex[:6]}"
    today = dt.date.today()
    calendar = load_yaml(calendar_path)
    modules_cfg: dict[str, dict[str, Any]] = calendar.get("modules", {})

    store = MacroStore(db_path)
    failures = 0
    total_rows_inserted = 0
    try:
        synced = sync_catalog_to_store(store, catalog_path)
        logger.info("Synced %d indicators from %s into dim_series", synced, catalog_path)

        for mod_name, mod_cfg in modules_cfg.items():
            if module_filter and mod_name != module_filter:
                continue
            if wave is not None and int(mod_cfg.get("wave", 0)) != wave:
                continue

            if not is_module_due(mod_cfg, today=today, slot=slot, mode=mode, force=force):
                store.log_run(run_id=run_id, module_name=mod_name, status="SKIPPED_WINDOW")
                logger.info("SKIPPED_WINDOW: %s", mod_name)
                continue

            try:
                mod = importlib.import_module(f"src.extractors.{mod_name}")
            except ModuleNotFoundError:
                logger.info("Extractor module not yet implemented, skipping: %s", mod_name)
                store.log_run(
                    run_id=run_id,
                    module_name=mod_name,
                    status="SKIPPED_WINDOW",
                    error_message="Extractor module not yet implemented",
                )
                continue

            try:
                result = mod.extract(mode=mode)
                bundles = result if isinstance(result, list) else [result]
                inserted, revisions = ingest_bundles(
                    store, run_id, mod_name, bundles, run_date=today, skip_hash_check=force
                )
                total_rows_inserted += inserted
                logger.info(
                    "SUCCESS: %s | rows_inserted=%d | revisions=%d",
                    mod_name,
                    inserted,
                    revisions,
                )
            except PartialExtractionError as exc:
                failures += 1
                if exc.bundles:
                    inserted, revisions = ingest_bundles(
                        store, run_id, mod_name, exc.bundles, run_date=today, skip_hash_check=force
                    )
                    total_rows_inserted += inserted
                    logger.warning(
                        "PARTIAL_FAILURE: %s | ingested rows=%d revisions=%d | error=%s",
                        mod_name,
                        inserted,
                        revisions,
                        exc,
                    )
                else:
                    logger.error("FAILED: %s — %s", mod_name, exc)
                store.log_run(
                    run_id=run_id,
                    module_name=mod_name,
                    status="PARTIAL_FAILURE" if exc.bundles else "FAILED",
                    error_message=str(exc),
                )
            except Exception as exc:
                failures += 1
                logger.exception("FAILED: %s — %s", mod_name, exc)
                store.log_run(
                    run_id=run_id,
                    module_name=mod_name,
                    status="FAILED",
                    error_message=str(exc),
                )
    finally:
        store.close()

    if total_rows_inserted > 0:
        gold_summary = build_gold_indicators(db_path, catalog_path=catalog_path)
        logger.info(
            "Recomputed Gold: %d/%d indicators populated after ingesting %d Silver rows",
            gold_summary["computed_count"],
            gold_summary["total_catalog_indicators"],
            total_rows_inserted,
        )

    if export_json:
        target_out = json_out_dir
        if target_out is None and Path(db_path).resolve() == Path("data/macro.duckdb").resolve():
            target_out = DEFAULT_OUT_DIR
        if target_out is not None:
            export_store = MacroStore(db_path)
            try:
                written = export_all(export_store, out_dir=target_out)
                logger.info("Exported %d static JSON files to %s", len(written), target_out)
            finally:
                export_store.close()

    return 1 if failures > 0 else 0


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="India Macro Pulse pipeline orchestrator")
    parser.add_argument("--mode", choices=["daily", "backfill"], default="daily")
    parser.add_argument("--slot", choices=["morning", "evening", "all"], default="all")
    parser.add_argument("--wave", type=int, choices=[1, 2, 3], default=None)
    parser.add_argument("--module", type=str, default=None, help="Run a single extractor module")
    parser.add_argument("--force", action="store_true", help="Ignore release-calendar windows")
    parser.add_argument("--db", type=str, default="data/macro.duckdb", help="DuckDB file path")
    return parser.parse_args(argv)


if __name__ == "__main__":
    args = parse_args()
    sys.exit(
        run_pipeline(
            mode=args.mode,
            slot=args.slot,
            wave=args.wave,
            module_filter=args.module,
            force=args.force,
            db_path=args.db,
        )
    )
