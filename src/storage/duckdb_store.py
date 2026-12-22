"""
India Macro Pulse — DuckDB Bitemporal Storage Layer
Solves Milestones 2 & 3 ("What Good Looks Like"):
  1. Strict Idempotency: Re-running never creates duplicate rows.
  2. Revisions (Bitemporal): Preserves first-print & every subsequent revision (obs_date + vintage_date).
  3. Base-Year Changes: Stores explicit base_year + dim_base_links ratio-splicing helper.
  4. Mixed Frequencies: Native-frequency storage (D, W, F, M, Bi-M, Q, H, A) + Indian FY labels.
  5. Explicit Lineage & Failure Logging: Links every row to Bronze SHA-256 hash + pipeline_runs audit log.
"""

from __future__ import annotations

import datetime as dt
import hashlib
from pathlib import Path
from typing import Iterable, Mapping, Optional

import duckdb
import pandas as pd


def indian_fy_label(obs_date: dt.date, native_freq: str) -> str:
    """Return Indian Financial Year label (Apr-Mar), e.g., 'Q2 FY27' or 'Nov FY27'."""
    fy_end = obs_date.year + 1 if obs_date.month >= 4 else obs_date.year
    fy_short = f"FY{str(fy_end)[-2:]}"
    if native_freq == "Q":
        # Q1: Apr-Jun, Q2: Jul-Sep, Q3: Oct-Dec, Q4: Jan-Mar
        q = ((obs_date.month - 4) % 12) // 3 + 1
        return f"Q{q} {fy_short}"
    if native_freq == "A":
        return fy_short
    return f"{obs_date.strftime('%b')} {fy_short}"


def sha256_bytes(payload: bytes) -> str:
    return hashlib.sha256(payload).hexdigest()


class MacroStore:
    def __init__(self, db_path: str | Path = "data/macro.duckdb") -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.con = duckdb.connect(str(self.db_path))
        self.init_schema()

    def close(self) -> None:
        self.con.close()

    def init_schema(self) -> None:
        self.con.execute(
            """
            -- 1. Series Metadata Catalog (Milestone 1)
            CREATE TABLE IF NOT EXISTS dim_series (
                series_id           VARCHAR PRIMARY KEY,
                indicator_id        VARCHAR NOT NULL,
                domain              VARCHAR NOT NULL,
                display_name        VARCHAR NOT NULL,
                extractor_module    VARCHAR NOT NULL,
                primary_source      VARCHAR NOT NULL,
                source_format       VARCHAR NOT NULL,
                native_freq         VARCHAR NOT NULL,
                release_schedule    VARCHAR NOT NULL,
                difficulty_rating   VARCHAR NOT NULL,
                unit                VARCHAR DEFAULT 'RAW',
                expected_lag_days   INTEGER NOT NULL,
                polarity            INTEGER DEFAULT 1,
                is_landing_3        BOOLEAN DEFAULT FALSE,
                is_landing_kpi      BOOLEAN DEFAULT FALSE
            );

            -- 2. Silver Bitemporal Fact Table (Milestones 2 & 3)
            -- Never overwrites history; tracks revisions AND base-year shifts.
            CREATE TABLE IF NOT EXISTS fact_observations (
                series_id           VARCHAR NOT NULL,
                obs_date            DATE NOT NULL,
                fy_label            VARCHAR NOT NULL,
                base_year           VARCHAR NOT NULL DEFAULT 'NA',
                vintage_date        DATE NOT NULL,
                value               DOUBLE NOT NULL,
                raw_file_hash       VARCHAR NOT NULL,
                ingested_at         TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                PRIMARY KEY (series_id, obs_date, base_year, vintage_date)
            );

            -- 3. Base-Year Splicing Table (Milestone 3: e.g., CPI 2012 -> 2024, GDP/IIP rebasing)
            CREATE TABLE IF NOT EXISTS dim_base_links (
                series_id           VARCHAR NOT NULL,
                old_base_year       VARCHAR NOT NULL,
                new_base_year       VARCHAR NOT NULL,
                overlap_start_date  DATE NOT NULL,
                overlap_end_date    DATE NOT NULL,
                linking_factor      DOUBLE NOT NULL, -- multiply old_base values by this factor -> new_base scale
                method_note         VARCHAR,
                PRIMARY KEY (series_id, old_base_year, new_base_year)
            );

            -- 4. Gold Indicator Layer (Single Source of Truth for Dashboard + Monthly PDF Pack)
            CREATE TABLE IF NOT EXISTS fact_indicators_gold (
                indicator_id        VARCHAR NOT NULL,
                obs_date            DATE NOT NULL,
                fy_label            VARCHAR NOT NULL,
                value_latest        DOUBLE,
                value_first_print   DOUBLE,
                revision_delta      DOUBLE,
                delta_3m            DOUBLE,
                zscore_20y          DOUBLE,
                pctile_20y          DOUBLE,
                pctile_post2016     DOUBLE,
                data_age_days       INTEGER NOT NULL, -- Milestone 6: visible on every tile
                is_stale            BOOLEAN NOT NULL,
                computed_at         TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                PRIMARY KEY (indicator_id, obs_date)
            );

            -- 5. Pipeline Run & Raw-File Audit Log (Milestones 2, 4-5, 8)
            CREATE TABLE IF NOT EXISTS pipeline_runs (
                run_id              VARCHAR NOT NULL,
                module_name         VARCHAR NOT NULL,
                run_timestamp       TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                status              VARCHAR NOT NULL, -- SUCCESS, NO_NEW_DATA, SKIPPED_WINDOW, FAILED
                raw_file_path       VARCHAR,
                raw_file_hash       VARCHAR,
                rows_inserted       INTEGER DEFAULT 0,
                revisions_detected  INTEGER DEFAULT 0,
                revision_summary    VARCHAR,
                error_message       VARCHAR
            );
            """
        )

    def has_bronze_hash(self, module_name: str, file_hash: str) -> bool:
        """Return True if this exact raw file has already been successfully processed."""
        res = self.con.execute(
            """
            SELECT 1 FROM pipeline_runs
            WHERE module_name = ? AND raw_file_hash = ? AND status = 'SUCCESS'
            LIMIT 1
            """,
            [module_name, file_hash],
        ).fetchone()
        return res is not None

    def upsert_observations(
        self,
        records: Iterable[Mapping],
        native_freq: str,
        raw_file_hash: str,
        vintage_date: Optional[dt.date] = None,
    ) -> tuple[int, int]:
        """
        Idempotent bitemporal insert:
          - If (series_id, obs_date, base_year) does not exist -> insert new observation.
          - If it exists with the EXACT same value (within 1e-9) -> SKIP (no duplicate on re-run!).
          - If it exists with a DIFFERENT value -> insert new vintage_date row (revision captured!).
        Returns: (rows_inserted, revisions_detected)
        """
        v_date = vintage_date or dt.date.today()
        rows: list[tuple[str, dt.date, str, str, dt.date, float, str]] = []
        seen_keys: dict[tuple[str, dt.date, str], int] = {}

        for rec in records:
            s_id = str(rec["series_id"])
            obs_d = (
                rec["obs_date"]
                if isinstance(rec["obs_date"], dt.date)
                else dt.date.fromisoformat(str(rec["obs_date"]))
            )
            base_y = str(rec.get("base_year", "NA"))
            val = float(rec["value"])
            if pd.isna(val):
                continue
            fy = str(rec.get("fy_label") or indian_fy_label(obs_d, native_freq))
            key = (s_id, obs_d, base_y)
            row = (s_id, obs_d, fy, base_y, v_date, val, raw_file_hash)
            if key in seen_keys:
                rows[seen_keys[key]] = row
            else:
                seen_keys[key] = len(rows)
                rows.append(row)

        if not rows:
            return 0, 0

        stage_df = pd.DataFrame(
            rows,
            columns=[
                "series_id",
                "obs_date",
                "fy_label",
                "base_year",
                "vintage_date",
                "value",
                "raw_file_hash",
            ],
        )
        self.con.register("_stage_obs", stage_df)
        try:
            diff_df = self.con.execute(
                """
                WITH latest_existing AS (
                    SELECT
                        series_id,
                        obs_date,
                        base_year,
                        arg_max(value, vintage_date) AS prev_value
                    FROM fact_observations
                    GROUP BY series_id, obs_date, base_year
                )
                SELECT
                    s.series_id,
                    s.obs_date,
                    s.fy_label,
                    s.base_year,
                    s.vintage_date,
                    s.value,
                    s.raw_file_hash,
                    (e.prev_value IS NOT NULL) AS is_revision
                FROM _stage_obs s
                LEFT JOIN latest_existing e
                  ON s.series_id = e.series_id
                 AND s.obs_date = e.obs_date
                 AND s.base_year = e.base_year
                WHERE e.prev_value IS NULL
                   OR ABS(e.prev_value - s.value) >= 1e-9
                """
            ).df()

            if diff_df.empty:
                return 0, 0

            revisions = int(diff_df["is_revision"].sum())
            to_insert = diff_df.drop(columns=["is_revision"])
            self.con.register("_to_insert_obs", to_insert)
            try:
                self.con.execute(
                    """
                    INSERT INTO fact_observations
                        (series_id, obs_date, fy_label, base_year, vintage_date, value, raw_file_hash)
                    SELECT series_id, obs_date, fy_label, base_year, vintage_date, value, raw_file_hash
                    FROM _to_insert_obs
                    ON CONFLICT (series_id, obs_date, base_year, vintage_date)
                    DO UPDATE SET value = EXCLUDED.value, raw_file_hash = EXCLUDED.raw_file_hash
                    """
                )
            finally:
                self.con.unregister("_to_insert_obs")
            return len(to_insert), revisions
        finally:
            self.con.unregister("_stage_obs")

    def register_base_link(
        self,
        series_id: str,
        old_base_year: str,
        new_base_year: str,
        overlap_start: dt.date,
        overlap_end: dt.date,
        method_note: str = "Average overlap ratio splicing",
    ) -> float:
        """
        Computes and stores the ratio linking factor (mean(new_val / old_val) over overlap window)
        so long-run 15-20Y percentiles survive official MOSPI/EAI base-year revisions cleanly.
        """
        row = self.con.execute(
            """
            WITH latest_vals AS (
                SELECT series_id, obs_date, base_year,
                       arg_max(value, vintage_date) AS val
                FROM fact_observations
                WHERE series_id = ? AND obs_date BETWEEN ? AND ?
                GROUP BY series_id, obs_date, base_year
            )
            SELECT AVG(n.val / o.val) AS factor
            FROM latest_vals n
            JOIN latest_vals o
              ON n.series_id = o.series_id AND n.obs_date = o.obs_date
            WHERE n.base_year = ? AND o.base_year = ? AND o.val != 0
            """,
            [series_id, overlap_start, overlap_end, new_base_year, old_base_year],
        ).fetchone()

        if not row or row[0] is None:
            raise ValueError(f"No overlapping dates found for {series_id}: {old_base_year} -> {new_base_year}")

        factor = float(row[0])
        self.con.execute(
            """
            INSERT OR REPLACE INTO dim_base_links
                (series_id, old_base_year, new_base_year, overlap_start_date, overlap_end_date, linking_factor, method_note)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            [series_id, old_base_year, new_base_year, overlap_start, overlap_end, factor, method_note],
        )
        return factor

    def get_spliced_series(self, series_id: str, target_base_year: str = "NA") -> pd.DataFrame:
        """
        Returns a continuous time series in target_base_year scale with BOTH:
          - value_latest (latest revised vintage)
          - value_first_print (earliest ingested vintage for revision-overlay chart)
        """
        return self.con.execute(
            """
            WITH by_base AS (
                SELECT
                    obs_date,
                    base_year,
                    arg_max(value, vintage_date) AS latest_val,
                    arg_min(value, vintage_date) AS first_print_val,
                    MAX(vintage_date) AS latest_vintage
                FROM fact_observations
                WHERE series_id = ?
                GROUP BY obs_date, base_year
            ),
            scaled AS (
                SELECT
                    b.obs_date,
                    b.base_year,
                    CASE
                        WHEN b.base_year = ? THEN b.latest_val
                        ELSE b.latest_val * COALESCE(l.linking_factor, 1.0)
                    END AS value_latest,
                    CASE
                        WHEN b.base_year = ? THEN b.first_print_val
                        ELSE b.first_print_val * COALESCE(l.linking_factor, 1.0)
                    END AS value_first_print,
                    b.latest_vintage,
                    CASE WHEN b.base_year = ? THEN 1 ELSE 2 END AS pref
                FROM by_base b
                LEFT JOIN dim_base_links l
                  ON l.series_id = ? AND l.old_base_year = b.base_year AND l.new_base_year = ?
            )
            SELECT obs_date, value_latest, value_first_print, latest_vintage, base_year
            FROM (
                SELECT *, ROW_NUMBER() OVER (PARTITION BY obs_date ORDER BY pref ASC) AS rn
                FROM scaled
            )
            WHERE rn = 1
            ORDER BY obs_date ASC
            """,
            [series_id, target_base_year, target_base_year, target_base_year, series_id, target_base_year],
        ).df()

    def log_run(
        self,
        run_id: str,
        module_name: str,
        status: str,
        raw_file_path: str | None = None,
        raw_file_hash: str | None = None,
        rows_inserted: int = 0,
        revisions_detected: int = 0,
        revision_summary: str | None = None,
        error_message: str | None = None,
    ) -> None:
        self.con.execute(
            """
            INSERT INTO pipeline_runs
                (run_id, module_name, status, raw_file_path, raw_file_hash,
                 rows_inserted, revisions_detected, revision_summary, error_message)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                run_id, module_name, status, raw_file_path, raw_file_hash,
                rows_inserted, revisions_detected, revision_summary, error_message,
            ],
        )
