# India Macro Pulse — Architecture & Approach Note

**Scope:** Automated, primary-source macroeconomic and sector research platform tracking **94 indicators across 9 domains** (with 27 domain-landing picks and 10 headline KPIs), powering a daily internal dashboard (`dist/index.html`) and a zero-manual-step Monthly Macro Pack PDF from one shared data store.

---

## 1. Medallion Architecture (Bronze → Silver → Gold)

| Layer | Location / Store | Responsibility & Guarantees |
|---|---|---|
| **Bronze (Raw Archive)** | `data/bronze/{module}/{YYYY-MM-DD}/{filename}` | Immutable archive of every downloaded primary-source file (JSON, XLSX, CSV, PDF, XML/XBRL, HTML) hashed with SHA-256. Guarantees full auditability back to the originating ministry, regulator, or exchange. |
| **Silver (Bitemporal Fact Store)** | `data/macro.duckdb` (`dim_series`, `fact_observations`, `dim_base_links`, `pipeline_runs`) | Canonical, native-frequency observations keyed on `(series_id, obs_date, base_year, vintage_date)` with Indian FY labels (`Apr–Mar`). Never overwrites history: captures first-print vs revised vintages and splices rebased series (e.g., CPI/IIP/GDP base-year changes) via overlap ratio factors in `dim_base_links`. |
| **Gold (Analytics & Exports)** | `fact_indicators_gold`, `dist/data/landing.json`, `dist/data/domains/domain_*.json`, Monthly PDF | Computes 3M deltas, 20Y vs Post-2016 percentiles, z-scores, regime quadrant, LEI, risk triggers, and explicit `data_age_days` / `is_stale` flags. Merges analyst commentary strictly from `config/house_views.yaml` so zero numbers are ever typed by hand. |

---

## 2. Why This Stack (Tool Choices & Rationale)

- **DuckDB (Embedded Analytical Store):** Single-file, zero-server database that runs identically on any analyst laptop or CI runner (`make setup` requires no Postgres/Docker daemon). Supports vectorized SQL window functions (`arg_max`/`arg_min` by `vintage_date`, rolling percentiles, overlap-ratio splicing) over 20+ years of macro history in milliseconds.
- **Static JSON (`dist/data/*.json`):** Decouples data generation from presentation. Serving `dist/` requires only a static file server (`make serve`) or internal intranet share—zero backend uptime risk, instant page loads via a compact `landing.json` plus lazy-loaded domain files, and trivial Git/artifact diffing.
- **Plotly.js (Zero-Build Frontend):** Preserves the approved institutional v4 HTML/CSS layout (colorblind-safe Deep Blue vs Burnt Orange palette, tabular numerals, dark mode, keyboard navigation, accessible table toggle, and 1-click PNG/CSV export) without introducing a React/Node build toolchain.
- **WeasyPrint (Monthly Macro Pack PDF):** Renders print-grade HTML/CSS templates directly from the exact same Gold JSON/DuckDB snapshot that powers the dashboard. An automated numeric parity test verifies every headline figure in the PDF matches the dashboard before release.

---

## 3. Running Mixed Cadences Daily Without Duplicates

India's 94 indicators span **8 native cadences** (`D`, `W`, `F`, `M`, `Bi-M`, `Q`, `H`, `A`). We never forward-fill or resample slower series into fake daily rows; instead, one unified orchestrator (`src/run_pipeline.py`) runs twice daily (**07:30 IST** Global/US close; **19:30 IST** India EOD) with three layers of idempotency:

1. **Release-Calendar Gating (`config/release_calendar.yaml`):** Each of the 15 extractor modules declares its active days/months and run slots (e.g., MOSPI polls days 11–16 for CPI and 25–31 for IIP/GDP; `corp_xbrl_basel` runs in quarterly earnings months). Outside its window, a module logs `SKIPPED_WINDOW` unless `--force` or `--mode backfill` is passed.
2. **Bronze SHA-256 Short-Circuit:** Every fetched payload is archived and hashed. If `(module_name, raw_file_hash)` already succeeded in `pipeline_runs`, ingestion immediately logs `NO_NEW_DATA` and exits with zero writes.
3. **Silver Bitemporal Upsert:** For changed payloads, `MacroStore.upsert_observations` compares each incoming `(series_id, obs_date, base_year)` against the latest stored vintage. Identical values (within `1e-9`) are skipped—so re-running any job twice creates **zero duplicate rows**—while genuine agency revisions insert a new `vintage_date` row and increment `revisions_detected`.

Failures are never silent: every HTTP call uses shared 3-attempt backoff (`src/extractors/base.py`), logs `FAILED` with the full error message to `pipeline_runs`, surfaces stale/failed feeds in the dashboard's **Risks & Health** tab, and exits non-zero for scheduler alerting.
