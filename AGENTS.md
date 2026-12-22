# AGENTS.md — India Macro Pulse Workspace Rules

## Project Mission
Build an automated, internal-use India macroeconomic and sector research platform ("India Macro Pulse") that refreshes daily, serves a clean HTML/Plotly dashboard (`dist/index.html`), and generates a Monthly Macro Pack PDF from the exact same data store.

## Non-Negotiable Constraints (NEVER VIOLATE)
1. **Primary sources only:** Every series MUST trace back to the ministry, regulator, exchange, or agency that first published it (MOSPI, RBI, CGA, CAG, FBIL, CCIL, NSE/BSE, NSDL, CDSL, SEBI, AMFI, PPAC, Grid-India, MoRTH, NPCI, MoCI, FRED, World Bank). NEVER use news sites, Wikipedia, or third-party aggregators (e.g., Thurro, TradingEconomics) as data sources.
2. **Free, public data + internal NSE connector only:** No paid APIs or scraping behind paywalls. Any proprietary series (e.g., Consensus 1Y Forward P/E, HSBC/S&P PMI history, Anarock) MUST go through `src/extractors/manual_intake.py` reading from `data/manual_uploads/` with a logged lead-approval entry.
3. **Zero manual typing of numbers:** Analysts ONLY edit `config/house_views.yaml` (headlines, ratings, commentary). All numbers flow from Bronze -> Silver -> Gold -> Dashboard & Monthly Pack.
4. **Strict idempotency & raw archival:** Every extractor MUST save immutable raw files to `data/bronze/{module}/{YYYY-MM-DD}/` and skip duplicate inserts via SHA-256 hash + DuckDB bitemporal upsert (`obs_date`, `base_year`, `vintage_date`). Re-running any script twice MUST produce zero duplicate rows.
5. **Revisions, Base-Year Changes & Mixed Frequencies:** Never resample quarterly/monthly raw series into fake daily rows. Preserve first-print vs revised vintages in `fact_observations` and splice rebased indices via `dim_base_links`.
6. **Failures are NEVER silent:** Log every run outcome (`SUCCESS`, `NO_NEW_DATA`, `FAILED`) to `pipeline_runs` in `data/macro.duckdb`, return non-zero exit code on failure, and surface failed/stale feeds on the dashboard's Data Health tab.
7. **Single Source of Truth & Data Age Visibility:** Every tile on `dist/index.html` MUST display `obs_date` and `data_age_days` (with stale badge when `data_age_days > expected_lag_days`). The Monthly Macro Pack PDF MUST read from the exact same Gold JSON/DuckDB output and pass an automated numeric parity test.

## Repository Architecture
- `config/series_catalog.yaml`: Master 94-indicator metadata (primary source, format, cadence, difficulty, landing flags).
- `config/release_calendar.yaml`: Polling windows for all 15 extractor modules.
- `config/house_views.yaml`: Analyst commentary & sector ratings only.
- `src/extractors/*.py`: One module per agency group returning `{filename, raw_bytes, native_freq, records}`.
- `src/storage/duckdb_store.py`: DuckDB schema, bitemporal upserts, base-year splicing, run logging.
- `src/transforms/indicators.py`: Computes all 94 indicators, z-scores, 20Y vs Post-2016 percentiles, regime quadrant, LEI, and risk triggers.
- `src/exporters/build_json.py`: Writes `dist/data/landing.json` (~27 green domain picks + 10 landing KPIs + synthesis) and lazy-loaded `dist/data/domains/domain_*.json`.
- `src/exporters/build_monthly_pdf.py`: Generates Monthly Macro Pack PDF via WeasyPrint from Gold data.
- `dist/index.html`: Preserves the exact visual design tokens, colorblind-safe palette (Deep Blue vs Burnt Orange), tabular numerals, and layout of `india_macro_sector_research_long_term_equity_ic_platform_v4.html`.

## Frontend Editing Guardrails
- DO NOT rewrite `dist/index.html` into React/Next.js/Tailwind unless explicitly instructed. Keep zero-build HTML + CSS + Plotly.js.
- DO NOT break dark mode, keyboard navigation, CSV/PNG export buttons, or the 1440px grid.
- Replace synthetic `genSeries()` calls with `fetch('./data/landing.json')` and lazy `fetch('./data/domains/domain_X.json')`.

## Mandatory Verification Before Reporting Done
Always run and verify green output before completing a phase:
- `pytest -q` (unit + idempotency + base-year splicing + parity tests)
- `python src/run_pipeline.py --mode daily --wave 1 --force` (verify zero duplicate rows on 2nd consecutive run)
- For frontend changes: serve `dist/` locally and inspect via Antigravity browser tool to confirm zero console errors, no broken charts, and visible data age on every tile.