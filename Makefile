PYTHON ?= python
PORT ?= 8000
DB_PATH ?= data/macro.duckdb

.PHONY: setup backfill daily build-json test pack serve lint

setup:
	$(PYTHON) -m pip install --upgrade pip
	$(PYTHON) -m pip install -e ".[dev]"
	$(PYTHON) -m playwright install chromium

backfill:
	$(PYTHON) -m src.run_pipeline --mode backfill --db $(DB_PATH)

daily:
	$(PYTHON) -m src.run_pipeline --mode daily --db $(DB_PATH)

build-json:
	$(PYTHON) -m src.exporters.build_json --db $(DB_PATH)

test:
	$(PYTHON) -m pytest -q

lint:
	$(PYTHON) -m ruff check src tests

pack:
	$(PYTHON) -m src.exporters.build_monthly_pdf --db $(DB_PATH)

serve:
	$(PYTHON) -m http.server $(PORT) --directory dist
