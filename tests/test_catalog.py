"""Catalog and configuration integrity tests for India Macro Pulse."""

from __future__ import annotations

from collections import Counter
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[1]
CATALOG_PATH = ROOT / "config" / "series_catalog.yaml"
CALENDAR_PATH = ROOT / "config" / "release_calendar.yaml"
HOUSE_VIEWS_PATH = ROOT / "config" / "house_views.yaml"

REQUIRED_NON_EMPTY_FIELDS = (
    "indicator_id",
    "domain",
    "name",
    "extractor_module",
    "primary_source",
    "source_format",
    "release_schedule",
    "difficulty_rating",
)
VALID_DIFFICULTIES = {"Easy", "Medium", "Hard"}


def _load_catalog() -> dict:
    with CATALOG_PATH.open("r", encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def test_catalog_has_94_indicators_with_required_metadata() -> None:
    catalog = _load_catalog()
    indicators = catalog["indicators"]

    assert catalog["total_indicators"] == 94
    assert len(indicators) == 94

    seen_ids: set[str] = set()
    for idx, ind in enumerate(indicators, start=1):
        for field in REQUIRED_NON_EMPTY_FIELDS:
            val = ind.get(field)
            assert isinstance(val, str) and val.strip(), (
                f"Indicator #{idx} ({ind.get('indicator_id')}) missing non-empty '{field}'"
            )
        assert ind["difficulty_rating"] in VALID_DIFFICULTIES, (
            f"Invalid difficulty_rating for {ind['indicator_id']}: {ind['difficulty_rating']}"
        )
        assert ind["indicator_id"] not in seen_ids, f"Duplicate indicator_id: {ind['indicator_id']}"
        seen_ids.add(ind["indicator_id"])


def test_catalog_has_exactly_27_landing_domain_picks() -> None:
    catalog = _load_catalog()
    indicators = catalog["indicators"]

    landing_picks = [ind for ind in indicators if ind.get("is_landing_3_per_domain") is True]
    assert catalog["landing_domain_picks"] == 27
    assert len(landing_picks) == 27

    per_domain = Counter(ind["domain"] for ind in landing_picks)
    assert len(per_domain) == 9, f"Expected 9 domains in landing picks, got {len(per_domain)}"
    for domain, count in per_domain.items():
        assert count == 3, f"Domain '{domain}' has {count} landing picks instead of 3"


def test_all_extractor_modules_registered_in_release_calendar() -> None:
    catalog = _load_catalog()
    with CALENDAR_PATH.open("r", encoding="utf-8") as fh:
        calendar = yaml.safe_load(fh)

    registered_modules = set(calendar["modules"].keys())
    catalog_modules = {ind["extractor_module"] for ind in catalog["indicators"]}

    missing = catalog_modules - registered_modules
    assert not missing, f"Extractor modules missing from release_calendar.yaml: {sorted(missing)}"


def test_house_views_yaml_is_valid_and_seeded() -> None:
    with HOUSE_VIEWS_PATH.open("r", encoding="utf-8") as fh:
        views = yaml.safe_load(fh)

    assert len(views["headlines"]) >= 10
    assert len(views["sectors"]) == 8
    assert views["chart_of_the_day"]["headline"].strip()
    assert views["ic_notes"]["regime_summary"].strip()
