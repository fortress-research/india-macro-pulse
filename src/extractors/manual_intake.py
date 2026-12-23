"""
India Macro Pulse — Wave 3 Extractor: Governed Manual Intake (data/manual_uploads/)
Enforces AGENTS.md Constraints #2 & #3:
  - Scans `data/manual_uploads/*.csv` for lead-approved manual data drops (e.g., Consensus 1Y Fwd P/E,
    PMI history, Anarock, Hotel ADR, Drewry/BDI).
  - Validates strict CSV schema: required columns `series_id, obs_date, value` (optional `base_year`, `native_freq`).
  - Enforces that EVERY CSV filename is explicitly listed in `data/manual_uploads/APPROVAL_LOG.md`.
    Unapproved CSV files raise `PermissionError` loudly — never silently skipped or ingested.
  - Returns raw bytes so `run_pipeline.py` archives immutable Bronze files and deduplicates via SHA-256.
"""

from __future__ import annotations

import csv
import datetime as dt
import io
import logging
import math
import re
from pathlib import Path

from src.extractors.base import ExtractorBundle, ObservationRecord

logger = logging.getLogger(__name__)

DEFAULT_UPLOAD_DIR = Path("data/manual_uploads")
APPROVAL_LOG_NAME = "APPROVAL_LOG.md"
REQUIRED_COLUMNS = frozenset({"series_id", "obs_date", "value"})
VALID_FREQS = frozenset({"D", "W", "F", "M", "Bi-M", "Q", "H", "A"})


def parse_approved_filenames(approval_log_path: Path) -> set[str]:
    """Extract all approved `.csv` filenames listed in the Markdown approval table."""
    if not approval_log_path.is_file():
        raise FileNotFoundError(
            f"Missing mandatory approval log: {approval_log_path}. "
            "Every manual CSV drop requires a signed entry in APPROVAL_LOG.md."
        )
    text = approval_log_path.read_text(encoding="utf-8")
    approved: set[str] = set()
    for line in text.splitlines():
        stripped = line.strip()
        if not stripped.startswith("|") or stripped.startswith("| :---") or "| Filename |" in stripped:
            continue
        cells = [c.strip() for c in stripped.strip("|").split("|")]
        if len(cells) < 5:
            continue
        fname = cells[0].strip("`").strip()
        approver = cells[3].strip()
        if fname.lower().endswith(".csv") and approver:
            approved.add(fname)
    return approved


def validate_and_parse_csv(raw_bytes: bytes, filename: str) -> tuple[str, list[ObservationRecord]]:
    """Validate schema, ISO dates, and finite numeric values for a manual CSV drop."""
    text = raw_bytes.decode("utf-8-sig")
    reader = csv.DictReader(io.StringIO(text))
    if not reader.fieldnames:
        raise ValueError(f"Manual CSV '{filename}' is empty or missing header row")

    field_set = {f.strip() for f in reader.fieldnames if f}
    missing = REQUIRED_COLUMNS - field_set
    if missing:
        raise ValueError(
            f"Manual CSV '{filename}' missing required columns {sorted(missing)}; "
            f"found {sorted(field_set)}"
        )

    records: list[ObservationRecord] = []
    detected_freq = "M"

    for row_num, raw_row in enumerate(reader, start=2):
        row = {k.strip(): (v or "").strip() for k, v in raw_row.items() if k}
        s_id = row["series_id"]
        obs_str = row["obs_date"]
        val_str = row["value"]

        if not s_id or not re.match(r"^[A-Z0-9_]+$", s_id):
            raise ValueError(f"{filename}:{row_num} invalid series_id={s_id!r} (must be UPPER_SNAKE_CASE)")
        try:
            obs_date = dt.date.fromisoformat(obs_str)
        except ValueError as exc:
            raise ValueError(f"{filename}:{row_num} invalid ISO obs_date={obs_str!r}") from exc
        try:
            val = float(val_str.replace(",", ""))
        except ValueError as exc:
            raise ValueError(f"{filename}:{row_num} non-numeric value={val_str!r}") from exc
        if not math.isfinite(val):
            raise ValueError(f"{filename}:{row_num} non-finite value={val_str!r}")

        freq = row.get("native_freq") or ""
        if freq:
            if freq not in VALID_FREQS:
                raise ValueError(f"{filename}:{row_num} invalid native_freq={freq!r}")
            detected_freq = freq

        records.append(
            {
                "series_id": s_id,
                "obs_date": obs_date,
                "value": val,
                "base_year": row.get("base_year") or "NA",
            }
        )

    if not records:
        raise ValueError(f"Manual CSV '{filename}' contains zero data rows")
    return detected_freq, records


def extract(
    mode: str = "daily",
    *,
    upload_dir: Path | str = DEFAULT_UPLOAD_DIR,
) -> list[ExtractorBundle]:
    """
    Validate and ingest all lead-approved CSV drops in `data/manual_uploads/`.
    If no CSV drops exist, returns `[]` cleanly (no error).
    If ANY CSV drop lacks an approval entry in `APPROVAL_LOG.md` or fails schema validation,
    raises loudly so `pipeline_runs` logs `FAILED`.
    """
    root = Path(upload_dir)
    if not root.exists():
        return []

    csv_files = sorted(p for p in root.glob("*.csv") if p.is_file())
    if not csv_files:
        logger.info("manual_intake: no CSV drops found in %s", root)
        return []

    approved = parse_approved_filenames(root / APPROVAL_LOG_NAME)
    bundles: list[ExtractorBundle] = []

    for csv_path in csv_files:
        if csv_path.name not in approved:
            raise PermissionError(
                f"Unapproved manual CSV drop '{csv_path.name}' in {root}. "
                f"Add a signed Lead approval entry to {root / APPROVAL_LOG_NAME} before ingestion."
            )
        raw_bytes = csv_path.read_bytes()
        native_freq, records = validate_and_parse_csv(raw_bytes, csv_path.name)
        bundles.append(
            {
                "filename": csv_path.name,
                "raw_bytes": raw_bytes,
                "native_freq": native_freq,
                "records": records,
                "source_url": str(csv_path.resolve()),
                "notes": f"Lead-approved manual drop verified against {APPROVAL_LOG_NAME}",
            }
        )
        logger.info("manual_intake: validated %s -> %d rows", csv_path.name, len(records))

    return bundles
