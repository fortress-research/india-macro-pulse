"""
India Macro Pulse — Shared Extractor Base Utilities
Provides:
  - ObservationRecord & ExtractorBundle TypedDict contracts matching run_pipeline.py
  - Shared HTTP session with realistic User-Agent headers and 3-attempt exponential backoff
  - Immutable Bronze raw-file archival helper (data/bronze/{module}/{YYYY-MM-DD}/{filename})
"""

from __future__ import annotations

import datetime as dt
import logging
import os
import time
from pathlib import Path
from typing import Any, Mapping, NotRequired, Sequence, TypedDict

import requests

logger = logging.getLogger(__name__)

DEFAULT_HEADERS: dict[str, str] = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36 IndiaMacroPulse/0.1"
    ),
    "Accept": "application/json, text/csv, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, text/html, */*;q=0.8",
    "Accept-Language": "en-IN,en;q=0.9",
}

DEFAULT_RETRY_ATTEMPTS = 3
DEFAULT_BACKOFF_SECONDS: tuple[int, ...] = (5, 15, 45)
DEFAULT_TIMEOUT_SECONDS = 30
RETRYABLE_STATUS_CODES: frozenset[int] = frozenset({408, 429, 500, 502, 503, 504})


class ObservationRecord(TypedDict):
    """Single canonical observation row passed to MacroStore.upsert_observations."""

    series_id: str
    obs_date: dt.date | str
    value: float
    base_year: NotRequired[str]
    fy_label: NotRequired[str]


class ExtractorBundle(TypedDict):
    """Contract returned by every extractor module for run_pipeline.py ingestion."""

    filename: str
    raw_bytes: bytes
    native_freq: str
    records: list[ObservationRecord]
    source_url: NotRequired[str]
    vintage_date: NotRequired[dt.date]
    notes: NotRequired[str]


class PartialExtractionError(RuntimeError):
    """
    Raised by multi-feed extractors when some primary sub-feeds succeeded and others failed.
    Allows `run_pipeline.py` to persist the valid Bronze/Silver bundles while STILL logging
    `status='FAILED'` loudly and returning exit code 1.
    """

    def __init__(self, message: str, *, bundles: list[ExtractorBundle]) -> None:
        super().__init__(message)
        self.bundles = bundles


def build_session(extra_headers: Mapping[str, str] | None = None) -> requests.Session:
    """Create a configured requests.Session with standard browser-like User-Agent headers."""
    session = requests.Session()
    session.headers.update(DEFAULT_HEADERS)
    if extra_headers:
        session.headers.update(extra_headers)
    return session


def fetch_with_retry(
    url: str,
    *,
    method: str = "GET",
    params: Mapping[str, Any] | None = None,
    headers: Mapping[str, str] | None = None,
    timeout: int = DEFAULT_TIMEOUT_SECONDS,
    max_attempts: int = DEFAULT_RETRY_ATTEMPTS,
    backoff_seconds: Sequence[float] = DEFAULT_BACKOFF_SECONDS,
    session: requests.Session | None = None,
) -> requests.Response:
    """
    Execute an HTTP request with retry & backoff (3 attempts by default).
    Retries on network/timeout errors and transient HTTP status codes (408, 429, 5xx).
    Never swallows failures silently — raises the final exception after exhausting attempts.
    """
    own_session = session is None
    sess = session or build_session()
    req_headers = dict(headers) if headers else None

    last_exc: Exception | None = None
    try:
        for attempt in range(1, max_attempts + 1):
            try:
                resp = sess.request(
                    method=method,
                    url=url,
                    params=params,
                    headers=req_headers,
                    timeout=timeout,
                )
                if resp.status_code in RETRYABLE_STATUS_CODES and attempt < max_attempts:
                    delay = backoff_seconds[min(attempt - 1, len(backoff_seconds) - 1)]
                    logger.warning(
                        "HTTP %s from %s (attempt %d/%d); retrying in %.1fs",
                        resp.status_code,
                        url,
                        attempt,
                        max_attempts,
                        delay,
                    )
                    time.sleep(delay)
                    continue
                resp.raise_for_status()
                return resp
            except requests.HTTPError as exc:
                last_exc = exc
                status = exc.response.status_code if exc.response is not None else None
                if status not in RETRYABLE_STATUS_CODES or attempt >= max_attempts:
                    break
                delay = backoff_seconds[min(attempt - 1, len(backoff_seconds) - 1)]
                logger.warning(
                    "HTTP error for %s (attempt %d/%d): %s; retrying in %.1fs",
                    url,
                    attempt,
                    max_attempts,
                    exc,
                    delay,
                )
                time.sleep(delay)
            except requests.RequestException as exc:
                last_exc = exc
                if attempt >= max_attempts:
                    break
                delay = backoff_seconds[min(attempt - 1, len(backoff_seconds) - 1)]
                logger.warning(
                    "Request error for %s (attempt %d/%d): %s; retrying in %.1fs",
                    url,
                    attempt,
                    max_attempts,
                    exc,
                    delay,
                )
                time.sleep(delay)
    finally:
        if own_session:
            sess.close()

    assert last_exc is not None
    raise last_exc


def fetch_bytes(
    url: str,
    *,
    params: Mapping[str, Any] | None = None,
    headers: Mapping[str, str] | None = None,
    timeout: int = DEFAULT_TIMEOUT_SECONDS,
    max_attempts: int = DEFAULT_RETRY_ATTEMPTS,
    backoff_seconds: Sequence[float] = DEFAULT_BACKOFF_SECONDS,
    session: requests.Session | None = None,
) -> bytes:
    """Convenience wrapper returning raw response bytes with shared retry/backoff."""
    resp = fetch_with_retry(
        url,
        params=params,
        headers=headers,
        timeout=timeout,
        max_attempts=max_attempts,
        backoff_seconds=backoff_seconds,
        session=session,
    )
    return resp.content


def archive_bronze(
    module_name: str,
    filename: str,
    raw_bytes: bytes,
    *,
    bronze_root: str | Path = "data/bronze",
    run_date: dt.date | None = None,
) -> Path:
    """Persist immutable raw source bytes under data/bronze/{module}/{YYYY-MM-DD}/{filename}."""
    day_str = (run_date or dt.date.today()).isoformat()
    out_dir = Path(bronze_root) / module_name / day_str
    out_dir.mkdir(parents=True, exist_ok=True)
    safe_name = Path(filename).name
    out_path = out_dir / safe_name
    out_path.write_bytes(raw_bytes)
    return out_path


def load_env_file(env_path: str | Path = ".env") -> dict[str, str]:
    """
    Lightweight .env loader (no extra dependency required).
    Loads KEY=VALUE pairs into os.environ only when not already set in the environment.
    """
    path = Path(env_path)
    loaded: dict[str, str] = {}
    if not path.is_file():
        return loaded
    for raw_line in path.read_text(encoding="utf-8-sig").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, val = line.partition("=")
        key = key.strip()
        val = val.strip().strip('"').strip("'")
        if key:
            loaded[key] = val
            os.environ.setdefault(key, val)
    return loaded


def recent_weekdays(count: int, *, end_date: dt.date | None = None) -> list[dt.date]:
    """Return up to `count` recent Mon-Fri dates ending on or before `end_date` (newest first)."""
    cur = end_date or dt.date.today()
    days: list[dt.date] = []
    while len(days) < count:
        if cur.weekday() < 5:
            days.append(cur)
        cur -= dt.timedelta(days=1)
    return days


FRED_API_OBS_URL = "https://api.stlouisfed.org/fred/series/observations"
FRED_GRAPH_CSV_URL = "https://fred.stlouisfed.org/graph/fredgraph.csv"


def fetch_fred_observations(
    fred_id: str,
    *,
    session: requests.Session | None = None,
    timeout: int = 40,
) -> tuple[bytes, list[tuple[dt.date, float]], str]:
    """
    Fetch full-history observations for a FRED series.
    - When `FRED_API_KEY` is set (env or .env), uses FRED's official REST API
      (`api.stlouisfed.org`), which works reliably from cloud/CI IPs.
    - Otherwise falls back to direct `fredgraph.csv` download.
    Returns `(raw_bytes, [(obs_date, value), ...], safe_source_url)` without exposing the API key.
    """
    load_env_file()
    api_key = os.environ.get("FRED_API_KEY", "").strip()
    own_session = session is None
    sess = session or build_session({"User-Agent": "IndiaMacroPulse/0.1 (Python requests)"})
    safe_url = f"https://fred.stlouisfed.org/series/{fred_id}"
    try:
        if api_key:
            resp = fetch_with_retry(
                FRED_API_OBS_URL,
                params={"series_id": fred_id, "api_key": api_key, "file_type": "json"},
                session=sess,
                timeout=timeout,
            )
            payload = resp.json()
            rows: list[tuple[dt.date, float]] = []
            for obs in payload.get("observations") or []:
                d_str = str(obs.get("date") or "").strip()
                v_str = str(obs.get("value") or "").strip()
                if not d_str or not v_str or v_str == ".":
                    continue
                try:
                    rows.append((dt.date.fromisoformat(d_str), float(v_str)))
                except ValueError:
                    continue
            return resp.content, rows, safe_url

        csv_url = f"{FRED_GRAPH_CSV_URL}?id={fred_id}"
        resp = fetch_with_retry(csv_url, session=sess, timeout=timeout)
        rows = []
        for ln in resp.text.splitlines()[1:]:
            parts = ln.split(",")
            if len(parts) < 2:
                continue
            d_str = parts[0].strip()
            v_str = parts[1].strip()
            if not d_str or not v_str or v_str == ".":
                continue
            try:
                rows.append((dt.date.fromisoformat(d_str), float(v_str)))
            except ValueError:
                continue
        return resp.content, rows, csv_url
    finally:
        if own_session:
            sess.close()

