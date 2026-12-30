"""
India Macro Pulse — Wave 1 Extractor: Office of Economic Adviser (WPI & Core Industries) + Labour Bureau (CPI-IW)
Primary Sources:
  1. Office of Economic Adviser, DPIIT (https://eaindustry.nic.in/)
     - Index of Eight Core Industries (ICI) Excel downloads for BOTH 2022-23 and 2011-12 base years
       (Overall, Coal, Natural Gas, Crude Oil, Refinery Products, Fertilizers, Steel, Cement, Electricity)
  2. Official WPI via MoSPI/EAI eSankhyiki API (https://api.mospi.gov.in/api/wpi/getWpiRecords)
     - Headline WPI, Primary Articles, Fuel & Power, Manufactured Products, and industrial input groups
       (Basic Metals, Non-Metallic Mineral Products / Cement, Rubber & Plastics, Chemicals)
  3. Labour Bureau CPI-IW (via official OECD/FRED primary statistical mirror INDCPIALLMINMEI)
     - Full monthly history of India CPI for Industrial Workers (tracking base_year)
"""

from __future__ import annotations

import datetime as dt
import io
import json
import logging
import re
import time
from typing import Any
from urllib.parse import urljoin

import openpyxl
import urllib3

from src.extractors.base import (
    ExtractorBundle,
    ObservationRecord,
    PartialExtractionError,
    build_session,
    fetch_fred_observations,
    fetch_with_retry,
)

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
logger = logging.getLogger(__name__)

EAI_BASE_URL = "https://eaindustry.nic.in/"
EAI_ICI_PAGE_URL = "https://eaindustry.nic.in/ici_download_data.asp"
MOSPI_WPI_URL = "https://api.mospi.gov.in/api/wpi/getWpiRecords"
FRED_CPIIW_URL = "https://fred.stlouisfed.org/graph/fredgraph.csv?id=INDCPIALLMINMEI"

MONTH_MAP: dict[str, int] = {
    "jan": 1, "january": 1,
    "feb": 2, "february": 2,
    "mar": 3, "march": 3,
    "apr": 4, "april": 4,
    "may": 5,
    "jun": 6, "june": 6,
    "jul": 7, "july": 7,
    "aug": 8, "august": 8,
    "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10,
    "nov": 11, "november": 11,
    "dec": 12, "december": 12,
}

CORE_COL_MAP: dict[str, str] = {
    "overall": "EAI_CORE_OVERALL",
    "coal": "EAI_CORE_COAL",
    "natural gas": "EAI_CORE_NATGAS",
    "crude oil": "EAI_CORE_CRUDE",
    "refinery": "EAI_CORE_REFINERY",
    "fertilizer": "EAI_CORE_FERTILIZERS",
    "steel": "EAI_CORE_STEEL",
    "cement": "EAI_CORE_CEMENT",
    "electricity": "EAI_CORE_ELECTRICITY",
}

WPI_MAJOR_GROUPS: dict[str, str] = {
    "wholesale price index": "EAI_WPI_ALL_COMMODITIES",
    "primary articles": "EAI_WPI_PRIMARY_ARTICLES",
    "fuel & power": "EAI_WPI_FUEL_POWER",
    "fuel and power": "EAI_WPI_FUEL_POWER",
    "manufactured products": "EAI_WPI_MANUFACTURED",
}

WPI_SUBGROUPS: dict[str, str] = {
    "manufacture of basic metals": "EAI_WPI_MFG_BASIC_METALS",
    "manufacture of other non-metallic mineral products": "EAI_WPI_MFG_NONMETALLIC_CEMENT",
    "manufacture of rubber and plastics products": "EAI_WPI_MFG_RUBBER_PLASTICS",
    "manufacture of chemicals and chemical products": "EAI_WPI_MFG_CHEMICALS",
    "manufacture of coke and refined petroleum products": "EAI_WPI_MFG_PETROLEUM_COKE",
    "coke and refined petroleum products": "EAI_WPI_MFG_PETROLEUM_COKE",
}


def _month_end(year: int, month: int) -> dt.date:
    if month == 12:
        return dt.date(year, 12, 31)
    return dt.date(year, month + 1, 1) - dt.timedelta(days=1)


def _parse_eai_month(cell: Any) -> dt.date | None:
    if isinstance(cell, dt.datetime):
        return _month_end(cell.year, cell.month)
    if isinstance(cell, dt.date):
        return _month_end(cell.year, cell.month)
    s = str(cell or "").strip()
    m = re.match(r"^([A-Za-z]{3,9})[-/\s]+(\d{2,4})$", s)
    if not m:
        return None
    mon = MONTH_MAP.get(m.group(1).lower())
    if not mon:
        return None
    yr = int(m.group(2))
    if yr < 100:
        yr += 2000 if yr < 70 else 1900
    return _month_end(yr, mon)


def _parse_core_excel(raw_bytes: bytes, base_year: str) -> list[ObservationRecord]:
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    try:
        sheet_name = next((s for s in wb.sheetnames if "index" in s.lower()), wb.sheetnames[0])
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    header_idx: int | None = None
    col_map: dict[int, str] = {}
    for idx, row in enumerate(rows[:10]):
        found: dict[int, str] = {}
        for c_idx, cell in enumerate(row):
            if cell is None:
                continue
            label = str(cell).strip().lower()
            for kw, s_id in CORE_COL_MAP.items():
                if kw in label and s_id not in found.values():
                    found[c_idx] = s_id
        if len(found) >= 5:
            header_idx = idx
            col_map = found
            break

    if header_idx is None:
        raise ValueError(f"Could not locate Core Industries header row for base {base_year}")

    records: list[ObservationRecord] = []
    for row in rows[header_idx + 1 :]:
        if not row or row[0] is None:
            continue
        obs_date = _parse_eai_month(row[0])
        if obs_date is None:
            continue
        for c_idx, s_id in col_map.items():
            if c_idx >= len(row) or row[c_idx] is None:
                continue
            try:
                val = float(row[c_idx])
            except (TypeError, ValueError):
                continue
            records.append(
                {
                    "series_id": s_id,
                    "obs_date": obs_date,
                    "value": val,
                    "base_year": base_year,
                }
            )
    if not records:
        raise ValueError(f"EAI Core Industries Excel (base {base_year}) yielded zero observations")
    return records


def _extract_core_industries() -> list[ExtractorBundle]:
    # Indian NIC servers often omit intermediate CA certificates; verify=False is isolated to eaindustry.nic.in
    sess = build_session()
    sess.verify = False
    try:
        resp = fetch_with_retry(EAI_ICI_PAGE_URL, session=sess, timeout=30)
        links = re.findall(r'eight_core_infra/Core_Industries_[^"\'\s<>]+\.xlsx', resp.text, re.I)
        unique_links = list(dict.fromkeys(links))
        if not unique_links:
            raise ValueError("No Core_Industries_*.xlsx links found on eaindustry.nic.in")

        bundles: list[ExtractorBundle] = []
        for rel_url in unique_links:
            full_url = urljoin(EAI_BASE_URL, rel_url)
            m_base = re.search(r"Core_Industries_(\d{4})_(\d{2})", rel_url, re.I)
            base_year = f"{m_base.group(1)}-{m_base.group(2)}" if m_base else "2022-23"
            file_resp = fetch_with_retry(full_url, session=sess, timeout=40)
            records = _parse_core_excel(file_resp.content, base_year=base_year)
            fname = rel_url.split("/")[-1]
            bundles.append(
                {
                    "filename": fname,
                    "raw_bytes": file_resp.content,
                    "native_freq": "M",
                    "records": records,
                    "source_url": full_url,
                }
            )
            logger.info("EAI Core Industries (%s) -> %d rows", base_year, len(records))
        return bundles
    finally:
        sess.close()


def _extract_wpi(*, mode: str = "daily") -> ExtractorBundle:
    sess = build_session({"Accept": "application/json"})
    try:
        raw_all: list[dict[str, Any]] = []
        records: list[ObservationRecord] = []

        def _ingest_wpi_rows(rows: list[dict[str, Any]], *, default_base_year: str = "2011-12") -> None:
            for row in rows:
                # 2022-23 rebased API uses snake_case (major_group, sub_group, sub_sub_group);
                # 2011-12 legacy API uses concatenated keys (majorgroup, subgroup, sub_subgroup).
                mg = str(row.get("major_group") or row.get("majorgroup") or "").strip().lower()
                grp = str(row.get("group") or "").strip().lower()
                subg = str(row.get("sub_group") or row.get("subgroup") or "").strip()
                sub_subg = str(row.get("sub_sub_group") or row.get("sub_subgroup") or "").strip()
                item = str(row.get("item") or "").strip()
                if subg or sub_subg or item:
                    continue

                series_id: str | None = None
                if not grp and mg in WPI_MAJOR_GROUPS:
                    series_id = WPI_MAJOR_GROUPS[mg]
                elif grp in WPI_SUBGROUPS:
                    series_id = WPI_SUBGROUPS[grp]
                if not series_id:
                    continue

                mon = MONTH_MAP.get(str(row.get("month") or "").strip().lower())
                yr = row.get("year")
                val_raw = row.get("index_value")
                if not mon or not yr or val_raw is None:
                    continue
                try:
                    obs_date = _month_end(int(yr), mon)
                    val = float(str(val_raw).replace(",", "").strip())
                except ValueError:
                    continue
                raw_all.append(row)
                records.append(
                    {
                        "series_id": series_id,
                        "obs_date": obs_date,
                        "value": val,
                        "base_year": str(row.get("base_year") or default_base_year).strip(),
                    }
                )

        # 1. Full history of Headline WPI (All Commodities) for both 2022-23 and 2011-12 base years
        for base_y in ("2022-23", "2011-12"):
            resp = fetch_with_retry(
                MOSPI_WPI_URL,
                params={"base_year": base_y, "major_group_code": "1000000000", "Format": "JSON", "limit": 200, "page": 1},
                session=sess,
                timeout=45,
            )
            _ingest_wpi_rows(resp.json().get("data") or [], default_base_year=base_y)

        # 2. Major groups (Primary, Fuel & Power, Manufactured Products) & key industrial input groups
        #    Fetch 2022-23 rebased series (live from May 2026 onward, back-calculated to 2023)
        #    plus 2011-12 legacy history in backfill mode for seamless ratio-splicing.
        cur_year = dt.date.today().year
        base_year_plans: list[tuple[str, list[int]]] = [
            ("2022-23", list(range(2023, cur_year + 1)) if mode == "backfill" else [cur_year - 1, cur_year]),
        ]
        if mode == "backfill":
            base_year_plans.append(("2011-12", list(range(2012, cur_year + 1))))

        for base_y, years in base_year_plans:
            for yr in years:
                for page in range(1, 100):
                    resp = fetch_with_retry(
                        MOSPI_WPI_URL,
                        params={"base_year": base_y, "year": yr, "Format": "JSON", "limit": 200, "page": page},
                        session=sess,
                        timeout=45,
                    )
                    payload = resp.json()
                    rows = payload.get("data") or []
                    if not rows:
                        break
                    _ingest_wpi_rows(rows, default_base_year=base_y)
                    meta = payload.get("meta_data") or {}
                    time.sleep(0.55)
                    if page >= int(meta.get("totalPages") or 1):
                        break

        if not records:
            raise ValueError("MoSPI/EAI WPI API returned zero parseable observations")

        raw_bytes = json.dumps({"count": len(raw_all), "data": raw_all}, ensure_ascii=False).encode("utf-8")
        logger.info("EAI/MoSPI WPI -> %d rows", len(records))
        return {
            "filename": "eai_wpi_monthly.json",
            "raw_bytes": raw_bytes,
            "native_freq": "M",
            "records": records,
            "source_url": MOSPI_WPI_URL,
        }
    finally:
        sess.close()


def _extract_labour_cpi_iw() -> ExtractorBundle:
    """
    Fetch full-history India CPI-IW (Labour Bureau statistical feed published via OECD/FRED
    INDCPIALLMINMEI, base 2015=100 normalized series).
    """
    raw_bytes, pairs, src_url = fetch_fred_observations("INDCPIALLMINMEI", timeout=40)
    records: list[ObservationRecord] = [
        {
            "series_id": "LABOUR_CPI_IW_ALL_INDIA",
            "obs_date": _month_end(d.year, d.month),
            "value": val,
            "base_year": "2015",
        }
        for d, val in pairs
    ]
    if not records:
        raise ValueError("Labour Bureau CPI-IW feed returned zero valid observations")
    logger.info("Labour Bureau CPI-IW -> %d rows", len(records))
    ext = "json" if raw_bytes.lstrip().startswith(b"{") else "csv"
    return {
        "filename": f"labour_cpi_iw_monthly.{ext}",
        "raw_bytes": raw_bytes,
        "native_freq": "M",
        "records": records,
        "source_url": src_url,
    }


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Fetch EAI Eight Core Industries (both base years), WPI, and Labour Bureau CPI-IW."""
    bundles: list[ExtractorBundle] = []
    failures: list[str] = []

    for label, fn in [
        ("EAI Core Industries", _extract_core_industries),
        ("EAI/MoSPI WPI", lambda: [_extract_wpi(mode=mode)]),
        ("Labour Bureau CPI-IW", lambda: [_extract_labour_cpi_iw()]),
    ]:
        try:
            bundles.extend(fn())
        except Exception as exc:
            logger.error("eai_labour sub-feed FAILED [%s]: %s", label, exc)
            failures.append(f"{label}: {exc}")

    if failures:
        msg = f"eai_labour failed on {len(failures)} feed(s): " + " | ".join(failures)
        if bundles:
            raise PartialExtractionError(msg, bundles=bundles)
        raise RuntimeError(msg)
    return bundles
