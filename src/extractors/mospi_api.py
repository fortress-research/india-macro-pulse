"""
India Macro Pulse — Wave 1 Extractor: MoSPI eSankhyiki Official REST API
Primary Source: Ministry of Statistics & Programme Implementation (https://api.mospi.gov.in)
Covers:
  - D1_01_GDP_GVA_DEFLATOR (Q): Quarterly Nominal GDP, Real GDP, derived GDP Deflator,
    and Total / Sectoral GVA (Current & Constant prices, tracking base_year).
  - D3_01_CPI_HEADLINE_CORE (M): All-India CPI Headline (Combined, Rural, Urban) and
    Group/Sub-group indices (Food & Beverages, Fuel & Light, Housing, Clothing & Footwear,
    Miscellaneous, Pan/Tobacco) tracking base_year.
  - D1_03_IIP_USE_BASED (M): Monthly IIP General + Use-Based Classification (Primary,
    Capital Goods, Intermediate, Infrastructure/Construction, Consumer Durables,
    Consumer Non-Durables) across both 2011-12 and 2022-23 base years.
"""

from __future__ import annotations

import datetime as dt
import json
import logging
import re
from typing import Any

from src.extractors.base import ExtractorBundle, ObservationRecord, build_session, fetch_with_retry

logger = logging.getLogger(__name__)

MOSPI_BASE = "https://api.mospi.gov.in/api"

MONTH_MAP: dict[str, int] = {
    "january": 1,
    "february": 2,
    "march": 3,
    "april": 4,
    "may": 5,
    "june": 6,
    "july": 7,
    "august": 8,
    "september": 9,
    "october": 10,
    "november": 11,
    "december": 12,
}

# Indian FY quarter end dates: Q1=Jun 30, Q2=Sep 30, Q3=Dec 31, Q4=Mar 31 (next calendar year)
QUARTER_MONTH_DAY: dict[str, tuple[int, int, int]] = {
    "Q1": (0, 6, 30),
    "Q2": (0, 9, 30),
    "Q3": (0, 12, 31),
    "Q4": (1, 3, 31),
}


def _month_end(year: int, month: int) -> dt.date:
    if month == 12:
        return dt.date(year, 12, 31)
    return dt.date(year, month + 1, 1) - dt.timedelta(days=1)


def _slug(text: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", text.strip().upper()).strip("_")
    return cleaned[:40]


def _parse_float(val: Any) -> float | None:
    if val is None:
        return None
    s = str(val).strip().replace(",", "")
    if not s or s.lower() in {"na", "n/a", "-", "null", "none", ".."}:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _fetch_paginated_json(
    session: Any,
    endpoint: str,
    params: dict[str, Any],
    *,
    page_size: int = 200,
    max_pages: int = 100,
) -> list[dict[str, Any]]:
    all_rows: list[dict[str, Any]] = []
    for page in range(1, max_pages + 1):
        req_params = dict(params)
        req_params["Format"] = "JSON"
        req_params["limit"] = page_size
        req_params["page"] = page
        resp = fetch_with_retry(endpoint, params=req_params, session=session, timeout=45)
        payload = resp.json()
        rows = payload.get("data") or []
        if not rows:
            break
        all_rows.extend(rows)
        meta = payload.get("meta_data") or {}
        total_pages = int(meta.get("totalPages") or 1)
        if page >= total_pages:
            break
    return all_rows


def _parse_fy_quarter_date(fy_str: str, quarter: str) -> tuple[dt.date, str] | None:
    m = re.match(r"^(\d{4})-(\d{2,4})$", str(fy_str).strip())
    q = str(quarter).strip().upper()
    if not m or q not in QUARTER_MONTH_DAY:
        return None
    start_year = int(m.group(1))
    yr_offset, month, day = QUARTER_MONTH_DAY[q]
    obs_date = dt.date(start_year + yr_offset, month, day)
    fy_end_short = str(start_year + 1)[-2:]
    return obs_date, f"{q} FY{fy_end_short}"


def _extract_nas(session: Any) -> ExtractorBundle:
    endpoint = f"{MOSPI_BASE}/nas/getNASData"
    raw_all: list[dict[str, Any]] = []
    records: list[ObservationRecord] = []

    # indicator_code 5 = Gross Domestic Product; indicator_code 1 = Gross Value Added
    for ind_code in (5, 1):
        rows = _fetch_paginated_json(
            session,
            endpoint,
            {"series": "Current", "frequency_code": 2, "indicator_code": ind_code},
            page_size=200,
            max_pages=20,
        )
        raw_all.extend(rows)

    # Track GDP current & constant to compute official GDP Deflator
    gdp_curr: dict[tuple[dt.date, str, str], float] = {}
    gdp_const: dict[tuple[dt.date, str, str], float] = {}

    for row in raw_all:
        parsed = _parse_fy_quarter_date(row.get("year", ""), row.get("quarter", ""))
        if not parsed:
            continue
        obs_date, fy_label = parsed
        base_year = str(row.get("base_year") or "2022-23").strip()
        indicator = str(row.get("indicator") or "").strip()
        industry = str(row.get("industry") or "").strip()
        subindustry = str(row.get("subindustry") or "").strip()
        if subindustry:
            continue  # keep headline & top-level sectoral GVA clean

        curr_val = _parse_float(row.get("current_price"))
        const_val = _parse_float(row.get("constant_price"))

        if indicator == "Gross Domestic Product":
            if curr_val is not None:
                records.append(
                    {
                        "series_id": "MOSPI_GDP_NOMINAL_Q",
                        "obs_date": obs_date,
                        "value": curr_val,
                        "base_year": base_year,
                        "fy_label": fy_label,
                    }
                )
                gdp_curr[(obs_date, base_year, fy_label)] = curr_val
            if const_val is not None:
                records.append(
                    {
                        "series_id": "MOSPI_GDP_REAL_Q",
                        "obs_date": obs_date,
                        "value": const_val,
                        "base_year": base_year,
                        "fy_label": fy_label,
                    }
                )
                gdp_const[(obs_date, base_year, fy_label)] = const_val
        elif indicator == "Gross Value Added":
            ind_slug = _slug(industry) if industry else "TOTAL"
            if curr_val is not None:
                records.append(
                    {
                        "series_id": f"MOSPI_GVA_NOM_{ind_slug}_Q",
                        "obs_date": obs_date,
                        "value": curr_val,
                        "base_year": base_year,
                        "fy_label": fy_label,
                    }
                )
            if const_val is not None:
                records.append(
                    {
                        "series_id": f"MOSPI_GVA_REAL_{ind_slug}_Q",
                        "obs_date": obs_date,
                        "value": const_val,
                        "base_year": base_year,
                        "fy_label": fy_label,
                    }
                )

    for key, nom in gdp_curr.items():
        real = gdp_const.get(key)
        if real and real != 0:
            obs_date, base_year, fy_label = key
            records.append(
                {
                    "series_id": "MOSPI_GDP_DEFLATOR_Q",
                    "obs_date": obs_date,
                    "value": round((nom / real) * 100.0, 6),
                    "base_year": base_year,
                    "fy_label": fy_label,
                }
            )

    if not records:
        raise ValueError("MoSPI NAS API returned zero parseable quarterly GDP/GVA records")

    raw_bytes = json.dumps({"count": len(raw_all), "data": raw_all}, ensure_ascii=False).encode("utf-8")
    return {
        "filename": "mospi_nas_quarterly.json",
        "raw_bytes": raw_bytes,
        "native_freq": "Q",
        "records": records,
        "source_url": endpoint,
    }


def _extract_cpi(session: Any, *, mode: str = "daily") -> ExtractorBundle:
    endpoint = f"{MOSPI_BASE}/cpi/getCPIIndex"
    # state_code=99 is All India; codetype=Group returns group-level CPI indices cleanly
    base_params: dict[str, Any] = {
        "base_year": "2012",
        "state_code": 99,
        "series": "Current",
        "codetype": "Group",
    }
    if mode == "daily":
        # Fetch latest 2 calendar years on daily runs to keep polling fast while catching revisions
        cur_year = dt.date.today().year
        rows: list[dict[str, Any]] = []
        for yr in (cur_year - 1, cur_year):
            rows.extend(
                _fetch_paginated_json(
                    session,
                    endpoint,
                    {**base_params, "year": yr},
                    page_size=200,
                    max_pages=15,
                )
            )
    else:
        rows = _fetch_paginated_json(
            session,
            endpoint,
            base_params,
            page_size=200,
            max_pages=100,
        )
    if not rows:
        raise ValueError("MoSPI CPI API returned zero rows for All India (base_year=2012)")

    records: list[ObservationRecord] = []
    for row in rows:
        state = str(row.get("state") or "").strip().lower()
        if state and state != "all india":
            continue
        month_num = MONTH_MAP.get(str(row.get("month") or "").strip().lower())
        year_raw = row.get("year")
        if not month_num or not year_raw:
            continue
        obs_date = _month_end(int(year_raw), month_num)
        base_year = str(row.get("baseyear") or row.get("base_year") or "2012").strip()
        sector = _slug(str(row.get("sector") or "COMBINED"))
        group = str(row.get("group") or "GENERAL").strip()
        subgroup = str(row.get("subgroup") or "").strip()

        # Keep Overall / group-level indices (plus Consumer Food Price & Core components)
        is_overall_subgroup = (
            not subgroup
            or subgroup.lower().endswith("-overall")
            or subgroup.lower() == group.lower()
            or "general" in group.lower()
        )
        if not is_overall_subgroup:
            continue

        group_slug = _slug(group)
        idx_val = _parse_float(row.get("index"))
        if idx_val is not None:
            records.append(
                {
                    "series_id": f"MOSPI_CPI_{sector}_{group_slug}",
                    "obs_date": obs_date,
                    "value": idx_val,
                    "base_year": base_year,
                }
            )
        inf_val = _parse_float(row.get("inflation"))
        if inf_val is not None and sector == "COMBINED" and group_slug in {"GENERAL", "CONSUMER_FOOD_PRICE"}:
            records.append(
                {
                    "series_id": f"MOSPI_CPI_YOY_{sector}_{group_slug}",
                    "obs_date": obs_date,
                    "value": inf_val,
                    "base_year": base_year,
                }
            )

    if not records:
        raise ValueError("MoSPI CPI API returned zero parseable observations")

    raw_bytes = json.dumps({"count": len(rows), "data": rows}, ensure_ascii=False).encode("utf-8")
    return {
        "filename": "mospi_cpi_monthly.json",
        "raw_bytes": raw_bytes,
        "native_freq": "M",
        "records": records,
        "source_url": endpoint,
    }


def _extract_iip(session: Any) -> ExtractorBundle:
    endpoint = f"{MOSPI_BASE}/iip/getIIPMonthly"
    raw_all: list[dict[str, Any]] = []
    records: list[ObservationRecord] = []

    for base_year in ("2011-12", "2022-23"):
        rows = _fetch_paginated_json(
            session,
            endpoint,
            {"base_year": base_year},
            page_size=200,
            max_pages=50,
        )
        raw_all.extend(rows)

    for row in raw_all:
        month_num = MONTH_MAP.get(str(row.get("month") or "").strip().lower())
        year_raw = row.get("year")
        if not month_num or not year_raw:
            continue
        obs_date = _month_end(int(year_raw), month_num)
        base_year = str(row.get("base_year") or "2011-12").strip()
        row_type = str(row.get("type") or "").strip()
        category = str(row.get("category") or "").strip()
        sub_category = str(row.get("sub_category") or "").strip()

        # Keep General, Sectoral (Mining/Manufacturing/Electricity), and Use-Based classification
        if row_type.lower() not in {"general", "sectoral", "use-based category", "use-based"}:
            continue
        if sub_category:
            continue

        cat_slug = _slug(category or row_type)
        idx_val = _parse_float(row.get("index"))
        if idx_val is not None:
            records.append(
                {
                    "series_id": f"MOSPI_IIP_{cat_slug}",
                    "obs_date": obs_date,
                    "value": idx_val,
                    "base_year": base_year,
                }
            )

    if not records:
        raise ValueError("MoSPI IIP API returned zero parseable observations")

    raw_bytes = json.dumps({"count": len(raw_all), "data": raw_all}, ensure_ascii=False).encode("utf-8")
    return {
        "filename": "mospi_iip_monthly.json",
        "raw_bytes": raw_bytes,
        "native_freq": "M",
        "records": records,
        "source_url": endpoint,
    }


def _extract_plfs(session: Any) -> ExtractorBundle:
    """
    Fetch Quarterly PLFS Urban LFPR, Worker Population Ratio (WPR), and Unemployment Rate
    (age 15+, All India, Persons) from the official MoSPI eSankhyiki PLFS API.
    """
    endpoint = f"{MOSPI_BASE}/plfs/getData"
    plfs_targets = (
        (1, "MOSPI_PLFS_URBAN_LFPR_PCT"),
        (2, "MOSPI_PLFS_URBAN_WPR_PCT"),
        (3, "MOSPI_PLFS_URBAN_UNEMP_PCT"),
    )
    q_end_map = {
        "jan-mar": (3, 31),
        "apr-jun": (6, 30),
        "jul-sep": (9, 30),
        "oct-dec": (12, 31),
    }
    raw_all: list[dict[str, Any]] = []
    records: list[ObservationRecord] = []

    for ind_code, series_id in plfs_targets:
        rows = _fetch_paginated_json(
            session,
            endpoint,
            {
                "indicator_code": ind_code,
                "frequency_code": 2,  # Quarterly
                "state_code": 99,  # All India
                "gender_code": 3,  # Person (All)
                "sector_code": 2,  # Urban
            },
            page_size=200,
            max_pages=10,
        )
        raw_all.extend(rows)
        by_date: dict[str, float] = {}
        for row in rows:
            q_raw = str(row.get("quarter") or "").strip().lower().replace(" ", "")
            y_raw = str(row.get("year") or "").strip()
            val = _parse_float(row.get("value"))
            if not q_raw or not y_raw or val is None:
                continue

            # Filter strictly to "15 years and above" working-age cohort
            age_str = str(row.get("AgeGroup") or row.get("age_group") or "").strip().lower()
            if age_str and "above" not in age_str:
                continue

            mm_dd = None
            for k, v in q_end_map.items():
                if k in q_raw:
                    mm_dd = v
                    break
            if not mm_dd:
                continue

            cal_year: int | None = None
            if "-" in y_raw:
                parts = y_raw.split("-")
                if parts[0].isdigit():
                    y0 = int(parts[0])
                    cal_year = y0 if mm_dd[0] >= 7 else y0 + 1
            elif y_raw.isdigit():
                cal_year = int(y_raw)
            if not cal_year:
                continue

            obs_date = f"{cal_year:04d}-{mm_dd[0]:02d}-{mm_dd[1]:02d}"
            if obs_date not in by_date or val > by_date[obs_date]:
                by_date[obs_date] = val

        for obs_d, val in sorted(by_date.items()):
            records.append(
                {
                    "series_id": series_id,
                    "obs_date": obs_d,
                    "value": val,
                }
            )

    if not records:
        raise ValueError("MoSPI PLFS API returned zero parseable quarterly observations")

    raw_bytes = json.dumps({"count": len(raw_all), "data": raw_all}, ensure_ascii=False).encode("utf-8")
    return {
        "filename": "mospi_plfs_quarterly_wpr.json",
        "raw_bytes": raw_bytes,
        "native_freq": "Q",
        "records": records,
        "source_url": endpoint,
    }


def extract(mode: str = "daily") -> list[ExtractorBundle]:
    """Fetch full available history from MoSPI eSankhyiki API for NAS (GDP/GVA), CPI, IIP, and PLFS."""
    session = build_session({"Accept": "application/json"})
    try:
        bundles = [
            _extract_nas(session),
            _extract_cpi(session, mode=mode),
            _extract_iip(session),
            _extract_plfs(session),
        ]
        for b in bundles:
            logger.info("MoSPI %s -> %d rows", b["filename"], len(b["records"]))
        return bundles
    finally:
        session.close()
