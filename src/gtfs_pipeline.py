"""Reusable GTFS route-to-stop and shared-stop timetable pipeline.

This module deliberately separates route selection from timetable extraction:
select the target route's stops, then retrieve every route serving those stops.
"""
from __future__ import annotations

import argparse
import csv
import re
import zipfile
from collections.abc import Iterable
from datetime import date, datetime
from pathlib import Path
from typing import Any

import pandas as pd

WEEKDAY_COLUMNS = ("monday", "tuesday", "wednesday", "thursday", "friday")
FLAG_ORDER = ("D", "Š", "S")


def read_gtfs_table(archive: zipfile.ZipFile, filename: str) -> pd.DataFrame:
    """Read one GTFS text table from an open ZIP archive as strings."""
    try:
        with archive.open(filename) as stream:
            return pd.read_csv(stream, dtype=str, keep_default_na=False)
    except KeyError as exc:
        raise FileNotFoundError(f"Required GTFS file not found: {filename}") from exc


def load_feed(feed_path: str | Path) -> dict[str, pd.DataFrame]:
    """Load the GTFS tables required by this pipeline."""
    required = ("routes.txt", "stops.txt", "trips.txt", "stop_times.txt")
    with zipfile.ZipFile(feed_path) as archive:
        tables = {name[:-4]: read_gtfs_table(archive, name) for name in required}
        names = set(archive.namelist())
        tables["calendar"] = (
            read_gtfs_table(archive, "calendar.txt")
            if "calendar.txt" in names
            else pd.DataFrame()
        )
        tables["calendar_dates"] = (
            read_gtfs_table(archive, "calendar_dates.txt")
            if "calendar_dates.txt" in names
            else pd.DataFrame()
        )
    return tables


def _normalise_route_name(value: Any) -> str:
    return re.sub(r"\s+", "", str(value or "")).upper()


def select_route_ids(
    routes: pd.DataFrame, target_route: str, match_mode: str = "exact"
) -> list[str]:
    """Select route IDs by short name, with explicit exact or prefix semantics."""
    if match_mode not in {"exact", "prefix"}:
        raise ValueError("match_mode must be 'exact' or 'prefix'")
    if "route_id" not in routes or "route_short_name" not in routes:
        raise ValueError("routes table must contain route_id and route_short_name")

    target = _normalise_route_name(target_route)
    if not target:
        raise ValueError("target_route must not be empty")

    names = routes["route_short_name"].map(_normalise_route_name)
    mask = names.eq(target) if match_mode == "exact" else names.str.startswith(target)
    return routes.loc[mask, "route_id"].drop_duplicates().tolist()


def find_target_stop_ids(
    trips: pd.DataFrame, stop_times: pd.DataFrame, target_route_ids: Iterable[str]
) -> set[str]:
    """Find every stop ID served by at least one trip on the target route."""
    route_ids = set(target_route_ids)
    target_trip_ids = set(trips.loc[trips["route_id"].isin(route_ids), "trip_id"])
    return set(stop_times.loc[stop_times["trip_id"].isin(target_trip_ids), "stop_id"])


def _service_flags(calendar_row: pd.Series | None) -> str:
    """Return weekly D/Š/S flags for one trip's service calendar row."""
    if calendar_row is None:
        return ""
    flags: list[str] = []
    weekday_values = [str(calendar_row.get(col, "0")).strip() for col in WEEKDAY_COLUMNS]
    if any(value == "1" for value in weekday_values):
        flags.append("D")
    if str(calendar_row.get("saturday", "0")).strip() == "1":
        flags.append("Š")
    if str(calendar_row.get("sunday", "0")).strip() == "1":
        flags.append("S")
    return "".join(flags)


def active_service_ids(
    calendar: pd.DataFrame,
    calendar_dates: pd.DataFrame,
    service_date: date,
) -> set[str]:
    """Resolve GTFS service activity on one exact date, including exceptions."""
    date_text = service_date.strftime("%Y%m%d")
    weekday_column = (
        "monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"
    )[service_date.weekday()]
    active: set[str] = set()

    if not calendar.empty:
        for _, row in calendar.iterrows():
            if (
                str(row.get("start_date", "")) <= date_text <= str(row.get("end_date", ""))
                and str(row.get(weekday_column, "0")) == "1"
            ):
                active.add(str(row["service_id"]))

    if not calendar_dates.empty:
        exceptions = calendar_dates[calendar_dates["date"] == date_text]
        for _, row in exceptions.iterrows():
            service_id = str(row["service_id"])
            exception_type = str(row["exception_type"])
            if exception_type == "1":
                active.add(service_id)
            elif exception_type == "2":
                active.discard(service_id)
    return active


def build_shared_stop_timetable(
    tables: dict[str, pd.DataFrame],
    target_route: str,
    match_mode: str = "exact",
    service_date: date | None = None,
) -> pd.DataFrame:
    """Build all-route timetable rows for stops served by the target route.

    When service_date is provided, calendar and calendar_dates are resolved
    for that date and inactive trips are excluded. Without a date, weekly
    D/Š/S labels are attached per trip from calendar.txt; one-off exceptions
    cannot be represented faithfully by a recurring weekly label.
    """
    routes = tables["routes"].copy()
    stops = tables["stops"].copy()
    trips = tables["trips"].copy()
    stop_times = tables["stop_times"].copy()
    calendar = tables.get("calendar", pd.DataFrame()).copy()
    calendar_dates = tables.get("calendar_dates", pd.DataFrame()).copy()

    target_ids = select_route_ids(routes, target_route, match_mode)
    if not target_ids:
        raise ValueError(f"No route matched {target_route!r} using {match_mode!r} matching")

    target_stops = find_target_stop_ids(trips, stop_times, target_ids)
    if not target_stops:
        raise ValueError(f"Target route {target_route!r} has no stop-time records")

    required = {
        "trips": {"trip_id", "route_id", "service_id"},
        "stop_times": {"trip_id", "stop_id", "arrival_time", "departure_time"},
        "routes": {"route_id", "route_short_name"},
        "stops": {"stop_id", "stop_name"},
    }
    for table_name, columns in required.items():
        missing = columns - set(tables[table_name].columns)
        if missing:
            raise ValueError(f"{table_name}.txt is missing columns: {sorted(missing)}")

    shared = stop_times[stop_times["stop_id"].isin(target_stops)].merge(
        trips, on="trip_id", how="inner", suffixes=("", "_trip")
    )
    shared = shared.merge(
        routes[["route_id", "route_short_name"]],
        on="route_id",
        how="left",
    )
    shared = shared.merge(
        stops[["stop_id", "stop_name"]],
        on="stop_id",
        how="left",
    )

    if service_date is not None:
        active_ids = active_service_ids(calendar, calendar_dates, service_date)
        shared = shared[shared["service_id"].isin(active_ids)].copy()
        shared["service_flags"] = service_date.strftime("%a")
    elif not calendar.empty and "service_id" in calendar:
        flag_lookup = {
            str(row["service_id"]): _service_flags(row)
            for _, row in calendar.iterrows()
        }
        shared["service_flags"] = shared["service_id"].map(flag_lookup).fillna("")
    else:
        shared["service_flags"] = ""

    if "trip_headsign" in shared.columns:
        shared["direction"] = shared["trip_headsign"].replace("", pd.NA)
    else:
        shared["direction"] = pd.NA
    if "stop_sequence" not in shared.columns:
        shared["stop_sequence"] = ""

    time_column = "departure_time"
    shared["time"] = shared[time_column].where(shared[time_column] != "", shared["arrival_time"])
    shared["time"] = shared["time"].str.slice(0, 5)

    result_columns = [
        "stop_id", "stop_name", "route_id", "route_short_name",
        "trip_id", "direction", "time", "service_flags", "stop_sequence",
    ]
    result = shared[result_columns].copy()
    result = result[result["time"].str.match(r"^\d{2,}:\d{2}$", na=False)]
    result = result.sort_values(
        ["stop_name", "direction", "route_short_name", "time", "trip_id"],
        kind="stable",
    ).reset_index(drop=True)
    return result


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Build a timetable of every route serving stops on a target GTFS route."
    )
    parser.add_argument("--feed", required=True, help="Path to a GTFS ZIP archive")
    parser.add_argument("--route", required=True, help="Target route short name, e.g. 211")
    parser.add_argument(
        "--match", choices=("exact", "prefix"), default="exact",
        help="Exact route match by default; prefix can include variants such as 211A",
    )
    parser.add_argument(
        "--service-date", help="Optional date (YYYY-MM-DD) to apply calendar exceptions exactly"
    )
    parser.add_argument("--output", default="shared_stop_timetable.csv")
    args = parser.parse_args()

    selected_date = (
        datetime.strptime(args.service_date, "%Y-%m-%d").date()
        if args.service_date else None
    )
    tables = load_feed(args.feed)
    result = build_shared_stop_timetable(
        tables, args.route, match_mode=args.match, service_date=selected_date
    )
    output = Path(args.output)
    output.parent.mkdir(parents=True, exist_ok=True)
    result.to_csv(output, index=False, quoting=csv.QUOTE_MINIMAL, encoding="utf-8-sig")
    print(f"Wrote {len(result)} timetable rows to {output}")


if __name__ == "__main__":
    main()
