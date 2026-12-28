import unittest
from datetime import date

import pandas as pd

from src.gtfs_pipeline import (
    active_service_ids,
    build_shared_stop_timetable,
    select_route_ids,
)


def sample_tables():
    return {
        "routes": pd.DataFrame([
            {"route_id": "r211", "route_short_name": "211"},
            {"route_id": "r211a", "route_short_name": "211A"},
            {"route_id": "r7", "route_short_name": "7"},
        ]),
        "stops": pd.DataFrame([
            {"stop_id": "s1", "stop_name": "Central"},
            {"stop_id": "s2", "stop_name": "End"},
        ]),
        "trips": pd.DataFrame([
            {"trip_id": "t211", "route_id": "r211", "service_id": "weekday", "trip_headsign": "East"},
            {"trip_id": "t211a", "route_id": "r211a", "service_id": "weekend", "trip_headsign": "West"},
            {"trip_id": "t7", "route_id": "r7", "service_id": "weekend", "trip_headsign": "North"},
        ]),
        "stop_times": pd.DataFrame([
            {"trip_id": "t211", "stop_id": "s1", "arrival_time": "08:00:00", "departure_time": "08:01:00", "stop_sequence": "1"},
            {"trip_id": "t211", "stop_id": "s2", "arrival_time": "08:30:00", "departure_time": "08:30:00", "stop_sequence": "2"},
            {"trip_id": "t211a", "stop_id": "s1", "arrival_time": "09:00:00", "departure_time": "09:01:00", "stop_sequence": "1"},
            {"trip_id": "t7", "stop_id": "s1", "arrival_time": "10:00:00", "departure_time": "10:00:00", "stop_sequence": "1"},
        ]),
        "calendar": pd.DataFrame([
            {"service_id": "weekday", "monday": "1", "tuesday": "1", "wednesday": "1", "thursday": "1", "friday": "1", "saturday": "0", "sunday": "0", "start_date": "20260101", "end_date": "20261231"},
            {"service_id": "weekend", "monday": "0", "tuesday": "0", "wednesday": "0", "thursday": "0", "friday": "0", "saturday": "1", "sunday": "1", "start_date": "20260101", "end_date": "20261231"},
        ]),
        "calendar_dates": pd.DataFrame([
            {"service_id": "weekday", "date": "20261226", "exception_type": "2"},
            {"service_id": "weekday", "date": "20261227", "exception_type": "1"},
        ]),
    }


class GTFSPipelineTests(unittest.TestCase):
    def test_exact_and_prefix_route_matching_are_distinct(self):
        routes = sample_tables()["routes"]
        self.assertEqual(select_route_ids(routes, "211", "exact"), ["r211"])
        self.assertEqual(select_route_ids(routes, "211", "prefix"), ["r211", "r211a"])

    def test_shared_stop_includes_other_routes_but_not_unrelated_stops(self):
        result = build_shared_stop_timetable(sample_tables(), "211")
        self.assertEqual(set(result["route_short_name"]), {"211", "211A", "7"})
        self.assertEqual(set(result["stop_id"]), {"s1", "s2"})
        # Every arrival retains the service flags of its own trip.
        flags = dict(zip(result["route_short_name"], result["service_flags"]))
        self.assertEqual(flags, {"211": "D", "211A": "ŠS", "7": "ŠS"})

    def test_exact_service_date_applies_calendar_exceptions(self):
        tables = sample_tables()
        active = active_service_ids(
            tables["calendar"], tables["calendar_dates"], date(2026, 12, 26)
        )
        self.assertEqual(active, {"weekend"})
        active_sunday = active_service_ids(
            tables["calendar"], tables["calendar_dates"], date(2026, 12, 27)
        )
        self.assertEqual(active_sunday, {"weekend", "weekday"})

    def test_service_date_filters_inactive_trips(self):
        result = build_shared_stop_timetable(
            sample_tables(), "211", service_date=date(2026, 12, 26)
        )
        self.assertEqual(set(result["route_short_name"]), {"211A", "7"})


if __name__ == "__main__":
    unittest.main()
