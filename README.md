# GTFS Public Transport Data Processing

A Python project for transforming General Transit Feed Specification (GTFS) data into stop-level public-transport timetables and printable timetable documents for selected routes in Vilnius.

The project explores a practical data-processing problem: starting from a target route, identify the stops it serves, find the other routes that also serve those stops, and organise their scheduled arrivals into readable stop-level outputs.

> **Project status:** This repository contains historical scripts and generated documents from an iterative prototype. The scripts are not yet consolidated into one verified application. Some output validation and direction separation were performed manually using the Trafi app. This README describes the observed implementation and its limitations rather than claiming a fully automated production system.

## Problem and intended workflow

The main use case was to prepare timetable stickers for stops along selected routes, including Route 211 and Route 186A.

The intended data workflow is:

1. Load a GTFS feed containing route, stop, trip, stop-time and service-calendar data.
2. Select a target route (for example, 211 or 186A).
3. Identify the stops served by trips on that target route.
4. Find all public-transport routes serving those same stops.
5. Join their trips and stop times with service-day information.
6. Organise the resulting schedule by stop and, where supported, direction.
7. Export the results to Microsoft Word (DOCX) documents for printing.
8. Compare generated times with the Trafi app and correct or separate directional information where necessary.

This is a route-to-stop lookup followed by a stop-to-all-routes lookup, enriched with scheduled arrival data from GTFS.

## Route-specific work

### Route 211

The Route 211 work focused on finding the stops served by Route 211 and listing the other routes and their scheduled times at those stops. The repository includes several iterations of this logic.

- `main_211_all_routes_final.py` is a strong candidate for the all-routes-at-Route-211-stops workflow.
- `bus10.py` takes a different approach to direction grouping: it uses the GTFS `trip_headsign` field, and explicitly filters to the exact route name `211` (excluding 211A).
- Other scripts explore route-prefix matching, terminal-stop direction labels, GUI presentation and combined DOCX exports.

The route-prefix versions may match variants such as 211A or 211B. Exact-route and prefix-based selection should not be treated as equivalent.

### Route 186A

The Route 186A work explored extracting schedules for stops along 186A and generating timetable documents. The intended stop-level information included other routes serving those stops.

A practical limitation was identified in the original workflow: the generated timetable could be consolidated rather than cleanly split by direction. The output was checked against Trafi, then manually separated into direction-specific stickers by assigning the appropriate times. A stop could therefore have two or more stickers depending on the directions represented there.

Some later scripts attempt to infer directions from trip terminal stops and custom stop mappings. Those attempts need validation against the original feed and actual outputs before they can be described as reliable automatic direction detection.

## Repository contents

The repository currently contains:

- Python scripts representing successive experiments and route-specific implementations (`main.py`, `bus.py` through `bus11.py`, and Route 211 / 186A scripts).
- GTFS feed archives and extracted feed data under the backup directory.
- Generated DOCX timetable and sticker documents.
- ZIP archives containing generated sticker documents.
- Supporting assets used by the document-generation workflow.

The numbered scripts are retained as development history. Their filenames, including those containing `final` or `clean`, do not by themselves establish that a version is correct or canonical.

## Technologies and concepts

- **Python** — scripting and data-processing workflow.
- **Pandas** — loading GTFS text tables, joining related datasets, filtering routes and stops, grouping schedules, and transforming arrival times.
- **GTFS** — public-transport data model, including routes, stops, trips, stop times and service calendars.
- **python-docx** — generating formatted Word timetable documents.
- **Tkinter** — desktop GUI experiments for selecting stops and viewing schedules.
- **ZIP / CSV processing** — reading GTFS feed archives and their text tables.

## New reusable pipeline

A new, reusable processing module is available at `src/gtfs_pipeline.py`. Unlike the historical scripts, it separates target-route selection from shared-stop timetable extraction and makes route matching explicit.

It currently:

- supports exact route matching by default, or explicit prefix matching when variants should be included;
- finds all stops used by trips on the target route;
- retrieves timetable rows for every route serving those stops;
- retains each trip's own weekly service flags instead of applying the first row's flags to every arrival;
- uses `trip_headsign` as a direction field when present; and
- supports an exact service date, applying `calendar.txt` date ranges and `calendar_dates.txt` additions/removals.

The module exports a CSV dataset. It does **not** yet generate DOCX stickers or claim to solve every route's direction mapping. Those remain separate validation and presentation tasks.

### Setup and run

Use Python 3.11 or later and install Pandas:

```bash
python -m pip install pandas
```

Run an exact Route 211 match:

```bash
python src/gtfs_pipeline.py --feed backup/gtfs.zip --route 211 --match exact --output output/route_211_shared_stops.csv
```

To include route variants whose names begin with 211 (for example 211A), use `--match prefix`. To apply the service calendar for one date, add `--service-date YYYY-MM-DD`.

The archive path must point to a GTFS ZIP containing `routes.txt`, `stops.txt`, `trips.txt` and `stop_times.txt`. Calendar files are optional for loading, but service labels or date filtering require the relevant calendar information.

### Tests

Run the unit tests from the repository root:

```bash
python -m pip install pandas
python -m unittest discover -s tests -v
```

GitHub Actions is configured to run these tests on pushes to the project branches and on pull requests.

## Running the historical scripts

The historical scripts remain available as development history. They may expect a GTFS archive named `gtfs.zip` in the working directory and may extract it into a directory named `gtfs_data`.

Typical dependencies used across the historical scripts include:

```bash
python -m pip install pandas python-docx
```

Some scripts additionally use Tkinter (usually included with standard Python installations) or `gtfs_kit`. Run a historical script only after checking its input assumptions and output location. Their workflows have not been standardised behind one command-line interface.

## Known limitations and validation work

The current repository should be treated as an iterative prototype, not a fully tested timetable product.

- **Direction grouping varies by script.** Some versions infer direction from the last stop, some use custom terminal mappings, and `bus10.py` uses `trip_headsign`. These approaches need comparison against the feed and real stop directions.
- **Service-day aggregation needs correction.** Several scripts take service flags from the first row in a group and apply them to multiple arrival times. If trips in the group operate on different days, this can mislabel timetable entries.
- **GTFS calendar exceptions need proper handling.** A weekday-only summary derived from `calendar.txt` does not automatically account for `calendar_dates.txt` additions and removals or the service date range.
- **Route matching needs explicit semantics.** Prefix matching for `211` can include variants such as 211A or 211B; exact matching does not.
- **Manual validation was part of the workflow.** Trafi was used to compare timetable results and to help manually separate consolidated output into directional stickers. The current code should not be described as fully automating that validation or correction.
- **No single canonical entry point has been established.** The scripts need to be consolidated and tested before one is designated as the maintained application.

## Planned engineering improvements

1. Preserve the historical scripts while identifying the best-supported workflow for each route.
2. Consolidate GTFS loading, route/stop selection, service-calendar processing and timetable generation into reusable modules.
3. Implement correct `calendar.txt` and `calendar_dates.txt` semantics, including date ranges and exceptions.
4. Aggregate service flags per individual arrival/trip rather than borrowing flags from the first row in a group.
5. Prefer validated GTFS direction metadata such as `trip_headsign` where it is complete and consistent; otherwise use a documented, testable terminal-stop mapping.
6. Add tests for route matching, shared-stop discovery, direction assignment, service-day aggregation and time formatting.
7. Add small, licensed sample data and representative output examples where redistribution is permitted.
8. Document reproducible setup and execution after the maintained workflow is selected.

## Data snapshot findings

A review of the committed `backup/gtfs_data` tables found important reproducibility constraints:

- The checked `routes.txt` contains two exact Route 211 route records, but its route short names include `186` and no exact `186A` match. The existing 186A sticker documents therefore cannot be assumed to have been generated from this exact checked-in feed snapshot.
- The checked `calendar.txt` has 10 service records. Their `end_date` values range from 2025-06-30 to 2026-01-01. The checked `calendar_dates.txt` contains only its header. This snapshot is historical and does not establish a valid current timetable for December 2026.
- The GTFS tables include `trip_headsign` in `trips.txt` and `stop_headsign` in `stop_times.txt`; these fields should be evaluated as direction signals rather than assuming terminal-name inference is always necessary.

These findings mean that the checked-in feed should be treated as a historical development input, not a current source of passenger information. A reproducible validation needs the exact original feed snapshot used to create each set of stickers, with its source and capture date documented.

## Data and attribution

The route records in the checked-in feed refer to `visimarsrutai.lt`. GTFS feeds and generated timetable documents may be subject to source-specific terms, attribution requirements or redistribution restrictions. Check the original feed's source and licence before redistributing its archive or extracted data. Do not assume that generated timetable documents are automatically free of those restrictions.

## Scope of this repository

This project demonstrates practical work with structured public-transport data: joining related tables, filtering route networks, transforming stop-time records, grouping schedules and generating human-readable outputs. Its development history also records the challenges of direction inference, calendar correctness and validating generated information against a passenger-facing timetable source.
