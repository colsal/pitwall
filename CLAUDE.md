# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project

Scraping and data analysis of IMSA historical race results from `https://imsa.results.alkamelcloud.com`. Two series are covered: IMSA WeatherTech SportsCar Championship (`wsc`) and IMSA Michelin Pilot Challenge (`mpc`, named Continental Tire SportsCar Challenge before 2019 — same series). `scraper.py` mirrors the site's CSV/JSON results into `data/raw/Results/` (gzipped); `aggregator.py` transforms them into tidy per-table CSVs in `data/processed/`. End goal: dashboards and predictive models for race strategists.

## Tooling

- Package/env manager: **uv** (a `uv.lock` is committed; do not hand-edit `pyproject.toml` dependencies — use `uv add`).
- Python: pinned to **3.12** via `.python-version`; `pyproject.toml` requires `>=3.11`.

## Common commands

```bash
uv sync                  # install/refresh the venv from uv.lock
uv add <pkg>             # add a runtime dependency
uv add --dev <pkg>       # add a dev dependency
uv run python main.py    # run the entrypoint stub
uv run python -m imsa_scraper.scraper      # mirror site -> data/raw/ (needs PYTHONPATH=src)
PYTHONPATH=src uv run python -m imsa_scraper.aggregator  # data/raw/ -> data/processed/*.csv
uv run streamlit run src/app/streamlit_app.py            # launch the dashboard
```

There is no test runner, linter, or formatter configured yet. If you add one, wire it through `uv run` (e.g. `uv run pytest`) and record the command here.

## Layout

- `src/imsa_scraper/` — scraper + aggregator package (not declared as a package in `pyproject.toml`; run with `PYTHONPATH=src`).
- `src/app/` — single-page Streamlit dashboard (`streamlit_app.py`); cached loaders live in `core/data.py` (no PYTHONPATH needed — `streamlit run` adds the script dir to `sys.path`). On first run it mirrors `laps.csv` into a column-pruned `data/cache/laps.parquet` and serves per-event slices from it with filter pushdown.
- `data/raw/Results/<season>/<event>/<championship>/<session>/` — gzipped mirror of the site. Quirks: semicolon-delimited CSVs with BOM, status variants (Amended/Official/Provisional/Unofficial), naming drift across seasons, long races split into `Hour N` subdirs (per-hour time cards are cumulative).
- `data/processed/` — aggregator output, one CSV per table (race_results, qualifying_results, drivers, laps, weather, hourly_standings, pit_stops, flags). Starting-grid files (redundant with qualifying results) and track-limits files (too sparse) are deliberately skipped in `classify`. Every table is keyed by `season, series, event, session, session_type, session_timestamp`. Car `number` is a string (`01` != `1`). Raw timing strings (`2:40:11.281`, `1:00'27.736`, `1:35.446`, `+3.658`, `+2 Laps`) are kept verbatim, and the aggregator adds derived companions next to each: durations and wall-clock times get `<col>_seconds` (float, ms-rounded); gap columns get `<col>_seconds` + `<col>_laps`, where laps-down gaps get estimated seconds = laps behind x the car's last completed lap time from the laps table (policy lives in `lap_gap_to_seconds`); `session_timestamp` gets `session_datetime`; weather's epoch `time_utc_seconds` gets `time_utc`. Which columns are treated is driven by the `DURATION_COLUMNS` / `TIME_OF_DAY_COLUMNS` / `GAP_COLUMNS` maps in `aggregator.py`. Other derived fields (e.g. driver-change detection) still happen downstream.
- `main.py` — top-level stub, separate from the `imsa_scraper` package.
