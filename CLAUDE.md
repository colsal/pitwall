# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project

Race-strategy tooling for IMSA: WeatherTech SportsCar Championship (`wsc`) and Michelin Pilot Challenge (`mpc`, named Continental Tire SportsCar Challenge before 2019 — same series). Two independent parts:

1. **Live bridge (C#, Windows)** — `src/windows/`. HH Timing plugin → append-only `journal.csv` → Excel-DNA add-in exposing `PW.*` worksheet functions. Plus `src/workbook/`, which generates the strategy workbook wired to those functions. This is the active work.
2. **Historical data (Python)** — `scraper.py` mirrors `https://imsa.results.alkamelcloud.com` into `data/raw/Results/` (gzipped); `aggregator.py` builds tidy per-table CSVs in `data/processed/`; a Streamlit app explores them.

**Direction:** `docs/strategist-requirements.md` holds the strategist's must-haves and **overrides** older plans (`docs/vision/`) where they conflict. Requirements there are captured first and built only when the user says so. Resume bridge work from `docs/bridge-status.md`; `docs/README.md` maps every doc.

## Common commands

```bash
# Live bridge (Windows)
src\windows\tools\Install-Pitwall.cmd               # build + install add-in and plugin (close HH Timing first)
dotnet test src/windows/tests/Pitwall.Tests          # unit tests (pure logic, no HH/Excel needed)
dotnet build src/windows/Pitwall.sln -c Release
powershell -ExecutionPolicy Bypass -File src/windows/tools/Simulate-Journal.ps1   # fake race journal, no HH needed

# Python (uv)
uv sync                                                   # install/refresh the venv from uv.lock
uv add <pkg> / uv add --dev <pkg>                         # never hand-edit pyproject dependencies
PYTHONPATH=src uv run python -m imsa_scraper.scraper      # mirror site -> data/raw/
PYTHONPATH=src uv run python -m imsa_scraper.aggregator   # data/raw/ -> data/processed/*.csv
uv run streamlit run src/app/streamlit_app.py             # dashboard
uv run python src/workbook/build_pitwall.py               # -> src/workbook/Pitwall.xlsx (commit it; Setup installs it)
```

No Python test runner, linter, or formatter yet. If you add one, wire it through `uv run` and record it here. Python is pinned to 3.12 (`.python-version`); `pyproject.toml` requires `>=3.11`.

## Bridge invariants (do not break)

1. Journal schema is frozen: `seq, ts_utc, source, car, channel, value`. Grow by new `channel` values only.
2. What gets captured is config (`HHTiming.JournalPlugin/channels.jsonc`), not code. Use `"discovery": true` to log HH's real message/property names before adding a channel.
3. The plugin never throws into HH and never blocks it.
4. The add-in never writes to the workbook; live cells are `IFERROR`-wrapped so they blank when the feed is down. Manual entry always beats live.
5. Session-wide channels (`time_remaining`, `session_time`, `flag`) are keyed to car `"*"`.
6. The add-in needs `DOTNET_ROLL_FORWARD=Major` (Excel-DNA targets .NET 6; don't install EOL .NET 6). The installer sets it.

## Layout

- `src/windows/HHTiming.JournalPlugin/` — producer; `Pitwall.Addin/` — consumer (`Functions.cs` lists every `PW.*`); `Shared/BridgePaths.cs` — linked into both; `tests/Pitwall.Tests/` — xUnit tests that link the pure source files; `tools/` — installer, race-day launcher (`Start-Pitwall.ps1`, the "Pitwall" Desktop icon), simulator.
- `src/workbook/` — `build_pitwall.py` generates `Pitwall.xlsx` (GT + GS tabs, hidden Config). The generated file is committed because Setup installs it on machines without Python; regenerate and commit both together. In workbook XML the add-in functions need the `_xll.` prefix (`_xll.PW.Live`); typed in Excel or set via COM they're plain `PW.Live`. `archive/` holds the v1 prototype. The strategist's own workbook lives in `workbooks/`, which is gitignored and must stay that way.
- `src/imsa_scraper/` — scraper + aggregator (not declared as a package in `pyproject.toml`; run with `PYTHONPATH=src`).
- `src/app/` — single-page Streamlit dashboard (`streamlit_app.py`); cached loaders live in `core/data.py` (no PYTHONPATH needed — `streamlit run` adds the script dir to `sys.path`). On first run it mirrors `laps.csv` into a column-pruned `data/cache/laps.parquet` and serves per-event slices from it with filter pushdown.
- `data/` (gitignored) — `data/raw/Results/<season>/<event>/<championship>/<session>/` is the gzipped mirror. Quirks: semicolon-delimited CSVs with BOM, status variants (Amended/Official/Provisional/Unofficial), naming drift across seasons, long races split into `Hour N` subdirs (per-hour time cards are cumulative).
- `data/processed/` — aggregator output, one CSV per table (race_results, qualifying_results, drivers, laps, weather, hourly_standings, pit_stops, flags). Starting-grid files (redundant with qualifying results) and track-limits files (too sparse) are deliberately skipped in `classify`. Every table is keyed by `season, series, event, session, session_type, session_timestamp`. Car `number` is a string (`01` != `1`). Raw timing strings (`2:40:11.281`, `1:00'27.736`, `1:35.446`, `+3.658`, `+2 Laps`) are kept verbatim, and the aggregator adds derived companions next to each: durations and wall-clock times get `<col>_seconds` (float, ms-rounded); gap columns get `<col>_seconds` + `<col>_laps`, where laps-down gaps get estimated seconds = laps behind x the car's last completed lap time from the laps table (policy lives in `lap_gap_to_seconds`); `session_timestamp` gets `session_datetime`; weather's epoch `time_utc_seconds` gets `time_utc`. Which columns are treated is driven by the `DURATION_COLUMNS` / `TIME_OF_DAY_COLUMNS` / `GAP_COLUMNS` maps in `aggregator.py`. Other derived fields (e.g. driver-change detection) still happen downstream.
