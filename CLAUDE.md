# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project

Race-strategy tooling for IMSA: WeatherTech SportsCar Championship (`wsc`) and Michelin Pilot Challenge (`mpc`, named Continental Tire SportsCar Challenge before 2019 — same series). Two independent parts:

1. **Live bridge (C#, Windows)** — `src/windows/`. HH Timing plugin → append-only `journal.csv` → Excel-DNA add-in exposing `PW.*` worksheet functions. Plus `src/workbook/`, which generates the strategy workbook wired to those functions. This is the active work.
2. **Historical data (Python)** — `scraper.py` mirrors `https://imsa.results.alkamelcloud.com` into `data/raw/Results/` (gzipped); `aggregator.py` builds tidy per-table CSVs in `data/processed/`; a Streamlit app explores them.

**Direction:** `docs/requirements.md` holds the strategist's must-haves and **overrides** older plans (`docs/archive/`) where they conflict. Requirements there are captured first and built only when the user says so. Start from `docs/status.md` (where things stand, what's next); `docs/decisions.md` says why things are the way they are; `docs/README.md` maps every doc.

## Common commands

```bash
# Live bridge (Windows)
src\windows\tools\Install-Pitwall.cmd               # build dist\Pitwall, run Pitwall.exe --setup (close HH + Excel first)
powershell -ExecutionPolicy Bypass -File src/windows/tools/Build-Pitwall.ps1 [-Zip]   # dist\Pitwall only
dist\Pitwall\Pitwall.exe --check                     # what setup would change; changes nothing
dotnet test src/windows/tests/Pitwall.Tests          # unit tests (pure logic, no HH/Excel needed)
dotnet build src/windows/Pitwall.sln -c Release
powershell -ExecutionPolicy Bypass -File src/windows/tools/Simulate-Journal.ps1   # fake race journal, no HH needed

# Python (uv)
uv sync                                                   # install/refresh the venv from uv.lock
uv add <pkg> / uv add --dev <pkg>                         # never hand-edit pyproject dependencies
uv run imsa-scrape [--season 2025] [--event indy] [--dry-run N]   # mirror site -> data/raw/
uv run imsa-aggregate                                     # data/raw/ -> data/processed/*.csv
uv run imsa-api                                           # HTTP API on :8000 (/docs)
uv run streamlit run src/app/streamlit_app.py             # dashboard
uv run pitwall-history                                    # data/processed laps -> FCY model: src/pitwall_workbook/data/*.csv + docs/fcy-model.md (~1 min)
uv run pitwall-workbook                                   # -> src/workbook/Pitwall.xlsx (commit it; Setup installs it)
uv run pytest                                             # all Python tests
uv run ruff check src tests && uv run ruff format src tests
```

The Python code is one installable package (hatchling; `src/imsa_scraper`, `src/imsa_api`, `src/pitwall_workbook`): no `PYTHONPATH` needed. Python is pinned to 3.12 (`.python-version`); `pyproject.toml` requires `>=3.11`. CI (`.github/workflows/ci.yml`) runs `dotnet test` and ruff + pytest. Interfaces are documented in `docs/api.md`; keep it in step when adding a `PW.*` function, channel or endpoint.

## Bridge invariants (do not break)

1. Journal schema is frozen: `seq, ts_utc, source, car, channel, value`. Grow by new `channel` values only.
2. What gets captured is config (`HHTiming.JournalPlugin/channels.jsonc`), not code. Use `"discovery": true` to log HH's real message/property names before adding a channel.
3. The plugin never throws into HH and never blocks it.
4. The add-in never writes to the workbook; live cells are `IFERROR`-wrapped so they blank when the feed is down. Manual entry always beats live.
5. Session-wide channels (`time_remaining`, `session_time`, `flag`) are keyed to car `"*"`.
6. The add-in picks its own .NET runtime: `RuntimeVersion="v8.0" RollForward="Major"` in `Pitwall.Addin.dna` (without it Excel-DNA loads .NET 6 when present and every `PW.*` cell is `#NAME?`). No user environment variable; setup removes the old `DOTNET_ROLL_FORWARD=Major`. `Pitwall.exe` is self-contained and offers to install the .NET 10 Desktop Runtime when Excel has none.
7. Pitwall's files live in `%LOCALAPPDATA%\Pitwall` (data) and `%LOCALAPPDATA%\Programs\Pitwall` (program), never Documents; the only exception is the plugin, which HH loads from `Documents\HH Timing\Plugins`. Everything a PC needs is done by `Pitwall.exe` itself: nothing may depend on manual setup.

## Layout

- `src/windows/HHTiming.JournalPlugin/` — producer; `Pitwall.Addin/` — consumer (`Functions.cs` lists every `PW.*`); `Shared/BridgePaths.cs` — linked into both; `tests/Pitwall.Tests/` — xUnit tests that link the pure source files; `Pitwall.App/` — `Pitwall.exe`, the self-installing launcher (setup steps in `Setup/` are pure and tested through fakes in `Setup/Ports.cs`; Windows specifics in `Platform/`); `tools/` — `Build-Pitwall.ps1` (→ `dist\Pitwall`), installer, simulator.
- `src/pitwall_workbook/` — the workbook generator: `sheet.py` (style, formula helpers), `race.py` (the GT tab's race screen: fixed grid, every shared value a defined name), `sections.py` (one function per section, used by GS and the rival table), `strategy.py` (the Strategy tab), `odds.py` (the hidden History sheet: FCY rates and multipliers from `data/*.csv`), `history.py` (fits that model from IMSA history; `pitwall-history`), `build.py` (`TABS`). `tests/workbook/` calculates the sheet with `PW.*` stubbed (the `formulas` package); every live call must be inside `IFERROR` (a test enforces it).
- `src/workbook/` — the generated `Pitwall.xlsx` (`build_pitwall.py` is a shim) (GT + GS tabs, hidden Config). The generated file is committed because Setup installs it on machines without Python; regenerate and commit both together. In workbook XML the add-in functions need the `_xll.` prefix (`_xll.PW.Live`); typed in Excel or set via COM they're plain `PW.Live`. `archive/` holds the v1 prototype. The strategist's own workbook lives in `workbooks/`, which is gitignored and must stay that way.
- `src/imsa_scraper/` — scraper + aggregator.
- `src/imsa_api/` — `store.py` (the one data layer: tables of `data/processed/`, `IMSA_DATA_DIR` overrides; mirrors `laps.csv` into a column-pruned `data/cache/laps-v<N>.parquet` (bump `LAPS_CACHE_VERSION` when what goes into it changes) and reads per-event slices with filter pushdown), `analysis.py` (pure DataFrame analyses: green laps, pace, stints, caution bands), `fcy.py` (caution periods from flags or a pace detector, tracks, exposure bins), `poisson.py` (penalised Poisson regression), `live.py` (reads the journal like the add-in does), `app.py` (FastAPI routes).
- `src/app/` — single-page Streamlit dashboard (`streamlit_app.py`); `core/data.py` is Streamlit caching over `imsa_api.store`.
- `data/` (gitignored) — `data/raw/Results/<season>/<event>/<championship>/<session>/` is the gzipped mirror. Quirks: semicolon-delimited CSVs with BOM, status variants (Amended/Official/Provisional/Unofficial), naming drift across seasons, long races split into `Hour N` subdirs (per-hour time cards are cumulative).
- `data/processed/` — aggregator output, one CSV per table (race_results, qualifying_results, drivers, laps, weather, hourly_standings, pit_stops, flags). Starting-grid files (redundant with qualifying results) and track-limits files (too sparse) are deliberately skipped in `classify`. Every table is keyed by `season, series, event, session, session_type, session_timestamp`. Car `number` is a string (`01` != `1`). Raw timing strings (`2:40:11.281`, `1:00'27.736`, `1:35.446`, `+3.658`, `+2 Laps`) are kept verbatim, and the aggregator adds derived companions next to each: durations and wall-clock times get `<col>_seconds` (float, ms-rounded); gap columns get `<col>_seconds` + `<col>_laps`, where laps-down gaps get estimated seconds = laps behind x the car's last completed lap time from the laps table (policy lives in `lap_gap_to_seconds`); `session_timestamp` gets `session_datetime`; weather's epoch `time_utc_seconds` gets `time_utc`. Which columns are treated is driven by the `DURATION_COLUMNS` / `TIME_OF_DAY_COLUMNS` / `GAP_COLUMNS` maps in `aggregator.py`. Other derived fields (e.g. driver-change detection) still happen downstream.
