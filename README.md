# IMSA Data & Race Strategy

Two tracks in one repo, aimed at race strategists for the IMSA WeatherTech (`wsc`) and
Michelin Pilot Challenge (`mpc`) series.

1. **Data pipeline (Python)** — scrape IMSA's historical timing site, aggregate it into
   tidy per-table CSVs, and explore it in a Streamlit dashboard.
2. **Pitwall live bridge (Windows / C#)** — pipe **live** HH Timing data into an Excel
   strategy workbook during a race. This is the active build.

**→ New here? Read [`docs/README.md`](docs/README.md)** — it maps every doc from "runs
today" to "future vision" and tells you where to start.

## Track 1 — Data pipeline

Scrapes `https://imsa.results.alkamelcloud.com` into `data/raw/` and transforms it into
`data/processed/*.csv`. Managed with [uv](https://docs.astral.sh/uv/).

```bash
uv sync                                                   # install the venv from uv.lock
uv run python -m imsa_scraper.scraper                     # mirror site -> data/raw/  (PYTHONPATH=src)
PYTHONPATH=src uv run python -m imsa_scraper.aggregator   # data/raw/ -> data/processed/*.csv
uv run streamlit run src/app/streamlit_app.py            # launch the dashboard
```

See `CLAUDE.md` for the data model, quirks, and layout details.

## Track 2 — Pitwall live bridge

```
HH Timing → C# plugin (producer) → journal.csv → Excel add-in (consumer) → Excel cells
```

A "set and forget" pipe from timing software to the strategist's spreadsheet: the plugin
maps live HH messages to a plain append-only `journal.csv`; the Excel-DNA add-in tails it
and pushes values into cells via `PW.Live` / `PW.EnergyEst` / `PW.Status`. The two halves
are fully decoupled and crash-safe.

- **Status & how to run:** [`docs/bridge-status.md`](docs/bridge-status.md)
- **Task contract:** [`docs/bridge-development-plan.md`](docs/bridge-development-plan.md)
- **Test without a rig:** `powershell -File src/windows/tools/Simulate-Journal.ps1` then
  `=PW.Diag()` in Excel.
