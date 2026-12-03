# IMSA Race Strategy Toolkit

Tools for a race strategist in the IMSA WeatherTech SportsCar Championship and the Michelin
Pilot Challenge. The goal is to give the pit wall hard numbers, live during the race: how many
laps each car can still run on its fuel or energy, which lap it has to pit by, and how that
changes if it saves or pushes.

The repo has two parts that share a purpose but no code:

| Part | What it does | Stack |
|---|---|---|
| **Live bridge** (`src/windows/`) | Streams live timing from HH Timing (the timing app teams use on the pit wall) into Excel during a race, plus the strategy maths on top. Installed and launched by one program, `Pitwall.exe` | C#, .NET, Excel-DNA |
| **Historical data** (`src/imsa_scraper/`, `src/imsa_api/`, `src/app/`) | Downloads IMSA's public results archive, cleans it into analysis-ready tables, and serves them over an HTTP API and a dashboard | Python, pandas, FastAPI, Streamlit |

Every interface (the `PW.*` functions, the journal and its channels, the HTTP endpoints) is
documented in [`docs/api.md`](docs/api.md).

---

## 1. Live bridge: HH Timing → Excel

```
 HH Timing ──► Journal Bridge plugin ──► journal.csv ──► Pitwall Excel add-in ──► =PW.*() in any workbook
 (timing app)   (C#, runs inside HH)     (append-only)    (C#, Excel-DNA)          (live cells, 1/sec)
```

**How it works.** A plugin inside HH Timing turns live timing messages into rows of a plain,
append-only CSV "journal" (`seq, ts_utc, source, car, channel, value`). An Excel add-in follows
that file and exposes worksheet functions, so a strategist writes `=PW.Live("96","lap")` and
the cell updates by itself. The two halves share nothing but the file format, so either can
crash or restart without taking the other down.

**Worksheet functions** (full reference: [`docs/api.md`](docs/api.md))

| Function | Returns |
|---|---|
| `PW.Live(car, channel)` | Latest value of any channel, e.g. lap, last lap time, flag, time remaining, energy % |
| `PW.Stat(car, channel, stat, [window], [green_only])` | Rolling statistic over the last N values (mean, median, std, slope…), optionally green-flag laps only |
| `PW.ClassCar(class, position)` | Which car holds a class position, so rival tables fill themselves |
| `PW.Energy…` / `PW.PitBy(…)` | Energy left, laps left and the lap to pit by, measured or modelled |
| `PW.Status()` / `PW.Age()` / `PW.Diag()` | Feed health: `LIVE` / `STALE` / `OFFLINE`, data age, and diagnostics |

**Design decisions worth noting**
- **Settings, not code.** Which HH fields get captured lives in
  [`channels.jsonc`](src/windows/HHTiming.JournalPlugin/channels.jsonc). A *discovery mode* logs
  every message and field HH actually sends, so new channels get added without recompiling.
- **Never break the host.** The plugin catches everything and never blocks HH. If it fails to
  start, it logs the error and stays loaded but does nothing.
- **Read-only, and degrades cleanly.** The add-in never writes to the workbook. When the feed
  drops, live cells go blank and the workbook keeps working from manual entries.
- **Per-race journals.** A new journal starts when HH loads a new session, with no restart.
  Old journals are gzipped (~10x smaller) and pruned on a background thread.
- **Honest about where numbers come from.** Measured and modelled energy go through one shared
  resolver, so the value and its `HH`/`EST` flag can never disagree. It also checks how fresh the
  data is, so a telemetry dropout falls back to the estimate instead of freezing a stale number.
- **One program.** [`Pitwall.exe`](src/windows/Pitwall.App/README.md) installs itself, picks
  the add-in matching Excel's 32/64 bits, registers it, sets the .NET runtime option, deploys
  the HH plugin, installs or upgrades the workbook (archiving the old copy), then opens it.
  Every step is idempotent, so the same double-click repairs a broken install.
- **Tested without the app.** 111 unit tests cover the pure logic and the setup steps (no HH
  or Excel needed), and
  [`Simulate-Journal.ps1`](src/windows/tools/Simulate-Journal.ps1) writes a realistic fake race,
  including energy and stints, so everything can run on a laptop.

### Race day: the Pitwall icon and workbook

On race day the strategist double-clicks **Pitwall** on the Desktop. `Pitwall.exe` checks and
repairs the install in about a second, then opens `Documents\Pitwall\Pitwall.xlsx`. It only
shows a window if something needs attention, such as "close Excel so the add-in can update".
The workbook has one **GT** tab and one **GS** tab, in plain financial-model style
(small type, blue = typed input, black = formula):
- feed status, clock and flag
- our car's lap, last lap, green-flag pace and laps since the last pit stop
- on the GT tab: energy left, burn per lap and laps / lap / time until we must pit. Burn per
  lap is your override if typed, else the average of the last 1–4 **green** laps, else your
  starting estimate. Yellow laps never count.

It's formulas only (no macros), generated by the `pitwall_workbook` package; to add an
analytics section see [`src/workbook/README.md`](src/workbook/README.md). When a new version
is installed, the strategist's current copy is moved to `Documents\Pitwall\Archive\` first,
never overwritten.

The earlier six-sheet prototype is kept in [`src/workbook/archive/`](src/workbook/archive/) for its
pit-window maths. It models each lap's burn as Normal(μ, σ), with μ and σ live from `PW.Stat`:

```
P(make n laps) = NORM.DIST(usable_energy, n·μ, σ·√n)
```

That gives a **safe** lap (95% sure to make it), an **expected** lap and a **stretch** lap (5%),
to be reused when the fuel-mileage and rival tables are built.

---

## 2. Historical data pipeline

```
imsa.results.alkamelcloud.com ──► imsa-scrape ──► data/raw/ (gzipped mirror) ──► imsa-aggregate ──► data/processed/*.csv ──► HTTP API + Streamlit
```

- **`scraper.py`** mirrors every season, event and session of both series. It downloads only
  the result files that are needed, keeps them gzipped, and skips anything already on disk.
- **`aggregator.py`** turns the mirror into tidy tables: race results, qualifying, drivers, laps,
  weather, hourly standings, pit stops, flags. It handles the archive's quirks:
  - semicolon-separated CSVs with a byte-order mark
  - Amended / Official / Provisional copies of the same file (it keeps the most authoritative)
  - file names that change from season to season
  - long races split into hourly folders
- **Times converted to numbers.** Each raw timing string (`1:35.446`, `2:40:11.281`, `+2 Laps`)
  is kept as-is, with a numeric copy next to it. Gaps of laps down are converted to estimated
  seconds using the car's own lap time.
- **`src/imsa_api/`** serves the tables over HTTP: races, results, laps, green-flag pace
  rankings, stints, cautions and pit stops per event, plus the live Pitwall feed
  (`/docs` lists them all). Its `store.py` is the one data layer: the first read converts the
  laps table to Parquet, so later loads read only the columns and rows they need.
- **`src/app/`** is a Streamlit dashboard on the same data layer, for exploring lap times with
  filters and flag shading.

`data/` isn't in git (it's rebuilt from the public archive with the commands below).

---

## Running it

**Live bridge** (Windows, needs Excel; HH Timing for real data)
```powershell
src\windows\tools\Install-Pitwall.cmd            # build, then run Pitwall.exe --setup (close HH and Excel first)
#   race day: double-click "Pitwall" on the Desktop -> repairs if needed, opens the workbook
Pitwall.exe --check                               # report what's installed, change nothing
powershell -ExecutionPolicy Bypass -File src\windows\tools\Build-Pitwall.ps1 -Zip   # dist\Pitwall for another PC
powershell -ExecutionPolicy Bypass -File src\windows\tools\Simulate-Journal.ps1     # fake race, no HH needed
dotnet test src\windows\tests\Pitwall.Tests      # C# unit tests
```

**Python** (uses [uv](https://docs.astral.sh/uv/))
```bash
uv sync
uv run imsa-scrape --season 2025 --event indianapolis   # download (no filters = everything) -> data/raw/
uv run imsa-aggregate                                   # build tidy tables -> data/processed/
uv run imsa-api                                         # HTTP API, http://127.0.0.1:8000/docs
uv run streamlit run src/app/streamlit_app.py           # dashboard
uv run pitwall-workbook                                 # race workbook -> src/workbook/Pitwall.xlsx
uv run pytest                                           # Python tests (workbook, data, API, dashboard)
uv run ruff check src tests                             # lint
```

---

## Status

- ✅ **The bridge works end to end with real HH data.** Tested by playing a recorded race in
  HH: per-car and session-wide values update in Excel. Analytics, pit-window and energy
  functions are built and tested.
- 🔄 **Next:** the strategist's must-have list
  ([`docs/strategist-requirements.md`](docs/strategist-requirements.md)):
  - ✅ two-tab (GT / GS) workbook and one-click Pitwall icon (bare minimum)
  - ✅ laps / lap / time to the next stop from HH's energy %, green laps only
  - a fuel-mileage table from −15% to +15%
  - a range board showing how far each rival can go
- ✅ **Energy flows** from a team replay (HH publishes it as % of tank, after an IMSA then
  NA Al Kamel championship-config load; see `docs/bridge-status.md`).

## Repository layout

```
src/
  windows/
    Pitwall.App/              Pitwall.exe: self-installing launcher (setup, repair, check, open)
    HHTiming.JournalPlugin/   HH plugin (producer): message capture, journal writer, housekeeping
    Pitwall.Addin/            Excel add-in (consumer): journal reader, PW.* functions, models
    Shared/BridgePaths.cs     one path resolver compiled into both halves
    tests/Pitwall.Tests/      xUnit tests for the pure logic and the setup steps
    tools/                    build + install scripts, journal simulator
  pitwall_workbook/           race-workbook generator (sections -> GT / GS tabs)
  workbook/                   the generated Pitwall.xlsx (committed); archive/ = v1 prototype
  imsa_scraper/               archive scraper + aggregator
  imsa_api/                   HTTP API: data store, analyses, live journal reader
  app/                        Streamlit dashboard
tests/                        pytest: workbook (calculated), data pipeline, API, dashboard
docs/
  README.md                   map of all docs: start here
  api.md                      PW.* functions, journal channels, HTTP endpoints
  strategist-requirements.md  current must-haves (overrides older plans)
  bridge-status.md            status and handoff for the live bridge
  test-plan.md                what's still to prove before race day
  reference/                  real HH discovery logs (evidence for channels.jsonc)
  vision/                     earlier full-platform and analytics designs (mostly unbuilt)
```
