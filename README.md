# IMSA Race Strategy Toolkit

Tools for a race strategist in the IMSA WeatherTech SportsCar Championship and the Michelin
Pilot Challenge. The goal is to give the pit wall hard numbers, live during the race: how many
laps each car can still run on its fuel or energy, which lap it has to pit by, and how that
changes if it saves or pushes.

The repo has two parts that share a purpose but no code:

| Part | What it does | Stack |
|---|---|---|
| **Live bridge** (`src/windows/`) | Streams live timing from HH Timing (the timing app teams use on the pit wall) into Excel during a race, plus the strategy maths on top | C#, .NET, Excel-DNA, PowerShell |
| **Historical data** (`src/imsa_scraper/`, `src/app/`) | Downloads IMSA's public results archive, cleans it into analysis-ready tables, and explores them in a dashboard | Python, pandas, Streamlit |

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

**Worksheet functions** (`src/windows/Pitwall.Addin/Functions.cs`)

| Function | Returns |
|---|---|
| `PW.Live(car, channel)` | Latest value of any channel, e.g. lap, last lap time, flag, time remaining |
| `PW.Stat(car, channel, stat, [window])` | Rolling statistic over the last N values: mean, median, std, slope, min/max… |
| `PW.Energy(car, …)` / `PW.EnergySource(car)` | Best available energy figure, plus a flag for where it came from: real telemetry (`HH`), model estimate (`EST`) or none |
| `PW.EnergyEst(car, perLap, stint, [field])` | Modelled energy for a rival from laps since its last stop |
| `PW.EnergyLaps(…)` / `PW.PitBy(…)` | Laps of energy left, and the lap to pit by |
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
- **One-click install.** [`Install-Pitwall.ps1`](src/windows/tools/Install-Pitwall.ps1) builds
  both halves, works out whether Excel is 32- or 64-bit and installs the matching add-in,
  registers it with Excel, sets the .NET runtime option, and deploys the plugin.
- **Tested without the app.** 50 unit tests cover the pure logic (no HH or Excel needed), and
  [`Simulate-Journal.ps1`](src/windows/tools/Simulate-Journal.ps1) writes a realistic fake race,
  including energy and stints, so everything can run on a laptop.

### Strategy workbook (prototype)

[`src/workbook/build_pitwall_workbook.py`](src/workbook/build_pitwall_workbook.py) generates a
formula-only `.xlsx` (no macros) wired to the add-in. Each lap's burn is modelled as
Normal(μ, σ), with μ and σ taken live from `PW.Stat`, so

```
P(make n laps) = NORM.DIST(usable_energy, n·μ, σ·√n)
```

That gives a pit window instead of a single number: a **safe** lap (95% sure to make it), an
**expected** lap, and a **stretch** lap (5%). A typed value always overrides the live one.

---

## 2. Historical data pipeline

```
imsa.results.alkamelcloud.com ──► scraper.py ──► data/raw/ (gzipped mirror) ──► aggregator.py ──► data/processed/*.csv ──► Streamlit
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
- **`src/app/`** is a Streamlit dashboard for exploring lap times with filters and flag shading.
  The first run converts the laps table to Parquet, so later loads read only the columns and
  rows they need.

`data/` isn't in git (it's rebuilt from the public archive with the commands below).

---

## Running it

**Live bridge** (Windows, needs Excel; HH Timing for real data)
```powershell
src\windows\tools\Install-Pitwall.cmd                       # build + install both halves (close HH first)
powershell -ExecutionPolicy Bypass -File src\windows\tools\Simulate-Journal.ps1   # fake race, no HH needed
#   then in Excel:  =PW.Status()   =PW.Live("96","lap")   =PW.Stat("96","last_lap_s","mean",4)
dotnet test src\windows\tests\Pitwall.Tests                 # 50 unit tests
```

**Python** (uses [uv](https://docs.astral.sh/uv/))
```bash
uv sync
PYTHONPATH=src uv run python -m imsa_scraper.scraper      # download the archive  -> data/raw/
PYTHONPATH=src uv run python -m imsa_scraper.aggregator   # build tidy tables      -> data/processed/
uv run streamlit run src/app/streamlit_app.py             # dashboard
uv run python src/workbook/build_pitwall_workbook.py      # strategy workbook      -> workbooks/
```

---

## Status

- ✅ **The bridge works end to end with real HH data.** Tested by playing a recorded race in
  HH: per-car and session-wide values update in Excel. Analytics, pit-window and energy
  functions are built and tested.
- 🔄 **Next:** the strategist's must-have list
  ([`docs/strategist-requirements.md`](docs/strategist-requirements.md)):
  - a new two-tab (GT / GS) workbook
  - a fuel-mileage table from −15% to +15%
  - a range board showing how far each rival can go
- ⛔ **Blocked:** real energy data. The public IMSA race recordings contain timing only, with no
  energy for any car (confirmed by decoding ~700k recorded messages), so we're sourcing
  recordings that include it.

## Engineering notes: what went wrong and how it was caught

- **The add-in wouldn't load: .NET version mismatch.** Excel-DNA targets .NET 6 and asks for
  exactly 6.0.2; the dev machine had only .NET 10, and .NET won't move up a major version unless
  told to. We set `DOTNET_ROLL_FORWARD=Major` for the current user rather than install .NET 6,
  which is no longer supported. The installer sets it and the uninstaller removes it.
- **Excel opened the add-in as a sheet of garbage.** 64-bit Excel can't load the 32-bit
  add-in, so it tried to open the file as a workbook. The installer now checks Excel's bitness
  and installs the matching file.
- **3 of 5 guessed HH field names were wrong** (`LapTime`→`Laptime`, `FlagState`→`TrackStatus`…).
  Discovery mode logged what HH really sends, and the corrected names live in settings,
  not code.
- **Deploy mode captured nothing.** It was linked to a message that never fires; the discovery
  logs showed the value arriving on a different message.
- **"Missing energy" wasn't a bug.** Decoding the recordings showed they contain no energy
  data at all, so the problem was the data source, not the code.

## Repository layout

```
src/
  windows/
    HHTiming.JournalPlugin/   HH plugin (producer): message capture, journal writer, housekeeping
    Pitwall.Addin/            Excel add-in (consumer): journal reader, PW.* functions, models
    Shared/BridgePaths.cs     one path resolver compiled into both halves
    tests/Pitwall.Tests/      xUnit tests for the pure logic
    tools/                    installer + journal simulator
  workbook/                   strategy-workbook generator (openpyxl)
  imsa_scraper/               archive scraper + aggregator
  app/                        Streamlit dashboard
docs/
  README.md                   map of all docs: start here
  strategist-requirements.md  current must-haves (overrides older plans)
  bridge-status.md            status and handoff for the live bridge
  bridge-development-plan.md  task list with acceptance criteria
  reference/                  real HH discovery logs (evidence for channels.jsonc)
  vision/                     earlier full-platform and analytics designs (mostly unbuilt)
```
