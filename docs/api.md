# API reference

_Last updated: 2026-12-03._ Three interfaces, one per audience:

| Interface | For | Where |
|---|---|---|
| [`PW.*` worksheet functions](#1-pw-worksheet-functions) | the strategist, in Excel | `src/windows/Pitwall.Addin/Functions.cs` |
| [The journal](#2-the-journal) | anything that wants the live feed | `%LOCALAPPDATA%\Pitwall\Journals\<session>\journal.csv` |
| [HTTP API](#3-http-api) | scripts, dashboards, future analytics | `src/imsa_api/` (`uv run imsa-api`) |

---

## 1. `PW.*` worksheet functions

Type `=PW.` in Excel to see them all; **Insert Function → category "Pitwall"** shows each
argument's help. Every function pushes: the cell updates by itself (at most once a second)
when its value changes. No macros, no F9.

**Rules that apply to all of them**
- **Car** is the number as HH shows it, as text: `"96"`, `"04"` (`"04"` ≠ `"4"`).
  Session-wide channels (`time_remaining`, `session_time`, `flag`) use car `"*"`.
- **Wrap every call in `IFERROR(…, "")`.** A function returns `#N/A` when the feed is down
  (OFFLINE), the car or channel has no data yet, or a window is too short. Wrapped, the cell
  goes blank instead, and anything typed by hand next to it keeps working.
- In workbook XML (e.g. when generating with openpyxl) the names need the `_xll.` prefix:
  `_xll.PW.Live(...)`. Typed in Excel they're plain `PW.Live(...)`.

### Feed health

| Function | Returns |
|---|---|
| `PW.Status()` | `"LIVE"` (heartbeat ≤ 10 s old), `"STALE"` (≤ 60 s) or `"OFFLINE"` |
| `PW.Age()` | seconds since the feed last updated |
| `PW.Diag()` | one-line self-check: add-in version, status, journal path. `#NAME?` here means the add-in isn't loaded: run `Pitwall.exe` |

### Reading the feed

| Function | Returns |
|---|---|
| `PW.Live(car, channel)` | latest value of a channel: a number when it parses as one, else text |
| `PW.Stat(car, channel, stat, [window], [laps])` | a statistic over the channel's most recent `window` values (blank = all kept) |
| `PW.ClassCar(class, position)` | the car number at a position in a class, e.g. `PW.ClassCar("GTD", 3)` |

`stat` is one of `last first mean median min max range std var slope delta count sum`
(`average` = `mean`). `slope` is per sample: on lap times, seconds lost per lap. `count` returns
0 on an empty window; the others return `#N/A`. `laps = TRUE` (or `"green"`) keeps only laps run
under green that were neither in- nor out-laps; `"yellow"` keeps only yellow laps (full-course
yellow, code 60), never in- or out-laps. It applies to per-lap channels (`last_lap_s`,
`energy_lap`).

```
=IFERROR(PW.Live("96","lap"),"")
=IFERROR(PW.Live("*","time_remaining"),"")
=IFERROR(PW.Stat("96","last_lap_s","mean",4,TRUE),"")          ' 4-lap green pace
=IFERROR(PW.Stat("96","energy_lap","mean",4,TRUE)/100,"")      ' green burn, fraction of tank per lap
=IFERROR(PW.Stat("96","last_lap_s","mean",5)-PW.Stat("12","last_lap_s","mean",5),"")   ' pace gap
```

### Energy

HH reports energy as **% of the tank** (`energy_*` channels below). The MJ functions were
built for raw telemetry in MJ and the BoP stint allowance; they stay for that case.

| Function | Returns |
|---|---|
| `PW.Energy(car, mj_per_lap, mj_per_stint, [field])` | best available energy left: measured if flowing, else the model. `field`: `remaining` (MJ) or `pct` |
| `PW.EnergySource(car)` | `"HH"` (measured), `"EST"` (model) or `"NONE"`: tells you which `PW.Energy` gave |
| `PW.EnergyEst(car, mj_per_lap, mj_per_stint, [field])` | always the model, from laps since the last stop. `field`: `remaining`, `pct`, `used`, `laps`, `stintlap` |
| `PW.EnergyLaps(car, mj_per_lap, [reserve_mj])` | laps left on measured MJ |
| `PW.PitBy(car, mj_per_lap, [reserve_mj])` | lap to pit by, on measured MJ |

The race workbook works in % directly. Energy left is `PW.Live(car,"energy_stint_start") −
PW.Live(car,"energy_used_stint")`. Burn per lap is the green `energy_lap` mean. See
`src/pitwall_workbook/sections.py` (`energy`, `to_the_stop`).

---

## 2. The journal

One CSV per session, appended to by the HH plugin and only ever read by everyone else:

```
seq,ts_utc,source,car,channel,value
1042,2026-09-21T15:40:11.281Z,hh,96,last_lap_s,91.234
1043,2026-09-21T15:40:11.281Z,hh,*,flag,Green
```

- The schema is **frozen**. It grows only by new `channel` values.
- `current.txt` in the journals folder names the active journal. A new HH session starts a
  new journal, and old ones are gzipped.
- The journals folder is `%LOCALAPPDATA%\Pitwall\Journals`, or `journalRoot` in
  `%LOCALAPPDATA%\Pitwall\config.json`. `PITWALL_HOME` moves `%LOCALAPPDATA%\Pitwall`.
  (Builds before 2026-12-13 used `Documents\Pitwall`; `Pitwall.exe` moves it on its next launch.)
- `plugin_heartbeat` rows (car `*`) every few seconds are what LIVE/STALE/OFFLINE measure.
- Unchanged values aren't repeated: a row means the value changed.

### Channels

What's captured is configuration: [`channels.jsonc`](../src/windows/HHTiming.JournalPlugin/channels.jsonc)
maps an HH message property to a channel. Edit it and restart HH; no rebuild needed. Set
`"discovery": true` to log every message and property HH sends before adding a new one.

| Channel | Car | Meaning |
|---|---|---|
| `time_remaining`, `session_time` | `*` | session clock (seconds or `hh:mm:ss` text) |
| `flag` | `*` | track status (`Green`, `FullCourseYellow`, `Red`, …) |
| `lap` | car | laps completed |
| `last_lap_s` | car | last lap time, seconds. Written **after** that lap's `lap_flag` / `in_lap` / `out_lap` |
| `lap_flag`, `in_lap`, `out_lap` | car | the lap's flag and whether it was an in- or out-lap (what `green_only` filters on) |
| `position`, `class_position`, `class` | car | overall and class position; class name |
| `driver` | car | current driver |
| `power_mode` | car | hybrid power mode (GTP) |
| `stint_start_lap`, `stint_lap` | car | lap the current stint began; laps into it |
| `energy_stint_start` | car | energy at the start of the stint, % of tank |
| `energy_used_stint` | car | energy used so far this stint, % |
| `energy_avg_lap`, `energy_avg_green_lap`, `energy_avg_yellow_lap` | car | HH's own per-lap averages this stint, % |
| `stint_green_laps` | car | green laps this stint |
| `energy_lap` | car | **derived by the add-in, not in the file:** % used on each completed lap (the change in `energy_used_stint` across the lap), tagged green/yellow like `last_lap_s` |
| `energy_remaining_mj` … | car | raw MJ telemetry (off: HH doesn't publish it on the message bus) |

HH only publishes energy after a particular load order. See `docs/bridge-status.md` →
*Energy in HH*.

---

## 3. HTTP API

```bash
uv run imsa-api                 # http://127.0.0.1:8000 ; interactive docs at /docs
uv run imsa-api --host 0.0.0.0  # reachable from other machines on the network
```

Historical endpoints read `data/processed/` (build it with `uv run imsa-scrape` then
`uv run imsa-aggregate`; `IMSA_DATA_DIR` points elsewhere). When it's missing they answer
**503** with that instruction. An event is addressed by `season / series / event`:
`series` is `wsc` (WeatherTech) or `mpc` (Michelin Pilot Challenge), and `event` is the name
`/races` returns. Car numbers are strings. Times have a raw text column and a `_seconds`
column.

| Endpoint | Returns |
|---|---|
| `GET /health` | `ok` / `no data`, the data folder, the tables present |
| `GET /races?season=&series=` | every event with a race, newest first |
| `GET /races/{season}/{series}/{event}/results?session_type=race\|qualifying` | classification, one row per car |
| `GET …/laps?car=&car=&session_type=&green_only=` | every lap; `green_only` drops yellow, red and pit laps |
| `GET …/pace?top=5` | per car: best, median and top-N mean green lap; rank in class |
| `GET …/stints?car=` | runs of laps between pit stops, with the driver |
| `GET …/cautions?car=` | yellow / red lap ranges (pass the cars you're plotting: lap numbers differ between cars) |
| `GET …/pit-stops?car=` | pit stops: in/out time, duration, drivers |
| `GET /live/status` | the live feed: `LIVE`/`STALE`/`OFFLINE` (same rule as `PW.Status`), heartbeat age, car count |
| `GET /live/cars` | latest value of every channel for every car (`*` = session) |
| `GET /live/cars/{car}` | the same for one car; 404 if it isn't in the journal |

```bash
curl "http://127.0.0.1:8000/races/2025/wsc/Indianapolis%20Motor%20Speedway%20RC/pace?top=5"
curl "http://127.0.0.1:8000/live/cars/96"
```

**Adding an endpoint.** Put the calculation in `src/imsa_api/analysis.py`: a pure function
over a laps/results DataFrame, which the dashboard can reuse. Add a route in `app.py` and a
test in `tests/api/test_api.py`; the fixture data in `tests/api/conftest.py` is small enough
to work out expected values by hand.
