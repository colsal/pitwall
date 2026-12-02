# Documentation map

_Start here. Last updated: 2026-07-01._

This project has **two tracks** that share a repo but not much else:

1. **Data pipeline** (Python) — scrape IMSA's historical timing site, tidy it into
   per-table CSVs, explore it in a Streamlit dashboard. Stable; see the root `README.md`
   and `CLAUDE.md`.
2. **Pitwall live bridge** (Windows / C#) — pipe **live** HH Timing data into an Excel
   strategy workbook during a race. This is the active build. Everything in `src/windows/`.

The docs below are ordered by **altitude** — how close they are to what actually runs today.
Read top-down; stop when you've reached the future you don't need yet.

## The ladder

| Altitude | Doc | What it is | Trust it? |
|---|---|---|---|
| **NOW — shipping** | [`bridge-status.md`](bridge-status.md) | Living status & handoff for the live bridge. Where we are, what's next, how to deploy/test. **Resume here.** | ✅ Current |
| **NOW — shipping** | [`bridge-development-plan.md`](bridge-development-plan.md) | The task contract: T1–T9 with acceptance criteria. The durable "definition of done." | ✅ Current |
| **NOW — shipping** | [`../src/windows/HHTiming.JournalPlugin/README.md`](../src/windows/HHTiming.JournalPlugin/README.md) | Producer (HH plugin) — files, build, discovery workflow. | ✅ Current |
| **NOW — shipping** | [`../src/windows/Pitwall.Addin/README.md`](../src/windows/Pitwall.Addin/README.md) | Consumer (Excel add-in) — functions, install, runtime requirement. | ✅ Current |
| **NEXT — must-haves** | [`strategist-requirements.md`](strategist-requirements.md) | Hard requirements from the strategist, captured but not yet built (R0 = new two-tab workbook, R1 = fuel-mileage spread). **Overrides every doc below where they conflict.** | ✅ Current |
| **NOW — reference** | [`discovery-iwtc.log`](discovery-iwtc.log), [`discovery-impc.log`](discovery-impc.log) | Raw HH message/property dumps from real replays. The evidence behind `channels.jsonc`. | ✅ Evidence |
| **FUTURE — aspirational** | [`live-strategy-architecture.md`](live-strategy-architecture.md) | The full platform vision (v4): planes, `RaceDay.exe`, cloud seam, workstreams W0–W8. **Mostly unbuilt.** | ⚠️ Vision |
| **FUTURE — aspirational** | [`analytics-engine.md`](analytics-engine.md) | The analytics/ML plane: lap-time spine, calibration, pit-strategy pricing. **Unbuilt.** | ⚠️ Vision |

## What is actually built today

The **Phase-1 live bridge**, end-to-end, **proven against real HH data on a live replay** (T5/T6,
2026-07-01):

```
HH Timing → C# plugin (producer) → journal.csv → Excel add-in (consumer) → Excel cells
```

- Channels flowing: `lap`, `last_lap_s`, `time_remaining`, `session_time`, `flag`, `power_mode`,
  `stint_start_lap`, `stint_lap` (all confirmed against the discovery logs).
- Excel functions live: `PW.Live`, `PW.Stat` (windowed analytics), `PW.Energy` + `PW.EnergySource`
  (best-available energy with an HH/EST/NONE provenance flag), `PW.EnergyLaps` / `PW.PitBy`
  (measured-energy pit window), `PW.EnergyEst` (modelled rival energy), `PW.Status`, `PW.Age`, `PW.Diag`.
- Energy provenance: `PW.Energy` serves real HH telemetry when it's flowing and the estimate
  otherwise, swapping seamlessly when telemetry connects; `PW.EnergySource` flags which (both share
  one resolver so they never disagree). Rehearse the swap with `Simulate-Journal.ps1 -TelemetryAfter`.
- The reader keeps a bounded per-channel numeric **history**, feeding `PW.Stat`'s rolling
  reducers (mean/median/min/max/range/std/var/slope/delta/…); cross-car analytics compose in the sheet.
- Pit forecasting: from a car's measured `energy_remaining_mj` + a burn rate, `PW.EnergyLaps`
  gives laps of runway and `PW.PitBy` the lap to pit by (validated on the simulator's energy sawtooth).
- Session-rolling, journal housekeeping, one-click installer, 50 green unit tests.

**Gating test cleared (2026-07-01):** the plugin is deployed and real HH data flows — `PW.*`
tick from a real journal, per-car and session-wide channels both. Remaining: measured energy
(T7, needs a telemetry-bearing session) and the 8-hour soak (T8).

## Naming note

The aspirational docs predate the code and use older names. The mapping:

| Doc says | Code / reality is |
|---|---|
| `HHJournal` plugin | `HHTiming.JournalPlugin` (deploys to `Documents\HH Timing\Plugins\JournalBridge`) |
| `pitwall.xll` | `Pitwall.Addin` (`Pitwall.Addin64-packed.xll`) |
| `RaceDay.exe` tray app | Not built — the installer + Desktop "Pitwall Setup" shortcut is today's "app" |
| `pitwall` (Python analytics plane) | Not built — the Streamlit app is the only Python UI today |
