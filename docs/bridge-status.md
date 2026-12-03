# Pitwall Bridge — Status & Handoff

_Living status doc. Last substantive update: 2026-12-03._
_Doc map: [`docs/README.md`](README.md). Task contract: [`bridge-development-plan.md`](bridge-development-plan.md). Read this first when resuming._

> **At a glance (2026-12-03):** the bridge is an end-to-end app. **`Pitwall.exe`** installs,
> repairs and launches everything (add-in, plugin, workbook) from one double-click. Real HH
> energy (% of tank) reaches the workbook, which gives laps / lap / time to the next stop from
> green laps only. All interfaces are documented in [`api.md`](api.md). **Next:** the
> strategist's R1 (±15% mileage table) and R2 (rival range board) in
> [`strategist-requirements.md`](strategist-requirements.md), then T8 (the 8-hour soak).

## What the bridge is
Live race-strategy pipe: **HH Timing → C# plugin (producer) → append-only `journal.csv` → Excel-DNA add-in (consumer) → Excel cells.** The two halves are fully decoupled; they share only the CSV and a path resolver. End goal: a "set and forget" standalone app a strategist can install once.

### Invariants (do not break)
1. Journal schema is **frozen**: `seq, ts_utc, source, car, channel, value`. Grow only by new `channel` rows, never new columns.
2. Capture is **config, not code** — channels live in `channels.jsonc`, no recompile to add one.
3. The plugin **never throws into HH and never blocks** (crash-safe: logs to `Documents\Pitwall\plugin-init-error.log`, stays loaded-but-inert).
4. The add-in **never writes to the workbook** — pure reads; `IFERROR` blanks cells when the feed is down.
5. No network/database/macros.

## Works end-to-end today (off-rig)
- Excel add-in **loads and runs**: `=PW.Diag()` returns `Pitwall 1.0.0.0 | … | journal: …`; live values update once/sec.
- `tools\Simulate-Journal.ps1` drives the add-in with a schema-perfect fake journal (no HH needed).
- `Pitwall.exe` (Desktop "Pitwall") sets itself up, then opens the workbook. `tools\Install-Pitwall.cmd` builds `dist\Pitwall` and runs `Pitwall.exe --setup`.

## Component status
| Piece | Path | State |
|---|---|---|
| Shared path resolver | `src/windows/Shared/BridgePaths.cs` | Done. `Documents\Pitwall\…`, cached once/process. Linked into both projects. |
| Plugin (producer) | `src/windows/HHTiming.JournalPlugin/` | Built & crash-safe. **Session-roll implemented** (fresh journal per race, no HH restart needed). Deployed copy is CURRENT (rebuilt 2026-06-29). |
| Channels config | `…/channels.jsonc` | Phase-1 property names **confirmed & corrected** against real discovery logs (3 of 5 guesses were wrong). |
| Add-in (consumer) | `src/windows/Pitwall.Addin/` | Done & live. `PW.Live/Status/Age/Diag`. Stale-clear on session change. |
| Journal housekeeping | `…/JournalHousekeeping.cs` | Done. Runs once at plugin startup on a background thread: prunes empty session folders, gzips finalized `journal.csv`→`.csv.gz` (~10x), caps to newest 60 sessions. Best-effort, never touches the live journal or blocks HH. |
| App / launcher | `src/windows/Pitwall.App/` → `Pitwall.exe` ("Pitwall" Desktop + Start menu, own icon) | Done 2026-12-03. One exe for install, repair and race day: copies itself to `%LOCALAPPDATA%\Programs\Pitwall`, shortcuts, `DOTNET_ROLL_FORWARD`, bitness-matched add-in + Excel registration, HH plugin, workbook (archive-on-upgrade), then opens Excel. Idempotent steps; a window only when something needs attention. `--check` (dry run), `--setup`, `--uninstall`. Log `Documents\Pitwall\launcher.log`. See its README. |
| Build / installer | `src/windows/tools/Build-Pitwall.ps1`, `Install-Pitwall.{ps1,cmd}` | Done. Build → `dist\Pitwall` (exe + both `.xll` + plugin + workbook, `-Zip` for another PC). Install = build + runtime check (winget fallback) + `Pitwall.exe --setup`; `-Uninstall`. `Start-Pitwall.ps1` retired. |
| Race workbook | `src/pitwall_workbook/` → `src/workbook/Pitwall.xlsx` | v3, 2026-12-03. Section-based generator (`uv run pitwall-workbook`); GT: status, clock, flag, our car, energy left, burn/lap (override → green 1–4 lap mean → starting estimate), laps / pit-by lap / time to the stop. GS: same minus energy. Tested in `tests/workbook` by calculating the sheet with `PW.*` stubbed. |
| Test harness | `src/windows/tools/Simulate-Journal.ps1` | Done & verified. `-RollAfter`, `-NoHeartbeat`. |
| Unit tests | `src/windows/tests/Pitwall.Tests/` | 111 tests, all green (2026-12-03; adds the setup steps, every `PW.*` cell's push behaviour, `energy_lap`). Links pure source (no HH/Excel deps). Run: `dotnet test src/windows/tests/Pitwall.Tests`. Covers ChannelMap parse/format, JournalReader CSV apply + numeric history/ring bounds, housekeeping prune detection, energy value extraction, the `Series` windowed reducers, `PitModel` and `EnergySource`. |
| Analytics (`PW.Stat`) | `Pitwall.Addin/Series.cs` + `JournalReader` history | Done. Bounded per-channel numeric history feeds pure windowed reducers (mean/median/min/max/range/std/var/slope/delta/count/sum). One worksheet fn `PW.Stat(car, channel, stat, [window])`; cross-car analytics compose in the sheet. |
| Pit window (`PW.PitBy`) | `Pitwall.Addin/PitModel.cs` | Done. From MEASURED `energy_remaining_mj` + a burn rate: `PW.EnergyLaps(car, burnPerLap, [reserve])` = laps of runway; `PW.PitBy(...)` = the lap to pit by (laps completed + whole runway). Validated on the simulator's energy sawtooth; real own-car telemetry still gated by T7. |
| Energy provenance (`PW.Energy`/`PW.EnergySource`) | `Pitwall.Addin/EnergySource.cs` | Done. One resolver picks MEASURED (fresh `energy_remaining_mj` = real HH telemetry) over ESTIMATED (model) over NONE. `PW.Energy(car, perLap, stint, [field])` = best-available value (swaps seamlessly when telemetry connects); `PW.EnergySource(car)` = the flag (`HH`/`EST`/`NONE`). Both share the resolver so they never disagree. Freshness-gated so a telemetry drop reverts to EST, not a frozen value. |

## Current machine state (this dev box)
- **Add-in installed:** `Documents\Pitwall\Addin\Pitwall.Addin.xll` (registered in Excel `OPEN`; auto-loads for all workbooks, no checkbox).
- **Env var:** `DOTNET_ROLL_FORWARD=Major` (User) — set. Required because ExcelDna is net6-based and this box has only .NET 3.1 + 10. See `Pitwall.Addin/README.md` "Runtime requirement".
- **Deployed plugin:** `Documents\HH Timing\Plugins\JournalBridge\` — **current** (rebuilt 2026-06-29): has the `Assembly.Location` fix, the corrected `channels.jsonc`, and the session-roll seam. The stale `channels.json` leftover has been deleted.
- **Desktop icons:** "Pitwall" (launcher). The old "Pitwall Setup" icon is removed by `Install-Pitwall.ps1` the next time it runs. Workbook installed at `Documents\Pitwall\Pitwall.xlsx` (template copy in `Documents\Pitwall\Template\`).

## How to deploy / run
```
# Install / update both halves (re-run after any code change):
#   1. Fully close HH Timing (it locks the loaded plugin DLL).
#   2. src\windows\tools\Install-Pitwall.cmd  (builds dist\Pitwall, runs Pitwall.exe --setup)
#      Afterwards the Desktop "Pitwall" icon repairs and opens everything on its own.
#   3. Open HH + a session/replay; a journal folder appears under Documents\Pitwall\Journals.
#   4. In Excel: =PW.Diag(), =PW.Status() -> LIVE

# Test the add-in without HH:
powershell -ExecutionPolicy Bypass -File src\windows\tools\Simulate-Journal.ps1
#   then in Excel: =PW.Diag(), =PW.Status(), =IFERROR(PW.Live("96","lap"),"")

# Uninstall (removes registration + env var):
src\windows\tools\Install-Pitwall.cmd -Uninstall
```

## Resolved 2026-12-03 (app pass)
- **`Pitwall.exe`** replaces `Start-Pitwall.ps1` and the "Pitwall Setup" icon (see table above).
  Verified in a sandbox (temp folders + a scratch registry key): `--check` lists what's to do,
  setup does it, a second `--check` is all OK.
- **Add-in:** every `PW.*` cell now shares one push base class (`TickObservable`). Functions show
  under category "Pitwall" with help for every argument in Insert Function.
- **Python side:** installable package (no `PYTHONPATH`), console scripts (`imsa-scrape`,
  `imsa-aggregate`, `imsa-api`, `pitwall-workbook`), pytest + ruff. New FastAPI app
  (`src/imsa_api`) for historical results and the live journal; the dashboard shares its data
  layer. Fixed a bug where the lap cache read car `021` as `21`.
- **CI:** `.github/workflows/ci.yml` runs the C# tests and the Python lint and tests.

## Resolved 2026-12-03
- **Real energy flows from HH.** On the engineer's custom Indianapolis replay
  (`data/WeatherTech_Championship_Indianapolis_Race.hhreplay`), HH fills energy for every GT car
  once the championship configuration is **NA Al Kamel**. Picking it once didn't always work;
  switching to IMSA and back to NA Al Kamel, then reloading, did. `ReadFuelRemainingFromTelemetry`
  stayed False. **The order of loads matters** (from the plugin's discovery logs): energy appeared
  only after the same HH process had first tried the replay with *IMSA Enhanced RMon Timing* (which
  ends at once with no cars), then reloaded it with *Al Kamel V2 North America*. A fresh HH start
  straight into Al Kamel V2 NA gives no energy, even from the file. HH-side behaviour, not ours. The
  IMSA-then-NA-Al-Kamel workaround is confirmed reliable (user, 2026-12-03). The plugin's `StintUIUpdateMessage` energy rows (`energy_stint_start`,
  `energy_used_stint`, `energy_avg_lap/green_lap/yellow_lap`, all % of tank) land in the journal
  (session `2026-12-03_110624`).
- **Workbook v3.** Plain financial-model look (Calibri 10, no fills, blue = input). GT tab: energy
  left; per-lap burn = override if typed, else the mean of the last 4 green laps (1, 2, 3, then 4
  as they come), else a typed starting estimate; reserve; laps we can still run (rounded down);
  pit-by lap; time we can still run (laps × 4-lap green pace). "Stint" is labelled "since last pit
  stop". The BoP/MJ estimate (`PW.Energy`) and the "makes the finish" row are off the sheet.
- **Never use yellow laps for burn.** v3's first cut fell back to HH's all-laps average before the
  first green lap; under a caution start that's ~0.7%/lap vs ~2% green, so it showed 130 laps.
- **Derived `energy_lap` (add-in).** `JournalReader` turns HH's cumulative `energy_used_stint` into
  per-lap burn, held until that lap's time arrives so it carries the lap's own flag/in/out tag (HH
  writes energy before lap state). A drop in the total = new stint. Read with
  `PW.Stat(car,"energy_lap","mean",4,TRUE)`. Checked on Indy car 96: laps 1–5 yellow skipped, then
  1.80 → 2.05 → 2.10 → 2.15%. Tests: 61 green.
- Still to do for R1: the ±15% mileage table.

## Resolved 2026-12-02
- **One-click Pitwall icon + bare-minimum two-tab workbook (R0).** Tested end to end: icon → setup
  check → workbook opens → live cells fill from a real HH session journal (car 96: lap, pace,
  stint laps, EST energy).
- **`time_remaining` comes in two forms.** July journals carry clock text (`02:00:00`); the
  2026-12-02 session carries seconds (`21594`). The add-in passes both through as text; the
  workbook's clock formula handles both (no colon → seconds). The archived v1 prototype assumed
  seconds only.
- **`stint_lap` goes stale mid-stint.** HH's `InOutLapUIUpdateMessage.StintLapNumber` only updates
  on in/out laps (it read 1 while the car was 14 laps in). Laps this stint = `lap −
  stint_start_lap + 1`, the same rule the energy model uses.

## Resolved 2026-12-01
- **Why no energy in replays — confirmed at the data level.** Decoded all five local `.hhreplay`
  files (~700k messages; Detroit, WGI 2024/2026, Long Beach GTP, WGI MPC). Each is the raw
  timing feed only (`$A $COMP $G $H $J $F $L …` records): positions, laps, sectors, passings,
  flags — **no energy field for any car**. Position *is* present (`$G`), useful for requirement
  R2. The public/portal replays carry no energy; the user is sourcing recordings that do. The
  July `energy-probe.log` also shows the reader never located HH's scoreboard, so that lookup
  is part of the T7 test once such a recording exists.

## Resolved 2026-07-01
- **T5/T6 — real-HH end-to-end: DONE (critical path cleared).** Deployed plugin + add-in against a
  live replay; `PW.Diag` reports `LIVE` with a real journal path, per-car channels tick
  (`PW.Live("96","lap")`), and **session-wide channels flow too** (`PW.Live("*","time_remaining")`)
  — confirming `PaintControl` fires for our headless control, so the `RequiresPaint=true` question is
  settled. The pipe carries real HH data cell-for-cell.
- **Car-key gotcha documented.** Session-wide channels (`time_remaining`, `session_time`, `flag`) are
  keyed to `"*"`, not a car number, so `PW.Live("96","time_remaining")` returns `#N/A` by design. A
  misleading example (`PW.Live("96","time_remaining")`) in `Functions.cs` + `Pitwall.Addin/README.md`
  was corrected to show the per-car vs session-wide distinction.

## Resolved earlier this cycle (2026-06-30)
- **Energy, the honest reframe.** Confirmed at the rig that energy-in-MJ is **not in the IMSA replays at all** — not a code bug. The discovery dumps carry only `PowerMode` (deploy mode) + static fuel-strategy settings; `KilowattUIUpdateMessage` never fires and no `EnergyRemaining` field appears. Real MJ comes from HH decoding IMSA's **live** GTP telemetry, which the recorded/portal replays don't include. So `energy-probe.log` not appearing is expected: the new plugin isn't deployed yet (HH locks the DLL → close HH, run Pitwall Setup) **and** `energy.enabled=false`. Conclusion: the *measured* read (`EnergyReader`) can only be proven on a live/telemetry-bearing session (practice/warmup on race weekend, or a team recording made on a telemetry-connected rig).
- **`power_mode` bug fixed.** It was mapped to `KilowattUIUpdateMessage` (never fires) → captured nothing. Repointed to `LapUIUpdateMessage.PowerMode` (where `300` actually appears). Deploy mode now captures with **no telemetry needed**.
- **Competitor energy ESTIMATE built (new feature).** Since rivals' energy is *always* modelled (HH does the same), added an honest model: `Pitwall.Addin/EnergyModel.cs` (pure, clamped, tested) + worksheet fn **`PW.EnergyEst(car, energyPerLap, stintEnergy, [field])`** (`remaining`/`pct`/`used`/`laps`/`stintlap`). It reads real observed laps + the HH **stint anchor** (`StintUIUpdateMessage.StartingLap` → new `stint_start_lap` channel; `InOutLapUIUpdateMessage.StintLapNumber` → `stint_lap`), derives laps-this-stint, and the strategist supplies the BoP per-lap/per-stint MJ. Distinct fn name so a modelled number is never mistaken for telemetry. Journal stays raw (no model rows). 
- **Synthetic self-test.** `Simulate-Journal.ps1` now emits a realistic moving stint/energy sawtooth (`-EnergyPerLap`/`-StintEnergy`), so `PW.EnergyEst` (model) and `PW.Live("car","energy_remaining_mj")` (raw rows) can both be validated against a believable race with no HH. Proves the consumer pipe end-to-end.
- **Windowed analytics layer (`PW.Stat`) built.** The reader now keeps a **bounded, per-channel
  numeric history** (locked ring, `HistoryCap=256`/key, cleared on session roll / file truncation);
  a new pure `Series.cs` holds the reducers (`last/first/mean/median/min/max/range/std/var/slope/
  delta/count/sum`) with a 3-state result (Ok / InsufficientData→#N/A / UnknownStat→#VALUE!). One
  worksheet fn `PW.Stat(car, channel, stat, [window])` (World B); cross-car math (World A) composes
  in the sheet, e.g. rolling pace gap `=PW.Stat("96",…,"mean",5) - PW.Stat("12",…,"mean",5)`.
- **Pit-window forecasting (`PW.EnergyLaps` / `PW.PitBy`) built.** New pure `PitModel.cs` turns a
  car's MEASURED `energy_remaining_mj` + a burn rate into laps of runway and the lap to pit by
  (clamped, finite-guarded, partial lap floors down). Distinct from `PW.EnergyEst` (modelled rivals):
  this consumes a real remaining-MJ reading. `burnPerLap` is a parameter so it composes with a live
  rolling rate (`PW.Stat(...,"energy_consumed_last_lap_mj","mean",N)`) once telemetry provides it.
  Exercised end-to-end on the simulator's energy sawtooth (`energy_remaining_mj` rows confirmed in
  the journal; e.g. car 96 at lap 2 / 850 MJ / 25 MJ-per-lap → EnergyLaps 34, PitBy 36).
- **Energy provenance flag + best-available value built.** New pure `EnergySource.cs` resolver
  picks MEASURED (fresh real `energy_remaining_mj` telemetry) over ESTIMATED (model) over NONE, shared
  by `PW.Energy` (value) and `PW.EnergySource` (flag: `HH`/`EST`/`NONE`) so they always agree. The
  value replaces itself seamlessly when telemetry connects, and freshness-gating (`StaleAfterSeconds`)
  means a telemetry drop-out reverts to EST rather than freezing a stale reading. Simulator gained
  `-TelemetryAfter <sec>` to rehearse the swap in one run (verified: EST-only rows before the cutover,
  measured rows after).
- **Tests: 50 green** (was 45; +5 for `EnergySource`). `dotnet test src/windows/tests/Pitwall.Tests`.

## Resolved earlier (2026-06-29)
- **~~Deploy the plugin fix~~** — done. Deployed copy is current; `channels.json` leftover deleted.
- **~~T3 — channel discovery~~** — done. Ran discovery on a live MPC + WTC replay (`docs/reference/discovery-impc.log`, `docs/reference/discovery-iwtc.log`). Corrected `channels.jsonc`: `LapTime`→`Laptime`; `time_remaining` moved from `EstimatedTimeRemainingUIUpdateMessage` (no such field) to `SessionStatusUIUpdateMessage.TimeRemaining`; flag `FlagState`→`TrackStatus`. `lap`/`session_time` were already right.
- **~~T4b — session lifecycle~~** — answered & built. Confirmed at the rig: **HH reuses ONE plugin instance across sessions** (loaded a 2nd replay without restarting HH → same journal folder kept filling). So the session-roll seam is now **implemented**: the writer rolls a fresh journal folder + repoints `current.txt` on HH's `ResetUIUpdateMessage(ItemID="All")` — which fires when a new race loads, no HH restart needed. Guards: only rolls if the current session produced data (drops the load-time reset and duplicate resets → no empty folders, no split races); a failed roll keeps the current feed alive; unique folder name even on same-second rolls.

## Open questions still in the air
1. **~~T5 — end-to-end with REAL HH data~~** — **DONE 2026-07-01.** Live replay proved the corrected
   channels and `PaintControl`/`RequiresPaint` (session-wide rows appear in `journal.csv` and reach
   Excel). Still worth an explicit **session-roll** pass during a multi-race sitting: load a 2nd race
   without restarting HH and confirm a fresh journal folder appears and the add-in follows it via
   `current.txt` with no stale cars from race 1.
2. **~~RequiresPaint~~** — **settled.** `PaintControl` fires for our headless control:
   `time_remaining`/`session_time`/`flag` rows flow to `journal.csv` and `PW.Live("*",…)` ticks.
3. **PluginInfo.json `TargetVersionNumber="0.9"`** — confirm it matches the installed HH version.
4. **T7 — GT energy (phase 2)** — **two paths, split by what's actually knowable.**
   - *Estimate (rivals): DONE & testable today.* `PW.EnergyEst` + `EnergyModel` model competitor stint energy from observed laps + the HH stint anchor; validate now via the simulator's energy self-test. This is the path HH itself uses for rivals.
   - *Measured (own car): blocked on live telemetry.* `EnergyReader.cs` pulls real MJ from HH's live `DataScoreboard` (config-gated, OFF by default, diagnostic writes `energy-probe.log`). Proven impossible to test on the current replays — they carry **no** GTP energy telemetry (only `PowerMode`). Finish requires a **telemetry-bearing** session: enable HH telemetry reading (`Parameters.xml` `ReadFuelRemainingFromTelemetry` is the master gate, still `False`; the IMSA championship-config toggle is a separate dependent switch), set `energy.enabled=true`, run on a live/practice feed or a telemetry-connected recording, read `energy-probe.log`, map the property→channel. See plan T7.
5. **T8 — 8-hour soak** — stability/space over a full endurance race.
6. **Distribution to a bare end-user machine.** `dist\Pitwall` (or its zip) needs only the .NET 8+ Desktop Runtime; untested on a machine without it. The exe isn't code-signed, so SmartScreen may warn on first run.

_(Source control: work is on branch `pitwall-app`, not yet merged to `main`.)_

## Decisions locked this session
- Add-in must be the **64-bit** packed `.xll` on 64-bit Excel (wrong bitness = "format/extension mismatch" + `#NAME?`). Installer auto-picks.
- Satisfy ExcelDna's net6 requirement via **`DOTNET_ROLL_FORWARD=Major`**, NOT by installing EOL .NET 6 (user-confirmed). 
- Registration is done in the registry by the installer → **no manual add-in checkbox**, loads for all workbooks, per Windows user.
