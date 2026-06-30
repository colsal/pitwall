# Pitwall Bridge — Status & Handoff

_Living status doc. Last updated: 2026-06-30._
_Companion to `docs/bridge-development-plan.md` (the task tracker). Read this first when resuming._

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
- One-click installer (`tools\Install-Pitwall.cmd` / Desktop "Pitwall Setup") builds, installs the correct-bitness `.xll`, registers it, sets the runtime env var, deploys the plugin.

## Component status
| Piece | Path | State |
|---|---|---|
| Shared path resolver | `src/windows/Shared/BridgePaths.cs` | Done. `Documents\Pitwall\…`, cached once/process. Linked into both projects. |
| Plugin (producer) | `src/windows/HHTiming.JournalPlugin/` | Built & crash-safe. **Session-roll implemented** (fresh journal per race, no HH restart needed). Deployed copy is CURRENT (rebuilt 2026-06-29). |
| Channels config | `…/channels.jsonc` | Phase-1 property names **confirmed & corrected** against real discovery logs (3 of 5 guesses were wrong). |
| Add-in (consumer) | `src/windows/Pitwall.Addin/` | Done & live. `PW.Live/Status/Age/Diag`. Stale-clear on session change. |
| Journal housekeeping | `…/JournalHousekeeping.cs` | Done. Runs once at plugin startup on a background thread: prunes empty session folders, gzips finalized `journal.csv`→`.csv.gz` (~10x), caps to newest 60 sessions. Best-effort, never touches the live journal or blocks HH. |
| Installer | `src/windows/tools/Install-Pitwall.{ps1,cmd}` | Done. Bitness detect, stable-home copy, registry register, env var, winget runtime fallback, `-Uninstall`. |
| Test harness | `src/windows/tools/Simulate-Journal.ps1` | Done & verified. `-RollAfter`, `-NoHeartbeat`. |
| Unit tests | `src/windows/tests/Pitwall.Tests/` | 16 tests, all green. Links pure source (no HH/Excel deps). Run: `dotnet test src/windows/tests/Pitwall.Tests`. Covers ChannelMap parse/format, JournalReader CSV apply, housekeeping prune detection, energy value extraction. |

## Current machine state (this dev box)
- **Add-in installed:** `Documents\Pitwall\Addin\Pitwall.Addin.xll` (registered in Excel `OPEN`; auto-loads for all workbooks, no checkbox).
- **Env var:** `DOTNET_ROLL_FORWARD=Major` (User) — set. Required because ExcelDna is net6-based and this box has only .NET 3.1 + 10. See `Pitwall.Addin/README.md` "Runtime requirement" and memory `pitwall-runtime-rollforward`.
- **Deployed plugin:** `Documents\HH Timing\Plugins\JournalBridge\` — **current** (rebuilt 2026-06-29): has the `Assembly.Location` fix, the corrected `channels.jsonc`, and the session-roll seam. The stale `channels.json` leftover has been deleted.
- **Installed add-in is the uncompressed diagnostic build** (functionally identical); a normal shortcut run will refresh it to the standard compressed `.xll`.

## How to deploy / run
```
# Deploy the plugin fix (REQUIRED next — gets real HH data flowing):
#   1. Fully close HH Timing (it locks the loaded DLL).
#   2. Double-click "Pitwall Setup"  (or: Install-Pitwall.cmd)
#   3. Reopen HH; confirm NO new plugin-init-error.log and a journal folder appears.

# Test the add-in without HH:
powershell -ExecutionPolicy Bypass -File src\windows\tools\Simulate-Journal.ps1
#   then in Excel: =PW.Diag(), =PW.Status(), =IFERROR(PW.Live("96","lap"),"")

# Uninstall (removes registration + env var):
src\windows\tools\Install-Pitwall.cmd -Uninstall
```

## Resolved this session (2026-06-30)
- **Energy, the honest reframe.** Confirmed at the rig that energy-in-MJ is **not in the IMSA replays at all** — not a code bug. The discovery dumps carry only `PowerMode` (deploy mode) + static fuel-strategy settings; `KilowattUIUpdateMessage` never fires and no `EnergyRemaining` field appears. Real MJ comes from HH decoding IMSA's **live** GTP telemetry, which the recorded/portal replays don't include. So `energy-probe.log` not appearing is expected: the new plugin isn't deployed yet (HH locks the DLL → close HH, run Pitwall Setup) **and** `energy.enabled=false`. Conclusion: the *measured* read (`EnergyReader`) can only be proven on a live/telemetry-bearing session (practice/warmup on race weekend, or a team recording made on a telemetry-connected rig).
- **`power_mode` bug fixed.** It was mapped to `KilowattUIUpdateMessage` (never fires) → captured nothing. Repointed to `LapUIUpdateMessage.PowerMode` (where `300` actually appears). Deploy mode now captures with **no telemetry needed**.
- **Competitor energy ESTIMATE built (new feature).** Since rivals' energy is *always* modelled (HH does the same), added an honest model: `Pitwall.Addin/EnergyModel.cs` (pure, clamped, tested) + worksheet fn **`PW.EnergyEst(car, energyPerLap, stintEnergy, [field])`** (`remaining`/`pct`/`used`/`laps`/`stintlap`). It reads real observed laps + the HH **stint anchor** (`StintUIUpdateMessage.StartingLap` → new `stint_start_lap` channel; `InOutLapUIUpdateMessage.StintLapNumber` → `stint_lap`), derives laps-this-stint, and the strategist supplies the BoP per-lap/per-stint MJ. Distinct fn name so a modelled number is never mistaken for telemetry. Journal stays raw (no model rows). 
- **Synthetic self-test.** `Simulate-Journal.ps1` now emits a realistic moving stint/energy sawtooth (`-EnergyPerLap`/`-StintEnergy`), so `PW.EnergyEst` (model) and `PW.Live("car","energy_remaining_mj")` (raw rows) can both be validated against a believable race with no HH. Proves the consumer pipe end-to-end.
- **Tests: 24 green** (was 16; +8 for `EnergyModel`). `dotnet test src/windows/tests/Pitwall.Tests`.

## Resolved earlier (2026-06-29)
- **~~Deploy the plugin fix~~** — done. Deployed copy is current; `channels.json` leftover deleted.
- **~~T3 — channel discovery~~** — done. Ran discovery on a live MPC + WTC replay (`docs/discovery-impc.log`, `docs/discovery-iwtc.log`). Corrected `channels.jsonc`: `LapTime`→`Laptime`; `time_remaining` moved from `EstimatedTimeRemainingUIUpdateMessage` (no such field) to `SessionStatusUIUpdateMessage.TimeRemaining`; flag `FlagState`→`TrackStatus`. `lap`/`session_time` were already right.
- **~~T4b — session lifecycle~~** — answered & built. Confirmed at the rig: **HH reuses ONE plugin instance across sessions** (loaded a 2nd replay without restarting HH → same journal folder kept filling). So the session-roll seam is now **implemented**: the writer rolls a fresh journal folder + repoints `current.txt` on HH's `ResetUIUpdateMessage(ItemID="All")` — which fires when a new race loads, no HH restart needed. Guards: only rolls if the current session produced data (drops the load-time reset and duplicate resets → no empty folders, no split races); a failed roll keeps the current feed alive; unique folder name even on same-second rolls.

## Open questions still in the air
1. **T5 — end-to-end with REAL HH data** *(now the critical-path test)* — proven with the simulator only; not yet with live timing. One replay now validates three things at once: the corrected channels, `PaintControl`/`RequiresPaint` (see #2), and the session roll (load a 2nd race without restarting HH → confirm a new journal folder appears and the add-in follows it via `current.txt`, with no stale cars from race 1).
2. **RequiresPaint** *(folded into T5)* — plugin sets `RequiresPaint=true`; on the next replay confirm `PaintControl` actually fires for our headless control — i.e. `session_time`/`time_remaining`/`flag` rows appear in `journal.csv`. If lap rows appear but those don't, flip `RequiresPaint` to test.
3. **PluginInfo.json `TargetVersionNumber="0.9"`** — confirm it matches the installed HH version.
4. **T7 — GT energy (phase 2)** — **two paths, split by what's actually knowable.**
   - *Estimate (rivals): DONE & testable today.* `PW.EnergyEst` + `EnergyModel` model competitor stint energy from observed laps + the HH stint anchor; validate now via the simulator's energy self-test. This is the path HH itself uses for rivals.
   - *Measured (own car): blocked on live telemetry.* `EnergyReader.cs` pulls real MJ from HH's live `DataScoreboard` (config-gated, OFF by default, diagnostic writes `energy-probe.log`). Proven impossible to test on the current replays — they carry **no** GTP energy telemetry (only `PowerMode`). Finish requires a **telemetry-bearing** session: enable HH telemetry reading (`Parameters.xml` `ReadFuelRemainingFromTelemetry` is the master gate, still `False`; the IMSA championship-config toggle is a separate dependent switch), set `energy.enabled=true`, run on a live/practice feed or a telemetry-connected recording, read `energy-probe.log`, map the property→channel. See plan T7.
5. **T8 — 8-hour soak** — stability/space over a full endurance race.
6. **Distribution to a bare end-user machine** — the winget runtime-fallback path is untested on a machine with no .NET ≥6; a signed `.exe` wrapper is deferred (the `.cmd` + Desktop shortcut is the current "app").
7. **Source control** — all of this work is **uncommitted on `main`** (new: `Shared/`, `tools/`, `channels.jsonc`, discovery logs; many modified). Decide branch/commit before the next phase.

## Decisions locked this session
- Add-in must be the **64-bit** packed `.xll` on 64-bit Excel (wrong bitness = "format/extension mismatch" + `#NAME?`). Installer auto-picks.
- Satisfy ExcelDna's net6 requirement via **`DOTNET_ROLL_FORWARD=Major`**, NOT by installing EOL .NET 6 (user-confirmed). 
- Registration is done in the registry by the installer → **no manual add-in checkbox**, loads for all workbooks, per Windows user.
