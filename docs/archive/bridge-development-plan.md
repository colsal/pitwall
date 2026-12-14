# Bridge Development Plan — HH Timing ⇄ Excel

> 📦 **Archived (2026-12-13).** The bridge task list from mid-2026, almost all done. It's kept
> for the acceptance criteria and the reasoning. Paths and names here are from that time (e.g.
> `Documents\Pitwall`, now `%LOCALAPPDATA%\Pitwall`). What runs today: [`status.md`](../status.md).

**Status:** Proven end-to-end against real HH data (2026-07-01). Both projects compile against
the real HH SDK and ExcelDna; property names and session lifecycle are rig-confirmed (T2–T4b);
the add-in loads in Excel with `PW.*` live and ticking from a real journal (T4/T5/T6 done),
per-car and session-wide channels both. What remains is measured energy telemetry (T7, blocked
on a telemetry-bearing session) and the reliability soak (T8). This document is the worker's
contract: each task below can be picked up independently, with explicit acceptance criteria.

Companion docs: [doc map](README.md) · [`bridge-status.md`](bridge-status.md) (live snapshot &
next action) · [`live-strategy-architecture.md`](vision/live-strategy-architecture.md) (future spine) ·
[`analytics-engine.md`](vision/analytics-engine.md) (future analytics plane). This plan covers **only
the race-critical bridge** — producer plugin, journal, consumer add-in.

## Task state at a glance

| Task | State | Notes |
|---|---|---|
| T1 — Open & restore solution | ✅ Done | Both projects build. |
| T2 — Wire HH refs & interface | ✅ Done | Built against the real HH SDK; missing `IUIUpdateControl` members implemented. |
| T3 — Confirm property names (discovery) | ✅ Done | Channels confirmed/corrected against `discovery-{iwtc,impc}.log`. |
| T4 — Verify the journal | ✅ Done | Real-HH replay: `lap`/`last_lap_s`/`time_remaining`/`session_time`/`flag` rows appear; verified via T6. |
| T4b — Session lifecycle | ✅ Done | HH reuses one plugin instance → session-roll built on `ResetUIUpdateMessage`. |
| T5 — Build & load the add-in | ✅ Done | Loads in Excel; `PW.*` functions live; ticks against real HH. |
| **T6 — End-to-end vs real HH** | ✅ **Done (2026-07-01)** | Critical path cleared: plugin deployed, real journal filling, add-in ticking; per-car + session-wide (`PaintControl`) both confirmed. **`bridge-status.md` calls this "T5".** |
| T7 — GT energy | 🟡 Split | *Estimate (rivals):* ✅ done & testable (`PW.EnergyEst`). *Measured (own car):* 🔴 blocked on a telemetry-bearing session. |
| T8 — Reliability soak (8 h) | 🔴 Not started | Acceptance gate. |
| T9 — Later (manual fuel, code-sign, RaceDay) | ⬜ Out of MVP | Listed so it isn't forgotten. |

Legend: ✅ done · 🟡 partial · 🔴 not started (blocking) · ⬜ out of scope for now.

---

## 0. What you're building

```
HH Timing ──▶ [Plugin: 1 headless control] ──writes──▶ journal.csv ──reads──▶ [Add-in: RTD] ──▶ Excel cells
              maps messages -> channels                6 fixed columns,        =PW.Live(car,channel)
              via channels.jsonc (no recompile)         append-only, plain CSV   degrades to blank
```

Two halves, joined only by a plain-text file. They never reference each other. You can build
and test each one alone.

---

## 1. Invariants (do not break these)

1. **The journal schema is frozen forever:** `seq, ts_utc, source, car, channel, value`.
   Growth happens by adding *rows with new channel names*, never by changing columns.
2. **What gets captured is config, not code** (`channels.jsonc`). The common change — a new
   channel, a toggle, a property HH renamed — is a text edit + restart. No recompile.
3. **The plugin never throws into HH and never blocks it** (try/catch + background flush).
4. **The add-in never writes to the workbook.** Live cells are pure reads; `IFERROR` blanks
   them when the feed is down, and the workbook is the manual workbook it always was.
5. **No network, no database, no macros** anywhere on this path.

---

## 2. Prerequisites

- **Windows** (HH Timing and Excel are Windows-only — move the repo over).
- **Visual Studio 2022** (or `dotnet` CLI) with the **.NET 9 SDK** (plugin) and **.NET 8 SDK**
  (add-in).
- **HH Timing** installed, with a saved **`.hhreplay`** of an IMSA session for testing.
  Turn on **Auto Replay Export** on the team rig now so every session becomes a fixture.
- **Microsoft Excel** (desktop).
- For Phase 2: an IMSA replay recorded with **Enable Telemetry Reading** on (for GT energy).

---

## 3. Solution layout & file manifest

```
src/windows/
  Pitwall.sln
  Shared/
    BridgePaths.cs                  *** single source of truth for Documents\Pitwall\ paths ***
                                    linked into BOTH projects so they can't disagree
  HHTiming.JournalPlugin/        # PRODUCER — net9.0-windows
    HHTiming.JournalPlugin.csproj   HH DLL refs (CopyLocal=false) + post-build deploy
    PluginInfo.json                 HH load manifest (EntryDll, TargetVersionNumber)
    JournalPluginEntry.cs           IHHTimingPlugin — returns one background control
    JournalWriter.cs                IUIUpdateControl — receives messages, maps, queues
    ChannelMap.cs                   loads channels.jsonc; reads properties by name
    JournalAppender.cs              owns journal.csv: 1s flush, heartbeat, logs, discovery
    channels.jsonc                  *** the editable capture map ***
  Pitwall.Addin/                 # CONSUMER — net8.0-windows (Excel-DNA)
    Pitwall.Addin.csproj            ExcelDna.AddIn package; x64
    Pitwall.Addin.dna               Excel-DNA descriptor (packed to .xll)
    AddIn.cs                        IExcelAddIn lifecycle
    JournalReader.cs                1s poll-tailer; latest value per (car,channel)
    Functions.cs                    PW.Live / PW.Status / PW.Age (RTD/push)
    Observables.cs                  IExcelObservable glue
```

**Pitwall home (the standalone app's only footprint on the machine):**
```
Documents\Pitwall\
  config.json                       optional; { "journalRoot": "D:\\..." } to relocate journals
  Journals\
    current.txt                     pointer to the active journal.csv
    <yyyy-MM-dd_HHmmss>\journal.csv  one folder per HH launch
  plugin-init-error.log             only if the plugin failed to start
```
The plugin DLL itself still installs to `Documents\HH Timing\Plugins\JournalBridge` — that
location is dictated by HH (it scans there), and is the one path *not* under the Pitwall home.

Status legend in the tasks below: **[scaffolded]** = file exists, logic written, needs to be
compiled/verified against the real SDKs; **[confirm]** = depends on a fact only the rig knows;
**[todo]** = not yet written.

---

## 4. The journal contract (frozen)

`Documents\Pitwall\Journals\<yyyy-MM-dd_HHmmss>\journal.csv`

| Column | Meaning |
|---|---|
| `seq` | Monotonic integer per session. Gaps = lost rows (audit signal). |
| `ts_utc` | ISO-8601 UTC, e.g. `2026-06-23T18:30:01.1234567Z`. |
| `source` | `hh` \| `manual` \| `derived` \| `addin` \| `replay`. |
| `car` | Car number string (`"96"`), or `"*"` for session-wide (clock/flag). |
| `channel` | Channel name from `channels.jsonc` (e.g. `lap`, `time_remaining`). |
| `value` | Raw value, comma/newline-stripped. |

Special rows: `channel=plugin_heartbeat` (every 5 s) drives the add-in's LIVE/STALE/OFFLINE
status. A pointer file `Journals\current.txt` names the active `journal.csv`. Both halves
resolve all of these paths from the single linked `Shared/BridgePaths.cs`.

---

## 5. Tasks

### T1 — Open & restore the solution **[scaffolded]**
- **Files:** all of `src/windows/`.
- **Steps:** open `Pitwall.sln` in VS2022; restore NuGet (pulls `ExcelDna.AddIn`).
- **Done when:** both projects load; the add-in restores packages. (The plugin won't fully
  compile until T2 wires the HH DLLs.)

### T2 — Wire HH references & confirm the plugin interface **[confirm]**
- **Files:** `HHTiming.JournalPlugin.csproj`, `JournalPluginEntry.cs`, `JournalWriter.cs`.
- **Steps:**
  1. Confirm the five HH DLLs exist in your install dir; fix `HHTimingDir` / filenames if not.
  2. Set `PluginInfo.json` → `TargetVersionNumber` to your HH plugin-framework version.
  3. Build. If the compiler reports **extra `IHHTimingPlugin` or `IUIUpdateControl` members**
     (HH may have added some since the reference), implement each as a no-op
     (`return null;` / empty) — do not add behavior.
- **Done when:** `dotnet build -c Release` succeeds and the output lands in
  `Documents\HH Timing\Plugins\JournalBridge`, and HH lists the plugin on launch with no error.

### T3 — Confirm message/property names with discovery mode **[confirm]**
- **Files:** `channels.jsonc`.
- **Steps:** set `"discovery": true`; launch HH; play the IMSA `.hhreplay`; stop; open
  `discovery.log` in the journal folder. Find the real class + property names for: lap number,
  lap time, time remaining, session time, flag state. Correct the Phase-1 rows in
  `channels.jsonc`; set `"discovery": false`.
- **Done when:** the Phase-1 `property` values match what `discovery.log` shows.

### T4 — Verify the journal **[scaffolded]**
- **Steps:** replay again; open `journal.csv` in Notepad/Excel mid-replay.
- **Done when:** rows appear for `lap`, `last_lap_s`, `time_remaining`, `session_time`, `flag`;
  `seq` increases with no gaps; `plugin_heartbeat` rows appear ~every 5 s; values match HH's
  on-screen numbers; `plugin-errors.log` is empty.
- **While here, settle the session-lifecycle question (T4b below).**

### T4b — Session lifecycle: does a new race need a fresh journal? **[confirm]**
- **Why:** the plugin is constructed once when HH *loads* it, so today every session played
  in one HH instance appends to the same `journal.csv`. Within a session that's correct; across
  sessions, cars from the previous race keep stale values until they go OFFLINE.
- **Steps:** in discovery mode, note whether HH *reconstructs* the plugin between sessions
  (look for a second journal folder appearing) and which `SessionStatusUIUpdateMessage`
  property is the session id.
- **Then one of:**
  - If HH already reconstructs per session → nothing to do; you get a fresh folder for free.
  - If not → at the **SESSION-ROLL SEAM** marked in `JournalWriter.PaintControl`, detect a
    change of that session-id property and start a new journal folder
    (`BridgePaths.NewSessionFolder()`) + rewrite `current.txt`. (Deliberately not built yet —
    building it blind would be guesswork.)
- **Done when:** starting a second session in the same HH instance produces a clean journal
  with no stale carryover, and the add-in follows it via `current.txt`.

### T5 — Build & load the add-in **[scaffolded]**
- **Files:** `Pitwall.Addin/*`.
- **Steps:** `dotnet build -c Release`; confirm the packed `.xll` name under `bin\Release`
  (verify against your `ExcelDna.AddIn` version). Load it in Excel. In a blank sheet:
  `=PW.Status()`, `=PW.Live("*","time_remaining")`, `=PW.Live("96","lap")`.
- **Done when:** with a replay running, `PW.Status()` shows `LIVE` and the cells tick.

### T6 — End-to-end against a replay **[✅ done 2026-07-01]**
- **Steps:** plugin + add-in together; replay an IMSA session start to finish.
- **Done when:** Excel cells match HH lap-for-lap; stopping HH flips `PW.Status()` to `STALE`
  then `OFFLINE` and `IFERROR` blanks the live cells; restarting HH (new journal folder)
  repopulates automatically via `current.txt`.
- **Result:** `PW.Diag` reported `LIVE` with a real journal path; per-car channels
  (`PW.Live("96","lap")`) and session-wide channels (`PW.Live("*","time_remaining")`) both ticked
  — the latter confirming `PaintControl`/`RequiresPaint` works for our headless control. Note the
  car-key rule: session-wide channels are keyed `"*"`, not a car number (a stale example that used
  `PW.Live("96","time_remaining")` was corrected in `Functions.cs` + `Pitwall.Addin/README.md`).
  Still worth an explicit multi-race session-roll observation during T8.

### T7 — Phase 2: GT energy **[confirm — re-scoped 2026-06-29]**
- **Key finding (metadata audit of the HH SDK):** GTP hybrid energy is **NOT broadcast as an
  `IUIUpdateMessage`**, so it can never arrive at `ReceiveUIUpdateMessage` and **no
  `channels.jsonc` edit alone can capture it** (the original `TODO_EnergyMessage` premise was
  wrong — there is no energy UI message). What exists:
  - `KilowattUIUpdateMessage` *is* broadcast but carries only `PowerMode` (int) + `SessionTime` — no MJ.
  - The real energy values (`EnergyRemaining`, `EnergyConsumedLastLap`, `EnergyRemainingEndOfLap`,
    `EnergyRefillTime`, `MaxEnergy`) live on **`HHTiming.Desktop.UIScoreboardDataContainer` /
    `CarScoreboardDataContainer`** (HH's own scoreboard model, per car via `CarScoreboardList`),
    fed from `HHTiming.Core.CS.…GtpTelemetryMessage.EnergyRemaining`. None implement `IUIUpdateMessage`.
- **Infrastructure BUILT (2026-06-29):** `EnergyReader.cs` pulls energy off HH's live
  `DataScoreboard` by in-process reflection over static roots (no supported plugin API exists,
  and there's no static singleton — confirmed by SDK audit). It is config-gated (`"energy"` block
  in `channels.jsonc`), **OFF by default**, runs its one expensive scan on a background thread,
  and in `diagnostic` mode writes `energy-probe.log` next to `journal.csv` describing exactly
  what it can read per car (so we learn how to extract MJ from `TimeDataType` rather than guess).
  `PowerMode` (hybrid deploy mode) is *already* captured today via `KilowattUIUpdateMessage`.
- **Telemetry is currently OFF on the dev box** — `AppData\Local\HH Timing\Parameters.xml` has
  `<ReadFuelRemainingFromTelemetry>False</ReadFuelRemainingFromTelemetry>`. Energy only flows when
  HH's telemetry reading is enabled AND the feed/replay actually carries the IMSA hybrid channel.
- **Rig steps to finish energy:**
  1. Enable telemetry reading in HH (options / the `ReadFuelRemainingFromTelemetry`-style setting;
     also the scoreboard's *Show Deploy and Regen Values* appearance toggle so HH itself shows it).
     The replay must have been recorded with telemetry present.
  2. Set `energy.enabled=true` (diagnostic already true), replay, read `energy-probe.log`. It tells
     us the live object, the real per-car property names, and how the value is wrapped.
  3. Adjust the `energy.channels` map (property→channel) per the log; confirm `PW.Live` tracks HH.
- **Done when:** `PW.Live("96","energy_remaining_mj")` tracks HH; opponent cars populate too.

### T8 — Reliability soak (acceptance gate) **[scaffolded]**
- **Steps:** run an 8 h replay; mid-run kill & restart HH; kill & restart Excel; lock the
  journal file briefly (open it exclusively) and release.
- **Done when:** no `seq` gaps across the run; Excel recovers on reopen (full re-read);
  `plugin-errors.log` stays empty or shows only the injected lock, recovered; CPU/memory flat.

### T9 — Later (out of MVP, listed so it isn't forgotten) **[todo]**
- **GS manual fuel capture:** add an application-level `SheetChange` hook in the add-in on a
  whitelisted named range → append `source=manual` rows. The only write path *into* the
  journal from Excel; still never writes *to* the workbook.
- **Code-sign** the `.xll` (and plugin) to kill SmartScreen/AV prompts for the operator.
- **RaceDay** (separate app) registers the `.xll`, creates the journal folder, shows lights.

---

## 6. channels.jsonc & the discovery workflow

`channels.jsonc` is the only file you touch for routine changes.

```jsonc
{ "type": "LapUIUpdateMessage", "property": "LapNumber", "channel": "lap", "enabled": true }
```
- **Add a channel:** add a row. **Toggle one off:** `"enabled": false`. **HH renamed a field:**
  fix `property` (or `type`). All three: edit + restart HH. No build.
- **Find the right names:** flip `"discovery": true`, replay, read `discovery.log`
  (`type \t property \t propertyType \t sampleValue`), paste the real names, flip back.

This is the whole answer to "HH sometimes renames things" and to the open energy-channel
question — both become a few-minute config task, never a code investigation.

---

## 7. Build / install / test runbook

```bat
:: Plugin (producer)
cd src\windows
dotnet build HHTiming.JournalPlugin -c Release -p:HHTimingDir="C:\Program Files\HH Development\HH Timing"
:: -> auto-copied to Documents\HH Timing\Plugins\JournalBridge ; launch HH to load

:: Add-in (consumer)
dotnet build Pitwall.Addin -c Release
:: -> packed .xll under Pitwall.Addin\bin\Release ; load via Excel Add-ins dialog

:: Test loop (no live cars needed)
:: 1. Launch HH, open the .hhreplay, press play
:: 2. Watch journal.csv fill ; watch Excel cells tick
```

---

## 8. Phased rollout

| Phase | Channels | What it proves |
|---|---|---|
| 1 | `lap`, `last_lap_s`, `time_remaining`, `session_time`, `flag` | The pipe works end-to-end on a replay |
| 2 | GT energy for car `96` | Discovery finds the telemetry message; one config edit |
| 3 | GT energy for the whole field | Already logged for all cars; just enable |
| 4 (later) | GS manual fuel | The one Excel→journal write path (T9) |
| 5 (later) | analytics plane reads the journal | Unchanged contract; separate workstream |

Only Phase 1 is "build the thing." After that, growth is editing `channels.jsonc`.

---

## 9. Reliability checklist (sign-off)

- [ ] Plugin loads on a clean HH launch with no dialog; survives an HH restart.
- [ ] Killing/blocking the journal file never crashes HH (`plugin-errors.log` proves graceful).
- [ ] 8 h replay: zero `seq` gaps; heartbeats continuous; flat resource use.
- [ ] Add-in: feed down → cells blank, `PW.Status()` = `OFFLINE`; reopen Excel → state restored.
- [ ] Add-in never modifies the workbook (diff a saved copy before/after a session).
- [ ] All values match HH's on-screen numbers.

---

## 10. Open items

**Resolved (no longer blocking):**
- ~~Extra interface members HH added → T2.~~ **Done:** built against the real SDK; the three
  missing `IUIUpdateControl` members (`GetDatabaseRequests`, `RunsInUIThread`, `RequiresPaint`)
  are implemented and `IHHTimingContext` lives in `HHTiming.DAL`.
- ~~Packed `.xll` filename → T5.~~ **Done:** `Pitwall.Addin-packed.xll` /
  `Pitwall.Addin64-packed.xll` under `bin\Release\net8.0-windows\publish\`.

**Resolved at the rig (2026-06-29 discovery run — see `docs/discovery-{impc,iwtc}.log`):**
- ~~Exact HH **property names** for the Phase-1 channels → T3.~~ **Done.** Confirmed/corrected
  in `channels.jsonc`: `last_lap_s` is `LapUIUpdateMessage.Laptime` (not `LapTime`);
  `time_remaining`/`session_time`/`flag` all live on `SessionStatusUIUpdateMessage`
  (`TimeRemaining`, `SessionTime`, `TrackStatus` — there is no `FlagState`, and
  `EstimatedTimeRemainingUIUpdateMessage` has no `TimeRemaining`); `lap` is `LapNumber`.
- ~~Whether HH **reconstructs the plugin per session** → T4b.~~ **Done: it does NOT.** One
  plugin instance is reused across sessions in an HH run. Session roll is now implemented on
  the `ResetUIUpdateMessage(ItemID="All")` signal (fires on new-session load, no HH restart) —
  see `JournalWriter.RollSession`. The `SessionID` Guid was all-zeros in the captured message,
  so it is NOT used as the trigger (documented fallback only).

**Still resolved only at the rig:**
1. Exact HH **energy message type/properties** → T7 (needs a telemetry-ON replay; nothing
   energy-related appeared in the two discovery logs).
2. Whether `RequiresPaint = true` behaves with a headless control (it's how the session
   clock/flag arrive) → confirm `session_time`/`flag` rows appear; flip to `false` to test → T4.
3. Plugin **API availability** in the team's license tier → assumed fine; confirm at first load.
4. `PluginInfo.json` → **`TargetVersionNumber`** must match the installed HH plugin-framework
   version (currently `"0.9"`) → T2.

## 11. Configuration & portability

- **Paths are centralised** in `Shared/BridgePaths.cs` (linked into both projects). Change a
  path once, both halves agree.
- **`Documents\Pitwall\config.json`** is optional. Today it understands one key,
  `journalRoot`, to relocate journals (e.g. to a fast/clean drive). Absent = sensible
  defaults. Any read/parse failure falls back to defaults — config can never break the bridge.
  It's read **once per process** (like `channels.jsonc`: edit, then restart).
- **Build note:** close HH before rebuilding the plugin — a running HH locks the loaded DLL
  and the post-build copy fails (`MSB3021`, *locked by "HH Timing"*). Not a compile error.
