# Bridge Development Plan — HH Timing ⇄ Excel

**Status:** Scaffolded. The `src/windows/` solution compiles in shape and is ready to be
finished against a real HH Timing install + Excel. This document is the worker's contract:
each task below can be picked up and completed independently, with explicit acceptance
criteria.

Companion docs: [`live-strategy-architecture.md`](live-strategy-architecture.md) (the system
spine) and [`analytics-engine.md`](analytics-engine.md) (the later analytics plane). This
plan covers **only the race-critical bridge** — producer plugin, journal, consumer add-in.

---

## 0. What you're building

```
HH Timing ──▶ [Plugin: 1 headless control] ──writes──▶ journal.csv ──reads──▶ [Add-in: RTD] ──▶ Excel cells
              maps messages -> channels                6 fixed columns,        =PW.Live(car,channel)
              via channels.json (no recompile)         append-only, plain CSV   degrades to blank
```

Two halves, joined only by a plain-text file. They never reference each other. You can build
and test each one alone.

---

## 1. Invariants (do not break these)

1. **The journal schema is frozen forever:** `seq, ts_utc, source, car, channel, value`.
   Growth happens by adding *rows with new channel names*, never by changing columns.
2. **What gets captured is config, not code** (`channels.json`). The common change — a new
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
  HHTiming.JournalPlugin/        # PRODUCER — net9.0-windows
    HHTiming.JournalPlugin.csproj   HH DLL refs (CopyLocal=false) + post-build deploy
    PluginInfo.json                 HH load manifest (EntryDll, TargetVersionNumber)
    JournalPluginEntry.cs           IHHTimingPlugin — returns one background control
    JournalWriter.cs                IUIUpdateControl — receives messages, maps, queues
    ChannelMap.cs                   loads channels.json; reads properties by name
    JournalAppender.cs              owns journal.csv: 1s flush, heartbeat, logs, discovery
    channels.json                   *** the editable capture map ***
  Pitwall.Addin/                 # CONSUMER — net8.0-windows (Excel-DNA)
    Pitwall.Addin.csproj            ExcelDna.AddIn package; x64
    Pitwall.Addin.dna               Excel-DNA descriptor (packed to .xll)
    AddIn.cs                        IExcelAddIn lifecycle
    JournalReader.cs                1s poll-tailer; latest value per (car,channel)
    Functions.cs                    PW.Live / PW.Status / PW.Age (RTD/push)
    Observables.cs                  IExcelObservable glue
```

Status legend in the tasks below: **[scaffolded]** = file exists, logic written, needs to be
compiled/verified against the real SDKs; **[confirm]** = depends on a fact only the rig knows;
**[todo]** = not yet written.

---

## 4. The journal contract (frozen)

`Documents\HH Timing\Journals\<yyyy-MM-dd_HHmmss>\journal.csv`

| Column | Meaning |
|---|---|
| `seq` | Monotonic integer per session. Gaps = lost rows (audit signal). |
| `ts_utc` | ISO-8601 UTC, e.g. `2026-06-23T18:30:01.1234567Z`. |
| `source` | `hh` \| `manual` \| `derived` \| `addin` \| `replay`. |
| `car` | Car number string (`"96"`), or `"*"` for session-wide (clock/flag). |
| `channel` | Channel name from `channels.json` (e.g. `lap`, `time_remaining`). |
| `value` | Raw value, comma/newline-stripped. |

Special rows: `channel=plugin_heartbeat` (every 5 s) drives the add-in's LIVE/STALE/OFFLINE
status. A pointer file `Journals\current.txt` names the active `journal.csv`.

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
- **Files:** `channels.json`.
- **Steps:** set `"discovery": true`; launch HH; play the IMSA `.hhreplay`; stop; open
  `discovery.log` in the journal folder. Find the real class + property names for: lap number,
  lap time, time remaining, session time, flag state. Correct the Phase-1 rows in
  `channels.json`; set `"discovery": false`.
- **Done when:** the Phase-1 `property` values match what `discovery.log` shows.

### T4 — Verify the journal **[scaffolded]**
- **Steps:** replay again; open `journal.csv` in Notepad/Excel mid-replay.
- **Done when:** rows appear for `lap`, `last_lap_s`, `time_remaining`, `session_time`, `flag`;
  `seq` increases with no gaps; `plugin_heartbeat` rows appear ~every 5 s; values match HH's
  on-screen numbers; `plugin-errors.log` is empty.

### T5 — Build & load the add-in **[scaffolded]**
- **Files:** `Pitwall.Addin/*`.
- **Steps:** `dotnet build -c Release`; confirm the packed `.xll` name under `bin\Release`
  (verify against your `ExcelDna.AddIn` version). Load it in Excel. In a blank sheet:
  `=PW.Status()`, `=PW.Live("*","time_remaining")`, `=PW.Live("96","lap")`.
- **Done when:** with a replay running, `PW.Status()` shows `LIVE` and the cells tick.

### T6 — End-to-end against a replay **[scaffolded]**
- **Steps:** plugin + add-in together; replay an IMSA session start to finish.
- **Done when:** Excel cells match HH lap-for-lap; stopping HH flips `PW.Status()` to `STALE`
  then `OFFLINE` and `IFERROR` blanks the live cells; restarting HH (new journal folder)
  repopulates automatically via `current.txt`.

### T7 — Phase 2: GT energy **[confirm]**
- **Files:** `channels.json`.
- **Steps:** replay a telemetry-on session with `"discovery": true`; find the energy message
  type + properties in `discovery.log`; fill the `TODO_EnergyMessage` rows; enable energy for
  car `96` first, verify, then (no code change — the plugin already logs all cars) confirm
  opponent energy rows appear for the field.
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

## 6. channels.json & the discovery workflow

`channels.json` is the only file you touch for routine changes.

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

Only Phase 1 is "build the thing." After that, growth is editing `channels.json`.

---

## 9. Reliability checklist (sign-off)

- [ ] Plugin loads on a clean HH launch with no dialog; survives an HH restart.
- [ ] Killing/blocking the journal file never crashes HH (`plugin-errors.log` proves graceful).
- [ ] 8 h replay: zero `seq` gaps; heartbeats continuous; flat resource use.
- [ ] Add-in: feed down → cells blank, `PW.Status()` = `OFFLINE`; reopen Excel → state restored.
- [ ] Add-in never modifies the workbook (diff a saved copy before/after a session).
- [ ] All values match HH's on-screen numbers.

---

## 10. Open items (resolved at the rig, not blocking)

1. Exact HH **property names** for the Phase-1 channels → T3 (discovery mode).
2. Exact HH **energy message type/properties** → T7 (discovery mode).
3. Any **extra interface members** HH added since the reference plugin → T2 (no-op them).
4. Plugin **API availability** in the team's license tier → assumed fine; confirm at first load.
5. The packed **`.xll` filename** produced by your `ExcelDna.AddIn` version → T5.
