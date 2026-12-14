# Test plan — what still has to be proven

_Started 2026-12-02, updated 2026-12-13. A backlog, not a schedule: **nothing here is built or
run yet** unless marked ✅. Each item says what could go wrong, why it matters on race day, and how we'd prove it.
Severity: 🔴 could lose us a race decision or the whole feed · 🟠 wrong or confusing numbers ·
🟡 inconvenience._

Already in place:
- 130 C# unit tests on the pure logic: journal reading, the maths, every setup step against
  fakes (`dotnet test src/windows/tests/Pitwall.Tests`).
- 35 Python tests, including the workbook calculated with the add-in stubbed (`uv run pytest`).
- The journal simulator (`src/windows/tools/Simulate-Journal.ps1`).
- ✅ Manual end-to-end runs against real HH sessions: 2026-12-02, and 2026-12-13 on a fresh
  Windows 11 PC with the Indy replay, energy included. The 2026-12-13 run also covered install,
  upgrade from `Documents\Pitwall`, and one replay load giving exactly one journal.

---

## 1. Test tooling to build first

| # | What | Proves |
|---|---|---|
| T-1 | **One-command end-to-end test**: start the simulator, open `Pitwall.xlsx` in Excel with the add-in, check every cell has a sensible value, print pass/fail, close. | The whole chain works after any change. Run before every race weekend. |
| T-2 | **Real-race regression test**: a trimmed real journal (e.g. WGI 2026, car 96) committed as a test file, with expected answers (lap 171 → 14 laps since last stop, stop history, energy estimate). | Calculations stay right as code changes. |
| T-3 | **HH update check**: after every HH update, re-run discovery and diff field names against `docs/reference/discovery-*.log`. | A renamed/missing HH field is caught before a race, not during. |
| T-4 | **Version stamps + pre-race health check**: add-in, plugin and workbook carry versions; the launcher warns on mismatch, on expected channels missing, and on another add-in having loaded a different .NET. | Silent mismatches become visible. |
| T-5 | **Clean-machine test** in a VM or spare laptop: Windows 11, 32-bit Excel, **no .NET at all** (Pitwall must offer the .NET 10 install, then work), no HH project yet, then a new HH project (does the telemetry option get added on the next launch?). The dev PC is Windows 11 Home, which has no Windows Sandbox, so use a VM or a spare laptop. | It installs and runs somewhere that isn't the dev box. |
| T-6 | **8-hour soak** (bridge task T8): a full endurance replay at real speed. | Memory, CPU, file size and Excel responsiveness hold for a whole race. |

## 2. Race-day failure modes that need confirming

### The computer itself
- 🔴 **Laptop sleeps, screen locks or Windows Update reboots mid-race.** Everything stops. Test: the
  pre-race check warns if sleep is on, power is on battery, or an update reboot is pending.
- 🔴 **Disk full / journal can't be written.** An 8-hour race of all cars must fit, plus 60 kept
  sessions. Test: measure journal size per hour in the soak; fail loudly on write errors.
- 🟠 **Antivirus locks the journal while it's being written.** Journals moved out of Documents
  (OneDrive) into `%LOCALAPPDATA%\Pitwall` on 2026-12-13, but the HH plugin still lives in
  `Documents\HH Timing`. Test: run with OneDrive sync and an antivirus on; confirm no write
  failures or lag.
- 🟠 **Company-managed PC** blocks unsigned add-ins, PowerShell scripts or `-ExecutionPolicy Bypass`.
  Test on a locked-down machine; consider code-signing the `.xll` and scripts.
- 🟡 **Regional settings** (decimal comma, other date/time formats) break `TEXT()` formats or number
  parsing. Test under a non-US locale.
- 🟡 **Clock / time zone / daylight saving.** Journal uses UTC; check nothing mixes UTC with local.

### Excel
- 🔴 **Another add-in already loaded a different .NET version.** Excel can run only one modern .NET
  per process. Ours asks for .NET 8 or newer (`Pitwall.Addin.dna`); if another add-in loads .NET 6
  first, ours fails with `#NAME?` everywhere. The same failure, from .NET 6 being picked by
  default, was found and fixed on 2026-12-13 ([D20](decisions.md)). Test with a .NET 6 Excel-DNA
  add-in loaded first.
- 🔴 **Excel in manual calculation mode**, or the add-in moved to "Disabled Items" after a crash:
  cells silently stop updating. Test: the workbook/launcher detects both and says so.
- 🟠 **Strategist overwrites a formula cell** by accident. Test: sheet protection on formula cells,
  inputs left unlocked.
- 🟠 **Excel slows down** with the full rival table (~40 cars × many live cells updating every
  second). Test: full-field replay, measure recalculation time and UI lag.
- 🟠 **Two Excel windows / the workbook opened twice**, or opened from the Archive folder by mistake.
- 🟡 **AutoSave / AutoRecover / Protected View** prompts interrupting a race.
- 🟡 Excel versions 2016 / 2019 / 2021 / 365, 32- and 64-bit.

### HH Timing and the feed
- 🔴 **HH update renames a field or changes the plugin interface.** Plugin stays harmless but data
  silently stops. Covered by T-3 and the health check (T-4).
- 🔴 **HH crashes or is restarted mid-race.** A new journal folder starts; confirm the add-in follows
  it and rebuilds history (HH re-sends the full session on load: 8,335 lap rows arrived in ~1 s on
  2026-12-02), so rolling averages and stint counts come back correct.
- 🔴 **A red flag or session restart fires HH's reset message mid-race**, which is our trigger to start
  a new journal. Could split one race into two journals and drop history. Test with a red-flagged
  race replay.
- 🔴 **Timing feed drops (network) at the track.** FEED must go STALE/OFFLINE and values blank or be
  clearly marked old, never show frozen numbers as live. Test by cutting the network during a live
  session.
- 🟠 **Live vs replay differences.** Everything so far is proven on replays. Confirm the same
  channels, units and timing arrive from a live session (practice/warmup).
- 🟠 **Field format changes.** Already seen: `time_remaining` arrives as seconds in one session and
  `hh:mm:ss` text in another. Test every channel's format across several races and series.
- 🟠 **HH's `stint_lap` goes stale mid-stint** (only updates on in/out laps). We use
  `lap − stint_start_lap + 1`; confirm against more races, including drive-throughs, penalties and
  stops under yellow, which also start a new HH stint.
- 🟠 **Car-number edge cases**: `01` vs `1` (different cars), the same number in two classes, a car
  number changed mid-season.

### The numbers
- ✅ **Energy units.** HH gives % of tank per stint (start, used, averages), resetting at each
  stop. The raw telemetry is % of tank at 0.1% resolution. Confirmed on the Indy replay,
  2026-12-13. Still to confirm: the same on a live session.
- 🔴 **Yellow laps polluting the average.** Requirement: green-flag laps only. Confirm the flag lines
  up with the right lap (flag changes mid-lap; pit laps; restarts).
- 🟠 **Estimate vs telemetry swap.** When real energy appears or drops out, the value and its HH/EST
  label must switch together and never show a stale reading as current. Unit-tested; prove live.
- 🟠 **Rounding.** Full laps always rounded down; time = those laps × lap time. Check boundaries
  (exactly 10.0 laps, 0 laps, negative fuel, missing lap time).
- 🟠 **Race end / overtime.** Timed race finishing mid-lap, last lap after the clock hits zero,
  `time_remaining` = 1 at the flag.
- 🟡 **BoP / settings changed between events but not in the workbook.** Show the event the settings
  were last set for.

### Installing and updating
- 🟠 **New version while the workbook is open** (Setup can't archive it). Currently prints a message;
  test the strategist actually notices.
- 🟠 **Rollback**: a bad new version the night before a race. Keep the previous installer and
  workbook; test going back.
- 🟡 Uninstall (Settings > Apps, or `Pitwall.exe --uninstall`) leaves the machine clean: Excel
  registration, shortcuts, the Apps entry, the HH plugin and the program folder go, while the
  workbook and journals stay. Unit-tested; prove on a real PC.
- 🟠 **The HH telemetry option** is added only while HH is closed. Check that an engineer who
  always has HH open still gets it, or at least sees the warning.
