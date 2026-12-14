# Status

_Where Pitwall stands and what's next. Updated 2026-12-13. Keep it short: history lives in git
(`git log`), reasons in [decisions.md](decisions.md). The longer-term vision is in
[archive/](archive/) until a roadmap is agreed._

## In one paragraph

Pitwall gives a race strategist live numbers in Excel. HH Timing, the team's timing app, runs a
small Pitwall plugin that writes every lap, flag and energy reading to a journal file. An Excel
add-in reads that file and feeds `PW.*` functions in a generated two-tab workbook (GT and GS).
`Pitwall.exe` installs and repairs all of it from one double-click. Separately, a Python side
mirrors IMSA's historical results into tidy CSVs, with an HTTP API and a Streamlit dashboard.

## What works today

Verified on 2026-12-13 on a fresh Windows 11 PC against the Indianapolis 2026 replay:

- **Install and upgrade:** double-clicking `Pitwall.exe` installs everything per user, opens the
  workbook, and upgrades an older install, moving `Documents\Pitwall` into AppData. Pitwall is
  listed in Settings > Apps.
- **Live chain:** HH → plugin → journal → add-in → workbook, with energy. The GT tab showed car
  96 at 94.5% energy, 1.80% a lap, 52 laps of runway and pit by lap 58, with no environment
  variables involved.
- **Workbook** (requirements R0–R2, plus R3, R5 and R6 built on assumptions):
  - GT tab, one race screen that fits half a 1920-pixel screen
    (`src/pitwall_workbook/race.py`). Each block answers one question, answer first:
    - tiles for time left, the flag (coloured), laps to go, min stops, class position and lap
      (frozen at the top); every number is an energy limit, not a strategy
    - "Energy": range (laps left on this tank · to lap N · time), an energy bar, burn
      (override → green average over the typed number of laps → estimate), green pace,
      full-tank range
    - "Min-stop window": one line ("Laps 52–74 · opens in 6 laps" / "Open now · last lap 74" /
      "Finishes on this tank"), then fuel to add now in % and MJ, fuel time, time lost
      (drive-through loss + fuel time) and burn per lap under FCY (measured)
    - "Energy change": energy Δ per lap from −15% (save) to +15%, with laps, max lap, time and
      min stops per row
    - "If FCY now" / "FCY in progress" (by the flag): 1–6 FCY laps, then green laps, max lap
      and run time
    - the inputs (light-blue boxes); tank energy and refuel rate blank until the 2027 BoP
    - "Rivals in class": one row per class place, our car bold in its own place; energy left,
      max lap with its ±15% range, the time it can still run, the energy Δ for one more lap
      (orange at 3% or less), and a 28-lap window strip (key on the heading line)
  - Almost no help text on the sheet: [`gt-tab.md`](gt-tab.md) explains each block. A
      start under yellow (no green lap yet) shows a yellow line asking for a starting burn
      and pace; rivals use ours until they have green laps.
  - Checked in Excel on 2026-12-13 against the recorded Indy journal, replayed live, with
    the window snapped to half the screen.
  - Strategy tab (R8, on `dev/strategy-tools`): stop cost (measured, ours then class), the
    position we rejoin in if we box now, FCY odds over the next 30 minutes and over our
    stop window from a model fitted on IMSA history ([strategy-tools.md](strategy-tools.md),
    [fcy-model.md](fcy-model.md)), the skip-tires call, driver time. Not yet seen by the
    strategist or run against a live HH session.
  - GS tab: still the older single-column layout, with fuel typed by hand (no GS fuel
    telemetry).
- **Tests:** 160 C# unit tests (`dotnet test src/windows/tests/Pitwall.Tests`, ~2 s) and the
  Python tests (`uv run pytest`; the workbook ones compile the sheet once per run, ~50 s), both
  in CI.

## Parts

| Part | Where | State |
|---|---|---|
| HH plugin (writes the journal) | `src/windows/HHTiming.JournalPlugin/` | Working. Channels in `channels.jsonc`. |
| Excel add-in (`PW.*` functions) | `src/windows/Pitwall.Addin/` | Working. See [api.md](api.md). |
| Launcher / installer (`Pitwall.exe`) | `src/windows/Pitwall.App/` | Working. Self-contained; installs .NET if needed. |
| Workbook generator | `src/pitwall_workbook/` → `src/workbook/Pitwall.xlsx` | R0–R2 built |
| Historical scraper + aggregator | `src/imsa_scraper/` | Working |
| HTTP API + dashboard | `src/imsa_api/`, `src/app/` | Working |

## Next, in order

1. **Merge the open branches into `main`:** `app-appdata-install` (the app changes above) and
   `docs-overhaul` (this doc set).
2. **Show the strategist the new GT race screen** and settle the open questions (R3–R6 in
   [requirements](requirements.md)), then give GS the same layout.
3. **Clean-PC test** ([test-plan](test-plan.md) T-5). Install on a PC with no .NET, including
   the .NET download and the HH telemetry option on a project HH just created.
4. **Laps to go from the overall leader:** the flag falls when the overall leader crosses after
   time expires, and we finish on our next crossing. Today it's time left ÷ our pace, ±1.
5. **8-hour soak** (T-6): a full endurance replay at real speed.
6. **A live session**, not a replay: practice or warm-up on a race weekend.

## Known issues and loose ends

- **Older MJ-based energy code is still in the add-in and plugin:** `PW.Energy`,
  `PW.EnergySource`, `PW.EnergyEst`, `PW.EnergyLaps`, `PW.PitBy`, and the plugin's
  `EnergyReader` (off in `channels.jsonc`). It was written in mid-2026 before we knew HH gives
  energy as % of tank per stint. The workbook doesn't use any of it. Decide whether to remove it
  or rework it to %.
- **Every rebuild changes the add-in and plugin files,** so `Pitwall.exe` reinstalls them even
  when the code didn't change. That's harmless, but `--check` then always shows something to do
  on a dev PC.
- **`Install-Pitwall.ps1` (the dev install script) still installs .NET 8 through winget.**
  That's out of date: `Pitwall.exe` now offers .NET 10 itself, and the .NET SDK a developer
  needs already includes a runtime. Remove that step from the script.
- **Not code-signed.** Windows SmartScreen may warn on the first run of `Pitwall.exe`.
- **No offline .NET install.** If a laptop has no .NET and no internet, setup stops and asks for
  internet. Bundling Microsoft's installer would add about 60 MB.
- **First rows of a replay load can be junk.** For example, `class` briefly read `%^&*&^%`. See
  [hh-timing.md](hh-timing.md#gotchas).

## Picking this up

```powershell
# build the app folder and install it on this PC (close HH and Excel first)
src\windows\tools\Install-Pitwall.cmd
# or just: build, then run dist\Pitwall\Pitwall.exe
powershell -ExecutionPolicy Bypass -File src\windows\tools\Build-Pitwall.ps1
dist\Pitwall\Pitwall.exe --check      # what setup would change; changes nothing

# drive Excel without HH: a fake race journal
powershell -ExecutionPolicy Bypass -File src\windows\tools\Simulate-Journal.ps1
```

For a real feed, load the Indy replay in HH ([hh-timing.md](hh-timing.md#loading-a-replay)).
Then in Excel, `=PW.Status()` should read LIVE and `=PW.Diag()` names the journal being read.
Journals are in `%LOCALAPPDATA%\Pitwall\Journals\<session>\journal.csv`. The launcher log is
`%LOCALAPPDATA%\Pitwall\launcher.log`.
