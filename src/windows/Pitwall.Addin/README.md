# Pitwall.Addin

The **consumer** half of the bridge. An Excel-DNA add-in that reads `journal.csv` and
pushes live values into Excel cells. **Read-only** - it never writes to the workbook.

## Files
| File | Role |
|---|---|
| `Pitwall.Addin.dna` | Excel-DNA descriptor; packed into a single `.xll`. |
| `AddIn.cs` | `IExcelAddIn` lifecycle. Starts/stops the reader. |
| `JournalReader.cs` | Background 1 s poll-tailer; latest value per `(car, channel)`; heartbeat age. |
| `Functions.cs` | The `PW.*` worksheet functions (RTD/push). |
| `Observables.cs` | Small `IExcelObservable` glue that feeds cells. |

## Worksheet functions
```
=IFERROR(PW.Live("96","lap"),"")               ' per-car spot value, blanks if feed is down
=IFERROR(PW.Live("*","time_remaining"),"")     ' session-wide value (see car-key note)
=IFERROR(PW.Stat("96","last_lap_s","mean",5),"")   ' windowed statistic (rolling 5-lap pace)
=PW.Status()                                   ' "LIVE" / "STALE" / "OFFLINE"
=PW.Age()                                      ' seconds since last update
=PW.Diag()                                     ' one-cell self-check (version | status | journal path)
```
**`PW.Stat(car, channel, stat, [window])`** is the windowed-analytics primitive. `stat` is one
of `last first mean median min max range std var slope delta count sum`; `window` = number of
most-recent samples (blank = all retained, capped per channel). It reads a bounded per-channel
history the reader keeps for **numeric** channels only (flags/clock strings never accumulate).
Cross-car analytics (World A) compose in the sheet, and degrade correctly if either side is missing:
```
=IFERROR(PW.Stat("96","last_lap_s","mean",5) - PW.Stat("12","last_lap_s","mean",5), "")  ' rolling pace gap
=IFERROR(PW.Stat("96","last_lap_s","slope",8), "")   ' degradation trend  (+ = slowing)
=IFERROR(PW.Stat("96","last_lap_s","std",10),  "")   ' pace consistency
```
Blanks (`#N/A`) when offline or the window is too short; returns `#VALUE!` for an unknown `stat`
name (a typo), so a mistyped statistic surfaces instead of silently blanking.

### Energy & pit window
Two energy pictures, kept deliberately distinct:
- **Measured** (own car via telemetry, or the simulator in a dry run): the raw
  `energy_remaining_mj` channel, read live with `PW.Live("96","energy_remaining_mj")`.
- **Modelled** (rivals, no telemetry): `PW.EnergyEst` estimates stint energy from lap counts.

**Best-available, with a provenance flag.** `PW.Energy` shows real HH telemetry when it's flowing
and the estimate otherwise, switching seamlessly the moment telemetry connects; `PW.EnergySource`
is the badge that says which you're looking at. Both share one resolver, so they always agree:
```
=IFERROR(PW.Energy("96", $B$1, $B$2), "")        ' MJ left  (B1=MJ/lap, B2=MJ/stint); field "pct" too
=IFERROR(PW.EnergySource("96"), "")              ' "HH" (telemetry) | "EST" (estimate) | "NONE"
```
"HH" means a *fresh* `energy_remaining_mj` reading exists (present **and** recent) - if telemetry
drops out, the flag reverts to "EST" and the value falls back to the model rather than freezing.
Use `PW.EnergyEst` when you always want the model (a rival); use `PW.Energy` for "the real thing if
we have it". Rehearse the swap with the simulator's `-TelemetryAfter` switch.

From *measured* energy, forecast the pit window:
```
=IFERROR(PW.EnergyLaps("96", $B$1), "")        ' laps of running left  (B1 = MJ per lap)
=IFERROR(PW.PitBy("96", $B$1), "")             ' the lap the car must pit by (e.g. 47)
=IFERROR(PW.PitBy("96", $B$1, 40), "")         ' keep 40 MJ in reserve
```
`burnPerLap` can be a live figure, not just a BoP constant — feed it a rolling per-lap rate once
telemetry provides consumption: `PW.EnergyLaps("96", PW.Stat("96","energy_consumed_last_lap_mj","mean",5))`.
`PW.PitBy` = laps completed + whole laps of runway (a partial lap floors down). Both blank (`#N/A`)
when offline or the car has no measured energy yet.
**Car key:** the first arg is a car number for per-car channels (`lap`, `last_lap_s`,
`power_mode`, `stint_start_lap`, `stint_lap`) but `"*"` for session-wide channels
(`time_remaining`, `session_time`, `flag`) - those are one-per-session, not per-car, so
`PW.Live("96","time_remaining")` returns `#N/A` by design. Match the key to the channel.
`PW.Diag()` is the support tool: if it shows `#NAME?` the add-in isn't loaded at all; if
it returns text, the add-in is healthy and the text says whether a feed is reaching it.

## Install (do this, don't Browse to a raw .xll)
```
powershell -ExecutionPolicy Bypass -File ..\tools\Install-Pitwall.ps1
```
The build produces **two** add-ins - `Pitwall.Addin-packed.xll` (32-bit) and
`Pitwall.Addin64-packed.xll` (64-bit). Loading the wrong one into Excel is the #1 failure:
64-bit Excel can't load the 32-bit file, so it tries to *open* it as a workbook (you get a
"file format and extension don't match" warning and a sheet of encoded cells) and `PW.*`
return `#NAME?`. The installer detects Excel's bitness, copies the matching file to a stable
home (`Documents\Pitwall\Addin\Pitwall.Addin.xll`), and registers it. Restart Excel after.
Uninstall with `Install-Pitwall.ps1 -Uninstall`.

Manual load (testing only): File -> Options -> Add-ins -> Manage: Excel Add-ins -> Go ->
Browse -> select `Pitwall.Addin64-packed.xll` on 64-bit Excel (the `64` matters).

## Runtime requirement (why DOTNET_ROLL_FORWARD)
ExcelDna (even latest 1.9.0) is built for **net6.0-windows**, so the packed `.xll` hard-codes
a request for `Microsoft.WindowsDesktop.App 6.0.2`. On a machine that only has a *newer*
runtime (e.g. .NET 10), the host can't resolve that and Excel throws
*"...find compatible framework version for .NET Desktop Runtime 6.0.2"*. The installer sets
the user env var **`DOTNET_ROLL_FORWARD=Major`**, which lets the .NET host roll that request
forward onto any installed .NET 6+ runtime. We deliberately do **not** install the real .NET 6
runtime: it is end-of-life (unsupported since Nov 2024) and roll-forward onto a supported
runtime is the safer choice. The env var is user-scoped and removed by `-Uninstall`.

It finds the journal via `Documents\Pitwall\Journals\current.txt` (written by the
plugin), falling back to the newest journal folder. Both halves resolve that path from
the same linked `../Shared/BridgePaths.cs`, so they can never disagree about the location.

See `docs/bridge-development-plan.md` for the full task list and acceptance criteria.
