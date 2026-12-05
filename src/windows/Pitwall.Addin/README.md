# Pitwall.Addin

The consumer half of the bridge: an Excel-DNA add-in that follows `journal.csv` and pushes live
values into worksheet cells. It is read-only and never writes to the workbook.

| File | Role |
|---|---|
| `AddIn.cs` | Add-in lifecycle: starts and stops the reader |
| `JournalReader.cs` | Polls the journal every second; keeps the latest value and a short history per car and channel |
| `Functions.cs` | The `PW.*` worksheet functions |
| `Observables.cs` | Glue that pushes updates into cells |

## Examples

```
=IFERROR(PW.Live("96","lap"),"")                         ' our car's current lap
=IFERROR(PW.Live("*","time_remaining"),"")               ' session-wide values use car "*"
=IFERROR(PW.Stat("96","last_lap_s","mean",5),"")         ' rolling 5-lap average pace
=IFERROR(PW.Stat("96","last_lap_s","slope",8),"")        ' tyre degradation trend
=IFERROR(PW.PitBy("96",$B$1),"")                         ' last lap before we must pit
=PW.Status()                                             ' LIVE / STALE / OFFLINE
```

Live cells are wrapped in `IFERROR` so they go blank, rather than showing errors, when the feed
is down. Every function and channel is listed in [`docs/api.md`](../../../docs/api.md).

## Install

`Pitwall.exe` installs the add-in that matches Excel's 32/64-bit build and registers it. The
add-in targets .NET 6 through Excel-DNA, so the installer also sets `DOTNET_ROLL_FORWARD=Major`
to let it run on any newer installed .NET runtime.
