# Pitwall.Addin

The consumer half of the bridge: an Excel-DNA add-in that follows the live journal and pushes
values into worksheet cells. It's read-only and never writes to the workbook. Every function and
journal channel is listed in [`docs/api.md`](../../../docs/api.md).

| File | Role |
|---|---|
| `AddIn.cs` | Lifecycle: starts and stops the reader |
| `JournalReader.cs` | Polls `current.txt` and the journal every second. Keeps the latest value and a bounded history per car and channel, and derives `energy_lap` (per-lap burn) from HH's cumulative stint energy. |
| `Functions.cs` | The `PW.*` worksheet functions |
| `Observables.cs`, `Unsubscriber.cs` | Push updates into cells (RTD) |
| `Series.cs` | Windowed statistics behind `PW.Stat`: mean, median, slope and so on |
| `PitModel.cs`, `EnergyModel.cs`, `EnergySource.cs` | Older energy maths in MJ (`PW.EnergyLaps`, `PW.PitBy`, `PW.EnergyEst`, `PW.Energy`, `PW.EnergySource`). The workbook doesn't use them; see [status](../../../docs/status.md#known-issues-and-loose-ends). |

## Examples

```
=IFERROR(PW.Live("96","lap"),"")                         ' our car's current lap
=IFERROR(PW.Live("*","time_remaining"),"")               ' session-wide values use car "*"
=IFERROR(PW.Stat("96","last_lap_s","mean",4,TRUE),"")    ' 4-lap green-only average pace
=IFERROR(PW.Stat("96","energy_lap","mean",4,TRUE),"")    ' 4-lap green-only energy burn (% of tank)
=IFERROR(PW.ClassCar("GTD",1),"")                        ' the car in P1 in GTD
=PW.Status()                                             ' LIVE / STALE / OFFLINE
```

Live cells are wrapped in `IFERROR`, so they go blank rather than showing errors when the feed
is down. In workbook XML the functions need the `_xll.` prefix (`_xll.PW.Live`); typed in Excel
they don't.

## .NET runtime

`Pitwall.Addin.dna` pins the runtime: `RuntimeVersion="v8.0" RollForward="Major"`, meaning
.NET 8, or the next newer installed runtime. Without it, Excel-DNA loads .NET 6 whenever .NET 6
is installed, and every `PW.*` cell shows `#NAME?` (decision D20). `Pitwall.exe` installs the
add-in matching Excel's bitness and installs .NET if it's missing.
