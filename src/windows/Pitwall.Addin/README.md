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
=IFERROR(PW.Live("96","time_remaining"),"")   ' live value, blanks if feed is down
=PW.Status()                                   ' "LIVE" / "STALE" / "OFFLINE"
=PW.Age()                                      ' seconds since last update
```

## Build & load
```
dotnet build -c Release          # produces the packed .xll under bin\Release
```
Load in Excel for testing: File -> Options -> Add-ins -> Manage: Excel Add-ins -> Go ->
Browse -> select the `.xll`. (RaceDay will register it for the operator later.)

It finds the journal via `Documents\HH Timing\Journals\current.txt` (written by the
plugin), falling back to the newest journal folder.

See `docs/bridge-development-plan.md` for the full task list and acceptance criteria.
