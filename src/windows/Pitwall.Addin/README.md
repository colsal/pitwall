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
=PW.Diag()                                     ' one-cell self-check (version | status | journal path)
```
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
