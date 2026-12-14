# Windows side: the live bridge

Everything that runs on the strategist's laptop. One Visual Studio solution (`Pitwall.sln`):

```
HH Timing ──► HHTiming.JournalPlugin ──► journal.csv ──► Pitwall.Addin ──► Pitwall.xlsx (Excel)
                (inside HH)                 (file)          (inside Excel)
Pitwall.App = Pitwall.exe: installs, repairs and launches all of the above
```

| Folder | What it is |
|---|---|
| [`HHTiming.JournalPlugin/`](HHTiming.JournalPlugin/) | Writes the journal from inside HH Timing |
| [`Pitwall.Addin/`](Pitwall.Addin/) | Excel add-in: the `PW.*` worksheet functions |
| [`Pitwall.App/`](Pitwall.App/) | `Pitwall.exe`: the installer and launcher the strategist clicks |
| `Shared/BridgePaths.cs` | Where the journal lives; one file linked into the plugin, the add-in and the app |
| [`tools/`](tools/) | Build, dev install, journal simulator |
| `tests/Pitwall.Tests/` | xUnit tests. They link the pure source files, so they run without HH or Excel. |

```powershell
dotnet test src/windows/tests/Pitwall.Tests            # unit tests
powershell -ExecutionPolicy Bypass -File src/windows/tools/Build-Pitwall.ps1   # -> dist\Pitwall
```

**Requirements to build:** the .NET SDK (8 or newer). **HH Timing** must be installed for the
plugin to build, since it compiles against HH's own DLLs; without HH, the build leaves the
plugin out.

The rules that keep this reliable (frozen journal schema, the plugin never blocks HH, the add-in
never writes to the workbook, and more) are in [`docs/decisions.md`](../../docs/decisions.md).
What HH does and how is in [`docs/hh-timing.md`](../../docs/hh-timing.md).
