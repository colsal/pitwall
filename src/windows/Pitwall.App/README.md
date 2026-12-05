# Pitwall.App (`Pitwall.exe`)

The one icon the strategist clicks. Each launch checks the install, repairs anything missing or
out of date, then opens `Documents\Pitwall\Pitwall.xlsx`. It shows a message only if something
needs attention, such as "close Excel, then open Pitwall again".

Setup covers:
- copying the app to `%LOCALAPPDATA%\Programs\Pitwall` and adding Desktop and Start-menu shortcuts
- installing the Excel add-in that matches Excel's 32/64-bit build, and registering it
- installing the HH Timing plugin
- installing the workbook; an older copy is archived, never overwritten

Everything is per-user, so no admin rights are needed.

```
Pitwall.exe              set up or repair, then open the workbook
Pitwall.exe --setup      set up or repair only
Pitwall.exe --check      report what would change; changes nothing
Pitwall.exe --uninstall  remove the registration and shortcuts
```

## Build

`src\windows\tools\Build-Pitwall.ps1` produces `dist\Pitwall\`, a folder that can be copied
(or zipped with `-Zip`) to another PC. It needs the .NET Desktop Runtime 8 or later.

## Code

- `Setup\` holds the setup steps as pure logic behind small interfaces (`Ports.cs`), so they are
  unit-tested against fakes in `tests\Pitwall.Tests\SetupTests.cs`.
- `Platform\` holds the real Windows implementations: registry, processes, shortcuts, Excel.
