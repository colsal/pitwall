# Pitwall.App — `Pitwall.exe`

The one icon the strategist clicks. Every launch:

1. **Sets up or repairs** whatever is missing or out of date, step by step (see below).
2. **Opens** `Documents\Pitwall\Pitwall.xlsx` in Excel.

It stays silent unless something needs attention; then one message box says what and what to
do (usually "close Excel / HH Timing, then open Pitwall again"). Every run is logged to
`Documents\Pitwall\launcher.log`.

| Step | What "correct" means | If it can't |
|---|---|---|
| App | This folder is copied to `%LOCALAPPDATA%\Programs\Pitwall` | Warning |
| Shortcuts | Desktop + Start menu `Pitwall` point at the installed exe | — |
| .NET setting | User env var `DOTNET_ROLL_FORWARD=Major` (the add-in asks for .NET 6; this lets it run on 8, 10, …) | — |
| Excel add-in | The `.xll` matching Excel's bitness is at `Documents\Pitwall\Addin\Pitwall.Addin.xll` | Warning while Excel has it open |
| Excel registration | Exactly one Pitwall entry in Excel's `OPEN*` list, pointing there; other add-ins kept | — |
| HH plugin | `Documents\HH Timing\Plugins\JournalBridge` matches this build | Warning while HH is running; skipped if HH isn't installed |
| Workbook | Created if missing; when a new version ships, his copy is moved to `Archive\` first | Warning while it's open |

Everything is per-user (HKCU, Documents, LocalAppData): no admin rights, no UAC.

## Command line

```
Pitwall.exe              set up / repair, then open the workbook
Pitwall.exe --setup      set up / repair only
Pitwall.exe --check      report status and what would change; changes nothing
Pitwall.exe --uninstall  remove Excel registration, .NET setting and shortcuts (files kept)
```

From a terminal it prints the report there (`Start-Process Pitwall.exe --check -Wait -NoNewWindow`).

## Build and payload

`src\windows\tools\Build-Pitwall.ps1` produces `dist\Pitwall\`:

```
Pitwall.exe   addin\Pitwall.Addin64.xll   addin\Pitwall.Addin32.xll   plugin\…   workbook\Pitwall.xlsx
```

Copy that folder (or `-Zip`) to another PC and run `Pitwall.exe`. Needs the .NET Desktop
Runtime 8+ x64 (Windows offers to install it if missing).

## Code

- `Setup\` — pure, unit-tested logic: `SetupRunner` (the steps), `WorkbookPolicy`,
  `ExcelAddinList`, `FileSync`, `AppLayout` (every path), `Ports` (machine interfaces).
- `Platform\` — the real registry, processes, environment and `.lnk` shortcuts, plus
  `ExcelLauncher`.
- Tests: `tests\Pitwall.Tests\SetupTests.cs` runs every step against fakes and a temp folder.

Testing on a race PC without touching its real install: set `PITWALL_HOME`,
`PITWALL_INSTALL_DIR`, `PITWALL_HH_DIR`, `PITWALL_SHORTCUT_DIR` and `PITWALL_OFFICE_KEY`
(a registry path under HKCU) to sandbox locations.

The icon is drawn by `assets\make_icon.py`.
