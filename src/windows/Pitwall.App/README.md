# Pitwall.App (`Pitwall.exe`)

The one icon the strategist clicks. Each launch checks the install, repairs anything missing or
out of date, then opens the race workbook. It shows a window only when something needs
attention, such as "close Excel, then open Pitwall again".

```
Pitwall.exe              set up or repair, then open the workbook (first run: install window)
Pitwall.exe --setup      set up or repair only (shows the install window again)
Pitwall.exe --check      report what would change; changes nothing
Pitwall.exe --uninstall  remove Pitwall (Settings > Apps runs this); keeps the workbook and journals
```

## What setup does, in order

Each step looks before it acts, so a launch on a healthy PC changes nothing.

1. **.NET check, before anything else.** The add-in needs Microsoft's .NET Desktop Runtime (8 or
   newer) matching Excel's bitness. If it's missing, Pitwall offers to download and run
   Microsoft's .NET 10 installer. If the user says no, Pitwall stops without changing anything.
2. **Data folder.** Moves an old `Documents\Pitwall` (builds before 2026-12-13) into
   `%LOCALAPPDATA%\Pitwall`. If the workbook is open, it waits.
3. **App.** Copies itself to `%LOCALAPPDATA%\Programs\Pitwall`.
4. **Shortcuts.** Desktop and Start menu, as chosen in the install window (`settings.json`).
   Deleted shortcuts stay deleted.
5. **.NET setting.** Removes the old `DOTNET_ROLL_FORWARD=Major` older builds set.
6. **Excel add-in.** Installs the `.xll` matching Excel's 32/64-bit build into
   `%LOCALAPPDATA%\Pitwall\Addin`.
7. **Excel registration.** HKCU `OPEN` entry, so it loads with every workbook.
8. **HH plugin.** Copies it to `Documents\HH Timing\Plugins\JournalBridge`. If HH is running,
   an update waits quietly (the running plugin keeps recording) and installs itself when HH
   closes; only a first install, with nothing recording yet, is reported.
9. **HH telemetry.** Adds `Enable Telemetry Reading` to HH's North America Alkamel V2 and IMSA
   championships, so energy comes through. If HH is running, it's done when HH closes.
10. **Workbook.** Installs `Pitwall.xlsx`. A newer version archives the old copy into `Archive\`
    and never overwrites the user's edits silently. On a developer PC (installed once from a
    build inside the repo, `dist\Pitwall`), it records the repo's `src\workbook\Pitwall.xlsx` in
    `workbook-source.txt` and every launch follows that file, so a regenerated workbook shows
    up on the next click of the shortcut. Delete `workbook-source.txt` to stop that.
11. **Apps list.** Registers in Settings > Apps (`HKCU\...\Uninstall\Pitwall`).

Anything that waits for HH Timing or Excel to close (plugin, telemetry option, add-in) is
finished by a hidden `Pitwall.exe --finish-updates`, started by the launch: it checks every
10 s, runs setup again once that program closes, logs what it did and exits (after 3 days at
most). Nobody has to close HH and open Pitwall again.

Everything is per user, so no admin rights are needed, apart from the one-time .NET install.
Why each of these is the way it is: [`docs/decisions.md`](../../../docs/decisions.md) D17–D23, D26 and D27.

Log: `%LOCALAPPDATA%\Pitwall\launcher.log`.

## Code

- `Setup\` holds the steps as pure logic behind small interfaces (`Ports.cs`).
  `SetupRunner.cs` runs them; `AppLayout.cs` holds every path.
  They're unit-tested against fakes in `tests\Pitwall.Tests\SetupTests.cs`.
- `Platform\` holds the real Windows implementations: registry, processes, shortcuts, Excel,
  the Apps entry, and the .NET probe and installer.
- `InstallForm.cs` is the install window.

## Testing on a PC used for racing

Point everything at throwaway places with environment variables before running the exe:
- `PITWALL_HOME`, `PITWALL_INSTALL_DIR`, `PITWALL_SHORTCUT_DIR`
- `PITWALL_HH_DIR` (HH's documents folder), `PITWALL_HH_LOCAL_DIR` (HH's AppData folder)
- `PITWALL_APPS_KEY` (a scratch path under HKCU)

## Build

`src\windows\tools\Build-Pitwall.ps1` produces `dist\Pitwall\`, which can be copied or zipped
(`-Zip`) to another PC.
