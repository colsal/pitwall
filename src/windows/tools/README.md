# Tools

| Script | Does |
|---|---|
| `Build-Pitwall.ps1` | Builds `dist\Pitwall\`: `Pitwall.exe` (self-contained), `addin\` (64- and 32-bit `.xll`), `plugin\` (only if HH Timing is installed) and `workbook\`. `-Zip` also writes `dist\Pitwall.zip` to hand to another PC. |
| `Install-Pitwall.cmd` / `.ps1` | Dev shortcut: build, then run `Pitwall.exe --setup` on this PC. `-Uninstall` removes it. Close HH and Excel first. |
| `Simulate-Journal.ps1` | Writes a fake race journal (laps, flags, a stint and energy sawtooth) so the add-in and workbook can be tested with no HH. Options include `-RollAfter` (start a new session), `-NoHeartbeat`, `-EnergyPerLap`, `-TelemetryAfter`. |

```powershell
powershell -ExecutionPolicy Bypass -File src\windows\tools\Build-Pitwall.ps1 -Zip
powershell -ExecutionPolicy Bypass -File src\windows\tools\Simulate-Journal.ps1
```

The strategist never runs these: they get the `dist\Pitwall` folder (or zip) and double-click
`Pitwall.exe`.
