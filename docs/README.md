# Documentation map

_Start here. Last updated: 2026-12-02. Project overview: [root README](../README.md)._

Docs are ordered by how close they are to what actually runs today.

| | Doc | What it is |
|---|---|---|
| **Direction** | [`strategist-requirements.md`](strategist-requirements.md) | The strategist's must-haves (R0 two-tab workbook, R1 fuel-mileage table, R2 rival range board). **Overrides every doc below where they conflict.** |
| **Status** | [`bridge-status.md`](bridge-status.md) | Live bridge: what works, what's blocked, how to deploy and test, decisions made. Resume here. |
| **Testing** | [`test-plan.md`](test-plan.md) | Everything still to prove before race day: test tooling to build, and failure modes that could sink a race (computer, Excel, HH feed, the numbers, updates). |
| **Plan** | [`bridge-development-plan.md`](bridge-development-plan.md) | Bridge task list (T1–T9) with acceptance criteria and the frozen journal format. |
| **Component** | [`HHTiming.JournalPlugin/README.md`](../src/windows/HHTiming.JournalPlugin/README.md) | The HH plugin: files, build, discovery workflow. |
| **Component** | [`Pitwall.Addin/README.md`](../src/windows/Pitwall.Addin/README.md) | The Excel add-in: functions, install, .NET runtime requirement. |
| **Evidence** | [`reference/discovery-iwtc.log`](reference/discovery-iwtc.log), [`reference/discovery-impc.log`](reference/discovery-impc.log) | Raw HH message/field dumps from real WeatherTech and Michelin replays: the evidence behind `channels.jsonc`. |
| **Vision** | [`vision/live-strategy-architecture.md`](vision/live-strategy-architecture.md) | Earlier full-platform design: race-day narrative, design principles, failure-mode ladder, workstreams. Mostly unbuilt. |
| **Vision** | [`vision/analytics-engine.md`](vision/analytics-engine.md) | Earlier analytics design: lap-time model, calibration, pit strategy as a game, strategist's board. Unbuilt. |

## Naming

The vision docs predate the code and use older names:

| Vision docs say | Code is |
|---|---|
| `HHJournal` plugin | `HHTiming.JournalPlugin` (deploys to `Documents\HH Timing\Plugins\JournalBridge`) |
| `pitwall.xll` | `Pitwall.Addin` (`Pitwall.Addin64-packed.xll`) |
| `RaceDay.exe` tray app | Not built; the installer plus a Desktop "Pitwall Setup" shortcut fill that role |
| `pitwall` Python analytics plane | Not built; the Streamlit dashboard is the only Python UI |
