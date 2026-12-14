# Documentation map

_Start here. Every doc and code folder is written so that someone new, an engineer or an agent,
can pick it up cold. Project overview: [root README](../README.md). Agent working rules:
[`CLAUDE.md`](../CLAUDE.md)._

## Read first

| Doc | Read it when |
|---|---|
| [`status.md`](status.md) | You're picking up the work: what runs today, what's next, known issues, the commands to get going |
| [`requirements.md`](requirements.md) | You're deciding what to build. The strategist's must-haves (R0–R6). **They override every other doc where they conflict.** |
| [`decisions.md`](decisions.md) | You're about to change anything structural: why things are the way they are (D1–D27) |

## Reference

| Doc | What's in it |
|---|---|
| [`gt-tab.md`](gt-tab.md) | How to read each block of the GT race screen: the detail the sheet leaves out |
| [`strategy-tools.md`](strategy-tools.md) | The Strategy tab: stop cost, rejoin, FCY odds, tires, drivers; each number's definition and limits |
| [`fcy-model.md`](fcy-model.md) | Generated: the FCY model fitted on IMSA history (data, selection, effects, every track) |
| [`api.md`](api.md) | Every interface: the `PW.*` worksheet functions, the journal and its channels, the HTTP API |
| [`hh-timing.md`](hh-timing.md) | Everything known about HH Timing: where it keeps files, championships, the telemetry option, replays, the `.hhreplay` format, message names |
| [`test-plan.md`](test-plan.md) | What still has to be proven before race day, and the race-day failure modes |
| [`reference/`](reference/) | Raw HH discovery dumps from real WeatherTech and Michelin replays: the evidence behind `channels.jsonc` |
| [`images/`](images/) | Screenshots used by the root README |
| [`archive/`](archive/) | Finished plans and the mid-2026 design vision, kept for the reasoning ([its README](archive/README.md)) |

## Code folders

Each has a README: what it is, how to run it, what will bite you.

| Folder | What it is |
|---|---|
| [`src/windows/`](../src/windows/) | The live bridge: HH plugin → journal → Excel add-in, plus `Pitwall.exe` |
| ├ [`HHTiming.JournalPlugin/`](../src/windows/HHTiming.JournalPlugin/) | Writes the journal from inside HH Timing |
| ├ [`Pitwall.Addin/`](../src/windows/Pitwall.Addin/) | Excel add-in: the `PW.*` functions |
| ├ [`Pitwall.App/`](../src/windows/Pitwall.App/) | `Pitwall.exe`: installer, repair and launcher |
| └ [`tools/`](../src/windows/tools/) | Build, dev install, journal simulator |
| [`src/pitwall_workbook/`](../src/pitwall_workbook/) → [`src/workbook/`](../src/workbook/) | Generator → the committed `Pitwall.xlsx` |
| [`src/imsa_scraper/`](../src/imsa_scraper/) | Historical results: scraper and aggregator |
| [`src/imsa_api/`](../src/imsa_api/) | Data layer and HTTP API (historical and live) |
| [`src/app/`](../src/app/) | Streamlit dashboard |
| [`tests/`](../tests/) | Python tests (the C# ones are in `src/windows/tests/`) |

## Keeping the docs useful

- **Status** says what is true now. When something changes, edit it; don't append a dated log.
  `git log` is the history.
- **A decision** (a choice made on purpose, often after something broke) gets a numbered entry
  in `decisions.md`. To change one, add a new entry that supersedes it.
- **New HH findings** go in `hh-timing.md`. New requirements go at the bottom of
  `requirements.md`, close to how they were asked.
- **When adding a `PW.*` function, a channel or an endpoint,** update `api.md` in the same commit.
- **No personal names** of the team or the strategist in the repo, and nothing team-internal
  (it's public). Say "the strategist" or "the user".
