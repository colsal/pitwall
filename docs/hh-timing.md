# HH Timing: what we know

_Everything learned about HH Timing, the timing and strategy app Pitwall reads from. None of
this is documented by HH. Each fact was found by trying things, by plugin discovery logs, or by
decoding files. Checked against HH 0.9.82 (December 2026). Re-check after any HH update._

**Contents**
- [Where HH keeps things](#where-hh-keeps-things)
- [Championships and connections](#championships-and-connections)
- [Telemetry (energy)](#telemetry-energy)
- [Loading a replay](#loading-a-replay)
- [The `.hhreplay` file format](#the-hhreplay-file-format)
- [How HH behaves towards a plugin](#how-hh-behaves-towards-a-plugin)
- [Message and field names](#message-and-field-names)
- [Gotchas](#gotchas)

## Where HH keeps things

| What | Where |
|---|---|
| The program | `C:\Program Files\HH Development\HH Timing` (`HHTiming.Desktop.exe`) |
| Plugins (ours is `JournalBridge`) | `Documents\HH Timing\Plugins\<folder>\`. HH loads every folder here at start. |
| HH's own settings | `%LOCALAPPDATA%\HH Timing\`: `Parameters.xml`, `PluginConfig.xml`, `MRU_Projects.txt` (recent projects), `Logs\`, `ReplayRepository\`, `License\` |
| Projects | Wherever the user saved them, e.g. `%USERPROFILE%\HH Timing\Projects\<name>\<name>.hhproj`. `MRU_Projects.txt` is how Pitwall finds them. |
| A project's championships | `<project>\Championship Configuration\<championship>.cha`: one XML file each |

Without a licence, HH runs as a demo and shows a "License Tools" window at start with the days
left. Close it to continue.

## Championships and connections

A championship pairs a connection protocol with its options. The two that matter for IMSA:

| Championship | Protocol ID | Feed | Its options |
|---|---|---|---|
| **North America Alkamel V2** | `6a6fe3d0-99d4-4d62-b15a-eb8a2fe4c614` | Al Kamel DataPublisher V2 (`us.datapublisher.alkamelcloud.com:11001`) | Username, Password, GPS, Record GPS, Read History, plus additional options |
| **IMSA** | `d6b3fa57-8ec8-4e80-9599-0ecb00e24ce7` | IMSA Enhanced RMon timing | Ignore the $H best lap time correction messages, Combine GTD, plus additional options |

The active championship is shown in bold in the project tree (Components → Championship
Configuration).

## Telemetry (energy)

**HH ignores IMSA's car telemetry unless the championship has the additional option
`Enable Telemetry Reading` set to `true`.** The option isn't in HH's list; you type the key in by
hand. Without it, HH's Energy Rem / Energy % columns stay empty and the journal gets no energy
rows. The user found this on 2026-12-13. With it on, the Indy replay fills energy for every GT car.

In the `.cha` file it looks like this. The `ID` is the championship's own protocol ID:

```xml
<CustomOptionsDictionary>
  <CustomOption ID="6a6fe3d0-99d4-4d62-b15a-eb8a2fe4c614">
    <CustomOptionValue>
      <Key>Enable Telemetry Reading</Key>
      <Value>true</Value>
    </CustomOptionValue>
  </CustomOption>
</CustomOptionsDictionary>
```

**`Pitwall.exe` adds this itself** to North America Alkamel V2 and IMSA in every project HH has
opened ([D23](decisions.md)). HH must be closed while it does. Code:
`Pitwall.App/Setup/HHTelemetryOption.cs`.

Notes from before this was known. Keep them in mind, but don't rely on them:
- An earlier workaround (2026-12-03) was to load the replay under IMSA first and then reload it
  under North America Alkamel V2 in the same HH session. It seemed to work sometimes. The option
  above is the real switch.
- `Parameters.xml` has `ReadFuelRemainingFromTelemetry` (False). It belongs to HH's strategy
  simulator (`HHTiming.StrategySimulation.dll`) and isn't needed for energy capture.
- HH's core has an `ImsaTelemetryReader` and records `energy_remaining` per car. The Indycar
  championship has its own visible "Read Telemetry" option. IMSA doesn't.

What arrives once it's on: HH's `StintUIUpdateMessage` carries per-stint energy as **% of
tank**. That's `energy_stint_start`, `energy_used_stint`, `energy_avg_lap`,
`energy_avg_green_lap` and `energy_avg_yellow_lap`. The add-in turns `energy_used_stint` into
per-lap burn (`energy_lap`). The raw telemetry resolution is **0.1%**.

## Loading a replay

1. **Data** ribbon tab → **Load Replay** → pick the `.hhreplay`.
2. HH insists the active championship matches the replay's protocol. If it doesn't, it offers
   **Change**; pick North America Alkamel V2 for Al Kamel replays such as Indy.
3. The replay starts playing at once. **Network → Connect** is for a live feed: clicking it
   during a replay offers to clear the scoreboard, so cancel.

Replays for testing:
- **Indianapolis 2026 WeatherTech race, with energy:**
  `https://downloads.hhtiming.com/Replays/IMSA/2026/Indy/IWSC/WeatherTech_Championship_Indianapolis_Race.hhreplay`
  (218 MB). Save it as `data/WeatherTech_Championship_Indianapolis_Race.hhreplay`.
- The older public/portal replays (Detroit, WGI 2024 and 2026, Long Beach GTP, WGI MPC) contain
  only the timing feed, with no energy for any car.

## The `.hhreplay` file format

A text file, one record per line:

- Line 1: `!!!|<base64 of gzipped JSON>`, the header. It contains the protocol ID, e.g.
  `6a6fe3d0…` for Al Kamel V2.
- Every other line: `<timestamp>|<payload>`. The payload is gzipped text, base64-encoded twice
  (sometimes only once). Some lines need `=` padding added before decoding.

An Al Kamel replay like Indy holds two interleaved streams:

1. **Al Kamel DataPublisher V2:** `JOIN` / `JSON` records for `timing.session.*`, standings,
   race control and weather.
2. **IMSA telemetry:** lines like
   `{"id":…,"type":"data","event":"{\"data\":\"<base64 JSON list>\"}"}`. Each item is one
   car's sample:
   - Identity: `car_id` (class-prefixed: `GTD-96`, `GTP-7`; GTD Pro is `GDP-…`), `lap_number`,
     `time`.
   - Energy: `energy_remaining` (% of tank, 0.1 resolution), `regen`, `is_recharging`.
   - Driving: `speed`, `engine_rpm`, `throttle_percentage`, `brake_percentage_front`, `gear`.
   - Pit: `pit_lane`, `is_jacked_up`.
   - Scoring: a `scoring{…}` object with number, class, position, active driver, team, vehicle.

   The Indy replay has 12,820 telemetry messages of about 39 samples each, covering 34 cars.

Older RMon-style replays instead hold `$A $COMP $G $H $J $F $L …` records: positions, laps,
sectors, flags. They have no energy.

A decoder sketch was used for the analysis: split on `|`, base64-decode (twice if the result
isn't gzip), gunzip, then parse each line as JSON.

## How HH behaves towards a plugin

- HH loads plugins only at start, and **locks the plugin DLL while running**. Close HH to update
  ours.
- `PluginInfo.json` declares `TargetVersionNumber` `0.9`.
- **One plugin instance lives across sessions.** Loading a second replay doesn't restart it.
  HH sends `ResetUIUpdateMessage(ItemID="All")` instead, which is our cue to start a new journal
  ([D8](decisions.md)).
- While a replay loads, HH fires several resets, each followed by session-wide placeholder
  values: `time_remaining=-1`, `session_time=-1`, `flag=Green`.
- When a session loads, HH re-sends its full history quickly (about 8,000 lap rows in about a
  second), so rolling averages rebuild after an HH restart.
- A headless plugin control still gets `PaintControl` calls, so session-wide values flow.

## Message and field names

Confirmed with discovery mode. Raw dumps are in [`reference/`](reference/), and the channel
mapping is in `HHTiming.JournalPlugin/channels.jsonc`.

| Message | Field → our channel | Notes |
|---|---|---|
| `LapUIUpdateMessage` | `LapNumber` → `lap`, `Laptime` → `last_lap_s`, `TrackStatus` → `lap_flag`, `IsInLap` / `IsOutLap` → `in_lap` / `out_lap`, `Position` → `position`, `PositionInClass` → `class_position`, `DriverName` → `driver`, `PowerMode` → `power_mode` | One per car per completed lap. `Laptime`, not `LapTime`. `PowerMode` is the deploy mode. |
| `CarUIUpdateMessage` | `CategoryString` → `class` | |
| `SessionStatusUIUpdateMessage` | `TimeRemaining` → `time_remaining`, `SessionTime` → `session_time`, `TrackStatus` → `flag` | Session-wide (car `*`). `TimeRemaining` arrives as seconds (`21594`) in some sessions and `hh:mm:ss` text in others. |
| `StintUIUpdateMessage` (where `StintMessageType=CurrentStint`) | `StartingLap` → `stint_start_lap`, `EnergyAtStintStart` → `energy_stint_start`, `EnergyConsumedInStint` → `energy_used_stint`, `EnergyAveragePerLap` / `…PerGreenLap` / `…PerYellowLap` → `energy_avg_lap` / `energy_avg_green_lap` / `energy_avg_yellow_lap`, `NumberOfGreenLaps` → `stint_green_laps` | Energy is % of tank. It needs [telemetry on](#telemetry-energy). |
| `InOutLapUIUpdateMessage` | `StintLapNumber` → `stint_lap` | Only updates on in/out laps, so use laps this stint = `lap − stint_start_lap + 1` |
| `KilowattUIUpdateMessage` | none | Never fires in any session seen |

## Gotchas

- Car numbers are strings: `01` and `1` are different cars.
- On 2026-12-13, car 96's `class` briefly read `%^&*&^%` while a replay loaded, then `GTD`.
  Don't trust the first few rows of a load.
- HH's per-stint average energy (`energy_avg_lap`) includes yellow laps. Pitwall's burn uses
  green laps only.
- Under a caution start, burn is about 0.7%/lap against about 2% green. One yellow lap in an
  average gives a wildly long runway.
