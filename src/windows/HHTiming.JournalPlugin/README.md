# HHTiming.JournalPlugin

The producer half of the bridge: a headless HH Timing plugin that receives HH's live timing
messages and appends them to `journal.csv` (`%LOCALAPPDATA%\Pitwall\Journals\<session>\`).
`current.txt` beside the session folders names the active journal.

| File | Role |
|---|---|
| `JournalPluginEntry.cs` | Plugin entry point. Guarded so it never throws into HH. |
| `JournalWriter.cs` | Maps HH messages to journal rows via `channels.jsonc`; starts a new session folder on HH's reset, once a real car has reported |
| `ChannelMap.cs` | Loads `channels.jsonc` |
| `JournalAppender.cs` | Background writer: buffered 1-second flush plus a heartbeat row |
| `JournalHousekeeping.cs` | At start-up: deletes empty session folders, gzips finished journals, keeps the newest 60 |
| `EnergyReader.cs` | Older experimental reader for energy in MJ. Off in `channels.jsonc`, superseded by HH's per-stint % energy. |
| `../Shared/BridgePaths.cs` | Journal paths, shared with the add-in and the app |
| `PluginInfo.json` | HH's plugin manifest (`TargetVersionNumber` 0.9) |

**What gets captured is configuration, not code:** edit `channels.jsonc` to add a channel. Set
`"discovery": true` to log every message type and property HH sends; that's how all the current
channel names were found ([`docs/reference/`](../../../docs/reference/)). HH's message names are in
[`docs/hh-timing.md`](../../../docs/hh-timing.md#message-and-field-names).

**Energy needs HH's telemetry option on** (`Enable Telemetry Reading`; `Pitwall.exe` sets it).
See [`docs/hh-timing.md`](../../../docs/hh-timing.md#telemetry-energy).

## Build

```
dotnet build -c Release -p:HHTimingDir="C:\Program Files\HH Development\HH Timing"
```

It compiles against HH's own DLLs, so HH must be installed. The build also copies the plugin
into `Documents\HH Timing\Plugins\JournalBridge`, where HH loads it at start (skip that with
`-p:SkipHHDeploy=true`). Close HH first, because it locks the DLL. Normally `Pitwall.exe`
installs the plugin for you.
