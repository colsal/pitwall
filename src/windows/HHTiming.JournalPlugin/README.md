# HHTiming.JournalPlugin

The producer half of the bridge: a headless HH Timing plugin that receives live timing messages
and appends them to `journal.csv`.

| File | Role |
|---|---|
| `JournalPluginEntry.cs` | Plugin entry point |
| `JournalWriter.cs` | Receives messages and maps them to journal rows |
| `ChannelMap.cs` | Loads `channels.jsonc`, the config listing which fields to capture |
| `JournalAppender.cs` | Writes `journal.csv` with a buffered 1-second flush and heartbeat |
| `../Shared/BridgePaths.cs` | Journal paths, shared with the add-in |

What gets captured is configuration, not code: edit `channels.jsonc` to add a channel. Setting
`"discovery": true` logs every message type and property HH sends, so new channels can be added
without recompiling.

## Build

```
dotnet build -c Release -p:HHTimingDir="C:\Program Files\HH Development\HH Timing"
```

The build copies the plugin into `Documents\HH Timing\Plugins\JournalBridge`, where HH loads it
on start. Close HH before rebuilding, because it locks the plugin DLL. Normally `Pitwall.exe`
installs the plugin for you.
