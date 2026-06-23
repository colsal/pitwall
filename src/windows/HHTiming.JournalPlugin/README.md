# HHTiming.JournalPlugin

The **producer** half of the bridge. A headless HH Timing plugin that receives every
live message and appends it to `journal.csv`.

## Files
| File | Role |
|---|---|
| `PluginInfo.json` | HH's load manifest (`EntryDll`, `TargetVersionNumber`). |
| `JournalPluginEntry.cs` | `IHHTimingPlugin` entry point. Hands HH one background control; everything else is empty. |
| `JournalWriter.cs` | `IUIUpdateControl`. Receives messages, maps them via `channels.json`, queues rows. |
| `ChannelMap.cs` | Loads `channels.json`; reads message properties by name (reflection). |
| `JournalAppender.cs` | Owns `journal.csv`: buffered 1 s flush, heartbeat, error log, discovery log. |
| `channels.json` | **The thing you edit.** What to capture. No recompile to change. |

## Build & install
```
dotnet build -c Release -p:HHTimingDir="C:\Program Files\HH Development\HH Timing"
```
The build copies output into `Documents\HH Timing\Plugins\JournalBridge`. Launch HH; the
plugin loads automatically. Journals are written to `Documents\HH Timing\Journals\<timestamp>\`.

## When HH changes something
Set `"discovery": true` in `channels.json`, run a replay, read `discovery.log`, paste the
real type/property names back into `channels.json`, set discovery `false`. No code change.

See `docs/bridge-development-plan.md` for the full task list and acceptance criteria.
