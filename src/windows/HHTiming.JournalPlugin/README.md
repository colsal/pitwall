# HHTiming.JournalPlugin

The **producer** half of the bridge. A headless HH Timing plugin that receives every
live message and appends it to `journal.csv`.

## Files
| File | Role |
|---|---|
| `PluginInfo.json` | HH's load manifest (`EntryDll`, `TargetVersionNumber`). |
| `JournalPluginEntry.cs` | `IHHTimingPlugin` entry point. Hands HH one background control; everything else is empty. |
| `JournalWriter.cs` | `IUIUpdateControl`. Receives messages, maps them via `channels.jsonc`, queues rows. |
| `ChannelMap.cs` | Loads `channels.jsonc`; reads message properties by name (reflection). |
| `JournalAppender.cs` | Owns `journal.csv`: buffered 1 s flush, heartbeat, error log, discovery log. |
| `channels.jsonc` | **The thing you edit.** What to capture. No recompile to change. |
| `../Shared/BridgePaths.cs` | Linked from both halves. Single source of truth for the `Documents\Pitwall\` paths. |

## Build & install
```
dotnet build -c Release -p:HHTimingDir="C:\Program Files\HH Development\HH Timing"
```
The build copies the plugin into `Documents\HH Timing\Plugins\JournalBridge` (HH scans
that folder - the location is dictated by HH, not us). Launch HH; the plugin loads
automatically. Journals are written under the Pitwall home:
`Documents\Pitwall\Journals\<timestamp>\`.

> **Close HH before rebuilding.** While HH is running it locks the loaded plugin DLL, so
> the post-build copy fails (`MSB3021 ... locked by "HH Timing"`). That's a deploy
> conflict, not a compile error.

## When HH changes something
Set `"discovery": true` in `channels.jsonc`, run a replay, read `discovery.log`, paste the
real type/property names back into `channels.jsonc`, set discovery `false`. No code change.

See `docs/bridge-development-plan.md` for the full task list and acceptance criteria.
