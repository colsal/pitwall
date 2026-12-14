using System;
using System.IO;
using System.Text.Json;

namespace Pitwall.Bridge
{
    /// <summary>
    /// THE single source of truth for where the bridge keeps its files. This one
    /// file is *linked* into both the HH plugin and the Excel add-in (see each
    /// .csproj), so the producer and the consumer can never disagree about the
    /// journal location - the bug that duplicated paths would otherwise invite.
    ///
    ///   Home       %LOCALAPPDATA%\Pitwall               (the app's own data folder)
    ///   Config     Home\config.json                     (optional; overrides journalRoot)
    ///   Journals   Home\Journals                        (or config "journalRoot")
    ///   Pointer    &lt;JournalRoot&gt;\current.txt            (names the active journal.csv)
    ///
    /// Everything Pitwall writes on the user's machine lives under Home, so the app
    /// is "set and forget": one folder to back up, relocate, or clear. Like any Windows
    /// app it keeps that folder in AppData, never in the user's Documents. (Before
    /// 2026-12 it was Documents\Pitwall; the launcher moves an old one across, see
    /// LegacyHome.)
    ///
    /// NOTE: this does NOT cover where the plugin DLL is installed - HH dictates that
    /// (Documents\HH Timing\Plugins\...). Only Pitwall's own data lives under Home.
    /// </summary>
    public static class BridgePaths
    {
        /// <summary>The Pitwall home folder: hub for journals, config, and logs.
        /// PITWALL_HOME overrides it (tests, or a second sandboxed install on a race PC).</summary>
        public static string Home
        {
            get
            {
                string overridden = Environment.GetEnvironmentVariable("PITWALL_HOME");
                return string.IsNullOrWhiteSpace(overridden)
                    ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Pitwall")
                    : overridden;
            }
        }

        /// <summary>Where older builds kept everything (Documents\Pitwall). Only the launcher
        /// reads this, to move an existing install's workbook and journals into Home.</summary>
        public static string LegacyHome =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Pitwall");

        /// <summary>Optional config file. Absent is normal - defaults apply.</summary>
        public static string ConfigFile => Path.Combine(Home, "config.json");

        // Resolved ONCE per process and cached. Both halves are long-running and the
        // config is "set and forget" (like channels.json: edit, then restart). Caching
        // also keeps the reader's hot path off disk and - critically - stops a briefly
        // locked/edited config from flipping JournalRoot mid-session, which would make
        // the reader think the journal moved and re-read from scratch.
        private static string _journalRoot;

        /// <summary>Where session journal folders live. config.json may override it.</summary>
        public static string JournalRoot => _journalRoot ?? (_journalRoot = ResolveJournalRoot());

        /// <summary>Pointer file naming the active journal.csv.</summary>
        public static string CurrentPointer => Path.Combine(JournalRoot, "current.txt");

        /// <summary>A fresh timestamped session folder under JournalRoot.</summary>
        public static string NewSessionFolder() =>
            Path.Combine(JournalRoot, DateTime.Now.ToString("yyyy-MM-dd_HHmmss"));

        private static string ResolveJournalRoot()
        {
            string overridden = ReadConfigString("journalRoot");
            return string.IsNullOrWhiteSpace(overridden)
                ? Path.Combine(Home, "Journals")
                : overridden;
        }

        // config.json is tiny and optional, e.g. { "journalRoot": "D:\\PitwallJournals" }.
        // ANY failure (missing, locked, malformed) falls back to defaults: config must
        // never be able to break the bridge.
        private static string ReadConfigString(string key)
        {
            try
            {
                if (!File.Exists(ConfigFile)) return null;
                var opts = new JsonDocumentOptions
                {
                    CommentHandling = JsonCommentHandling.Skip,
                    AllowTrailingCommas = true
                };
                using (JsonDocument doc = JsonDocument.Parse(File.ReadAllText(ConfigFile), opts))
                {
                    return doc.RootElement.ValueKind == JsonValueKind.Object
                           && doc.RootElement.TryGetProperty(key, out JsonElement v)
                           && v.ValueKind == JsonValueKind.String
                        ? v.GetString()
                        : null;
                }
            }
            catch { return null; }
        }
    }
}
