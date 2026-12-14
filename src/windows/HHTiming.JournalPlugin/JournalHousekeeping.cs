using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Threading;

using Pitwall.Bridge;                    // BridgePaths

namespace HHTiming.JournalPlugin
{
    /// <summary>
    /// Keeps Documents\Pitwall\Journals from growing without bound. Runs ONCE per HH
    /// launch, on a low-priority background thread, strictly best-effort: every file
    /// operation is wrapped so a locked or odd file is skipped, never thrown. It never
    /// touches the active journal (the one named by current.txt) - only finalized
    /// sessions left by earlier runs.
    ///
    /// Three passes, cheapest signal first:
    ///   1. Prune - delete folders whose journal holds no real data (header/heartbeat
    ///              only): the brief churn an aborted load or idle launch can leave.
    ///   2. Pack  - gzip each finalized journal.csv -> journal.csv.gz (this token-
    ///              repetitive CSV shrinks ~10x) and delete the plain file. The add-in
    ///              only ever reads the live, uncompressed journal, so archives are free
    ///              to compress - they exist only for later offline analysis.
    ///   3. Cap   - keep only the most recent MaxSessionsKept folders; delete the oldest,
    ///              bounding the footprint across a whole season.
    ///
    /// Why here (in the producer) and not the add-in: the plugin is the only component
    /// guaranteed to run whenever journals are created, and running at startup means the
    /// previous run's journals are already final. Why a fresh prune/pack instead of a
    /// "same race" de-dup: a size cap + compression is simpler, bounded, and can never
    /// wrongly delete a real session - reliability over cleverness.
    /// </summary>
    internal static class JournalHousekeeping
    {
        // A finished race journal is worth keeping; an empty churn folder is not. One knob.
        private const int MaxSessionsKept = 60;

        /// <summary>Fire-and-forget; returns immediately. Safe to call once at startup.</summary>
        public static void RunInBackground(string activeJournalPath)
        {
            var t = new Thread(() => { try { Run(activeJournalPath); } catch { /* never matters */ } })
            {
                IsBackground = true,
                Name = "PitwallJournalHousekeeping",
                Priority = ThreadPriority.BelowNormal
            };
            t.Start();
        }

        private static void Run(string activeJournalPath)
        {
            string root = BridgePaths.JournalRoot;
            if (!Directory.Exists(root)) return;

            string activeFolder = SafeDir(activeJournalPath);
            if (activeFolder == null) return;   // can't identify the live session -> do nothing, never risk it

            foreach (string folder in SafeDirs(root))
            {
                if (PathsEqual(folder, activeFolder)) continue;     // never touch the live session

                string csv = Path.Combine(folder, "journal.csv");
                if (!File.Exists(csv)) continue;                    // already packed, or nothing to do

                if (!HasRealData(csv)) { TryDeleteDir(folder); continue; }   // pass 1: prune
                TryPack(csv);                                                // pass 2: pack
            }

            EnforceCap(root, activeFolder);                                  // pass 3: cap
        }

        // A row is "real" if it is for an actual car (car != "*"). Session-wide rows alone -
        // heartbeats, and the time_remaining=-1 / flag=Green placeholders HH fires on every
        // reset while a replay loads - don't make a race. First hit wins, so a normal journal
        // returns after a few lines; only a car-less one is read in full (and those are tiny).
        // On any read error we assume real - never delete on doubt.
        internal static bool HasRealData(string csv)
        {
            try
            {
                foreach (string line in File.ReadLines(csv))
                {
                    if (line.Length == 0 || line.StartsWith("seq,", StringComparison.Ordinal)) continue;
                    // seq,ts_utc,source,car,channel,value  -> channel is field index 4
                    string[] p = line.Split(',');
                    if (p.Length >= 5 && p[3] != "*") return true;
                }
            }
            catch { return true; }
            return false;
        }

        private static void TryPack(string csv)
        {
            try
            {
                string gz = csv + ".gz";
                if (File.Exists(gz)) { File.Delete(csv); return; }   // a previous run packed it; drop the dup
                string tmp = gz + ".tmp";
                using (FileStream src = File.OpenRead(csv))
                using (FileStream dst = File.Create(tmp))
                using (var z = new GZipStream(dst, CompressionLevel.Optimal))
                    src.CopyTo(z);
                File.Move(tmp, gz);     // atomic publish: a crash mid-pack leaves only the .tmp, never a half .gz
                File.Delete(csv);
            }
            catch { /* leave the .csv intact; next launch retries */ }
        }

        private static void EnforceCap(string root, string activeFolder)
        {
            try
            {
                var dirs = new List<string>(SafeDirs(root));
                dirs.RemoveAll(d => PathsEqual(d, activeFolder));
                if (dirs.Count <= MaxSessionsKept) return;

                dirs.Sort((a, b) => Directory.GetLastWriteTimeUtc(a).CompareTo(Directory.GetLastWriteTimeUtc(b)));
                for (int i = 0; i < dirs.Count - MaxSessionsKept; i++) TryDeleteDir(dirs[i]);
            }
            catch { /* best-effort */ }
        }

        // ---- small guarded helpers ------------------------------------------
        private static IEnumerable<string> SafeDirs(string root)
        { try { return Directory.GetDirectories(root); } catch { return Array.Empty<string>(); } }

        private static string SafeDir(string filePath)
        { try { return string.IsNullOrEmpty(filePath) ? null : Path.GetDirectoryName(filePath); } catch { return null; } }

        private static bool PathsEqual(string a, string b)
            => a != null && b != null
               && string.Equals(Path.GetFullPath(a).TrimEnd('\\'), Path.GetFullPath(b).TrimEnd('\\'),
                                StringComparison.OrdinalIgnoreCase);

        private static void TryDeleteDir(string dir)
        { try { Directory.Delete(dir, recursive: true); } catch { /* locked/open -> leave it */ } }
    }
}
