using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Threading;

using Pitwall.Bridge;                    // BridgePaths (shared with the plugin)

namespace Pitwall.Addin
{
    /// <summary>
    /// Tails journal.csv on a 1-second poll and keeps the latest value for every
    /// (car, channel). Polling a local file is deliberately simple and reliable -
    /// no FileSystemWatcher edge cases (missed events, network paths). Worksheet
    /// cells poll this snapshot once a second (see Observables.cs).
    /// </summary>
    public class JournalReader
    {
        public struct Cell { public string Value; public DateTime Utc; }

        // Heartbeat ages, in seconds. One source of truth, shared with the status
        // and value observables so LIVE/STALE/OFFLINE and cell-blanking never drift.
        public const double StaleAfterSeconds = 10;    // >10 s with no heartbeat -> STALE
        public const double OfflineAfterSeconds = 60;   // >60 s -> OFFLINE, live cells blank

        private readonly ConcurrentDictionary<string, Cell> _values =
            new ConcurrentDictionary<string, Cell>();
        private Thread _thread;
        private volatile bool _running;
        private string _path;
        private long _offset;

        // One clock for the whole workbook: every live cell registers a tick callback here
        // instead of owning its own timer. After each 1 s poll the reader fans out to all
        // of them, so a sheet with hundreds of PW.Live cells costs ONE timer, not hundreds.
        private readonly List<Action> _tickSubscribers = new List<Action>();
        private readonly object _subLock = new object();

        public DateTime LastHeartbeatUtc { get; private set; } = DateTime.MinValue;

        /// <summary>The journal file currently being tailed, or null before the first poll.
        /// Surfaced by PW.Diag() so a strategist can see where data is (or isn't) coming from.</summary>
        public string ActivePath => _path;

        /// <summary>Seconds since the last heartbeat; +infinity if none seen yet.</summary>
        public double HeartbeatAgeSeconds => LastHeartbeatUtc == DateTime.MinValue
            ? double.PositiveInfinity
            : (DateTime.UtcNow - LastHeartbeatUtc).TotalSeconds;

        /// <summary>Feed is dead: live cells must blank (return #N/A) so IFERROR clears them.</summary>
        public bool IsOffline => HeartbeatAgeSeconds > OfflineAfterSeconds;

        public string Key(string car, string channel) => car + "|" + channel;

        public bool TryGetByKey(string key, out Cell cell) => _values.TryGetValue(key, out cell);

        public void Start()
        {
            _running = true;
            _thread = new Thread(Loop) { IsBackground = true, Name = "PitwallJournalReader" };
            _thread.Start();
        }

        public void Stop() => _running = false;

        /// <summary>
        /// Register a callback fired once per poll (the shared clock). Fires once right away
        /// on a worker thread so a freshly-typed cell paints without waiting a full second.
        /// Dispose the return value to unsubscribe (cells do this when they stop calculating).
        /// </summary>
        public IDisposable OnTick(Action callback)
        {
            lock (_subLock) _tickSubscribers.Add(callback);
            ThreadPool.QueueUserWorkItem(_ => { try { callback(); } catch { /* observer owns its errors */ } });
            return new Unsubscriber(() => { lock (_subLock) _tickSubscribers.Remove(callback); });
        }

        private void NotifyTick()
        {
            Action[] subs;
            lock (_subLock) subs = _tickSubscribers.ToArray();   // snapshot: a callback may unsubscribe mid-fan-out
            foreach (Action s in subs)
                try { s(); } catch { /* one bad cell must not stop the rest */ }
        }

        private void Loop()
        {
            while (_running)
            {
                try { Poll(); } catch { /* never die; retry next tick */ }
                try { NotifyTick(); } catch { /* fan-out is already per-subscriber guarded */ }
                Thread.Sleep(1000);
            }
        }

        private void Poll()
        {
            string current = ResolvePath();
            if (current == null) return;

            // New session (pointer flipped to a new folder): drop the old snapshot so a
            // car from the previous race can't linger as a stale value, then full re-read.
            if (current != _path) { _path = current; _offset = 0; _values.Clear(); }
            if (!File.Exists(_path)) return;

            using (var fs = new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                if (fs.Length < _offset) _offset = 0;              // file replaced/truncated
                fs.Seek(_offset, SeekOrigin.Begin);
                using (var r = new StreamReader(fs))
                {
                    string line;
                    while ((line = r.ReadLine()) != null) Apply(line);
                    _offset = fs.Position;
                }
            }
        }

        internal void Apply(string line)
        {
            // seq,ts_utc,source,car,channel,value  - split into at most 6 so a stray
            // comma in 'value' stays with the value instead of truncating the row.
            string[] p = line.Split(new[] { ',' }, 6);
            if (p.Length < 6 || p[0] == "seq") return;            // header / malformed -> ignore

            string car = p[3], channel = p[4], value = p[5];

            if (channel == "plugin_heartbeat") { LastHeartbeatUtc = DateTime.UtcNow; return; }

            _values[Key(car, channel)] = new Cell { Value = value, Utc = DateTime.UtcNow };
        }

        /// <summary>
        /// Find the active journal. The plugin writes a pointer
        /// (Documents\Pitwall\Journals\current.txt) naming the live journal.csv;
        /// fall back to the newest folder if the pointer is missing. Both halves get
        /// the location from the SAME BridgePaths, so they cannot disagree.
        /// </summary>
        private string ResolvePath()
        {
            try
            {
                string root = BridgePaths.JournalRoot;

                string pointer = BridgePaths.CurrentPointer;
                if (File.Exists(pointer))
                {
                    string p = File.ReadAllText(pointer).Trim();
                    if (File.Exists(p)) return p;
                }

                if (Directory.Exists(root))
                {
                    string newest = null;
                    DateTime best = DateTime.MinValue;
                    foreach (string d in Directory.GetDirectories(root))
                    {
                        DateTime t = Directory.GetLastWriteTimeUtc(d);
                        if (t > best) { best = t; newest = d; }
                    }
                    if (newest != null)
                    {
                        string j = Path.Combine(newest, "journal.csv");
                        if (File.Exists(j)) return j;
                    }
                }
            }
            catch { /* fall through to null */ }
            return null;
        }
    }
}
