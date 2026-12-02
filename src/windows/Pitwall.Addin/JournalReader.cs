using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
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

        // Bounded per-key history of NUMERIC samples (oldest->newest) feeding PW.Stat's
        // windowed reducers. Capped per key so an 8-hour race can't grow memory without
        // bound: a fast ~1 Hz channel keeps only its most recent HistoryCap seconds, which
        // still covers any rolling window a strategist would ask for. Non-numeric channels
        // (flags, clock strings) simply never accumulate here.
        public const int HistoryCap = 256;
        private readonly ConcurrentDictionary<string, SampleRing> _history =
            new ConcurrentDictionary<string, SampleRing>();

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

        /// <summary>Latest value parsed as a finite double, or false if absent/non-numeric.</summary>
        public bool TryGetDouble(string car, string channel, out double value)
        {
            value = 0;
            return TryGetByKey(Key(car, channel), out Cell c)
                && double.TryParse(c.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out value);
        }

        /// <summary>Latest value parsed as a finite double, but only if it arrived within
        /// <paramref name="maxAgeSeconds"/> - used to tell "telemetry is flowing" from a frozen
        /// last reading, so energy provenance falls back to the estimate when a feed drops out.</summary>
        public bool TryGetFreshDouble(string car, string channel, double maxAgeSeconds, out double value)
        {
            value = 0;
            if (!TryGetByKey(Key(car, channel), out Cell c)) return false;
            if ((DateTime.UtcNow - c.Utc).TotalSeconds > maxAgeSeconds) return false;
            return double.TryParse(c.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out value);
        }

        /// <summary>The most-recent numeric samples for a (car, channel), oldest-&gt;newest.
        /// <paramref name="window"/> &lt;= 0 returns all retained (up to HistoryCap); a larger
        /// window is clamped to what's held. Empty array when nothing numeric has arrived.</summary>
        public double[] History(string car, string channel, int window)
            => _history.TryGetValue(Key(car, channel), out SampleRing ring)
                ? ring.Snapshot(window)
                : Array.Empty<double>();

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
            if (current != _path) { _path = current; _offset = 0; _values.Clear(); _history.Clear(); }
            if (!File.Exists(_path)) return;

            using (var fs = new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                // File replaced/truncated: re-read from the top. Drop history too so the
                // ring rebuilds cleanly from the file instead of double-counting rows.
                if (fs.Length < _offset) { _offset = 0; _history.Clear(); }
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

            string key = Key(car, channel);
            _values[key] = new Cell { Value = value, Utc = DateTime.UtcNow };

            // Retain numeric samples for windowed stats; skip anything non-numeric or
            // non-finite so the reducers only ever see clean data.
            if (double.TryParse(value, NumberStyles.Any, CultureInfo.InvariantCulture, out double num)
                && !double.IsNaN(num) && !double.IsInfinity(num))
                _history.GetOrAdd(key, _ => new SampleRing(HistoryCap)).Add(num);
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

        /// <summary>
        /// Fixed-capacity ring of doubles guarded by a lock. It's small (HistoryCap entries)
        /// and only touched on Add (the reader thread) and Snapshot (tick threads), so a plain
        /// lock is both the simplest and the most reliable choice - no torn reads, no ceremony.
        /// </summary>
        internal sealed class SampleRing
        {
            private readonly double[] _buf;
            private readonly object _gate = new object();
            private int _count;   // number of valid entries (<= capacity)
            private int _head;    // index the next Add writes to

            public SampleRing(int capacity) { _buf = new double[capacity]; }

            public void Add(double value)
            {
                lock (_gate)
                {
                    _buf[_head] = value;
                    _head = (_head + 1) % _buf.Length;
                    if (_count < _buf.Length) _count++;
                }
            }

            /// <summary>Newest <paramref name="window"/> samples, oldest-&gt;newest.
            /// window &lt;= 0 (or larger than what's retained) returns everything held.</summary>
            public double[] Snapshot(int window)
            {
                lock (_gate)
                {
                    int n = window <= 0 ? _count : Math.Min(window, _count);
                    var outp = new double[n];
                    int start = (_head - n) % _buf.Length;
                    if (start < 0) start += _buf.Length;
                    for (int i = 0; i < n; i++)
                        outp[i] = _buf[(start + i) % _buf.Length];
                    return outp;
                }
            }
        }
    }
}
