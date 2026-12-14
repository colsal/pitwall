using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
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
    public enum LapKind { Green, Yellow, Other }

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

        // Per-car state of the lap currently being reported, so every numeric sample can be
        // tagged "green-flag running" or not as it arrives. The plugin writes a lap's
        // lap_flag / in_lap / out_lap rows BEFORE its lap time (channels.jsonc order), and
        // only on change, so this state is always the current lap's when a sample lands.
        // A car with no lap_flag yet falls back to the session flag; with neither, a sample
        // counts as green (nothing says otherwise).
        private sealed class LapState { public string Flag; public bool InLap, OutLap; }
        private readonly ConcurrentDictionary<string, LapState> _lapState =
            new ConcurrentDictionary<string, LapState>();

        // Derived channel "energy_lap": energy (% of tank) one car burned on one lap, from
        // the change in HH's cumulative energy_used_stint. HH writes a lap's energy rows
        // BEFORE that lap's flag / in-out rows, so the burn is held as pending and only
        // committed (tagged green or not) when the lap's time arrives, after its state.
        // If a lap time never comes (deduped identical time), the next energy row commits
        // it instead. A drop in energy_used_stint means a new stint: that lap's burn is the
        // new total (it's an out-lap, so green-only stats skip it anyway).
        public const string EnergyLapChannel = "energy_lap";
        private sealed class LapEnergy { public double? LastUsed; public double Pending; public bool HasPending; }
        private readonly ConcurrentDictionary<string, LapEnergy> _lapEnergy =
            new ConcurrentDictionary<string, LapEnergy>();

        // Per-car race log for the strategy tools (Strategy.cs): every lap with its state, the
        // race time at each line crossing (elapsed_s), and each pit stop HH reported. Whole
        // race, not capped: an 8-hour race is ~300 laps a car, a few hundred KB in all.
        private readonly ConcurrentDictionary<string, CarLog> _cars =
            new ConcurrentDictionary<string, CarLog>();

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
        public double[] History(string car, string channel, int window, bool greenOnly = false)
            => History(car, channel, window, greenOnly ? LapKind.Green : (LapKind?)null);

        /// <summary>As above, keeping only samples from laps of one kind (null = all).</summary>
        public double[] History(string car, string channel, int window, LapKind? only)
            => _history.TryGetValue(Key(car, channel), out SampleRing ring)
                ? ring.Snapshot(window, only)
                : Array.Empty<double>();

        /// <summary>The car currently at <paramref name="position"/> in class
        /// <paramref name="cls"/> (case-insensitive), from each car's latest "class" and
        /// "class_position" values. If two cars claim the same place (one hasn't crossed the
        /// line since being passed), the most recently updated wins. Null if none.</summary>
        public string ClassCarAt(string cls, int position)
        {
            var order = ClassOrder(cls);
            return position >= 1 && position <= order.Count ? order[position - 1] : null;
        }

        /// <summary>
        /// The class running order, each car once. HH sends a car's class position only when
        /// that car crosses the line, so just after a pass two cars claim the same place until
        /// the passed car crosses too. Sorting by claimed place, newest claim first, puts the
        /// passer ahead and pushes the passed car down one, with no gaps or repeats.
        /// </summary>
        public List<string> ClassOrder(string cls)
        {
            var claims = new List<(string Car, int Place, DateTime Utc)>();
            const string suffix = "|class_position";
            foreach (var kv in _values)
            {
                if (!kv.Key.EndsWith(suffix, StringComparison.Ordinal)) continue;
                if (!int.TryParse(kv.Value.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int p)) continue;
                string car = kv.Key.Substring(0, kv.Key.Length - suffix.Length);
                if (!TryGetByKey(Key(car, "class"), out Cell c)
                    || !string.Equals(c.Value, cls, StringComparison.OrdinalIgnoreCase)) continue;
                claims.Add((car, p, kv.Value.Utc));
            }
            return claims.OrderBy(x => x.Place).ThenByDescending(x => x.Utc).ThenBy(x => x.Car, StringComparer.Ordinal)
                         .Select(x => x.Car).ToList();
        }

        /// <summary>Is this car's current lap green-flag running (not yellow/red, not an
        /// in- or out-lap)? See LapState for the fallback rules.</summary>
        internal bool IsGreenNow(string car) => KindNow(car) == LapKind.Green;

        /// <summary>The kind of lap this car is on: green running, a yellow (full-course
        /// yellow, code 60 and the like, not an in- or out-lap), or anything else.</summary>
        internal LapKind KindNow(string car)
        {
            string flag = null;
            if (_lapState.TryGetValue(car, out LapState s))
            {
                if (s.InLap || s.OutLap) return LapKind.Other;
                flag = s.Flag;
            }
            if (flag == null && TryGetByKey(Key("*", "flag"), out Cell session)) flag = session.Value;
            if (flag == null || string.Equals(flag, "Green", StringComparison.OrdinalIgnoreCase)) return LapKind.Green;
            if (flag.IndexOf("Yellow", StringComparison.OrdinalIgnoreCase) >= 0
                || flag.IndexOf("Code", StringComparison.OrdinalIgnoreCase) >= 0
                || flag.IndexOf("Safety", StringComparison.OrdinalIgnoreCase) >= 0) return LapKind.Yellow;
            return LapKind.Other;
        }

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

        internal void NotifyTick()   // internal: tests drive the clock by hand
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
            if (current != _path) { _path = current; _offset = 0; _values.Clear(); _history.Clear(); _lapState.Clear(); _lapEnergy.Clear(); _cars.Clear(); ResetRestarts(); }
            if (!File.Exists(_path)) return;

            using (var fs = new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                // File replaced/truncated: re-read from the top. Drop history too so the
                // ring rebuilds cleanly from the file instead of double-counting rows.
                if (fs.Length < _offset) { _offset = 0; _history.Clear(); _lapState.Clear(); _lapEnergy.Clear(); _cars.Clear(); ResetRestarts(); }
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
            if (car == "*" && channel == "flag") { OnSessionFlag(value); return; }

            // Lap-state channels tag the samples that follow; they aren't samples themselves.
            switch (channel)
            {
                case "lap_flag": _lapState.GetOrAdd(car, _ => new LapState()).Flag = value; return;
                case "in_lap":   _lapState.GetOrAdd(car, _ => new LapState()).InLap = IsTrue(value); return;
                case "out_lap":  _lapState.GetOrAdd(car, _ => new LapState()).OutLap = IsTrue(value); return;
            }

            // Retain numeric samples for windowed stats; skip anything non-numeric or
            // non-finite so the reducers only ever see clean data.
            if (double.TryParse(value, NumberStyles.Any, CultureInfo.InvariantCulture, out double num)
                && !double.IsNaN(num) && !double.IsInfinity(num))
            {
                _history.GetOrAdd(key, _ => new SampleRing(HistoryCap)).Add(num, KindNow(car));
                if (channel == "energy_used_stint") OnEnergyUsed(car, num);
                else if (channel == "last_lap_s") { CommitLapEnergy(car); LogLap(car, num); }
                else if (channel == "elapsed_s") LogCrossing(car, num);
                else if (channel == "pit_lane_s") LogStop(car, num);
            }
        }

        // ---- restarts -------------------------------------------------------------------

        // The session flag as last seen, and the session time (s) at which it last went
        // green after a caution (yellow, code 60, red): the FCY model's restart covariate.
        private string _sessionFlag;
        private double _lastRestartS = double.NaN;

        /// <summary>Session time, s, of the last restart from a caution; NaN when there has
        /// been none this session.</summary>
        public double LastRestartS => _lastRestartS;

        private void ResetRestarts() { _sessionFlag = null; _lastRestartS = double.NaN; }

        private void OnSessionFlag(string flag)
        {
            bool caution = _sessionFlag != null && (Strategy.IsYellow(_sessionFlag)
                || _sessionFlag.IndexOf("Red", StringComparison.OrdinalIgnoreCase) >= 0);
            if (caution && Strategy.IsGreen(flag) && TryGetDouble("*", "session_time", out double t) && t >= 0)
                _lastRestartS = t;
            _sessionFlag = flag;
        }

        // ---- per-car race log -----------------------------------------------------------

        /// <summary>One completed lap of one car, with the state it was run in.</summary>
        public sealed class LapRecord
        {
            public int Lap;
            public double Time;
            public string Flag;          // the lap's own flag (lap_flag), else the session flag
            public bool InLap, OutLap;
            public int StintStart;       // stint_start_lap when the lap was reported (1 if none)
            public bool IsGreenRunning => !InLap && !OutLap && Strategy.IsGreen(Flag);
        }

        /// <summary>One pit stop as HH reported it.</summary>
        public sealed class PitStop
        {
            public int Lap;              // HH's lap number for the stop
            public double LaneS;         // pit in to pit out
            public double StopS = double.NaN;   // stationary; NaN if HH didn't say
            public bool? FuelOnly;       // null if HH didn't say
            public string Flag;          // track status at the stop
        }

        internal sealed class CarLog
        {
            public readonly object Gate = new object();
            public readonly SortedDictionary<int, LapRecord> Laps = new SortedDictionary<int, LapRecord>();
            public readonly SortedDictionary<int, double> Crossings = new SortedDictionary<int, double>();
            public readonly SortedDictionary<int, PitStop> Stops = new SortedDictionary<int, PitStop>();
        }

        private CarLog Log(string car) => _cars.GetOrAdd(car, _ => new CarLog());

        private int CurrentLap(string car) => TryGetDouble(car, "lap", out double l) ? (int)l : -1;

        private void LogLap(string car, double time)
        {
            int lap = CurrentLap(car);
            if (lap < 1 || time <= 0) return;
            _lapState.TryGetValue(car, out LapState s);
            string flag = s?.Flag;
            if (flag == null && TryGetByKey(Key("*", "flag"), out Cell session)) flag = session.Value;
            var rec = new LapRecord
            {
                Lap = lap,
                Time = time,
                Flag = flag,
                InLap = s?.InLap ?? false,
                OutLap = s?.OutLap ?? false,
                StintStart = TryGetDouble(car, "stint_start_lap", out double st) ? (int)st : 1,
            };
            CarLog log = Log(car);
            lock (log.Gate) log.Laps[lap] = rec;
        }

        private void LogCrossing(string car, double elapsed)
        {
            int lap = CurrentLap(car);
            if (lap < 0 || elapsed <= 0) return;
            CarLog log = Log(car);
            lock (log.Gate) log.Crossings[lap] = elapsed;
        }

        private void LogStop(string car, double lane)
        {
            if (!(lane > 0 && lane < 1800)) return;                 // HH's -1 / not finished
            if (!TryGetDouble(car, "pit_lap", out double l) || l < 1) return;
            var stop = new PitStop { Lap = (int)l, LaneS = lane };
            if (TryGetDouble(car, "pit_stop_s", out double s) && s > 0 && s < lane) stop.StopS = s;
            if (TryGetByKey(Key(car, "pit_fuel_only"), out Cell f)) stop.FuelOnly = IsTrue(f.Value);
            if (TryGetByKey(Key(car, "pit_flag"), out Cell fl)) stop.Flag = fl.Value;
            CarLog log = Log(car);
            lock (log.Gate) log.Stops[stop.Lap] = stop;          // a resent stop replaces itself
        }

        /// <summary>Every car seen in the race log.</summary>
        public List<string> LoggedCars() => _cars.Keys.ToList();

        /// <summary>A copy of one car's completed laps, oldest first.</summary>
        public List<LapRecord> Laps(string car)
        {
            if (!_cars.TryGetValue(car, out CarLog log)) return new List<LapRecord>();
            lock (log.Gate) return log.Laps.Values.ToList();
        }

        /// <summary>A copy of one car's line crossings: lap -> race time (s).</summary>
        public SortedDictionary<int, double> Crossings(string car)
        {
            if (!_cars.TryGetValue(car, out CarLog log)) return new SortedDictionary<int, double>();
            lock (log.Gate) return new SortedDictionary<int, double>(log.Crossings);
        }

        /// <summary>A copy of one car's pit stops as HH reported them, oldest first.</summary>
        public List<PitStop> Stops(string car)
        {
            if (!_cars.TryGetValue(car, out CarLog log)) return new List<PitStop>();
            lock (log.Gate) return log.Stops.Values.ToList();
        }

        /// <summary>A car's class, or null.</summary>
        public string ClassOf(string car) => TryGetByKey(Key(car, "class"), out Cell c) ? c.Value : null;

        /// <summary>Latest values of a per-name channel family for one car, e.g. prefix
        /// "drive_s:" gives { "Jack Aitken" -> "1234.5", ... }.</summary>
        public Dictionary<string, string> Family(string car, string prefix)
        {
            string start = car + "|" + prefix;
            var result = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var kv in _values)
                if (kv.Key.StartsWith(start, StringComparison.Ordinal))
                    result[kv.Key.Substring(start.Length)] = kv.Value.Value;
            return result;
        }

        private void OnEnergyUsed(string car, double used)
        {
            LapEnergy e = _lapEnergy.GetOrAdd(car, _ => new LapEnergy());
            if (e.HasPending) CommitLapEnergy(car);              // previous lap had no lap time
            e.Pending = e.LastUsed is double prev && used >= prev ? used - prev : used;
            e.LastUsed = used;
            e.HasPending = true;
        }

        private void CommitLapEnergy(string car)
        {
            if (!_lapEnergy.TryGetValue(car, out LapEnergy e) || !e.HasPending) return;
            e.HasPending = false;
            string key = Key(car, EnergyLapChannel);
            _values[key] = new Cell
            {
                Value = e.Pending.ToString("R", CultureInfo.InvariantCulture),
                Utc = DateTime.UtcNow,
            };
            _history.GetOrAdd(key, _ => new SampleRing(HistoryCap)).Add(e.Pending, KindNow(car));
        }

        private static bool IsTrue(string v)
            => string.Equals(v, "True", StringComparison.OrdinalIgnoreCase) || v == "1";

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
            private readonly LapKind[] _kind;   // the kind of lap each sample was taken on
            private readonly object _gate = new object();
            private int _count;   // number of valid entries (<= capacity)
            private int _head;    // index the next Add writes to

            public SampleRing(int capacity) { _buf = new double[capacity]; _kind = new LapKind[capacity]; }

            public void Add(double value, LapKind kind = LapKind.Green)
            {
                lock (_gate)
                {
                    _buf[_head] = value;
                    _kind[_head] = kind;
                    _head = (_head + 1) % _buf.Length;
                    if (_count < _buf.Length) _count++;
                }
            }

            /// <summary>Newest <paramref name="window"/> samples, oldest-&gt;newest.
            /// window &lt;= 0 (or larger than what's retained) returns everything held.
            /// <paramref name="only"/> keeps one kind of lap and still returns up to
            /// <paramref name="window"/> of the newest of that kind.</summary>
            public double[] Snapshot(int window, LapKind? only = null)
            {
                lock (_gate)
                {
                    var newestFirst = new List<double>();
                    int limit = window <= 0 ? _count : Math.Min(window, _count);
                    for (int i = 0; i < _count && newestFirst.Count < limit; i++)
                    {
                        int idx = (_head - 1 - i) % _buf.Length;
                        if (idx < 0) idx += _buf.Length;
                        if (only is LapKind k && _kind[idx] != k) continue;
                        newestFirst.Add(_buf[idx]);
                    }
                    newestFirst.Reverse();
                    return newestFirst.ToArray();
                }
            }
        }
    }
}
