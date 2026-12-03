using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Threading;

namespace HHTiming.JournalPlugin
{
    /// <summary>
    /// Owns journal.csv. Any thread calls Enqueue(); a background timer flushes to
    /// disk once a second (append-only, retry on a transient IO lock). Writes a
    /// heartbeat row every 5 s so downstream can tell the feed is alive.
    ///
    /// Journal columns (frozen forever):  seq, ts_utc, source, car, channel, value
    /// </summary>
    public class JournalAppender : IDisposable
    {
        private const string Header = "seq,ts_utc,source,car,channel,value";

        private readonly string _path;
        private readonly string _errorLog;
        private readonly string _discoveryLog;
        private readonly ConcurrentQueue<string> _queue = new ConcurrentQueue<string>();

        // Rows pulled off the queue but not yet confirmed written. They live here -
        // not in local scope - so a failed flush never loses or reorders them: the
        // next tick re-attempts the SAME batch before any newer rows.
        private readonly List<string> _pending = new List<string>();

        private readonly Timer _flushTimer;
        private readonly Timer _heartbeatTimer;
        private readonly object _flushLock = new object();
        private readonly HashSet<string> _discovered = new HashSet<string>();
        private readonly Dictionary<string, HashSet<string>> _valueSeen = new Dictionary<string, HashSet<string>>();

        // Error log de-dup: record each DISTINCT failure once (so a second, different fault
        // during a long soak is never hidden), but never spam a recurring one. Bounded.
        private readonly HashSet<string> _loggedSignatures = new HashSet<string>();
        private readonly object _logLock = new object();
        private long _suppressedCount;
        private const int MaxDistinctErrors = 64;

        private long _seq;

        public JournalAppender(string sessionFolder)
        {
            Directory.CreateDirectory(sessionFolder);
            _path = Path.Combine(sessionFolder, "journal.csv");
            _errorLog = Path.Combine(sessionFolder, "plugin-errors.log");
            _discoveryLog = Path.Combine(sessionFolder, "discovery.log");

            if (!File.Exists(_path))
                File.WriteAllText(_path, Header + "\r\n");

            _flushTimer = new Timer(_ => Flush(), null, 1000, 1000);
            _heartbeatTimer = new Timer(
                _ => Enqueue("hh", "*", "plugin_heartbeat", DateTime.UtcNow.ToString("o")),
                null, 5000, 5000);
        }

        /// <summary>Full path to this session's journal.csv. Housekeeping reads it to know
        /// which journal is live, so it never compresses or deletes the active one.</summary>
        public string JournalPath => _path;

        public void Enqueue(string source, string car, string channel, string value)
        {
            long seq = Interlocked.Increment(ref _seq);
            string ts = DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture);
            _queue.Enqueue(seq + "," + ts + "," + source + "," + car + "," + channel + "," + value);
        }

        private void Flush()
        {
            lock (_flushLock)
            {
                // Move queued rows into _pending (append preserves seq order). _pending
                // may already hold rows a previous tick failed to write.
                while (_queue.TryDequeue(out string line)) _pending.Add(line);
                if (_pending.Count == 0) return;

                for (int attempt = 0; attempt < 3; attempt++)
                {
                    try
                    {
                        using (var w = new StreamWriter(_path, append: true))
                            foreach (string line in _pending)
                                w.WriteLine(line);
                        _pending.Clear();           // only on a confirmed write
                        return;
                    }
                    catch (IOException) when (attempt < 2)
                    {
                        Thread.Sleep(50);           // file briefly locked; retry same batch
                    }
                    catch (Exception ex)
                    {
                        LogError(ex);                // keep _pending; next tick retries it
                        return;
                    }
                }
                // Three IO failures in a row: leave _pending intact for the next tick.
            }
        }

        /// <summary>
        /// Record a failure, never throwing onward. Each DISTINCT error (by type + message)
        /// is written once with the running count of repeats swallowed so far; identical
        /// repeats are counted but not re-written. This keeps a second, different fault from
        /// being hidden by a first (the old "log once, then silent forever" bug) while never
        /// spamming a recurring one. The distinct-signature set is capped so a fault whose
        /// message embeds varying data can't grow it without bound.
        /// </summary>
        public void LogError(Exception ex)
        {
            try
            {
                string sig = ex.GetType().FullName + ": " + (ex.Message ?? "");
                bool isNew;
                long suppressed;
                lock (_logLock)
                {
                    isNew = _loggedSignatures.Count < MaxDistinctErrors && _loggedSignatures.Add(sig);
                    if (!isNew) { _suppressedCount++; return; }   // already on record -> count, don't re-log
                    suppressed = _suppressedCount;
                }
                File.AppendAllText(_errorLog, DateTime.UtcNow.ToString("o")
                    + " [" + suppressed + " repeats suppressed so far] " + ex + "\r\n");
            }
            catch { /* nothing safe left to do */ }
        }

        /// <summary>
        /// Discovery mode: dump every property of each message type the FIRST time we
        /// see it, with a sample value. Flip "discovery": true in channels.json, run
        /// a replay, then read discovery.log to find the real type/property names.
        /// </summary>
        public void LogDiscovery(string type, object message, string car)
        {
            bool first;
            lock (_discovered) first = _discovered.Add(type);
            try
            {
                var lines = new System.Text.StringBuilder();
                foreach (var p in message.GetType().GetProperties())
                {
                    object v = null;
                    try { v = p.GetValue(message); } catch { /* ignore unreadable props */ }
                    if (first)
                        lines.Append(type + "\t" + p.Name + "\t" + p.PropertyType.Name + "\t" + v + "\r\n");

                    // Many fields are empty early (e.g. energy averages before a lap is done).
                    // Also record the FIRST non-empty value of each field, and up to 12 distinct
                    // values of an enum, so the log shows what HH eventually fills in.
                    if (v == null || p.Name == "ItemID") continue;
                    string s = Convert.ToString(v, CultureInfo.InvariantCulture);
                    if (string.IsNullOrEmpty(s) || s == "1.7976931348623157E+308" || s == "-1") continue;
                    string key = type + "." + p.Name;
                    bool log;
                    lock (_discovered)
                    {
                        if (!_valueSeen.TryGetValue(key, out HashSet<string> seen))
                            _valueSeen[key] = seen = new HashSet<string>();
                        log = seen.Count < (p.PropertyType.IsEnum ? 12 : 1) && seen.Add(s);
                    }
                    if (log)
                        lines.Append("VALUE\t" + type + "\t" + p.Name + "\t" + s + "\tcar=" + car
                                     + "\t" + DateTime.UtcNow.ToString("HH:mm:ss") + "\r\n");
                }
                if (lines.Length > 0) File.AppendAllText(_discoveryLog, lines.ToString());
            }
            catch { /* discovery is a dev aid; never let it matter */ }
        }

        public void Dispose()
        {
            _flushTimer?.Dispose();
            _heartbeatTimer?.Dispose();
            Flush();
        }
    }
}
