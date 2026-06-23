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
        private readonly Timer _flushTimer;
        private readonly Timer _heartbeatTimer;
        private readonly object _flushLock = new object();
        private readonly HashSet<string> _discovered = new HashSet<string>();

        private long _seq;
        private bool _errorLogged;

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

        public void Enqueue(string source, string car, string channel, string value)
        {
            long seq = Interlocked.Increment(ref _seq);
            string ts = DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture);
            _queue.Enqueue(seq + "," + ts + "," + source + "," + car + "," + channel + "," + value);
        }

        private void Flush()
        {
            if (_queue.IsEmpty) return;
            lock (_flushLock)
            {
                for (int attempt = 0; attempt < 3; attempt++)
                {
                    try
                    {
                        using (var w = new StreamWriter(_path, append: true))
                            while (_queue.TryDequeue(out string line))
                                w.WriteLine(line);
                        return;
                    }
                    catch (IOException) { Thread.Sleep(50); } // file briefly locked; retry
                    catch (Exception ex) { LogOnce(ex); return; }
                }
            }
        }

        /// <summary>First error only - we never spam, and never throw onward.</summary>
        public void LogOnce(Exception ex)
        {
            if (_errorLogged) return;
            _errorLogged = true;
            try { File.AppendAllText(_errorLog, DateTime.UtcNow.ToString("o") + " " + ex + "\r\n"); }
            catch { /* nothing safe left to do */ }
        }

        /// <summary>
        /// Discovery mode: dump every property of each message type the FIRST time we
        /// see it, with a sample value. Flip "discovery": true in channels.json, run
        /// a replay, then read discovery.log to find the real type/property names.
        /// </summary>
        public void LogDiscovery(string type, object message)
        {
            lock (_discovered) { if (!_discovered.Add(type)) return; }
            try
            {
                foreach (var p in message.GetType().GetProperties())
                {
                    object v = null;
                    try { v = p.GetValue(message); } catch { /* ignore unreadable props */ }
                    File.AppendAllText(_discoveryLog,
                        type + "\t" + p.Name + "\t" + p.PropertyType.Name + "\t" + v + "\r\n");
                }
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
