using System;
using System.Collections.Concurrent;
using System.IO;
using System.Threading;

namespace Pitwall.Addin
{
    /// <summary>
    /// Tails journal.csv on a 1-second poll and keeps the latest value for every
    /// (car, channel). Polling a local file is deliberately simple and reliable -
    /// no FileSystemWatcher edge cases (missed events, network paths). Raises
    /// Changed when a value updates so subscribed cells refresh.
    /// </summary>
    public class JournalReader
    {
        public struct Cell { public string Value; public DateTime Utc; }

        private readonly ConcurrentDictionary<string, Cell> _values =
            new ConcurrentDictionary<string, Cell>();
        private Thread _thread;
        private volatile bool _running;
        private string _path;
        private long _offset;

        /// <summary>Fires with the "car|channel" key whose value just changed.</summary>
        public event Action<string> Changed;

        public DateTime LastHeartbeatUtc { get; private set; } = DateTime.MinValue;

        public string Key(string car, string channel) => car + "|" + channel;

        public bool TryGetByKey(string key, out Cell cell) => _values.TryGetValue(key, out cell);

        public void Start()
        {
            _running = true;
            _thread = new Thread(Loop) { IsBackground = true, Name = "PitwallJournalReader" };
            _thread.Start();
        }

        public void Stop() => _running = false;

        private void Loop()
        {
            while (_running)
            {
                try { Poll(); } catch { /* never die; retry next tick */ }
                Thread.Sleep(1000);
            }
        }

        private void Poll()
        {
            string current = ResolvePath();
            if (current == null) return;

            if (current != _path) { _path = current; _offset = 0; } // new session -> full re-read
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

        private void Apply(string line)
        {
            // seq,ts_utc,source,car,channel,value
            string[] p = line.Split(',');
            if (p.Length < 6 || p[0] == "seq") return;            // header / malformed -> ignore

            string car = p[3], channel = p[4], value = p[5];

            if (channel == "plugin_heartbeat") { LastHeartbeatUtc = DateTime.UtcNow; return; }

            string key = Key(car, channel);
            _values[key] = new Cell { Value = value, Utc = DateTime.UtcNow };
            Changed?.Invoke(key);
        }

        /// <summary>
        /// Find the active journal. The plugin writes
        /// Documents\HH Timing\Journals\current.txt pointing at the live journal.csv;
        /// fall back to the newest folder if the pointer is missing.
        /// </summary>
        private string ResolvePath()
        {
            try
            {
                string root = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                    "HH Timing", "Journals");

                string pointer = Path.Combine(root, "current.txt");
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
