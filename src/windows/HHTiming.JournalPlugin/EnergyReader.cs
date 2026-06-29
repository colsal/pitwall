using System;
using System.Collections;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;

namespace HHTiming.JournalPlugin
{
    /// <summary>
    /// Pulls GTP hybrid energy out of HH's LIVE data model and feeds it to the journal.
    ///
    /// Why this exists (SDK audit, 2026-06-29): energy-in-MJ is NOT broadcast as an
    /// IUIUpdateMessage, so the normal channels.json message path can never see it. It
    /// lives on HH's in-process scoreboard (`DataDistribution.DataScoreboard`, with a
    /// per-car `ListOfCars`), populated by HH's IMSA telemetry reader. There is no
    /// supported plugin API to reach that object, so we locate it by scanning static
    /// roots of the loaded HH assemblies - in-process reflection, no compile dependency
    /// on HHTiming.Core, version-tolerant.
    ///
    /// This is EXPERIMENTAL and OFF by default (energy.enabled in channels.json). It is
    /// written to be impossible to harm the bridge:
    ///   * every reflection call is guarded; any failure just yields no energy rows.
    ///   * the one expensive step (the static-root scan) runs on a background thread, so
    ///     HH's calling thread is never blocked.
    ///   * in diagnostic mode it writes energy-probe.log ONCE, describing exactly which
    ///     object and which property shapes it found - so a telemetry-ON rig run tells us
    ///     how to read the values (e.g. how to get MJ out of a TimeDataType) instead of
    ///     guessing. Promotion to a confirmed value path is then a tiny change.
    /// </summary>
    internal sealed class EnergyReader
    {
        private readonly EnergyConfig _cfg;
        private readonly Action<string, string, string> _emit;   // (car, channel, value)
        private readonly Action<Exception> _onError;
        private readonly Action<string> _diagnostic;             // append a line to energy-probe.log

        private long _lastPollTicks;          // throttle (Stopwatch-free; uses DateTime ticks)
        private int _locateState;             // 0=not started, 1=in progress, 2=done (found or gave up)
        private object _scoreboard;           // the located DataScoreboard, or null
        private bool _diagnosticWritten;

        public EnergyReader(EnergyConfig cfg,
                            Action<string, string, string> emit,
                            Action<Exception> onError,
                            Action<string> diagnostic)
        {
            _cfg = cfg;
            _emit = emit;
            _onError = onError;
            _diagnostic = diagnostic;
        }

        /// <summary>Called on HH's PaintControl tick. Cheap and non-blocking: throttles,
        /// kicks the one-time locate to a background thread, and reads cars once located.</summary>
        public void Tick()
        {
            if (!_cfg.Enabled) return;

            long now = DateTime.UtcNow.Ticks;
            double sincePoll = (now - Interlocked.Read(ref _lastPollTicks)) / (double)TimeSpan.TicksPerSecond;
            if (sincePoll < Math.Max(0.1, _cfg.PollSeconds)) return;
            Interlocked.Exchange(ref _lastPollTicks, now);

            object board = _scoreboard;
            if (board == null)
            {
                // Locate exactly once, off HH's thread (the scan can touch thousands of types).
                if (Interlocked.CompareExchange(ref _locateState, 1, 0) == 0)
                {
                    var t = new Thread(LocateInBackground)
                    { IsBackground = true, Name = "PitwallEnergyLocate", Priority = ThreadPriority.BelowNormal };
                    t.Start();
                }
                return;
            }

            try { ReadCars(board); }
            catch (Exception ex) { _onError?.Invoke(ex); }
        }

        private void LocateInBackground()
        {
            try { _scoreboard = LocateScoreboard(); }
            catch (Exception ex) { _onError?.Invoke(ex); }
            finally
            {
                Interlocked.Exchange(ref _locateState, 2);
                if (_scoreboard == null) SafeDiag("energy: live scoreboard NOT found via static-root scan; " +
                                                  "energy capture unavailable in this HH build/session.");
            }
        }

        // Scan static fields/properties of loaded HH assemblies for a live DataScoreboard,
        // or a DataDistribution / UIUpdateMessageManager that exposes one. First hit wins.
        private object LocateScoreboard()
        {
            foreach (Assembly asm in AppDomain.CurrentDomain.GetAssemblies())
            {
                string an = asm.GetName().Name ?? "";
                if (!an.StartsWith("HHTiming", StringComparison.Ordinal) &&
                    !an.StartsWith("HHDev", StringComparison.Ordinal)) continue;

                Type[] types;
                try { types = asm.GetTypes(); } catch { continue; }

                foreach (Type t in types)
                {
                    object found = ScanStaticMembers(t);
                    if (found != null) return found;
                }
            }
            return null;
        }

        private object ScanStaticMembers(Type t)
        {
            const BindingFlags F = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static;
            try
            {
                foreach (FieldInfo f in t.GetFields(F))
                {
                    object board = AsScoreboard(SafeGet(() => f.GetValue(null)));
                    if (board != null) return board;
                }
                foreach (PropertyInfo p in t.GetProperties(F))
                {
                    if (p.GetIndexParameters().Length != 0) continue;
                    object board = AsScoreboard(SafeGet(() => p.GetValue(null)));
                    if (board != null) return board;
                }
            }
            catch { /* unreadable type -> skip */ }
            return null;
        }

        // Accept a DataScoreboard directly, or unwrap a DataDistribution/UIUpdateMessageManager.
        private static object AsScoreboard(object v)
        {
            if (v == null) return null;
            string tn = v.GetType().Name;
            if (tn == "DataScoreboard") return v;
            if (tn == "DataDistribution" || tn == "UIUpdateMessageManager")
            {
                object board = SafeGet(() => v.GetType().GetProperty("DataScoreboard")?.GetValue(v));
                if (board != null && board.GetType().Name == "DataScoreboard") return board;
            }
            return null;
        }

        private void ReadCars(object scoreboard)
        {
            object listObj = SafeGet(() => scoreboard.GetType().GetProperty("ListOfCars")?.GetValue(scoreboard));
            if (listObj is not IEnumerable cars) return;

            // Snapshot to avoid "collection modified" while HH mutates the live list.
            object[] snapshot;
            try { snapshot = cars.Cast<object>().ToArray(); } catch { return; }

            foreach (object car in snapshot)
            {
                if (car == null) continue;
                string carId = FirstString(car, "CarID", "ItemID", "CarNumber", "Number");
                if (string.IsNullOrEmpty(carId)) continue;

                foreach (var kv in _cfg.Channels)
                {
                    object raw = SafeGet(() => GetMember(car, kv.Key));
                    if (raw == null) continue;
                    string val = Numberish(raw);
                    if (val != null) _emit?.Invoke(carId, kv.Value, val);
                }

                MaybeWriteDiagnostic(car, carId);
            }
        }

        // ---- value extraction ------------------------------------------------

        // Turn a scoreboard value into a journal-safe number string. Primitives convert
        // directly; HH wrappers (e.g. TimeDataType) are unwrapped by probing common numeric
        // members. Returns null if nothing numeric is found (diagnostic mode reveals the shape).
        internal static string Numberish(object v)
        {
            if (v == null) return null;
            Type t = v.GetType();
            if (t.IsPrimitive || v is decimal)
            {
                double d = Convert.ToDouble(v, CultureInfo.InvariantCulture);
                if (double.IsNaN(d) || double.IsInfinity(d) || d >= 1e300) return null;  // HH "unset" sentinels
                return d.ToString("0.###", CultureInfo.InvariantCulture);
            }
            if (v is string s) return s.Replace(',', ' ').Replace('\r', ' ').Replace('\n', ' ');

            foreach (string member in new[] { "Value", "TimeInSeconds", "Seconds", "Time", "DoubleValue", "MJ" })
            {
                object inner = SafeGet(() => GetMember(v, member));
                if (inner != null && (inner.GetType().IsPrimitive || inner is decimal))
                {
                    double d = Convert.ToDouble(inner, CultureInfo.InvariantCulture);
                    if (double.IsNaN(d) || double.IsInfinity(d) || d >= 1e300) return null;
                    return d.ToString("0.###", CultureInfo.InvariantCulture);
                }
            }
            return null;
        }

        private void MaybeWriteDiagnostic(object car, string carId)
        {
            if (!_cfg.Diagnostic || _diagnosticWritten) return;
            _diagnosticWritten = true;   // one car is enough to learn the shapes
            try
            {
                var sb = new StringBuilder();
                sb.AppendLine("energy-probe: located DataScoreboard; sample car " + carId + " (" + car.GetType().Name + ")");
                foreach (var kv in _cfg.Channels)
                {
                    object raw = SafeGet(() => GetMember(car, kv.Key));
                    if (raw == null) { sb.AppendLine("   " + kv.Key + " -> (member not found on car)"); continue; }
                    sb.AppendLine("   " + kv.Key + " : type=" + raw.GetType().Name
                                  + " toString=" + SafeStr(raw) + " numberish=" + (Numberish(raw) ?? "<none>"));
                    // If it's a wrapper, list its numeric members so we know how to extract MJ.
                    if (!raw.GetType().IsPrimitive && raw is not string)
                        foreach (var m in NumericMembers(raw)) sb.AppendLine("        ." + m);
                }
                _diagnostic?.Invoke(sb.ToString());
            }
            catch (Exception ex) { _onError?.Invoke(ex); }
        }

        // ---- small guarded reflection helpers --------------------------------

        private static object GetMember(object obj, string name)
        {
            Type t = obj.GetType();
            PropertyInfo p = t.GetProperty(name, BindingFlags.Public | BindingFlags.Instance);
            if (p != null && p.GetIndexParameters().Length == 0) return p.GetValue(obj);
            FieldInfo f = t.GetField(name, BindingFlags.Public | BindingFlags.Instance);
            return f?.GetValue(obj);
        }

        private static string FirstString(object obj, params string[] names)
        {
            foreach (string n in names)
            {
                object v = SafeGet(() => GetMember(obj, n));
                if (v is string s && !string.IsNullOrEmpty(s)) return s;
                if (v != null && v is not string) { string str = SafeStr(v); if (!string.IsNullOrEmpty(str)) return str; }
            }
            return null;
        }

        private static System.Collections.Generic.IEnumerable<string> NumericMembers(object v)
        {
            Type t = v.GetType();
            foreach (var p in t.GetProperties(BindingFlags.Public | BindingFlags.Instance))
                if (p.GetIndexParameters().Length == 0 && (p.PropertyType.IsPrimitive || p.PropertyType == typeof(decimal)))
                    yield return p.Name + "=" + SafeStr(SafeGet(() => p.GetValue(v)));
            foreach (var f in t.GetFields(BindingFlags.Public | BindingFlags.Instance))
                if (f.FieldType.IsPrimitive || f.FieldType == typeof(decimal))
                    yield return f.Name + "=" + SafeStr(SafeGet(() => f.GetValue(v)));
        }

        private static object SafeGet(Func<object> f) { try { return f(); } catch { return null; } }
        private static string SafeStr(object v) { try { return Convert.ToString(v, CultureInfo.InvariantCulture); } catch { return "?"; } }
        private void SafeDiag(string s) { try { _diagnostic?.Invoke(s); } catch { } }
    }
}
