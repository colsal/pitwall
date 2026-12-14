using System;
using System.Collections.Generic;
using System.IO;

using HHTiming.Core.Definitions.UIUpdate.Database;
using HHTiming.Core.Definitions.UIUpdate.Implementations;
using HHTiming.Core.Definitions.UIUpdate.Implementations.Messages;
using HHTiming.Core.Definitions.UIUpdate.Interfaces;

namespace HHTiming.JournalPlugin
{
    /// <summary>
    /// Headless control. HH broadcasts EVERY live message to ReceiveUIUpdateMessage.
    /// We look the message type up in channels.json, read the requested property by
    /// name, and queue a journal row. No UI - there is nothing here to break.
    ///
    /// Two rules keep this race-safe:
    ///   1. Never throw back into HH   (try/catch swallow + log once).
    ///   2. Never block               (queue + background flush live in JournalAppender).
    ///
    /// Session rolling: HH constructs this plugin once and reuses it across every
    /// session played in one HH instance (confirmed at the rig - it does NOT rebuild
    /// per session). So when a new race loads we must start a fresh journal ourselves,
    /// or the new race inherits the previous race's stale rows. We do that on HH's
    /// "new session" signal (see IsSessionReset / RollSession) - never relying on the
    /// operator to restart HH, which they almost never do between back-to-back races.
    /// </summary>
    public class JournalWriter : IUIUpdateControl
    {
        // Mutable: a session roll swaps this for a fresh appender (new folder). Reads
        // happen on HH's threads, the swap under _lock; volatile makes the swap visible.
        private volatile JournalAppender _appender;
        private readonly ChannelMap _map;
        private readonly Func<JournalAppender> _newSession;   // opens a fresh journal + repoints current.txt
        private readonly EnergyReader _energy;                // pulls GTP energy off HH's live model (experimental)
        private readonly Guid _id = Guid.NewGuid();

        // Only write a row when a value actually changes -> a small, readable journal.
        private readonly Dictionary<string, string> _last = new Dictionary<string, string>();

        // One lock guards the trio that a roll mutates together: the dedup map, the
        // active appender, and whether the current session has produced real data.
        private readonly object _lock = new object();

        // Has the CURRENT session emitted at least one captured (non-heartbeat) row?
        // Gates rolling so we never abandon an empty journal (see RollSession).
        private bool _currentSessionHasData;

        public JournalWriter(JournalAppender appender, ChannelMap map, Func<JournalAppender> newSession)
        {
            _appender = appender;
            _map = map;
            _newSession = newSession;
            _energy = new EnergyReader(map.Energy, EmitEnergy,
                                       ex => _appender?.LogError(ex), WriteEnergyDiagnostic);
        }

        /// <summary>Every live message for every car lands here.</summary>
        public void ReceiveUIUpdateMessage(IUIUpdateMessage message)
        {
            try
            {
                // A new session/race loading in the SAME HH instance (the operator did
                // not restart HH - the common back-to-back case) fires this. Roll to a
                // fresh journal BEFORE capturing so the new race never inherits stale rows.
                if (IsSessionReset(message)) RollSession();
                Capture(message, (message as BaseUIUpdateMessage)?.ItemID);
            }
            catch (Exception ex) { _appender.LogError(ex); }   // never crash HH
        }

        /// <summary>Session clock / flag state arrive here (HH calls this on a timer).</summary>
        public void PaintControl(SessionStatusUIUpdateMessage session, bool flashFlag)
        {
            // Session rolling is driven from ReceiveUIUpdateMessage (the ResetUIUpdateMessage
            // signal), not from here - this path only carries the live session-wide values.
            try { Capture(session, "*"); }                    // "*" = session-wide, not a car
            catch (Exception ex) { _appender.LogError(ex); }

            // The session clock tick is also our cadence to sample GTP energy off HH's live
            // model (energy is not on the message bus). No-op unless energy.enabled in config.
            try { _energy.Tick(); }
            catch (Exception ex) { _appender.LogError(ex); }
        }

        /// <summary>Energy rows from EnergyReader funnel through the same dedup + enqueue path
        /// as message channels, so they share the "only-on-change" rule and the active appender.</summary>
        private void EmitEnergy(string car, string channel, string value)
        {
            if (string.IsNullOrEmpty(car) || string.IsNullOrEmpty(channel) || value == null) return;
            string key = car + "|" + channel;
            lock (_lock)
            {
                if (_last.TryGetValue(key, out string prev) && prev == value) return;
                _last[key] = value;
                _appender.Enqueue("hh", car, channel, value);
                _currentSessionHasData = true;
            }
        }

        /// <summary>Best-effort energy-probe.log next to the live journal (dev aid; never throws).</summary>
        private void WriteEnergyDiagnostic(string text)
        {
            try
            {
                string folder = Path.GetDirectoryName(_appender.JournalPath);
                if (string.IsNullOrEmpty(folder)) return;
                File.AppendAllText(Path.Combine(folder, "energy-probe.log"),
                    DateTime.UtcNow.ToString("o") + " " + text + "\r\n");
            }
            catch { /* diagnostics must never matter */ }
        }

        private void Capture(object message, string car)
        {
            if (message == null) return;
            string type = message.GetType().Name;             // e.g. "LapUIUpdateMessage"
            string carKey = string.IsNullOrEmpty(car) ? "*" : car;

            if (_map.Discovery) _appender.LogDiscovery(type, message, carKey);

            IReadOnlyList<ChannelDef> defs = _map.For(type);
            if (defs.Count == 0) return;                      // unmapped type -> hot path stays lock-free

            lock (_lock)
            {
                foreach (ChannelDef def in defs)
                {
                    if (!ChannelMap.Matches(message, def)) continue;
                    string value = ChannelMap.ReadValue(message, def.Property);
                    if (value == null) continue;              // property absent -> skip quietly
                    string channel = ChannelMap.ResolveChannel(message, def);
                    if (channel == null) continue;            // "{Property}" in the name had no value

                    string key = carKey + "|" + channel;
                    if (_last.TryGetValue(key, out string prev) && prev == value) continue;

                    _last[key] = value;
                    _appender.Enqueue("hh", carKey, channel, value);
                    // Only a row for a real car counts. HH fires session-wide placeholders
                    // (time_remaining=-1, session_time=-1, flag=Green) on every reset while a
                    // replay loads; counting those split one load into several tiny journals.
                    if (carKey != "*") _currentSessionHasData = true;
                }
            }
        }

        /// <summary>
        /// HH broadcasts a ResetUIUpdateMessage with ItemID="All" when it loads a new
        /// session (confirmed in discovery-iwtc.log). That is our session-roll trigger:
        /// it fires WITHOUT the operator restarting HH. (If a rig ever shows it not
        /// firing on some load path, the documented fallback is to also roll on a change
        /// of a populated SessionStatusUIUpdateMessage.SessionID.)
        /// </summary>
        private static bool IsSessionReset(IUIUpdateMessage message)
            => message.GetType().Name == "ResetUIUpdateMessage"
               && string.Equals((message as BaseUIUpdateMessage)?.ItemID, "All",
                                 StringComparison.OrdinalIgnoreCase);

        /// <summary>
        /// Start a fresh journal folder and repoint current.txt at it, so a new race
        /// gets a clean file. Reliability rules baked in:
        ///   - Only roll if the CURRENT session actually produced data. This drops the
        ///     Reset HH fires at plugin load (before any laps) and any duplicate/rapid
        ///     Resets, so we never spew empty folders or split one race across two.
        ///   - If opening the new session fails (disk error), keep writing to the
        ///     current one - a failed roll must never stop the feed.
        ///   - Swap the appender under lock, dispose the old one AFTER the swap, so no
        ///     in-flight row is lost or written to a disposed appender.
        /// </summary>
        private void RollSession()
        {
            JournalAppender old;
            lock (_lock)
            {
                if (!_currentSessionHasData) return;

                JournalAppender next;
                try { next = _newSession(); }
                catch (Exception ex) { _appender.LogError(ex); return; }   // keep the current feed alive

                old = _appender;
                _appender = next;
                _last.Clear();                 // no stale-value suppression across the boundary
                _currentSessionHasData = false;
            }
            old.Dispose();                     // flush + stop timers AFTER the swap
        }

        /// <summary>Final flush on HH shutdown. Safe to call once.</summary>
        public void Shutdown()
        {
            lock (_lock) { _appender?.Dispose(); }
        }

        // ---- IUIUpdateControl plumbing --------------------------------------
        public Guid ControlID => _id;
        public bool ReinitializationFlag { get; set; }
        public bool UseBulkInitialization => false;

        // Headless: we never paint UI, so HH may call us on any thread - we only enqueue.
        public bool RunsInUIThread => false;

        // True opts us in to PaintControl, which is how HH delivers the session clock
        // and flag state (SessionStatusUIUpdateMessage). Those are Phase-1 channels, so
        // we need it. If a headless control misbehaves at the rig, this is the one-line
        // flip to test (see bridge-development-plan T4).
        public bool RequiresPaint => true;

        public List<IUIUpdateMessage> BroadcastUIUpdateMessages() => null;
        public DatabaseRequest[] GetDatabaseRequests() => null;
        public List<IUIDbMessage> GetDatabaseMessages() => null;
        public List<IUIUpdateMessage> GetInitializationMessages(Guid targetControlID) => null;
    }
}
