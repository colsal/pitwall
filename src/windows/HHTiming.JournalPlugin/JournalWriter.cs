using System;
using System.Collections.Generic;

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
    /// </summary>
    public class JournalWriter : IUIUpdateControl
    {
        private readonly JournalAppender _appender;
        private readonly ChannelMap _map;
        private readonly Guid _id = Guid.NewGuid();

        // Only write a row when a value actually changes -> a small, readable journal.
        private readonly Dictionary<string, string> _last = new Dictionary<string, string>();
        private readonly object _lastLock = new object();

        public JournalWriter(JournalAppender appender, ChannelMap map)
        {
            _appender = appender;
            _map = map;
        }

        /// <summary>Every live message for every car lands here.</summary>
        public void ReceiveUIUpdateMessage(IUIUpdateMessage message)
        {
            try { Capture(message, (message as BaseUIUpdateMessage)?.ItemID); }
            catch (Exception ex) { _appender.LogOnce(ex); }   // never crash HH
        }

        /// <summary>Session clock / flag state arrive here (HH calls this on a timer).</summary>
        public void PaintControl(SessionStatusUIUpdateMessage session, bool flashFlag)
        {
            try { Capture(session, "*"); }                    // "*" = session-wide, not a car
            catch (Exception ex) { _appender.LogOnce(ex); }
        }

        private void Capture(object message, string car)
        {
            if (message == null) return;
            string type = message.GetType().Name;             // e.g. "LapUIUpdateMessage"
            string carKey = string.IsNullOrEmpty(car) ? "*" : car;

            if (_map.Discovery) _appender.LogDiscovery(type, message);

            foreach (ChannelDef def in _map.For(type))
            {
                string value = ChannelMap.ReadValue(message, def.Property);
                if (value == null) continue;                  // property absent -> skip quietly

                string key = carKey + "|" + def.Channel;
                lock (_lastLock)
                {
                    if (_last.TryGetValue(key, out string prev) && prev == value) continue;
                    _last[key] = value;
                }
                _appender.Enqueue("hh", carKey, def.Channel, value);
            }
        }

        // ---- IUIUpdateControl plumbing we don't use --------------------------
        public Guid ControlID => _id;
        public bool ReinitializationFlag { get; set; }
        public bool UseBulkInitialization => false;
        public List<IUIUpdateMessage> BroadcastUIUpdateMessages() => null;
        public List<IUIDbMessage> GetDatabaseMessages() => null;
        public List<IUIUpdateMessage> GetInitializationMessages(Guid targetControlID) => null;
    }
}
