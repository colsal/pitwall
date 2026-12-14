using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text.Json;

namespace HHTiming.JournalPlugin
{
    /// <summary>One row of channels.json.</summary>
    public class ChannelDef
    {
        public string Type { get; set; }      // HH message class name,  e.g. "LapUIUpdateMessage"
        public string Property { get; set; }  // property on that class,  e.g. "LapNumber"
        // Journal channel we emit, e.g. "lap". May name other properties of the same message in
        // braces, e.g. "drive_s:{DriverName}", for messages HH sends once per driver, tire or
        // stop: each value then gets its own channel. See ResolveChannel.
        public string Channel { get; set; }
        public bool Enabled { get; set; } = true;

        // Optional filter "Property=Value": capture this row only from messages where that
        // property reads as that value (e.g. "StintMessageType=CurrentStint", so a resent
        // past stint never overwrites the current one). Null/empty = every message.
        public string When { get; set; }
    }

    /// <summary>
    /// Loads channels.json and answers "what should I emit for this message type?".
    /// Editing the JSON - add/remove/rename/toggle a channel, or fix a property name
    /// HH changed - needs NO recompile. Just restart HH.
    /// </summary>
    /// <summary>
    /// The optional "energy" block of channels.json. GTP hybrid energy-in-MJ is NOT on
    /// the message bus (it lives on HH's live scoreboard model), so it cannot be captured
    /// by a normal ChannelDef row - EnergyReader pulls it instead. This block configures
    /// that pull without a recompile.
    /// </summary>
    public class EnergyConfig
    {
        public bool Enabled { get; set; }                 // OFF until confirmed on a telemetry-ON replay
        public bool Diagnostic { get; set; } = true;      // write energy-probe.log describing what's readable
        public double PollSeconds { get; set; } = 1.0;    // how often to sample the scoreboard

        // Scoreboard property name (on HH's live car model) -> journal channel name.
        public Dictionary<string, string> Channels { get; set; } = new Dictionary<string, string>();
    }

    public class ChannelMap
    {
        public bool Discovery { get; private set; }
        public EnergyConfig Energy { get; private set; } = new EnergyConfig();

        private readonly Dictionary<string, List<ChannelDef>> _byType =
            new Dictionary<string, List<ChannelDef>>(StringComparer.OrdinalIgnoreCase);
        private static readonly IReadOnlyList<ChannelDef> Empty = new List<ChannelDef>();

        public IReadOnlyList<ChannelDef> For(string messageType)
            => _byType.TryGetValue(messageType, out List<ChannelDef> list) ? list : Empty;

        public static ChannelMap Load(string path)
        {
            var map = new ChannelMap();
            var opts = new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true,
                ReadCommentHandling = JsonCommentHandling.Skip, // allow // comments in the file
                AllowTrailingCommas = true
            };

            ConfigFile cfg = JsonSerializer.Deserialize<ConfigFile>(File.ReadAllText(path), opts)
                             ?? new ConfigFile();
            map.Discovery = cfg.Discovery;
            map.Energy = cfg.Energy ?? new EnergyConfig();

            foreach (ChannelDef def in cfg.Channels)
            {
                if (!def.Enabled) continue;
                if (!map._byType.TryGetValue(def.Type, out List<ChannelDef> list))
                    map._byType[def.Type] = list = new List<ChannelDef>();
                list.Add(def);
            }
            return map;
        }

        /// <summary>True when the row has no "when" filter, or the message satisfies it.</summary>
        public static bool Matches(object message, ChannelDef def)
        {
            if (string.IsNullOrWhiteSpace(def.When)) return true;
            int eq = def.When.IndexOf('=');
            if (eq <= 0) return true;                          // malformed filter -> don't drop data
            string prop = def.When.Substring(0, eq).Trim();
            string want = def.When.Substring(eq + 1).Trim();
            return string.Equals(ReadValue(message, prop), want, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// The channel name for this message: the row's channel with each "{Property}" replaced
        /// by that property's value. Null (skip the row) if a named property is absent or empty.
        /// </summary>
        public static string ResolveChannel(object message, ChannelDef def)
        {
            string name = def.Channel;
            if (string.IsNullOrEmpty(name) || name.IndexOf('{') < 0) return name;
            var sb = new System.Text.StringBuilder();
            int i = 0;
            while (i < name.Length)
            {
                int open = name.IndexOf('{', i);
                if (open < 0) { sb.Append(name, i, name.Length - i); break; }
                int close = name.IndexOf('}', open + 1);
                if (close < 0) return null;                       // malformed -> skip the row
                sb.Append(name, i, open - i);
                string value = ReadValue(message, name.Substring(open + 1, close - open - 1));
                if (string.IsNullOrWhiteSpace(value)) return null;
                sb.Append(value.Trim().Replace('|', '/'));      // '|' separates car and channel in the add-in
                i = close + 1;
            }
            return sb.ToString();
        }

        /// <summary>Read a property by name and format it as a journal-safe string. HH marks
        /// "not set" numbers with double.MaxValue / MinValue (about ±1.8E+308): those read as
        /// null, so they never reach the journal as a fake, enormous number.</summary>
        public static string ReadValue(object message, string property)
        {
            PropertyInfo p = message.GetType().GetProperty(property);
            object v = p?.GetValue(message);
            if (v == null) return null;
            if (v is double d && (double.IsNaN(d) || double.IsInfinity(d) || Math.Abs(d) >= 1e300)) return null;
            if (v is float f && (float.IsNaN(f) || float.IsInfinity(f) || Math.Abs(f) >= 1e37f)) return null;

            // Values must be comma/newline-free so the 6-column CSV stays trivial to parse.
            return Convert.ToString(v, CultureInfo.InvariantCulture)
                          .Replace(',', ' ').Replace('\r', ' ').Replace('\n', ' ');
        }

        private class ConfigFile
        {
            public bool Discovery { get; set; }
            public EnergyConfig Energy { get; set; }
            public List<ChannelDef> Channels { get; set; } = new List<ChannelDef>();
        }
    }
}
