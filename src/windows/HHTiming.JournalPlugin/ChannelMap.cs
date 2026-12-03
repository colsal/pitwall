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
        public string Channel { get; set; }   // journal channel we emit, e.g. "lap"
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

        /// <summary>Read a property by name and format it as a journal-safe string.</summary>
        public static string ReadValue(object message, string property)
        {
            PropertyInfo p = message.GetType().GetProperty(property);
            object v = p?.GetValue(message);
            if (v == null) return null;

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
