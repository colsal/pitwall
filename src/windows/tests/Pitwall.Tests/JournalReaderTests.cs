using System;
using System.Collections.Generic;
using Xunit;
using Pitwall.Addin;

namespace Pitwall.Tests
{
    public class JournalReaderTests
    {
        [Fact]
        public void Apply_ignores_header_and_malformed_rows()
        {
            var r = new JournalReader();
            r.Apply("seq,ts_utc,source,car,channel,value");   // header
            r.Apply("garbage,with,too,few");                  // < 6 fields

            Assert.False(r.TryGetByKey(r.Key("96", "lap"), out _));
        }

        [Fact]
        public void Apply_stores_latest_value_per_car_channel()
        {
            var r = new JournalReader();
            r.Apply("1,2026-06-29T18:30:01Z,hh,96,lap,11");
            r.Apply("2,2026-06-29T18:31:01Z,hh,96,lap,12");   // newer wins

            Assert.True(r.TryGetByKey(r.Key("96", "lap"), out JournalReader.Cell cell));
            Assert.Equal("12", cell.Value);
        }

        [Fact]
        public void Apply_heartbeat_advances_LastHeartbeat_but_is_not_a_value()
        {
            var r = new JournalReader();
            Assert.Equal(DateTime.MinValue, r.LastHeartbeatUtc);

            r.Apply("3,2026-06-29T18:30:05Z,hh,*,plugin_heartbeat,2026-06-29T18:30:05Z");

            Assert.NotEqual(DateTime.MinValue, r.LastHeartbeatUtc);
            Assert.False(r.TryGetByKey(r.Key("*", "plugin_heartbeat"), out _));   // heartbeat isn't a cell value
        }

        [Fact]
        public void Apply_keeps_a_stray_comma_with_the_value()
        {
            // split-into-6 means a comma inside the value column stays attached to it.
            var r = new JournalReader();
            r.Apply("4,2026-06-29T18:30:01Z,hh,96,note,a,b,c");

            Assert.True(r.TryGetByKey(r.Key("96", "note"), out JournalReader.Cell cell));
            Assert.Equal("a,b,c", cell.Value);
        }

        [Fact]
        public void History_accumulates_numeric_samples_in_order()
        {
            var r = new JournalReader();
            r.Apply("1,t,hh,96,last_lap_s,95.5");
            r.Apply("2,t,hh,96,last_lap_s,94.0");
            r.Apply("3,t,hh,96,last_lap_s,93.5");

            Assert.Equal(new[] { 95.5, 94.0, 93.5 }, r.History("96", "last_lap_s", 0));   // 0 = all, oldest->newest
            Assert.Equal(new[] { 94.0, 93.5 }, r.History("96", "last_lap_s", 2));         // last 2
        }

        [Fact]
        public void History_skips_non_numeric_values()
        {
            var r = new JournalReader();
            r.Apply("1,t,hh,*,flag,Green");
            Assert.Empty(r.History("*", "flag", 0));
        }

        [Fact]
        public void History_is_bounded_by_capacity()
        {
            var r = new JournalReader();
            for (int i = 0; i < JournalReader.HistoryCap + 50; i++)
                r.Apply(i + ",t,hh,96,last_lap_s," + i);

            double[] all = r.History("96", "last_lap_s", 0);
            Assert.Equal(JournalReader.HistoryCap, all.Length);
            Assert.Equal(JournalReader.HistoryCap + 49, all[all.Length - 1], 6);   // newest kept
            Assert.Equal(50, all[0], 6);                                            // oldest 50 evicted
        }

        [Fact]
        public void TryGetDouble_parses_latest_numeric_value()
        {
            var r = new JournalReader();
            r.Apply("1,t,hh,96,lap,11");

            Assert.True(r.TryGetDouble("96", "lap", out double v));
            Assert.Equal(11, v, 6);
            Assert.False(r.TryGetDouble("96", "missing", out _));
        }

        // ---- green-flag filtering --------------------------------------------------

        // One lap as the plugin writes it: lap state first, then the lap time and fuel.
        private static void Lap(JournalReader r, string car, string flag, bool inLap, bool outLap,
                                double lapTime, double fuel)
        {
            r.Apply($"1,t,hh,{car},lap_flag,{flag}");
            r.Apply($"1,t,hh,{car},in_lap,{inLap}");
            r.Apply($"1,t,hh,{car},out_lap,{outLap}");
            r.Apply($"1,t,hh,{car},last_lap_s,{lapTime}");
            r.Apply($"1,t,hh,{car},fuel_used_lap,{fuel}");
        }

        [Fact]
        public void GreenOnly_history_skips_yellow_and_pit_laps()
        {
            var r = new JournalReader();
            Lap(r, "96", "Green",  false, false, 100, 1.00);
            Lap(r, "96", "Yellow", false, false, 140, 0.35);   // FCY lap: low burn, slow
            Lap(r, "96", "Green",  true,  false, 130, 0.90);   // in-lap
            Lap(r, "96", "Green",  false, true,  135, 0.80);   // out-lap
            Lap(r, "96", "Green",  false, false, 101, 1.02);

            Assert.Equal(new[] { 1.00, 1.02 }, r.History("96", "fuel_used_lap", 4, greenOnly: true));
            Assert.Equal(new[] { 100.0, 101.0 }, r.History("96", "last_lap_s", 4, greenOnly: true));
            Assert.Equal(4, r.History("96", "fuel_used_lap", 4).Length);       // unfiltered still has all
        }

        [Fact]
        public void GreenOnly_window_counts_green_samples_not_raw_samples()
        {
            var r = new JournalReader();
            for (int i = 1; i <= 6; i++) Lap(r, "96", "Green", false, false, 100, i);
            Lap(r, "96", "Yellow", false, false, 140, 99);

            // the 4 newest GREEN laps, even though the newest raw sample is yellow
            Assert.Equal(new[] { 3.0, 4.0, 5.0, 6.0 }, r.History("96", "fuel_used_lap", 4, greenOnly: true));
        }

        [Fact]
        public void Without_lap_flags_the_session_flag_decides_and_unknown_counts_as_green()
        {
            var r = new JournalReader();
            r.Apply("1,t,hh,96,fuel_used_lap,1.0");            // no flag info at all -> green
            r.Apply("1,t,hh,*,flag,Yellow");
            r.Apply("1,t,hh,96,fuel_used_lap,0.3");            // session yellow -> not green
            r.Apply("1,t,hh,*,flag,Green");
            r.Apply("1,t,hh,96,fuel_used_lap,1.1");

            Assert.Equal(new[] { 1.0, 1.1 }, r.History("96", "fuel_used_lap", 0, greenOnly: true));
        }

        [Fact]
        public void Lap_state_channels_are_not_stat_samples()
        {
            var r = new JournalReader();
            r.Apply("1,t,hh,96,in_lap,1");
            Assert.Empty(r.History("96", "in_lap", 0));
        }

        // ---- class positions ---------------------------------------------------------

        [Fact]
        public void ClassCarAt_finds_the_car_in_that_class_and_place()
        {
            var r = new JournalReader();
            r.Apply("1,t,hh,96,class,GTD");    r.Apply("1,t,hh,96,class_position,2");
            r.Apply("1,t,hh,57,class,GTD");    r.Apply("1,t,hh,57,class_position,1");
            r.Apply("1,t,hh,7,class,GTP");     r.Apply("1,t,hh,7,class_position,1");

            Assert.Equal("57", r.ClassCarAt("GTD", 1));
            Assert.Equal("96", r.ClassCarAt("gtd", 2));       // class match ignores case
            Assert.Equal("7", r.ClassCarAt("GTP", 1));
            Assert.Null(r.ClassCarAt("GTD", 3));
        }

        [Fact]
        public void ClassCarAt_prefers_the_most_recent_claim_to_a_place()
        {
            var r = new JournalReader();
            r.Apply("1,t,hh,96,class,GTD");  r.Apply("1,t,hh,57,class,GTD");
            r.Apply("1,t,hh,57,class_position,1");
            System.Threading.Thread.Sleep(20);                 // 96 passes 57; 57 hasn't crossed the line yet
            r.Apply("1,t,hh,96,class_position,1");

            Assert.Equal("96", r.ClassCarAt("GTD", 1));
            Assert.Equal("57", r.ClassCarAt("GTD", 2));        // pushed down, not lost
        }

        [Fact]
        public void Yellow_laps_can_be_read_on_their_own()
        {
            var r = new JournalReader();
            EnergyLap(r, "96", 2.0, "Green");
            EnergyLap(r, "96", 2.7, "FullCourseYellow");                 // 0.7
            EnergyLap(r, "96", 3.0, "FullCourseYellow", inLap: true);    // in-lap: neither
            EnergyLap(r, "96", 3.6, "Code60");                           // 0.6

            Assert.Equal(new[] { 0.7, 0.6 }, r.History("96", JournalReader.EnergyLapChannel, 0, LapKind.Yellow),
                         new ToleranceComparer(1e-9));
        }

        private sealed class ToleranceComparer : IEqualityComparer<double>
        {
            private readonly double _tol;
            public ToleranceComparer(double tol) => _tol = tol;
            public bool Equals(double a, double b) => Math.Abs(a - b) <= _tol;
            public int GetHashCode(double x) => 0;
        }

        [Fact]
        public void Class_order_lists_every_car_once_while_claims_are_stale()
        {
            var r = new JournalReader();
            foreach (string car in new[] { "57", "96", "12" }) r.Apply($"1,t,hh,{car},class,GTD");
            r.Apply("1,t,hh,57,class_position,1");
            r.Apply("1,t,hh,96,class_position,2");
            r.Apply("1,t,hh,12,class_position,3");
            System.Threading.Thread.Sleep(20);
            r.Apply("1,t,hh,12,class_position,1");             // 12 passes both; they haven't crossed yet

            Assert.Equal(new[] { "12", "57", "96" }, r.ClassOrder("GTD"));
            Assert.Null(r.ClassCarAt("GTD", 4));
        }
        // ---- per-lap energy (derived "energy_lap") ------------------------------------

        // One lap in the order HH/the plugin writes it: energy first, then the lap's state,
        // then its time.
        private static void EnergyLap(JournalReader r, string car, double usedStint, string flag,
                                      bool inLap = false, bool outLap = false, double lapTime = 100)
        {
            r.Apply($"1,t,hh,{car},energy_used_stint,{usedStint.ToString(System.Globalization.CultureInfo.InvariantCulture)}");
            r.Apply($"1,t,hh,{car},lap_flag,{flag}");
            r.Apply($"1,t,hh,{car},in_lap,{inLap}");
            r.Apply($"1,t,hh,{car},out_lap,{outLap}");
            r.Apply($"1,t,hh,{car},last_lap_s,{lapTime.ToString(System.Globalization.CultureInfo.InvariantCulture)}");
        }

        [Fact]
        public void Energy_lap_is_the_per_lap_change_tagged_with_that_laps_own_flag()
        {
            var r = new JournalReader();
            EnergyLap(r, "96", 0.8, "Yellow");            // race start under caution
            EnergyLap(r, "96", 1.5, "Yellow");
            EnergyLap(r, "96", 3.5, "Green");             // first green lap: 2.0
            EnergyLap(r, "96", 5.6, "Green");             // 2.1

            var all = r.History("96", JournalReader.EnergyLapChannel, 0);
            Assert.Equal(new[] { 0.8, 0.7, 2.0, 2.1 }, all, new Close());
            Assert.Equal(new[] { 2.0, 2.1 },
                         r.History("96", JournalReader.EnergyLapChannel, 4, greenOnly: true), new Close());
        }

        [Fact]
        public void Energy_lap_green_window_grows_to_the_last_four_and_skips_pit_laps()
        {
            var r = new JournalReader();
            double used = 0;
            foreach (double burn in new[] { 2.0, 2.2, 2.1, 1.9, 2.3 }) EnergyLap(r, "96", used += burn, "Green");
            EnergyLap(r, "96", used += 1.0, "Green", inLap: true);       // in-lap: excluded
            EnergyLap(r, "96", 0.9, "Green", outLap: true);              // new stint: out-lap, excluded
            EnergyLap(r, "96", 0.9 + 2.4, "Green");

            Assert.Equal(new[] { 2.1, 1.9, 2.3, 2.4 },
                         r.History("96", JournalReader.EnergyLapChannel, 4, greenOnly: true), new Close());
        }

        [Fact]
        public void Energy_lap_without_a_lap_time_is_committed_by_the_next_energy_row()
        {
            var r = new JournalReader();
            r.Apply("1,t,hh,96,energy_used_stint,2.0");
            r.Apply("1,t,hh,96,lap_flag,Green");
            r.Apply("1,t,hh,96,energy_used_stint,4.1");    // lap time deduped away
            Assert.Equal(new[] { 2.0 }, r.History("96", JournalReader.EnergyLapChannel, 0), new Close());
        }

        private sealed class Close : System.Collections.Generic.IEqualityComparer<double>
        {
            public bool Equals(double a, double b) => System.Math.Abs(a - b) < 1e-9;
            public int GetHashCode(double x) => 0;
        }
    }
}
