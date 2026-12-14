using System;
using System.Collections.Generic;
using System.Threading;
using ExcelDna.Integration;
using Pitwall.Addin;
using Xunit;

namespace Pitwall.Tests
{
    /// <summary>
    /// What each PW.* cell shows, computed from a reader fed journal lines - the same values
    /// Excel would receive, without Excel.
    /// </summary>
    public class ObservablesTests
    {
        private static readonly object NA = ExcelError.ExcelErrorNA;

        private static JournalReader Live(params string[] rows)
        {
            var r = new JournalReader();
            r.Apply("1,t,hh,*,plugin_heartbeat,1");   // feed is up
            foreach (string row in rows) r.Apply("1,t,hh," + row);
            return r;
        }

        [Fact]
        public void Live_returns_the_latest_value_as_text()
        {
            var r = Live("96,lap,11", "96,lap,12");
            Assert.Equal("12", new ValueObservable(r, r.Key("96", "lap")).Compute());
        }

        [Fact]
        public void Live_is_NA_for_an_unknown_car_or_channel()
        {
            var r = Live("96,lap,12");
            Assert.Equal(NA, new ValueObservable(r, r.Key("7", "lap")).Compute());
            Assert.Equal(NA, new ValueObservable(r, r.Key("96", "nope")).Compute());
        }

        [Fact]
        public void Every_live_value_blanks_while_the_feed_is_offline()
        {
            var r = new JournalReader();                       // no heartbeat ever
            r.Apply("1,t,hh,96,lap,12");
            r.Apply("1,t,hh,96,last_lap_s,100");
            r.Apply("1,t,hh,96,class,GTD");
            r.Apply("1,t,hh,96,class_position,1");

            Assert.Equal(NA, new ValueObservable(r, r.Key("96", "lap")).Compute());
            Assert.Equal(NA, new StatObservable(r, "96", "last_lap_s", "mean", 4).Compute());
            Assert.Equal(NA, new ClassCarObservable(r, "GTD", 1).Compute());
            Assert.Equal(NA, new EnergyEstObservable(r, "96", 25, 900, null).Compute());
            Assert.Equal("NONE", new EnergySourceObservable(r, "96").Compute());
        }

        [Fact]
        public void Status_and_age_follow_the_heartbeat()
        {
            var none = new JournalReader();
            Assert.Equal("OFFLINE", new StatusObservable(none, ageMode: false).Compute());
            Assert.Equal(NA, new StatusObservable(none, ageMode: true).Compute());

            var up = Live();
            Assert.Equal("LIVE", new StatusObservable(up, ageMode: false).Compute());
            Assert.IsType<double>(new StatusObservable(up, ageMode: true).Compute());
        }

        [Fact]
        public void Stat_mean_over_a_window()
        {
            var r = Live("96,last_lap_s,100", "96,last_lap_s,102", "96,last_lap_s,104");
            Assert.Equal(103.0, (double)new StatObservable(r, "96", "last_lap_s", "mean", 2).Compute(), 9);
        }

        [Fact]
        public void Stat_unknown_name_is_VALUE_and_empty_window_is_NA()
        {
            var r = Live("96,last_lap_s,100");
            Assert.Equal(ExcelError.ExcelErrorValue, new StatObservable(r, "96", "last_lap_s", "meen", 4).Compute());
            Assert.Equal(NA, new StatObservable(r, "96", "nothing_here", "mean", 4).Compute());
        }

        [Fact]
        public void Green_energy_per_lap_builds_up_one_two_three_four_laps()
        {
            // Mirrors the workbook's "per lap, last 4 green laps": yellow laps never count.
            var r = Live();
            double used = 0;
            var means = new List<object>();
            void Lap(double burn, string flag)
            {
                used += burn;
                r.Apply($"1,t,hh,96,energy_used_stint,{used.ToString(System.Globalization.CultureInfo.InvariantCulture)}");
                r.Apply($"1,t,hh,96,lap_flag,{flag}");
                r.Apply("1,t,hh,96,last_lap_s,100");
                means.Add(new StatObservable(r, "96", JournalReader.EnergyLapChannel, "mean", 4, only: LapKind.Green).Compute());
            }

            Lap(0.7, "Yellow");
            Lap(1.8, "Green");
            Lap(2.2, "Green");
            Lap(0.6, "Yellow");
            Lap(2.0, "Green");
            Lap(2.4, "Green");
            Lap(2.6, "Green");

            Assert.Equal(NA, means[0]);
            Assert.Equal(1.8, (double)means[1], 9);
            Assert.Equal(2.0, (double)means[2], 9);
            Assert.Equal(2.0, (double)means[3], 9);              // yellow lap changes nothing
            Assert.Equal(2.0, (double)means[4], 9);              // (1.8 + 2.2 + 2.0) / 3
            Assert.Equal(2.1, (double)means[5], 9);              // four green laps
            Assert.Equal((2.2 + 2.0 + 2.4 + 2.6) / 4, (double)means[6], 9);   // oldest drops out
        }

        [Fact]
        public void ClassCar_names_the_car_in_place()
        {
            var r = Live("96,class,GTD", "96,class_position,2", "57,class,GTD", "57,class_position,1");
            Assert.Equal("57", new ClassCarObservable(r, "GTD", 1).Compute());
            Assert.Equal("96", new ClassCarObservable(r, "gtd", 2).Compute());
            Assert.Equal(NA, new ClassCarObservable(r, "GTD", 3).Compute());
        }

        [Fact]
        public void EnergyEst_fields()
        {
            var r = Live("96,lap,11", "96,stint_start_lap,2");   // 10 laps this stint
            Assert.Equal(10.0, new EnergyEstObservable(r, "96", 25, 900, "stintlap").Compute());
            Assert.Equal(650.0, new EnergyEstObservable(r, "96", 25, 900, null).Compute());
            Assert.Equal(250.0, new EnergyEstObservable(r, "96", 25, 900, "used").Compute());
            Assert.Equal(26.0, new EnergyEstObservable(r, "96", 25, 900, "laps").Compute());
        }

        [Fact]
        public void Energy_prefers_fresh_measured_value_and_flag_agrees()
        {
            var r = Live("96,lap,11", "96,stint_start_lap,2");
            Assert.Equal("EST", new EnergySourceObservable(r, "96").Compute());
            Assert.Equal(650.0, new EnergyObservable(r, "96", 25, 900, null).Compute());

            r.Apply("1,t,hh,96,energy_remaining_mj,700");
            Assert.Equal("HH", new EnergySourceObservable(r, "96").Compute());
            Assert.Equal(700.0, new EnergyObservable(r, "96", 25, 900, null).Compute());
            Assert.Equal(Math.Round(700.0 / 900, 4), new EnergyObservable(r, "96", 25, 900, "pct").Compute());
        }

        [Fact]
        public void PitBy_and_EnergyLaps_from_measured_energy()
        {
            var r = Live("96,lap,2", "96,energy_remaining_mj,850");
            Assert.Equal(34.0, new PitObservable(r, "96", 25, 0, "laps").Compute());
            Assert.Equal(36.0, new PitObservable(r, "96", 25, 0, "pitby").Compute());
        }

        // ---- push behaviour --------------------------------------------------------------

        private sealed class Recorder : IExcelObserver
        {
            private readonly List<object> _values = new List<object>();
            public void OnNext(object value) { lock (_values) _values.Add(value); }
            public void OnError(Exception exception) { }
            public void OnCompleted() { }
            public object[] Values { get { lock (_values) return _values.ToArray(); } }
        }

        [Fact]
        public void Pushes_once_on_subscribe_then_only_on_change_and_stops_on_dispose()
        {
            var r = Live("96,lap,5");
            var rec = new Recorder();
            IDisposable sub = new ValueObservable(r, r.Key("96", "lap")).Subscribe(rec);

            SpinWait.SpinUntil(() => rec.Values.Length == 1, 2000);   // first push is queued
            r.NotifyTick();
            r.NotifyTick();
            Assert.Equal(new object[] { "5" }, rec.Values);            // unchanged -> quiet

            r.Apply("1,t,hh,96,lap,6");
            r.NotifyTick();
            Assert.Equal(new object[] { "5", "6" }, rec.Values);

            sub.Dispose();
            r.Apply("1,t,hh,96,lap,7");
            r.NotifyTick();
            Assert.Equal(new object[] { "5", "6" }, rec.Values);
        }
    }
}
