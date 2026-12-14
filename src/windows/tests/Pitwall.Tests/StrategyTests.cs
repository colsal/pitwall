using System.Collections.Generic;
using System.Linq;
using Xunit;
using Pitwall.Addin;

namespace Pitwall.Tests
{
    /// <summary>The R8 strategy tools against hand-worked numbers.</summary>
    public class StrategyTests
    {
        /// <summary>Writes journal lines in the order the plugin writes them for one lap.</summary>
        private sealed class Race
        {
            public readonly JournalReader R = new JournalReader();
            private int _seq;

            public void Row(string car, string channel, object value)
                => R.Apply($"{++_seq},2026-12-14T12:00:00Z,hh,{car},{channel},{System.Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture)}");

            public void Lap(string car, int lap, double time, double elapsed = 0, string flag = "Green",
                            bool inLap = false, bool outLap = false)
            {
                Row(car, "lap", lap);
                if (elapsed > 0) Row(car, "elapsed_s", elapsed);
                Row(car, "lap_flag", flag);
                Row(car, "in_lap", inLap ? "True" : "False");
                Row(car, "out_lap", outLap ? "True" : "False");
                Row(car, "last_lap_s", time);
            }

            public void Stop(string car, int lap, double stationary, bool fuelOnly, double lane, string flag = "Green")
            {
                Row(car, "pit_lap", lap);
                Row(car, "pit_stop_s", stationary);
                Row(car, "pit_fuel_only", fuelOnly ? "True" : "False");
                Row(car, "pit_flag", flag);
                Row(car, "pit_lane_s", lane);
            }
        }

        /// <summary>Car 96: laps of 100 s, in-lap 10 (125 s) and out-lap 11 (135 s), a 30 s
        /// stationary stop with tires. Loss = 125 + 135 - 2 x 100 = 60; drive-through = 30.</summary>
        private static Race OneStop(bool fuelOnly = false, string flag = "Green")
        {
            var race = new Race();
            race.Row("96", "class", "GTD");
            for (int lap = 1; lap <= 20; lap++)
            {
                if (lap == 10) { race.Lap("96", 10, 125, inLap: true, flag: flag); continue; }
                if (lap == 11)
                {
                    race.Stop("96", 10, 30, fuelOnly, 55, flag);
                    race.Row("96", "stint_start_lap", 11);
                    race.Lap("96", 11, 135, outLap: true, flag: flag);
                    continue;
                }
                race.Lap("96", lap, 100);
            }
            return race;
        }

        // ---- statistics ----

        [Fact]
        public void Median_and_TheilSen_shrug_off_one_wild_value()
        {
            Assert.Equal(2.0, Strategy.Median(new[] { 1.0, 2, 3 }));
            Assert.Equal(2.5, Strategy.Median(new[] { 4.0, 1, 2, 3 }));
            Assert.True(double.IsNaN(Strategy.Median(new double[0])));

            var pts = Enumerable.Range(0, 10).Select(i => ((double)i, 100 + 0.1 * i)).ToList();
            pts[4] = (4, 130);   // a lap in traffic
            Assert.Equal(0.1, Strategy.TheilSen(pts), 6);
        }

        // ---- pit stops ----

        [Fact]
        public void A_stop_costs_in_lap_plus_out_lap_minus_two_laps_at_pace()
        {
            var race = OneStop();
            var s = RaceView.Stops(race.R, "96").Single();
            Assert.Equal(10, s.InLap);
            Assert.Equal(11, s.OutLap);
            Assert.Equal(60, s.LossS, 6);
            Assert.Equal(30, s.StopS, 6);
            Assert.Equal(30, s.DriveS, 6);
            Assert.Equal(55, s.LaneS, 6);
            Assert.False(s.Yellow);
            Assert.False(s.FuelOnly);
        }

        [Fact]
        public void Pit_reads_one_stop_and_PitLoss_the_median()
        {
            var race = OneStop(fuelOnly: true);
            Assert.Equal(1.0, RaceView.Pit(race.R, "96", "count", 1));
            Assert.Equal(30.0, RaceView.Pit(race.R, "96", "drive", 1));
            Assert.Equal("Fuel only", RaceView.Pit(race.R, "96", "tires", 1));
            Assert.Null(RaceView.Pit(race.R, "96", "drive", 2));              // no second stop
            Assert.Equal(30.0, RaceView.PitLoss(race.R, "96", false, "drive"));
            Assert.Equal(30.0, RaceView.PitLoss(race.R, "GTD", false, "drive"));   // class scope
            Assert.Null(RaceView.PitLoss(race.R, "GTD", true, "drive"));          // no yellow stops
        }

        [Fact]
        public void A_yellow_stop_is_measured_against_yellow_laps()
        {
            var race = new Race();
            race.Row("96", "class", "GTD");
            for (int lap = 1; lap <= 6; lap++) race.Lap("96", lap, 100);
            for (int lap = 7; lap <= 9; lap++) race.Lap("96", lap, 150, flag: "Yellow");
            race.Lap("96", 10, 170, inLap: true, flag: "Yellow");
            race.Stop("96", 10, 30, false, 55, "Yellow");
            race.Lap("96", 11, 190, outLap: true, flag: "Yellow");
            race.Lap("96", 12, 150, flag: "Yellow");
            var s = RaceView.Stops(race.R, "96").Single();
            Assert.True(s.Yellow);
            Assert.Equal(170 + 190 - 2 * 150, s.LossS, 6);
        }

        [Fact]
        public void A_repair_stays_out_of_the_median()
        {
            var stops = new List<Strategy.StopInfo>
            {
                new Strategy.StopInfo { LossS = 60, StopS = 30 },
                new Strategy.StopInfo { LossS = 64, StopS = 30 },
                new Strategy.StopInfo { LossS = 500, StopS = 400 },   // garage
            };
            Assert.Equal(32, Strategy.MedianStop(stops, false, "drive"), 6);
            Assert.Equal(62, Strategy.MedianStop(stops, false, "loss"), 6);
            Assert.Equal(2, Strategy.MedianStop(stops, false, "count"), 6);
        }

        [Fact]
        public void A_resent_stop_does_not_count_twice()
        {
            var race = OneStop();
            race.Stop("96", 10, 30, false, 55);
            Assert.Single(race.R.Stops("96"));
        }

        // ---- pit exit ----

        /// <summary>Us (96, GTD) at lap 20 at 2000 s. GTD: D 10 s ahead, A +10, B +50, C +80, E a
        /// lap down (+205 at lap 19). F is a GTP that crossed at 2061. A 60 s stop.</summary>
        private static Dictionary<string, SortedDictionary<int, double>> Field()
        {
            SortedDictionary<int, double> Laps(params (int, double)[] xs)
            {
                var d = new SortedDictionary<int, double>();
                foreach (var (l, t) in xs) d[l] = t;
                return d;
            }
            return new Dictionary<string, SortedDictionary<int, double>>
            {
                ["96"] = Laps((19, 1900), (20, 2000)),
                ["D"] = Laps((19, 1890), (20, 1990)),
                ["A"] = Laps((19, 1910), (20, 2010)),
                ["B"] = Laps((19, 1950), (20, 2050)),
                ["C"] = Laps((19, 1980), (20, 2080)),
                ["E"] = Laps((18, 2005), (19, 2105)),
                ["F"] = Laps((21, 1980), (22, 2061)),
            };
        }

        private static string ClassOf(string car) => car == "F" ? "GTP" : "GTD";

        [Fact]
        public void PitExit_counts_the_class_cars_inside_the_loss()
        {
            var j = Strategy.PitExit("96", 60, "GTD", Field(), ClassOf, 100);
            Assert.Equal(2, j.PositionNow);      // D ahead
            Assert.Equal(4, j.PositionAfter);    // D, A and B ahead after the stop
            Assert.Equal("B", j.Ahead);
            Assert.Equal(10, j.AheadGap, 6);     // 60 - 50
            Assert.Equal("C", j.Behind);
            Assert.Equal(20, j.BehindGap, 6);    // 80 - 60
        }

        [Fact]
        public void PitExit_measures_a_lapped_car_at_the_last_common_lap()
        {
            Assert.True(Strategy.TryCommonGap(Field()["96"], Field()["E"], out double gap));
            Assert.Equal(205, gap, 6);
            var j = Strategy.PitExit("96", 210, "GTD", Field(), ClassOf, 100);
            Assert.Equal(6, j.PositionAfter);    // even E gets by on a 210 s stop
        }

        [Fact]
        public void PitExit_lists_the_traffic_we_rejoin_into()
        {
            var j = Strategy.PitExit("96", 60, "GTD", Field(), ClassOf, 100);
            Assert.Equal(1, j.Traffic);
            Assert.Equal("#F GTP +1.0", j.TrafficCars);
        }

        [Fact]
        public void PitExit_leaves_out_cars_that_stopped_crossing_the_line()
        {
            var field = Field();
            field["X"] = new SortedDictionary<int, double> { [5] = 400 };   // retired at lap 5
            var j = Strategy.PitExit("96", 60, "GTD", field, ClassOf, 100);
            Assert.Equal(4, j.PositionAfter);
        }

        // ---- stint and tires ----

        private static List<JournalReader.LapRecord> StintLaps(int from, int to)
            => Enumerable.Range(from, to - from + 1).Select(l => new JournalReader.LapRecord
            {
                Lap = l, Time = l == 15 ? 115 : 100 + 0.1 * (l - from), Flag = "Green", StintStart = from,
            }).ToList();

        [Fact]
        public void Stint_trend_is_robust_to_a_lap_in_traffic()
        {
            var s = Strategy.Stint(StintLaps(12, 21), new List<Strategy.StopInfo>(), 21);
            Assert.Equal(12, s.StartLap);
            Assert.Equal(10, s.Laps);
            Assert.Equal(9, s.GreenLaps);        // lap 15 (115 s) is out
            Assert.Equal(0.1, s.Trend, 6);
        }

        [Fact]
        public void A_fuel_only_stop_keeps_the_tires_ageing()
        {
            var tires = new List<Strategy.StopInfo> { new Strategy.StopInfo { InLap = 10, OutLap = 11, FuelOnly = false } };
            var fuel = new List<Strategy.StopInfo> { new Strategy.StopInfo { InLap = 10, OutLap = 11, FuelOnly = true } };
            var unknown = new List<Strategy.StopInfo> { new Strategy.StopInfo { InLap = 10, OutLap = 11 } };

            var a = Strategy.Stint(StintLaps(11, 21), tires, 21);
            Assert.Equal(11, a.TireAge);
            Assert.Equal("Tires", a.LastStop);

            var b = Strategy.Stint(StintLaps(11, 21), fuel, 21);
            Assert.Equal(21, b.TireAge);         // the start set
            Assert.Equal("Fuel only", b.LastStop);

            Assert.False(Strategy.Stint(StintLaps(11, 21), unknown, 21).TireAgeKnown);
        }

        [Fact]
        public void Tire_change_time_is_tire_stops_minus_fuel_only_stops()
        {
            var stops = new[] { 40.0, 42 }.Select(s => new Strategy.StopInfo { StopS = s, FuelOnly = false })
                .Concat(new[] { 20.0, 22 }.Select(s => new Strategy.StopInfo { StopS = s, FuelOnly = true }));
            Assert.Equal(20, Strategy.TireChangeS(stops), 6);
            Assert.True(double.IsNaN(Strategy.TireChangeS(stops.Take(3))));   // one fuel-only stop isn't enough
        }

        [Fact]
        public void TireCall_weighs_the_tire_change_against_older_tires()
        {
            // deg = 0.05 trend + 0.03 fuel effect = 0.08 s per lap of age; 30 laps old for 30 laps
            Assert.Equal(20 - 0.08 * 30 * 30, Strategy.TireCall(0.05, 0.03, 30, 30, 20), 6);
            Assert.Equal(20, Strategy.TireCall(-0.2, 0, 30, 30, 20), 6);   // no wear seen: skipping is free
            Assert.True(double.IsNaN(Strategy.TireCall(double.NaN, 0, 30, 30, 20)));
        }

        [Fact]
        public void Stint_reads_tire_age_through_the_reader()
        {
            var race = OneStop();
            Assert.Equal(10.0, RaceView.Stint(race.R, "96", "tire_age"));   // tires at lap 10, now lap 20
            Assert.Equal("Tires", RaceView.Stint(race.R, "96", "last_stop"));
            Assert.Equal(10.0, RaceView.Stint(race.R, "96", "laps"));       // laps 11-20
        }

        // ---- drivers ----

        [Fact]
        public void Drivers_come_from_their_own_channels_most_time_first()
        {
            var race = new Race();
            race.Row("96", "drive_s:Ann Lee", 3600);
            race.Row("96", "drive_s:Bo Diaz", 5400);
            race.Row("96", "drive_min_left_s:Ann Lee", 900);
            race.Row("96", "driver_cat:Ann Lee", "Bronze");
            race.Row("96", "driver", "Ann Lee");
            Assert.Equal(2.0, RaceView.Driver(race.R, "96", 1, "count"));
            Assert.Equal("Bo Diaz", RaceView.Driver(race.R, "96", 1, "name"));
            Assert.Equal("Ann Lee", RaceView.Driver(race.R, "96", 2, "name"));
            Assert.Equal(900.0, RaceView.Driver(race.R, "96", 2, "min_left"));
            Assert.Equal("Bronze", RaceView.Driver(race.R, "96", 2, "category"));
            Assert.Equal("In car", RaceView.Driver(race.R, "96", 2, "in_car"));
            Assert.Equal("", RaceView.Driver(race.R, "96", 1, "in_car"));
            Assert.Null(RaceView.Driver(race.R, "96", 3, "name"));
        }

        [Fact]
        public void Restart_is_the_session_time_the_flag_went_green_after_a_caution()
        {
            var race = new Race();
            Assert.Null(RaceView.Restart(race.R));
            race.Row("*", "session_time", 600);
            race.Row("*", "flag", "Green");                 // the start is not a restart
            Assert.Null(RaceView.Restart(race.R));
            race.Row("*", "session_time", 1200);
            race.Row("*", "flag", "FullCourseYellow");
            race.Row("*", "session_time", 1500);
            race.Row("*", "flag", "Green");
            Assert.Equal(1500.0, RaceView.Restart(race.R));
            race.Row("*", "session_time", 2000);
            race.Row("*", "flag", "Red");
            race.Row("*", "session_time", 2900);
            race.Row("*", "flag", "Green");
            Assert.Equal(2900.0, RaceView.Restart(race.R));
        }

        [Fact]
        public void Field_counts_cars_with_a_class_and_a_lap()
        {
            var race = OneStop();
            race.Row("7", "class", "GTP");
            race.Lap("7", 1, 95);
            race.Row("8", "class", "GTP");        // no lap yet: not in the field
            race.Lap("99", 1, 100);               // no class: not in the field
            Assert.Equal(2.0, RaceView.Field(race.R, ""));
            Assert.Equal(1.0, RaceView.Field(race.R, "gtp"));
            Assert.Null(RaceView.Field(race.R, "LMP2"));
        }

        [Fact]
        public void Elapsed_time_pairs_with_its_lap()
        {
            var race = new Race();
            race.Lap("96", 1, 100, elapsed: 100);
            race.Lap("96", 2, 99, elapsed: 199);
            var c = race.R.Crossings("96");
            Assert.Equal(199, c[2], 6);
            Assert.Equal(2, c.Count);
        }
    }
}
