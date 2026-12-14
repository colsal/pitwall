using System;
using System.Collections.Generic;
using System.Linq;

namespace Pitwall.Addin
{
    /// <summary>
    /// Joins the reader's race log to Strategy's maths: everything a PW.* strategy cell asks
    /// for, as a plain value (double, string or null for "nothing honest to show"). No Excel
    /// here either, so tests drive it with a reader fed journal lines.
    /// </summary>
    public static class RaceView
    {
        public static List<Strategy.StopInfo> Stops(JournalReader r, string car)
            => Strategy.Stops(r.Laps(car), r.Stops(car));

        public static int Lap(JournalReader r, string car)
            => r.TryGetDouble(car, "lap", out double l) ? (int)l : 0;

        public static double Pace(JournalReader r, string car) => Strategy.GreenPace(r.Laps(car));

        public static IEnumerable<string> ClassCars(JournalReader r, string cls)
            => r.LoggedCars().Where(c => string.Equals(r.ClassOf(c), cls, StringComparison.OrdinalIgnoreCase));

        /// <summary>A class name, or a car's own class when given a car number.</summary>
        public static string ClassOfScope(JournalReader r, string scope)
            => r.ClassOf(scope) ?? scope;

        // ---- PW.Pit: one stop of one car --------------------------------------------------

        /// <summary>Session time, s, of the last restart from a caution; null when none.</summary>
        public static object Restart(JournalReader r) => Num(r.LastRestartS);

        /// <summary>Cars in the session (one class, or all when cls is empty) that have a class
        /// and at least one lap logged: the field size the FCY model takes.</summary>
        public static object Field(JournalReader r, string cls)
        {
            var cars = r.LoggedCars().Where(c => r.ClassOf(c) != null && r.Laps(c).Count > 0);
            if (!string.IsNullOrEmpty(cls))
                cars = cars.Where(c => string.Equals(r.ClassOf(c), cls, StringComparison.OrdinalIgnoreCase));
            int n = cars.Count();
            return n == 0 ? null : (object)(double)n;
        }

        public static object Pit(JournalReader r, string car, string field, int n)
        {
            var stops = Stops(r, car);
            string f = (field ?? "").Trim().ToLowerInvariant();
            if (f == "count") return (double)stops.Count;
            if (n < 1 || n > stops.Count) return null;
            Strategy.StopInfo s = stops[stops.Count - n];          // n = 1 is the latest
            switch (f)
            {
                case "lap":        return (double)s.InLap;
                case "loss":       return Num(s.LossS);
                case "drive":      return Num(s.DriveS);
                case "stationary": return Num(s.StopS);
                case "lane":       return Num(s.LaneS);
                case "tires":      return s.FuelOnly == true ? "Fuel only" : s.FuelOnly == false ? "Tires" : null;
                case "flag":       return s.Yellow ? "Yellow" : "Green";
                default:           return null;
            }
        }

        // ---- PW.PitLoss: median cost of routine stops, for a car or a whole class ------------

        public static object PitLoss(JournalReader r, string scope, bool yellow, string what)
        {
            IEnumerable<string> cars = r.ClassOf(scope) != null ? new[] { scope } : ClassCars(r, scope);
            return Num(Strategy.MedianStop(cars.SelectMany(c => Stops(r, c)), yellow, what));
        }

        // ---- PW.PitExit ---------------------------------------------------------------------

        /// <summary>
        /// A car's race time at each line crossing: HH's elapsed_s, or, for a journal without it
        /// (older HH), the running sum of its lap times when every lap from lap 1 is logged.
        /// A car with a hole in its laps gets no fallback rather than a wrong one.
        /// </summary>
        public static SortedDictionary<int, double> CrossingsOf(JournalReader r, string car)
        {
            SortedDictionary<int, double> c = r.Crossings(car);
            if (c.Count > 0) return c;
            var laps = r.Laps(car);
            if (laps.Count == 0 || laps[0].Lap != 1) return c;
            double t = 0;
            for (int i = 0; i < laps.Count; i++)
            {
                if (laps[i].Lap != i + 1) break;
                t += laps[i].Time;
                c[laps[i].Lap] = t;
            }
            return c;
        }

        public static object PitExit(JournalReader r, string car, double loss, string field, double window)
        {
            string cls = r.ClassOf(car);
            if (cls == null) return null;
            var crossings = r.LoggedCars().ToDictionary(c => c, c => CrossingsOf(r, c));
            Strategy.Rejoin j = Strategy.PitExit(car, loss, cls, crossings, r.ClassOf, Pace(r, car),
                                                 window > 0 ? window : 2.0);
            if (j == null) return null;
            switch ((field ?? "").Trim().ToLowerInvariant())
            {
                case "position":     return (double)j.PositionAfter;
                case "now":          return (double)j.PositionNow;
                case "ahead":        return j.Ahead;
                case "ahead_gap":    return Num(j.AheadGap);
                case "behind":       return j.Behind;
                case "behind_gap":   return Num(j.BehindGap);
                case "traffic":      return (double)j.Traffic;
                case "traffic_cars": return j.TrafficCars;
                default:             return null;
            }
        }

        // ---- PW.Stint ----------------------------------------------------------------------

        public static Strategy.StintInfo StintOf(JournalReader r, string car)
            => Strategy.Stint(r.Laps(car), Stops(r, car), Lap(r, car));

        public static object Stint(JournalReader r, string car, string field)
        {
            if (Lap(r, car) < 1) return null;
            Strategy.StintInfo s = StintOf(r, car);
            switch ((field ?? "").Trim().ToLowerInvariant())
            {
                case "laps":      return (double)s.Laps;
                case "start":     return (double)s.StartLap;
                case "green":     return (double)s.GreenLaps;
                case "trend":     return Num(s.Trend);
                case "pace":      return Num(s.Pace);
                case "tire_age":  return s.TireAgeKnown ? (object)(double)s.TireAge : null;
                case "last_stop": return s.LastStop.Length > 0 ? s.LastStop : null;
                case "hh_trend":  return r.TryGetDouble(car, "stint_deg", out double d) ? (object)d : null;
                default:          return null;
            }
        }

        // ---- PW.Tires: class-wide tire numbers ------------------------------------------------

        /// <summary>Median stint trend over the class's cars with at least 6 clean green laps
        /// this stint (one car's trend is noisy; the class's is steadier).</summary>
        public static double ClassTrend(JournalReader r, string cls)
            => Strategy.Median(ClassCars(r, cls).Select(c => StintOf(r, c))
                                               .Where(s => s.GreenLaps >= 6).Select(s => s.Trend));

        public static object Tires(JournalReader r, string scope, string field)
        {
            string cls = ClassOfScope(r, scope);
            switch ((field ?? "").Trim().ToLowerInvariant())
            {
                case "change_s": return Num(Strategy.TireChangeS(ClassCars(r, cls).SelectMany(c => Stops(r, c))));
                case "trend":    return Num(ClassTrend(r, cls));
                case "cars":     return (double)ClassCars(r, cls).Count(c => StintOf(r, c).GreenLaps >= 6);
                default:         return null;
            }
        }

        /// <summary>PW.TireCall: seconds gained by skipping tires at the next stop. Our own trend
        /// once we have 8 clean green laps this stint, else the class's.</summary>
        public static object TireCall(JournalReader r, string car, int nextStintLaps, double fuelEffect)
        {
            string cls = r.ClassOf(car);
            if (cls == null) return null;
            Strategy.StintInfo s = StintOf(r, car);
            if (!s.TireAgeKnown) return null;
            double trend = s.GreenLaps >= 8 ? s.Trend : ClassTrend(r, cls);
            double change = Strategy.TireChangeS(ClassCars(r, cls).SelectMany(c => Stops(r, c)));
            return Num(Strategy.TireCall(trend, fuelEffect, s.TireAge, nextStintLaps, change));
        }

        // ---- PW.Driver ---------------------------------------------------------------------

        public static object Driver(JournalReader r, string car, int index, string field)
        {
            var drivers = Strategy.Drivers(r.Family(car, "drive_s:"), r.Family(car, "drive_min_left_s:"),
                                           r.Family(car, "drive_max_left_s:"), r.Family(car, "driver_cat:"));
            string f = (field ?? "").Trim().ToLowerInvariant();
            if (f == "count") return (double)drivers.Count;
            if (index < 1 || index > drivers.Count) return null;
            Strategy.DriverInfo d = drivers[index - 1];
            switch (f)
            {
                case "name":     return d.Name;
                case "category": return d.Category.Length > 0 ? d.Category : null;
                case "time":     return Num(d.DriveS);
                case "min_left": return Num(d.MinLeftS);
                case "max_left": return Num(d.MaxLeftS);
                case "in_car":
                    return r.TryGetByKey(r.Key(car, "driver"), out JournalReader.Cell c)
                           && string.Equals(c.Value?.Trim(), d.Name, StringComparison.OrdinalIgnoreCase) ? "In car" : "";
                default:         return null;
            }
        }

        private static object Num(double v) => double.IsNaN(v) || double.IsInfinity(v) ? null : (object)Math.Round(v, 3);
    }
}
