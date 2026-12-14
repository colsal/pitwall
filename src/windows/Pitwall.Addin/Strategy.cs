using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Pitwall.Addin
{
    /// <summary>
    /// The strategy tools of requirements R8, as pure functions over the race log the reader
    /// keeps (laps, line crossings, HH's pit stops). Nothing here touches Excel or the reader, so
    /// every number is unit-tested on plain data. Functions.cs exposes them as PW.Pit, PW.PitLoss,
    /// PW.PitExit, PW.Stint, PW.Tires, PW.TireCall and PW.Driver; docs/strategy-tools.md explains
    /// the maths in a strategist's words.
    ///
    /// Statistics are robust on purpose: a race is full of traffic, slow zones and one-off
    /// moments, so medians and the Theil-Sen slope (the median of pairwise slopes) are used
    /// rather than means and least squares, which one bad lap can drag.
    /// </summary>
    public static class Strategy
    {
        // ---- flags and robust statistics ----------------------------------------------------

        public static bool IsGreen(string flag)
            => string.IsNullOrEmpty(flag) || string.Equals(flag, "Green", StringComparison.OrdinalIgnoreCase);

        public static bool IsYellow(string flag)
            => !string.IsNullOrEmpty(flag)
               && (flag.IndexOf("Yellow", StringComparison.OrdinalIgnoreCase) >= 0
                   || flag.IndexOf("Code", StringComparison.OrdinalIgnoreCase) >= 0
                   || flag.IndexOf("Safety", StringComparison.OrdinalIgnoreCase) >= 0);

        /// <summary>Median, or NaN for no values.</summary>
        public static double Median(IEnumerable<double> values)
        {
            double[] xs = values.Where(v => !double.IsNaN(v)).OrderBy(v => v).ToArray();
            if (xs.Length == 0) return double.NaN;
            int m = xs.Length / 2;
            return xs.Length % 2 == 1 ? xs[m] : (xs[m - 1] + xs[m]) / 2;
        }

        /// <summary>Theil-Sen slope: the median of the slopes between every pair of points with
        /// different x. Up to ~29% of the points can be wild without moving it. NaN if fewer than
        /// two distinct x.</summary>
        public static double TheilSen(IList<(double X, double Y)> points)
        {
            var slopes = new List<double>();
            for (int i = 0; i < points.Count; i++)
                for (int j = i + 1; j < points.Count; j++)
                {
                    double dx = points[j].X - points[i].X;
                    if (dx != 0) slopes.Add((points[j].Y - points[i].Y) / dx);
                }
            return Median(slopes);
        }

        /// <summary>A car's green pace: median of its last <paramref name="n"/> green running laps
        /// (no in/out laps, no yellow), ignoring laps 7% slower than the median of those (traffic,
        /// an off). NaN with none.</summary>
        public static double GreenPace(IList<JournalReader.LapRecord> laps, int n = 5)
        {
            var green = laps.Where(l => l.IsGreenRunning).Select(l => l.Time).ToList();
            var recent = green.Skip(Math.Max(0, green.Count - n)).ToList();
            double med = Median(recent);
            return double.IsNaN(med) ? med : Median(recent.Where(t => t <= med * 1.07));
        }

        // ---- pit stops -----------------------------------------------------------------------

        /// <summary>One stop with what it cost.</summary>
        public sealed class StopInfo
        {
            public int InLap;                 // the lap that ended in the pit lane
            public int OutLap;                // the lap that started there (0 if not yet done)
            public bool Yellow;               // made under a yellow
            public double LossS = double.NaN; // in-lap + out-lap - 2 x pace: the whole stop's cost
            public double StopS = double.NaN; // stationary (HH)
            public double LaneS = double.NaN; // pit in to pit out (HH)
            public bool? FuelOnly;            // HH: no tires taken (null = HH didn't say)

            /// <summary>The cost of driving through the lane: loss minus stationary time.</summary>
            public double DriveS => LossS - StopS;
        }

        // A stop longer than this stationary, or costing more than this, was a repair or a
        // penalty, not a routine stop; it's kept in the list but left out of the medians.
        public const double MaxRoutineStopS = 120;
        public const double MaxRoutineLossS = 300;

        /// <summary>
        /// A car's stops, each costed. A stop is an in-lap followed by an out-lap; its loss is
        /// in-lap + out-lap - 2 x the car's pace around it (the 6 green laps before and after;
        /// for a stop under yellow, its yellow laps instead). HH's own stop record, when there
        /// is one within a lap, adds stationary time, lane time and fuel-only. HH stops with no
        /// in/out laps logged (a journal joined mid-race) are listed uncosted.
        /// </summary>
        public static List<StopInfo> Stops(IList<JournalReader.LapRecord> laps, IList<JournalReader.PitStop> hh)
        {
            var result = new List<StopInfo>();
            var used = new HashSet<int>();
            var byLap = laps.OrderBy(l => l.Lap).ToList();

            for (int i = 0; i < byLap.Count; i++)
            {
                JournalReader.LapRecord inLap = byLap[i];
                if (!inLap.InLap) continue;
                JournalReader.LapRecord outLap = byLap.Skip(i + 1)
                    .FirstOrDefault(l => l.OutLap && l.Lap > inLap.Lap && l.Lap <= inLap.Lap + 2);

                var s = new StopInfo { InLap = inLap.Lap, OutLap = outLap?.Lap ?? 0 };
                JournalReader.PitStop rec = hh?.Where(p => Math.Abs(p.Lap - inLap.Lap) <= 1)
                                              .OrderBy(p => Math.Abs(p.Lap - inLap.Lap)).FirstOrDefault();
                if (rec != null)
                {
                    used.Add(rec.Lap);
                    s.StopS = rec.StopS;
                    s.LaneS = rec.LaneS;
                    s.FuelOnly = rec.FuelOnly;
                }
                s.Yellow = IsYellow(inLap.Flag) || IsYellow(outLap?.Flag) || IsYellow(rec?.Flag);

                if (outLap != null)
                {
                    int lo = inLap.Lap - 6, hi = outLap.Lap + 6;
                    var around = byLap.Where(l => l.Lap >= lo && l.Lap <= hi && !l.InLap && !l.OutLap).ToList();
                    double pace = s.Yellow
                        ? Median(around.Where(l => IsYellow(l.Flag)).Select(l => l.Time))
                        : Median(around.Where(l => l.IsGreenRunning).Select(l => l.Time));
                    int count = s.Yellow ? around.Count(l => IsYellow(l.Flag)) : around.Count(l => l.IsGreenRunning);
                    if (count >= (s.Yellow ? 2 : 3)) s.LossS = inLap.Time + outLap.Time - 2 * pace;
                }
                result.Add(s);
            }

            if (hh != null)
                foreach (JournalReader.PitStop p in hh)
                    if (!used.Contains(p.Lap))
                        result.Add(new StopInfo
                        {
                            InLap = p.Lap, StopS = p.StopS, LaneS = p.LaneS, FuelOnly = p.FuelOnly,
                            Yellow = IsYellow(p.Flag),
                        });

            return result.OrderBy(s => s.InLap).ToList();
        }

        public static bool IsRoutine(StopInfo s)
            => !double.IsNaN(s.LossS) && s.LossS > 0 && s.LossS < MaxRoutineLossS
               && (double.IsNaN(s.StopS) || s.StopS < MaxRoutineStopS);

        /// <summary>Median cost of routine stops under one flag. what: "drive" (loss minus
        /// stationary: the typed drive-through loss), "loss" (the whole stop), "stationary",
        /// "lane", or "count" (how many routine stops the median is over). NaN when there are none.</summary>
        public static double MedianStop(IEnumerable<StopInfo> stops, bool yellow, string what)
        {
            var pick = stops.Where(s => s.Yellow == yellow && IsRoutine(s));
            switch ((what ?? "drive").ToLowerInvariant())
            {
                case "loss":       return Median(pick.Select(s => s.LossS));
                case "stationary": return Median(pick.Select(s => s.StopS));
                case "lane":       return Median(pick.Select(s => s.LaneS));
                case "count":      return pick.Count();
                default:           return Median(pick.Where(s => !double.IsNaN(s.StopS) && s.DriveS > 0).Select(s => s.DriveS));
            }
        }

        // ---- pit exit -----------------------------------------------------------------------

        /// <summary>Where a car rejoins if it stops now and loses <c>loss</c> seconds.</summary>
        public sealed class Rejoin
        {
            public int PositionNow, PositionAfter;      // in class
            public string Ahead, Behind;                // class cars either side after the stop
            public double AheadGap = double.NaN;        // we'd be this far behind Ahead
            public double BehindGap = double.NaN;       // Behind would be this far behind us
            public int Traffic;                         // cars of any class within the window on the road
            public string TrafficCars = "";             // "#7 GTP +0.8 · #57 GTD -1.2"
        }

        /// <summary>
        /// Rejoin position after a stop costing <paramref name="loss"/> seconds.
        ///
        /// Gaps in the race: for each car, its race time at the latest lap both cars have
        /// completed, minus ours (positive = behind us). That is exactly how timing measures a
        /// gap, and it holds for cars laps down. A stop makes us <paramref name="loss"/> seconds
        /// later everywhere, so every class car with a gap between 0 and the loss ends up ahead.
        ///
        /// Traffic on the road: when each car last crossed the line relative to us, shifted by
        /// the loss and wrapped into one lap; cars within <paramref name="window"/> seconds will
        /// be around us when we're back up to speed. It assumes everyone keeps the lap time they
        /// have, so it's a guide for the next lap or two, not for faster classes far away.
        /// Cars that haven't crossed the line for 3 laps (in the garage, retired) are left out.
        /// </summary>
        public static Rejoin PitExit(string us, double loss, string cls,
                                     IReadOnlyDictionary<string, SortedDictionary<int, double>> crossings,
                                     Func<string, string> classOf, double lapRef, double window = 2.0)
        {
            if (!crossings.TryGetValue(us, out var ours) || ours.Count == 0) return null;
            if (double.IsNaN(loss) || loss < 0 || double.IsNaN(lapRef) || lapRef <= 0) return null;
            int n = ours.Keys.Last();
            double usLast = ours[n];
            double now = crossings.Values.Where(c => c.Count > 0).Max(c => c.Values.Last());

            var classGaps = new List<(string Car, double Gap)>();
            var traffic = new List<(string Car, string Cls, double Off)>();
            foreach (var kv in crossings)
            {
                string car = kv.Key;
                SortedDictionary<int, double> theirs = kv.Value;
                if (car == us || theirs.Count == 0) continue;
                double theirLast = theirs.Values.Last();
                if (theirLast < now - 3 * lapRef) continue;

                string carClass = classOf(car);
                if (string.Equals(carClass, cls, StringComparison.OrdinalIgnoreCase)
                    && TryCommonGap(ours, theirs, out double gap))
                    classGaps.Add((car, gap));

                double off = theirLast - usLast - loss;
                off -= lapRef * Math.Round(off / lapRef);
                if (Math.Abs(off) <= window) traffic.Add((car, carClass ?? "", off));
            }

            var r = new Rejoin
            {
                PositionNow = 1 + classGaps.Count(g => g.Gap < 0),
                PositionAfter = 1 + classGaps.Count(g => g.Gap < loss),
                Traffic = traffic.Count,
                TrafficCars = string.Join(" · ", traffic.OrderBy(t => Math.Abs(t.Off))
                    .Select(t => "#" + t.Car + " " + t.Cls + " " + t.Off.ToString("+0.0;-0.0", CultureInfo.InvariantCulture))),
            };
            var ahead = classGaps.Where(g => g.Gap < loss).OrderByDescending(g => g.Gap).FirstOrDefault();
            if (ahead.Car != null) { r.Ahead = ahead.Car; r.AheadGap = loss - ahead.Gap; }
            var behind = classGaps.Where(g => g.Gap >= loss).OrderBy(g => g.Gap).FirstOrDefault();
            if (behind.Car != null) { r.Behind = behind.Car; r.BehindGap = behind.Gap - loss; }
            return r;
        }

        /// <summary>Their race time minus ours at the latest lap both have completed (looking
        /// back up to 5 laps for a gap in either log).</summary>
        public static bool TryCommonGap(SortedDictionary<int, double> ours, SortedDictionary<int, double> theirs, out double gap)
        {
            gap = double.NaN;
            int k = Math.Min(ours.Keys.Last(), theirs.Keys.Last());
            for (int lap = k; lap >= k - 5 && lap >= 0; lap--)
                if (ours.TryGetValue(lap, out double a) && theirs.TryGetValue(lap, out double b))
                {
                    gap = b - a;
                    return true;
                }
            return false;
        }

        // ---- stint and tires ----------------------------------------------------------------

        public sealed class StintInfo
        {
            public int StartLap;                 // first lap of this stint
            public int Laps;                     // laps run in it, including the current one
            public int GreenLaps;                // green running laps in it
            public double Trend = double.NaN;    // lap-time change per lap (s), Theil-Sen, >= 5 green laps
            public double Pace = double.NaN;     // median of the last 5 green laps
            public int TireAge;                  // laps on the current tires
            public bool TireAgeKnown = true;     // false when the last stop didn't say fuel-only or not
            public string LastStop = "";         // "Fuel only" / "Tires" / "" (no stop, or unknown)
        }

        /// <summary>
        /// The car's current stint: how long, its lap-time trend, its pace, and the age of its
        /// tires. A fuel-only stop keeps the old set, so tire age runs back to the last stop
        /// that took tires (the race start if none). The trend is the raw lap-time slope, so it
        /// includes the car getting lighter as fuel burns; see TireCall for the tire part.
        /// </summary>
        public static StintInfo Stint(IList<JournalReader.LapRecord> laps, IList<StopInfo> stops, int currentLap)
        {
            var info = new StintInfo();
            var last = laps.OrderBy(l => l.Lap).LastOrDefault();
            int start = Math.Max(1, last?.StintStart ?? 1);
            var lastStop = stops.Where(s => s.InLap < currentLap).OrderBy(s => s.InLap).LastOrDefault();
            if (lastStop != null) start = Math.Max(start, lastStop.OutLap > 0 ? lastStop.OutLap : lastStop.InLap + 1);
            info.StartLap = start;
            info.Laps = Math.Max(0, currentLap - start + 1);

            var green = laps.Where(l => l.Lap >= start && l.IsGreenRunning).OrderBy(l => l.Lap).ToList();
            double med = Median(green.Select(l => l.Time));
            var clean = green.Where(l => l.Time <= med * 1.07).ToList();
            info.GreenLaps = clean.Count;
            if (clean.Count >= 5) info.Trend = TheilSen(clean.Select(l => ((double)l.Lap, l.Time)).ToList());
            info.Pace = GreenPace(clean.Count > 0 ? clean : laps, 5);

            int changedAt = 0;   // the race start
            info.TireAgeKnown = true;
            foreach (StopInfo s in stops.Where(s => s.InLap < currentLap).OrderByDescending(s => s.InLap))
            {
                if (s == lastStop) info.LastStop = s.FuelOnly == true ? "Fuel only" : s.FuelOnly == false ? "Tires" : "";
                if (s.FuelOnly == true) continue;
                if (s.FuelOnly == null && s == lastStop) info.TireAgeKnown = false;
                changedAt = s.OutLap > 0 ? s.OutLap - 1 : s.InLap;
                break;
            }
            info.TireAge = Math.Max(0, currentLap - changedAt);
            return info;
        }

        /// <summary>
        /// How long a tire change adds to a stop: median stationary time of routine green stops
        /// that took tires, minus that of fuel-only stops. NaN unless there are at least two of
        /// each. Pass every car of a class: one car's few stops can't tell the two apart.
        /// </summary>
        public static double TireChangeS(IEnumerable<StopInfo> stops)
        {
            var green = stops.Where(s => !s.Yellow && !double.IsNaN(s.StopS) && s.StopS < MaxRoutineStopS).ToList();
            var tires = green.Where(s => s.FuelOnly == false).Select(s => s.StopS).ToList();
            var fuel = green.Where(s => s.FuelOnly == true).Select(s => s.StopS).ToList();
            if (tires.Count < 2 || fuel.Count < 2) return double.NaN;
            return Median(tires) - Median(fuel);
        }

        /// <summary>
        /// Seconds gained by skipping tires at the next stop (negative: changing them is
        /// better). Model: a lap gets slower by <c>deg</c> seconds for each lap of age on the
        /// tires, where deg = the stint trend + the lap time a lap's fuel burn gives back
        /// (<paramref name="fuelEffect"/>, which the raw trend hides). Keeping tires of age A
        /// for N more laps costs deg x A on every one of those laps; changing them costs the
        /// tire-change time. NaN when an input is missing.
        /// </summary>
        public static double TireCall(double trend, double fuelEffect, int tireAge, int nextStintLaps, double tireChangeS)
        {
            if (double.IsNaN(trend) || double.IsNaN(tireChangeS) || nextStintLaps <= 0) return double.NaN;
            double deg = Math.Max(0, trend + (double.IsNaN(fuelEffect) ? 0 : fuelEffect));
            return tireChangeS - deg * tireAge * nextStintLaps;
        }

        // ---- drivers ------------------------------------------------------------------------

        public sealed class DriverInfo
        {
            public string Name, Category = "";
            public double DriveS = double.NaN, MinLeftS = double.NaN, MaxLeftS = double.NaN;
        }

        /// <summary>A car's drivers from the per-driver channel families, most time in the
        /// car first.</summary>
        public static List<DriverInfo> Drivers(IDictionary<string, string> drive, IDictionary<string, string> minLeft,
                                               IDictionary<string, string> maxLeft, IDictionary<string, string> category)
        {
            double Num(IDictionary<string, string> d, string k)
                => d != null && d.TryGetValue(k, out string v)
                   && double.TryParse(v, NumberStyles.Any, CultureInfo.InvariantCulture, out double x) ? x : double.NaN;

            return drive.Keys.Select(name => new DriverInfo
                {
                    Name = name,
                    DriveS = Num(drive, name),
                    MinLeftS = Num(minLeft, name),
                    MaxLeftS = Num(maxLeft, name),
                    Category = category != null && category.TryGetValue(name, out string c) ? c ?? "" : "",
                })
                .OrderByDescending(d => double.IsNaN(d.DriveS) ? -1 : d.DriveS).ThenBy(d => d.Name, StringComparer.Ordinal)
                .ToList();
        }
    }
}
