using System;
using ExcelDna.Integration;

namespace Pitwall.Addin
{
    /// <summary>
    /// The worksheet functions the strategist's workbook calls. All are RTD/push:
    /// a cell updates itself when a new value arrives - no macros, no polling in the
    /// sheet. If the add-in or feed is down, wrap in IFERROR to blank the cell.
    ///
    /// Full reference, with every channel: docs/api.md. Keep it in step when adding one.
    ///
    /// The first arg is the CAR KEY. Per-car channels (lap, last_lap_s, energy_used_stint,
    /// energy_lap, ...) take the car number; SESSION-WIDE channels
    /// (time_remaining, session_time, flag) are keyed to "*", not a car number:
    ///
    ///   =IFERROR(PW.Live("96","lap"),"")             ' per-car:  car number
    ///   =IFERROR(PW.Live("*","time_remaining"),"")   ' session-wide: "*"
    ///   =PW.Status()    ->  "LIVE" / "STALE" / "OFFLINE"
    ///   =PW.Age()       ->  seconds since the feed last updated
    /// </summary>
    public static class Functions
    {
        private const string Category = "Pitwall";
        private const string CarHelp = "car number as HH shows it, e.g. \"96\" (text); \"*\" for session-wide channels";
        private const string ChannelHelp = "journal channel, e.g. \"lap\", \"last_lap_s\", \"energy_lap\" (see docs/api.md)";

        [ExcelFunction(Name = "PW.Live", Category = Category, Description = "Latest journal value for a car + channel")]
        public static object Live(
            [ExcelArgument(Description = CarHelp)] string car,
            [ExcelArgument(Description = ChannelHelp)] string channel)
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return ExcelError.ExcelErrorNA;
            return ExcelAsyncUtil.Observe("PW.Live", new object[] { car, channel },
                () => new ValueObservable(reader, reader.Key(car, channel)));
        }

        /// <summary>
        /// Live ESTIMATE of a car's stint energy - a model, NOT telemetry (a separate
        /// function name from PW.Live on purpose, so a modelled number is never mistaken
        /// for a measured one). You supply the event's BoP figures; the feed supplies the
        /// laps. field: "remaining" (MJ, default) | "pct" | "used" | "laps" | "stintlap".
        ///
        ///   =IFERROR(PW.EnergyEst("96", $B$1, $B$2), "")          ' MJ left this stint
        ///   =IFERROR(PW.EnergyEst("96", $B$1, $B$2, "laps"), "")  ' laps of energy left
        ///
        /// where B1 = MJ per lap, B2 = MJ per full stint (from the BoP sheet).
        /// </summary>
        [ExcelFunction(Name = "PW.EnergyEst", Category = Category, Description = "Estimated stint energy for a car (MODEL, not telemetry)")]
        public static object EnergyEst(
            [ExcelArgument(Description = CarHelp)] string car,
            [ExcelArgument(Description = "MJ burned per lap (BoP)")] double energyPerLap,
            [ExcelArgument(Description = "MJ allowed per full stint (BoP)")] double stintEnergy,
            [ExcelArgument(Description = "remaining (MJ) | pct | used | laps | stintlap")] object field)
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return ExcelError.ExcelErrorNA;
            string f = field is string s ? s : "remaining";
            return ExcelAsyncUtil.Observe("PW.EnergyEst", new object[] { car, energyPerLap, stintEnergy, f },
                () => new EnergyEstObservable(reader, car, energyPerLap, stintEnergy, f));
        }

        /// <summary>
        /// A car's BEST-AVAILABLE energy remaining: real HH telemetry when it's flowing, otherwise
        /// the modelled estimate - the value swaps seamlessly the moment telemetry appears. Pair it
        /// with PW.EnergySource to show which one you're looking at. You supply the BoP numbers the
        /// estimate needs (and that scale the measured percentage). field: "remaining" (MJ) | "pct".
        ///
        ///   =IFERROR(PW.Energy("96", $B$1, $B$2), "")           ' MJ left  (B1=MJ/lap, B2=MJ/stint)
        ///   =IFERROR(PW.EnergySource("96"), "")                 ' "HH" | "EST" | "NONE"
        ///
        /// Use PW.EnergyEst instead when you always want the model (e.g. a rival, even if a stray
        /// measured value exists); use PW.Energy when you want "the real thing if we have it".
        /// </summary>
        [ExcelFunction(Name = "PW.Energy", Category = Category, Description = "Energy remaining - real HH telemetry if flowing, else the estimate")]
        public static object Energy(
            [ExcelArgument(Description = CarHelp)] string car,
            [ExcelArgument(Description = "MJ burned per lap (BoP), for the estimate")] double energyPerLap,
            [ExcelArgument(Description = "MJ allowed per full stint (BoP)")] double stintEnergy,
            [ExcelArgument(Description = "remaining (MJ) | pct")] object field)
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return ExcelError.ExcelErrorNA;
            string f = field is string s ? s : "remaining";
            return ExcelAsyncUtil.Observe("PW.Energy", new object[] { car, energyPerLap, stintEnergy, f },
                () => new EnergyObservable(reader, car, energyPerLap, stintEnergy, f));
        }

        /// <summary>
        /// Where a car's energy number is coming from: "HH" (real HH telemetry is flowing),
        /// "EST" (no telemetry - the rough model), or "NONE" (feed down / no data). Tracks PW.Energy
        /// exactly - if this says HH, PW.Energy returned measured telemetry; if EST, the estimate.
        ///
        ///   =IFERROR(PW.EnergySource("96"), "")     ' put next to the PW.Energy cell as a badge
        /// </summary>
        [ExcelFunction(Name = "PW.EnergySource", Category = Category, Description = "Energy provenance: HH (telemetry) | EST (estimate) | NONE")]
        public static object EnergySrc([ExcelArgument(Description = CarHelp)] string car)
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return EnergySource.None;
            return ExcelAsyncUtil.Observe("PW.EnergySource", new object[] { car },
                () => new EnergySourceObservable(reader, car));
        }

        /// <summary>
        /// Laps of running a car has left on its MEASURED energy (the raw energy_remaining_mj
        /// channel - live telemetry for your own car, or the simulator in a dry run). You supply
        /// the burn rate; optional reserve (MJ) is energy to keep in hand. The burn rate can be a
        /// live figure - e.g. a rolling mean of per-lap consumption:
        ///
        ///   =IFERROR(PW.EnergyLaps("96", $B$1), "")                                   ' B1 = MJ/lap
        ///   =IFERROR(PW.EnergyLaps("96", PW.Stat("96","energy_consumed_last_lap_mj","mean",5)), "")
        ///
        /// Blanks (#N/A) when offline or the car has no measured energy yet.
        /// </summary>
        [ExcelFunction(Name = "PW.EnergyLaps", Category = Category, Description = "Laps of running left from a car's MEASURED energy remaining")]
        public static object EnergyLaps(
            [ExcelArgument(Description = CarHelp)] string car,
            [ExcelArgument(Description = "MJ burned per lap")] double burnPerLap,
            [ExcelArgument(Description = "reserve MJ to keep in hand (default 0)")] object reserve)
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return ExcelError.ExcelErrorNA;
            double res = reserve is double d && d > 0 ? d : 0;
            return ExcelAsyncUtil.Observe("PW.EnergyLaps", new object[] { car, burnPerLap, res },
                () => new PitObservable(reader, car, burnPerLap, res, "laps"));
        }

        /// <summary>
        /// The lap a car must pit by, projected from its MEASURED energy remaining: laps
        /// completed now plus the whole laps of runway left (a partial lap floors down). Same
        /// inputs as PW.EnergyLaps.
        ///
        ///   =IFERROR(PW.PitBy("96", $B$1), "")            ' e.g. 47  -> pit by lap 47
        ///   =IFERROR(PW.PitBy("96", $B$1, 40), "")        ' keep 40 MJ in reserve
        /// </summary>
        [ExcelFunction(Name = "PW.PitBy", Category = Category, Description = "Lap a car must pit by, from its MEASURED energy remaining")]
        public static object PitBy(
            [ExcelArgument(Description = CarHelp)] string car,
            [ExcelArgument(Description = "MJ burned per lap")] double burnPerLap,
            [ExcelArgument(Description = "reserve MJ to keep in hand (default 0)")] object reserve)
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return ExcelError.ExcelErrorNA;
            double res = reserve is double d && d > 0 ? d : 0;
            return ExcelAsyncUtil.Observe("PW.PitBy", new object[] { car, burnPerLap, res },
                () => new PitObservable(reader, car, burnPerLap, res, "pitby"));
        }

        /// <summary>
        /// A windowed STATISTIC over a car+channel's recent history - the World-B primitive.
        /// stat: last | first | mean | median | min | max | range | std | var | slope | delta |
        /// count | sum. window = number of most-recent samples (blank = all retained, up to
        /// JournalReader.HistoryCap). Same car-key rule as PW.Live ("*" for session-wide).
        /// Compose cross-car (World A) in the sheet - e.g. a rolling pace gap:
        ///
        ///   =IFERROR(PW.Stat("96","last_lap_s","mean",5) - PW.Stat("12","last_lap_s","mean",5), "")
        ///   =IFERROR(PW.Stat("96","last_lap_s","slope",8), "")   ' degradation trend
        ///   =IFERROR(PW.Stat("96","last_lap_s","std",10), "")    ' pace consistency
        ///
        /// Blanks (#N/A) when offline or the window is too short; #VALUE! for an unknown stat.
        /// Only numeric channels accumulate history (flags/clock strings never will).
        /// </summary>
        [ExcelFunction(Name = "PW.Stat", Category = Category, Description = "Windowed statistic over a car+channel's recent history")]
        public static object Stat(
            [ExcelArgument(Description = CarHelp)] string car,
            [ExcelArgument(Description = ChannelHelp)] string channel,
            [ExcelArgument(Description = "last|first|mean|median|min|max|range|std|var|slope|delta|count|sum")] string stat,
            [ExcelArgument(Description = "window: number of most-recent samples; blank = all retained")] object window,
            [ExcelArgument(Description = "TRUE or \"green\" = green-flag laps only; \"yellow\" = yellow laps only (never in/out laps); blank = all")] object greenOnly)
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return ExcelError.ExcelErrorNA;
            int w = window is double d && d >= 1 ? (int)Math.Min(d, JournalReader.HistoryCap) : 0;   // 0 = all
            LapKind? only = greenOnly switch
            {
                bool b when b => LapKind.Green,
                string s when s.Equals("green", StringComparison.OrdinalIgnoreCase) => LapKind.Green,
                string s when s.Equals("yellow", StringComparison.OrdinalIgnoreCase) => LapKind.Yellow,
                _ => null,
            };
            string tag = only?.ToString() ?? "";
            return ExcelAsyncUtil.Observe("PW.Stat", new object[] { car, channel, stat, (double)w, tag },
                () => new StatObservable(reader, car, channel, stat, w, only));
        }

        /// <summary>
        /// Which car is at a class position right now, from HH's per-lap class position.
        /// Lets a rival table fill itself: row k asks for the car at P k in our class.
        ///   =IFERROR(PW.ClassCar("GTD", 3), "")   -> "96"
        /// Blank (#N/A) when no car holds that place or the feed is down.
        /// </summary>
        [ExcelFunction(Name = "PW.ClassCar", Category = Category, Description = "Car number at a position within a class")]
        public static object ClassCar(
            [ExcelArgument(Name = "class", Description = "class as HH names it, e.g. \"GTD\", \"GTP\"")] string cls,
            [ExcelArgument(Description = "position within the class, 1 = class leader")] double position)
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return ExcelError.ExcelErrorNA;
            int pos = (int)position;
            return ExcelAsyncUtil.Observe("PW.ClassCar", new object[] { cls, (double)pos },
                () => new ClassCarObservable(reader, cls, pos));
        }

        // ---- strategy tools (requirements R8; maths in Strategy.cs, docs/strategy-tools.md) ----

        private static object View(string name, object[] key, Func<JournalReader, object> view)
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return ExcelError.ExcelErrorNA;
            return ExcelAsyncUtil.Observe(name, key, () => new ViewObservable(reader, view));
        }

        private static int Int(object o, int fallback) => o is double d ? (int)d : fallback;
        private static double Dbl(object o, double fallback) => o is double d ? d : fallback;

        /// <summary>
        /// Session time, in seconds, at which the session flag last went green after a
        /// caution (yellow, code 60 or red). Blank until the first restart.
        ///   =IFERROR(PW.Live("*","session_time")-PW.Restart(),"")   ' s since the restart
        /// </summary>
        [ExcelFunction(Name = "PW.Restart", Category = Category, Description = "Session time (s) of the last restart from a caution")]
        public static object Restart()
            => View("PW.Restart", new object[0], r => RaceView.Restart(r));

        /// <summary>
        /// Cars in the session with at least one lap: all classes, or one.
        ///   =IFERROR(PW.Field(),"")        -> 47
        ///   =IFERROR(PW.Field("GTD"),"")   -> 22
        /// </summary>
        [ExcelFunction(Name = "PW.Field", Category = Category, Description = "Cars in the session with a lap logged (all, or one class)")]
        public static object Field(
            [ExcelArgument(Name = "class", Description = "optional: class as HH names it; empty = every class")] object cls)
        {
            string c = cls is string s ? s : "";
            return View("PW.Field", new object[] { c }, r => RaceView.Field(r, c));
        }

        /// <summary>
        /// One pit stop of a car, measured from HH. n = 1 is the latest stop.
        ///   =IFERROR(PW.Pit("96","drive"),"")   ' drive-through loss of our last stop, s
        /// field: count | lap | loss | drive | stationary | lane | tires | flag
        /// </summary>
        [ExcelFunction(Name = "PW.Pit", Category = Category, Description = "One pit stop of a car: loss, stationary time, tires (HH)")]
        public static object Pit(
            [ExcelArgument(Description = CarHelp)] string car,
            [ExcelArgument(Description = "count | lap | loss | drive | stationary | lane | tires | flag")] string field,
            [ExcelArgument(Description = "which stop, counting back: 1 = latest (default)")] object n)
        {
            int k = Int(n, 1);
            return View("PW.Pit", new object[] { car, field, (double)k }, r => RaceView.Pit(r, car, field, k));
        }

        /// <summary>
        /// Median cost of routine stops, for one car or a whole class.
        ///   =IFERROR(PW.PitLoss("GTD","green"),"")   ' class drive-through loss under green, s
        /// what: drive (default: loss minus stationary) | loss | stationary | lane | count
        /// </summary>
        [ExcelFunction(Name = "PW.PitLoss", Category = Category, Description = "Median measured pit-stop cost for a car or class")]
        public static object PitLoss(
            [ExcelArgument(Description = "car number, or a class name for the whole class")] string scope,
            [ExcelArgument(Description = "\"green\" (default) or \"yellow\"")] object flag,
            [ExcelArgument(Description = "drive (default) | loss | stationary | lane | count")] object what)
        {
            bool yellow = flag is string f && f.Equals("yellow", StringComparison.OrdinalIgnoreCase);
            string w = what as string ?? "drive";
            return View("PW.PitLoss", new object[] { scope, yellow ? "yellow" : "green", w },
                        r => RaceView.PitLoss(r, scope, yellow, w));
        }

        /// <summary>
        /// Where a car rejoins its class if it stops now and loses `loss` seconds.
        ///   =IFERROR(PW.PitExit("96", 64, "position"),"")
        /// field: position | now | ahead | ahead_gap | behind | behind_gap | traffic | traffic_cars
        /// </summary>
        [ExcelFunction(Name = "PW.PitExit", Category = Category, Description = "Rejoin position and gaps if a car stops now")]
        public static object PitExit(
            [ExcelArgument(Description = CarHelp)] string car,
            [ExcelArgument(Description = "what the stop costs, s (in-lap + out-lap over two laps at pace)")] double loss,
            [ExcelArgument(Description = "position | now | ahead | ahead_gap | behind | behind_gap | traffic | traffic_cars")] string field,
            [ExcelArgument(Description = "traffic window, s either side (default 2)")] object window)
        {
            double w = Dbl(window, 2.0);
            return View("PW.PitExit", new object[] { car, Math.Round(loss, 1), field, w },
                        r => RaceView.PitExit(r, car, loss, field, w));
        }

        /// <summary>
        /// A car's current stint: laps, lap-time trend, pace and tire age.
        ///   =IFERROR(PW.Stint("57","trend"),"")   ' s per lap, Theil-Sen over clean green laps
        /// field: laps | start | green | trend | pace | tire_age | last_stop | hh_trend
        /// </summary>
        [ExcelFunction(Name = "PW.Stint", Category = Category, Description = "A car's stint: laps, lap-time trend, pace, tire age")]
        public static object Stint(
            [ExcelArgument(Description = CarHelp)] string car,
            [ExcelArgument(Description = "laps | start | green | trend | pace | tire_age | last_stop | hh_trend")] string field)
            => View("PW.Stint", new object[] { car, field }, r => RaceView.Stint(r, car, field));

        /// <summary>
        /// Class-wide tire numbers from the field's own stops and stints.
        ///   =IFERROR(PW.Tires("GTD","change_s"),"")   ' what a tire change adds to a stop, s
        /// field: change_s | trend | cars
        /// </summary>
        [ExcelFunction(Name = "PW.Tires", Category = Category, Description = "Class tire numbers: change time, lap-time trend")]
        public static object Tires(
            [ExcelArgument(Description = "class name, or a car number for its class")] string scope,
            [ExcelArgument(Description = "change_s | trend | cars")] string field)
            => View("PW.Tires", new object[] { scope, field }, r => RaceView.Tires(r, scope, field));

        /// <summary>
        /// Seconds gained by skipping tires at the next stop (negative: change them).
        ///   =IFERROR(PW.TireCall("96", 38, 0.03),"")
        /// </summary>
        [ExcelFunction(Name = "PW.TireCall", Category = Category, Description = "Seconds gained by skipping tires next stop")]
        public static object TireCall(
            [ExcelArgument(Description = CarHelp)] string car,
            [ExcelArgument(Description = "laps of the next stint")] double laps,
            [ExcelArgument(Description = "lap time gained per lap of fuel burned, s (blank = 0)")] object fuelEffect)
        {
            double fe = Dbl(fuelEffect, 0);
            int n = (int)laps;
            return View("PW.TireCall", new object[] { car, (double)n, fe }, r => RaceView.TireCall(r, car, n, fe));
        }

        /// <summary>
        /// One driver of a car (most time in the car first) and their driving time.
        ///   =IFERROR(PW.Driver("96",1,"min_left"),"")   ' s until the minimum is reached
        /// field: count | name | category | time | min_left | max_left | in_car
        /// </summary>
        [ExcelFunction(Name = "PW.Driver", Category = Category, Description = "A driver of a car and their driving time")]
        public static object Driver(
            [ExcelArgument(Description = CarHelp)] string car,
            [ExcelArgument(Description = "1 = most time in the car")] double index,
            [ExcelArgument(Description = "count | name | category | time | min_left | max_left | in_car")] string field)
        {
            int i = (int)index;
            return View("PW.Driver", new object[] { car, (double)i, field }, r => RaceView.Driver(r, car, i, field));
        }

        [ExcelFunction(Name = "PW.Status", Category = Category, Description = "Feed status: LIVE / STALE / OFFLINE")]
        public static object Status()
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return "OFFLINE";
            return ExcelAsyncUtil.Observe("PW.Status", new object[0],
                () => new StatusObservable(reader, ageMode: false));
        }

        [ExcelFunction(Name = "PW.Age", Category = Category, Description = "Seconds since the feed last updated")]
        public static object Age()
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return ExcelError.ExcelErrorNA;
            return ExcelAsyncUtil.Observe("PW.Age", new object[0],
                () => new StatusObservable(reader, ageMode: true));
        }

        /// <summary>
        /// One-cell self-check for support: version, feed status, and the journal path.
        /// If a cell shows #NAME? the add-in isn't loaded at all (usually the wrong-bitness
        /// .xll - run Install-Pitwall.ps1); if it returns text, the add-in is healthy and the
        /// text tells you whether a feed is reaching it. A plain snapshot (press F9 to refresh).
        /// </summary>
        [ExcelFunction(Name = "PW.Diag", Category = Category, Description = "Self-check: version, status, journal path")]
        public static object Diag()
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return "Pitwall add-in loaded, reader not started";

            object ver = typeof(Functions).Assembly.GetName().Version;
            double age = reader.HeartbeatAgeSeconds;
            string status = double.IsInfinity(age) ? "no feed yet"
                : age > JournalReader.OfflineAfterSeconds ? "OFFLINE"
                : age <= JournalReader.StaleAfterSeconds ? "LIVE" : "STALE";
            string path = string.IsNullOrEmpty(reader.ActivePath) ? "(no journal found)" : reader.ActivePath;
            return "Pitwall " + ver + " | " + status + " | journal: " + path;
        }
    }
}
