using System;
using ExcelDna.Integration;

namespace Pitwall.Addin
{
    /// <summary>
    /// The push mechanism behind every PW.* cell. Excel-DNA's ExcelAsyncUtil.Observe subscribes
    /// once per distinct call; we hook that subscription to JournalReader's single shared clock
    /// (reader.OnTick), so a workbook full of live cells costs one timer in total.
    ///
    /// Each tick the subclass's <see cref="Compute"/> produces the cell's value from the reader;
    /// the base class pushes it only when it changed, so a quiet channel costs nothing and Excel
    /// isn't asked to recalculate for nothing. Compute must be a pure read and must return #N/A
    /// (ExcelError.ExcelErrorNA) when there's nothing honest to show - in particular when the feed
    /// is OFFLINE, so a dead feed never leaves a frozen number looking live; the sheet's IFERROR
    /// then blanks the cell.
    /// </summary>
    internal abstract class TickObservable : IExcelObservable
    {
        protected readonly JournalReader Reader;

        protected TickObservable(JournalReader reader) { Reader = reader; }

        /// <summary>The cell's value right now. Internal so tests can call it directly.</summary>
        internal abstract object Compute();

        public IDisposable Subscribe(IExcelObserver observer)
        {
            object last = null;
            bool hasLast = false;
            object gate = new object();

            void Push()
            {
                object next = Compute();
                lock (gate)   // first push (thread pool) can race the first clock tick
                {
                    if (hasLast && Equals(next, last)) return;
                    last = next;
                    hasLast = true;
                }
                observer.OnNext(next);
            }

            return Reader.OnTick(Push);
        }

        protected static readonly object NA = ExcelError.ExcelErrorNA;
    }

    /// <summary>PW.Live: the latest raw value of one car + channel, as text.</summary>
    internal sealed class ValueObservable : TickObservable
    {
        private readonly string _key;

        public ValueObservable(JournalReader reader, string key) : base(reader) { _key = key; }

        internal override object Compute()
        {
            if (Reader.IsOffline) return NA;
            return Reader.TryGetByKey(_key, out JournalReader.Cell cell) ? cell.Value : NA;
        }
    }

    /// <summary>
    /// PW.Stat: a windowed statistic over one (car, channel)'s recent numeric history, optionally
    /// green-flag laps only. #N/A while the window is too short; #VALUE! for an unknown stat name,
    /// so a typo surfaces instead of quietly blanking.
    /// </summary>
    internal sealed class StatObservable : TickObservable
    {
        private readonly string _car, _channel, _stat;
        private readonly int _window;
        private readonly LapKind? _only;

        public StatObservable(JournalReader reader, string car, string channel, string stat, int window,
                              LapKind? only = null) : base(reader)
        {
            _car = car;
            _channel = channel;
            _stat = stat;
            _window = window;
            _only = only;
        }

        internal override object Compute()
        {
            if (Reader.IsOffline) return NA;
            double[] xs = Reader.History(_car, _channel, _window, _only);
            switch (Series.Reduce(_stat, xs, out double v))
            {
                case Series.Result.Ok:          return v;
                case Series.Result.UnknownStat: return ExcelError.ExcelErrorValue;
                default:                        return NA;
            }
        }
    }

    /// <summary>PW.ClassCar: the car at a position within a class, so rival tables fill themselves.</summary>
    internal sealed class ClassCarObservable : TickObservable
    {
        private readonly string _class;
        private readonly int _position;

        public ClassCarObservable(JournalReader reader, string cls, int position) : base(reader)
        {
            _class = cls;
            _position = position;
        }

        internal override object Compute()
        {
            if (Reader.IsOffline) return NA;
            return (object)Reader.ClassCarAt(_class, _position) ?? NA;
        }
    }

    /// <summary>The strategy functions (PW.Pit, PW.PitExit, ...): a RaceView read, pushed when it
    /// changes. Null from the view means nothing honest to show, so #N/A, as is a dead feed.</summary>
    internal sealed class ViewObservable : TickObservable
    {
        private readonly Func<JournalReader, object> _view;

        public ViewObservable(JournalReader reader, Func<JournalReader, object> view) : base(reader) { _view = view; }

        internal override object Compute()
        {
            if (Reader.IsOffline) return NA;
            try { return _view(Reader) ?? NA; }
            catch { return NA; }   // a half-written race log must never break a cell
        }
    }

    /// <summary>PW.Status / PW.Age: feed health from the plugin's heartbeat. Thresholds come
    /// from JournalReader so "OFFLINE" here is exactly the point where live cells blank.</summary>
    internal sealed class StatusObservable : TickObservable
    {
        private readonly bool _ageMode;

        public StatusObservable(JournalReader reader, bool ageMode) : base(reader) { _ageMode = ageMode; }

        internal override object Compute()
        {
            double age = Reader.HeartbeatAgeSeconds;
            if (_ageMode) return double.IsInfinity(age) ? NA : Math.Round(age, 1);
            return age > JournalReader.OfflineAfterSeconds ? "OFFLINE"
                 : age <= JournalReader.StaleAfterSeconds ? "LIVE"
                 : "STALE";
        }
    }

    // ---- energy model (MJ, from the event's BoP numbers) -----------------------------------
    // These predate HH's own energy feed (energy_* channels, % of tank) and work in MJ from the
    // strategist's BoP figures. The race workbook now reads HH's % channels directly through
    // PW.Live / PW.Stat; these remain for MJ-based sheets and for cars without telemetry.

    /// <summary>PW.EnergyEst: modelled stint energy from laps this stint x BoP energy per lap.</summary>
    internal sealed class EnergyEstObservable : TickObservable
    {
        private readonly string _car, _field;
        private readonly double _energyPerLap, _stintEnergy;

        public EnergyEstObservable(JournalReader reader, string car, double energyPerLap, double stintEnergy,
                                   string field) : base(reader)
        {
            _car = car;
            _energyPerLap = energyPerLap;
            _stintEnergy = stintEnergy;
            _field = (field ?? "remaining").Trim().ToLowerInvariant();
        }

        internal override object Compute()
        {
            if (Reader.IsOffline) return NA;
            if (!LapsThisStint(Reader, _car, out double lapsThisStint)) return NA;
            if (!EnergyModel.TryEstimate(lapsThisStint, _energyPerLap, _stintEnergy, out EnergyModel.Estimate e))
                return NA;

            switch (_field)
            {
                case "pct":                              return Math.Round(e.RemainingPct, 4);
                case "used": case "used_mj":             return Math.Round(e.UsedMj, 3);
                case "laps": case "laps_left":           return Math.Round(e.LapsRemaining, 2);
                case "stintlap": case "laps_this_stint": return lapsThisStint;
                default:                                 return Math.Round(e.RemainingMj, 3);
            }
        }

        /// <summary>lap - stint_start_lap + 1. HH's stint_lap only updates on in/out laps, so it
        /// isn't used; with no stint start yet (first stint) the race start counts as lap 1.</summary>
        internal static bool LapsThisStint(JournalReader reader, string car, out double laps)
        {
            laps = 0;
            if (!reader.TryGetDouble(car, "lap", out double lap)) return false;
            double start = reader.TryGetDouble(car, "stint_start_lap", out double sl) ? sl : 1.0;
            laps = Math.Max(0, lap - start + 1);
            return true;
        }
    }

    /// <summary>PW.Energy: measured MJ (energy_remaining_mj) while fresh, else the model.
    /// Provenance comes from the EnergySource resolver shared with PW.EnergySource.</summary>
    internal sealed class EnergyObservable : TickObservable
    {
        private readonly string _car, _field;
        private readonly double _energyPerLap, _stintEnergy;

        public EnergyObservable(JournalReader reader, string car, double energyPerLap, double stintEnergy,
                                string field) : base(reader)
        {
            _car = car;
            _energyPerLap = energyPerLap;
            _stintEnergy = stintEnergy;
            _field = (field ?? "remaining").Trim().ToLowerInvariant();
        }

        internal override object Compute()
        {
            switch (EnergySource.Resolve(Reader, _car))
            {
                case EnergyKind.Measured:
                    Reader.TryGetFreshDouble(_car, "energy_remaining_mj", JournalReader.StaleAfterSeconds, out double mj);
                    if (_field != "pct") return Math.Round(mj, 3);
                    return _stintEnergy > 0 ? Math.Round(Math.Max(0, Math.Min(1, mj / _stintEnergy)), 4) : NA;

                case EnergyKind.Estimated:
                    if (!EnergyEstObservable.LapsThisStint(Reader, _car, out double laps)) return NA;
                    if (!EnergyModel.TryEstimate(laps, _energyPerLap, _stintEnergy, out EnergyModel.Estimate e))
                        return NA;
                    return _field == "pct" ? Math.Round(e.RemainingPct, 4) : Math.Round(e.RemainingMj, 3);

                default:
                    return NA;
            }
        }
    }

    /// <summary>PW.EnergySource: "HH" / "EST" / "NONE", always agreeing with PW.Energy.</summary>
    internal sealed class EnergySourceObservable : TickObservable
    {
        private readonly string _car;

        public EnergySourceObservable(JournalReader reader, string car) : base(reader) { _car = car; }

        internal override object Compute() => EnergySource.Label(EnergySource.Resolve(Reader, _car));
    }

    /// <summary>PW.EnergyLaps / PW.PitBy: runway from measured energy_remaining_mj and a burn rate.</summary>
    internal sealed class PitObservable : TickObservable
    {
        private readonly string _car, _field;
        private readonly double _burnPerLap, _reserve;

        public PitObservable(JournalReader reader, string car, double burnPerLap, double reserve, string field)
            : base(reader)
        {
            _car = car;
            _burnPerLap = burnPerLap;
            _reserve = reserve;
            _field = field;
        }

        internal override object Compute()
        {
            if (Reader.IsOffline) return NA;
            if (!Reader.TryGetDouble(_car, "energy_remaining_mj", out double remain)) return NA;

            if (_field == "laps")
                return PitModel.TryLapsOnEnergy(remain, _burnPerLap, _reserve, out double laps)
                    ? Math.Round(laps, 2) : NA;

            if (!Reader.TryGetDouble(_car, "lap", out double lap)) return NA;
            return PitModel.TryPitByLap(lap, remain, _burnPerLap, _reserve, out double pitBy) ? pitBy : NA;
        }
    }
}
