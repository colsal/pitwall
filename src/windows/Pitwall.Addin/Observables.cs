using System;
using System.Globalization;
using ExcelDna.Integration;

namespace Pitwall.Addin
{
    // Excel-DNA's ExcelAsyncUtil.Observe takes an IExcelObservable and marshals
    // OnNext calls onto Excel's thread for us - so these can push from any thread.
    //
    // Each observable subscribes to JournalReader's single shared clock (reader.OnTick)
    // rather than owning a timer, so the cost of a live workbook is one timer total.

    /// <summary>
    /// Pushes the latest value for one "car|channel" key into a cell. Polls once a
    /// second and only emits on a real change, so a quiet channel costs nothing.
    /// When the feed is OFFLINE it emits #N/A so the cell's IFERROR blanks it -
    /// a dead feed must never leave a frozen number looking live.
    /// </summary>
    internal class ValueObservable : IExcelObservable
    {
        private readonly JournalReader _reader;
        private readonly string _key;

        public ValueObservable(JournalReader reader, string key)
        {
            _reader = reader;
            _key = key;
        }

        public IDisposable Subscribe(IExcelObserver observer)
        {
            object last = null;
            bool hasLast = false;

            void Push()
            {
                object next;
                if (_reader.IsOffline) next = ExcelError.ExcelErrorNA;
                else if (_reader.TryGetByKey(_key, out JournalReader.Cell cell)) next = cell.Value;
                else next = ExcelError.ExcelErrorNA;

                if (hasLast && Equals(next, last)) return;   // unchanged -> stay quiet
                last = next; hasLast = true;
                observer.OnNext(next);
            }

            return _reader.OnTick(Push);
        }
    }

    /// <summary>
    /// Pushes a live ENERGY ESTIMATE for one car (see EnergyModel - this is a model, not
    /// telemetry). Each tick it reads the car's observed lap and stint-start lap from the
    /// feed, derives laps-this-stint, and runs the strategist's per-stint / per-lap energy
    /// numbers through the model. Emits only on change; blanks (#N/A) when the feed is
    /// OFFLINE or the car hasn't reported a lap yet, so a dead feed never shows a frozen
    /// estimate. Pure read - never writes to the workbook.
    /// </summary>
    internal class EnergyEstObservable : IExcelObservable
    {
        private readonly JournalReader _reader;
        private readonly string _car;
        private readonly string _field;
        private readonly double _energyPerLap;
        private readonly double _stintEnergy;

        public EnergyEstObservable(JournalReader reader, string car, double energyPerLap, double stintEnergy, string field)
        {
            _reader = reader;
            _car = car;
            _energyPerLap = energyPerLap;
            _stintEnergy = stintEnergy;
            _field = (field ?? "remaining").Trim().ToLowerInvariant();
        }

        public IDisposable Subscribe(IExcelObserver observer)
        {
            object last = null;
            bool hasLast = false;

            void Push()
            {
                object next = Compute();
                if (hasLast && Equals(next, last)) return;
                last = next; hasLast = true;
                observer.OnNext(next);
            }

            return _reader.OnTick(Push);
        }

        private object Compute()
        {
            if (_reader.IsOffline) return ExcelError.ExcelErrorNA;
            if (!TryReadDouble("lap", out double lap)) return ExcelError.ExcelErrorNA;   // no lap yet -> nothing to estimate

            // HH broadcasts the lap each stint started on; absent it (e.g. pre-first-pit
            // or a feed without stint messages) we treat the green flag as the start.
            double startLap = TryReadDouble("stint_start_lap", out double sl) ? sl : 1.0;
            double lapsThisStint = Math.Max(0, lap - startLap + 1);

            if (!EnergyModel.TryEstimate(lapsThisStint, _energyPerLap, _stintEnergy, out EnergyModel.Estimate e))
                return ExcelError.ExcelErrorNA;

            switch (_field)
            {
                case "pct":                            return Math.Round(e.RemainingPct, 4);
                case "used": case "used_mj":           return Math.Round(e.UsedMj, 3);
                case "laps": case "laps_left":         return Math.Round(e.LapsRemaining, 2);
                case "stintlap": case "laps_this_stint": return lapsThisStint;
                default:                               return Math.Round(e.RemainingMj, 3);   // "remaining"
            }
        }

        private bool TryReadDouble(string channel, out double val)
        {
            val = 0;
            if (!_reader.TryGetByKey(_reader.Key(_car, channel), out JournalReader.Cell cell)) return false;
            return double.TryParse(cell.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out val);
        }
    }

    /// <summary>
    /// Pushes a windowed STATISTIC over one (car, channel)'s recent numeric history - the
    /// World-B primitive behind PW.Stat (rolling mean, trend, spread, etc). Each tick it
    /// snapshots the last N samples from the reader and runs a pure Series reducer. Emits on
    /// change only; blanks (#N/A) when the feed is OFFLINE or the window is too short, and
    /// returns #VALUE! for an unknown stat name so a typo surfaces instead of quietly blanking.
    /// Pure read - never writes to the workbook.
    /// </summary>
    internal class StatObservable : IExcelObservable
    {
        private readonly JournalReader _reader;
        private readonly string _car, _channel, _stat;
        private readonly int _window;
        private readonly bool _greenOnly;

        public StatObservable(JournalReader reader, string car, string channel, string stat, int window,
                              bool greenOnly = false)
        {
            _reader = reader;
            _car = car;
            _channel = channel;
            _stat = stat;
            _window = window;
            _greenOnly = greenOnly;
        }

        public IDisposable Subscribe(IExcelObserver observer)
        {
            object last = null;
            bool hasLast = false;

            void Push()
            {
                object next = Compute();
                if (hasLast && Equals(next, last)) return;
                last = next; hasLast = true;
                observer.OnNext(next);
            }

            return _reader.OnTick(Push);
        }

        private object Compute()
        {
            if (_reader.IsOffline) return ExcelError.ExcelErrorNA;
            double[] xs = _reader.History(_car, _channel, _window, _greenOnly);
            switch (Series.Reduce(_stat, xs, out double v))
            {
                case Series.Result.Ok:          return v;
                case Series.Result.UnknownStat: return ExcelError.ExcelErrorValue;   // typo in the stat name
                default:                        return ExcelError.ExcelErrorNA;      // not enough data yet
            }
        }
    }

    /// <summary>
    /// Pushes the car number currently at a class position (PW.ClassCar). Emits on change
    /// only, so a rival-table row re-points itself the moment positions swap. Blanks (#N/A)
    /// when the feed is OFFLINE or nobody holds that place. Pure read.
    /// </summary>
    internal class ClassCarObservable : IExcelObservable
    {
        private readonly JournalReader _reader;
        private readonly string _class;
        private readonly int _position;

        public ClassCarObservable(JournalReader reader, string cls, int position)
        {
            _reader = reader;
            _class = cls;
            _position = position;
        }

        public IDisposable Subscribe(IExcelObserver observer)
        {
            object last = null;
            bool hasLast = false;

            void Push()
            {
                object next = _reader.IsOffline ? null : _reader.ClassCarAt(_class, _position);
                next = next ?? ExcelError.ExcelErrorNA;
                if (hasLast && Equals(next, last)) return;
                last = next; hasLast = true;
                observer.OnNext(next);
            }

            return _reader.OnTick(Push);
        }
    }

    /// <summary>
    /// Pushes a car's BEST-AVAILABLE energy remaining: real HH telemetry (the measured
    /// energy_remaining_mj channel) when it's flowing, otherwise the modelled estimate - the same
    /// number swaps under the cell the instant telemetry appears. field: "remaining" (MJ, default)
    /// | "pct". Provenance is decided by the shared EnergySource resolver, so PW.EnergySource always
    /// describes exactly which of the two this returned. Blanks (#N/A) when neither is available.
    /// Pure read - never writes to the workbook.
    /// </summary>
    internal class EnergyObservable : IExcelObservable
    {
        private readonly JournalReader _reader;
        private readonly string _car, _field;
        private readonly double _energyPerLap, _stintEnergy;

        public EnergyObservable(JournalReader reader, string car, double energyPerLap, double stintEnergy, string field)
        {
            _reader = reader;
            _car = car;
            _energyPerLap = energyPerLap;
            _stintEnergy = stintEnergy;
            _field = (field ?? "remaining").Trim().ToLowerInvariant();
        }

        public IDisposable Subscribe(IExcelObserver observer)
        {
            object last = null;
            bool hasLast = false;

            void Push()
            {
                object next = Compute();
                if (hasLast && Equals(next, last)) return;
                last = next; hasLast = true;
                observer.OnNext(next);
            }

            return _reader.OnTick(Push);
        }

        private object Compute()
        {
            switch (EnergySource.Resolve(_reader, _car))
            {
                case EnergyKind.Measured: return Measured();
                case EnergyKind.Estimated: return Estimated();
                default: return ExcelError.ExcelErrorNA;
            }
        }

        // Real telemetry: use the measured MJ directly; derive pct against the strategist's stint
        // allocation (HH's own remaining-MJ telemetry carries no percentage).
        private object Measured()
        {
            _reader.TryGetFreshDouble(_car, "energy_remaining_mj", JournalReader.StaleAfterSeconds, out double remain);
            if (_field == "pct")
            {
                if (!(_stintEnergy > 0)) return ExcelError.ExcelErrorNA;
                return Math.Round(Math.Max(0, Math.Min(1, remain / _stintEnergy)), 4);
            }
            return Math.Round(remain, 3);
        }

        // No telemetry: model it from laps-this-stint and the BoP numbers (same math as PW.EnergyEst).
        private object Estimated()
        {
            if (!TryRead("lap", out double lap)) return ExcelError.ExcelErrorNA;
            double startLap = TryRead("stint_start_lap", out double sl) ? sl : 1.0;
            double lapsThisStint = Math.Max(0, lap - startLap + 1);

            if (!EnergyModel.TryEstimate(lapsThisStint, _energyPerLap, _stintEnergy, out EnergyModel.Estimate e))
                return ExcelError.ExcelErrorNA;
            return _field == "pct" ? Math.Round(e.RemainingPct, 4) : Math.Round(e.RemainingMj, 3);
        }

        private bool TryRead(string channel, out double val) => _reader.TryGetDouble(_car, channel, out val);
    }

    /// <summary>
    /// Pushes a car's energy provenance flag: "HH" (real telemetry) / "EST" (estimate) / "NONE".
    /// Shares the EnergySource resolver with EnergyObservable so the flag and the value agree.
    /// </summary>
    internal class EnergySourceObservable : IExcelObservable
    {
        private readonly JournalReader _reader;
        private readonly string _car;

        public EnergySourceObservable(JournalReader reader, string car)
        {
            _reader = reader;
            _car = car;
        }

        public IDisposable Subscribe(IExcelObserver observer)
        {
            object last = null;
            bool hasLast = false;

            void Push()
            {
                object next = EnergySource.Label(EnergySource.Resolve(_reader, _car));
                if (hasLast && Equals(next, last)) return;
                last = next; hasLast = true;
                observer.OnNext(next);
            }

            return _reader.OnTick(Push);
        }
    }

    /// <summary>
    /// Pushes a pit-window forecast for one car from its MEASURED energy remaining (the raw
    /// energy_remaining_mj channel). field: "laps" (laps of running left) | "pitby" (the lap
    /// the car must pit by). Reads the live remaining-MJ (and, for pitby, the current lap),
    /// runs the pure PitModel, and emits only on change. Blanks (#N/A) when the feed is OFFLINE
    /// or the car has no measured energy yet, so a dead feed never shows a frozen forecast.
    /// Pure read - never writes to the workbook.
    /// </summary>
    internal class PitObservable : IExcelObservable
    {
        private readonly JournalReader _reader;
        private readonly string _car, _field;
        private readonly double _burnPerLap, _reserve;

        public PitObservable(JournalReader reader, string car, double burnPerLap, double reserve, string field)
        {
            _reader = reader;
            _car = car;
            _burnPerLap = burnPerLap;
            _reserve = reserve;
            _field = field;
        }

        public IDisposable Subscribe(IExcelObserver observer)
        {
            object last = null;
            bool hasLast = false;

            void Push()
            {
                object next = Compute();
                if (hasLast && Equals(next, last)) return;
                last = next; hasLast = true;
                observer.OnNext(next);
            }

            return _reader.OnTick(Push);
        }

        private object Compute()
        {
            if (_reader.IsOffline) return ExcelError.ExcelErrorNA;
            if (!_reader.TryGetDouble(_car, "energy_remaining_mj", out double remain))
                return ExcelError.ExcelErrorNA;   // no measured energy for this car yet

            if (_field == "laps")
                return PitModel.TryLapsOnEnergy(remain, _burnPerLap, _reserve, out double laps)
                    ? (object)Math.Round(laps, 2) : ExcelError.ExcelErrorNA;

            // "pitby" needs the car's current lap to project the pit-by lap number.
            if (!_reader.TryGetDouble(_car, "lap", out double lap)) return ExcelError.ExcelErrorNA;
            return PitModel.TryPitByLap(lap, remain, _burnPerLap, _reserve, out double pitBy)
                ? (object)pitBy : ExcelError.ExcelErrorNA;
        }
    }

    /// <summary>
    /// Pushes feed status ("LIVE"/"STALE"/"OFFLINE") or heartbeat age in seconds.
    /// Polls once a second; only emits on change (age changes every second, status
    /// only on a transition). Thresholds come from JournalReader so they match the
    /// OFFLINE point that blanks the live cells.
    /// </summary>
    internal class StatusObservable : IExcelObservable
    {
        private readonly JournalReader _reader;
        private readonly bool _ageMode;

        public StatusObservable(JournalReader reader, bool ageMode)
        {
            _reader = reader;
            _ageMode = ageMode;
        }

        public IDisposable Subscribe(IExcelObserver observer)
        {
            object last = null;
            bool hasLast = false;

            void Push()
            {
                double age = _reader.HeartbeatAgeSeconds;
                object next = _ageMode
                    ? (double.IsInfinity(age) ? (object)ExcelError.ExcelErrorNA : Math.Round(age, 1))
                    : age > JournalReader.OfflineAfterSeconds ? "OFFLINE"
                    : age <= JournalReader.StaleAfterSeconds ? "LIVE"
                    : "STALE";

                if (hasLast && Equals(next, last)) return;
                last = next; hasLast = true;
                observer.OnNext(next);
            }

            return _reader.OnTick(Push);
        }
    }
}
