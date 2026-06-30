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
