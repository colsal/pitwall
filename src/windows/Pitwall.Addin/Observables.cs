using System;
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
