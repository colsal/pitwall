using System;
using System.Threading;
using ExcelDna.Integration;

namespace Pitwall.Addin
{
    // Excel-DNA's ExcelAsyncUtil.Observe takes an IExcelObservable and marshals
    // OnNext calls onto Excel's thread for us - so these can push from any thread.

    /// <summary>Pushes the latest value for one "car|channel" key into a cell.</summary>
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
            void Push()
            {
                if (_reader.TryGetByKey(_key, out JournalReader.Cell cell)) observer.OnNext(cell.Value);
                else observer.OnNext(ExcelError.ExcelErrorNA);
            }

            void OnChanged(string changedKey) { if (changedKey == _key) Push(); }

            _reader.Changed += OnChanged;
            Push();                                  // emit current value immediately
            return new Unsubscriber(() => _reader.Changed -= OnChanged);
        }
    }

    /// <summary>Pushes feed status ("LIVE"/"STALE"/"OFFLINE") or age in seconds, once a second.</summary>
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
            void Push()
            {
                double age = (DateTime.UtcNow - _reader.LastHeartbeatUtc).TotalSeconds;
                if (_ageMode) { observer.OnNext(Math.Round(age, 1)); return; }
                observer.OnNext(
                    _reader.LastHeartbeatUtc == DateTime.MinValue ? "OFFLINE"
                    : age <= 5 ? "LIVE"
                    : "STALE");
            }

            var timer = new Timer(_ => Push(), null, 0, 1000);
            return new Unsubscriber(() => timer.Dispose());
        }
    }

    internal class Unsubscriber : IDisposable
    {
        private readonly Action _onDispose;
        public Unsubscriber(Action onDispose) { _onDispose = onDispose; }
        public void Dispose() => _onDispose?.Invoke();
    }
}
