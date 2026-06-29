using System;

namespace Pitwall.Addin
{
    /// <summary>
    /// Tiny IDisposable that runs an action on Dispose. Used by JournalReader.OnTick and the
    /// observables to unregister. Lives in its own file (no Excel-DNA dependency) so the
    /// reader's logic can be unit-tested without pulling in Excel.
    /// </summary>
    internal sealed class Unsubscriber : IDisposable
    {
        private readonly Action _onDispose;
        public Unsubscriber(Action onDispose) { _onDispose = onDispose; }
        public void Dispose() => _onDispose?.Invoke();
    }
}
