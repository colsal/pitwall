using ExcelDna.Integration;

namespace Pitwall.Addin
{
    /// <summary>
    /// Excel-DNA lifecycle. AutoOpen runs when Excel loads the add-in, AutoClose when
    /// it unloads. We start one background journal reader and expose it to the
    /// worksheet functions (Functions.cs).
    /// </summary>
    public class AddIn : IExcelAddIn
    {
        internal static JournalReader Reader { get; private set; }

        public void AutoOpen()
        {
            Reader = new JournalReader();
            Reader.Start();
        }

        public void AutoClose()
        {
            Reader?.Stop();
            Reader = null;
        }
    }
}
