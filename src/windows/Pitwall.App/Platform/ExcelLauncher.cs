using System.Diagnostics;
using System.IO;
using Pitwall.App.Setup;

namespace Pitwall.App.Platform
{
    /// <summary>Opens the race workbook in Excel.</summary>
    internal static class ExcelLauncher
    {
        public static void Open(string workbook, Machine machine)
        {
            string excel = machine.Excel.ExcelExePath;
            if (!machine.Processes.ExcelRunning && excel != null && File.Exists(excel))
            {
                var psi = new ProcessStartInfo(excel) { UseShellExecute = false };
                psi.ArgumentList.Add(workbook);
                Process.Start(psi)?.Dispose();
                return;
            }
            // Excel already running (it adopts the file) or not found: let Windows open it.
            Process.Start(new ProcessStartInfo(workbook) { UseShellExecute = true })?.Dispose();
        }
    }
}
