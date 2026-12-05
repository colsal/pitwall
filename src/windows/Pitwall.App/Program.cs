using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Pitwall.App.Platform;
using Pitwall.App.Setup;

namespace Pitwall.App
{
    /// <summary>
    /// Pitwall.exe
    ///
    ///   Pitwall.exe              set up / repair whatever needs it, then open the race workbook
    ///   Pitwall.exe --setup      set up / repair only (used by the installer script)
    ///   Pitwall.exe --check      report what's installed and what would change; changes nothing
    ///   Pitwall.exe --uninstall  remove the Excel registration, the .NET setting and the shortcuts
    ///
    /// Run from a console, it prints its report there; double-clicked, it stays silent unless
    /// something needs the strategist's attention. Every run is logged to
    /// Documents\Pitwall\launcher.log.
    /// </summary>
    internal static class Program
    {
        private enum Mode { Launch, Setup, Check, Uninstall, Help }

        [STAThread]
        private static int Main(string[] args)
        {
            bool console = AttachConsole(-1);   // started from a terminal: write there
            ApplicationConfiguration.Initialize();
            Mode mode = Parse(args);
            AppLayout layout = AppLayout.FromMachine(AppContext.BaseDirectory);
            var log = new Log(layout.LogFile);

            if (mode == Mode.Help)
            {
                bool asked = args[0].TrimStart('-', '/').ToLowerInvariant() is "help" or "h" or "?";
                string text = asked ? Usage
                    : $"Pitwall didn't understand \"{string.Join(" ", args)}\".\n\n{Usage}\n\n"
                      + "To open the race workbook, start Pitwall.exe with no options.";
                Report(console, text, error: !asked);
                return asked ? 0 : 1;
            }

            try
            {
                Machine machine = WindowsMachine.Create();
                var runner = new SetupRunner(layout, machine, apply: mode != Mode.Check);
                log.Write("start " + mode + " from " + layout.PayloadDir);

                IReadOnlyList<StepResult> results = mode == Mode.Uninstall ? runner.Uninstall() : runner.Run();
                foreach (StepResult r in results) log.Write(r.ToString());

                bool failed = results.Any(r => r.Status == StepStatus.Failed);
                if (mode == Mode.Launch && !failed)
                {
                    ExcelLauncher.Open(layout.Workbook, machine);
                    log.Write("opened " + layout.Workbook);
                }

                if (console || mode is Mode.Check or Mode.Uninstall || results.Any(r => r.NeedsAttention))
                    Report(console, Summary(mode, results, layout), error: failed);
                return failed ? 1 : 0;
            }
            catch (Exception ex)
            {
                log.Write("ERROR " + ex);
                Report(console, "Pitwall couldn't start:\n\n" + ex.Message + "\n\nDetails: " + layout.LogFile, error: true);
                return 2;
            }
        }

        private static Mode Parse(string[] args)
        {
            string a = args.Length == 0 ? "" : args[0].TrimStart('-', '/').ToLowerInvariant();
            return a switch
            {
                "" => Mode.Launch,
                "setup" or "install" or "repair" => Mode.Setup,
                "check" or "status" => Mode.Check,
                "uninstall" => Mode.Uninstall,
                _ => Mode.Help,
            };
        }

        private const string Usage =
            "Pitwall.exe              set up / repair, then open the race workbook\n" +
            "Pitwall.exe --setup      set up / repair only\n" +
            "Pitwall.exe --check      show what's installed; changes nothing\n" +
            "Pitwall.exe --uninstall  remove Excel registration, .NET setting and shortcuts";

        private static string Summary(Mode mode, IReadOnlyList<StepResult> results, AppLayout layout)
        {
            var sb = new StringBuilder();
            sb.AppendLine(mode switch
            {
                Mode.Check => "Pitwall status (nothing was changed):",
                Mode.Uninstall => "Pitwall uninstall:",
                Mode.Setup => "Pitwall setup:",
                _ => results.Any(r => r.Status == StepStatus.Failed)
                    ? "Pitwall can't open yet:"
                    : "Pitwall is running, with a note:",
            });
            sb.AppendLine();
            IEnumerable<StepResult> shown = mode is Mode.Launch && results.Any(r => r.NeedsAttention)
                ? results.Where(r => r.NeedsAttention)
                : results;
            foreach (StepResult r in shown)
                sb.AppendLine($"{Badge(r.Status, mode)}  {r.Step}: {r.Message}");
            sb.AppendLine();
            sb.Append("Log: " + layout.LogFile);
            return sb.ToString();
        }

        private static string Badge(StepStatus s, Mode mode) => s switch
        {
            StepStatus.Ok => "OK     ",
            StepStatus.Changed => mode == Mode.Check ? "TO DO  " : "DONE   ",
            StepStatus.Skipped => "SKIPPED",
            StepStatus.Warning => "NOTE   ",
            _ => "PROBLEM",
        };

        private static void Report(bool console, string text, bool error)
        {
            if (console)
            {
                Console.WriteLine();
                Console.WriteLine(text);
                return;
            }
            MessageBox.Show(text, "Pitwall", MessageBoxButtons.OK,
                error ? MessageBoxIcon.Error : MessageBoxIcon.Information);
        }

        [DllImport("kernel32.dll")]
        private static extern bool AttachConsole(int processId);
    }

    /// <summary>Append-only run log, capped so it can never grow without bound.</summary>
    internal sealed class Log
    {
        private const long MaxBytes = 256 * 1024;
        private readonly string _path;

        public Log(string path) { _path = path; }

        public void Write(string line)
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(_path));
                if (File.Exists(_path) && new FileInfo(_path).Length > MaxBytes) File.Delete(_path);
                File.AppendAllText(_path, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + line + Environment.NewLine);
            }
            catch { /* logging must never stop the launch */ }
        }
    }
}
