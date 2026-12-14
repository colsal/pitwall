using System;
using System.Collections.Generic;
using System.Diagnostics;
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
    ///   Pitwall.exe --uninstall  remove Pitwall (Settings > Apps runs this); keeps the workbook and journals
    ///
    /// Run from a console, it prints its report there; double-clicked, it stays silent unless
    /// something needs the strategist's attention. Every run is logged to
    /// %LOCALAPPDATA%\Pitwall\launcher.log.
    /// </summary>
    internal static class Program
    {
        private enum Mode { Launch, Setup, Check, Uninstall, FinishUpdates, Help }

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
                if (mode == Mode.FinishUpdates) return FinishUpdates(layout, machine, log);

                // Like any installer: the first double-click (or --setup from the Start menu)
                // asks where to put shortcuts. Console runs stay non-interactive.
                AppSettings choices = null;
                bool firstInstall = mode == Mode.Launch && !layout.Installed && !layout.RunningFromInstallDir;
                if (!console && (firstInstall || mode == Mode.Setup))
                {
                    choices = InstallForm.Ask(layout, reinstall: !firstInstall);
                    if (choices == null) { log.Write("setup cancelled"); return 0; }
                }
                if (mode == Mode.Uninstall && !console
                    && MessageBox.Show("Remove Pitwall from this PC?\n\nYour workbook and race journals are kept in\n"
                                       + layout.Home, "Uninstall Pitwall", MessageBoxButtons.YesNo,
                                       MessageBoxIcon.Question) != DialogResult.Yes)
                    return 0;

                // .NET first: without it the add-in can't run, so there's no point installing
                // anything. If he says no (or it fails), stop before changing a thing; the next
                // launch asks again.
                if (!console && mode is Mode.Launch or Mode.Setup && !EnsureRuntime(machine, log))
                    return 1;

                var runner = new SetupRunner(layout, machine, apply: mode != Mode.Check, choices: choices);
                log.Write("start " + mode + " from " + layout.PayloadDir);

                IReadOnlyList<StepResult> results = mode == Mode.Uninstall ? runner.Uninstall() : runner.Run();
                foreach (StepResult r in results) log.Write(r.ToString());

                bool failed = results.Any(r => r.Status == StepStatus.Failed);
                if (mode == Mode.Launch && !failed)
                {
                    ExcelLauncher.Open(layout.Workbook, machine);
                    log.Write("opened " + layout.Workbook);
                }
                if (mode == Mode.Uninstall && !failed) RemoveProgramFiles(layout, log);
                if (mode is Mode.Launch or Mode.Setup && PendingUpdates.Any(results)) StartFinisher(layout, log);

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

        /// <summary>True when Excel has a .NET runtime for the add-in, installing one if he agrees.
        /// Otherwise explains that Pitwall stopped and returns false.</summary>
        private static bool EnsureRuntime(Machine machine, Log log)
        {
            bool x64 = machine.Excel.ExcelIs64Bit;
            if (machine.Runtimes.NetCoreMajor(x64) >= SetupRunner.RequiredNetMajor) return true;

            var (outcome, detail) = RuntimeInstaller.Offer(x64, log.Write);
            log.Write(".NET install: " + outcome + (detail == null ? "" : " - " + detail));
            if (outcome == RuntimeInstaller.Outcome.Installed
                && machine.Runtimes.NetCoreMajor(x64) >= SetupRunner.RequiredNetMajor)
                return true;

            string why = outcome switch
            {
                RuntimeInstaller.Outcome.Failed =>
                    ".NET couldn't be installed (" + detail + "). Check the internet connection.",
                RuntimeInstaller.Outcome.Installed =>
                    ".NET was installed but Pitwall can't find it yet. Restart the PC.",
                _ => ".NET wasn't installed.",
            };
            MessageBox.Show("Pitwall needs Microsoft .NET to run, so it stopped without changing anything.\n\n"
                            + why + "\n\nOpen Pitwall again to install .NET and finish setting up.",
                            "Pitwall needs .NET", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        /// <summary>
        /// Delete the installed program folder (and the add-in copy in Home) once this process
        /// has exited: a running exe can't delete itself, so a hidden cmd waits a few seconds
        /// and then removes the folder. Data in Home (workbook, journals) is kept.
        /// </summary>
        private static void RemoveProgramFiles(AppLayout layout, Log log)
        {
            try { Directory.Delete(layout.AddinDir, recursive: true); } catch { /* Excel may hold it until it restarts */ }
            if (!Directory.Exists(layout.InstallDir)) return;
            var psi = new ProcessStartInfo("cmd.exe")
            {
                Arguments = $"/c ping 127.0.0.1 -n 4 > nul & rmdir /s /q \"{layout.InstallDir}\"",
                CreateNoWindow = true,
                UseShellExecute = false,
                WorkingDirectory = Path.GetTempPath(),   // never inside the folder being removed
            };
            Process.Start(psi)?.Dispose();
            log.Write("scheduled removal of " + layout.InstallDir);
        }

        /// <summary>Leave a hidden copy of Pitwall running that finishes the waiting updates.</summary>
        private static void StartFinisher(AppLayout layout, Log log)
        {
            try
            {
                // the installed copy: one run from a build folder would lock it against rebuilds
                string exe = File.Exists(layout.InstalledExe) ? layout.InstalledExe : Environment.ProcessPath;
                var psi = new ProcessStartInfo(exe, "--finish-updates")
                {
                    CreateNoWindow = true,
                    UseShellExecute = false,
                    WorkingDirectory = Path.GetTempPath(),
                };
                Process.Start(psi)?.Dispose();
                log.Write("waiting in the background to finish updates");
            }
            catch (Exception ex) { log.Write("couldn't start the background update: " + ex.Message); }
        }

        /// <summary>
        /// Background mode: wait for HH Timing or Excel to close, then run setup again, until
        /// nothing waits any more (or three days pass). One at a time; silent; logged.
        /// </summary>
        private static int FinishUpdates(AppLayout layout, Machine machine, Log log)
        {
            using var only = new System.Threading.Mutex(true, @"Local\PitwallFinishUpdates", out bool first);
            if (!first) return 0;
            var runner = new SetupRunner(layout, machine, apply: true);
            IReadOnlyList<StepResult> results = runner.Run();
            DateTime giveUp = DateTime.UtcNow.AddDays(3), lastTry = DateTime.UtcNow;
            while (PendingUpdates.Any(results) && DateTime.UtcNow < giveUp)
            {
                System.Threading.Thread.Sleep(TimeSpan.FromSeconds(10));
                bool retryDue = DateTime.UtcNow - lastTry > TimeSpan.FromMinutes(1);
                if (!PendingUpdates.ReadyToApply(results, machine.Processes, retryDue)) continue;
                lastTry = DateTime.UtcNow;
                System.Threading.Thread.Sleep(TimeSpan.FromSeconds(3));   // let it release its files
                results = new SetupRunner(layout, machine, apply: true).Run();
                log.Write("background update:");
                foreach (StepResult r in results.Where(r => r.Status != StepStatus.Ok)) log.Write(r.ToString());
            }
            return 0;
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
                "finish-updates" => Mode.FinishUpdates,
                _ => Mode.Help,
            };
        }

        private const string Usage =
            "Pitwall.exe              set up / repair, then open the race workbook\n" +
            "Pitwall.exe --setup      set up / repair only\n" +
            "Pitwall.exe --check      show what's installed; changes nothing\n" +
            "Pitwall.exe --uninstall  remove Pitwall; keeps your workbook and race data";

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
            StepStatus.Pending => "LATER  ",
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
