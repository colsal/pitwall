using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Net.Http;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Pitwall.App.Platform
{
    /// <summary>
    /// Installs Microsoft's .NET Desktop Runtime when the Excel add-in has none to run on.
    /// Downloads the official installer from Microsoft's permanent "latest .NET 10" link and runs
    /// it quietly; it asks Windows for permission (UAC) itself, because a runtime is installed
    /// for the whole PC. Pitwall.exe is self-contained, so it runs before any .NET exists.
    /// </summary>
    internal static class RuntimeInstaller
    {
        /// <summary>.NET 8 support ended Nov 2026; the add-in (built for 8) rolls forward to 10 LTS.</summary>
        public const int InstallMajor = 10;

        public static string DownloadUrl(bool x64) =>
            $"https://aka.ms/dotnet/{InstallMajor}.0/windowsdesktop-runtime-win-{(x64 ? "x64" : "x86")}.exe";

        public enum Outcome { Installed, Declined, Cancelled, Failed }

        /// <summary>Ask, download, install. Returns what happened and, if it failed, why.</summary>
        public static (Outcome outcome, string detail) Offer(bool x64, Action<string> log)
        {
            string arch = x64 ? "64-bit" : "32-bit";
            if (MessageBox.Show(
                    "Pitwall's Excel add-in needs Microsoft .NET, which isn't on this PC yet.\n\n"
                    + $"Install it now? Pitwall downloads it from Microsoft (about 60 MB, {arch} to match Excel) "
                    + "and Windows will ask for permission once.",
                    "Pitwall needs .NET", MessageBoxButtons.YesNo, MessageBoxIcon.Information) != DialogResult.Yes)
                return (Outcome.Declined, null);

            string exe = Path.Combine(Path.GetTempPath(), $"pitwall-dotnet{InstallMajor}-{(x64 ? "x64" : "x86")}.exe");
            try
            {
                using (var wait = Waiting("Downloading .NET from Microsoft..."))
                {
                    wait.Show();
                    Task t = Download(DownloadUrl(x64), exe);
                    while (!t.IsCompleted) { Application.DoEvents(); t.Wait(50); }
                    t.GetAwaiter().GetResult();
                }
                log("downloaded " + DownloadUrl(x64));

                var psi = new ProcessStartInfo(exe, "/install /quiet /norestart") { UseShellExecute = true, Verb = "runas" };
                int code;
                using (var wait = Waiting("Installing .NET..."))
                {
                    wait.Show();
                    using Process p = Process.Start(psi);
                    while (!p.WaitForExit(50)) Application.DoEvents();
                    code = p.ExitCode;
                }
                log(".NET installer exit code " + code);
                // 0 ok, 3010 ok but restart pending (not needed by Excel), 1602 user cancelled.
                if (code is 0 or 3010) return (Outcome.Installed, null);
                if (code == 1602) return (Outcome.Cancelled, null);
                return (Outcome.Failed, "the .NET installer stopped with code " + code);
            }
            catch (Win32Exception ex) when (ex.NativeErrorCode == 1223)   // "No" on the Windows prompt
            {
                return (Outcome.Cancelled, null);
            }
            catch (Exception ex)
            {
                return (Outcome.Failed, ex.Message);
            }
            finally
            {
                try { File.Delete(exe); } catch { }
            }
        }

        private static async Task Download(string url, string to)
        {
            using var http = new HttpClient { Timeout = TimeSpan.FromMinutes(10) };
            using HttpResponseMessage r = await http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead);
            r.EnsureSuccessStatusCode();
            await using var file = File.Create(to);
            await r.Content.CopyToAsync(file);
        }

        private static Form Waiting(string text)
        {
            var f = new Form
            {
                Text = "Pitwall", FormBorderStyle = FormBorderStyle.FixedDialog, ControlBox = false,
                StartPosition = FormStartPosition.CenterScreen, AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(24), TopMost = true,
                Font = new Font("Segoe UI", 9.5f),
            };
            var panel = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, AutoSize = true };
            panel.Controls.Add(new Label { Text = text, AutoSize = true });
            panel.Controls.Add(new ProgressBar { Style = ProgressBarStyle.Marquee, Width = 300 });
            f.Controls.Add(panel);
            return f;
        }
    }
}
