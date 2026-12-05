using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using Microsoft.Win32;
using Pitwall.App.Setup;

namespace Pitwall.App.Platform
{
    /// <summary>The real machine: registry, processes, environment, COM shortcuts.</summary>
    internal static class WindowsMachine
    {
        public static Machine Create() =>
            new Machine(new ExcelRegistry(), new UserEnvironment(), new ProcessProbe(), new ComShortcuts());
    }

    /// <summary>
    /// Excel's per-user add-in list lives at HKCU\Software\Microsoft\Office\&lt;ver&gt;\Excel\Options.
    /// PITWALL_OFFICE_KEY (a path under HKCU) redirects it, for tests on a racing PC.
    /// </summary>
    internal sealed class ExcelRegistry : IExcelRegistry
    {
        private readonly string _optionsKey = OptionsKeyPath();

        public IReadOnlyList<string> ReadOpenEntries()
        {
            using RegistryKey key = Registry.CurrentUser.OpenSubKey(_optionsKey);
            if (key == null) return Array.Empty<string>();
            return key.GetValueNames()
                .Select(n => (name: n, order: OpenOrder(n)))
                .Where(x => x.order >= 0)
                .OrderBy(x => x.order)
                .Select(x => key.GetValue(x.name) as string)
                .Where(v => !string.IsNullOrEmpty(v))
                .ToList();
        }

        public void WriteOpenEntries(IReadOnlyList<string> entries)
        {
            using RegistryKey key = Registry.CurrentUser.CreateSubKey(_optionsKey, writable: true);
            foreach (string name in key.GetValueNames().Where(n => OpenOrder(n) >= 0))
                key.DeleteValue(name, throwOnMissingValue: false);
            for (int i = 0; i < entries.Count; i++)
                key.SetValue(i == 0 ? "OPEN" : "OPEN" + i, entries[i], RegistryValueKind.String);
        }

        public bool ExcelIs64Bit
        {
            get
            {
                // Click-to-Run Office (all modern installs) records its platform; older MSI
                // installs record Outlook's bitness. Default: match Windows.
                string platform = ReadLocalMachine(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration", "Platform");
                if (platform != null) return platform.Equals("x64", StringComparison.OrdinalIgnoreCase);
                string bitness = ReadLocalMachine(@"SOFTWARE\Microsoft\Office\16.0\Outlook", "Bitness");
                if (bitness != null) return bitness.Equals("x64", StringComparison.OrdinalIgnoreCase);
                return Environment.Is64BitOperatingSystem;
            }
        }

        public string ExcelExePath =>
            ReadLocalMachine(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe", "");

        /// <summary>"OPEN" -> 0, "OPEN3" -> 3, anything else -> -1.</summary>
        internal static int OpenOrder(string name)
        {
            if (!name.StartsWith("OPEN", StringComparison.OrdinalIgnoreCase)) return -1;
            string rest = name.Substring(4);
            if (rest.Length == 0) return 0;
            return int.TryParse(rest, out int n) && n > 0 ? n : -1;
        }

        private static string OptionsKeyPath()
        {
            string overridden = Environment.GetEnvironmentVariable("PITWALL_OFFICE_KEY");
            if (!string.IsNullOrWhiteSpace(overridden)) return overridden;

            const string office = @"Software\Microsoft\Office";
            using RegistryKey root = Registry.CurrentUser.OpenSubKey(office);
            string newest = root?.GetSubKeyNames()
                .Where(v => double.TryParse(v, System.Globalization.NumberStyles.Float,
                                            System.Globalization.CultureInfo.InvariantCulture, out _))
                .Where(v => root.OpenSubKey(v + @"\Excel") != null)
                .OrderByDescending(v => double.Parse(v, System.Globalization.CultureInfo.InvariantCulture))
                .FirstOrDefault();
            return office + @"\" + (newest ?? "16.0") + @"\Excel\Options";
        }

        private static string ReadLocalMachine(string path, string name)
        {
            try
            {
                using RegistryKey key = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64)
                                                   .OpenSubKey(path);
                return key?.GetValue(name) as string;
            }
            catch { return null; }
        }
    }

    internal sealed class UserEnvironment : IUserEnvironment
    {
        public string Get(string name) => Environment.GetEnvironmentVariable(name, EnvironmentVariableTarget.User);

        public void Set(string name, string value)
        {
            Environment.SetEnvironmentVariable(name, value, EnvironmentVariableTarget.User);
            Environment.SetEnvironmentVariable(name, value);   // and for Excel started by us now
        }
    }

    internal sealed class ProcessProbe : IProcessProbe
    {
        public bool ExcelRunning => Any(p => p.Equals("EXCEL", StringComparison.OrdinalIgnoreCase));

        // HH's main process is HHTiming.Desktop; older builds used "HH Timing".
        public bool HHTimingRunning => Any(p => p.StartsWith("HHTiming", StringComparison.OrdinalIgnoreCase)
                                               || p.Equals("HH Timing", StringComparison.OrdinalIgnoreCase));

        private static bool Any(Func<string, bool> match)
        {
            Process[] all = Process.GetProcesses();
            try { return all.Any(p => match(p.ProcessName)); }
            finally { foreach (Process p in all) p.Dispose(); }
        }
    }

    /// <summary>.lnk files via the Windows Script Host COM object (always present on Windows).</summary>
    internal sealed class ComShortcuts : IShortcuts
    {
        public ShortcutInfo Read(string lnkPath)
        {
            if (!File.Exists(lnkPath)) return null;
            try
            {
                dynamic s = Shell().CreateShortcut(lnkPath);
                return new ShortcutInfo((string)s.TargetPath ?? "", (string)s.Arguments ?? "");
            }
            catch { return null; }
        }

        public void Write(string lnkPath, string targetPath, string description)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(lnkPath));
            dynamic s = Shell().CreateShortcut(lnkPath);
            s.TargetPath = targetPath;
            s.Arguments = "";   // an older shortcut (e.g. the retired PowerShell launcher) may carry some
            s.WorkingDirectory = Path.GetDirectoryName(targetPath);
            s.IconLocation = targetPath + ",0";
            s.Description = description;
            s.Save();
        }

        private static dynamic Shell() => Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
    }
}
