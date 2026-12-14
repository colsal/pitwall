using System;
using System.IO;

namespace Pitwall.App.Setup
{
    /// <summary>
    /// Every location the launcher reads or writes, in one place. Built from the machine's
    /// real folders by <see cref="FromMachine"/>; tests build one over a temp folder instead.
    ///
    ///   Payload   the folder Pitwall.exe runs from: addin\, plugin\, workbook\
    ///   Install   %LOCALAPPDATA%\Programs\Pitwall          (program files)
    ///   Home      %LOCALAPPDATA%\Pitwall                    (workbook, journals, add-in, settings, log)
    ///   Legacy    Documents\Pitwall                         (where builds before 2026-12-13 kept Home;
    ///                                                        moved into Home on the next launch)
    ///   HH        Documents\HH Timing\Plugins\JournalBridge (where HH loads our plugin; HH decides)
    ///
    /// Like any Windows app, Pitwall keeps its own files in AppData: nothing of ours lands in
    /// the user's Documents except the plugin HH insists on finding there.
    ///
    /// Environment overrides, for testing on a machine that is also used for racing:
    ///   PITWALL_HOME, PITWALL_INSTALL_DIR, PITWALL_HH_DIR (the "HH Timing" documents folder),
    ///   PITWALL_HH_LOCAL_DIR (HH's AppData folder), PITWALL_SHORTCUT_DIR (one folder for both
    ///   shortcuts), PITWALL_LEGACY_HOME.
    /// </summary>
    public sealed class AppLayout
    {
        public const string ExeName = "Pitwall.exe";
        public const string InstalledXllName = "Pitwall.Addin.xll";
        public const string WorkbookName = "Pitwall.xlsx";
        public const string ShortcutName = "Pitwall.lnk";

        public string PayloadDir { get; init; }
        public string InstallDir { get; init; }
        public string Home { get; init; }
        /// <summary>Old home to migrate from, or null.</summary>
        public string LegacyHome { get; init; }
        public string HHDocumentsDir { get; init; }
        /// <summary>%LOCALAPPDATA%\HH Timing: HH's own settings, including its recent-projects list.</summary>
        public string HHLocalDir { get; init; }
        public string DesktopDir { get; init; }
        public string StartMenuDir { get; init; }

        // ---- payload (shipped next to the exe) ------------------------------------------
        public string PayloadAddin64 => Path.Combine(PayloadDir, "addin", "Pitwall.Addin64.xll");
        public string PayloadAddin32 => Path.Combine(PayloadDir, "addin", "Pitwall.Addin32.xll");
        public string PayloadPluginDir => Path.Combine(PayloadDir, "plugin");
        public string PayloadWorkbook => Path.Combine(PayloadDir, "workbook", WorkbookName);

        // ---- installed --------------------------------------------------------------------
        public string InstalledExe => Path.Combine(InstallDir, ExeName);
        public string AddinDir => Path.Combine(Home, "Addin");
        public string InstalledXll => Path.Combine(AddinDir, InstalledXllName);
        public string Workbook => Path.Combine(Home, WorkbookName);
        public string TemplateCopy => Path.Combine(Home, "Template", WorkbookName);
        /// <summary>On a developer PC: names the repo's workbook, which launches then follow.</summary>
        public string WorkbookSourceFile => Path.Combine(Home, "workbook-source.txt");

        /// <summary>
        /// The repo's generated workbook (src\workbook\Pitwall.xlsx) when this payload is a build
        /// inside a checkout (repo\dist\Pitwall); null for any other payload, such as an
        /// installer on the strategist's PC.
        /// </summary>
        public string RepoWorkbook
        {
            get
            {
                var payload = new DirectoryInfo(Path.GetFullPath(PayloadDir).TrimEnd('\\', '/'));
                if (!string.Equals(payload.Name, "Pitwall", StringComparison.OrdinalIgnoreCase)
                    || !string.Equals(payload.Parent?.Name, "dist", StringComparison.OrdinalIgnoreCase)
                    || payload.Parent.Parent == null)
                    return null;
                string repo = Path.Combine(payload.Parent.Parent.FullName, "src", "workbook", WorkbookName);
                return File.Exists(repo) ? repo : null;
            }
        }
        public string ArchiveDir => Path.Combine(Home, "Archive");
        public string JournalsDir => Path.Combine(Home, "Journals");
        public string SettingsFile => Path.Combine(Home, "settings.json");
        public string LogFile => Path.Combine(Home, "launcher.log");
        public string HHPluginDir => Path.Combine(HHDocumentsDir, "Plugins", "JournalBridge");
        public string DesktopShortcut => Path.Combine(DesktopDir, ShortcutName);
        public string StartMenuShortcut => Path.Combine(StartMenuDir, ShortcutName);

        /// <summary>True when HH Timing has been run on this PC (it creates its documents folder).</summary>
        public bool HHInstalled => Directory.Exists(HHDocumentsDir);

        /// <summary>Has Pitwall been installed on this PC before this run?</summary>
        public bool Installed => File.Exists(InstalledExe);

        public static AppLayout FromMachine(string payloadDir)
        {
            string docs = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            string shortcuts = Env("PITWALL_SHORTCUT_DIR");
            bool homeOverridden = Env("PITWALL_HOME") != null;
            return new AppLayout
            {
                PayloadDir = Path.GetFullPath(payloadDir),
                InstallDir = Env("PITWALL_INSTALL_DIR") ?? Path.Combine(local, "Programs", "Pitwall"),
                Home = Pitwall.Bridge.BridgePaths.Home,   // honours PITWALL_HOME, same as plugin and add-in
                // A sandboxed home (tests on a racing PC) must never pull in the real old folder.
                LegacyHome = Env("PITWALL_LEGACY_HOME")
                             ?? (homeOverridden ? null : Pitwall.Bridge.BridgePaths.LegacyHome),
                HHDocumentsDir = Env("PITWALL_HH_DIR") ?? Path.Combine(docs, "HH Timing"),
                HHLocalDir = Env("PITWALL_HH_LOCAL_DIR") ?? Path.Combine(local, "HH Timing"),
                DesktopDir = shortcuts ?? Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),
                StartMenuDir = shortcuts ?? Environment.GetFolderPath(Environment.SpecialFolder.Programs),
            };
        }

        /// <summary>Is the exe running from its permanent install folder?</summary>
        public bool RunningFromInstallDir =>
            string.Equals(Path.GetFullPath(PayloadDir).TrimEnd('\\', '/'),
                          Path.GetFullPath(InstallDir).TrimEnd('\\', '/'),
                          StringComparison.OrdinalIgnoreCase);

        private static string Env(string name)
        {
            string v = Environment.GetEnvironmentVariable(name);
            return string.IsNullOrWhiteSpace(v) ? null : v;
        }
    }
}
