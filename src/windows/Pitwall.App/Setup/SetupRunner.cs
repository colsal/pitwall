using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Pitwall.App.Setup
{
    /// <summary>
    /// Brings this PC to a working Pitwall install, one idempotent step at a time. Each step
    /// looks before it acts, so a launch on a healthy PC changes nothing and costs a few
    /// file hashes. With <c>apply: false</c> the same checks run and report what WOULD change
    /// (Pitwall.exe --check).
    ///
    /// Steps never throw: a problem becomes a Warning (Pitwall still works, e.g. an update
    /// waits for Excel to close) or Failed (it can't work until fixed), worded for the
    /// strategist.
    /// </summary>
    public sealed class SetupRunner
    {
        /// <summary>Set by builds before 2026-12-13 so Excel-DNA's .NET 6 host would roll forward.
        /// The add-in now names its runtime itself (Pitwall.Addin.dna), so setup removes it: a
        /// user-wide variable changes how every .NET program on the PC picks its runtime.</summary>
        public const string RollForwardVar = "DOTNET_ROLL_FORWARD";
        public const string RollForwardValue = "Major";

        /// <summary>The add-in is built for .NET 8 and rolls forward to anything newer.</summary>
        public const int RequiredNetMajor = 8;

        public const string DisplayName = "Pitwall";

        private readonly AppLayout _layout;
        private readonly Machine _machine;
        private readonly bool _apply;
        private readonly Func<DateTime> _now;
        private readonly AppSettings _choices;
        private readonly bool _installedBefore;
        private readonly string _version;
        private bool _workbookMovePending;

        /// <param name="choices">What the user just picked in the install window, or null for
        /// an ordinary launch (keep whatever was chosen before).</param>
        public SetupRunner(AppLayout layout, Machine machine, bool apply = true, Func<DateTime> now = null,
                           AppSettings choices = null, string version = null)
        {
            _layout = layout;
            _machine = machine;
            _apply = apply;
            _now = now ?? (() => DateTime.Now);
            _choices = choices;
            _installedBefore = layout.Installed || layout.RunningFromInstallDir;
            _version = version ?? typeof(SetupRunner).Assembly.GetName().Version?.ToString(3) ?? "1.0.0";
        }

        /// <summary>Run every step in order and return what each one found or did.</summary>
        public IReadOnlyList<StepResult> Run() => new[]
        {
            Guard("Data folder", MoveLegacyHome),   // first: later steps work in the new Home
            Guard("App", InstallApp),
            Guard("Shortcuts", Shortcuts),
            Guard(".NET setting", RollForwardCleanup),
            Guard(".NET runtime", Runtime),
            Guard("Excel add-in", AddinFile),
            Guard("Excel registration", AddinRegistration),
            Guard("HH plugin", Plugin),
            Guard("HH telemetry", HHTelemetry),
            Guard("Workbook", Workbook),
            Guard("Apps list", AppsListEntry),
        };

        /// <summary>Undo the machine-level changes: Excel registration, shortcuts, the HH plugin,
        /// the Settings > Apps entry. The workbook and race journals in Home are kept. (Program
        /// files are removed by Pitwall.exe itself after this returns.)</summary>
        public IReadOnlyList<StepResult> Uninstall()
        {
            return new[]
            {
                Guard("Excel registration", () =>
                {
                    var entries = _machine.Excel.ReadOpenEntries();
                    if (!entries.Any(ExcelAddinList.IsPitwall)) return StepResult.Ok("Excel registration", "not registered");
                    if (_apply) _machine.Excel.WriteOpenEntries(ExcelAddinList.WithPitwall(entries, null));
                    return StepResult.Changed("Excel registration", "removed from Excel's add-ins");
                }),
                Guard(".NET setting", RollForwardCleanup),
                Guard("Shortcuts", () =>
                {
                    var existing = new[] { _layout.DesktopShortcut, _layout.StartMenuShortcut }.Where(File.Exists).ToList();
                    if (existing.Count == 0) return StepResult.Ok("Shortcuts", "none");
                    if (_apply) existing.ForEach(File.Delete);
                    return StepResult.Changed("Shortcuts", "removed " + existing.Count);
                }),
                Guard("HH plugin", () =>
                {
                    if (!Directory.Exists(_layout.HHPluginDir)) return StepResult.Ok("HH plugin", "not installed");
                    if (_machine.Processes.HHTimingRunning)
                        return StepResult.Warning("HH plugin", "HH Timing is running, so the plugin stays. "
                                                                + "Close HH Timing and uninstall again to remove it.");
                    if (_apply) Directory.Delete(_layout.HHPluginDir, recursive: true);
                    return StepResult.Changed("HH plugin", "removed from HH Timing");
                }),
                Guard("Apps list", () =>
                {
                    if (_machine.Apps.Read() == null) return StepResult.Ok("Apps list", "not listed");
                    if (_apply) _machine.Apps.Delete();
                    return StepResult.Changed("Apps list", "removed from Settings > Apps");
                }),
            };
        }

        private static StepResult Guard(string step, Func<StepResult> body)
        {
            try { return body(); }
            catch (Exception ex) { return StepResult.Failed(step, ex.Message); }
        }

        // ---- steps --------------------------------------------------------------------------

        /// <summary>
        /// Builds before 2026-12-13 kept everything in Documents\Pitwall. Move the strategist's
        /// workbook (with the template copy that says whether he edited it), the archive, the
        /// race journals and any config into Home, then tidy what's left. Anything locked (his
        /// workbook open in Excel, HH writing a journal) stays put and is retried next launch;
        /// until the workbook has moved, the Workbook step won't put a fresh one in its place.
        /// </summary>
        private StepResult MoveLegacyHome()
        {
            const string step = "Data folder";
            string old = _layout.LegacyHome;
            if (old == null || !Directory.Exists(old) || SamePath(old, _layout.Home))
                return StepResult.Ok(step, _layout.Home);

            string oldWorkbook = Path.Combine(old, AppLayout.WorkbookName);
            string oldTemplate = Path.Combine(old, "Template", AppLayout.WorkbookName);
            var dirs = new[] { "Archive", "Journals" }
                .Select(d => (from: Path.Combine(old, d), to: Path.Combine(_layout.Home, d)))
                .Where(d => Directory.Exists(d.from) && Directory.EnumerateFileSystemEntries(d.from).Any())
                .ToList();
            var files = new[] { "config.json" }
                .Select(f => (from: Path.Combine(old, f), to: Path.Combine(_layout.Home, f)))
                .Where(f => File.Exists(f.from) && !File.Exists(f.to))
                .ToList();
            bool workbook = File.Exists(oldWorkbook);

            if (!workbook && dirs.Count == 0 && files.Count == 0)
            {
                if (_apply) TidyLegacy(old);
                return StepResult.Ok(step, _layout.Home);
            }
            if (!_apply)
            {
                _workbookMovePending = workbook;   // the Workbook step then reports keeping it
                return StepResult.Changed(step, $"would move your workbook and race journals from {old} to {_layout.Home}");
            }

            var stuck = new List<string>();
            if (workbook)
            {
                try
                {
                    // His copy wins. A workbook already in Home (a fresh install that ran before
                    // this move) is archived, never overwritten.
                    if (File.Exists(_layout.Workbook))
                    {
                        Directory.CreateDirectory(_layout.ArchiveDir);
                        File.Move(_layout.Workbook, Path.Combine(_layout.ArchiveDir,
                            "Pitwall_" + _now().ToString("yyyyMMdd_HHmmss") + "_before_move.xlsx"));
                    }
                    MoveFile(oldWorkbook, _layout.Workbook);
                    if (File.Exists(oldTemplate)) MoveFile(oldTemplate, _layout.TemplateCopy, overwrite: true);
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    _workbookMovePending = true;
                    stuck.Add("your workbook");
                }
            }
            foreach (var d in dirs)
                if (!MergeDir(d.from, d.to)) stuck.Add(Path.GetFileName(d.from).ToLowerInvariant());
            foreach (var f in files)
                try { MoveFile(f.from, f.to); }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { stuck.Add(Path.GetFileName(f.from)); }

            TidyLegacy(old);
            if (stuck.Count > 0)
                return StepResult.Warning(step, $"couldn't move {string.Join(", ", stuck)} from {old} yet because "
                                                + "it's open. Close Excel and HH Timing, then open Pitwall again.");
            return StepResult.Changed(step, $"moved your workbook and race journals from {old} to {_layout.Home}");
        }

        /// <summary>Move every entry of <paramref name="from"/> into <paramref name="to"/>, keeping
        /// anything already there. Returns false if something couldn't move (it stays put).</summary>
        private static bool MergeDir(string from, string to)
        {
            bool ok = true;
            Directory.CreateDirectory(to);
            foreach (string src in Directory.EnumerateFileSystemEntries(from).ToList())
            {
                string dst = Path.Combine(to, Path.GetFileName(src));
                try
                {
                    if (Directory.Exists(src))
                    {
                        if (!MergeDir(src, dst)) { ok = false; continue; }
                        Directory.Delete(src);
                    }
                    else if (string.Equals(Path.GetFileName(src), "current.txt", StringComparison.OrdinalIgnoreCase))
                        File.Delete(src);   // names an old path; the plugin writes a fresh one
                    else if (!File.Exists(dst)) MoveFile(src, dst);
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { ok = false; }
            }
            return ok;
        }

        /// <summary>File.Move, falling back to copy + delete across drives (Documents may live
        /// on another drive or in OneDrive).</summary>
        private static void MoveFile(string from, string to, bool overwrite = false)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(to));
            try { File.Move(from, to, overwrite); }
            catch (IOException) when (!SameRoot(from, to))
            {
                File.Copy(from, to, overwrite);
                File.Delete(from);
            }
        }

        /// <summary>Remove what's left of the old folder that only the old build needed (its
        /// add-in copy, log, template), then the folder itself if it's empty. Best effort:
        /// Excel may still hold the old add-in until it restarts.</summary>
        private static void TidyLegacy(string old)
        {
            // The template says whether he edited his workbook: it goes only with the workbook.
            bool workbookStillHere = File.Exists(Path.Combine(old, AppLayout.WorkbookName));
            foreach (string leftover in workbookStillHere ? new[] { "Addin" } : new[] { "Addin", "Template" })
                try { Directory.Delete(Path.Combine(old, leftover), recursive: true); } catch { }
            foreach (string leftover in new[] { "launcher.log", "settings.json" })
                try { File.Delete(Path.Combine(old, leftover)); } catch { }
            foreach (string dir in new[] { "Archive", "Journals" })
                try { if (!Directory.EnumerateFileSystemEntries(Path.Combine(old, dir)).Any()) Directory.Delete(Path.Combine(old, dir)); } catch { }
            try { if (!Directory.EnumerateFileSystemEntries(old).Any()) Directory.Delete(old); } catch { }
        }

        private static bool SamePath(string a, string b) =>
            string.Equals(Path.GetFullPath(a).TrimEnd('\\', '/'), Path.GetFullPath(b).TrimEnd('\\', '/'),
                          StringComparison.OrdinalIgnoreCase);

        private static bool SameRoot(string a, string b) =>
            string.Equals(Path.GetPathRoot(Path.GetFullPath(a)), Path.GetPathRoot(Path.GetFullPath(b)),
                          StringComparison.OrdinalIgnoreCase);

        /// <summary>Copy the app (exe + payload) to its permanent folder, so the shortcut keeps
        /// working wherever the download was run from.</summary>
        private StepResult InstallApp()
        {
            const string step = "App";
            if (_layout.RunningFromInstallDir) return StepResult.Ok(step, "running from " + _layout.InstallDir);

            var diff = FileSync.Differences(_layout.PayloadDir, _layout.InstallDir);
            if (diff.Count == 0) return StepResult.Ok(step, "installed copy is current");
            if (!_apply) return StepResult.Changed(step, $"would update {diff.Count} file(s) in {_layout.InstallDir}");
            try { FileSync.Copy(_layout.PayloadDir, _layout.InstallDir, diff); }
            catch (IOException ex)
            {
                return StepResult.Warning(step, "couldn't update the installed app (is another Pitwall window open?): " + ex.Message);
            }
            return StepResult.Changed(step, $"installed to {_layout.InstallDir} ({diff.Count} file(s))");
        }

        /// <summary>
        /// Shortcuts behave like any installed app's: created where the user chose at install,
        /// repaired if one points somewhere stale, and never brought back after he deletes one.
        /// Choices come from the install window (this run), else settings.json, else defaults on
        /// a first install (both), else whatever is on disk (an install from before settings).
        /// </summary>
        private StepResult Shortcuts()
        {
            const string step = "Shortcuts";
            string target = _layout.InstalledExe;
            AppSettings saved = AppSettings.Load(_layout.SettingsFile);
            bool firstInstall = !_installedBefore && saved == null;
            AppSettings want = _choices ?? saved ?? (firstInstall
                ? AppSettings.Default
                : new AppSettings(File.Exists(_layout.DesktopShortcut), File.Exists(_layout.StartMenuShortcut)));
            bool mayCreate = _choices != null || firstInstall;

            var changes = new List<string>();
            foreach (var (lnk, wanted, where) in new[]
            {
                (_layout.DesktopShortcut, want.DesktopShortcut, "Desktop"),
                (_layout.StartMenuShortcut, want.StartMenuShortcut, "Start menu"),
            })
            {
                ShortcutInfo link = _machine.Shortcuts.Read(lnk);
                if (wanted && (link == null ? mayCreate : !IsOurs(link, target)))
                {
                    if (_apply) _machine.Shortcuts.Write(lnk, target, "Open the Pitwall race workbook");
                    changes.Add((link == null ? "added to the " : "repaired the ") + where);
                }
                else if (!wanted && link != null && _choices != null)
                {
                    if (_apply) File.Delete(lnk);
                    changes.Add("removed from the " + where);
                }
            }
            if (_apply && (_choices != null || saved == null)) want.Save(_layout.SettingsFile);

            if (changes.Count > 0) return StepResult.Changed(step, string.Join("; ", changes));
            string now = want.DesktopShortcut && want.StartMenuShortcut ? "Desktop and Start menu"
                       : want.DesktopShortcut ? "Desktop" : want.StartMenuShortcut ? "Start menu" : "none, as chosen";
            return StepResult.Ok(step, now);
        }

        /// <summary>A shortcut is ours only if it runs the installed exe with no arguments: a
        /// leftover argument (say, from the retired PowerShell launcher) would make the exe show
        /// its usage instead of opening the workbook.</summary>
        internal static bool IsOurs(ShortcutInfo link, string target) =>
            link != null
            && string.Equals(link.Target, target, StringComparison.OrdinalIgnoreCase)
            && string.IsNullOrWhiteSpace(link.Arguments);

        /// <summary>Remove the user-wide DOTNET_ROLL_FORWARD=Major older builds set (see
        /// <see cref="RollForwardVar"/>). Any other value isn't ours and is left alone.</summary>
        private StepResult RollForwardCleanup()
        {
            const string step = ".NET setting";
            string value = _machine.Environment.Get(RollForwardVar);
            if (value == null) return StepResult.Ok(step, "none needed");
            if (!string.Equals(value, RollForwardValue, StringComparison.OrdinalIgnoreCase))
                return StepResult.Ok(step, $"{RollForwardVar}={value} isn't Pitwall's; left alone");
            if (_apply) _machine.Environment.Set(RollForwardVar, null);
            return StepResult.Changed(step, (_apply ? "removed " : "would remove ") + RollForwardVar
                                            + " (Pitwall no longer needs it)");
        }

        /// <summary>Excel loads the add-in on the .NET runtime matching Excel's own bitness.
        /// Without one, every PW.* cell would show #NAME?, so say so plainly up front.</summary>
        private StepResult Runtime()
        {
            const string step = ".NET runtime";
            bool x64 = _machine.Excel.ExcelIs64Bit;
            string arch = x64 ? "x64" : "x86";
            int major = _machine.Runtimes.NetCoreMajor(x64);
            if (major >= RequiredNetMajor) return StepResult.Ok(step, $".NET {major} ({arch})");
            return StepResult.Failed(step,
                $"Pitwall's Excel add-in needs Microsoft's .NET Desktop Runtime ({arch}), version {RequiredNetMajor} or newer. "
                + "Open Pitwall again and choose Yes to install it, or get \".NET Desktop Runtime\" ("
                + arch + ") from https://dotnet.microsoft.com/download/dotnet");
        }

        /// <summary>Make sure HH reads IMSA's car telemetry (energy), via the championship option
        /// you otherwise have to know to add by hand. See <see cref="HHTelemetryOption"/>.</summary>
        private StepResult HHTelemetry()
        {
            const string step = "HH telemetry";
            var projects = HHTelemetryOption.ProjectDirs(_layout.HHLocalDir);
            if (projects.Count == 0)
                return StepResult.Skipped(step, "no HH Timing project yet. Open Pitwall again after creating one "
                                                + "to switch on energy reading");
            var files = HHTelemetryOption.FilesNeedingIt(projects);
            if (files.Count == 0) return StepResult.Ok(step, "energy reading is on");
            string which = string.Join(", ", files.Select(f => Path.GetFileNameWithoutExtension(f)).Distinct());
            if (!_apply) return StepResult.Changed(step, "would switch on energy reading for " + which);
            // HH keeps championships in memory and writes them back; an edit made under it
            // would be lost (or lose his). Wait for it to close.
            if (_machine.Processes.HHTimingRunning)
                return StepResult.Warning(step, $"energy reading is off for {which}. It switches on by "
                                                + "itself when HH Timing closes; restart HH Timing for energy.")
                       with { Waits = WaitsFor.HHTiming };
            foreach (string f in files) HHTelemetryOption.Enable(f);
            return StepResult.Changed(step, "switched on energy reading for " + which
                                            + " (championship option \"" + HHTelemetryOption.OptionKey + "\")");
        }

        /// <summary>List Pitwall in Settings > Apps, with an Uninstall that runs Pitwall.exe --uninstall.</summary>
        private StepResult AppsListEntry()
        {
            const string step = "Apps list";
            var want = new AppsEntry(DisplayName, _version, DisplayName, _layout.InstallDir,
                                     _layout.InstalledExe + ",0", $"\"{_layout.InstalledExe}\" --uninstall");
            if (_machine.Apps.Read() == want) return StepResult.Ok(step, "listed in Settings > Apps");
            if (_apply) _machine.Apps.Write(want);
            return StepResult.Changed(step, _apply ? "listed in Settings > Apps (uninstall from there)"
                                                   : "would list Pitwall in Settings > Apps");
        }

        private StepResult AddinFile()
        {
            const string step = "Excel add-in";
            bool is64 = _machine.Excel.ExcelIs64Bit;
            string shipped = is64 ? _layout.PayloadAddin64 : _layout.PayloadAddin32;
            if (!File.Exists(shipped))
                return File.Exists(_layout.InstalledXll)
                    ? StepResult.Warning(step, "this build has no add-in to install; keeping the installed one")
                    : StepResult.Failed(step, "add-in missing from this build (" + shipped + "). Rebuild Pitwall.");

            string bits = is64 ? "64-bit" : "32-bit";
            try
            {
                if (FileSync.SameContent(shipped, _layout.InstalledXll)) return StepResult.Ok(step, bits + ", current");
                if (!_apply) return StepResult.Changed(step, "would install the " + bits + " add-in");
                FileSync.CopyFile(shipped, _layout.InstalledXll);
            }
            catch (IOException)
            {
                // Excel holds the loaded .xll open. The old add-in keeps working meanwhile.
                return StepResult.Pending(step, "an update installs itself when Excel closes; "
                                                + "the current one keeps working", WaitsFor.Excel);
            }
            return StepResult.Changed(step, "installed the " + bits + " add-in");
        }

        private StepResult AddinRegistration()
        {
            const string step = "Excel registration";
            var entries = _machine.Excel.ReadOpenEntries();
            if (ExcelAddinList.IsRegisteredAt(entries, _layout.InstalledXll))
                return StepResult.Ok(step, "loads with Excel");
            if (_apply) _machine.Excel.WriteOpenEntries(ExcelAddinList.WithPitwall(entries, _layout.InstalledXll));
            if (!_apply) return StepResult.Changed(step, "would register the add-in with Excel");
            return StepResult.Changed(step, _machine.Processes.ExcelRunning
                ? "registered; takes effect next time Excel starts"
                : "registered; loads with Excel");
        }

        private const string PluginDll = "HHTiming.JournalPlugin.dll";

        private StepResult Plugin()
        {
            const string step = "HH plugin";
            if (!Directory.Exists(_layout.PayloadPluginDir))
                return StepResult.Skipped(step, "not in this build");
            if (!_layout.HHInstalled)
                return StepResult.Skipped(step, "HH Timing not found on this PC");

            var diff = FileSync.Differences(_layout.PayloadPluginDir, _layout.HHPluginDir);
            if (diff.Count == 0) return StepResult.Ok(step, "current");
            // All or nothing: a new channels.jsonc next to an old DLL could ask for features
            // the old DLL lacks. HH locks the DLL while running, so wait for it to close.
            if (_machine.Processes.HHTimingRunning)
            {
                // The running plugin keeps recording, so an update is nothing to bother him with.
                // No plugin at all is: nothing records until HH restarts with it.
                if (File.Exists(Path.Combine(_layout.HHPluginDir, PluginDll)))
                    return StepResult.Pending(step, "an update installs itself when HH Timing closes; "
                                                    + "the current one keeps recording", WaitsFor.HHTiming);
                return StepResult.Warning(step, "installs itself when HH Timing closes; restart HH Timing "
                                                + "to start recording") with { Waits = WaitsFor.HHTiming };
            }
            if (!_apply) return StepResult.Changed(step, $"would update {diff.Count} file(s)");
            FileSync.Copy(_layout.PayloadPluginDir, _layout.HHPluginDir, diff);
            return StepResult.Changed(step, "installed into HH Timing (" + diff.Count + " file(s))");
        }

        private StepResult Workbook()
        {
            const string step = "Workbook";
            // His workbook is still in Documents (open in Excel): don't put a fresh one in Home,
            // or the next launch would find two and his edits would look like the old copy.
            if (_workbookMovePending && !_apply)
                return StepResult.Ok(step, "keeps your workbook (moved from Documents)");
            if (_workbookMovePending)
                return StepResult.Warning(step, "waiting to move your workbook out of Documents. "
                                                + "Close Excel, then open Pitwall again.");
            try { return UpdateWorkbook(step); }
            catch (IOException)
            {
                // Excel can hold the file without letting others read it.
                return StepResult.Pending(step, "checked again once the workbook is closed", WaitsFor.Excel);
            }
        }

        /// <summary>
        /// The workbook to install. Installed from a build inside the repo (a developer PC),
        /// Pitwall remembers the repo's workbook and every launch follows it, so a regenerated
        /// workbook reaches the shortcut without a rebuild. Anywhere else: this build's own.
        /// </summary>
        private string WorkbookToInstall()
        {
            string repo = _layout.RepoWorkbook;
            if (repo != null)
            {
                if (_apply)
                {
                    Directory.CreateDirectory(_layout.Home);
                    File.WriteAllText(_layout.WorkbookSourceFile, repo);
                }
                return repo;
            }
            try
            {
                if (File.Exists(_layout.WorkbookSourceFile))
                {
                    string recorded = File.ReadAllText(_layout.WorkbookSourceFile).Trim();
                    if (File.Exists(recorded)) return recorded;
                }
            }
            catch (IOException) { }   // unreadable record: use this build's workbook
            catch (UnauthorizedAccessException) { }
            return _layout.PayloadWorkbook;
        }

        private StepResult UpdateWorkbook(string step)
        {
            string shipped = WorkbookToInstall();
            if (!File.Exists(shipped))
                return File.Exists(_layout.Workbook)
                    ? StepResult.Ok(step, "keeping " + _layout.Workbook)
                    : StepResult.Failed(step, "no workbook in this build. Rebuild Pitwall.");

            string shippedHash = FileSync.Hash(shipped);
            WorkbookAction action = WorkbookPolicy.Decide(
                shippedHash, FileSync.Hash(_layout.TemplateCopy), FileSync.Hash(_layout.Workbook));

            if (!_apply)
                return action == WorkbookAction.Keep
                    ? StepResult.Ok(step, "current")
                    : StepResult.Changed(step, action == WorkbookAction.Create
                        ? "would create " + _layout.Workbook
                        : "would archive your copy and install the new version");

            StepResult result;
            switch (action)
            {
                case WorkbookAction.Create:
                    FileSync.CopyFile(shipped, _layout.Workbook);
                    result = StepResult.Changed(step, "created " + _layout.Workbook);
                    break;
                case WorkbookAction.ArchiveAndReplace:
                    string archived = Path.Combine(_layout.ArchiveDir,
                        "Pitwall_" + _now().ToString("yyyyMMdd_HHmmss") + ".xlsx");
                    try
                    {
                        Directory.CreateDirectory(_layout.ArchiveDir);
                        File.Move(_layout.Workbook, archived);
                    }
                    catch (IOException)
                    {
                        // Worth a note: he's looking at the old version until he closes it.
                        return StepResult.Warning(step, "a new workbook version is ready. Close the workbook "
                                                        + "and it installs itself (yours is kept in Archive).")
                               with { Waits = WaitsFor.Excel };
                    }
                    FileSync.CopyFile(shipped, _layout.Workbook);
                    result = StepResult.Changed(step, "new version installed; your previous copy is in " + archived);
                    break;
                default:
                    result = StepResult.Ok(step, "current");
                    break;
            }
            // Remember which version is installed (see WorkbookPolicy).
            if (FileSync.Hash(_layout.TemplateCopy) != shippedHash) FileSync.CopyFile(shipped, _layout.TemplateCopy);
            return result;
        }
    }
}
