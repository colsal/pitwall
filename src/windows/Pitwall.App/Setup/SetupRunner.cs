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
        public const string RollForwardVar = "DOTNET_ROLL_FORWARD";
        public const string RollForwardValue = "Major";

        private readonly AppLayout _layout;
        private readonly Machine _machine;
        private readonly bool _apply;
        private readonly Func<DateTime> _now;

        public SetupRunner(AppLayout layout, Machine machine, bool apply = true, Func<DateTime> now = null)
        {
            _layout = layout;
            _machine = machine;
            _apply = apply;
            _now = now ?? (() => DateTime.Now);
        }

        /// <summary>Run every step in order and return what each one found or did.</summary>
        public IReadOnlyList<StepResult> Run() => new[]
        {
            Guard("App", InstallApp),
            Guard("Shortcuts", Shortcuts),
            Guard(".NET setting", RollForward),
            Guard("Excel add-in", AddinFile),
            Guard("Excel registration", AddinRegistration),
            Guard("HH plugin", Plugin),
            Guard("Workbook", Workbook),
        };

        /// <summary>Undo the machine-level changes: registration, environment variable,
        /// shortcuts. Files (journals, workbook, archive) are kept.</summary>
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
                Guard(".NET setting", () =>
                {
                    if (_machine.Environment.Get(RollForwardVar) == null) return StepResult.Ok(".NET setting", "not set");
                    if (_apply) _machine.Environment.Set(RollForwardVar, null);
                    return StepResult.Changed(".NET setting", RollForwardVar + " removed");
                }),
                Guard("Shortcuts", () =>
                {
                    var existing = new[] { _layout.DesktopShortcut, _layout.StartMenuShortcut }.Where(File.Exists).ToList();
                    if (existing.Count == 0) return StepResult.Ok("Shortcuts", "none");
                    if (_apply) existing.ForEach(File.Delete);
                    return StepResult.Changed("Shortcuts", "removed " + existing.Count);
                }),
            };
        }

        private static StepResult Guard(string step, Func<StepResult> body)
        {
            try { return body(); }
            catch (Exception ex) { return StepResult.Failed(step, ex.Message); }
        }

        // ---- steps --------------------------------------------------------------------------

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

        private StepResult Shortcuts()
        {
            const string step = "Shortcuts";
            string target = _layout.InstalledExe;
            var stale = new[] { _layout.DesktopShortcut, _layout.StartMenuShortcut }
                .Where(lnk => !IsOurs(_machine.Shortcuts.Read(lnk), target))
                .ToList();
            if (stale.Count == 0) return StepResult.Ok(step, "Desktop and Start menu");
            if (_apply)
                foreach (string lnk in stale)
                    _machine.Shortcuts.Write(lnk, target, "Open the Pitwall race workbook");
            return StepResult.Changed(step, "Pitwall icon on the Desktop and in the Start menu");
        }

        /// <summary>A shortcut is ours only if it runs the installed exe with no arguments: a
        /// leftover argument (say, from the retired PowerShell launcher) would make the exe show
        /// its usage instead of opening the workbook.</summary>
        internal static bool IsOurs(ShortcutInfo link, string target) =>
            link != null
            && string.Equals(link.Target, target, StringComparison.OrdinalIgnoreCase)
            && string.IsNullOrWhiteSpace(link.Arguments);

        /// <summary>The add-in is built on Excel-DNA, which asks for .NET 6; this lets it run
        /// on any newer .NET the PC has instead of failing to load.</summary>
        private StepResult RollForward()
        {
            const string step = ".NET setting";
            if (_machine.Environment.Get(RollForwardVar) == RollForwardValue)
                return StepResult.Ok(step, RollForwardVar + "=" + RollForwardValue);
            if (_apply) _machine.Environment.Set(RollForwardVar, RollForwardValue);
            return StepResult.Changed(step, "set " + RollForwardVar + "=" + RollForwardValue);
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
                return StepResult.Warning(step, "an update is ready but Excel has the add-in open. "
                                                + "Close Excel, then open Pitwall again.");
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
            return StepResult.Changed(step, _machine.Processes.ExcelRunning
                ? "registered; takes effect next time Excel starts"
                : "registered; loads with Excel");
        }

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
                return StepResult.Warning(step, "an update is ready but HH Timing is running. "
                                                + "Close HH Timing, then open Pitwall again.");
            if (!_apply) return StepResult.Changed(step, $"would update {diff.Count} file(s)");
            FileSync.Copy(_layout.PayloadPluginDir, _layout.HHPluginDir, diff);
            return StepResult.Changed(step, "installed into HH Timing (" + diff.Count + " file(s))");
        }

        private StepResult Workbook()
        {
            const string step = "Workbook";
            try { return UpdateWorkbook(step); }
            catch (IOException)
            {
                // Excel can hold the file without letting others read it.
                return StepResult.Warning(step, "couldn't check the workbook because it's open in Excel. "
                                                + "Close it, then open Pitwall again if a new version is expected.");
            }
        }

        private StepResult UpdateWorkbook(string step)
        {
            string shipped = _layout.PayloadWorkbook;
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
                        return StepResult.Warning(step, "a new workbook version is ready but yours is open in Excel. "
                                                        + "Close it, then open Pitwall again.");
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
