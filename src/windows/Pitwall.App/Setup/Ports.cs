using System.Collections.Generic;

namespace Pitwall.App.Setup
{
    // The machine-facing edges of setup. Real implementations live in Platform\ (registry,
    // processes, COM shortcuts); tests substitute in-memory fakes, so every setup decision
    // runs in unit tests without touching this PC.

    /// <summary>Excel's add-in list: the OPEN, OPEN1, OPEN2 ... values under Excel\Options.</summary>
    public interface IExcelRegistry
    {
        /// <summary>The OPEN* values in Excel's load order (OPEN, OPEN1, OPEN2 ...).</summary>
        IReadOnlyList<string> ReadOpenEntries();

        /// <summary>Replace every OPEN* value with <paramref name="entries"/>, numbered without gaps.</summary>
        void WriteOpenEntries(IReadOnlyList<string> entries);

        /// <summary>Is the installed Excel 64-bit? Decides which .xll to install.</summary>
        bool ExcelIs64Bit { get; }

        /// <summary>Full path of excel.exe, or null if Office doesn't say.</summary>
        string ExcelExePath { get; }
    }

    /// <summary>User-scoped environment variables (persisted, seen by newly started programs).</summary>
    public interface IUserEnvironment
    {
        string Get(string name);
        void Set(string name, string value);   // null removes it
    }

    /// <summary>Which of the programs we care about are running.</summary>
    public interface IProcessProbe
    {
        bool ExcelRunning { get; }
        bool HHTimingRunning { get; }
    }

    /// <summary>Windows .lnk shortcuts.</summary>
    public interface IShortcuts
    {
        /// <summary>What an existing shortcut runs, or null if absent/unreadable.</summary>
        ShortcutInfo Read(string lnkPath);

        /// <summary>Create or overwrite a shortcut that runs <paramref name="targetPath"/> with
        /// no arguments.</summary>
        void Write(string lnkPath, string targetPath, string description);
    }

    /// <summary>A shortcut's target and arguments ("" when none).</summary>
    public sealed record ShortcutInfo(string Target, string Arguments);

    /// <summary>The app's entry in Settings > Apps (HKCU ...\CurrentVersion\Uninstall\Pitwall).</summary>
    public interface IAppsList
    {
        /// <summary>What's registered now, or null.</summary>
        AppsEntry Read();
        void Write(AppsEntry entry);
        void Delete();
    }

    /// <summary>What Settings > Apps shows and runs for Pitwall.</summary>
    public sealed record AppsEntry(string DisplayName, string Version, string Publisher,
                                   string InstallLocation, string Icon, string UninstallCommand);

    /// <summary>Which .NET runtimes are installed (the Excel add-in runs on one).</summary>
    public interface IRuntimeProbe
    {
        /// <summary>Highest installed .NET Desktop Runtime major version for the given
        /// architecture (x64 for 64-bit Excel, x86 for 32-bit), or 0 if none.</summary>
        int NetCoreMajor(bool x64);
    }

    /// <summary>All the edges together, so a runner can be built from one object.</summary>
    public sealed record Machine(IExcelRegistry Excel, IUserEnvironment Environment,
                                 IProcessProbe Processes, IShortcuts Shortcuts,
                                 IAppsList Apps, IRuntimeProbe Runtimes);
}
