using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Pitwall.App.Setup;
using Xunit;

namespace Pitwall.Tests
{
    // ---- pure rules -----------------------------------------------------------------------

    public class ExcelAddinListTests
    {
        private const string Xll = @"C:\Users\me\Documents\Pitwall\Addin\Pitwall.Addin.xll";

        [Fact]
        public void Adds_ours_after_other_addins_and_keeps_their_order()
        {
            var next = ExcelAddinList.WithPitwall(new[] { "/R \"a.xll\"", "b.xla" }, Xll);
            Assert.Equal(new[] { "/R \"a.xll\"", "b.xla", "/R \"" + Xll + "\"" }, next);
        }

        [Fact]
        public void Replaces_a_stale_pitwall_entry_instead_of_adding_a_second()
        {
            var current = new[] { "/R \"C:\\old\\Pitwall.Addin-packed.xll\"", "other.xll" };
            var next = ExcelAddinList.WithPitwall(current, Xll);
            Assert.Single(next, ExcelAddinList.IsPitwall);
            Assert.Equal("other.xll", next[0]);
        }

        [Fact]
        public void Null_path_removes_pitwall_only()
        {
            var next = ExcelAddinList.WithPitwall(new[] { "/R \"" + Xll + "\"", "other.xll" }, null);
            Assert.Equal(new[] { "other.xll" }, next);
        }

        [Theory]
        [InlineData(true, "/R \"" + Xll + "\"")]
        [InlineData(true, "/R \"" + @"c:\users\ME\documents\pitwall\addin\pitwall.addin.xll" + "\"")] // case-insensitive
        [InlineData(false, "/R \"D:\\elsewhere\\Pitwall.Addin.xll\"")]
        [InlineData(false, "other.xll")]
        public void IsRegisteredAt_requires_our_exact_path(bool expected, string entry)
            => Assert.Equal(expected, ExcelAddinList.IsRegisteredAt(new[] { entry }, Xll));

        [Fact]
        public void IsRegisteredAt_is_false_with_two_pitwall_entries()
            => Assert.False(ExcelAddinList.IsRegisteredAt(
                new[] { ExcelAddinList.EntryFor(Xll), "/R \"C:\\old\\Pitwall.Addin.xll\"" }, Xll));

        [Theory]
        [InlineData("/R \"C:\\a b\\x.xll\"", "C:\\a b\\x.xll")]
        [InlineData("\"C:\\x.xll\"", "C:\\x.xll")]
        [InlineData("C:\\x.xll", "C:\\x.xll")]
        public void Unquote_strips_switch_and_quotes(string entry, string path)
            => Assert.Equal(path, ExcelAddinList.Unquote(entry));
    }

    public class WorkbookPolicyTests
    {
        [Theory]
        // shipped, template(last installed), user  -> action
        [InlineData("v2", null, null, WorkbookAction.Create)]
        [InlineData("v2", "v2", null, WorkbookAction.Create)]          // he deleted it
        [InlineData("v2", "v2", "v2", WorkbookAction.Keep)]            // untouched, current
        [InlineData("v2", "v2", "edited", WorkbookAction.Keep)]        // his typing is not an old version
        [InlineData("v2", "v1", "edited", WorkbookAction.ArchiveAndReplace)]
        [InlineData("v2", "v1", "v1", WorkbookAction.ArchiveAndReplace)]
        [InlineData("v2", "v1", "v2", WorkbookAction.Keep)]            // already the new one
        [InlineData("v2", null, "unknown", WorkbookAction.ArchiveAndReplace)] // older setup, no record
        public void Decide(string shipped, string template, string user, WorkbookAction expected)
            => Assert.Equal(expected, WorkbookPolicy.Decide(shipped, template, user));
    }

    public class FileSyncTests : IDisposable
    {
        private readonly string _root = Path.Combine(Path.GetTempPath(), "pw-sync-" + Guid.NewGuid().ToString("N"));

        public void Dispose() { try { Directory.Delete(_root, true); } catch { } }

        private string Put(string rel, string text)
        {
            string p = Path.Combine(_root, rel);
            Directory.CreateDirectory(Path.GetDirectoryName(p));
            File.WriteAllText(p, text);
            return p;
        }

        [Fact]
        public void Differences_lists_missing_and_changed_files_only()
        {
            Put("src/same.txt", "a"); Put("dst/same.txt", "a");
            Put("src/changed.txt", "new"); Put("dst/changed.txt", "old");
            Put("src/sub/missing.txt", "x");
            Put("dst/extra.txt", "ignored");

            var diff = FileSync.Differences(Path.Combine(_root, "src"), Path.Combine(_root, "dst"));
            Assert.Equal(new[] { "changed.txt", Path.Combine("sub", "missing.txt") }, diff);
        }

        [Fact]
        public void Copy_then_no_differences()
        {
            Put("src/a.txt", "1"); Put("src/deep/b.txt", "2");
            string src = Path.Combine(_root, "src"), dst = Path.Combine(_root, "dst");
            FileSync.Copy(src, dst, FileSync.Differences(src, dst));
            Assert.Empty(FileSync.Differences(src, dst));
        }

        [Fact]
        public void Missing_source_has_no_differences_and_hash_of_missing_file_is_null()
        {
            Assert.Empty(FileSync.Differences(Path.Combine(_root, "nope"), _root));
            Assert.Null(FileSync.Hash(Path.Combine(_root, "nope.txt")));
            Assert.False(FileSync.SameContent(Path.Combine(_root, "x"), Path.Combine(_root, "y")));
        }
    }

    // ---- the runner against a fake machine and a temp folder tree ----------------------

    internal sealed class FakeExcel : IExcelRegistry
    {
        public List<string> Entries = new List<string>();
        public int Writes;
        public IReadOnlyList<string> ReadOpenEntries() => Entries.ToList();
        public void WriteOpenEntries(IReadOnlyList<string> e) { Entries = e.ToList(); Writes++; }
        public bool ExcelIs64Bit { get; set; } = true;
        public string ExcelExePath => null;
    }

    internal sealed class FakeEnv : IUserEnvironment
    {
        public readonly Dictionary<string, string> Vars = new Dictionary<string, string>();
        public string Get(string n) => Vars.TryGetValue(n, out string v) ? v : null;
        public void Set(string n, string v) { if (v == null) Vars.Remove(n); else Vars[n] = v; }
    }

    internal sealed class FakeProcesses : IProcessProbe
    {
        public bool ExcelRunning { get; set; }
        public bool HHTimingRunning { get; set; }
    }

    internal sealed class FakeShortcuts : IShortcuts
    {
        public readonly Dictionary<string, ShortcutInfo> Links = new Dictionary<string, ShortcutInfo>(StringComparer.OrdinalIgnoreCase);
        public ShortcutInfo Read(string lnk) => Links.TryGetValue(lnk, out ShortcutInfo l) ? l : null;
        public string ReadTarget(string lnk) => Read(lnk)?.Target;
        public void Write(string lnk, string target, string d)
        {
            Links[lnk] = new ShortcutInfo(target, "");
            Directory.CreateDirectory(Path.GetDirectoryName(lnk));
            File.WriteAllText(lnk, target);    // so Uninstall can find and delete it
        }
    }

    public class SetupRunnerTests : IDisposable
    {
        private readonly string _root = Path.Combine(Path.GetTempPath(), "pw-setup-" + Guid.NewGuid().ToString("N"));
        private readonly AppLayout _layout;
        private readonly FakeExcel _excel = new FakeExcel();
        private readonly FakeEnv _env = new FakeEnv();
        private readonly FakeProcesses _procs = new FakeProcesses();
        private readonly FakeShortcuts _links = new FakeShortcuts();

        public SetupRunnerTests()
        {
            _layout = new AppLayout
            {
                PayloadDir = Path.Combine(_root, "dist"),
                InstallDir = Path.Combine(_root, "programs", "Pitwall"),
                Home = Path.Combine(_root, "docs", "Pitwall"),
                HHDocumentsDir = Path.Combine(_root, "docs", "HH Timing"),
                DesktopDir = Path.Combine(_root, "desktop"),
                StartMenuDir = Path.Combine(_root, "start"),
            };
            Ship("Pitwall.exe", "exe v1");
            Ship(@"addin\Pitwall.Addin64.xll", "xll64 v1");
            Ship(@"addin\Pitwall.Addin32.xll", "xll32 v1");
            Ship(@"plugin\HHTiming.JournalPlugin.dll", "dll v1");
            Ship(@"plugin\channels.jsonc", "channels v1");
            Ship(@"workbook\Pitwall.xlsx", "workbook v1");
            Directory.CreateDirectory(_layout.HHDocumentsDir);   // HH is installed
        }

        public void Dispose() { try { Directory.Delete(_root, true); } catch { } }

        private void Ship(string rel, string text) => Write(Path.Combine(_layout.PayloadDir, rel), text);

        private static void Write(string path, string text)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            File.WriteAllText(path, text);
        }

        private Machine M => new Machine(_excel, _env, _procs, _links);

        private IReadOnlyList<StepResult> Run(bool apply = true, DateTime? now = null)
            => new SetupRunner(_layout, M, apply, now == null ? null : () => now.Value).Run();

        private static StepResult Step(IEnumerable<StepResult> rs, string name) => rs.Single(r => r.Step == name);

        [Fact]
        public void First_run_on_a_clean_pc_installs_everything()
        {
            var r = Run();

            Assert.All(r, x => Assert.Equal(StepStatus.Changed, x.Status));
            Assert.Equal("exe v1", File.ReadAllText(_layout.InstalledExe));
            Assert.Equal("xll64 v1", File.ReadAllText(_layout.InstalledXll));
            Assert.Equal(new[] { ExcelAddinList.EntryFor(_layout.InstalledXll) }, _excel.Entries);
            Assert.Equal("Major", _env.Get("DOTNET_ROLL_FORWARD"));
            Assert.Equal("dll v1", File.ReadAllText(Path.Combine(_layout.HHPluginDir, "HHTiming.JournalPlugin.dll")));
            Assert.Equal("workbook v1", File.ReadAllText(_layout.Workbook));
            Assert.Equal("workbook v1", File.ReadAllText(_layout.TemplateCopy));
            Assert.Equal(_layout.InstalledExe, _links.ReadTarget(_layout.DesktopShortcut));
            Assert.Equal(_layout.InstalledExe, _links.ReadTarget(_layout.StartMenuShortcut));
        }

        [Fact]
        public void Shortcut_left_by_the_old_launcher_is_rewritten_without_its_arguments()
        {
            // What 2026-12-05 setup left on the Desktop: our exe, but the retired PowerShell
            // launcher's arguments, so a double-click showed the usage text.
            _links.Links[_layout.DesktopShortcut] = new ShortcutInfo(_layout.InstalledExe,
                "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"Start-Pitwall.ps1\"");
            _links.Links[_layout.StartMenuShortcut] = new ShortcutInfo(_layout.InstalledExe, "");

            var r = Run().Single(x => x.Step == "Shortcuts");

            Assert.Equal(StepStatus.Changed, r.Status);
            Assert.Equal(new ShortcutInfo(_layout.InstalledExe, ""), _links.Read(_layout.DesktopShortcut));
            Assert.Equal(StepStatus.Ok, Run().Single(x => x.Step == "Shortcuts").Status);
        }

        [Fact]
        public void Second_run_changes_nothing()
        {
            Run();
            int writes = _excel.Writes;

            var r = Run();

            Assert.All(r, x => Assert.Equal(StepStatus.Ok, x.Status));
            Assert.Equal(writes, _excel.Writes);
        }

        [Fact]
        public void Check_mode_reports_changes_but_writes_nothing()
        {
            var r = Run(apply: false);

            Assert.All(r, x => Assert.Equal(StepStatus.Changed, x.Status));
            Assert.False(Directory.Exists(_layout.InstallDir));
            Assert.False(Directory.Exists(_layout.Home));
            Assert.Empty(_excel.Entries);
            Assert.Empty(_env.Vars);
            Assert.Empty(_links.Links);
        }

        [Fact]
        public void Thirty_two_bit_excel_gets_the_32_bit_addin()
        {
            _excel.ExcelIs64Bit = false;
            Run();
            Assert.Equal("xll32 v1", File.ReadAllText(_layout.InstalledXll));
        }

        [Fact]
        public void Running_from_the_install_folder_skips_the_self_copy()
        {
            var layout = new AppLayout
            {
                PayloadDir = _layout.PayloadDir, InstallDir = _layout.PayloadDir + "\\",
                Home = _layout.Home, HHDocumentsDir = _layout.HHDocumentsDir,
                DesktopDir = _layout.DesktopDir, StartMenuDir = _layout.StartMenuDir,
            };
            var r = new SetupRunner(layout, M).Run();
            Assert.Equal(StepStatus.Ok, Step(r, "App").Status);
        }

        [Fact]
        public void Plugin_update_waits_while_hh_is_running_and_touches_nothing()
        {
            _procs.HHTimingRunning = true;
            var r = Run();

            Assert.Equal(StepStatus.Warning, Step(r, "HH plugin").Status);
            Assert.False(Directory.Exists(_layout.HHPluginDir));
        }

        [Fact]
        public void Plugin_is_current_even_while_hh_is_running()
        {
            Run();
            _procs.HHTimingRunning = true;
            Assert.Equal(StepStatus.Ok, Step(Run(), "HH plugin").Status);
        }

        [Fact]
        public void Plugin_is_skipped_when_hh_is_not_installed()
        {
            Directory.Delete(_layout.HHDocumentsDir);
            var r = Run();
            Assert.Equal(StepStatus.Skipped, Step(r, "HH plugin").Status);
            Assert.False(Directory.Exists(_layout.HHPluginDir));
        }

        [Fact]
        public void Locked_addin_is_a_warning_and_the_old_one_stays()
        {
            Run();
            Ship(@"addin\Pitwall.Addin64.xll", "xll64 v2");
            using (new FileStream(_layout.InstalledXll, FileMode.Open, FileAccess.Read, FileShare.None))   // Excel has it loaded
            {
                var r = Run();
                Assert.Equal(StepStatus.Warning, Step(r, "Excel add-in").Status);
            }
            Assert.Equal("xll64 v1", File.ReadAllText(_layout.InstalledXll));
            Assert.Equal(StepStatus.Changed, Step(Run(), "Excel add-in").Status);   // Excel closed: updates
            Assert.Equal("xll64 v2", File.ReadAllText(_layout.InstalledXll));
        }

        [Fact]
        public void Stale_registration_is_repaired_and_other_addins_kept()
        {
            _excel.Entries = new List<string> { "/R \"C:\\old\\Pitwall.Addin-packed.xll\"", "/R \"solver.xlam\"" };
            Run();
            Assert.Equal(new[] { "/R \"solver.xlam\"", ExcelAddinList.EntryFor(_layout.InstalledXll) }, _excel.Entries);
        }

        [Fact]
        public void Strategists_edits_survive_relaunches()
        {
            Run();
            Write(_layout.Workbook, "workbook v1 + his notes");

            var r = Run();

            Assert.Equal(StepStatus.Ok, Step(r, "Workbook").Status);
            Assert.Equal("workbook v1 + his notes", File.ReadAllText(_layout.Workbook));
        }

        [Fact]
        public void New_workbook_version_archives_his_copy_first()
        {
            Run();
            Write(_layout.Workbook, "workbook v1 + his notes");
            Ship(@"workbook\Pitwall.xlsx", "workbook v2");

            var r = Run(now: new DateTime(2026, 12, 3, 14, 5, 9));

            Assert.Equal(StepStatus.Changed, Step(r, "Workbook").Status);
            Assert.Equal("workbook v2", File.ReadAllText(_layout.Workbook));
            Assert.Equal("workbook v1 + his notes",
                         File.ReadAllText(Path.Combine(_layout.ArchiveDir, "Pitwall_20261203_140509.xlsx")));
            Assert.Equal(StepStatus.Ok, Step(Run(), "Workbook").Status);   // and it settles
        }

        [Fact]
        public void Open_workbook_blocks_the_upgrade_with_a_warning()
        {
            Run();
            Ship(@"workbook\Pitwall.xlsx", "workbook v2");
            using (new FileStream(_layout.Workbook, FileMode.Open, FileAccess.ReadWrite, FileShare.Read))
            {
                Assert.Equal(StepStatus.Warning, Step(Run(), "Workbook").Status);
            }
            Assert.Equal("workbook v1", File.ReadAllText(_layout.Workbook));
        }

        [Fact]
        public void Workbook_locked_against_reading_is_a_warning()
        {
            Run();
            using (new FileStream(_layout.Workbook, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                Assert.Equal(StepStatus.Warning, Step(Run(), "Workbook").Status);
        }

        [Fact]
        public void Missing_payload_with_nothing_installed_fails()
        {
            File.Delete(Path.Combine(_layout.PayloadDir, "addin", "Pitwall.Addin64.xll"));
            File.Delete(Path.Combine(_layout.PayloadDir, "workbook", "Pitwall.xlsx"));
            var r = Run();
            Assert.Equal(StepStatus.Failed, Step(r, "Excel add-in").Status);
            Assert.Equal(StepStatus.Failed, Step(r, "Workbook").Status);
        }

        [Fact]
        public void Uninstall_removes_machine_settings_but_keeps_files()
        {
            _excel.Entries = new List<string> { "/R \"solver.xlam\"" };
            Run();

            var r = new SetupRunner(_layout, M).Uninstall();

            Assert.All(r, x => Assert.Equal(StepStatus.Changed, x.Status));
            Assert.Equal(new[] { "/R \"solver.xlam\"" }, _excel.Entries);
            Assert.Null(_env.Get("DOTNET_ROLL_FORWARD"));
            Assert.False(File.Exists(_layout.DesktopShortcut));
            Assert.True(File.Exists(_layout.Workbook));
            Assert.All(new SetupRunner(_layout, M).Uninstall(), x => Assert.Equal(StepStatus.Ok, x.Status));
        }
    }
}
