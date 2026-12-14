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
        // A link exists only while its file does, so deleting the file (as the user or
        // setup would) removes it.
        public ShortcutInfo Read(string lnk) => File.Exists(lnk) && Links.TryGetValue(lnk, out ShortcutInfo l) ? l : null;
        public string ReadTarget(string lnk) => Read(lnk)?.Target;
        public void Write(string lnk, string target, string d) => Put(lnk, new ShortcutInfo(target, ""));
        public void Put(string lnk, ShortcutInfo info)
        {
            Links[lnk] = info;
            Directory.CreateDirectory(Path.GetDirectoryName(lnk));
            File.WriteAllText(lnk, info.Target);
        }
    }

    internal sealed class FakeApps : IAppsList
    {
        public AppsEntry Entry;
        public AppsEntry Read() => Entry;
        public void Write(AppsEntry e) => Entry = e;
        public void Delete() => Entry = null;
    }

    internal sealed class FakeRuntimes : IRuntimeProbe
    {
        public int X64 = 8, X86 = 0;
        public int NetCoreMajor(bool x64) => x64 ? X64 : X86;
    }

    public class SetupRunnerTests : IDisposable
    {
        private readonly string _root = Path.Combine(Path.GetTempPath(), "pw-setup-" + Guid.NewGuid().ToString("N"));
        private readonly AppLayout _layout;
        private readonly FakeExcel _excel = new FakeExcel();
        private readonly FakeEnv _env = new FakeEnv();
        private readonly FakeProcesses _procs = new FakeProcesses();
        private readonly FakeShortcuts _links = new FakeShortcuts();
        private readonly FakeApps _apps = new FakeApps();
        private readonly FakeRuntimes _runtimes = new FakeRuntimes();

        public SetupRunnerTests()
        {
            _layout = new AppLayout
            {
                PayloadDir = Path.Combine(_root, "dist"),
                InstallDir = Path.Combine(_root, "programs", "Pitwall"),
                Home = Path.Combine(_root, "appdata", "Pitwall"),
                LegacyHome = Path.Combine(_root, "docs", "Pitwall"),
                HHDocumentsDir = Path.Combine(_root, "docs", "HH Timing"),
                HHLocalDir = Path.Combine(_root, "appdata", "HH Timing"),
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
            // ...with one project, its championships as HH creates them (telemetry option absent)
            Write(Path.Combine(_layout.HHLocalDir, "MRU_Projects.txt"), Path.Combine(HHProject, "Race.hhproj") + "\r\n");
            Write(Path.Combine(HHProject, "Race.hhproj"), "<project/>");
            Write(Cha("North America Alkamel V2"), ChaXml("6a6fe3d0-99d4-4d62-b15a-eb8a2fe4c614"));
            Write(Cha("IMSA"), ChaXml("d6b3fa57-8ec8-4e80-9599-0ecb00e24ce7"));
            Write(Cha("IWSC Alkamel V2 Cloud"), ChaXml("6a6fe3d0-99d4-4d62-b15a-eb8a2fe4c614"));
        }

        private string HHProject => Path.Combine(_root, "hh", "Projects", "Race");
        private string Cha(string name) => Path.Combine(HHProject, "Championship Configuration", name + ".cha");

        /// <summary>A championship file the way HH writes one (trimmed), with an empty options list.</summary>
        internal static string ChaXml(string protocol, string options = "") =>
            "\uFEFF<?xml version=\"1.0\" encoding=\"utf-8\"?>\r\n<ChampionshipProjectItem>\r\n"
            + $"  <ConnectionProtocolID>{protocol}</ConnectionProtocolID>\r\n"
            + "  <ConnectionSettings>\r\n    <ConnectionSetting>\r\n      <Key>Host</Key>\r\n"
            + "      <Value>us.datapublisher.alkamelcloud.com</Value>\r\n    </ConnectionSetting>\r\n  </ConnectionSettings>\r\n"
            + "  <ChampionshipPoints />\r\n  <CustomOptionsDictionary>\r\n" + options
            + "  </CustomOptionsDictionary>\r\n</ChampionshipProjectItem>";

        public void Dispose() { try { Directory.Delete(_root, true); } catch { } }

        private void Ship(string rel, string text) => Write(Path.Combine(_layout.PayloadDir, rel), text);

        private static void Write(string path, string text)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            File.WriteAllText(path, text);
        }

        private Machine M => new Machine(_excel, _env, _procs, _links, _apps, _runtimes);

        private IReadOnlyList<StepResult> Run(bool apply = true, DateTime? now = null, AppSettings choices = null)
            => new SetupRunner(_layout, M, apply, now == null ? null : () => now.Value, choices, "1.2.3").Run();

        private static StepResult Step(IEnumerable<StepResult> rs, string name) => rs.Single(r => r.Step == name);

        [Fact]
        public void First_run_on_a_clean_pc_installs_everything()
        {
            var r = Run();

            Assert.All(r.Where(x => x.Step is not ("Data folder" or ".NET setting" or ".NET runtime")),
                       x => Assert.Equal(StepStatus.Changed, x.Status));
            Assert.Equal("exe v1", File.ReadAllText(_layout.InstalledExe));
            Assert.Equal("xll64 v1", File.ReadAllText(_layout.InstalledXll));
            Assert.Equal(new[] { ExcelAddinList.EntryFor(_layout.InstalledXll) }, _excel.Entries);
            Assert.Null(_env.Get("DOTNET_ROLL_FORWARD"));   // the add-in picks its own runtime now
            Assert.Equal($"\"{_layout.InstalledExe}\" --uninstall", _apps.Entry.UninstallCommand);
            Assert.Equal("1.2.3", _apps.Entry.Version);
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
            _links.Put(_layout.DesktopShortcut, new ShortcutInfo(_layout.InstalledExe,
                "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"Start-Pitwall.ps1\""));
            _links.Put(_layout.StartMenuShortcut, new ShortcutInfo(_layout.InstalledExe, ""));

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

            Assert.All(r.Where(x => x.Step is not ("Data folder" or ".NET setting" or ".NET runtime")),
                       x => Assert.Equal(StepStatus.Changed, x.Status));
            Assert.False(Directory.Exists(_layout.InstallDir));
            Assert.False(Directory.Exists(_layout.Home));
            Assert.Empty(_excel.Entries);
            Assert.Empty(_env.Vars);
            Assert.Empty(_links.Links);
            Assert.Null(_apps.Entry);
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
                Home = _layout.Home, HHDocumentsDir = _layout.HHDocumentsDir, HHLocalDir = _layout.HHLocalDir,
                DesktopDir = _layout.DesktopDir, StartMenuDir = _layout.StartMenuDir,
            };
            var r = new SetupRunner(layout, M).Run();
            Assert.Equal(StepStatus.Ok, Step(r, "App").Status);
        }

        [Fact]
        public void First_plugin_install_while_hh_is_running_tells_him_to_restart_hh()
        {
            _procs.HHTimingRunning = true;
            var r = Run();

            Assert.Equal(StepStatus.Warning, Step(r, "HH plugin").Status);
            Assert.Equal(WaitsFor.HHTiming, Step(r, "HH plugin").Waits);
            Assert.False(Directory.Exists(_layout.HHPluginDir));
        }

        [Fact]
        public void Plugin_update_while_hh_is_running_waits_quietly_then_installs_itself()
        {
            Run();
            Ship(@"plugin\HHTiming.JournalPlugin.dll", "dll v2");
            _procs.HHTimingRunning = true;

            var r = Run();
            Assert.Equal(StepStatus.Pending, Step(r, "HH plugin").Status);
            Assert.DoesNotContain(r, x => x.NeedsAttention);   // no popup: the old plugin keeps recording
            Assert.True(PendingUpdates.Any(r));
            Assert.False(PendingUpdates.ReadyToApply(r, _procs));
            Assert.Equal("dll v1", File.ReadAllText(Path.Combine(_layout.HHPluginDir, "HHTiming.JournalPlugin.dll")));

            _procs.HHTimingRunning = false;                 // HH closes
            Assert.True(PendingUpdates.ReadyToApply(r, _procs));
            var after = Run();
            Assert.Equal(StepStatus.Changed, Step(after, "HH plugin").Status);
            Assert.False(PendingUpdates.Any(after));
            Assert.Equal("dll v2", File.ReadAllText(Path.Combine(_layout.HHPluginDir, "HHTiming.JournalPlugin.dll")));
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
        public void Locked_addin_waits_for_excel_and_the_old_one_stays()
        {
            Run();
            Ship(@"addin\Pitwall.Addin64.xll", "xll64 v2");
            using (new FileStream(_layout.InstalledXll, FileMode.Open, FileAccess.Read, FileShare.None))   // Excel has it loaded
            {
                _procs.ExcelRunning = true;
                var r = Run();
                Assert.Equal(StepStatus.Pending, Step(r, "Excel add-in").Status);
                Assert.DoesNotContain(r, x => x.NeedsAttention);
                Assert.False(PendingUpdates.ReadyToApply(r, _procs));
                _procs.ExcelRunning = false;
                Assert.True(PendingUpdates.ReadyToApply(r, _procs));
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

        /// <summary>A build inside a repo checkout (repo\dist\Pitwall), as on a developer PC.</summary>
        private AppLayout RepoBuild(string repoWorkbook)
        {
            string payload = Path.Combine(_root, "repo", "dist", "Pitwall");
            foreach (string f in Directory.GetFiles(_layout.PayloadDir, "*", SearchOption.AllDirectories))
                Write(Path.Combine(payload, Path.GetRelativePath(_layout.PayloadDir, f)), File.ReadAllText(f));
            Write(Path.Combine(_root, "repo", "src", "workbook", "Pitwall.xlsx"), repoWorkbook);
            return Layout(payload);
        }

        private AppLayout Layout(string payload) => new AppLayout
        {
            PayloadDir = payload,
            InstallDir = _layout.InstallDir,
            Home = _layout.Home,
            LegacyHome = _layout.LegacyHome,
            HHDocumentsDir = _layout.HHDocumentsDir,
            HHLocalDir = _layout.HHLocalDir,
            DesktopDir = _layout.DesktopDir,
            StartMenuDir = _layout.StartMenuDir,
        };

        private IReadOnlyList<StepResult> RunFrom(AppLayout layout, DateTime? now = null)
            => new SetupRunner(layout, M, true, now == null ? null : () => now.Value, null, "1.2.3").Run();

        [Fact]
        public void A_repo_build_makes_the_shortcut_follow_the_repos_workbook()
        {
            AppLayout dev = RepoBuild("workbook from the repo");
            RunFrom(dev);
            Assert.Equal("workbook from the repo", File.ReadAllText(_layout.Workbook));

            // The shortcut runs the installed exe, whose payload still holds the build's workbook.
            AppLayout installed = Layout(_layout.InstallDir);
            Write(Path.Combine(_root, "repo", "src", "workbook", "Pitwall.xlsx"), "workbook regenerated");
            var r = RunFrom(installed, new DateTime(2026, 12, 13, 23, 30, 0));

            Assert.Equal(StepStatus.Changed, Step(r, "Workbook").Status);
            Assert.Equal("workbook regenerated", File.ReadAllText(_layout.Workbook));
            Assert.Equal("workbook from the repo",
                         File.ReadAllText(Path.Combine(_layout.ArchiveDir, "Pitwall_20261213_233000.xlsx")));
            Assert.Equal(StepStatus.Ok, Step(RunFrom(installed), "Workbook").Status);   // and it settles
        }

        [Fact]
        public void A_build_outside_a_repo_installs_its_own_workbook()
        {
            Run();
            Assert.Null(_layout.RepoWorkbook);
            Assert.False(File.Exists(_layout.WorkbookSourceFile));
            Assert.Equal("workbook v1", File.ReadAllText(_layout.Workbook));
        }

        [Fact]
        public void A_recorded_repo_that_is_gone_falls_back_to_the_build()
        {
            RunFrom(RepoBuild("workbook from the repo"));
            Directory.Delete(Path.Combine(_root, "repo"), true);

            RunFrom(Layout(_layout.InstallDir));

            Assert.Equal("workbook v1", File.ReadAllText(_layout.Workbook));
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
        public void Open_workbook_holds_the_upgrade_until_it_is_closed()
        {
            Run();
            Ship(@"workbook\Pitwall.xlsx", "workbook v2");
            using (new FileStream(_layout.Workbook, FileMode.Open, FileAccess.ReadWrite, FileShare.Read))
            {
                var r = Run();
                Assert.Equal(StepStatus.Warning, Step(r, "Workbook").Status);   // he's looking at the old one
                Assert.Equal(WaitsFor.Excel, Step(r, "Workbook").Waits);
                _procs.ExcelRunning = true;                                     // other workbooks open
                Assert.False(PendingUpdates.ReadyToApply(r, _procs));
                Assert.True(PendingUpdates.ReadyToApply(r, _procs, retryDue: true));
            }
            Assert.Equal("workbook v1", File.ReadAllText(_layout.Workbook));
            Assert.Equal(StepStatus.Changed, Step(Run(), "Workbook").Status);   // the retry after he closes it
            Assert.Equal("workbook v2", File.ReadAllText(_layout.Workbook));
        }

        [Fact]
        public void Workbook_locked_against_reading_is_checked_again_later_without_a_popup()
        {
            Run();
            using (new FileStream(_layout.Workbook, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                var r = Step(Run(), "Workbook");
                Assert.Equal(StepStatus.Pending, r.Status);
                Assert.False(r.NeedsAttention);
            }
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

            Assert.All(r.Where(x => x.Step != ".NET setting"), x => Assert.Equal(StepStatus.Changed, x.Status));
            Assert.Equal(new[] { "/R \"solver.xlam\"" }, _excel.Entries);
            Assert.False(File.Exists(_layout.DesktopShortcut));
            Assert.False(Directory.Exists(_layout.HHPluginDir));
            Assert.Null(_apps.Entry);
            Assert.True(File.Exists(_layout.Workbook));
            Assert.All(new SetupRunner(_layout, M).Uninstall(), x => Assert.Equal(StepStatus.Ok, x.Status));
        }

        [Fact]
        public void Uninstall_leaves_the_plugin_while_hh_is_running()
        {
            Run();
            _procs.HHTimingRunning = true;
            var r = new SetupRunner(_layout, M).Uninstall();
            Assert.Equal(StepStatus.Warning, Step(r, "HH plugin").Status);
            Assert.True(Directory.Exists(_layout.HHPluginDir));
        }

        // ---- HH's "Enable Telemetry Reading" championship option -----------------------

        [Fact]
        public void Telemetry_option_is_added_to_the_imsa_championships_only()
        {
            var r = Run();

            Assert.Equal(StepStatus.Changed, Step(r, "HH telemetry").Status);
            foreach (string name in new[] { "North America Alkamel V2", "IMSA" })
            {
                var doc = System.Xml.Linq.XDocument.Load(Cha(name));
                Assert.True(HHTelemetryOption.IsEnabled(doc));
                // filed under the championship's own protocol, as HH does when you add it by hand
                string protocol = doc.Root.Element("ConnectionProtocolID").Value;
                Assert.Equal(protocol, (string)doc.Root.Element("CustomOptionsDictionary").Element("CustomOption").Attribute("ID"));
                Assert.Equal("us.datapublisher.alkamelcloud.com", doc.Root.Element("ConnectionSettings").Element("ConnectionSetting").Element("Value").Value);
                Assert.True(File.Exists(Cha(name) + ".pitwall-backup"));
            }
            Assert.False(HHTelemetryOption.IsEnabled(System.Xml.Linq.XDocument.Load(Cha("IWSC Alkamel V2 Cloud"))));
            Assert.Equal(StepStatus.Ok, Step(Run(), "HH telemetry").Status);
        }

        /// <summary>The North America Alkamel V2 championship exactly as HH 0.9.82 saved it before
        /// and after the option was added by hand in HH (2026-12-13). Pitwall's edit must
        /// produce the same file, byte for byte, so HH reads it like its own.</summary>
        private const string HHNorthAmericaBefore = """
<?xml version="1.0" encoding="utf-8"?>
<ChampionshipProjectItem>
  <ConnectionProtocolID>6a6fe3d0-99d4-4d62-b15a-eb8a2fe4c614</ConnectionProtocolID>
  <FuelAndTyresInParallel>False</FuelAndTyresInParallel>
  <ChampionshipFilterEnabled>False</ChampionshipFilterEnabled>
  <ConnectionOptions>
    <ConnectionOption>
      <Key>Username</Key>
      <Value></Value>
    </ConnectionOption>
    <ConnectionOption>
      <Key>Password</Key>
      <Value></Value>
    </ConnectionOption>
    <ConnectionOption>
      <Key>GPS</Key>
      <Value>rgps</Value>
    </ConnectionOption>
    <ConnectionOption>
      <Key>Record GPS</Key>
      <Value>false</Value>
    </ConnectionOption>
    <ConnectionOption>
      <Key>Read History</Key>
      <Value>false</Value>
    </ConnectionOption>
  </ConnectionOptions>
  <ConnectionSettings>
    <ConnectionSetting>
      <Key>Host</Key>
      <Value>us.datapublisher.alkamelcloud.com</Value>
    </ConnectionSetting>
    <ConnectionSetting>
      <Key>Port</Key>
      <Value>11001</Value>
    </ConnectionSetting>
  </ConnectionSettings>
  <ChampionshipFilterAllowStrings>
    <ChampionshipFilterAllowString>
      <Value></Value>
    </ChampionshipFilterAllowString>
  </ChampionshipFilterAllowStrings>
  <ChampionshipFilterBlockStrings>
    <ChampionshipFilterBlockString>
      <Value></Value>
    </ChampionshipFilterBlockString>
  </ChampionshipFilterBlockStrings>
  <ChampionshipPoints />
  <CustomOptionsDictionary>
  </CustomOptionsDictionary>
</ChampionshipProjectItem>
""";

        private const string HHNorthAmericaAfterHandEdit = """
<?xml version="1.0" encoding="utf-8"?>
<ChampionshipProjectItem>
  <ConnectionProtocolID>6a6fe3d0-99d4-4d62-b15a-eb8a2fe4c614</ConnectionProtocolID>
  <FuelAndTyresInParallel>False</FuelAndTyresInParallel>
  <ChampionshipFilterEnabled>False</ChampionshipFilterEnabled>
  <ConnectionOptions>
    <ConnectionOption>
      <Key>Username</Key>
      <Value></Value>
    </ConnectionOption>
    <ConnectionOption>
      <Key>Password</Key>
      <Value></Value>
    </ConnectionOption>
    <ConnectionOption>
      <Key>GPS</Key>
      <Value>rgps</Value>
    </ConnectionOption>
    <ConnectionOption>
      <Key>Record GPS</Key>
      <Value>false</Value>
    </ConnectionOption>
    <ConnectionOption>
      <Key>Read History</Key>
      <Value>false</Value>
    </ConnectionOption>
  </ConnectionOptions>
  <ConnectionSettings>
    <ConnectionSetting>
      <Key>Host</Key>
      <Value>us.datapublisher.alkamelcloud.com</Value>
    </ConnectionSetting>
    <ConnectionSetting>
      <Key>Port</Key>
      <Value>11001</Value>
    </ConnectionSetting>
  </ConnectionSettings>
  <ChampionshipFilterAllowStrings>
    <ChampionshipFilterAllowString>
      <Value></Value>
    </ChampionshipFilterAllowString>
  </ChampionshipFilterAllowStrings>
  <ChampionshipFilterBlockStrings>
    <ChampionshipFilterBlockString>
      <Value></Value>
    </ChampionshipFilterBlockString>
  </ChampionshipFilterBlockStrings>
  <ChampionshipPoints />
  <CustomOptionsDictionary>
    <CustomOption ID="6a6fe3d0-99d4-4d62-b15a-eb8a2fe4c614">
      <CustomOptionValue>
        <Key>Enable Telemetry Reading</Key>
        <Value>true</Value>
      </CustomOptionValue>
    </CustomOption>
  </CustomOptionsDictionary>
</ChampionshipProjectItem>
""";

        [Fact]
        public void Telemetry_option_is_written_exactly_as_hh_writes_it()
        {
            string cha = Cha("North America Alkamel V2");
            File.WriteAllText(cha, HHNorthAmericaBefore.ReplaceLineEndings("\r\n"), new System.Text.UTF8Encoding(true));

            HHTelemetryOption.Enable(cha);

            byte[] want = new System.Text.UTF8Encoding(true).GetPreamble()
                .Concat(System.Text.Encoding.UTF8.GetBytes(HHNorthAmericaAfterHandEdit.ReplaceLineEndings("\r\n"))).ToArray();
            Assert.Equal(System.Text.Encoding.UTF8.GetString(want), System.Text.Encoding.UTF8.GetString(File.ReadAllBytes(cha)));
        }

        [Fact]
        public void Telemetry_option_switched_off_is_switched_on_without_duplicating_it()
        {
            Write(Cha("IMSA"), ChaXml("d6b3fa57-8ec8-4e80-9599-0ecb00e24ce7",
                "    <CustomOption ID=\"d6b3fa57-8ec8-4e80-9599-0ecb00e24ce7\">\r\n      <CustomOptionValue>\r\n"
                + "        <Key>Enable Telemetry Reading</Key>\r\n        <Value>false</Value>\r\n"
                + "      </CustomOptionValue>\r\n    </CustomOption>\r\n"));
            Run();
            var doc = System.Xml.Linq.XDocument.Load(Cha("IMSA"));
            Assert.True(HHTelemetryOption.IsEnabled(doc));
            Assert.Single(doc.Descendants("CustomOptionValue"));
        }

        [Fact]
        public void Telemetry_option_waits_while_hh_is_running()
        {
            string before = File.ReadAllText(Cha("North America Alkamel V2"));
            _procs.HHTimingRunning = true;

            Assert.Equal(StepStatus.Warning, Step(Run(), "HH telemetry").Status);
            Assert.Equal(before, File.ReadAllText(Cha("North America Alkamel V2")));
        }

        [Fact]
        public void No_hh_project_yet_skips_the_telemetry_option()
        {
            File.Delete(Path.Combine(_layout.HHLocalDir, "MRU_Projects.txt"));
            Assert.Equal(StepStatus.Skipped, Step(Run(), "HH telemetry").Status);
        }

        // ---- the old user-wide .NET setting ---------------------------------------------

        [Fact]
        public void Old_roll_forward_variable_is_removed()
        {
            _env.Set("DOTNET_ROLL_FORWARD", "Major");
            Assert.Equal(StepStatus.Changed, Step(Run(), ".NET setting").Status);
            Assert.Null(_env.Get("DOTNET_ROLL_FORWARD"));
        }

        [Fact]
        public void Someone_elses_roll_forward_value_is_left_alone()
        {
            _env.Set("DOTNET_ROLL_FORWARD", "LatestMajor");
            Assert.Equal(StepStatus.Ok, Step(Run(), ".NET setting").Status);
            Assert.Equal("LatestMajor", _env.Get("DOTNET_ROLL_FORWARD"));
        }

        // ---- .NET runtime for the add-in ---------------------------------------------------

        [Theory]
        [InlineData(true, 10, 0, StepStatus.Ok)]
        [InlineData(true, 6, 0, StepStatus.Failed)]     // only the old .NET 6: the add-in can't load
        [InlineData(false, 10, 0, StepStatus.Failed)]   // 32-bit Excel needs the x86 runtime
        [InlineData(false, 10, 8, StepStatus.Ok)]
        public void Runtime_must_match_excels_bitness(bool excel64, int x64, int x86, StepStatus expected)
        {
            _excel.ExcelIs64Bit = excel64;
            _runtimes.X64 = x64; _runtimes.X86 = x86;
            Assert.Equal(expected, Step(Run(), ".NET runtime").Status);
        }

        // ---- shortcuts like any installed app --------------------------------------------

        [Fact]
        public void Shortcut_the_user_deleted_is_not_brought_back()
        {
            Run();
            File.Delete(_layout.DesktopShortcut);

            var r = Run();

            Assert.Equal(StepStatus.Ok, Step(r, "Shortcuts").Status);
            Assert.False(File.Exists(_layout.DesktopShortcut));
            Assert.True(File.Exists(_layout.StartMenuShortcut));
        }

        [Fact]
        public void Install_choices_are_honoured_and_remembered()
        {
            Run(choices: new AppSettings(DesktopShortcut: false, StartMenuShortcut: true));

            Assert.False(File.Exists(_layout.DesktopShortcut));
            Assert.True(File.Exists(_layout.StartMenuShortcut));
            Assert.Equal(new AppSettings(false, true), AppSettings.Load(_layout.SettingsFile));
            Assert.Equal(StepStatus.Ok, Step(Run(), "Shortcuts").Status);   // a later launch keeps them

            Run(choices: new AppSettings(true, false));                       // setup again, flipped
            Assert.True(File.Exists(_layout.DesktopShortcut));
            Assert.False(File.Exists(_layout.StartMenuShortcut));
        }

        // ---- moving an old Documents\Pitwall into AppData ------------------------------

        private string Legacy(string rel) => Path.Combine(_layout.LegacyHome, rel);

        [Fact]
        public void Old_documents_folder_moves_into_appdata_with_his_edits()
        {
            Write(Legacy("Pitwall.xlsx"), "workbook v1 + his notes");
            Write(Legacy(@"Template\Pitwall.xlsx"), "workbook v1");
            Write(Legacy(@"Journals\2026-12-03_110624\journal.csv"), "seq,ts_utc,source,car,channel,value");
            Write(Legacy(@"Journals\current.txt"), @"C:\old\journal.csv");
            Write(Legacy(@"Archive\Pitwall_20261202.xlsx"), "older");
            Write(Legacy(@"Addin\Pitwall.Addin.xll"), "old xll");
            Write(Legacy("launcher.log"), "log");

            var r = Run();

            Assert.Equal(StepStatus.Changed, Step(r, "Data folder").Status);
            Assert.Equal(StepStatus.Ok, Step(r, "Workbook").Status);          // his copy kept, not replaced
            Assert.Equal("workbook v1 + his notes", File.ReadAllText(_layout.Workbook));
            Assert.True(File.Exists(Path.Combine(_layout.JournalsDir, "2026-12-03_110624", "journal.csv")));
            Assert.False(File.Exists(Path.Combine(_layout.JournalsDir, "current.txt")));
            Assert.True(File.Exists(Path.Combine(_layout.ArchiveDir, "Pitwall_20261202.xlsx")));
            Assert.False(Directory.Exists(_layout.LegacyHome));                // nothing left behind
            Assert.Equal(StepStatus.Ok, Step(Run(), "Data folder").Status);
        }

        [Fact]
        public void Open_workbook_in_documents_waits_and_no_fresh_copy_takes_its_place()
        {
            Write(Legacy("Pitwall.xlsx"), "his workbook");
            Write(Legacy(@"Template\Pitwall.xlsx"), "workbook v1");
            using (new FileStream(Legacy("Pitwall.xlsx"), FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                var r = Run();
                Assert.Equal(StepStatus.Warning, Step(r, "Data folder").Status);
                Assert.Equal(StepStatus.Warning, Step(r, "Workbook").Status);
                Assert.False(File.Exists(_layout.Workbook));
            }
            Run();   // Excel closed
            Assert.Equal("his workbook", File.ReadAllText(_layout.Workbook));
        }

        [Fact]
        public void A_fresh_workbook_already_in_appdata_is_archived_not_lost()
        {
            Run();                                                             // new build installed first
            Write(Legacy("Pitwall.xlsx"), "his workbook");                     // then his old folder shows up

            Run(now: new DateTime(2026, 12, 13, 20, 0, 0));

            Assert.Equal("his workbook", File.ReadAllText(_layout.Workbook));
            Assert.Equal("workbook v1", File.ReadAllText(
                Path.Combine(_layout.ArchiveDir, "Pitwall_20261213_200000_before_move.xlsx")));
        }
    }
}
