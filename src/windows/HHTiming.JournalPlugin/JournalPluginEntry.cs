using System;
using System.Collections.Generic;
using System.IO;

using HHDev.ProjectFramework.Definitions;
using HHTiming.Core.Definitions.UIUpdate.Interfaces;
using HHTiming.DAL;                      // IHHTimingContext (HHTimingContextFactory)
using HHTiming.Desktop.Definitions.PlugInFramework;
using Pitwall.Bridge;                    // BridgePaths (shared with the add-in)

namespace HHTiming.JournalPlugin
{
    /// <summary>
    /// Plugin entry point. HH Timing finds this class because it implements
    /// IHHTimingPlugin and is named in PluginInfo.json (EntryDll).
    ///
    /// It does exactly one thing: hand HH a single HEADLESS background control
    /// (JournalWriter) that receives every live message and appends it to the race
    /// journal. We add no worksheets, no ribbon, no importers - every other member
    /// returns null/empty on purpose. Nothing here has a UI, so nothing here can be
    /// closed by the operator or fail to paint.
    /// </summary>
    public class JournalPluginEntry : IHHTimingPlugin
    {
        private readonly JournalWriter _writer;

        public JournalPluginEntry()
        {
            // Invariant 3: the plugin never throws into HH. If anything here fails
            // (missing channels.json, no disk permission), we swallow it, log to a
            // known path, and stay loaded-but-inert: _writer is null, so HH gets no
            // background control and every other member no-ops. HH keeps running.
            try
            {
                // HH constructs this plugin once when it LOADS it and reuses it across
                // every session in that HH instance (confirmed at the rig - it does NOT
                // rebuild per session). So the writer rolls a fresh journal itself when a
                // new race loads; we hand it OpenNewSession as the factory for that, and
                // use it here to open the first session too. Each call makes a new
                // timestamped folder and repoints current.txt for the add-in to follow.
                ChannelMap map = LoadChannelMap();
                JournalAppender appender = OpenNewSession();
                _writer = new JournalWriter(appender, map, OpenNewSession);

                // Bound the journals folder: compress/prune/cap PRIOR runs in the
                // background. Started after the live session exists so it is correctly
                // excluded; best-effort, never blocks HH or this constructor.
                JournalHousekeeping.RunInBackground(appender.JournalPath);
            }
            catch (Exception ex)
            {
                LogInitFailure(ex);
            }
        }

        /// <summary>
        /// Open a fresh journal: a new (guaranteed-unique) timestamped folder with its
        /// journal.csv, then repoint current.txt at it. Used for the first session and as
        /// the writer's session-roll factory, so a new race always lands in a clean file
        /// the add-in picks up via the pointer.
        /// </summary>
        private static JournalAppender OpenNewSession()
        {
            string sessionFolder = UniqueSessionFolder();
            // Creates the folder + journal.csv (with header) BEFORE we move the pointer,
            // so current.txt never names a file that does not exist yet.
            var appender = new JournalAppender(sessionFolder);
            WriteCurrentPointer(sessionFolder);
            return appender;
        }

        // BridgePaths.NewSessionFolder() is timestamped to the second. On the rare chance
        // two rolls land in the same second, append a suffix so a new race can never reopen
        // the previous folder and merge into its journal (which would re-introduce the
        // stale-carryover bug the roll exists to prevent).
        private static string UniqueSessionFolder()
        {
            string baseFolder = BridgePaths.NewSessionFolder();
            string folder = baseFolder;
            for (int n = 1; Directory.Exists(folder); n++) folder = baseFolder + "_" + n;
            return folder;
        }

        // channels.jsonc ships next to THIS plugin DLL. We must locate it via the plugin
        // assembly's own folder - NOT AppContext.BaseDirectory, which when HH hosts the DLL
        // points at HH's install dir, not our plugin folder. (That was the first real-rig
        // load failure: FileNotFound in C:\Program Files\...\HH Timing.)
        private static ChannelMap LoadChannelMap()
        {
            string pluginDir = Path.GetDirectoryName(typeof(JournalPluginEntry).Assembly.Location);
            if (string.IsNullOrEmpty(pluginDir)) pluginDir = AppContext.BaseDirectory;
            return ChannelMap.Load(Path.Combine(pluginDir, "channels.jsonc"));
        }

        /// <summary>Best-effort record of a startup failure; never throws.</summary>
        private static void LogInitFailure(Exception ex)
        {
            try
            {
                Directory.CreateDirectory(BridgePaths.Home);
                File.AppendAllText(Path.Combine(BridgePaths.Home, "plugin-init-error.log"),
                    DateTime.UtcNow.ToString("o") + " " + ex + "\r\n");
            }
            catch { /* nothing safe left to do */ }
        }

        private static void WriteCurrentPointer(string sessionFolder)
        {
            try
            {
                Directory.CreateDirectory(BridgePaths.JournalRoot);
                File.WriteAllText(BridgePaths.CurrentPointer,
                    Path.Combine(sessionFolder, "journal.csv"));
            }
            catch { /* best-effort; the add-in also falls back to the newest folder */ }
        }

        // ---- The one member that matters -------------------------------------
        // If construction failed, _writer is null: hand HH an empty list so it has
        // no control to call, rather than a broken one.
        public List<IUIUpdateControl> GetAllBackgroundUIUpdateControls()
            => _writer != null
                ? new List<IUIUpdateControl> { _writer }
                : new List<IUIUpdateControl>();

        // The writer owns the live appender (it swaps on each session roll), so it does
        // the final flush - the entry no longer holds the current one.
        public void SoftwareClosing() => _writer?.Shutdown();

        // ---- Identity --------------------------------------------------------
        public string Name => "Journal Bridge";
        public Guid PluginID => Guid.Parse("{8F2C9A10-7E44-4E2B-9D6C-1A2B3C4D5E6F}");
        public bool LoadSuccessful => _writer != null;

        // ---- Everything below is part of IHHTimingPlugin but unused by us -----
        public Func<IHHTimingContext> HHTimingContextFactory { set { } }
        public Func<string, IProjectObject> OpenProjectObject { set { } }
        public IOptionsObject Options => null;

#pragma warning disable 0067 // declared by the interface, intentionally never raised
        public event EventHandler<CreateNewProjectObjectEventArgs> AddNewProjectItem;
        public event EventHandler<NewWorksheetEventArgs> AddNewWorksheet;
#pragma warning restore 0067

        public List<Type> GetDataImporters() => null;
        public List<MessageParserDefinition> GetMessageParsers() => null;
        public IProjectObjectManager GetProjectObjectManager() => null;
        public List<HHRibbonTab> GetRibbonTabs() => null;
        public IWorksheetControlManager GetWorksheetControlManager() => null;
        public List<LapNumericTagItemDefinition> LapNumericTagsDefinitions => null;
    }
}
