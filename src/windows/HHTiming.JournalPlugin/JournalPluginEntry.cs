using System;
using System.Collections.Generic;
using System.IO;

using HHDev.ProjectFramework.Definitions;
using HHTiming.Core.Definitions.UIUpdate.Interfaces;
using HHTiming.Desktop.Definitions.PlugInFramework;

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
        private readonly JournalAppender _appender;
        private readonly JournalWriter _writer;

        public JournalPluginEntry()
        {
            // channels.json ships next to this DLL inside the plugin folder.
            ChannelMap map = ChannelMap.Load(Path.Combine(AppContext.BaseDirectory, "channels.json"));

            // One journal folder per launch: Documents\HH Timing\Journals\<timestamp>\journal.csv
            string root = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                "HH Timing", "Journals");
            string sessionFolder = Path.Combine(root, DateTime.Now.ToString("yyyy-MM-dd_HHmmss"));

            _appender = new JournalAppender(sessionFolder);
            _writer = new JournalWriter(_appender, map);

            // Leave a pointer the Excel add-in reads to find the active journal.
            WriteCurrentPointer(root, sessionFolder);
        }

        private static void WriteCurrentPointer(string root, string sessionFolder)
        {
            try
            {
                Directory.CreateDirectory(root);
                File.WriteAllText(Path.Combine(root, "current.txt"),
                    Path.Combine(sessionFolder, "journal.csv"));
            }
            catch { /* best-effort; the add-in also falls back to the newest folder */ }
        }

        // ---- The one member that matters -------------------------------------
        public List<IUIUpdateControl> GetAllBackgroundUIUpdateControls()
            => new List<IUIUpdateControl> { _writer };

        public void SoftwareClosing() => _appender.Dispose();

        // ---- Identity --------------------------------------------------------
        public string Name => "Journal Bridge";
        public Guid PluginID => Guid.Parse("{8F2C9A10-7E44-4E2B-9D6C-1A2B3C4D5E6F}");
        public bool LoadSuccessful => true;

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
