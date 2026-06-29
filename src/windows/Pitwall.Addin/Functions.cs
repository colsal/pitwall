using System;
using ExcelDna.Integration;

namespace Pitwall.Addin
{
    /// <summary>
    /// The worksheet functions the strategist's workbook calls. All are RTD/push:
    /// a cell updates itself when a new value arrives - no macros, no polling in the
    /// sheet. If the add-in or feed is down, wrap in IFERROR to blank the cell:
    ///
    ///   =IFERROR(PW.Live("96","time_remaining"),"")
    ///   =PW.Status()    ->  "LIVE" / "STALE" / "OFFLINE"
    ///   =PW.Age()       ->  seconds since the feed last updated
    /// </summary>
    public static class Functions
    {
        [ExcelFunction(Name = "PW.Live", Description = "Latest journal value for a car + channel")]
        public static object Live(string car, string channel)
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return ExcelError.ExcelErrorNA;
            return ExcelAsyncUtil.Observe("PW.Live", new object[] { car, channel },
                () => new ValueObservable(reader, reader.Key(car, channel)));
        }

        [ExcelFunction(Name = "PW.Status", Description = "Feed status: LIVE / STALE / OFFLINE")]
        public static object Status()
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return "OFFLINE";
            return ExcelAsyncUtil.Observe("PW.Status", new object[0],
                () => new StatusObservable(reader, ageMode: false));
        }

        [ExcelFunction(Name = "PW.Age", Description = "Seconds since the feed last updated")]
        public static object Age()
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return ExcelError.ExcelErrorNA;
            return ExcelAsyncUtil.Observe("PW.Age", new object[0],
                () => new StatusObservable(reader, ageMode: true));
        }

        /// <summary>
        /// One-cell self-check for support: version, feed status, and the journal path.
        /// If a cell shows #NAME? the add-in isn't loaded at all (usually the wrong-bitness
        /// .xll - run Install-Pitwall.ps1); if it returns text, the add-in is healthy and the
        /// text tells you whether a feed is reaching it. A plain snapshot (press F9 to refresh).
        /// </summary>
        [ExcelFunction(Name = "PW.Diag", Description = "Self-check: version, status, journal path")]
        public static object Diag()
        {
            JournalReader reader = AddIn.Reader;
            if (reader == null) return "Pitwall add-in loaded, reader not started";

            object ver = typeof(Functions).Assembly.GetName().Version;
            double age = reader.HeartbeatAgeSeconds;
            string status = double.IsInfinity(age) ? "no feed yet"
                : age > JournalReader.OfflineAfterSeconds ? "OFFLINE"
                : age <= JournalReader.StaleAfterSeconds ? "LIVE" : "STALE";
            string path = string.IsNullOrEmpty(reader.ActivePath) ? "(no journal found)" : reader.ActivePath;
            return "Pitwall " + ver + " | " + status + " | journal: " + path;
        }
    }
}
