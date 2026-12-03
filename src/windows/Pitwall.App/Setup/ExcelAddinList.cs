using System;
using System.Collections.Generic;
using System.Linq;

namespace Pitwall.App.Setup
{
    /// <summary>
    /// Pure rules for Excel's OPEN* add-in list. Excel loads OPEN, OPEN1, OPEN2 ... and stops
    /// at the first gap, so the list is always rewritten contiguously. Other add-ins are kept
    /// in their order; any older Pitwall entry (e.g. a stale 32-bit path) is dropped so it
    /// can't shadow the current one.
    /// </summary>
    public static class ExcelAddinList
    {
        private const string Marker = "Pitwall.Addin";

        /// <summary>The OPEN value that loads <paramref name="xllPath"/> (Excel's /R = read-only).</summary>
        public static string EntryFor(string xllPath) => "/R \"" + xllPath + "\"";

        /// <summary>The list with every Pitwall entry removed and, unless
        /// <paramref name="xllPath"/> is null, ours appended.</summary>
        public static IReadOnlyList<string> WithPitwall(IEnumerable<string> current, string xllPath)
        {
            var next = current.Where(e => !IsPitwall(e)).ToList();
            if (xllPath != null) next.Add(EntryFor(xllPath));
            return next;
        }

        /// <summary>Exactly one Pitwall entry, and it points at <paramref name="xllPath"/>.</summary>
        public static bool IsRegisteredAt(IEnumerable<string> current, string xllPath)
        {
            var ours = current.Where(IsPitwall).ToList();
            return ours.Count == 1
                   && string.Equals(Unquote(ours[0]), xllPath, StringComparison.OrdinalIgnoreCase);
        }

        public static bool IsPitwall(string entry) =>
            entry != null && entry.IndexOf(Marker, StringComparison.OrdinalIgnoreCase) >= 0;

        /// <summary>"/R \"C:\\x.xll\"" -> "C:\\x.xll". Tolerates missing switches or quotes.</summary>
        public static string Unquote(string entry)
        {
            string s = entry.Trim();
            if (s.StartsWith("/R", StringComparison.OrdinalIgnoreCase)) s = s.Substring(2).Trim();
            return s.Trim('"');
        }
    }
}
