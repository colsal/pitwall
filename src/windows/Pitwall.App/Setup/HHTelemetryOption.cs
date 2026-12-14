using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace Pitwall.App.Setup
{
    /// <summary>
    /// HH Timing only reads IMSA's car telemetry (energy remaining, the numbers behind the
    /// workbook's energy section) when the championship has the additional option
    /// "Enable Telemetry Reading" = true. It isn't on by default and isn't in HH's list of
    /// options; you add it by hand. This finds HH's projects and adds it to the championships
    /// Pitwall races with, so a fresh laptop gets energy without anyone knowing the trick.
    ///
    /// Stored per project in Championship Configuration\&lt;name&gt;.cha:
    ///   &lt;CustomOptionsDictionary&gt;
    ///     &lt;CustomOption ID="&lt;the championship's ConnectionProtocolID&gt;"&gt;
    ///       &lt;CustomOptionValue&gt;&lt;Key&gt;Enable Telemetry Reading&lt;/Key&gt;&lt;Value&gt;true&lt;/Value&gt;...
    /// </summary>
    public static class HHTelemetryOption
    {
        public const string OptionKey = "Enable Telemetry Reading";

        /// <summary>Championships (by HH's file name) that carry IMSA telemetry.</summary>
        public static readonly IReadOnlyList<string> Championships = new[] { "North America Alkamel V2", "IMSA" };

        /// <summary>Project folders HH knows about: the folder of each .hhproj in its recent list.</summary>
        public static IReadOnlyList<string> ProjectDirs(string hhLocalDir)
        {
            string mru = Path.Combine(hhLocalDir, "MRU_Projects.txt");
            if (!File.Exists(mru)) return Array.Empty<string>();
            return File.ReadAllLines(mru)
                .Select(l => l.Trim())
                .Where(l => l.EndsWith(".hhproj", StringComparison.OrdinalIgnoreCase))
                .Select(Path.GetDirectoryName)
                .Where(Directory.Exists)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        /// <summary>The championship files in those projects that lack the option (or have it off).</summary>
        public static IReadOnlyList<string> FilesNeedingIt(IEnumerable<string> projectDirs) =>
            projectDirs
                .SelectMany(d => Championships.Select(c => Path.Combine(d, "Championship Configuration", c + ".cha")))
                .Where(File.Exists)
                .Where(f => !IsEnabled(XDocument.Load(f)))
                .ToList();

        public static bool IsEnabled(XDocument doc) =>
            Option(doc) is XElement v && string.Equals(v.Element("Value")?.Value?.Trim(), "true",
                                                         StringComparison.OrdinalIgnoreCase);

        /// <summary>Turn the option on in one .cha, keeping a copy of the original beside it
        /// (&lt;name&gt;.cha.pitwall-backup, written once).</summary>
        public static void Enable(string chaFile)
        {
            XDocument doc = XDocument.Load(chaFile);
            if (IsEnabled(doc)) return;

            XElement root = doc.Root ?? throw new InvalidDataException(chaFile + " is empty");
            string protocol = root.Element("ConnectionProtocolID")?.Value?.Trim();
            if (string.IsNullOrEmpty(protocol)) throw new InvalidDataException(chaFile + " has no ConnectionProtocolID");

            XElement existing = Option(doc);
            if (existing != null)
            {
                existing.SetElementValue("Value", "true");
            }
            else
            {
                XElement dict = root.Element("CustomOptionsDictionary");
                if (dict == null) root.Add(dict = new XElement("CustomOptionsDictionary"));
                XElement option = dict.Elements("CustomOption")
                    .FirstOrDefault(o => string.Equals((string)o.Attribute("ID"), protocol, StringComparison.OrdinalIgnoreCase));
                if (option == null) dict.Add(option = new XElement("CustomOption", new XAttribute("ID", protocol)));
                option.Add(new XElement("CustomOptionValue",
                    new XElement("Key", OptionKey), new XElement("Value", "true")));
            }

            string backup = chaFile + ".pitwall-backup";
            if (!File.Exists(backup)) File.Copy(chaFile, backup);

            // Same shape HH writes: UTF-8 with BOM, two-space indent. Write to a temp file and
            // swap it in, so a crash never leaves HH a half-written championship.
            string temp = chaFile + ".pitwall-tmp";
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(true), Indent = true, IndentChars = "  " };
            using (XmlWriter w = XmlWriter.Create(temp, settings)) doc.Save(w);
            File.Move(temp, chaFile, overwrite: true);
        }

        private static XElement Option(XDocument doc) =>
            doc.Root?.Element("CustomOptionsDictionary")?
                .Elements("CustomOption").Elements("CustomOptionValue")
                .FirstOrDefault(v => string.Equals(v.Element("Key")?.Value?.Trim(), OptionKey, StringComparison.OrdinalIgnoreCase));
    }
}
