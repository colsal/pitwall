using System;
using System.IO;
using System.Text.Json;

namespace Pitwall.App.Setup
{
    /// <summary>
    /// The choices made in the install window, kept in Home\settings.json so later launches
    /// respect them. Missing or unreadable file = no choices recorded yet.
    /// </summary>
    public sealed record AppSettings(bool DesktopShortcut, bool StartMenuShortcut)
    {
        public static AppSettings Default => new AppSettings(true, true);

        private static readonly JsonSerializerOptions Json = new JsonSerializerOptions { WriteIndented = true };

        public static AppSettings Load(string path)
        {
            try
            {
                return File.Exists(path) ? JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(path)) : null;
            }
            catch (Exception) { return null; }   // a broken file must never stop Pitwall opening
        }

        public void Save(string path)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            File.WriteAllText(path, JsonSerializer.Serialize(this, Json));
        }
    }
}
