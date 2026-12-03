using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;

namespace Pitwall.App.Setup
{
    /// <summary>Content-based file comparison and copying (by SHA-256, not timestamps,
    /// so a rebuilt-but-identical file is never treated as an update).</summary>
    public static class FileSync
    {
        public static string Hash(string path)
        {
            if (!File.Exists(path)) return null;
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            return Convert.ToHexString(SHA256.HashData(stream));
        }

        public static bool SameContent(string a, string b)
        {
            string ha = Hash(a);
            return ha != null && ha == Hash(b);
        }

        /// <summary>Relative paths of files under <paramref name="sourceDir"/> that are missing
        /// or different under <paramref name="destDir"/>. Empty if the source doesn't exist.</summary>
        public static IReadOnlyList<string> Differences(string sourceDir, string destDir)
        {
            if (!Directory.Exists(sourceDir)) return Array.Empty<string>();
            return Directory.EnumerateFiles(sourceDir, "*", SearchOption.AllDirectories)
                .Select(f => Path.GetRelativePath(sourceDir, f))
                .Where(rel => !SameContent(Path.Combine(sourceDir, rel), Path.Combine(destDir, rel)))
                .OrderBy(rel => rel, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        /// <summary>Copy the given relative files from source to dest, creating folders.</summary>
        public static void Copy(string sourceDir, string destDir, IEnumerable<string> relativePaths)
        {
            foreach (string rel in relativePaths)
            {
                string to = Path.Combine(destDir, rel);
                Directory.CreateDirectory(Path.GetDirectoryName(to));
                File.Copy(Path.Combine(sourceDir, rel), to, overwrite: true);
            }
        }

        /// <summary>Copy one file, creating its folder.</summary>
        public static void CopyFile(string from, string to)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(to));
            File.Copy(from, to, overwrite: true);
        }
    }
}
