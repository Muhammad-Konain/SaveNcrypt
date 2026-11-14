using System;
using System.Collections.Generic;
using System.IO;

namespace SaveNcrypt.Core
{
    /// <summary>
    /// Tracks Office documents that were opened via "Open Encrypted"
    /// so normal Save (Ctrl+S) can re-encrypt them.
    /// </summary>
    public static class EncryptedSession
    {
        private sealed class Entry
        {
            public bool DiskEncrypted { get; set; }
        }

        private static readonly object Sync = new object();
        private static readonly Dictionary<string, Entry> Entries =
            new Dictionary<string, Entry>(StringComparer.OrdinalIgnoreCase);

        public static void MarkOpened(string path)
        {
            string key = Normalize(path);
            if (key == null)
                return;

            lock (Sync)
            {
                Entries[key] = new Entry { DiskEncrypted = false };
            }
        }

        public static bool IsTracked(string path)
        {
            string key = Normalize(path);
            if (key == null)
                return false;

            lock (Sync)
            {
                return Entries.ContainsKey(key);
            }
        }

        public static bool IsDiskEncrypted(string path)
        {
            string key = Normalize(path);
            if (key == null)
                return false;

            lock (Sync)
            {
                return Entries.TryGetValue(key, out Entry entry) && entry.DiskEncrypted;
            }
        }

        public static void SetDiskEncrypted(string path, bool encrypted)
        {
            string key = Normalize(path);
            if (key == null)
                return;

            lock (Sync)
            {
                if (Entries.TryGetValue(key, out Entry entry))
                    entry.DiskEncrypted = encrypted;
            }
        }

        public static void Transfer(string oldPath, string newPath)
        {
            string oldKey = Normalize(oldPath);
            string newKey = Normalize(newPath);
            if (newKey == null)
                return;

            lock (Sync)
            {
                bool diskEncrypted = false;
                if (oldKey != null && Entries.TryGetValue(oldKey, out Entry oldEntry))
                {
                    diskEncrypted = oldEntry.DiskEncrypted;
                    Entries.Remove(oldKey);
                }

                Entries[newKey] = new Entry { DiskEncrypted = diskEncrypted };
            }
        }

        public static void Unmark(string path)
        {
            string key = Normalize(path);
            if (key == null)
                return;

            lock (Sync)
            {
                Entries.Remove(key);
            }
        }

        public static string Normalize(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
                return null;

            try
            {
                return Path.GetFullPath(path);
            }
            catch
            {
                return path.Trim();
            }
        }
    }
}
