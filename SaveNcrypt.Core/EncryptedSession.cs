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

            /// <summary>
            /// Path of the encrypted file on disk. May differ from the
            /// open workbook path when Excel uses a temp working copy.
            /// </summary>
            public string CanonicalPath { get; set; }
        }

        private static readonly object Sync = new object();
        private static readonly Dictionary<string, Entry> Entries =
            new Dictionary<string, Entry>(StringComparer.OrdinalIgnoreCase);

        public static void MarkOpened(string path, string canonicalPath = null)
        {
            string key = Normalize(path);
            if (key == null)
                return;

            string canonical = Normalize(canonicalPath) ?? key;

            lock (Sync)
            {
                Entries[key] = new Entry
                {
                    DiskEncrypted = false,
                    CanonicalPath = canonical
                };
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

        public static string GetCanonicalPath(string path)
        {
            string key = Normalize(path);
            if (key == null)
                return null;

            lock (Sync)
            {
                if (Entries.TryGetValue(key, out Entry entry) &&
                    !string.IsNullOrEmpty(entry.CanonicalPath))
                {
                    return entry.CanonicalPath;
                }
            }

            return key;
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

        public static void SetCanonicalPath(string path, string canonicalPath)
        {
            string key = Normalize(path);
            string canonical = Normalize(canonicalPath);
            if (key == null || canonical == null)
                return;

            lock (Sync)
            {
                if (Entries.TryGetValue(key, out Entry entry))
                    entry.CanonicalPath = canonical;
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
                string canonical = newKey;

                if (oldKey != null && Entries.TryGetValue(oldKey, out Entry oldEntry))
                {
                    diskEncrypted = oldEntry.DiskEncrypted;

                    // Working-copy sessions keep the encrypted canonical path.
                    // In-place sessions (Word/PowerPoint) follow the new path.
                    if (!string.IsNullOrEmpty(oldEntry.CanonicalPath) &&
                        !string.Equals(
                            oldKey,
                            oldEntry.CanonicalPath,
                            StringComparison.OrdinalIgnoreCase))
                    {
                        canonical = oldEntry.CanonicalPath;
                    }
                    else
                    {
                        canonical = newKey;
                    }

                    Entries.Remove(oldKey);
                }

                Entries[newKey] = new Entry
                {
                    DiskEncrypted = diskEncrypted,
                    CanonicalPath = canonical
                };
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
