using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace SaveNcrypt.Core
{
    /// <summary>
    /// One recovery key for all files.
    /// - USB kit: recovery key locked with your passphrase
    /// - Local vault: same recovery key locked with this PC's device key
    /// </summary>
    public static class RecoveryVault
    {
        public static readonly byte[] KitMagic = Encoding.ASCII.GetBytes("SNRK");
        private const int KitVersion = 1;
        private const int Pbkdf2Iterations = 200000;

        public static string LocalVaultDirectory
        {
            get
            {
                return Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "SaveNcrypt",
                    "vault");
            }
        }

        public static string LocalVaultPath
        {
            get { return Path.Combine(LocalVaultDirectory, "recovery.key.device"); }
        }

        public static bool IsLocalVaultConfigured()
        {
            return File.Exists(LocalVaultPath);
        }

        /// <summary>
        /// First-time setup: create recovery key, save USB kit + local vault.
        /// </summary>
        public static void SetupRecovery(string kitPath, string passphrase)
        {
            if (string.IsNullOrWhiteSpace(kitPath))
                throw new ArgumentException("Recovery kit path is required.");
            if (string.IsNullOrEmpty(passphrase) || passphrase.Length < 8)
                throw new ArgumentException("Passphrase must be at least 8 characters.");

            byte[] recoveryKey = KeyDerivation.CreateRandomBytes(32);
            try
            {
                WriteKitFile(kitPath, recoveryKey, passphrase);
                WriteLocalVault(recoveryKey);
            }
            finally
            {
                Clear(recoveryKey);
            }
        }

        /// <summary>
        /// On a new PC after mishap: install the same recovery key into local vault.
        /// </summary>
        public static void ImportRecoveryKit(string kitPath, string passphrase)
        {
            byte[] recoveryKey = LoadRecoveryKeyFromKit(kitPath, passphrase);
            try
            {
                WriteLocalVault(recoveryKey);
            }
            finally
            {
                Clear(recoveryKey);
            }
        }

        public static byte[] LoadRecoveryKeyFromLocalVault()
        {
            if (!IsLocalVaultConfigured())
            {
                throw new InvalidOperationException(
                    "Recovery is not set up on this PC. Run setup-recovery first.");
            }

            byte[] wrapped = File.ReadAllBytes(LocalVaultPath);
            return AesKeyWrap.Unwrap(wrapped, KeyDerivation.GetDeviceKey());
        }

        public static byte[] LoadRecoveryKeyFromKit(string kitPath, string passphrase)
        {
            if (!File.Exists(kitPath))
                throw new FileNotFoundException("Recovery kit not found.", kitPath);

            byte[] bytes = File.ReadAllBytes(kitPath);
            using (var ms = new MemoryStream(bytes))
            using (var reader = new BinaryReader(ms))
            {
                byte[] magic = reader.ReadBytes(4);
                if (magic.Length != 4 ||
                    magic[0] != KitMagic[0] ||
                    magic[1] != KitMagic[1] ||
                    magic[2] != KitMagic[2] ||
                    magic[3] != KitMagic[3])
                {
                    throw new InvalidDataException("Not a valid SaveNcrypt recovery kit.");
                }

                int version = reader.ReadByte();
                if (version != KitVersion)
                    throw new InvalidDataException("Unsupported recovery kit version.");

                byte[] salt = reader.ReadBytes(16);
                int iterations = reader.ReadInt32();
                if (iterations < 10000 || iterations > 5000000)
                    throw new InvalidDataException("Invalid recovery kit.");

                int wrapLength = reader.ReadInt32();
                if (wrapLength <= 16 || wrapLength > ms.Length - ms.Position)
                    throw new InvalidDataException("Invalid recovery kit.");

                byte[] wrapped = reader.ReadBytes(wrapLength);
                byte[] passphraseKey = KeyDerivation.DeriveKeyFromPassphrase(
                    passphrase, salt, iterations);

                try
                {
                    return AesKeyWrap.Unwrap(wrapped, passphraseKey);
                }
                catch (CryptographicException)
                {
                    throw new CryptographicException(
                        "Wrong passphrase or damaged recovery kit.");
                }
                finally
                {
                    Clear(passphraseKey);
                }
            }
        }

        private static void WriteKitFile(
            string kitPath,
            byte[] recoveryKey,
            string passphrase)
        {
            string directory = Path.GetDirectoryName(Path.GetFullPath(kitPath));
            if (!string.IsNullOrEmpty(directory))
                Directory.CreateDirectory(directory);

            byte[] salt = KeyDerivation.CreateRandomBytes(16);
            byte[] passphraseKey = KeyDerivation.DeriveKeyFromPassphrase(
                passphrase, salt, Pbkdf2Iterations);

            try
            {
                byte[] wrapped = AesKeyWrap.Wrap(recoveryKey, passphraseKey);

                using (var stream = new FileStream(kitPath, FileMode.Create, FileAccess.Write))
                using (var writer = new BinaryWriter(stream))
                {
                    writer.Write(KitMagic);
                    writer.Write((byte)KitVersion);
                    writer.Write(salt);
                    writer.Write(Pbkdf2Iterations);
                    writer.Write(wrapped.Length);
                    writer.Write(wrapped);
                }
            }
            finally
            {
                Clear(passphraseKey);
            }
        }

        private static void WriteLocalVault(byte[] recoveryKey)
        {
            Directory.CreateDirectory(LocalVaultDirectory);
            byte[] wrapped = AesKeyWrap.Wrap(
                recoveryKey,
                KeyDerivation.GetDeviceKey());
            File.WriteAllBytes(LocalVaultPath, wrapped);
        }

        private static void Clear(byte[] data)
        {
            if (data != null)
                Array.Clear(data, 0, data.Length);
        }
    }
}
