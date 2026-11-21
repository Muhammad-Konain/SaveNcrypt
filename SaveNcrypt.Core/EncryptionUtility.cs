using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace SaveNcrypt.Core
{
    public class EncryptionUtility
    {
        public static readonly byte[] FileMagic = Encoding.ASCII.GetBytes("SNCR");
        private const byte FormatVersion2 = 2;

        public void EncryptHeader(
            string inputPath,
            string outputPath,
            int headerSize = 512)
        {
            byte[] fileBytes = ReadAllBytesShared(inputPath);
            byte[] encrypted = BuildEncryptedFile(fileBytes, headerSize);
            File.WriteAllBytes(outputPath, encrypted);
        }

        public void EncryptHeader(
            string inputPath,
            int headerSize = 512)
        {
            byte[] fileBytes = ReadAllBytesShared(inputPath);
            byte[] encrypted = BuildEncryptedFile(fileBytes, headerSize);

            using (var fileStream = new FileStream(
                inputPath,
                FileMode.Create,
                FileAccess.Write,
                FileShare.ReadWrite))
            {
                fileStream.Write(encrypted, 0, encrypted.Length);
            }
        }

        public void DecryptToFile(string encryptedPath)
        {
            byte[] fileBytes = ReadAllBytesShared(encryptedPath);
            byte[] original = DecryptPayload(fileBytes, recoveryKeyOverride: null);
            File.WriteAllBytes(encryptedPath, original);
        }

        /// <summary>
        /// Disaster recovery: unlock a file using the USB recovery kit + passphrase.
        /// </summary>
        public void DecryptToFileWithRecoveryKit(
            string encryptedPath,
            string kitPath,
            string passphrase)
        {
            byte[] recoveryKey = RecoveryVault.LoadRecoveryKeyFromKit(kitPath, passphrase);
            try
            {
                byte[] fileBytes = ReadAllBytesShared(encryptedPath);
                byte[] original = DecryptPayload(fileBytes, recoveryKey);
                File.WriteAllBytes(encryptedPath, original);
            }
            finally
            {
                Array.Clear(recoveryKey, 0, recoveryKey.Length);
            }
        }

        private static byte[] BuildEncryptedFile(byte[] fileBytes, int headerSize)
        {
            if (!RecoveryVault.IsLocalVaultConfigured())
            {
                throw new InvalidOperationException(
                    "Recovery is not set up. Run: SaveNcryptCli setup-recovery \"D:\\SaveNcrypt-Recovery.snrk\"");
            }

            if (fileBytes.Length < headerSize)
                headerSize = fileBytes.Length;

            byte[] fileKey = KeyDerivation.CreateRandomBytes(32);
            byte[] deviceKey = KeyDerivation.GetDeviceKey();
            byte[] recoveryKey = RecoveryVault.LoadRecoveryKeyFromLocalVault();

            try
            {
                byte[] header = new byte[headerSize];
                Array.Copy(fileBytes, 0, header, 0, headerSize);

                byte[] headerIv;
                byte[] encryptedHeader;

                using (Aes aes = Aes.Create())
                {
                    aes.Key = fileKey;
                    aes.GenerateIV();
                    aes.Mode = CipherMode.CBC;
                    aes.Padding = PaddingMode.PKCS7;
                    headerIv = aes.IV;

                    using (ICryptoTransform encryptor = aes.CreateEncryptor())
                    {
                        encryptedHeader = encryptor.TransformFinalBlock(
                            header, 0, header.Length);
                    }
                }

                byte[] deviceWrap = AesKeyWrap.Wrap(fileKey, deviceKey);
                byte[] recoveryWrap = AesKeyWrap.Wrap(fileKey, recoveryKey);

                using (var output = new MemoryStream())
                using (var writer = new BinaryWriter(output))
                {
                    writer.Write(FileMagic);
                    writer.Write(FormatVersion2);
                    writer.Write(headerIv);
                    writer.Write(encryptedHeader.Length);
                    writer.Write(encryptedHeader);
                    writer.Write(deviceWrap.Length);
                    writer.Write(deviceWrap);
                    writer.Write(recoveryWrap.Length);
                    writer.Write(recoveryWrap);
                    writer.Write(fileBytes, headerSize, fileBytes.Length - headerSize);
                    writer.Flush();
                    return output.ToArray();
                }
            }
            finally
            {
                Array.Clear(fileKey, 0, fileKey.Length);
                Array.Clear(recoveryKey, 0, recoveryKey.Length);
            }
        }

        private static byte[] DecryptPayload(byte[] fileBytes, byte[] recoveryKeyOverride)
        {
            if (fileBytes == null || fileBytes.Length < 20)
                throw new InvalidDataException("Invalid encrypted file.");

            if (HasMagic(fileBytes))
                return DecryptVersion2(fileBytes, recoveryKeyOverride);

            return DecryptLegacy(fileBytes);
        }

        private static bool HasMagic(byte[] fileBytes)
        {
            return fileBytes.Length >= 4 &&
                   fileBytes[0] == FileMagic[0] &&
                   fileBytes[1] == FileMagic[1] &&
                   fileBytes[2] == FileMagic[2] &&
                   fileBytes[3] == FileMagic[3];
        }

        private static byte[] DecryptVersion2(byte[] fileBytes, byte[] recoveryKeyOverride)
        {
            using (var ms = new MemoryStream(fileBytes))
            using (var reader = new BinaryReader(ms))
            {
                reader.ReadBytes(4); // magic
                byte version = reader.ReadByte();
                if (version != FormatVersion2)
                    throw new InvalidDataException("Unsupported SaveNcrypt file version.");

                byte[] headerIv = reader.ReadBytes(16);
                int encryptedHeaderLength = reader.ReadInt32();
                if (encryptedHeaderLength < 0 ||
                    encryptedHeaderLength > ms.Length - ms.Position)
                {
                    throw new InvalidDataException("Invalid encrypted file format.");
                }

                byte[] encryptedHeader = reader.ReadBytes(encryptedHeaderLength);

                int deviceWrapLength = reader.ReadInt32();
                byte[] deviceWrap = reader.ReadBytes(deviceWrapLength);

                int recoveryWrapLength = reader.ReadInt32();
                byte[] recoveryWrap = reader.ReadBytes(recoveryWrapLength);

                byte[] remainingBytes = reader.ReadBytes((int)(ms.Length - ms.Position));

                byte[] fileKey = ResolveFileKey(
                    deviceWrap,
                    recoveryWrap,
                    recoveryKeyOverride);

                try
                {
                    byte[] decryptedHeader;
                    using (Aes aes = Aes.Create())
                    {
                        aes.Key = fileKey;
                        aes.IV = headerIv;
                        aes.Mode = CipherMode.CBC;
                        aes.Padding = PaddingMode.PKCS7;

                        using (ICryptoTransform decryptor = aes.CreateDecryptor())
                        {
                            decryptedHeader = decryptor.TransformFinalBlock(
                                encryptedHeader, 0, encryptedHeader.Length);
                        }
                    }

                    byte[] originalFile =
                        new byte[decryptedHeader.Length + remainingBytes.Length];
                    Array.Copy(decryptedHeader, 0, originalFile, 0, decryptedHeader.Length);
                    Array.Copy(
                        remainingBytes, 0,
                        originalFile, decryptedHeader.Length,
                        remainingBytes.Length);
                    return originalFile;
                }
                finally
                {
                    Array.Clear(fileKey, 0, fileKey.Length);
                }
            }
        }

        private static byte[] ResolveFileKey(
            byte[] deviceWrap,
            byte[] recoveryWrap,
            byte[] recoveryKeyOverride)
        {
            // 1) Normal path: this PC's device key
            try
            {
                return AesKeyWrap.Unwrap(deviceWrap, KeyDerivation.GetDeviceKey());
            }
            catch (CryptographicException)
            {
            }

            // 2) Same recovery key installed on this PC (after import-recovery)
            if (RecoveryVault.IsLocalVaultConfigured())
            {
                byte[] localRecoveryKey = null;
                try
                {
                    localRecoveryKey = RecoveryVault.LoadRecoveryKeyFromLocalVault();
                    return AesKeyWrap.Unwrap(recoveryWrap, localRecoveryKey);
                }
                catch (CryptographicException)
                {
                }
                finally
                {
                    if (localRecoveryKey != null)
                        Array.Clear(localRecoveryKey, 0, localRecoveryKey.Length);
                }
            }

            // 3) Explicit recovery kit for this call
            if (recoveryKeyOverride != null)
            {
                try
                {
                    return AesKeyWrap.Unwrap(recoveryWrap, recoveryKeyOverride);
                }
                catch (CryptographicException)
                {
                    throw new CryptographicException(
                        "Recovery kit could not unlock this file.");
                }
            }

            throw new CryptographicException(
                "Cannot unlock on this PC. Import your recovery kit first:\n" +
                "SaveNcryptCli import-recovery \"D:\\SaveNcrypt-Recovery.snrk\"");
        }

        private static byte[] DecryptLegacy(byte[] fileBytes)
        {
            using (var ms = new MemoryStream(fileBytes))
            using (var reader = new BinaryReader(ms))
            {
                byte[] iv = reader.ReadBytes(16);
                if (iv.Length != 16)
                    throw new InvalidDataException("Invalid IV.");

                int encryptedHeaderLength = reader.ReadInt32();
                if (encryptedHeaderLength < 0 ||
                    encryptedHeaderLength > ms.Length - ms.Position)
                {
                    throw new InvalidDataException("Invalid encrypted file format.");
                }

                byte[] encryptedHeader = reader.ReadBytes(encryptedHeaderLength);
                byte[] remainingBytes = reader.ReadBytes((int)(ms.Length - ms.Position));

                // Prefer SHA-256 normalized legacy key; also try truncated/padded raw bytes.
                Exception lastError = null;
                foreach (byte[] key in KeyDerivation.GetLegacyKeyCandidates())
                {
                    try
                    {
                        using (Aes aes = Aes.Create())
                        {
                            aes.Key = key;
                            aes.IV = iv;

                            using (ICryptoTransform decryptor = aes.CreateDecryptor())
                            {
                                byte[] decryptedHeader = decryptor.TransformFinalBlock(
                                    encryptedHeader, 0, encryptedHeader.Length);

                                byte[] originalFile =
                                    new byte[decryptedHeader.Length + remainingBytes.Length];
                                Array.Copy(
                                    decryptedHeader, 0,
                                    originalFile, 0,
                                    decryptedHeader.Length);
                                Array.Copy(
                                    remainingBytes, 0,
                                    originalFile, decryptedHeader.Length,
                                    remainingBytes.Length);
                                return originalFile;
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        lastError = ex;
                    }
                }

                throw new CryptographicException(
                    "Failed to decrypt legacy SaveNcrypt file.",
                    lastError);
            }
        }

        private static byte[] ReadAllBytesShared(string path)
        {
            using (var fileStream = new FileStream(
                path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var memoryStream = new MemoryStream())
            {
                fileStream.CopyTo(memoryStream);
                return memoryStream.ToArray();
            }
        }
    }
}
