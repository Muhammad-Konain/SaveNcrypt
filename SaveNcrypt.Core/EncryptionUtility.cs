using System;
using System.IO;
using System.Linq;
using System.Management;
using System.Net.NetworkInformation;
using System.Security.Cryptography;
using System.Text;

namespace SaveNcrypt.Core
{
    public class EncryptionUtility
    {
        public void EncryptHeader(
            string inputPath,
            string outputPath,
            int headerSize = 512)
        {
            byte[] fileBytes;

            using (var fileStream = new FileStream(inputPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var memoryStream = new MemoryStream())
            {
                fileStream.CopyTo(memoryStream);
                fileBytes = memoryStream.ToArray();
            }

            if (fileBytes.Length < headerSize)
                headerSize = fileBytes.Length;

            using (Aes aes = Aes.Create())
            {
                aes.Key = GetEncryptionKey();
                aes.GenerateIV();

                byte[] header = new byte[headerSize];
                Array.Copy(fileBytes, 0, header, 0, headerSize);

                byte[] encryptedHeader;

                using (ICryptoTransform encryptor =
                    aes.CreateEncryptor(aes.Key, aes.IV))
                {
                    encryptedHeader = encryptor.TransformFinalBlock(
                        header, 0, header.Length);
                }

                // Write IV, encrypted header length, encrypted header,
                // and the remaining file bytes.
                using (FileStream fileStream = new FileStream(
                    outputPath,
                    FileMode.Create,
                    FileAccess.Write,
                    FileShare.ReadWrite))
                using (BinaryWriter writer = new BinaryWriter(fileStream))
                {
                    writer.Write(aes.IV);
                    writer.Write(encryptedHeader.Length);
                    writer.Write(encryptedHeader);
                    writer.Write(
                        fileBytes,
                        headerSize,
                        fileBytes.Length - headerSize);
                }
            }
        }

        public void EncryptHeader(
        string inputPath,
        int headerSize = 512)
        {
            byte[] fileBytes;

            // Read the entire file into memory before overwriting it.
            using (var fileStream = new FileStream(
                inputPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var memoryStream = new MemoryStream())
            {
                fileStream.CopyTo(memoryStream);
                fileBytes = memoryStream.ToArray();
            }

            if (fileBytes.Length < headerSize)
                headerSize = fileBytes.Length;

            using (Aes aes = Aes.Create())
            {
                aes.Key = GetEncryptionKey();
                aes.GenerateIV();

                byte[] header = new byte[headerSize];
                Array.Copy(fileBytes, 0, header, 0, headerSize);

                byte[] encryptedHeader;

                using (ICryptoTransform encryptor =
                    aes.CreateEncryptor(aes.Key, aes.IV))
                {
                    encryptedHeader = encryptor.TransformFinalBlock(
                        header, 0, header.Length);
                }

                // Overwrite the original file. ReadWrite share allows
                // re-encrypt while Office still has the document open.
                using (FileStream fileStream = new FileStream(
                    inputPath,
                    FileMode.Create,
                    FileAccess.Write,
                    FileShare.ReadWrite))
                using (BinaryWriter writer = new BinaryWriter(fileStream))
                {
                    writer.Write(aes.IV);
                    writer.Write(encryptedHeader.Length);
                    writer.Write(encryptedHeader);

                    writer.Write(
                        fileBytes,
                        headerSize,
                        fileBytes.Length - headerSize);
                }
            }
        }

        public void DecryptToFile(string encryptedPath)
        {
            //byte[] fileBytes;

            //using (var fileStream = new FileStream(encryptedPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            //using (var memoryStream = new MemoryStream())
            //{
            //    fileStream.CopyTo(memoryStream);
            //    fileBytes = memoryStream.ToArray();
            //}

            //using (MemoryStream ms = new MemoryStream(fileBytes))
            //using (BinaryReader reader = new BinaryReader(ms))
            //{
            //    byte[] iv = reader.ReadBytes(16);
            //    int encryptedHeaderLength = reader.ReadInt32();

            //    if (iv.Length != 16 ||
            //        encryptedHeaderLength < 0 ||
            //        encryptedHeaderLength > ms.Length - ms.Position)
            //    {
            //        throw new InvalidDataException(
            //            "Invalid encrypted file format.");
            //    }

            //    byte[] encryptedHeader =
            //        reader.ReadBytes(encryptedHeaderLength);

            //    byte[] remainingBytes =
            //        reader.ReadBytes((int)(ms.Length - ms.Position));

            //    byte[] decryptedHeader;

            //    using (Aes aes = Aes.Create())
            //    {
            //        aes.Key = GetEncryptionKey();
            //        aes.IV = iv;

            //        using (ICryptoTransform decryptor =
            //            aes.CreateDecryptor(aes.Key, aes.IV))
            //        {
            //            decryptedHeader = decryptor.TransformFinalBlock(
            //                encryptedHeader, 0, encryptedHeader.Length);
            //        }
            //    }

            //    // Reassemble the original file bytes in memory.
            //    byte[] originalFile =
            //        new byte[decryptedHeader.Length + remainingBytes.Length];

            //    Array.Copy(
            //        decryptedHeader, 0,
            //        originalFile, 0,
            //        decryptedHeader.Length);

            //    Array.Copy(
            //        remainingBytes, 0,
            //        originalFile, decryptedHeader.Length,
            //        remainingBytes.Length);

            //    File.WriteAllBytes(encryptedPath, originalFile);

            //}

            byte[] fileBytes;

            // Read the encrypted file into memory before overwriting it.
            using (var fileStream = new FileStream(
                encryptedPath,
                FileMode.Open,
                FileAccess.Read,
                FileShare.ReadWrite))
            using (var memoryStream = new MemoryStream())
            {
                fileStream.CopyTo(memoryStream);
                fileBytes = memoryStream.ToArray();
            }

            using (MemoryStream ms = new MemoryStream(fileBytes))
            using (BinaryReader reader = new BinaryReader(ms))
            {
                byte[] iv = reader.ReadBytes(16);

                if (iv.Length != 16)
                    throw new InvalidDataException("Invalid IV.");

                if (ms.Length - ms.Position < sizeof(int))
                    throw new InvalidDataException("Invalid encrypted file format.");

                int encryptedHeaderLength = reader.ReadInt32();

                if (encryptedHeaderLength < 0 ||
                    encryptedHeaderLength > ms.Length - ms.Position)
                {
                    throw new InvalidDataException(
                        "Invalid encrypted file format.");
                }

                byte[] encryptedHeader =
                    reader.ReadBytes(encryptedHeaderLength);

                byte[] remainingBytes =
                    reader.ReadBytes((int)(ms.Length - ms.Position));

                byte[] decryptedHeader;

                using (Aes aes = Aes.Create())
                {
                    aes.Key = GetEncryptionKey();
                    aes.IV = iv;

                    using (ICryptoTransform decryptor =
                        aes.CreateDecryptor(aes.Key, aes.IV))
                    {
                        decryptedHeader = decryptor.TransformFinalBlock(
                            encryptedHeader,
                            0,
                            encryptedHeader.Length);
                    }
                }

                // Reassemble the original file.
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

                // Overwrite the original encrypted file.
                File.WriteAllBytes(encryptedPath, originalFile);
            }
        }

        private byte[] GetEncryptionKey()
        {
            string firstMacAddress = NetworkInterface
                .GetAllNetworkInterfaces()
                .Where(nic => nic.OperationalStatus == OperationalStatus.Up && nic.NetworkInterfaceType != NetworkInterfaceType.Loopback)
                .Select(nic => nic.GetPhysicalAddress().ToString())
                .FirstOrDefault() ?? string.Empty;

            string cpuId = string.Empty;
            using (ManagementObjectSearcher searcher = new ManagementObjectSearcher("Select ProcessorId From Win32_Processor"))
            {
                foreach (ManagementObject mo in searcher.Get())
                {
                    cpuId = mo["ProcessorId"]?.ToString() ?? "Unknown";
                }
            }

            return Encoding
                .UTF8.GetBytes(string.Join(firstMacAddress, cpuId));
        }
    }
}
