using System;
using System.Linq;
using System.Management;
using System.Net.NetworkInformation;
using System.Security.Cryptography;
using System.Text;

namespace SaveNcrypt.Core
{
    public static class KeyDerivation
    {
        private static readonly byte[] AppSalt =
            Encoding.UTF8.GetBytes("SaveNcrypt.v2.DeviceKey");

        /// <summary>
        /// 32-byte device key from this PC (MAC + CPU + app salt).
        /// </summary>
        public static byte[] GetDeviceKey()
        {
            string material = GetMacAddress() + "|" + GetCpuId();
            using (var sha = SHA256.Create())
            {
                byte[] raw = Encoding.UTF8.GetBytes(material);
                byte[] combined = new byte[raw.Length + AppSalt.Length];
                Buffer.BlockCopy(raw, 0, combined, 0, raw.Length);
                Buffer.BlockCopy(AppSalt, 0, combined, raw.Length, AppSalt.Length);
                return sha.ComputeHash(combined);
            }
        }

        /// <summary>
        /// Candidates for decrypting files created before recovery support.
        /// </summary>
        public static byte[][] GetLegacyKeyCandidates()
        {
            string firstMacAddress = GetMacAddress();
            string cpuId = GetCpuId();
            byte[] legacy = Encoding.UTF8.GetBytes(
                string.Join(firstMacAddress, cpuId));

            byte[] shaKey;
            using (var sha = SHA256.Create())
                shaKey = sha.ComputeHash(legacy);

            // Old code passed UTF8 bytes directly; AES needs 16/24/32.
            byte[] sized16 = ResizeKey(legacy, 16);
            byte[] sized24 = ResizeKey(legacy, 24);
            byte[] sized32 = ResizeKey(legacy, 32);

            return new[] { shaKey, sized32, sized24, sized16 };
        }

        private static byte[] ResizeKey(byte[] source, int size)
        {
            byte[] key = new byte[size];
            if (source.Length >= size)
            {
                Buffer.BlockCopy(source, 0, key, 0, size);
            }
            else
            {
                Buffer.BlockCopy(source, 0, key, 0, source.Length);
            }

            return key;
        }

        public static byte[] DeriveKeyFromPassphrase(
            string passphrase,
            byte[] salt,
            int iterations)
        {
            if (string.IsNullOrEmpty(passphrase))
                throw new ArgumentException("Passphrase is required.", nameof(passphrase));

            // .NET 4.6.1 Rfc2898DeriveBytes uses HMAC-SHA1 (acceptable for this vault).
            using (var pbkdf2 = new Rfc2898DeriveBytes(passphrase, salt, iterations))
            {
                return pbkdf2.GetBytes(32);
            }
        }

        public static byte[] CreateRandomBytes(int length)
        {
            byte[] bytes = new byte[length];
            using (var rng = RandomNumberGenerator.Create())
                rng.GetBytes(bytes);
            return bytes;
        }

        private static string GetMacAddress()
        {
            return NetworkInterface
                .GetAllNetworkInterfaces()
                .Where(nic =>
                    nic.OperationalStatus == OperationalStatus.Up &&
                    nic.NetworkInterfaceType != NetworkInterfaceType.Loopback)
                .Select(nic => nic.GetPhysicalAddress().ToString())
                .FirstOrDefault() ?? string.Empty;
        }

        private static string GetCpuId()
        {
            string cpuId = "Unknown";
            using (var searcher = new ManagementObjectSearcher(
                "Select ProcessorId From Win32_Processor"))
            {
                foreach (ManagementObject mo in searcher.Get())
                {
                    cpuId = mo["ProcessorId"]?.ToString() ?? "Unknown";
                    break;
                }
            }

            return cpuId;
        }
    }
}
