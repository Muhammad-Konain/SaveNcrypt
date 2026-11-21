using System;
using System.Security.Cryptography;

namespace SaveNcrypt.Core
{
    /// <summary>
    /// Encrypts/decrypts small key blobs (file keys, recovery key) with AES.
    /// Stored format: IV (16) + ciphertext.
    /// </summary>
    public static class AesKeyWrap
    {
        public static byte[] Wrap(byte[] keyToProtect, byte[] wrappingKey)
        {
            if (keyToProtect == null || keyToProtect.Length == 0)
                throw new ArgumentException("Key to protect is required.");
            if (wrappingKey == null || wrappingKey.Length != 32)
                throw new ArgumentException("Wrapping key must be 32 bytes.");

            using (Aes aes = Aes.Create())
            {
                aes.Key = wrappingKey;
                aes.GenerateIV();
                aes.Mode = CipherMode.CBC;
                aes.Padding = PaddingMode.PKCS7;

                using (ICryptoTransform encryptor = aes.CreateEncryptor())
                {
                    byte[] cipher = encryptor.TransformFinalBlock(
                        keyToProtect, 0, keyToProtect.Length);

                    byte[] result = new byte[aes.IV.Length + cipher.Length];
                    Buffer.BlockCopy(aes.IV, 0, result, 0, aes.IV.Length);
                    Buffer.BlockCopy(cipher, 0, result, aes.IV.Length, cipher.Length);
                    return result;
                }
            }
        }

        public static byte[] Unwrap(byte[] wrapped, byte[] wrappingKey)
        {
            if (wrapped == null || wrapped.Length <= 16)
                throw new CryptographicException("Invalid wrapped key.");
            if (wrappingKey == null || wrappingKey.Length != 32)
                throw new ArgumentException("Wrapping key must be 32 bytes.");

            byte[] iv = new byte[16];
            byte[] cipher = new byte[wrapped.Length - 16];
            Buffer.BlockCopy(wrapped, 0, iv, 0, 16);
            Buffer.BlockCopy(wrapped, 16, cipher, 0, cipher.Length);

            using (Aes aes = Aes.Create())
            {
                aes.Key = wrappingKey;
                aes.IV = iv;
                aes.Mode = CipherMode.CBC;
                aes.Padding = PaddingMode.PKCS7;

                using (ICryptoTransform decryptor = aes.CreateDecryptor())
                    return decryptor.TransformFinalBlock(cipher, 0, cipher.Length);
            }
        }
    }
}
