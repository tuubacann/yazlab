using System;
using System.Security.Cryptography;
using System.Text;

namespace yazlab
{
    public static class PasswordHasher
    {
        public static string ComputeSha256Hash(string rawData)
        {
            // SHA256 algoritması oluştur
            using (SHA256 sha256Hash = SHA256.Create())
            {
                // String'i byte dizisine çevir
                byte[] bytes = sha256Hash.ComputeHash(Encoding.UTF8.GetBytes(rawData));

                // Byte dizisini string (hexadecimal) hale getir
                StringBuilder builder = new StringBuilder();
                for (int i = 0; i < bytes.Length; i++)
                {
                    builder.Append(bytes[i].ToString("x2"));
                }
                return builder.ToString(); // örn: "9a0364b9e99bb480dd25e1f0284c8555"
            }
        }
    }
}
