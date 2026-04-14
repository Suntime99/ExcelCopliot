using System;
using System.Security.Cryptography;
using System.Text;
using ExcelCopilotAI.WebView;

namespace ExcelCopilotAI.AI
{
    public static class Dpapi
    {
        private static readonly byte[] Entropy = Encoding.UTF8.GetBytes("ExcelCopilotAI_Secret_Salt_2024");

        public static string Encrypt(string plainText)
        {
            if (string.IsNullOrWhiteSpace(plainText))
            {
                return string.Empty;
            }

            try
            {
                byte[] plainBytes = Encoding.UTF8.GetBytes(plainText);
                byte[] encryptedBytes = ProtectedData.Protect(plainBytes, Entropy, DataProtectionScope.CurrentUser);
                return Convert.ToBase64String(encryptedBytes);
            }
            catch (Exception ex)
            {
                AiHostLog.Error("Dpapi.Encrypt error: " + ex.Message);
                return string.Empty;
            }
        }

        public static string Decrypt(string encryptedText)
        {
            if (string.IsNullOrWhiteSpace(encryptedText))
            {
                return string.Empty;
            }

            try
            {
                byte[] encryptedBytes = Convert.FromBase64String(encryptedText);
                byte[] plainBytes = ProtectedData.Unprotect(encryptedBytes, Entropy, DataProtectionScope.CurrentUser);
                return Encoding.UTF8.GetString(plainBytes);
            }
            catch (Exception ex)
            {
                AiHostLog.Error("Dpapi.Decrypt error: " + ex.Message);
                return string.Empty;
            }
        }
    }
}