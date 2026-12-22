using System;
using System.Security.Cryptography;
using System.Text;

namespace WordServer.Api.Services
{
    public static class ApiKeyHelper
    {
        public const int PrefixLength = 8;

        public static string GenerateApiKey()
        {
            return $"ws-key-{Convert.ToHexString(RandomNumberGenerator.GetBytes(24)).ToLowerInvariant()}";
        }

        public static string GenerateRandomPassword(int byteCount = 18)
        {
            return Convert.ToBase64String(RandomNumberGenerator.GetBytes(byteCount));
        }

        public static string GetPrefix(string apiKey)
        {
            if (string.IsNullOrEmpty(apiKey))
                return string.Empty;

            return apiKey.Length <= PrefixLength
                ? apiKey
                : apiKey.Substring(0, PrefixLength);
        }

        public static string ComputeHash(string apiKey)
        {
            if (string.IsNullOrEmpty(apiKey))
                return string.Empty;

            byte[] hashBytes = SHA256.HashData(Encoding.UTF8.GetBytes(apiKey));
            return Convert.ToHexString(hashBytes).ToLowerInvariant();
        }

        public static bool VerifyApiKey(string candidateKey, string? storedHashHex)
        {
            if (string.IsNullOrEmpty(candidateKey) || string.IsNullOrWhiteSpace(storedHashHex))
                return false;

            try
            {
                byte[] candidateHash = SHA256.HashData(Encoding.UTF8.GetBytes(candidateKey));
                byte[] expectedHash = Convert.FromHexString(storedHashHex.Trim());
                return CryptographicOperations.FixedTimeEquals(candidateHash, expectedHash);
            }
            catch (FormatException)
            {
                return false;
            }
        }

        public static bool FixedTimeStringEquals(string? left, string? right)
        {
            if (left == null || right == null)
                return false;

            byte[] leftHash = SHA256.HashData(Encoding.UTF8.GetBytes(left));
            byte[] rightHash = SHA256.HashData(Encoding.UTF8.GetBytes(right));
            return CryptographicOperations.FixedTimeEquals(leftHash, rightHash);
        }
    }
}
