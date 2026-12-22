using System;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Extensions.Configuration;
using WordServer.Api.Data.Entities;

namespace WordServer.Api.Services
{
    public sealed class SessionTokenService
    {
        public const string TokenPrefix = "wst.";
        private const int DefaultLifetimeMinutes = 480; // 8 hours

        private readonly byte[] _signingKey;
        private readonly TimeSpan _lifetime;

        public SessionTokenService(IConfiguration configuration)
        {
            var configuredKey = configuration.GetValue<string>("Security:TokenSigningKey");
            if (!string.IsNullOrWhiteSpace(configuredKey))
            {
                _signingKey = SHA256.HashData(Encoding.UTF8.GetBytes(configuredKey.Trim()));
            }
            else
            {
                _signingKey = RandomNumberGenerator.GetBytes(32);
            }

            var lifetimeMinutes = configuration.GetValue<int>("Security:SessionTokenLifetimeMinutes", DefaultLifetimeMinutes);
            _lifetime = TimeSpan.FromMinutes(Math.Clamp(lifetimeMinutes, 5, 60 * 24 * 30));
        }

        public static bool IsSessionToken(string? value) =>
            !string.IsNullOrWhiteSpace(value) &&
            value.StartsWith(TokenPrefix, StringComparison.Ordinal);

        public string IssueToken(UserEntity user)
        {
            if (user == null)
                throw new ArgumentNullException(nameof(user));

            var expUnix = DateTimeOffset.UtcNow.Add(_lifetime).ToUnixTimeSeconds();
            var keyVersion = GetKeyVersionFingerprint(user.ApiKeyHash);
            var payload = $"{user.Id.ToString(CultureInfo.InvariantCulture)}|{expUnix.ToString(CultureInfo.InvariantCulture)}|{keyVersion}";
            var payloadEncoded = Base64UrlEncode(Encoding.UTF8.GetBytes(payload));
            var signature = ComputeSignature(payloadEncoded);
            var signatureEncoded = Base64UrlEncode(signature);
            return $"{TokenPrefix}{payloadEncoded}.{signatureEncoded}";
        }

        public bool TryValidateToken(string token, out int userId, out string keyVersion)
        {
            userId = 0;
            keyVersion = string.Empty;

            if (!IsSessionToken(token))
                return false;

            var body = token.Substring(TokenPrefix.Length);
            int dotIndex = body.IndexOf('.');
            if (dotIndex <= 0 || dotIndex >= body.Length - 1)
                return false;

            var payloadEncoded = body.Substring(0, dotIndex);
            var signatureEncoded = body.Substring(dotIndex + 1);

            byte[] providedSig;
            byte[] payloadBytes;
            try
            {
                providedSig = Base64UrlDecode(signatureEncoded);
                payloadBytes = Base64UrlDecode(payloadEncoded);
            }
            catch (FormatException)
            {
                return false;
            }

            byte[] expectedSig = ComputeSignature(payloadEncoded);
            if (!CryptographicOperations.FixedTimeEquals(providedSig, expectedSig))
                return false;

            var payload = Encoding.UTF8.GetString(payloadBytes);
            var parts = payload.Split('|');
            if (parts.Length != 3)
                return false;

            if (!int.TryParse(parts[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out userId) || userId <= 0)
                return false;

            if (!long.TryParse(parts[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out long expUnix))
                return false;

            if (DateTimeOffset.UtcNow.ToUnixTimeSeconds() > expUnix)
                return false;

            keyVersion = parts[2];
            return !string.IsNullOrEmpty(keyVersion);
        }

        public static bool MatchesUserKeyVersion(string tokenKeyVersion, string? userApiKeyHash)
        {
            var expected = GetKeyVersionFingerprint(userApiKeyHash);
            if (string.IsNullOrEmpty(expected) || string.IsNullOrEmpty(tokenKeyVersion))
                return false;

            return ApiKeyHelper.FixedTimeStringEquals(tokenKeyVersion, expected);
        }

        private static string GetKeyVersionFingerprint(string? apiKeyHash)
        {
            if (string.IsNullOrWhiteSpace(apiKeyHash))
                return string.Empty;

            var normalized = apiKeyHash.Trim().ToLowerInvariant();
            return normalized.Length <= 16 ? normalized : normalized.Substring(0, 16);
        }

        private byte[] ComputeSignature(string payloadEncoded)
        {
            using var hmac = new HMACSHA256(_signingKey);
            return hmac.ComputeHash(Encoding.UTF8.GetBytes(payloadEncoded));
        }

        private static string Base64UrlEncode(byte[] bytes)
        {
            return Convert.ToBase64String(bytes)
                .TrimEnd('=')
                .Replace('+', '-')
                .Replace('/', '_');
        }

        private static byte[] Base64UrlDecode(string input)
        {
            var base64 = input.Replace('-', '+').Replace('_', '/');
            int padding = (4 - (base64.Length % 4)) % 4;
            if (padding > 0)
            {
                base64 += new string('=', padding);
            }
            return Convert.FromBase64String(base64);
        }
    }
}
