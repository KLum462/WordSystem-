using System;
using System.Text.RegularExpressions;

namespace WordClient.Core.Models
{
    public static class ValidationRules
    {
        public const int MaxIdLength = 100;
        public const int MaxTitleOrNameLength = 255;
        public const int MaxDescriptionLength = 1000;
        public const int MaxCommentLength = 2000;

        public const string SafeIdPattern = @"^(?!.*\.\.)[a-zA-Z0-9._-]+$";
        public const string SafeIdErrorMessage = "Identifier may only contain letters, digits, '.', '_', '-' and must not contain '..'.";

        private static readonly Regex SafeIdRegex = new(
            SafeIdPattern,
            RegexOptions.Compiled,
            TimeSpan.FromSeconds(1));

        public static bool IsValidSafeId(string? id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return false;
            }

            if (id!.Length > MaxIdLength)
            {
                return false;
            }

            if (id.IndexOf("..", StringComparison.Ordinal) >= 0)
            {
                return false;
            }

            return SafeIdRegex.IsMatch(id);
        }
    }
}
