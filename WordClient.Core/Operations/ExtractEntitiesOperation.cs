using System.Linq;
using System.Text;

namespace WordClient.Core.Operations
{
    public sealed class ExtractEntitiesOperation : IOperation
    {
        public const string OperationName = "extract_entities";

        public string Name() => OperationName;

        public string Process(string text)
        {
            var emails = TextAnalysisHelper.EmailRegex.Matches(text).Cast<System.Text.RegularExpressions.Match>().Select(m => m.Value).Distinct().ToList();
            var phones = TextAnalysisHelper.PhoneRegex.Matches(text).Cast<System.Text.RegularExpressions.Match>().Select(m => m.Value.Trim()).Distinct().ToList();
            var dates = TextAnalysisHelper.DateRegex.Matches(text).Cast<System.Text.RegularExpressions.Match>().Select(m => m.Value).Distinct().ToList();
            var amounts = TextAnalysisHelper.MoneyRegex.Matches(text).Cast<System.Text.RegularExpressions.Match>().Select(m => m.Value.Trim()).Distinct().ToList();
            var urls = TextAnalysisHelper.UrlRegex.Matches(text).Cast<System.Text.RegularExpressions.Match>().Select(m => m.Value).Distinct().ToList();

            var sb = new StringBuilder();
            sb.AppendLine("=== Extracted Document Entities ===");
            sb.AppendLine($"Emails ({emails.Count}): {(emails.Count > 0 ? string.Join(", ", emails) : "none")}");
            sb.AppendLine($"Phones ({phones.Count}): {(phones.Count > 0 ? string.Join(", ", phones) : "none")}");
            sb.AppendLine($"Dates ({dates.Count}): {(dates.Count > 0 ? string.Join(", ", dates) : "none")}");
            sb.AppendLine($"Amounts ({amounts.Count}): {(amounts.Count > 0 ? string.Join(", ", amounts) : "none")}");
            sb.Append($"URLs ({urls.Count}): {(urls.Count > 0 ? string.Join(", ", urls) : "none")}");
            return sb.ToString();
        }
    }
}
