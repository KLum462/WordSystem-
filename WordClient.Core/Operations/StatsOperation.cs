using System;
using System.Linq;
using System.Text;

namespace WordClient.Core.Operations
{
    public sealed class StatsOperation : IOperation
    {
        public const string OperationName = "stats";

        public string Name() => OperationName;

        public string Process(string text)
        {
            var words = TextAnalysisHelper.SplitWords(text);
            var sentences = TextAnalysisHelper.SplitSentences(text);
            var cleanedWords = words
                .Select(TextAnalysisHelper.CleanWord)
                .Where(w => w.Length >= 3 && !TextAnalysisHelper.StopWords.Contains(w))
                .ToList();

            int uniqueWords = words
                .Select(TextAnalysisHelper.CleanWord)
                .Where(w => w.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .Count();
            double avgWordsPerSentence = sentences.Count > 0 ? (double)words.Length / sentences.Count : words.Length;
            int readingTimeSeconds = Math.Max(1, (int)Math.Ceiling(words.Length / 200.0 * 60.0));

            var topWords = cleanedWords
                .GroupBy(w => w.ToLowerInvariant())
                .OrderByDescending(g => g.Count())
                .Take(5)
                .Select(g => $"{g.Key} ({g.Count()})")
                .ToList();

            var sb = new StringBuilder();
            sb.AppendLine("=== Text Analytics ===");
            sb.AppendLine($"Words: {words.Length} (unique: {uniqueWords})");
            sb.AppendLine($"Sentences: {sentences.Count} (avg {avgWordsPerSentence:F1} words/sentence)");
            sb.AppendLine($"Characters: {text.Length}");
            sb.AppendLine($"Estimated reading time: ~{readingTimeSeconds} sec");
            sb.Append($"Top keywords: {(topWords.Count > 0 ? string.Join(", ", topWords) : "n/a")}");
            return sb.ToString();
        }
    }
}
