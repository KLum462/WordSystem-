using System;
using System.Collections.Generic;
using System.Linq;

namespace WordClient.Core.Operations
{
    public sealed class SummarizeOperation : IOperation
    {
        public const string OperationName = "summarize";

        public string Name() => OperationName;

        public string Process(string text)
        {
            var sentences = TextAnalysisHelper.SplitSentences(text);
            if (sentences.Count <= 2)
            {
                return text.Trim();
            }

            var frequencies = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (var word in TextAnalysisHelper.SplitWords(text))
            {
                var clean = TextAnalysisHelper.CleanWord(word);
                if (clean.Length >= 3 && !TextAnalysisHelper.StopWords.Contains(clean))
                {
                    frequencies[clean] = frequencies.TryGetValue(clean, out var count) ? count + 1 : 1;
                }
            }

            int takeCount = Math.Min(3, Math.Max(1, (int)Math.Ceiling(sentences.Count * 0.35)));
            var ranked = sentences
                .Select((sentence, index) => new
                {
                    Index = index,
                    Sentence = sentence,
                    Score = ScoreSentence(sentence, frequencies, index)
                })
                .OrderByDescending(x => x.Score)
                .Take(takeCount)
                .OrderBy(x => x.Index)
                .Select(x => x.Sentence)
                .ToList();

            return string.Join(" ", ranked);
        }

        private static double ScoreSentence(string sentence, Dictionary<string, int> frequencies, int index)
        {
            var words = TextAnalysisHelper.SplitWords(sentence);
            if (words.Length == 0) return 0;

            double score = 0;
            foreach (var word in words)
            {
                var clean = TextAnalysisHelper.CleanWord(word);
                if (frequencies.TryGetValue(clean, out var freq))
                {
                    score += freq;
                }
            }

            double normalized = score / Math.Sqrt(words.Length);
            if (index == 0) normalized *= 1.15;
            return normalized;
        }
    }
}
