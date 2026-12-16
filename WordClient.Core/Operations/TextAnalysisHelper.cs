using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace WordClient.Core.Operations
{
    public static class TextAnalysisHelper
    {
        private static readonly TimeSpan RegexTimeout = TimeSpan.FromSeconds(1);

        public static readonly Regex EmailRegex = new(
            @"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}",
            RegexOptions.Compiled,
            RegexTimeout);

        public static readonly Regex PhoneRegex = new(
            @"(?<!\d)(?:\+?\d{1,3}[\s\-]?)?(?:\(?\d{3}\)?[\s\-]?)\d{3}[\s\-]?\d{2}[\s\-]?\d{2}(?!\d)",
            RegexOptions.Compiled,
            RegexTimeout);

        public static readonly Regex CardRegex = new(
            @"(?<!\d)\d{4}[\s\-]?\d{4}[\s\-]?\d{4}[\s\-]?\d{4}(?!\d)",
            RegexOptions.Compiled,
            RegexTimeout);

        public static readonly Regex InnRegex = new(
            @"(?i)(ИНН|INN)\s*[:№#]?\s*\d{10,12}",
            RegexOptions.Compiled,
            RegexTimeout);

        public static readonly Regex PassportRegex = new(
            @"(?i)(паспорт|passport)\s*[:№#]?\s*\d{2}\s?\d{2}\s+\d{6}",
            RegexOptions.Compiled,
            RegexTimeout);

        public static readonly Regex DateRegex = new(
            @"\b(?:\d{2}\.\d{2}\.\d{4}|\d{4}-\d{2}-\d{2})\b",
            RegexOptions.Compiled,
            RegexTimeout);

        public static readonly Regex MoneyRegex = new(
            @"(?i)(?:\b\d{1,3}(?:[\s\u00A0]\d{3})*(?:[.,]\d{1,2})?\s?(?:руб\.?|₽|RUB|USD|EUR|\$|€)|(?:\$|€)\s?\d{1,3}(?:[,\s]\d{3})*(?:\.\d{1,2})?)",
            RegexOptions.Compiled,
            RegexTimeout);

        public static readonly Regex UrlRegex = new(
            @"https?://[^\s<>""'\)\]]+",
            RegexOptions.Compiled | RegexOptions.IgnoreCase,
            RegexTimeout);

        public static readonly HashSet<string> StopWords = new(StringComparer.OrdinalIgnoreCase)
        {
            "the", "and", "for", "with", "that", "this", "from", "are", "was", "were", "have", "has", "not", "but", "into", "about", "your", "our", "will",
            "и", "в", "во", "не", "что", "он", "на", "я", "с", "со", "как", "а", "то", "все", "она", "так", "его", "но", "да", "ты", "к", "у", "же",
            "вы", "за", "бы", "по", "только", "ее", "мне", "было", "вот", "от", "меня", "еще", "нет", "о", "из", "ему", "теперь", "когда", "даже",
            "ну", "вдруг", "ли", "если", "уже", "или", "ни", "быть", "был", "него", "до", "вас", "нибудь", "опять", "уж", "вам", "ведь", "там", "потом",
            "себя", "ничего", "ей", "может", "они", "тут", "где", "есть", "надо", "ней", "для", "мы", "тебя", "их", "чем", "была", "сам", "чтоб", "без",
            "будто", "чего", "раз", "тоже", "себе", "под", "будет", "ж", "тогда", "кто", "этот", "того", "потому", "этого", "какой", "совсем", "ним",
            "здесь", "этом", "один", "почти", "мой", "тем", "чтобы", "нее", "сейчас", "были", "куда", "зачем", "всех", "никогда", "можно", "при",
            "наконец", "два", "об", "другой", "хоть", "после", "над", "больше", "тот", "через", "эти", "нас", "про", "всего", "них", "какая", "много"
        };

        public static string[] SplitWords(string text)
        {
            if (string.IsNullOrEmpty(text)) return Array.Empty<string>();
            return text.Split(new[] { ' ', '\r', '\n', '\t' }, StringSplitOptions.RemoveEmptyEntries);
        }

        public static List<string> SplitSentences(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return new List<string>();
            return Regex.Split(text.Trim(), @"(?<=[.!?])\s+|\r?\n+", RegexOptions.None, RegexTimeout)
                .Select(s => s.Trim())
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .ToList();
        }

        public static string CleanWord(string word)
        {
            if (string.IsNullOrEmpty(word)) return string.Empty;
            return Regex.Replace(word, @"[^\p{L}\p{Nd}]", string.Empty, RegexOptions.None, RegexTimeout);
        }
    }
}
