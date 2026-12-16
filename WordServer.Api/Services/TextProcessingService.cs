using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using WordClient.Core.Models;
using WordClient.Core.Operations;

namespace WordServer.Api.Services
{
    public class TextProcessingService
    {
        private static readonly Regex DoubleSpaceRegex = new(
            @"[^\r\n] {2,}[^\r\n]",
            RegexOptions.Compiled,
            TimeSpan.FromSeconds(1));

        public static bool TryGetOperation(TextProcessRequest request, out IOperation operation, out string error) =>
            TextOperations.TryGetOperation(request.Operation, out operation, out error);

        public static bool TryGetOperation(DocumentProcessRequest request, out IOperation operation, out string error) =>
            TextOperations.TryGetOperation(request.Operation, out operation, out error);

        public bool TryProcess(string text, string? rawOperation, out string result, out string error)
        {
            if (!TextOperations.TryGetOperation(rawOperation, out var operation, out error))
            {
                result = string.Empty;
                return false;
            }

            return TryProcess(text, operation, out result, out error);
        }

        public bool TryProcess(string text, IOperation operation, out string result, out string error)
        {
            error = string.Empty;
            result = operation.Process(text);
            return true;
        }

        public DocumentCheckResult InspectDocument(DocumentCheckRequest request)
        {
            var text = request.Text ?? string.Empty;
            var paragraphsList = request.Paragraphs
                ?? text.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.None).ToList();
            var words = TextAnalysisHelper.SplitWords(text);

            int emptyParagraphs = paragraphsList.Count(p => string.IsNullOrWhiteSpace(p));
            var issues = new List<string>();

            if (emptyParagraphs > 0)
            {
                issues.Add($"В документе {DetectedMasculine(emptyParagraphs)} {emptyParagraphs} {Decline(emptyParagraphs, "пустой абзац", "пустых абзаца", "пустых абзацев")}.");
            }

            if (words.Length == 0)
            {
                issues.Add("Документ не содержит читаемых слов.");
            }

            int doubleSpaceCount = DoubleSpaceRegex.Matches(text).Count;
            if (doubleSpaceCount > 0)
            {
                issues.Add($"{DetectedMasculine(doubleSpaceCount, capitalize: true)} {doubleSpaceCount} {Decline(doubleSpaceCount, "случай", "случая", "случаев")} множественных пробелов подряд.");
            }

            int trailingSpaceParagraphs = paragraphsList.Count(
                p => !string.IsNullOrWhiteSpace(p) && (p.EndsWith(" ") || p.EndsWith("\t")));
            if (trailingSpaceParagraphs > 0)
            {
                issues.Add($"{DetectedMasculine(trailingSpaceParagraphs, capitalize: true)} {trailingSpaceParagraphs} {Decline(trailingSpaceParagraphs, "абзац", "абзаца", "абзацев")} с лишними пробелами в конце строки.");
            }

            var sentences = TextAnalysisHelper.SplitSentences(text);
            int longSentences = sentences.Count(s => TextAnalysisHelper.SplitWords(s).Length > 40);
            if (longSentences > 0)
            {
                issues.Add($"Обнаружено {longSentences} {Decline(longSentences, "слишком длинное предложение", "слишком длинных предложения", "слишком длинных предложений")} (>40 слов) — рекомендуется разбить для удобства чтения.");
            }

            int emailCount = TextAnalysisHelper.EmailRegex.Matches(text).Count;
            int phoneCount = TextAnalysisHelper.PhoneRegex.Matches(text).Count;
            if (emailCount > 0 || phoneCount > 0)
            {
                issues.Add($"Обнаружены возможные персональные данные ({emailCount} {Decline(emailCount, "адрес эл. почты", "адреса эл. почты", "адресов эл. почты")}, {phoneCount} {Decline(phoneCount, "телефон", "телефона", "телефонов")}) — рекомендуется выполнить обезличивание перед внешней передачей.");
            }

            int tableCount = request.TableCount ?? 0;

            return new DocumentCheckResult
            {
                WordCount = words.Length,
                ParagraphCount = paragraphsList.Count,
                EmptyParagraphCount = emptyParagraphs,
                TableCount = tableCount,
                CharacterCount = text.Length,
                Issues = issues,
                Summary = $"Проверка документа завершена: {words.Length} {Decline(words.Length, "слово", "слова", "слов")}, {paragraphsList.Count} {Decline(paragraphsList.Count, "абзац", "абзаца", "абзацев")} (пустых: {emptyParagraphs}), {tableCount} {Decline(tableCount, "таблица", "таблицы", "таблиц")}, {issues.Count} {Decline(issues.Count, "замечание", "замечания", "замечаний")}."
            };
        }

        private static string Decline(int count, string one, string few, string many)
        {
            int abs = Math.Abs(count);
            int mod100 = abs % 100;
            if (mod100 >= 11 && mod100 <= 14)
            {
                return many;
            }

            return (abs % 10) switch
            {
                1 => one,
                2 or 3 or 4 => few,
                _ => many
            };
        }

        private static string DetectedMasculine(int count, bool capitalize = false)
        {
            int abs = Math.Abs(count);
            bool isSingular = abs % 10 == 1 && abs % 100 != 11;
            if (capitalize)
            {
                return isSingular ? "Обнаружен" : "Обнаружено";
            }

            return isSingular ? "обнаружен" : "обнаружено";
        }
    }
}
