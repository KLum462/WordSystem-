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
                issues.Add($"Found {emptyParagraphs} empty paragraph(s) in document.");
            }

            if (words.Length == 0)
            {
                issues.Add("Document contains no readable words.");
            }

            int doubleSpaceCount = Regex.Matches(text, @"[^\r\n] {2,}[^\r\n]").Count;
            if (doubleSpaceCount > 0)
            {
                issues.Add($"Found {doubleSpaceCount} occurrence(s) of multiple consecutive spaces.");
            }

            int trailingSpaceParagraphs = paragraphsList.Count(
                p => !string.IsNullOrWhiteSpace(p) && (p.EndsWith(" ") || p.EndsWith("\t")));
            if (trailingSpaceParagraphs > 0)
            {
                issues.Add($"Found {trailingSpaceParagraphs} paragraph(s) with trailing whitespace.");
            }

            var sentences = TextAnalysisHelper.SplitSentences(text);
            int longSentences = sentences.Count(s => TextAnalysisHelper.SplitWords(s).Length > 40);
            if (longSentences > 0)
            {
                issues.Add($"Found {longSentences} overly long sentence(s) (>40 words) — consider splitting for readability.");
            }

            int emailCount = TextAnalysisHelper.EmailRegex.Matches(text).Count;
            int phoneCount = TextAnalysisHelper.PhoneRegex.Matches(text).Count;
            if (emailCount > 0 || phoneCount > 0)
            {
                issues.Add($"Potential PII detected ({emailCount} email(s), {phoneCount} phone(s)) — consider running '{AnonymizeOperation.OperationName}' before external sharing.");
            }

            return new DocumentCheckResult
            {
                WordCount = words.Length,
                ParagraphCount = paragraphsList.Count,
                EmptyParagraphCount = emptyParagraphs,
                TableCount = request.TableCount ?? 0,
                CharacterCount = text.Length,
                Issues = issues,
                Summary = $"Document inspection complete: {words.Length} words, {paragraphsList.Count} paragraphs ({emptyParagraphs} empty), {request.TableCount ?? 0} tables, {issues.Count} issue(s)."
            };
        }
    }
}
