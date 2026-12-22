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
        public const int DefaultMaxPageCount = 30;

        private static readonly Regex DoubleSpaceRegex = new(
            @"[^\r\n] {2,}[^\r\n]",
            RegexOptions.Compiled,
            TimeSpan.FromSeconds(1));

        private static readonly Regex LeadingSectionNumberRegex = new(
            @"^\s*(?:раздел\s+)?(?:\d+(?:\.\d+)*\.?|[IVXLCDM]+\.)\s+",
            RegexOptions.Compiled | RegexOptions.IgnoreCase,
            TimeSpan.FromSeconds(1));

        private static readonly Regex MultiSpaceRegex = new(
            @"\s{2,}",
            RegexOptions.Compiled,
            TimeSpan.FromSeconds(1));

        private static readonly Regex IntroHeadingRegex = new(
            @"^\s*(?:(?<num>\d+(?:\.\d+)*\.?)\s+)?введение(?<dot>\.)?\s*$",
            RegexOptions.Compiled | RegexOptions.IgnoreCase,
            TimeSpan.FromSeconds(1));

        private static readonly Regex NumberedSubsectionRegex = new(
            @"^\s*\d+\.\d+(?:\.\d+)*\.?\s+\S",
            RegexOptions.Compiled,
            TimeSpan.FromSeconds(1));

        private static readonly Regex TopLevelNumberedHeadingRegex = new(
            @"^\s*\d+\.?\s+[А-ЯЁA-Z]",
            RegexOptions.Compiled,
            TimeSpan.FromSeconds(1));

        private static readonly HashSet<string> KnownTopLevelSectionNames = new(StringComparer.OrdinalIgnoreCase)
        {
            "предисловие",
            "содержание",
            "область применения",
            "нормативные ссылки",
            "термины и определения",
            "термины, определения и сокращения",
            "термины, обозначения и сокращения",
            "обозначения и сокращения",
            "основные нормативные положения",
            "основная часть",
            "заключение",
            "библиография",
            "список использованных источников",
            "список литературы",
            "приложение",
            "приложения"
        };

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
            var doc = request.Document;
            bool useDocForTextExtraction = doc != null
                && string.IsNullOrEmpty(request.Text)
                && request.Paragraphs == null;

            string text;
            List<string> paragraphsList;
            int emptyParagraphs;

            if (useDocForTextExtraction)
            {
                var docParagraphs = ExtractOrderedParagraphDtos(doc!);
                paragraphsList = docParagraphs
                    .Where(p => !IsNonTextOnlyParagraph(p))
                    .Select(p => p.Text ?? string.Empty)
                    .ToList();
                text = string.Join("\n", paragraphsList);
                emptyParagraphs = docParagraphs.Count(IsTrulyEmptyParagraph);
            }
            else
            {
                text = request.Text ?? string.Empty;
                paragraphsList = request.Paragraphs
                    ?? text.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.None).ToList();
                emptyParagraphs = paragraphsList.Count(p => string.IsNullOrWhiteSpace(p));
            }

            var words = TextAnalysisHelper.SplitWords(text);
            var issues = new List<string>();
            var detailedIssues = new List<DocumentCheckIssueDto>();
            var missingRequiredSections = new List<string>();

            void AddIssue(string code, string category, string severity, string message, bool canAutoFix)
            {
                issues.Add(message);
                detailedIssues.Add(new DocumentCheckIssueDto
                {
                    Code = code,
                    Category = category,
                    Severity = severity,
                    Message = message,
                    CanAutoFix = canAutoFix
                });
            }

            if (emptyParagraphs > 0)
            {
                AddIssue(
                    "QUALITY_EMPTY_PARAGRAPHS",
                    "Quality",
                    "Warning",
                    $"В документе {DetectedMasculine(emptyParagraphs)} {emptyParagraphs} {Decline(emptyParagraphs, "пустой абзац", "пустых абзаца", "пустых абзацев")}.",
                    canAutoFix: true);
            }

            if (words.Length == 0)
            {
                AddIssue(
                    "QUALITY_NO_WORDS",
                    "Quality",
                    "Warning",
                    "Документ не содержит читаемых слов.",
                    canAutoFix: false);
            }

            int doubleSpaceCount = DoubleSpaceRegex.Matches(text).Count;
            if (doubleSpaceCount > 0)
            {
                AddIssue(
                    "QUALITY_DOUBLE_SPACES",
                    "Quality",
                    "Warning",
                    $"{DetectedMasculine(doubleSpaceCount, capitalize: true)} {doubleSpaceCount} {Decline(doubleSpaceCount, "случай", "случая", "случаев")} множественных пробелов подряд.",
                    canAutoFix: true);
            }

            int trailingSpaceParagraphs = paragraphsList.Count(
                p => !string.IsNullOrWhiteSpace(p) && (p.EndsWith(" ") || p.EndsWith("\t")));
            if (trailingSpaceParagraphs > 0)
            {
                AddIssue(
                    "QUALITY_TRAILING_SPACES",
                    "Quality",
                    "Warning",
                    $"{DetectedMasculine(trailingSpaceParagraphs, capitalize: true)} {trailingSpaceParagraphs} {Decline(trailingSpaceParagraphs, "абзац", "абзаца", "абзацев")} с лишними пробелами в конце строки.",
                    canAutoFix: true);
            }

            var sentences = TextAnalysisHelper.SplitSentences(text);
            int longSentences = sentences.Count(s => TextAnalysisHelper.SplitWords(s).Length > 40);
            if (longSentences > 0)
            {
                AddIssue(
                    "QUALITY_LONG_SENTENCES",
                    "Quality",
                    "Info",
                    $"Обнаружено {longSentences} {Decline(longSentences, "слишком длинное предложение", "слишком длинных предложения", "слишком длинных предложений")} (>40 слов) — рекомендуется разбить для удобства чтения.",
                    canAutoFix: false);
            }

            int emailCount = TextAnalysisHelper.EmailRegex.Matches(text).Count;
            int phoneCount = TextAnalysisHelper.PhoneRegex.Matches(text).Count;
            if (emailCount > 0 || phoneCount > 0)
            {
                AddIssue(
                    "PII_DETECTED",
                    "Pii",
                    "Warning",
                    $"Обнаружены возможные персональные данные ({emailCount} {Decline(emailCount, "адрес эл. почты", "адреса эл. почты", "адресов эл. почты")}, {phoneCount} {Decline(phoneCount, "телефон", "телефона", "телефонов")}) — рекомендуется выполнить обезличивание перед внешней передачей.",
                    canAutoFix: true);
            }

            // Check 1: Page count limit (> 30 pages by default)
            int maxPages = request.MaxPageCount is > 0 ? request.MaxPageCount.Value : DefaultMaxPageCount;
            int effectivePageCount = ResolveEffectivePageCount(request, text);
            bool pageCountExceeded = effectivePageCount > maxPages;
            if (pageCountExceeded)
            {
                AddIssue(
                    "PAGE_LIMIT_EXCEEDED",
                    "PageLimit",
                    "Error",
                    $"Превышен рекомендуемый объём документа: {effectivePageCount} стр. (лимит — не более {maxPages} стр.).",
                    canAutoFix: false);
            }

            // Check 2: Mandatory GOST sections (Settings.StructureConfig.Partitions & RequiredSections)
            var requiredSections = CollectRequiredSections(doc, request.RequiredSections);
            if (requiredSections.Count > 0)
            {
                var candidateHeadings = CollectNormalizedCandidateTexts(doc, paragraphsList);
                foreach (var sectionName in requiredSections)
                {
                    var normalizedExpected = NormalizeSectionHeading(sectionName);
                    if (string.IsNullOrEmpty(normalizedExpected))
                    {
                        continue;
                    }

                    if (!candidateHeadings.Contains(normalizedExpected))
                    {
                        missingRequiredSections.Add(sectionName);
                        AddIssue(
                            "GOST_MISSING_SECTION",
                            "Structure",
                            "Error",
                            $"Отсутствует обязательный раздел структуры ГОСТ: «{sectionName}».",
                            canAutoFix: true);
                    }
                }
            }

            // Check 3: Section "Введение" formatting per GOST
            CheckIntroductionFormatting(doc, paragraphsList, AddIssue);

            int tableCount = request.TableCount ?? CountTables(doc);

            return new DocumentCheckResult
            {
                WordCount = words.Length,
                ParagraphCount = paragraphsList.Count,
                EmptyParagraphCount = emptyParagraphs,
                TableCount = tableCount,
                CharacterCount = text.Length,
                PageCount = effectivePageCount,
                PageCountExceeded = pageCountExceeded,
                MissingRequiredSections = missingRequiredSections,
                DetailedIssues = detailedIssues,
                Issues = issues,
                Summary = $"Проверка документа завершена: {words.Length} {Decline(words.Length, "слово", "слова", "слов")}, {paragraphsList.Count} {Decline(paragraphsList.Count, "абзац", "абзаца", "абзацев")} (пустых: {emptyParagraphs}), {tableCount} {Decline(tableCount, "таблица", "таблицы", "таблиц")}, {effectivePageCount} стр., {issues.Count} {Decline(issues.Count, "замечание", "замечания", "замечаний")}."
            };
        }

        public static DocumentCheckRequest BuildCheckRequestFromDocument(
            DocumentDto doc,
            int? pageCount = null,
            int? maxPageCount = null,
            List<string>? requiredSections = null)
        {
            return new DocumentCheckRequest
            {
                DocumentId = doc.Id,
                PageCount = pageCount,
                MaxPageCount = maxPageCount,
                Document = doc,
                RequiredSections = requiredSections
            };
        }

        internal static List<string> CollectRequiredSections(DocumentDto? doc, List<string>? explicitRequired)
        {
            var result = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (doc?.Settings?.StructureConfig?.Partitions != null)
            {
                foreach (var p in doc.Settings.StructureConfig.Partitions)
                {
                    if (p != null && p.IsRequired && !string.IsNullOrWhiteSpace(p.Name))
                    {
                        var trimmed = p.Name.Trim();
                        if (seen.Add(trimmed))
                        {
                            result.Add(trimmed);
                        }
                    }
                }
            }

            if (explicitRequired != null)
            {
                foreach (var name in explicitRequired)
                {
                    if (!string.IsNullOrWhiteSpace(name))
                    {
                        var trimmed = name.Trim();
                        if (seen.Add(trimmed))
                        {
                            result.Add(trimmed);
                        }
                    }
                }
            }

            return result;
        }

        internal static string NormalizeSectionHeading(string? text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return string.Empty;
            }

            var s = text.Trim();
            s = LeadingSectionNumberRegex.Replace(s, string.Empty);
            s = s.Trim().TrimEnd('.', ':', ';').Trim();
            s = MultiSpaceRegex.Replace(s, " ");
            return s.ToLowerInvariant();
        }

        internal static bool IsTrulyEmptyParagraph(ParagraphDto? p)
        {
            if (p == null) return true;
            if (p.ContentControl != null) return false;
            if (!string.IsNullOrWhiteSpace(p.Text)) return false;

            if (p.Runs != null)
            {
                foreach (var r in p.Runs)
                {
                    if (r == null) continue;
                    if (!string.IsNullOrWhiteSpace(r.Text)) return false;
                    if (r.Image != null && !string.IsNullOrWhiteSpace(r.Image.Base64Data)) return false;
                    if (!string.IsNullOrWhiteSpace(r.MathLatex)) return false;
                    if (!string.IsNullOrWhiteSpace(r.FieldCode)) return false;
                }
            }

            return true;
        }

        internal static bool IsNonTextOnlyParagraph(ParagraphDto? p)
        {
            if (p == null) return false;
            if (!string.IsNullOrWhiteSpace(p.Text)) return false;
            if (p.ContentControl != null) return false;

            if (p.Runs != null && p.Runs.Count > 0)
            {
                bool hasNonText = p.Runs.Any(r =>
                    r != null &&
                    ((r.Image != null && !string.IsNullOrWhiteSpace(r.Image.Base64Data))
                     || !string.IsNullOrWhiteSpace(r.MathLatex)
                     || !string.IsNullOrWhiteSpace(r.FieldCode)));
                bool hasText = p.Runs.Any(r => r != null && !string.IsNullOrWhiteSpace(r.Text));
                return hasNonText && !hasText;
            }

            return false;
        }

        internal static bool TryMatchIntroductionHeading(
            ParagraphDto? para,
            string? rawText,
            out bool hasNumber,
            out bool hasTrailingDot)
        {
            hasNumber = false;
            hasTrailingDot = false;

            var text = (rawText ?? para?.Text ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(text))
            {
                return false;
            }

            var match = IntroHeadingRegex.Match(text);
            if (!match.Success)
            {
                return false;
            }

            hasNumber = match.Groups["num"].Success
                || (para?.ListNumbering != null && (!string.IsNullOrWhiteSpace(para.ListNumbering.DisplayLabel)
                    || !string.IsNullOrWhiteSpace(para.ListNumbering.NumberFormat)));
            hasTrailingDot = match.Groups["dot"].Success;
            return true;
        }

        internal static bool IsHeadingFormatted(ParagraphDto para)
        {
            var style = para.Style ?? string.Empty;
            if (style.Contains("Heading", StringComparison.OrdinalIgnoreCase)
                || style.Contains("Заголовок", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            if (para.OutlineLevel == 1)
            {
                return true;
            }

            if (para.Runs != null && para.Runs.Any(r => r != null && r.Bold == true && !string.IsNullOrWhiteSpace(r.Text)))
            {
                return true;
            }

            return false;
        }

        internal static bool IsTopLevelHeading(ParagraphDto? para, string? rawText)
        {
            var text = (rawText ?? para?.Text ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(text))
            {
                return false;
            }

            // Numbered subsections like "1.1 ..." are NOT top-level headings
            if (NumberedSubsectionRegex.IsMatch(text))
            {
                return false;
            }

            if (para != null)
            {
                if (para.OutlineLevel == 1)
                {
                    return true;
                }

                if (para.OutlineLevel is >= 2)
                {
                    return false;
                }

                var style = para.Style ?? string.Empty;
                if (style.Contains("Heading1", StringComparison.OrdinalIgnoreCase)
                    || style.Contains("Heading 1", StringComparison.OrdinalIgnoreCase)
                    || style.Contains("Заголовок 1", StringComparison.OrdinalIgnoreCase)
                    || style.Contains("Заголовок не для оглавления", StringComparison.OrdinalIgnoreCase)
                    || style.Contains("Заголовок библиографии", StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }

                if (style.Contains("Heading2", StringComparison.OrdinalIgnoreCase)
                    || style.Contains("Heading 2", StringComparison.OrdinalIgnoreCase)
                    || style.Contains("Heading3", StringComparison.OrdinalIgnoreCase)
                    || style.Contains("Heading 3", StringComparison.OrdinalIgnoreCase)
                    || style.Contains("Заголовок 2", StringComparison.OrdinalIgnoreCase)
                    || style.Contains("Заголовок 3", StringComparison.OrdinalIgnoreCase))
                {
                    return false;
                }
            }

            var normalized = NormalizeSectionHeading(text);
            if (KnownTopLevelSectionNames.Contains(normalized))
            {
                return true;
            }

            if (para == null && text.Length <= 100 && TopLevelNumberedHeadingRegex.IsMatch(text))
            {
                return true;
            }

            return false;
        }

        internal static bool IsNumberedSubsection(ParagraphDto? para, string? rawText)
        {
            var text = (rawText ?? para?.Text ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(text))
            {
                return false;
            }

            if (NumberedSubsectionRegex.IsMatch(text))
            {
                return true;
            }

            if (para?.ListNumbering?.DisplayLabel != null && NumberedSubsectionRegex.IsMatch(para.ListNumbering.DisplayLabel + " x"))
            {
                return true;
            }

            return false;
        }

        private sealed class InspectParagraphItem
        {
            public ParagraphDto? Paragraph { get; init; }
            public string Text { get; init; } = string.Empty;
            public bool IsFirstContentBlock { get; init; }
            public bool StartsOnNewPage { get; init; }
        }

        private static void CheckIntroductionFormatting(
            DocumentDto? doc,
            List<string> paragraphsList,
            Action<string, string, string, string, bool> addIssue)
        {
            var items = BuildInspectParagraphItems(doc, paragraphsList);
            if (items.Count == 0)
            {
                return;
            }

            int introIdx = -1;
            bool hasNumber = false;
            bool hasTrailingDot = false;

            for (int i = 0; i < items.Count; i++)
            {
                if (TryMatchIntroductionHeading(items[i].Paragraph, items[i].Text, out hasNumber, out hasTrailingDot))
                {
                    introIdx = i;
                    break;
                }
            }

            if (introIdx < 0)
            {
                return;
            }

            var introItem = items[introIdx];

            // 1. Heading must not contain an ordinal number
            if (hasNumber)
            {
                addIssue(
                    "GOST_INTRO_NUMBERED",
                    "Introduction",
                    "Error",
                    "Заголовок раздела «Введение» не должен иметь порядкового номера по ГОСТ.",
                    true);
            }

            // 2. Heading must not end with a period
            if (hasTrailingDot)
            {
                addIssue(
                    "GOST_INTRO_TRAILING_DOT",
                    "Introduction",
                    "Error",
                    "В конце заголовка раздела «Введение» не ставится точка по ГОСТ.",
                    true);
            }

            // 3. Heading style & starts on a new page (when ParagraphDto metadata is available)
            if (introItem.Paragraph != null)
            {
                if (!IsHeadingFormatted(introItem.Paragraph))
                {
                    addIssue(
                        "GOST_INTRO_STYLE",
                        "Introduction",
                        "Warning",
                        "Заголовок раздела «Введение» должен быть оформлен стилем заголовка (Heading1 / Заголовок 1 или полужирным выделением).",
                        true);
                }

                if (!introItem.IsFirstContentBlock && !introItem.StartsOnNewPage)
                {
                    addIssue(
                        "GOST_INTRO_NEW_PAGE",
                        "Introduction",
                        "Warning",
                        "Раздел «Введение» по ГОСТ должен начинаться с новой страницы.",
                        true);
                }
            }

            // Collect body paragraphs of "Введение" up to the next top-level heading
            var bodyItems = new List<InspectParagraphItem>();
            for (int i = introIdx + 1; i < items.Count; i++)
            {
                if (IsTopLevelHeading(items[i].Paragraph, items[i].Text))
                {
                    break;
                }

                if (!string.IsNullOrWhiteSpace(items[i].Text))
                {
                    bodyItems.Add(items[i]);
                }
            }

            // 4. Section "Введение" must not be empty
            if (bodyItems.Count == 0)
            {
                addIssue(
                    "GOST_INTRO_EMPTY",
                    "Introduction",
                    "Warning",
                    "Раздел «Введение» не должен быть пустым — добавьте содержательный текст раздела.",
                    false);
                return;
            }

            // 5. No numbered subsections inside "Введение"
            if (bodyItems.Any(b => IsNumberedSubsection(b.Paragraph, b.Text)))
            {
                addIssue(
                    "GOST_INTRO_SUBSECTIONS",
                    "Introduction",
                    "Warning",
                    "Внутри раздела «Введение» по ГОСТ не допускаются нумерованные подразделы (например, 1.1).",
                    false);
            }

            // 6. Body formatting per GOST (when DocumentDto is available)
            if (doc != null)
            {
                var bodyParas = bodyItems
                    .Select(b => b.Paragraph)
                    .Where(p => p != null && !IsNonTextOnlyParagraph(p))
                    .Cast<ParagraphDto>()
                    .ToList();

                if (bodyParas.Count > 0)
                {
                    bool alignmentBad = false;
                    bool indentBad = false;
                    bool fontBad = false;
                    bool fontSizeBad = false;

                    string defaultFont = doc.Settings?.Font ?? "Times New Roman";
                    double defaultSize = doc.Settings?.FontSize > 0 ? doc.Settings.FontSize : 12;

                    foreach (var p in bodyParas)
                    {
                        if (!string.Equals(p.Alignment, "Justify", StringComparison.OrdinalIgnoreCase))
                        {
                            alignmentBad = true;
                        }

                        if (!p.FirstLineIndentPt.HasValue || p.FirstLineIndentPt.Value < 30.0 || p.FirstLineIndentPt.Value > 40.0)
                        {
                            indentBad = true;
                        }

                        var textRuns = p.Runs?
                            .Where(r => r != null && !string.IsNullOrWhiteSpace(r.Text) && r.Image == null && string.IsNullOrWhiteSpace(r.MathLatex) && string.IsNullOrWhiteSpace(r.FieldCode))
                            .ToList();

                        if (textRuns != null && textRuns.Count > 0)
                        {
                            foreach (var r in textRuns)
                            {
                                var effFont = string.IsNullOrWhiteSpace(r.FontName) ? defaultFont : r.FontName;
                                if (!string.Equals(effFont, "Times New Roman", StringComparison.OrdinalIgnoreCase))
                                {
                                    fontBad = true;
                                }

                                var effSize = r.FontSize is > 0 ? r.FontSize.Value : defaultSize;
                                if (effSize < 12.0 || effSize > 14.0)
                                {
                                    fontSizeBad = true;
                                }
                            }
                        }
                        else
                        {
                            if (!string.Equals(defaultFont, "Times New Roman", StringComparison.OrdinalIgnoreCase))
                            {
                                fontBad = true;
                            }

                            if (defaultSize < 12.0 || defaultSize > 14.0)
                            {
                                fontSizeBad = true;
                            }
                        }
                    }

                    var mismatches = new List<string>();
                    if (alignmentBad) mismatches.Add("выравнивание по ширине (Justify)");
                    if (indentBad) mismatches.Add("абзацный отступ 1,25 см (30–40 pt)");
                    if (fontBad) mismatches.Add("шрифт Times New Roman");
                    if (fontSizeBad) mismatches.Add("кегль 12–14 pt");

                    if (mismatches.Count > 0)
                    {
                        addIssue(
                            "GOST_INTRO_BODY_FORMAT",
                            "Introduction",
                            "Warning",
                            $"Оформление текста раздела «Введение» не соответствует ГОСТ: требуется {string.Join(", ", mismatches)}.",
                            true);
                    }
                }
            }
        }

        private static List<InspectParagraphItem> BuildInspectParagraphItems(DocumentDto? doc, List<string> paragraphsList)
        {
            var items = new List<InspectParagraphItem>();

            if (doc?.Content?.Blocks != null && doc.Content.Blocks.Count > 0)
            {
                bool seenContent = false;
                bool pendingBreak = false;

                foreach (var block in doc.Content.Blocks)
                {
                    if (block == null) continue;
                    var type = (block.Type ?? "paragraph").ToLowerInvariant();
                    if (type == "pagebreak" || type == "sectionbreak")
                    {
                        pendingBreak = true;
                        continue;
                    }

                    if (type == "paragraph" && block.Paragraph != null)
                    {
                        bool isEmpty = IsTrulyEmptyParagraph(block.Paragraph);
                        bool startsNewPage = pendingBreak || block.Paragraph.PageBreakBefore == true;
                        bool isFirst = !seenContent;

                        items.Add(new InspectParagraphItem
                        {
                            Paragraph = block.Paragraph,
                            Text = block.Paragraph.Text ?? string.Empty,
                            IsFirstContentBlock = isFirst,
                            StartsOnNewPage = startsNewPage
                        });

                        if (!isEmpty)
                        {
                            seenContent = true;
                            pendingBreak = false;
                        }
                    }
                    else if (type == "table" || type == "toc")
                    {
                        seenContent = true;
                        pendingBreak = false;
                    }
                }

                return items;
            }

            if (doc?.Content?.Paragraphs != null && doc.Content.Paragraphs.Count > 0)
            {
                bool seenContent = false;
                foreach (var p in doc.Content.Paragraphs)
                {
                    if (p == null) continue;
                    bool isEmpty = IsTrulyEmptyParagraph(p);
                    items.Add(new InspectParagraphItem
                    {
                        Paragraph = p,
                        Text = p.Text ?? string.Empty,
                        IsFirstContentBlock = !seenContent,
                        StartsOnNewPage = p.PageBreakBefore == true
                    });
                    if (!isEmpty)
                    {
                        seenContent = true;
                    }
                }

                return items;
            }

            bool seenPlain = false;
            foreach (var pText in paragraphsList)
            {
                bool isEmpty = string.IsNullOrWhiteSpace(pText);
                items.Add(new InspectParagraphItem
                {
                    Paragraph = null,
                    Text = pText ?? string.Empty,
                    IsFirstContentBlock = !seenPlain,
                    StartsOnNewPage = false
                });
                if (!isEmpty)
                {
                    seenPlain = true;
                }
            }

            return items;
        }

        private static int ResolveEffectivePageCount(DocumentCheckRequest request, string text)
        {
            if (request.PageCount.HasValue && request.PageCount.Value > 0)
            {
                return request.PageCount.Value;
            }

            int breakBased = 1;
            var doc = request.Document;
            if (doc?.Content?.Blocks != null && doc.Content.Blocks.Count > 0)
            {
                int breaks = 0;
                foreach (var block in doc.Content.Blocks)
                {
                    if (block == null) continue;
                    var type = (block.Type ?? "paragraph").ToLowerInvariant();
                    if (type == "pagebreak" || type == "sectionbreak")
                    {
                        breaks++;
                    }
                    else if (type == "paragraph" && block.Paragraph?.PageBreakBefore == true)
                    {
                        breaks++;
                    }
                }
                breakBased = breaks + 1;
            }
            else if (doc?.Content?.Paragraphs != null && doc.Content.Paragraphs.Count > 0)
            {
                int breaks = doc.Content.Paragraphs.Count(p => p?.PageBreakBefore == true);
                breakBased = breaks + 1;
            }

            int textBased = Math.Max(1, (int)Math.Ceiling(text.Length / 1800.0));
            return Math.Max(breakBased, textBased);
        }

        private static HashSet<string> CollectNormalizedCandidateTexts(DocumentDto? doc, List<string> paragraphsList)
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var p in paragraphsList)
            {
                var norm = NormalizeSectionHeading(p);
                if (!string.IsNullOrEmpty(norm))
                {
                    set.Add(norm);
                }
            }

            if (doc != null)
            {
                foreach (var p in ExtractOrderedParagraphDtos(doc))
                {
                    var norm = NormalizeSectionHeading(p.Text);
                    if (!string.IsNullOrEmpty(norm))
                    {
                        set.Add(norm);
                    }
                }
            }

            return set;
        }

        internal static List<ParagraphDto> ExtractOrderedParagraphDtos(DocumentDto doc)
        {
            var result = new List<ParagraphDto>();
            if (doc.Content?.Blocks != null && doc.Content.Blocks.Count > 0)
            {
                foreach (var block in doc.Content.Blocks)
                {
                    if (block != null &&
                        string.Equals(block.Type ?? "paragraph", "paragraph", StringComparison.OrdinalIgnoreCase) &&
                        block.Paragraph != null)
                    {
                        result.Add(block.Paragraph);
                    }
                }
                return result;
            }

            if (doc.Content?.Paragraphs != null)
            {
                result.AddRange(doc.Content.Paragraphs.Where(p => p != null));
            }

            return result;
        }

        private static int CountTables(DocumentDto? doc)
        {
            if (doc?.Content == null) return 0;
            if (doc.Content.Blocks != null && doc.Content.Blocks.Count > 0)
            {
                return doc.Content.Blocks.Count(b =>
                    b != null &&
                    string.Equals(b.Type, "table", StringComparison.OrdinalIgnoreCase) &&
                    b.Table != null);
            }

            return doc.Content.Tables?.Count ?? 0;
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
