using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.RegularExpressions;
using WordClient.Core.Models;
using WordClient.Core.Operations;

namespace WordServer.Api.Services
{
    public sealed class DocumentAutoFixService
    {
        private readonly TextProcessingService _textService;

        private static readonly JsonSerializerOptions CloneJsonOptions = new()
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = false,
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
        };

        private static readonly Regex InlineMultiSpaceRegex = new(
            @"[ \t]{2,}",
            RegexOptions.Compiled,
            TimeSpan.FromSeconds(1));

        public DocumentAutoFixService(TextProcessingService textService)
        {
            _textService = textService ?? throw new ArgumentNullException(nameof(textService));
        }

        public DocumentAutoFixResult AutoFix(DocumentDto sourceDocument, DocumentAutoFixRequest? request = null)
        {
            if (sourceDocument == null)
            {
                throw new ArgumentNullException(nameof(sourceDocument));
            }

            var req = request ?? new DocumentAutoFixRequest();
            var fixedDoc = DeepClone(sourceDocument);
            fixedDoc.Content ??= new DocumentContentDto();
            fixedDoc.Settings ??= new DocumentSettingsDto();
            fixedDoc.Metadata ??= new DocumentMetadataDto();

            var beforeCheck = _textService.InspectDocument(
                TextProcessingService.BuildCheckRequestFromDocument(
                    sourceDocument,
                    req.PageCount,
                    req.MaxPageCount));

            var appliedFixes = new List<string>();

            if (req.FixWhitespaceAndEmptyParagraphs)
            {
                ApplyWhitespaceAndEmptyParagraphFixes(fixedDoc, appliedFixes);
            }

            if (req.FixIntroductionFormatting)
            {
                ApplyIntroductionFormattingFixes(fixedDoc, appliedFixes);
            }

            if (req.AddMissingRequiredSections)
            {
                ApplyMissingRequiredSectionsFixes(fixedDoc, appliedFixes);
            }

            if (req.AnonymizePii)
            {
                ApplyPiiAnonymization(fixedDoc, appliedFixes);
            }

            SynchronizeFlatCollections(fixedDoc);

            var afterCheck = _textService.InspectDocument(
                TextProcessingService.BuildCheckRequestFromDocument(
                    fixedDoc,
                    req.PageCount,
                    req.MaxPageCount));

            int currentVersion = sourceDocument.Metadata?.Version ?? 1;
            var diff = DocumentService.ComputeDocumentDiff(
                sourceDocument,
                fixedDoc,
                fromVersion: currentVersion,
                toVersion: currentVersion + 1);

            return new DocumentAutoFixResult
            {
                DocumentId = sourceDocument.Id ?? string.Empty,
                Applied = false,
                NewVersion = null,
                AppliedFixes = appliedFixes,
                BeforeCheck = beforeCheck,
                AfterCheck = afterCheck,
                Diff = diff,
                FixedDocument = fixedDoc
            };
        }

        private static void ApplyWhitespaceAndEmptyParagraphFixes(DocumentDto doc, List<string> appliedFixes)
        {
            int removedEmptyCount = 0;
            int cleanedTextCount = 0;

            bool useBlocks = doc.Content.Blocks != null && doc.Content.Blocks.Count > 0;
            if (useBlocks)
            {
                var kept = new List<DocumentBlockDto>(doc.Content.Blocks!.Count);
                foreach (var block in doc.Content.Blocks)
                {
                    if (block == null) continue;
                    var type = (block.Type ?? "paragraph").ToLowerInvariant();
                    if (type == "paragraph" && block.Paragraph != null)
                    {
                        if (TextProcessingService.IsTrulyEmptyParagraph(block.Paragraph))
                        {
                            removedEmptyCount++;
                            continue;
                        }

                        if (CleanParagraphWhitespace(block.Paragraph))
                        {
                            cleanedTextCount++;
                        }
                    }
                    else if (type == "table" && block.Table != null)
                    {
                        cleanedTextCount += CleanTableWhitespace(block.Table);
                    }

                    kept.Add(block);
                }

                doc.Content.Blocks = kept;
            }
            else
            {
                if (doc.Content.Paragraphs != null)
                {
                    var keptParas = new List<ParagraphDto>(doc.Content.Paragraphs.Count);
                    foreach (var p in doc.Content.Paragraphs)
                    {
                        if (p == null) continue;
                        if (TextProcessingService.IsTrulyEmptyParagraph(p))
                        {
                            removedEmptyCount++;
                            continue;
                        }

                        if (CleanParagraphWhitespace(p))
                        {
                            cleanedTextCount++;
                        }

                        keptParas.Add(p);
                    }

                    doc.Content.Paragraphs = keptParas;
                }

                if (doc.Content.Tables != null)
                {
                    foreach (var table in doc.Content.Tables)
                    {
                        if (table != null)
                        {
                            cleanedTextCount += CleanTableWhitespace(table);
                        }
                    }
                }
            }

            if (removedEmptyCount > 0)
            {
                appliedFixes.Add($"Удалено пустых абзацев: {removedEmptyCount}");
            }

            if (cleanedTextCount > 0)
            {
                appliedFixes.Add($"Устранены множественные и хвостовые пробелы (исправлено элементов: {cleanedTextCount})");
            }
        }

        private static bool CleanParagraphWhitespace(ParagraphDto p)
        {
            bool changed = false;

            if (p.Runs != null && p.Runs.Count > 0)
            {
                var textRunIndices = new List<int>();
                for (int i = 0; i < p.Runs.Count; i++)
                {
                    var r = p.Runs[i];
                    if (r != null && IsEditableTextRun(r))
                    {
                        textRunIndices.Add(i);
                    }
                }

                bool prevEndedWithSpace = false;
                for (int k = 0; k < textRunIndices.Count; k++)
                {
                    var run = p.Runs[textRunIndices[k]];
                    var original = run.Text ?? string.Empty;
                    var cleaned = InlineMultiSpaceRegex.Replace(original, " ");

                    if (prevEndedWithSpace && cleaned.StartsWith(" ", StringComparison.Ordinal))
                    {
                        cleaned = cleaned.TrimStart(' ', '\t');
                    }

                    // Trim trailing spaces on the last textual run that has content (or all trailing empty-space runs after it)
                    bool hasSubsequentNonEmptyText = false;
                    for (int m = k + 1; m < textRunIndices.Count; m++)
                    {
                        if (!string.IsNullOrWhiteSpace(p.Runs[textRunIndices[m]].Text))
                        {
                            hasSubsequentNonEmptyText = true;
                            break;
                        }
                    }

                    if (!hasSubsequentNonEmptyText)
                    {
                        cleaned = cleaned.TrimEnd(' ', '\t');
                    }

                    if (!string.Equals(original, cleaned, StringComparison.Ordinal))
                    {
                        run.Text = cleaned;
                        changed = true;
                    }

                    prevEndedWithSpace = cleaned.EndsWith(" ", StringComparison.Ordinal);
                }
            }

            if (!string.IsNullOrEmpty(p.Text))
            {
                var cleanedText = CleanInlineSpaces(p.Text);
                if (!string.Equals(p.Text, cleanedText, StringComparison.Ordinal))
                {
                    p.Text = cleanedText;
                    changed = true;
                }
            }

            return changed;
        }

        private static int CleanTableWhitespace(TableDto table)
        {
            int count = 0;
            if (table.StructuredRows != null && table.StructuredRows.Count > 0)
            {
                foreach (var row in table.StructuredRows)
                {
                    if (row?.Cells == null) continue;
                    foreach (var cell in row.Cells)
                    {
                        if (cell?.Paragraphs == null) continue;
                        foreach (var p in cell.Paragraphs)
                        {
                            if (p != null && CleanParagraphWhitespace(p))
                            {
                                count++;
                            }
                        }
                    }
                }
            }
            else if (table.Rows != null)
            {
                for (int r = 0; r < table.Rows.Count; r++)
                {
                    var row = table.Rows[r];
                    if (row == null) continue;
                    for (int c = 0; c < row.Count; c++)
                    {
                        var orig = row[c] ?? string.Empty;
                        var cleaned = CleanInlineSpaces(orig);
                        if (!string.Equals(orig, cleaned, StringComparison.Ordinal))
                        {
                            row[c] = cleaned;
                            count++;
                        }
                    }
                }
            }

            return count;
        }

        private static string CleanInlineSpaces(string text)
        {
            if (string.IsNullOrEmpty(text)) return text;

            var lines = text.Split('\n');
            for (int i = 0; i < lines.Length; i++)
            {
                bool hasCr = lines[i].EndsWith("\r", StringComparison.Ordinal);
                var core = hasCr ? lines[i].Substring(0, lines[i].Length - 1) : lines[i];
                core = InlineMultiSpaceRegex.Replace(core, " ").TrimEnd(' ', '\t');
                lines[i] = hasCr ? core + "\r" : core;
            }

            return string.Join("\n", lines);
        }

        private static void ApplyIntroductionFormattingFixes(DocumentDto doc, List<string> appliedFixes)
        {
            var entries = ExtractParagraphEntries(doc);
            if (entries.Count == 0)
            {
                return;
            }

            int introIdx = -1;
            bool hasNumber = false;
            bool hasTrailingDot = false;

            for (int i = 0; i < entries.Count; i++)
            {
                if (TextProcessingService.TryMatchIntroductionHeading(entries[i].Paragraph, entries[i].Paragraph.Text, out hasNumber, out hasTrailingDot))
                {
                    introIdx = i;
                    break;
                }
            }

            if (introIdx < 0)
            {
                return;
            }

            var introEntry = entries[introIdx];
            var introPara = introEntry.Paragraph;
            bool headingTextChanged = false;
            bool headingStyleChanged = false;
            bool pageBreakFixed = false;
            int bodyFormattedCount = 0;

            // 1. Clean heading text ("1. Введение." -> "Введение") and strip ListNumbering
            if (hasNumber || hasTrailingDot || introPara.ListNumbering != null)
            {
                ReplaceParagraphTextPreservingStyle(introPara, "Введение");
                introPara.ListNumbering = null;
                headingTextChanged = true;
            }

            // 2. Ensure Heading1 style & OutlineLevel = 1
            if (!string.Equals(introPara.Style, "Heading1", StringComparison.OrdinalIgnoreCase) || introPara.OutlineLevel != 1)
            {
                introPara.Style = "Heading1";
                introPara.OutlineLevel = 1;
                headingStyleChanged = true;
            }

            // 3. Start on a new page if not the first content block
            if (!introEntry.IsFirstContentBlock && !introEntry.PrecededByBreak && introPara.PageBreakBefore != true)
            {
                introPara.PageBreakBefore = true;
                pageBreakFixed = true;
            }

            // 4. Format body paragraphs of "Введение" per GOST
            string defaultFont = doc.Settings?.Font ?? "Times New Roman";
            double defaultSize = doc.Settings?.FontSize > 0 ? doc.Settings.FontSize : 12;

            for (int i = introIdx + 1; i < entries.Count; i++)
            {
                var para = entries[i].Paragraph;
                if (TextProcessingService.IsTopLevelHeading(para, para.Text))
                {
                    break;
                }

                if (TextProcessingService.IsTrulyEmptyParagraph(para) || TextProcessingService.IsNonTextOnlyParagraph(para))
                {
                    continue;
                }

                bool paraChanged = false;

                if (!string.Equals(para.Alignment, "Justify", StringComparison.OrdinalIgnoreCase))
                {
                    para.Alignment = "Justify";
                    paraChanged = true;
                }

                if (!para.FirstLineIndentPt.HasValue || para.FirstLineIndentPt.Value < 30.0 || para.FirstLineIndentPt.Value > 40.0)
                {
                    para.FirstLineIndentPt = 35.4;
                    paraChanged = true;
                }

                if (!para.LineSpacingMultiple.HasValue || para.LineSpacingMultiple.Value < 1.0 || para.LineSpacingMultiple.Value > 1.5)
                {
                    para.LineSpacingMultiple = 1.5;
                    paraChanged = true;
                }

                var textRuns = para.Runs?.Where(r => r != null && IsEditableTextRun(r) && !string.IsNullOrWhiteSpace(r.Text)).ToList();
                if (textRuns != null && textRuns.Count > 0)
                {
                    foreach (var r in textRuns)
                    {
                        var effFont = string.IsNullOrWhiteSpace(r.FontName) ? defaultFont : r.FontName;
                        if (!string.Equals(effFont, "Times New Roman", StringComparison.OrdinalIgnoreCase))
                        {
                            r.FontName = "Times New Roman";
                            paraChanged = true;
                        }

                        var effSize = r.FontSize is > 0 ? r.FontSize.Value : defaultSize;
                        if (effSize < 12.0 || effSize > 14.0)
                        {
                            r.FontSize = 14.0;
                            paraChanged = true;
                        }
                    }
                }
                else
                {
                    bool fontBad = !string.Equals(defaultFont, "Times New Roman", StringComparison.OrdinalIgnoreCase);
                    bool sizeBad = defaultSize < 12.0 || defaultSize > 14.0;
                    if (fontBad || sizeBad)
                    {
                        para.Runs ??= new List<TextRunDto>();
                        para.Runs.Add(new TextRunDto
                        {
                            Text = para.Text ?? string.Empty,
                            FontName = "Times New Roman",
                            FontSize = 14.0
                        });
                        paraChanged = true;
                    }
                }

                if (paraChanged)
                {
                    bodyFormattedCount++;
                }
            }

            if (headingTextChanged)
            {
                appliedFixes.Add("Заголовок раздела «Введение» очищен от нумерации и точки в конце по ГОСТ");
            }

            if (headingStyleChanged || pageBreakFixed)
            {
                var parts = new List<string>();
                if (headingStyleChanged) parts.Add("стиль Heading1");
                if (pageBreakFixed) parts.Add("начало с новой страницы");
                appliedFixes.Add($"Оформлен заголовок «Введение» по ГОСТ ({string.Join(", ", parts)})");
            }

            if (bodyFormattedCount > 0)
            {
                appliedFixes.Add($"Приведено к ГОСТ оформление текста раздела «Введение» (абзацев: {bodyFormattedCount})");
            }
        }

        private static void ApplyMissingRequiredSectionsFixes(DocumentDto doc, List<string> appliedFixes)
        {
            var requiredSections = TextProcessingService.CollectRequiredSections(doc, null);
            if (requiredSections.Count == 0)
            {
                return;
            }

            var existingNormalized = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var p in TextProcessingService.ExtractOrderedParagraphDtos(doc))
            {
                var norm = TextProcessingService.NormalizeSectionHeading(p.Text);
                if (!string.IsNullOrEmpty(norm))
                {
                    existingNormalized.Add(norm);
                }
            }

            bool useBlocks = doc.Content.Blocks != null && doc.Content.Blocks.Count > 0;

            foreach (var sectionName in requiredSections)
            {
                var normExpected = TextProcessingService.NormalizeSectionHeading(sectionName);
                if (string.IsNullOrEmpty(normExpected) || existingNormalized.Contains(normExpected))
                {
                    continue;
                }

                var headingPara = new ParagraphDto
                {
                    Style = "Heading1",
                    OutlineLevel = 1,
                    PageBreakBefore = true,
                    Text = sectionName,
                    Runs = new List<TextRunDto>
                    {
                        new TextRunDto
                        {
                            Text = sectionName,
                            Bold = true,
                            FontName = "Times New Roman",
                            FontSize = 14.0
                        }
                    }
                };

                var bodyPara = new ParagraphDto
                {
                    Style = "Normal",
                    Alignment = "Justify",
                    FirstLineIndentPt = 35.4,
                    LineSpacingMultiple = 1.5,
                    Text = $"[Требуется заполнить раздел «{sectionName}»]"
                };

                if (useBlocks)
                {
                    doc.Content.Blocks!.Add(new DocumentBlockDto { Type = "paragraph", Paragraph = headingPara });
                    doc.Content.Blocks.Add(new DocumentBlockDto { Type = "paragraph", Paragraph = bodyPara });
                }
                else
                {
                    doc.Content.Paragraphs ??= new List<ParagraphDto>();
                    doc.Content.Paragraphs.Add(headingPara);
                    doc.Content.Paragraphs.Add(bodyPara);
                }

                existingNormalized.Add(normExpected);
                appliedFixes.Add($"Добавлен обязательный раздел ГОСТ: «{sectionName}»");
            }
        }

        private static void ApplyPiiAnonymization(DocumentDto doc, List<string> appliedFixes)
        {
            var anonymizer = new AnonymizeOperation();
            int anonymizedCount = 0;

            bool useBlocks = doc.Content.Blocks != null && doc.Content.Blocks.Count > 0;
            if (useBlocks)
            {
                foreach (var block in doc.Content.Blocks!)
                {
                    if (block == null) continue;
                    var type = (block.Type ?? "paragraph").ToLowerInvariant();
                    if (type == "paragraph" && block.Paragraph != null)
                    {
                        if (AnonymizeParagraph(block.Paragraph, anonymizer))
                        {
                            anonymizedCount++;
                        }
                    }
                    else if (type == "table" && block.Table != null)
                    {
                        anonymizedCount += AnonymizeTable(block.Table, anonymizer);
                    }
                }
            }
            else
            {
                if (doc.Content.Paragraphs != null)
                {
                    foreach (var p in doc.Content.Paragraphs)
                    {
                        if (p != null && AnonymizeParagraph(p, anonymizer))
                        {
                            anonymizedCount++;
                        }
                    }
                }

                if (doc.Content.Tables != null)
                {
                    foreach (var table in doc.Content.Tables)
                    {
                        if (table != null)
                        {
                            anonymizedCount += AnonymizeTable(table, anonymizer);
                        }
                    }
                }
            }

            if (anonymizedCount > 0)
            {
                appliedFixes.Add($"Обезличены персональные данные (исправлено фрагментов: {anonymizedCount})");
            }
        }

        private static bool AnonymizeParagraph(ParagraphDto p, AnonymizeOperation anonymizer)
        {
            bool changed = false;

            if (!string.IsNullOrEmpty(p.Text))
            {
                var masked = anonymizer.Process(p.Text);
                if (!string.Equals(p.Text, masked, StringComparison.Ordinal))
                {
                    p.Text = masked;
                    changed = true;
                }
            }

            if (p.Runs != null && p.Runs.Count > 0)
            {
                foreach (var r in p.Runs)
                {
                    if (r == null || !IsEditableTextRun(r) || string.IsNullOrEmpty(r.Text)) continue;
                    var masked = anonymizer.Process(r.Text);
                    if (!string.Equals(r.Text, masked, StringComparison.Ordinal))
                    {
                        r.Text = masked;
                        changed = true;
                    }
                }
            }

            return changed;
        }

        private static int AnonymizeTable(TableDto table, AnonymizeOperation anonymizer)
        {
            int count = 0;
            if (table.StructuredRows != null && table.StructuredRows.Count > 0)
            {
                foreach (var row in table.StructuredRows)
                {
                    if (row?.Cells == null) continue;
                    foreach (var cell in row.Cells)
                    {
                        if (cell?.Paragraphs == null) continue;
                        foreach (var p in cell.Paragraphs)
                        {
                            if (p != null && AnonymizeParagraph(p, anonymizer))
                            {
                                count++;
                            }
                        }
                    }
                }
            }
            else if (table.Rows != null)
            {
                for (int r = 0; r < table.Rows.Count; r++)
                {
                    var row = table.Rows[r];
                    if (row == null) continue;
                    for (int c = 0; c < row.Count; c++)
                    {
                        var orig = row[c] ?? string.Empty;
                        var masked = anonymizer.Process(orig);
                        if (!string.Equals(orig, masked, StringComparison.Ordinal))
                        {
                            row[c] = masked;
                            count++;
                        }
                    }
                }
            }

            return count;
        }

        private static void ReplaceParagraphTextPreservingStyle(ParagraphDto p, string newText)
        {
            p.Text = newText;

            if (p.Runs == null || p.Runs.Count == 0)
            {
                return;
            }

            var preservedSpecial = new List<TextRunDto>();
            TextRunDto? templateRun = null;

            foreach (var r in p.Runs)
            {
                if (r == null) continue;
                if (!IsEditableTextRun(r))
                {
                    preservedSpecial.Add(r);
                }
                else if (templateRun == null)
                {
                    templateRun = r;
                }
            }

            var nextRuns = new List<TextRunDto>(preservedSpecial);
            var textRun = templateRun != null
                ? new TextRunDto
                {
                    Text = newText,
                    FontName = templateRun.FontName,
                    FontSize = templateRun.FontSize,
                    Bold = templateRun.Bold,
                    Italic = templateRun.Italic,
                    Underline = templateRun.Underline,
                    AllCaps = templateRun.AllCaps,
                    ColorHex = templateRun.ColorHex,
                    LetterSpacingPt = templateRun.LetterSpacingPt
                }
                : new TextRunDto { Text = newText };
            nextRuns.Add(textRun);
            p.Runs = nextRuns;
        }

        private static bool IsEditableTextRun(TextRunDto run)
        {
            if (run.Image != null && !string.IsNullOrWhiteSpace(run.Image.Base64Data)) return false;
            if (!string.IsNullOrWhiteSpace(run.MathLatex)) return false;
            if (!string.IsNullOrWhiteSpace(run.FieldCode)) return false;
            return true;
        }

        private static void SynchronizeFlatCollections(DocumentDto doc)
        {
            if (doc.Content.Blocks != null && doc.Content.Blocks.Count > 0)
            {
                var flatParas = new List<ParagraphDto>();
                var flatTables = new List<TableDto>();

                foreach (var blk in doc.Content.Blocks)
                {
                    if (blk == null) continue;
                    var type = (blk.Type ?? "paragraph").ToLowerInvariant();
                    if (type == "paragraph" && blk.Paragraph != null)
                    {
                        if (!TextProcessingService.IsTrulyEmptyParagraph(blk.Paragraph) || blk.Paragraph.ContentControl != null)
                        {
                            flatParas.Add(blk.Paragraph);
                        }
                    }
                    else if (type == "table" && blk.Table != null)
                    {
                        SyncTablePlainRows(blk.Table);
                        flatTables.Add(blk.Table);
                    }
                }

                doc.Content.Paragraphs = flatParas;
                doc.Content.Tables = flatTables;
            }
            else if (doc.Content.Tables != null)
            {
                foreach (var tbl in doc.Content.Tables)
                {
                    if (tbl != null)
                    {
                        SyncTablePlainRows(tbl);
                    }
                }
            }
        }

        private static void SyncTablePlainRows(TableDto table)
        {
            if (table.StructuredRows == null || table.StructuredRows.Count == 0)
            {
                return;
            }

            table.Rows = table.StructuredRows.Select(row =>
                (row.Cells ?? new List<TableCellDto>()).Select(cell =>
                    string.Join("\n", (cell.Paragraphs ?? new List<ParagraphDto>())
                        .Select(p => p.Text ?? string.Empty)
                        .Where(t => !string.IsNullOrWhiteSpace(t)))
                ).ToList()
            ).ToList();
        }

        private sealed class ParagraphEntry
        {
            public ParagraphDto Paragraph { get; init; } = null!;
            public bool IsFirstContentBlock { get; init; }
            public bool PrecededByBreak { get; init; }
        }

        private static List<ParagraphEntry> ExtractParagraphEntries(DocumentDto doc)
        {
            var entries = new List<ParagraphEntry>();

            if (doc.Content.Blocks != null && doc.Content.Blocks.Count > 0)
            {
                bool seenContent = false;
                bool pendingBreak = false;

                foreach (var blk in doc.Content.Blocks)
                {
                    if (blk == null) continue;
                    var type = (blk.Type ?? "paragraph").ToLowerInvariant();
                    if (type == "pagebreak" || type == "sectionbreak")
                    {
                        pendingBreak = true;
                        continue;
                    }

                    if (type == "paragraph" && blk.Paragraph != null)
                    {
                        bool isEmpty = TextProcessingService.IsTrulyEmptyParagraph(blk.Paragraph);
                        entries.Add(new ParagraphEntry
                        {
                            Paragraph = blk.Paragraph,
                            IsFirstContentBlock = !seenContent,
                            PrecededByBreak = pendingBreak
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

                return entries;
            }

            if (doc.Content.Paragraphs != null)
            {
                bool seenContent = false;
                foreach (var p in doc.Content.Paragraphs)
                {
                    if (p == null) continue;
                    bool isEmpty = TextProcessingService.IsTrulyEmptyParagraph(p);
                    entries.Add(new ParagraphEntry
                    {
                        Paragraph = p,
                        IsFirstContentBlock = !seenContent,
                        PrecededByBreak = false
                    });
                    if (!isEmpty)
                    {
                        seenContent = true;
                    }
                }
            }

            return entries;
        }

        private static DocumentDto DeepClone(DocumentDto doc)
        {
            var json = JsonSerializer.Serialize(doc, CloneJsonOptions);
            return JsonSerializer.Deserialize<DocumentDto>(json, CloneJsonOptions) ?? new DocumentDto();
        }
    }
}
