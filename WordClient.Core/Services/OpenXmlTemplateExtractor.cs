using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using WordClient.Core.Models;

namespace WordClient.Core.Services
{
    /// <summary>
    /// Extracts a rich, lossless JSON document/template representation directly from OpenXML (.dotx / .docx) files.
    /// Designed to accurately preserve complex templates such as GOST standards (sections, margins, headers/footers,
    /// custom styles, multilevel numbering, ordered blocks, content controls, TOC, merged cells, cell borders, images).
    /// </summary>
    public static class OpenXmlTemplateExtractor
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace Pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        private static readonly XNamespace Dc = "http://purl.org/dc/elements/1.1/";
        private static readonly XNamespace DcTerms = "http://purl.org/dc/terms/";

        private sealed class RawStyleInfo
        {
            public string StyleId { get; set; } = string.Empty;
            public string Name { get; set; } = string.Empty;
            public string? BasedOnId { get; set; }
            public string Type { get; set; } = "paragraph";
            public bool IsDefault { get; set; }
            public int? OutlineLevel { get; set; }
            public string? FontName { get; set; }
            public double? FontSize { get; set; }
            public bool? Bold { get; set; }
            public bool? Italic { get; set; }
            public bool? Underline { get; set; }
            public bool? AllCaps { get; set; }
            public string? ColorHex { get; set; }
            public string? Alignment { get; set; }
            public double? FirstLineIndentPt { get; set; }
            public double? LeftIndentPt { get; set; }
            public double? RightIndentPt { get; set; }
            public double? SpaceBeforePt { get; set; }
            public double? SpaceAfterPt { get; set; }
            public double? LineSpacingMultiple { get; set; }
            public bool? PageBreakBefore { get; set; }
            public bool? KeepWithNext { get; set; }
            public bool? KeepLinesTogether { get; set; }
            public string? NumId { get; set; }
            public int NumLevel { get; set; }
        }

        private sealed class NumberingLevelInfo
        {
            public string? NumberFormat { get; set; }
            public string? LevelText { get; set; }
        }

        public static DocumentDto ExtractDocumentFromFile(string filePath, string? overrideId = null, string? overrideTitle = null)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                throw new FileNotFoundException($"Template/document file was not found: {filePath}", filePath);
            }

            using var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            return ExtractDocumentFromStream(stream, Path.GetFileName(filePath), overrideId, overrideTitle);
        }

        public static TemplateDto ExtractTemplateFromFile(string filePath, string? overrideId = null, string? overrideName = null, string? description = null, int? categoryId = null)
        {
            var doc = ExtractDocumentFromFile(filePath, overrideId, overrideName);
            return new TemplateDto
            {
                Id = overrideId ?? $"tpl-{DateTime.UtcNow:yyyyMMdd-HHmmss}",
                Name = !string.IsNullOrWhiteSpace(overrideName) ? overrideName! : doc.Title,
                Description = !string.IsNullOrWhiteSpace(description) ? description : doc.Metadata.Description,
                CategoryId = categoryId,
                Content = doc.Content,
                Settings = doc.Settings,
                Metadata = doc.Metadata,
                CreatedAt = DateTime.UtcNow
            };
        }

        public static DocumentDto ExtractDocumentFromStream(
            Stream stream,
            string? sourceFileName = null,
            string? overrideId = null,
            string? overrideTitle = null)
        {
            if (stream == null) throw new ArgumentNullException(nameof(stream));

            using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);

            var docXml = LoadXmlEntry(archive, "word/document.xml")
                ?? throw new InvalidDataException("Invalid .docx/.dotx archive: missing word/document.xml.");
            var stylesXml = LoadXmlEntry(archive, "word/styles.xml");
            var numberingXml = LoadXmlEntry(archive, "word/numbering.xml");
            var relsXml = LoadXmlEntry(archive, "word/_rels/document.xml.rels");
            var coreXml = LoadXmlEntry(archive, "docProps/core.xml");

            var rels = ParseRelationships(relsXml);
            var numberingMap = ParseNumbering(numberingXml);
            var (stylesById, defaultFont, defaultFontSize) = ParseStyles(stylesXml);
            var structureConfig = ParseStructureConfig(archive);

            var body = docXml.Root?.Element(W + "body")
                ?? throw new InvalidDataException("Invalid word/document.xml: missing w:body.");

            var blocks = new List<DocumentBlockDto>();
            var flatParagraphs = new List<ParagraphDto>();
            var flatTables = new List<TableDto>();
            var usedStyleIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // Track section properties across document
            var sectionProps = new List<(SectionBreakDto? BreakBlock, XElement SectPr)>();
            bool insideTocField = false;
            TableOfContentsDto? activeToc = null;
            int tableCounter = 0;

            foreach (var child in body.Elements())
            {
                if (child.Name == W + "sectPr")
                {
                    sectionProps.Add((null, child));
                    continue;
                }

                if (child.Name == W + "p" || child.Name == W + "sdt")
                {
                    var unwrapped = UnwrapParagraphAndSdt(child);
                    foreach (var (pElem, sdtInfo) in unwrapped)
                    {
                        var sectPr = pElem.Element(W + "pPr")?.Element(W + "sectPr");

                        // Check TOC field boundaries
                        var instrTexts = pElem.Descendants(W + "instrText")
                            .Select(e => e.Value.Trim())
                            .Where(v => !string.IsNullOrWhiteSpace(v))
                            .ToList();
                        var fldChars = pElem.Descendants(W + "fldChar")
                            .Select(e => (string?)e.Attribute(W + "fldCharType"))
                            .Where(v => !string.IsNullOrWhiteSpace(v))
                            .ToList();

                        var tocInstr = instrTexts.FirstOrDefault(i => i.StartsWith("TOC", StringComparison.OrdinalIgnoreCase));
                        if (tocInstr != null)
                        {
                            insideTocField = true;
                            activeToc = ParseTocInstruction(tocInstr);
                            blocks.Add(new DocumentBlockDto
                            {
                                Type = "toc",
                                Toc = activeToc
                            });

                            var sampleText = ExtractPlainParagraphText(pElem);
                            if (!string.IsNullOrWhiteSpace(sampleText))
                            {
                                activeToc.SampleEntries ??= new List<string>();
                                activeToc.SampleEntries.Add(sampleText);
                            }

                            if (IsFieldClosedInSameParagraph(pElem, tocInstr))
                            {
                                insideTocField = false;
                                activeToc = null;
                            }

                            if (sectPr != null)
                            {
                                var breakBlock = new SectionBreakDto { BreakType = ParseSectionBreakType(sectPr) };
                                blocks.Add(new DocumentBlockDto { Type = "sectionBreak", SectionBreak = breakBlock });
                                sectionProps.Add((breakBlock, sectPr));
                            }
                            continue;
                        }

                        if (insideTocField)
                        {
                            var pStyleId = (string?)pElem.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val");
                            var pStyleName = ResolveStyleName(pStyleId, stylesById);
                            var sampleText = ExtractPlainParagraphText(pElem);
                            bool looksLikeToc = pStyleName.StartsWith("toc", StringComparison.OrdinalIgnoreCase)
                                                || instrTexts.Any(i => i.StartsWith("PAGEREF", StringComparison.OrdinalIgnoreCase));

                            if (looksLikeToc)
                            {
                                if (activeToc != null && !string.IsNullOrWhiteSpace(sampleText))
                                {
                                    activeToc.SampleEntries ??= new List<string>();
                                    activeToc.SampleEntries.Add(sampleText);
                                }

                                // Detect final closing fldChar of outer TOC field (more 'end' than 'begin')
                                int begins = fldChars.Count(f => string.Equals(f, "begin", StringComparison.OrdinalIgnoreCase));
                                int ends = fldChars.Count(f => string.Equals(f, "end", StringComparison.OrdinalIgnoreCase));
                                if (ends > begins)
                                {
                                    insideTocField = false;
                                    activeToc = null;
                                }
                                continue;
                            }

                            // Non-TOC paragraph encountered: close TOC mode gracefully
                            insideTocField = false;
                            activeToc = null;
                        }

                        // Detect explicit standalone page break paragraph
                        bool hasExplicitPageBreak = pElem.Descendants(W + "br")
                            .Any(br => string.Equals((string?)br.Attribute(W + "type"), "page", StringComparison.OrdinalIgnoreCase));
                        var plainText = ExtractPlainParagraphText(pElem);
                        bool hasImages = HasEmbeddedImage(pElem);

                        if (hasExplicitPageBreak && string.IsNullOrWhiteSpace(plainText) && !hasImages && sdtInfo == null)
                        {
                            blocks.Add(new DocumentBlockDto { Type = "pageBreak" });
                            if (sectPr != null)
                            {
                                var breakBlock = new SectionBreakDto { BreakType = ParseSectionBreakType(sectPr) };
                                blocks.Add(new DocumentBlockDto { Type = "sectionBreak", SectionBreak = breakBlock });
                                sectionProps.Add((breakBlock, sectPr));
                            }
                            continue;
                        }

                        var paraDto = ParseParagraph(pElem, sdtInfo, stylesById, numberingMap, rels, archive, usedStyleIds);
                        if (hasExplicitPageBreak)
                        {
                            paraDto.PageBreakBefore = true;
                        }

                        // If this paragraph only carries a section break and is otherwise empty, emit only the sectionBreak
                        if (sectPr != null && paraDto.IsEmpty == true && paraDto.ContentControl == null && !hasImages)
                        {
                            var breakBlock = new SectionBreakDto { BreakType = ParseSectionBreakType(sectPr) };
                            blocks.Add(new DocumentBlockDto { Type = "sectionBreak", SectionBreak = breakBlock });
                            sectionProps.Add((breakBlock, sectPr));
                            continue;
                        }

                        blocks.Add(new DocumentBlockDto
                        {
                            Type = "paragraph",
                            Paragraph = paraDto
                        });

                        if (paraDto.IsEmpty != true || paraDto.ContentControl != null)
                        {
                            flatParagraphs.Add(paraDto);
                        }

                        if (sectPr != null)
                        {
                            var breakBlock = new SectionBreakDto { BreakType = ParseSectionBreakType(sectPr) };
                            blocks.Add(new DocumentBlockDto { Type = "sectionBreak", SectionBreak = breakBlock });
                            sectionProps.Add((breakBlock, sectPr));
                        }
                    }
                    continue;
                }

                if (child.Name == W + "tbl")
                {
                    insideTocField = false;
                    activeToc = null;
                    tableCounter++;
                    var tableDto = ParseTable(child, $"Table{tableCounter}", stylesById, numberingMap, rels, archive, usedStyleIds);
                    blocks.Add(new DocumentBlockDto
                    {
                        Type = "table",
                        Table = tableDto
                    });
                    flatTables.Add(tableDto);
                }
            }

            // Map section properties:
            // In OpenXML, sectionProps[0].SectPr describes Section 1 (content BEFORE break 0),
            // sectionProps[1].SectPr describes Section 2 (content AFTER break 0), etc.
            PageSetupDto? primaryPageSetup = null;
            HeadersFootersDto? primaryHeadersFooters = null;

            if (sectionProps.Count > 0)
            {
                primaryPageSetup = ParsePageSetup(sectionProps[0].SectPr);
                primaryHeadersFooters = ParseHeadersFooters(sectionProps[0].SectPr, rels, archive, stylesById, numberingMap, usedStyleIds);

                for (int i = 0; i < sectionProps.Count - 1; i++)
                {
                    var breakBlock = sectionProps[i].BreakBlock;
                    if (breakBlock != null)
                    {
                        var nextSectPr = sectionProps[i + 1].SectPr;
                        breakBlock.PageSetup = ParsePageSetup(nextSectPr);
                        breakBlock.HeadersFooters = ParseHeadersFooters(nextSectPr, rels, archive, stylesById, numberingMap, usedStyleIds);
                    }
                }
            }

            // Build style definitions for all referenced styles (plus key GOST styles if defined)
            var exportedStyles = BuildExportedStyles(stylesById, usedStyleIds, numberingMap);

            // Extract metadata from docProps/core.xml
            string title = overrideTitle ?? string.Empty;
            string author = "System";
            string createdAt = DateTime.UtcNow.ToString("O");
            string? description = null;

            if (coreXml?.Root != null)
            {
                if (string.IsNullOrWhiteSpace(title))
                {
                    title = coreXml.Root.Element(Dc + "title")?.Value?.Trim() ?? string.Empty;
                }
                var coreAuthor = coreXml.Root.Element(Dc + "creator")?.Value?.Trim();
                if (!string.IsNullOrWhiteSpace(coreAuthor)) author = coreAuthor!;

                var coreCreated = coreXml.Root.Element(DcTerms + "created")?.Value?.Trim();
                if (!string.IsNullOrWhiteSpace(coreCreated)) createdAt = coreCreated!;

                var coreDesc = coreXml.Root.Element(Dc + "description")?.Value?.Trim();
                if (!string.IsNullOrWhiteSpace(coreDesc)) description = coreDesc;
            }

            if (string.IsNullOrWhiteSpace(title))
            {
                title = !string.IsNullOrWhiteSpace(sourceFileName)
                    ? Path.GetFileNameWithoutExtension(sourceFileName)
                    : "Extracted Template";
            }

            description ??= $"Extracted from OpenXML template '{sourceFileName ?? title}' " +
                            $"({blocks.Count} blocks, {flatParagraphs.Count} paragraphs, {flatTables.Count} tables, {exportedStyles.Count} styles)";

            // Determine primary body font/size (prefer "К Основной текст" or Normal)
            string primaryFont = defaultFont;
            int primaryFontSize = (int)Math.Round(defaultFontSize);
            var bodyStyle = exportedStyles.FirstOrDefault(s =>
                s.Name.Equals("К Основной текст", StringComparison.OrdinalIgnoreCase)
                || s.Name.Equals("Normal", StringComparison.OrdinalIgnoreCase));
            if (bodyStyle != null)
            {
                if (!string.IsNullOrWhiteSpace(bodyStyle.FontName)) primaryFont = bodyStyle.FontName!;
                if (bodyStyle.FontSize.HasValue && bodyStyle.FontSize.Value > 0) primaryFontSize = (int)Math.Round(bodyStyle.FontSize.Value);
            }

            return new DocumentDto
            {
                Id = overrideId ?? $"doc-{DateTime.UtcNow:yyyyMMdd-HHmmss}",
                Title = title,
                Metadata = new DocumentMetadataDto
                {
                    Author = author,
                    CreatedAt = createdAt,
                    Description = description,
                    Version = 1,
                    TemplateSource = sourceFileName
                },
                Content = new DocumentContentDto
                {
                    SuppressAutoTitle = true,
                    Blocks = blocks,
                    Paragraphs = flatParagraphs,
                    Tables = flatTables
                },
                Settings = new DocumentSettingsDto
                {
                    Font = primaryFont,
                    FontSize = primaryFontSize,
                    PageSetup = primaryPageSetup,
                    HeadersFooters = primaryHeadersFooters,
                    Styles = exportedStyles.Count > 0 ? exportedStyles : null,
                    StructureConfig = structureConfig
                }
            };
        }

        private static List<(XElement Paragraph, ContentControlDto? Sdt)> UnwrapParagraphAndSdt(XElement element)
        {
            var result = new List<(XElement, ContentControlDto?)>();
            if (element.Name == W + "p")
            {
                result.Add((element, null));
                return result;
            }

            if (element.Name == W + "sdt")
            {
                var sdtInfo = ParseSdtProperties(element.Element(W + "sdtPr"));
                var content = element.Element(W + "sdtContent");
                if (content != null)
                {
                    foreach (var p in content.Elements(W + "p"))
                    {
                        result.Add((p, sdtInfo));
                    }
                }
            }
            return result;
        }

        private static ContentControlDto? ParseSdtProperties(XElement? sdtPr)
        {
            if (sdtPr == null) return null;
            var alias = (string?)sdtPr.Element(W + "alias")?.Attribute(W + "val");
            var tag = (string?)sdtPr.Element(W + "tag")?.Attribute(W + "val");
            bool isTemp = sdtPr.Element(W + "temporary") != null;

            if (string.IsNullOrWhiteSpace(alias) && string.IsNullOrWhiteSpace(tag))
                return null;

            return new ContentControlDto
            {
                Alias = string.IsNullOrWhiteSpace(alias) ? null : alias,
                Tag = string.IsNullOrWhiteSpace(tag) ? null : tag,
                IsTemporary = isTemp ? true : null
            };
        }

        private static ParagraphDto ParseParagraph(
            XElement pElem,
            ContentControlDto? sdtInfo,
            Dictionary<string, RawStyleInfo> stylesById,
            Dictionary<string, Dictionary<int, NumberingLevelInfo>> numberingMap,
            Dictionary<string, string> rels,
            ZipArchive archive,
            HashSet<string> usedStyleIds)
        {
            var pPr = pElem.Element(W + "pPr");
            var styleId = (string?)pPr?.Element(W + "pStyle")?.Attribute(W + "val");
            if (!string.IsNullOrWhiteSpace(styleId))
            {
                usedStyleIds.Add(styleId!);
            }

            var resolvedStyle = ResolveEffectiveStyle(styleId, stylesById);
            string styleName = !string.IsNullOrWhiteSpace(resolvedStyle?.Name) ? resolvedStyle!.Name : "Normal";

            var runs = ExtractRuns(pElem, rels, archive);
            var fullText = string.Concat(runs.Select(r => r.Text));

            if (sdtInfo != null && string.IsNullOrWhiteSpace(sdtInfo.PlaceholderText) && !string.IsNullOrWhiteSpace(fullText))
            {
                sdtInfo = new ContentControlDto
                {
                    Alias = sdtInfo.Alias,
                    Tag = sdtInfo.Tag,
                    PlaceholderText = fullText,
                    IsTemporary = sdtInfo.IsTemporary
                };
            }

            // Direct paragraph formatting overrides
            string? alignment = MapAlignment((string?)pPr?.Element(W + "jc")?.Attribute(W + "val")) ?? resolvedStyle?.Alignment;
            var ind = pPr?.Element(W + "ind");
            double? firstLinePt = ParseTwipsToPt((string?)ind?.Attribute(W + "firstLine")) ?? resolvedStyle?.FirstLineIndentPt;
            double? leftIndentPt = ParseTwipsToPt((string?)ind?.Attribute(W + "left")) ?? resolvedStyle?.LeftIndentPt;
            double? rightIndentPt = ParseTwipsToPt((string?)ind?.Attribute(W + "right")) ?? resolvedStyle?.RightIndentPt;

            var spacing = pPr?.Element(W + "spacing");
            double? spaceBeforePt = ParseTwipsToPt((string?)spacing?.Attribute(W + "before")) ?? resolvedStyle?.SpaceBeforePt;
            double? spaceAfterPt = ParseTwipsToPt((string?)spacing?.Attribute(W + "after")) ?? resolvedStyle?.SpaceAfterPt;
            double? lineSpacingMult = ParseLineSpacingMultiple(spacing) ?? resolvedStyle?.LineSpacingMultiple;

            bool? pageBreakBefore = pPr?.Element(W + "pageBreakBefore") != null
                ? ParseOnOff(pPr.Element(W + "pageBreakBefore"))
                : resolvedStyle?.PageBreakBefore;
            bool? keepWithNext = pPr?.Element(W + "keepNext") != null
                ? ParseOnOff(pPr.Element(W + "keepNext"))
                : resolvedStyle?.KeepWithNext;

            int? outlineLevel = ParseOutlineLevel(pPr?.Element(W + "outlineLvl")) ?? resolvedStyle?.OutlineLevel;

            // Numbering (direct or inherited from style)
            ParagraphListDto? listNumbering = null;
            var pNumPr = pPr?.Element(W + "numPr");
            string? numId = (string?)pNumPr?.Element(W + "numId")?.Attribute(W + "val") ?? resolvedStyle?.NumId;
            int ilvl = ParseInt((string?)pNumPr?.Element(W + "ilvl")?.Attribute(W + "val")) ?? resolvedStyle?.NumLevel ?? 0;
            if (!string.IsNullOrWhiteSpace(numId) && numId != "0")
            {
                listNumbering = ResolveListNumbering(numId!, ilvl, numberingMap);
            }

            bool hasImage = runs.Any(r => r.Image != null);
            bool hasField = runs.Any(r => !string.IsNullOrWhiteSpace(r.FieldCode));
            bool isEmpty = string.IsNullOrWhiteSpace(fullText) && !hasImage && !hasField;

            // Keep Runs only when there is meaningful inline formatting, images, fields, or multiple styled segments
            bool hasRichRuns = runs.Any(r =>
                r.Bold.HasValue || r.Italic.HasValue || r.Underline.HasValue || r.AllCaps.HasValue
                || r.FontSize.HasValue || !string.IsNullOrWhiteSpace(r.FontName)
                || !string.IsNullOrWhiteSpace(r.ColorHex) || r.LetterSpacingPt.HasValue
                || !string.IsNullOrWhiteSpace(r.FieldCode) || r.Image != null);

            return new ParagraphDto
            {
                Style = styleName,
                Text = fullText,
                OutlineLevel = outlineLevel,
                Alignment = alignment,
                FirstLineIndentPt = firstLinePt,
                LeftIndentPt = leftIndentPt,
                RightIndentPt = rightIndentPt,
                SpaceBeforePt = spaceBeforePt,
                SpaceAfterPt = spaceAfterPt,
                LineSpacingMultiple = lineSpacingMult,
                PageBreakBefore = pageBreakBefore == true ? true : null,
                KeepWithNext = keepWithNext == true ? true : null,
                IsEmpty = isEmpty ? true : null,
                ListNumbering = listNumbering,
                ContentControl = sdtInfo,
                Runs = hasRichRuns ? runs : null
            };
        }

        private static List<TextRunDto> ExtractRuns(XElement pElem, Dictionary<string, string> rels, ZipArchive archive)
        {
            var rawRuns = new List<TextRunDto>();
            bool insideFieldInstr = false;
            string? pendingFieldCode = null;

            foreach (var node in EnumerateParagraphContentNodes(pElem))
            {
                if (node.Name != W + "r") continue;

                var rPr = node.Element(W + "rPr");
                var runStyle = ParseRunProperties(rPr);

                foreach (var child in node.Elements())
                {
                    if (child.Name == W + "fldChar")
                    {
                        var fType = (string?)child.Attribute(W + "fldCharType");
                        if (string.Equals(fType, "begin", StringComparison.OrdinalIgnoreCase))
                        {
                            insideFieldInstr = true;
                            pendingFieldCode = null;
                        }
                        else if (string.Equals(fType, "separate", StringComparison.OrdinalIgnoreCase))
                        {
                            insideFieldInstr = false;
                        }
                        else if (string.Equals(fType, "end", StringComparison.OrdinalIgnoreCase))
                        {
                            if (!string.IsNullOrWhiteSpace(pendingFieldCode))
                            {
                                var fieldRun = CloneRunStyle(runStyle);
                                fieldRun.FieldCode = pendingFieldCode;
                                rawRuns.Add(fieldRun);
                            }
                            insideFieldInstr = false;
                            pendingFieldCode = null;
                        }
                    }
                    else if (child.Name == W + "instrText")
                    {
                        if (insideFieldInstr)
                        {
                            pendingFieldCode = ((pendingFieldCode ?? string.Empty) + child.Value).Trim();
                        }
                    }
                    else if (child.Name == W + "t")
                    {
                        // Skip cached text of a PAGE/NUMPAGES field since FieldCode will regenerate it
                        if (!string.IsNullOrWhiteSpace(pendingFieldCode)) continue;

                        var txt = child.Value;
                        if (!string.IsNullOrEmpty(txt))
                        {
                            var run = CloneRunStyle(runStyle);
                            run.Text = txt;
                            rawRuns.Add(run);
                        }
                    }
                    else if (child.Name == W + "tab")
                    {
                        var run = CloneRunStyle(runStyle);
                        run.Text = "\t";
                        rawRuns.Add(run);
                    }
                    else if (child.Name == W + "br")
                    {
                        var brType = (string?)child.Attribute(W + "type");
                        if (!string.Equals(brType, "page", StringComparison.OrdinalIgnoreCase))
                        {
                            var run = CloneRunStyle(runStyle);
                            run.Text = "\n";
                            rawRuns.Add(run);
                        }
                    }
                    else if (child.Name == W + "drawing")
                    {
                        var img = ExtractImageFromDrawing(child, rels, archive);
                        if (img != null)
                        {
                            rawRuns.Add(new TextRunDto { Image = img });
                        }
                    }
                }
            }

            return MergeAdjacentRuns(rawRuns);
        }

        private static IEnumerable<XElement> EnumerateParagraphContentNodes(XElement parent)
        {
            foreach (var child in parent.Elements())
            {
                if (child.Name == W + "pPr") continue;
                if (child.Name == W + "r")
                {
                    yield return child;
                }
                else if (child.Name == W + "hyperlink")
                {
                    foreach (var inner in EnumerateParagraphContentNodes(child))
                        yield return inner;
                }
                else if (child.Name == W + "sdt")
                {
                    var sdtContent = child.Element(W + "sdtContent");
                    if (sdtContent != null)
                    {
                        foreach (var inner in EnumerateParagraphContentNodes(sdtContent))
                            yield return inner;
                    }
                }
                else if (child.Name == Mc + "AlternateContent")
                {
                    // Take only mc:Choice to avoid duplicating mc:Fallback text/drawings
                    var choice = child.Element(Mc + "Choice");
                    if (choice != null)
                    {
                        foreach (var inner in EnumerateParagraphContentNodes(choice))
                            yield return inner;
                    }
                }
            }
        }

        private static EmbeddedImageDto? ExtractImageFromDrawing(XElement drawingElem, Dictionary<string, string> rels, ZipArchive archive)
        {
            var blip = drawingElem.Descendants(A + "blip").FirstOrDefault();
            var embedId = (string?)blip?.Attribute(R + "embed");
            if (string.IsNullOrWhiteSpace(embedId) || !rels.TryGetValue(embedId!, out var target))
                return null;

            var entryPath = NormalizeWordTargetPath(target);
            var entry = archive.GetEntry(entryPath);
            if (entry == null) return null;

            byte[] bytes;
            using (var es = entry.Open())
            using (var ms = new MemoryStream())
            {
                es.CopyTo(ms);
                bytes = ms.ToArray();
            }

            // Read extent (cx, cy in EMUs: 1 pt = 12700 EMUs)
            var extent = drawingElem.Descendants(Wp + "extent").FirstOrDefault();
            double? widthPt = ParseEmuToPt((string?)extent?.Attribute("cx"));
            double? heightPt = ParseEmuToPt((string?)extent?.Attribute("cy"));

            var cNvPr = drawingElem.Descendants(Pic + "cNvPr").FirstOrDefault()
                        ?? drawingElem.Descendants(Wp + "docPr").FirstOrDefault();
            var name = (string?)cNvPr?.Attribute("name") ?? Path.GetFileName(entryPath);

            var ext = Path.GetExtension(entryPath).ToLowerInvariant();
            string contentType = ext switch
            {
                ".png" => "image/png",
                ".gif" => "image/gif",
                ".bmp" => "image/bmp",
                _ => "image/jpeg"
            };

            return new EmbeddedImageDto
            {
                Name = name,
                ContentType = contentType,
                Base64Data = Convert.ToBase64String(bytes),
                WidthPt = widthPt,
                HeightPt = heightPt
            };
        }

        private static TableDto ParseTable(
            XElement tblElem,
            string tableName,
            Dictionary<string, RawStyleInfo> stylesById,
            Dictionary<string, Dictionary<int, NumberingLevelInfo>> numberingMap,
            Dictionary<string, string> rels,
            ZipArchive archive,
            HashSet<string> usedStyleIds)
        {
            var tblPr = tblElem.Element(W + "tblPr");
            var tblStyleId = (string?)tblPr?.Element(W + "tblStyle")?.Attribute(W + "val");
            var tblStyleName = !string.IsNullOrWhiteSpace(tblStyleId) && stylesById.TryGetValue(tblStyleId!, out var st)
                ? st.Name
                : tblStyleId;

            double? tblWidthPt = null;
            var tblW = tblPr?.Element(W + "tblW");
            if (tblW != null && string.Equals((string?)tblW.Attribute(W + "type"), "dxa", StringComparison.OrdinalIgnoreCase))
            {
                tblWidthPt = ParseTwipsToPt((string?)tblW.Attribute(W + "w"));
            }

            var colWidths = tblElem.Element(W + "tblGrid")?
                .Elements(W + "gridCol")
                .Select(c => ParseTwipsToPt((string?)c.Attribute(W + "w")) ?? 0)
                .Where(w => w > 0)
                .ToList();

            var tblBorders = ParseBorders(tblPr?.Element(W + "tblBorders"));
            var tblAlign = MapAlignment((string?)tblPr?.Element(W + "jc")?.Attribute(W + "val"));

            var structuredRows = new List<TableRowDto>();
            var plainRows = new List<List<string>>();
            bool anyHeaderRow = false;

            // Track vertical merge origin cells by grid column index
            var activeVMerge = new Dictionary<int, TableCellDto>();

            foreach (var tr in tblElem.Elements(W + "tr"))
            {
                var trPr = tr.Element(W + "trPr");
                double? rowHeightPt = ParseTwipsToPt((string?)trPr?.Element(W + "trHeight")?.Attribute(W + "val"));
                bool isHeader = trPr?.Element(W + "tblHeader") != null;
                if (isHeader) anyHeaderRow = true;

                var rowAlign = MapAlignment((string?)trPr?.Element(W + "jc")?.Attribute(W + "val"));
                var rowDto = new TableRowDto
                {
                    HeightPt = rowHeightPt,
                    IsHeader = isHeader ? true : null,
                    Alignment = rowAlign
                };
                var plainRow = new List<string>();

                int gridCol = 0;
                foreach (var (tc, sdtInfo) in EnumerateRowCells(tr))
                {
                    var tcPr = tc.Element(W + "tcPr");
                    int colSpan = ParseInt((string?)tcPr?.Element(W + "gridSpan")?.Attribute(W + "val")) ?? 1;
                    double? cellWidthPt = null;
                    var tcW = tcPr?.Element(W + "tcW");
                    if (tcW != null && string.Equals((string?)tcW.Attribute(W + "type"), "dxa", StringComparison.OrdinalIgnoreCase))
                    {
                        cellWidthPt = ParseTwipsToPt((string?)tcW.Attribute(W + "w"));
                    }

                    var vMergeElem = tcPr?.Element(W + "vMerge");
                    bool isVMergeContinue = vMergeElem != null && string.IsNullOrEmpty((string?)vMergeElem.Attribute(W + "val"));
                    bool isVMergeRestart = vMergeElem != null && string.Equals((string?)vMergeElem.Attribute(W + "val"), "restart", StringComparison.OrdinalIgnoreCase);

                    if (isVMergeContinue && activeVMerge.TryGetValue(gridCol, out var originCell))
                    {
                        originCell.RowSpan++;
                        plainRow.Add(string.Empty);
                        gridCol += colSpan;
                        continue;
                    }

                    var cellParagraphs = new List<ParagraphDto>();
                    foreach (var child in tc.Elements())
                    {
                        if (child.Name == W + "p" || child.Name == W + "sdt")
                        {
                            foreach (var (pElem, innerSdt) in UnwrapParagraphAndSdt(child))
                            {
                                var pDto = ParseParagraph(pElem, innerSdt ?? sdtInfo, stylesById, numberingMap, rels, archive, usedStyleIds);
                                cellParagraphs.Add(pDto);
                            }
                        }
                    }

                    var cellPlainText = string.Join("\n", cellParagraphs
                        .Select(p => p.Text)
                        .Where(t => !string.IsNullOrWhiteSpace(t)));

                    var effectiveSdt = sdtInfo;
                    if (effectiveSdt != null && string.IsNullOrWhiteSpace(effectiveSdt.PlaceholderText) && !string.IsNullOrWhiteSpace(cellPlainText))
                    {
                        effectiveSdt = new ContentControlDto
                        {
                            Alias = effectiveSdt.Alias,
                            Tag = effectiveSdt.Tag,
                            PlaceholderText = cellPlainText,
                            IsTemporary = effectiveSdt.IsTemporary
                        };
                    }

                    var shadingFill = (string?)tcPr?.Element(W + "shd")?.Attribute(W + "fill");
                    if (string.Equals(shadingFill, "auto", StringComparison.OrdinalIgnoreCase))
                    {
                        shadingFill = null;
                    }

                    var cellDto = new TableCellDto
                    {
                        ColSpan = colSpan,
                        RowSpan = 1,
                        WidthPt = cellWidthPt,
                        VerticalAlignment = MapVerticalAlignment((string?)tcPr?.Element(W + "vAlign")?.Attribute(W + "val")),
                        ShadingHex = shadingFill,
                        Borders = ParseBorders(tcPr?.Element(W + "tcBorders")),
                        ContentControl = effectiveSdt,
                        Paragraphs = cellParagraphs
                    };

                    if (isVMergeRestart)
                    {
                        activeVMerge[gridCol] = cellDto;
                    }
                    else
                    {
                        activeVMerge.Remove(gridCol);
                    }

                    rowDto.Cells.Add(cellDto);
                    plainRow.Add(cellPlainText);
                    gridCol += colSpan;
                }

                structuredRows.Add(rowDto);
                plainRows.Add(plainRow);
            }

            return new TableDto
            {
                Name = tableName,
                Rows = plainRows,
                StyleName = tblStyleName,
                Alignment = tblAlign,
                WidthPt = tblWidthPt,
                ColumnWidthsPt = colWidths != null && colWidths.Count > 0 ? colWidths : null,
                Borders = tblBorders,
                HasHeaderRow = anyHeaderRow ? true : false,
                StructuredRows = structuredRows
            };
        }

        private static IEnumerable<(XElement Cell, ContentControlDto? Sdt)> EnumerateRowCells(XElement tr)
        {
            foreach (var child in tr.Elements())
            {
                if (child.Name == W + "tc")
                {
                    yield return (child, null);
                }
                else if (child.Name == W + "sdt")
                {
                    var sdtInfo = ParseSdtProperties(child.Element(W + "sdtPr"));
                    var sdtContent = child.Element(W + "sdtContent");
                    if (sdtContent != null)
                    {
                        foreach (var tc in sdtContent.Elements(W + "tc"))
                        {
                            yield return (tc, sdtInfo);
                        }
                    }
                }
            }
        }

        private static PageSetupDto ParsePageSetup(XElement sectPr)
        {
            var pgSz = sectPr.Element(W + "pgSz");
            var pgMar = sectPr.Element(W + "pgMar");
            var pgNumType = sectPr.Element(W + "pgNumType");
            bool differentFirst = sectPr.Element(W + "titlePg") != null;

            var orient = (string?)pgSz?.Attribute(W + "orient");
            string orientation = string.Equals(orient, "landscape", StringComparison.OrdinalIgnoreCase)
                ? "Landscape"
                : "Portrait";

            return new PageSetupDto
            {
                WidthPt = ParseTwipsToPt((string?)pgSz?.Attribute(W + "w")),
                HeightPt = ParseTwipsToPt((string?)pgSz?.Attribute(W + "h")),
                Orientation = orientation,
                MarginTopPt = ParseTwipsToPt((string?)pgMar?.Attribute(W + "top")),
                MarginBottomPt = ParseTwipsToPt((string?)pgMar?.Attribute(W + "bottom")),
                MarginLeftPt = ParseTwipsToPt((string?)pgMar?.Attribute(W + "left")),
                MarginRightPt = ParseTwipsToPt((string?)pgMar?.Attribute(W + "right")),
                HeaderDistancePt = ParseTwipsToPt((string?)pgMar?.Attribute(W + "header")),
                FooterDistancePt = ParseTwipsToPt((string?)pgMar?.Attribute(W + "footer")),
                DifferentFirstPage = differentFirst ? true : null,
                PageNumberFormat = (string?)pgNumType?.Attribute(W + "fmt")
            };
        }

        private static HeadersFootersDto? ParseHeadersFooters(
            XElement sectPr,
            Dictionary<string, string> rels,
            ZipArchive archive,
            Dictionary<string, RawStyleInfo> stylesById,
            Dictionary<string, Dictionary<int, NumberingLevelInfo>> numberingMap,
            HashSet<string> usedStyleIds)
        {
            var result = new HeadersFootersDto();
            bool hasAny = false;

            foreach (var hRef in sectPr.Elements(W + "headerReference"))
            {
                var type = (string?)hRef.Attribute(W + "type") ?? "default";
                var rId = (string?)hRef.Attribute(R + "id");
                var content = ParseHeaderFooterPart(rId, rels, archive, stylesById, numberingMap, usedStyleIds);
                if (content == null) continue;

                if (string.Equals(type, "first", StringComparison.OrdinalIgnoreCase))
                {
                    result.FirstPageHeader = content;
                    hasAny = true;
                }
                else if (string.Equals(type, "default", StringComparison.OrdinalIgnoreCase))
                {
                    result.Header = content;
                    hasAny = true;
                }
            }

            foreach (var fRef in sectPr.Elements(W + "footerReference"))
            {
                var type = (string?)fRef.Attribute(W + "type") ?? "default";
                var rId = (string?)fRef.Attribute(R + "id");
                var content = ParseHeaderFooterPart(rId, rels, archive, stylesById, numberingMap, usedStyleIds);
                if (content == null) continue;

                if (string.Equals(type, "first", StringComparison.OrdinalIgnoreCase))
                {
                    result.FirstPageFooter = content;
                    hasAny = true;
                }
                else if (string.Equals(type, "default", StringComparison.OrdinalIgnoreCase))
                {
                    result.Footer = content;
                    hasAny = true;
                }
            }

            return hasAny ? result : null;
        }

        private static HeaderFooterContentDto? ParseHeaderFooterPart(
            string? rId,
            Dictionary<string, string> rels,
            ZipArchive archive,
            Dictionary<string, RawStyleInfo> stylesById,
            Dictionary<string, Dictionary<int, NumberingLevelInfo>> numberingMap,
            HashSet<string> usedStyleIds)
        {
            if (string.IsNullOrWhiteSpace(rId) || !rels.TryGetValue(rId!, out var target))
                return null;

            var entryPath = NormalizeWordTargetPath(target);
            var xml = LoadXmlEntry(archive, entryPath);
            if (xml?.Root == null) return null;

            var hfBlocks = new List<DocumentBlockDto>();
            bool showPageNum = false;
            string? pageNumAlign = null;
            int tblIdx = 0;

            foreach (var child in xml.Root.Elements())
            {
                if (child.Name == W + "tbl")
                {
                    tblIdx++;
                    var tbl = ParseTable(child, $"HeaderFooterTable{tblIdx}", stylesById, numberingMap, rels, archive, usedStyleIds);
                    hfBlocks.Add(new DocumentBlockDto { Type = "table", Table = tbl });
                }
                else if (child.Name == W + "p" || child.Name == W + "sdt")
                {
                    foreach (var (pElem, sdtInfo) in UnwrapParagraphAndSdt(child))
                    {
                        var para = ParseParagraph(pElem, sdtInfo, stylesById, numberingMap, rels, archive, usedStyleIds);
                        bool hasPageField = para.Runs?.Any(r =>
                            !string.IsNullOrWhiteSpace(r.FieldCode)
                            && r.FieldCode!.IndexOf("PAGE", StringComparison.OrdinalIgnoreCase) >= 0) == true;

                        if (hasPageField)
                        {
                            showPageNum = true;
                            pageNumAlign = para.Alignment ?? "Right";
                        }

                        if (para.IsEmpty != true || hasPageField)
                        {
                            hfBlocks.Add(new DocumentBlockDto { Type = "paragraph", Paragraph = para });
                        }
                    }
                }
            }

            if (hfBlocks.Count == 0 && !showPageNum) return null;

            return new HeaderFooterContentDto
            {
                Blocks = hfBlocks,
                ShowPageNumber = showPageNum ? true : null,
                PageNumberAlignment = pageNumAlign
            };
        }

        private static (Dictionary<string, RawStyleInfo> Styles, string DefaultFont, double DefaultFontSize) ParseStyles(XDocument? stylesXml)
        {
            var map = new Dictionary<string, RawStyleInfo>(StringComparer.OrdinalIgnoreCase);
            string defaultFont = "Times New Roman";
            double defaultFontSize = 12;

            if (stylesXml?.Root == null)
                return (map, defaultFont, defaultFontSize);

            var rPrDefault = stylesXml.Root.Element(W + "docDefaults")?.Element(W + "rPrDefault")?.Element(W + "rPr");
            if (rPrDefault != null)
            {
                var defFont = (string?)rPrDefault.Element(W + "rFonts")?.Attribute(W + "ascii");
                if (!string.IsNullOrWhiteSpace(defFont)) defaultFont = defFont!;
                var defSz = ParseHalfPointsToPt((string?)rPrDefault.Element(W + "sz")?.Attribute(W + "val"));
                if (defSz.HasValue) defaultFontSize = defSz.Value;
            }

            foreach (var st in stylesXml.Root.Elements(W + "style"))
            {
                var styleId = (string?)st.Attribute(W + "styleId");
                if (string.IsNullOrWhiteSpace(styleId)) continue;

                var type = (string?)st.Attribute(W + "type") ?? "paragraph";
                var name = (string?)st.Element(W + "name")?.Attribute(W + "val") ?? styleId!;
                var basedOn = (string?)st.Element(W + "basedOn")?.Attribute(W + "val");
                bool isDefault = string.Equals((string?)st.Attribute(W + "default"), "1", StringComparison.OrdinalIgnoreCase);

                var pPr = st.Element(W + "pPr");
                var rPr = st.Element(W + "rPr");
                var runInfo = ParseRunProperties(rPr);

                var ind = pPr?.Element(W + "ind");
                var spacing = pPr?.Element(W + "spacing");
                var numPr = pPr?.Element(W + "numPr");

                var info = new RawStyleInfo
                {
                    StyleId = styleId!,
                    Name = name,
                    BasedOnId = basedOn,
                    Type = type,
                    IsDefault = isDefault,
                    OutlineLevel = ParseOutlineLevel(pPr?.Element(W + "outlineLvl")),
                    FontName = runInfo.FontName,
                    FontSize = runInfo.FontSize,
                    Bold = runInfo.Bold,
                    Italic = runInfo.Italic,
                    Underline = runInfo.Underline,
                    AllCaps = runInfo.AllCaps,
                    ColorHex = runInfo.ColorHex,
                    Alignment = MapAlignment((string?)pPr?.Element(W + "jc")?.Attribute(W + "val")),
                    FirstLineIndentPt = ParseTwipsToPt((string?)ind?.Attribute(W + "firstLine")),
                    LeftIndentPt = ParseTwipsToPt((string?)ind?.Attribute(W + "left")),
                    RightIndentPt = ParseTwipsToPt((string?)ind?.Attribute(W + "right")),
                    SpaceBeforePt = ParseTwipsToPt((string?)spacing?.Attribute(W + "before")),
                    SpaceAfterPt = ParseTwipsToPt((string?)spacing?.Attribute(W + "after")),
                    LineSpacingMultiple = ParseLineSpacingMultiple(spacing),
                    PageBreakBefore = pPr?.Element(W + "pageBreakBefore") != null ? ParseOnOff(pPr.Element(W + "pageBreakBefore")) : null,
                    KeepWithNext = pPr?.Element(W + "keepNext") != null ? ParseOnOff(pPr.Element(W + "keepNext")) : null,
                    KeepLinesTogether = pPr?.Element(W + "keepLines") != null ? ParseOnOff(pPr.Element(W + "keepLines")) : null,
                    NumId = (string?)numPr?.Element(W + "numId")?.Attribute(W + "val"),
                    NumLevel = ParseInt((string?)numPr?.Element(W + "ilvl")?.Attribute(W + "val")) ?? 0
                };

                map[styleId!] = info;
            }

            return (map, defaultFont, defaultFontSize);
        }

        private static RawStyleInfo? ResolveEffectiveStyle(string? styleId, Dictionary<string, RawStyleInfo> stylesById)
        {
            RawStyleInfo? current = null;
            if (!string.IsNullOrWhiteSpace(styleId) && stylesById.TryGetValue(styleId!, out var direct))
            {
                current = direct;
            }
            else
            {
                current = stylesById.Values.FirstOrDefault(s => s.Type == "paragraph" && s.IsDefault);
            }

            if (current == null) return null;

            // Walk basedOn chain (guarded against cycles)
            var chain = new List<RawStyleInfo>();
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var cursor = current;
            while (cursor != null && visited.Add(cursor.StyleId))
            {
                chain.Add(cursor);
                cursor = !string.IsNullOrWhiteSpace(cursor.BasedOnId) && stylesById.TryGetValue(cursor.BasedOnId!, out var parent)
                    ? parent
                    : null;
            }

            // Merge from base -> derived
            var merged = new RawStyleInfo
            {
                StyleId = current.StyleId,
                Name = current.Name,
                BasedOnId = current.BasedOnId,
                Type = current.Type
            };

            for (int i = chain.Count - 1; i >= 0; i--)
            {
                var s = chain[i];
                if (s.OutlineLevel.HasValue) merged.OutlineLevel = s.OutlineLevel;
                if (!string.IsNullOrWhiteSpace(s.FontName)) merged.FontName = s.FontName;
                if (s.FontSize.HasValue) merged.FontSize = s.FontSize;
                if (s.Bold.HasValue) merged.Bold = s.Bold;
                if (s.Italic.HasValue) merged.Italic = s.Italic;
                if (s.Underline.HasValue) merged.Underline = s.Underline;
                if (s.AllCaps.HasValue) merged.AllCaps = s.AllCaps;
                if (!string.IsNullOrWhiteSpace(s.ColorHex)) merged.ColorHex = s.ColorHex;
                if (!string.IsNullOrWhiteSpace(s.Alignment)) merged.Alignment = s.Alignment;
                if (s.FirstLineIndentPt.HasValue) merged.FirstLineIndentPt = s.FirstLineIndentPt;
                if (s.LeftIndentPt.HasValue) merged.LeftIndentPt = s.LeftIndentPt;
                if (s.RightIndentPt.HasValue) merged.RightIndentPt = s.RightIndentPt;
                if (s.SpaceBeforePt.HasValue) merged.SpaceBeforePt = s.SpaceBeforePt;
                if (s.SpaceAfterPt.HasValue) merged.SpaceAfterPt = s.SpaceAfterPt;
                if (s.LineSpacingMultiple.HasValue) merged.LineSpacingMultiple = s.LineSpacingMultiple;
                if (s.PageBreakBefore.HasValue) merged.PageBreakBefore = s.PageBreakBefore;
                if (s.KeepWithNext.HasValue) merged.KeepWithNext = s.KeepWithNext;
                if (s.KeepLinesTogether.HasValue) merged.KeepLinesTogether = s.KeepLinesTogether;
                if (!string.IsNullOrWhiteSpace(s.NumId))
                {
                    merged.NumId = s.NumId;
                    merged.NumLevel = s.NumLevel;
                }
            }

            return merged;
        }

        private static List<StyleDefinitionDto> BuildExportedStyles(
            Dictionary<string, RawStyleInfo> stylesById,
            HashSet<string> usedStyleIds,
            Dictionary<string, Dictionary<int, NumberingLevelInfo>> numberingMap)
        {
            var result = new List<StyleDefinitionDto>();
            var addedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // Include default Normal style plus all used paragraph styles
            var defaultNormal = stylesById.Values.FirstOrDefault(s => s.Type == "paragraph" && s.IsDefault);
            var idsToExport = new List<string>();
            if (defaultNormal != null) idsToExport.Add(defaultNormal.StyleId);
            idsToExport.AddRange(usedStyleIds);

            foreach (var id in idsToExport)
            {
                if (!stylesById.TryGetValue(id, out var raw) || raw.Type != "paragraph") continue;
                var effective = ResolveEffectiveStyle(id, stylesById);
                if (effective == null || !addedNames.Add(effective.Name)) continue;

                string? basedOnName = !string.IsNullOrWhiteSpace(raw.BasedOnId) && stylesById.TryGetValue(raw.BasedOnId!, out var parent)
                    ? parent.Name
                    : null;

                ParagraphListDto? listInfo = !string.IsNullOrWhiteSpace(effective.NumId) && effective.NumId != "0"
                    ? ResolveListNumbering(effective.NumId!, effective.NumLevel, numberingMap)
                    : null;

                result.Add(new StyleDefinitionDto
                {
                    Id = effective.StyleId,
                    Name = effective.Name,
                    BasedOn = basedOnName,
                    OutlineLevel = effective.OutlineLevel,
                    FontName = effective.FontName,
                    FontSize = effective.FontSize,
                    Bold = effective.Bold,
                    Italic = effective.Italic,
                    Underline = effective.Underline,
                    AllCaps = effective.AllCaps,
                    ColorHex = effective.ColorHex,
                    Alignment = effective.Alignment,
                    FirstLineIndentPt = effective.FirstLineIndentPt,
                    LeftIndentPt = effective.LeftIndentPt,
                    RightIndentPt = effective.RightIndentPt,
                    SpaceBeforePt = effective.SpaceBeforePt,
                    SpaceAfterPt = effective.SpaceAfterPt,
                    LineSpacingMultiple = effective.LineSpacingMultiple,
                    PageBreakBefore = effective.PageBreakBefore,
                    KeepWithNext = effective.KeepWithNext,
                    KeepLinesTogether = effective.KeepLinesTogether,
                    ListNumbering = listInfo
                });
            }

            return result;
        }

        private static Dictionary<string, Dictionary<int, NumberingLevelInfo>> ParseNumbering(XDocument? numberingXml)
        {
            var result = new Dictionary<string, Dictionary<int, NumberingLevelInfo>>(StringComparer.OrdinalIgnoreCase);
            if (numberingXml?.Root == null) return result;

            var abstractMap = new Dictionary<string, Dictionary<int, NumberingLevelInfo>>(StringComparer.OrdinalIgnoreCase);
            foreach (var abs in numberingXml.Root.Elements(W + "abstractNum"))
            {
                var absId = (string?)abs.Attribute(W + "abstractNumId");
                if (string.IsNullOrWhiteSpace(absId)) continue;

                var levels = new Dictionary<int, NumberingLevelInfo>();
                foreach (var lvl in abs.Elements(W + "lvl"))
                {
                    var ilvl = ParseInt((string?)lvl.Attribute(W + "ilvl"));
                    if (!ilvl.HasValue) continue;

                    levels[ilvl.Value] = new NumberingLevelInfo
                    {
                        NumberFormat = (string?)lvl.Element(W + "numFmt")?.Attribute(W + "val"),
                        LevelText = (string?)lvl.Element(W + "lvlText")?.Attribute(W + "val")
                    };
                }
                abstractMap[absId!] = levels;
            }

            foreach (var num in numberingXml.Root.Elements(W + "num"))
            {
                var numId = (string?)num.Attribute(W + "numId");
                var absId = (string?)num.Element(W + "abstractNumId")?.Attribute(W + "val");
                if (!string.IsNullOrWhiteSpace(numId) && !string.IsNullOrWhiteSpace(absId)
                    && abstractMap.TryGetValue(absId!, out var levels))
                {
                    result[numId!] = levels;
                }
            }

            return result;
        }

        private static ParagraphListDto ResolveListNumbering(
            string numId,
            int level,
            Dictionary<string, Dictionary<int, NumberingLevelInfo>> numberingMap)
        {
            NumberingLevelInfo? lvlInfo = null;
            if (numberingMap.TryGetValue(numId, out var levels))
            {
                levels.TryGetValue(level, out lvlInfo);
            }

            return new ParagraphListDto
            {
                ListKey = $"num-{numId}",
                Level = level,
                NumberFormat = lvlInfo?.NumberFormat ?? "decimal",
                LevelText = lvlInfo?.LevelText
            };
        }

        private static TemplateStructureConfigDto? ParseStructureConfig(ZipArchive archive)
        {
            var entry = archive.GetEntry("word/udata/data.json");
            if (entry == null) return null;

            try
            {
                using var sr = new StreamReader(entry.Open(), Encoding.UTF8);
                var json = sr.ReadToEnd();
                using var doc = JsonDocument.Parse(json);
                var config = new TemplateStructureConfigDto();

                if (doc.RootElement.TryGetProperty("Structure", out var structureEl)
                    && structureEl.TryGetProperty("Partitions", out var partitionsEl)
                    && partitionsEl.ValueKind == JsonValueKind.Array)
                {
                    foreach (var p in partitionsEl.EnumerateArray())
                    {
                        var name = p.TryGetProperty("Name", out var nEl) ? nEl.GetString() : null;
                        bool isReq = p.TryGetProperty("IsRequired", out var rEl) && rEl.ValueKind == JsonValueKind.True;
                        if (!string.IsNullOrWhiteSpace(name))
                        {
                            config.Partitions.Add(new TemplatePartitionDto
                            {
                                Name = name!,
                                IsRequired = isReq
                            });
                        }
                    }
                }

                if (doc.RootElement.TryGetProperty("DefaultPreferences", out var prefEl)
                    && prefEl.ValueKind == JsonValueKind.Object)
                {
                    if (prefEl.TryGetProperty("PictureNumberingMode", out var pm) && pm.TryGetInt32(out var pmVal))
                        config.PictureNumberingMode = pmVal;
                    if (prefEl.TryGetProperty("TableNumberingMode", out var tm) && tm.TryGetInt32(out var tmVal))
                        config.TableNumberingMode = tmVal;
                    if (prefEl.TryGetProperty("FormulaNumberingMode", out var fm) && fm.TryGetInt32(out var fmVal))
                        config.FormulaNumberingMode = fmVal;
                }

                return config.Partitions.Count > 0 || config.PictureNumberingMode.HasValue ? config : null;
            }
            catch
            {
                return null;
            }
        }

        private static Dictionary<string, string> ParseRelationships(XDocument? relsXml)
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (relsXml?.Root == null) return map;

            foreach (var rel in relsXml.Root.Elements(RelNs + "Relationship"))
            {
                var id = (string?)rel.Attribute("Id");
                var target = (string?)rel.Attribute("Target");
                if (!string.IsNullOrWhiteSpace(id) && !string.IsNullOrWhiteSpace(target))
                {
                    map[id!] = target!;
                }
            }
            return map;
        }

        private static TextRunDto ParseRunProperties(XElement? rPr)
        {
            var run = new TextRunDto();
            if (rPr == null) return run;

            var rFonts = rPr.Element(W + "rFonts");
            run.FontName = (string?)rFonts?.Attribute(W + "ascii")
                           ?? (string?)rFonts?.Attribute(W + "hAnsi")
                           ?? (string?)rFonts?.Attribute(W + "cs");

            run.FontSize = ParseHalfPointsToPt((string?)rPr.Element(W + "sz")?.Attribute(W + "val"));
            if (rPr.Element(W + "b") != null) run.Bold = ParseOnOff(rPr.Element(W + "b"));
            if (rPr.Element(W + "i") != null) run.Italic = ParseOnOff(rPr.Element(W + "i"));

            var uElem = rPr.Element(W + "u");
            if (uElem != null)
            {
                var uVal = (string?)uElem.Attribute(W + "val");
                run.Underline = !string.Equals(uVal, "none", StringComparison.OrdinalIgnoreCase);
            }

            if (rPr.Element(W + "caps") != null) run.AllCaps = ParseOnOff(rPr.Element(W + "caps"));

            var colorVal = (string?)rPr.Element(W + "color")?.Attribute(W + "val");
            if (!string.IsNullOrWhiteSpace(colorVal) && !string.Equals(colorVal, "auto", StringComparison.OrdinalIgnoreCase))
            {
                run.ColorHex = colorVal;
            }

            var spacingVal = ParseTwipsToPt((string?)rPr.Element(W + "spacing")?.Attribute(W + "val"));
            if (spacingVal.HasValue && Math.Abs(spacingVal.Value) > 0.01)
            {
                run.LetterSpacingPt = spacingVal;
            }

            return run;
        }

        private static TextRunDto CloneRunStyle(TextRunDto src) => new TextRunDto
        {
            FontName = src.FontName,
            FontSize = src.FontSize,
            Bold = src.Bold,
            Italic = src.Italic,
            Underline = src.Underline,
            AllCaps = src.AllCaps,
            ColorHex = src.ColorHex,
            LetterSpacingPt = src.LetterSpacingPt
        };

        private static List<TextRunDto> MergeAdjacentRuns(List<TextRunDto> runs)
        {
            if (runs.Count <= 1) return runs;
            var merged = new List<TextRunDto>(runs.Count);
            foreach (var r in runs)
            {
                if (merged.Count > 0 && CanMergeRuns(merged[merged.Count - 1], r))
                {
                    merged[merged.Count - 1].Text += r.Text;
                }
                else
                {
                    merged.Add(r);
                }
            }
            return merged;
        }

        private static bool CanMergeRuns(TextRunDto a, TextRunDto b)
        {
            if (a.Image != null || b.Image != null) return false;
            if (!string.IsNullOrWhiteSpace(a.FieldCode) || !string.IsNullOrWhiteSpace(b.FieldCode)) return false;

            return string.Equals(a.FontName, b.FontName, StringComparison.OrdinalIgnoreCase)
                && a.FontSize == b.FontSize
                && a.Bold == b.Bold
                && a.Italic == b.Italic
                && a.Underline == b.Underline
                && a.AllCaps == b.AllCaps
                && string.Equals(a.ColorHex, b.ColorHex, StringComparison.OrdinalIgnoreCase)
                && a.LetterSpacingPt == b.LetterSpacingPt;
        }

        private static TableBordersDto? ParseBorders(XElement? bordersElem)
        {
            if (bordersElem == null) return null;

            var dto = new TableBordersDto
            {
                Top = ParseBorder(bordersElem.Element(W + "top")),
                Bottom = ParseBorder(bordersElem.Element(W + "bottom")),
                Left = ParseBorder(bordersElem.Element(W + "left")),
                Right = ParseBorder(bordersElem.Element(W + "right")),
                InsideH = ParseBorder(bordersElem.Element(W + "insideH")),
                InsideV = ParseBorder(bordersElem.Element(W + "insideV"))
            };

            bool any = dto.Top != null || dto.Bottom != null || dto.Left != null
                       || dto.Right != null || dto.InsideH != null || dto.InsideV != null;
            return any ? dto : null;
        }

        private static BorderDto? ParseBorder(XElement? bElem)
        {
            if (bElem == null) return null;
            var style = (string?)bElem.Attribute(W + "val");
            if (string.IsNullOrWhiteSpace(style)) return null;

            // w:sz is in eighths of a point
            double? sizePt = null;
            var szVal = ParseInt((string?)bElem.Attribute(W + "sz"));
            if (szVal.HasValue && szVal.Value > 0)
            {
                sizePt = Math.Round(szVal.Value / 8.0, 2);
            }

            var color = (string?)bElem.Attribute(W + "color");
            if (string.Equals(color, "auto", StringComparison.OrdinalIgnoreCase)) color = null;

            return new BorderDto
            {
                Style = style!,
                SizePt = sizePt,
                ColorHex = color
            };
        }

        private static TableOfContentsDto ParseTocInstruction(string instr)
        {
            int upper = 1;
            int lower = 3;
            var m = Regex.Match(instr, @"\\o\s*""?(\d+)\s*-\s*(\d+)""?", RegexOptions.IgnoreCase);
            if (m.Success)
            {
                int.TryParse(m.Groups[1].Value, out upper);
                int.TryParse(m.Groups[2].Value, out lower);
            }

            return new TableOfContentsDto
            {
                UpperHeadingLevel = Math.Max(1, upper),
                LowerHeadingLevel = Math.Max(upper, lower),
                UseHyperlinks = instr.IndexOf(@"\h", StringComparison.OrdinalIgnoreCase) >= 0
            };
        }

        private static bool IsFieldClosedInSameParagraph(XElement pElem, string tocInstr)
        {
            int depth = 0;
            bool sawToc = false;
            foreach (var elem in pElem.Descendants())
            {
                if (elem.Name == W + "fldChar")
                {
                    var t = (string?)elem.Attribute(W + "fldCharType");
                    if (string.Equals(t, "begin", StringComparison.OrdinalIgnoreCase)) depth++;
                    else if (string.Equals(t, "end", StringComparison.OrdinalIgnoreCase))
                    {
                        depth = Math.Max(0, depth - 1);
                        if (sawToc && depth == 0) return true;
                    }
                }
                else if (elem.Name == W + "instrText" && elem.Value.Trim().Equals(tocInstr, StringComparison.Ordinal))
                {
                    sawToc = true;
                }
            }
            return false;
        }

        private static string ExtractPlainParagraphText(XElement pElem)
        {
            var sb = new StringBuilder();
            foreach (var r in EnumerateParagraphContentNodes(pElem))
            {
                if (r.Name != W + "r") continue;
                foreach (var child in r.Elements())
                {
                    if (child.Name == W + "t") sb.Append(child.Value);
                    else if (child.Name == W + "tab") sb.Append('\t');
                    else if (child.Name == W + "br" && !string.Equals((string?)child.Attribute(W + "type"), "page", StringComparison.OrdinalIgnoreCase))
                        sb.Append('\n');
                }
            }
            return sb.ToString();
        }

        private static bool HasEmbeddedImage(XElement pElem)
        {
            return EnumerateParagraphContentNodes(pElem)
                .Any(r => r.Descendants(A + "blip").Any());
        }

        private static string ResolveStyleName(string? styleId, Dictionary<string, RawStyleInfo> stylesById)
        {
            if (!string.IsNullOrWhiteSpace(styleId) && stylesById.TryGetValue(styleId!, out var info))
            {
                return info.Name;
            }
            return "Normal";
        }

        private static string ParseSectionBreakType(XElement sectPr)
        {
            var val = (string?)sectPr.Element(W + "type")?.Attribute(W + "val");
            if (string.Equals(val, "continuous", StringComparison.OrdinalIgnoreCase))
                return "Continuous";
            return "NextPage";
        }

        private static XDocument? LoadXmlEntry(ZipArchive archive, string entryPath)
        {
            var entry = archive.GetEntry(entryPath);
            if (entry == null) return null;
            using var s = entry.Open();
            return XDocument.Load(s);
        }

        private static string NormalizeWordTargetPath(string target)
        {
            var normalized = target.Replace('\\', '/').TrimStart('/');
            if (normalized.StartsWith("word/", StringComparison.OrdinalIgnoreCase))
                return normalized;
            return "word/" + normalized;
        }

        private static double? ParseTwipsToPt(string? val)
        {
            if (string.IsNullOrWhiteSpace(val)) return null;
            if (double.TryParse(val, NumberStyles.Float, CultureInfo.InvariantCulture, out var twips))
            {
                return Math.Round(twips / 20.0, 2);
            }
            return null;
        }

        private static double? ParseHalfPointsToPt(string? val)
        {
            if (string.IsNullOrWhiteSpace(val)) return null;
            if (double.TryParse(val, NumberStyles.Float, CultureInfo.InvariantCulture, out var halfPts))
            {
                return Math.Round(halfPts / 2.0, 1);
            }
            return null;
        }

        private static double? ParseEmuToPt(string? val)
        {
            if (string.IsNullOrWhiteSpace(val)) return null;
            if (double.TryParse(val, NumberStyles.Float, CultureInfo.InvariantCulture, out var emu) && emu > 0)
            {
                return Math.Round(emu / 12700.0, 2);
            }
            return null;
        }

        private static double? ParseLineSpacingMultiple(XElement? spacingElem)
        {
            if (spacingElem == null) return null;
            var lineVal = ParseInt((string?)spacingElem.Attribute(W + "line"));
            var lineRule = (string?)spacingElem.Attribute(W + "lineRule");
            if (!lineVal.HasValue || lineVal.Value <= 0) return null;

            if (string.IsNullOrWhiteSpace(lineRule) || string.Equals(lineRule, "auto", StringComparison.OrdinalIgnoreCase))
            {
                return Math.Round(lineVal.Value / 240.0, 2);
            }
            return null;
        }

        private static int? ParseOutlineLevel(XElement? elem)
        {
            if (elem == null) return null;
            var raw = ParseInt((string?)elem.Attribute(W + "val"));
            if (!raw.HasValue || raw.Value < 0 || raw.Value > 8) return null;
            return raw.Value + 1; // OpenXML outlineLvl is 0-based (0 = Heading 1)
        }

        private static bool ParseOnOff(XElement? elem)
        {
            if (elem == null) return false;
            var val = (string?)elem.Attribute(W + "val");
            if (string.IsNullOrWhiteSpace(val)) return true;
            return !string.Equals(val, "0", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(val, "false", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(val, "off", StringComparison.OrdinalIgnoreCase);
        }

        private static int? ParseInt(string? val)
        {
            if (int.TryParse(val, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n))
                return n;
            return null;
        }

        private static string? MapAlignment(string? jc)
        {
            if (string.IsNullOrWhiteSpace(jc)) return null;
            return jc!.ToLowerInvariant() switch
            {
                "left" or "start" => "Left",
                "center" => "Center",
                "right" or "end" => "Right",
                "both" or "distribute" => "Justify",
                _ => null
            };
        }

        private static string? MapVerticalAlignment(string? vAlign)
        {
            if (string.IsNullOrWhiteSpace(vAlign)) return null;
            return vAlign!.ToLowerInvariant() switch
            {
                "top" => "Top",
                "center" => "Center",
                "bottom" => "Bottom",
                _ => null
            };
        }
    }
}
