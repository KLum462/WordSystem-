using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml;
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
        private static readonly XNamespace Vml = "urn:schemas-microsoft-com:vml";
        private static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        private static readonly XNamespace Pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
        private static readonly XNamespace Dc = "http://purl.org/dc/elements/1.1/";
        private static readonly XNamespace DcTerms = "http://purl.org/dc/terms/";

        private const int MaxZipEntries = 1000;
        private const long MaxUncompressedBytes = 150L * 1024 * 1024; // 150 MB
        private const long MaxXmlPartChars = 50_000_000;
        private const long MaxFlatOpcXmlChars = 150_000_000;
        private const long MaxCharactersFromEntities = 1024;
        private static readonly TimeSpan RegexTimeout = TimeSpan.FromSeconds(1);

        private sealed class ArchiveReadBudget
        {
            private readonly long _maxTotalBytes;
            private long _totalBytesRead;

            public ArchiveReadBudget(long maxTotalBytes)
            {
                _maxTotalBytes = maxTotalBytes;
            }

            public byte[] ReadEntryBytes(ZipArchiveEntry entry)
            {
                using var es = entry.Open();
                using var ms = new MemoryStream();
                var buffer = new byte[81920];
                int read;
                while ((read = es.Read(buffer, 0, buffer.Length)) > 0)
                {
                    _totalBytesRead += read;
                    if (_totalBytesRead > _maxTotalBytes)
                    {
                        throw new InvalidDataException(
                            $"OpenXML archive uncompressed content exceeds maximum allowed limit of {_maxTotalBytes / (1024 * 1024)} MB.");
                    }

                    ms.Write(buffer, 0, read);
                }

                return ms.ToArray();
            }
        }

        private static XmlReaderSettings CreateSafeXmlReaderSettings(long maxCharactersInDocument) => new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersFromEntities = MaxCharactersFromEntities,
            MaxCharactersInDocument = maxCharactersInDocument
        };

        private sealed class RawStyleInfo
        {
            public string StyleId { get; set; } = string.Empty;
            public string Name { get; set; } = string.Empty;
            public string? BasedOnId { get; set; }
            public string Type { get; set; } = "paragraph";
            public bool IsDefault { get; set; }
            public bool IsCustom { get; set; }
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
            public int? NumLevel { get; set; }
        }

        private sealed class NumberingLevelInfo
        {
            public string? ListKey { get; set; }
            public string? NumberFormat { get; set; }
            public string? LevelText { get; set; }
            public double? FirstLineIndentPt { get; set; }
            public double? LeftIndentPt { get; set; }
            public double? RightIndentPt { get; set; }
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

        /// <summary>
        /// Converts a Flat OPC XML package (such as Microsoft Word COM's Document.WordOpenXML)
        /// into an in-memory OpenXML ZIP archive and extracts the full lossless DocumentDto
        /// including embedded images, headers/footers, styles, and tables — even for unsaved documents.
        /// </summary>
        public static DocumentDto ExtractDocumentFromFlatOpcXml(
            string flatOpcXml,
            string? sourceFileName = null,
            string? overrideId = null,
            string? overrideTitle = null)
        {
            if (string.IsNullOrWhiteSpace(flatOpcXml))
            {
                throw new ArgumentException("Flat OPC XML cannot be empty.", nameof(flatOpcXml));
            }

            XDocument pkgDoc;
            try
            {
                using var sr = new StringReader(flatOpcXml);
                using var reader = XmlReader.Create(sr, CreateSafeXmlReaderSettings(MaxFlatOpcXmlChars));
                pkgDoc = XDocument.Load(reader);
            }
            catch (XmlException ex)
            {
                throw new InvalidDataException($"Invalid or unsafe Flat OPC XML: {ex.Message}", ex);
            }

            var root = pkgDoc.Root ?? throw new InvalidDataException("Invalid Flat OPC XML: missing root element.");

            using var zipStream = new MemoryStream();
            using (var archive = new ZipArchive(zipStream, ZipArchiveMode.Create, leaveOpen: true))
            {
                int partCount = 0;
                long totalDecodedBytes = 0;
                foreach (var part in root.Elements(Pkg + "part"))
                {
                    if (++partCount > MaxZipEntries)
                    {
                        throw new InvalidDataException($"Flat OPC package contains too many parts (> {MaxZipEntries}).");
                    }

                    var partName = ((string?)part.Attribute(Pkg + "name") ?? string.Empty).TrimStart('/');
                    if (string.IsNullOrWhiteSpace(partName)) continue;

                    var xmlData = part.Element(Pkg + "xmlData");
                    var binaryData = part.Element(Pkg + "binaryData");

                    if (xmlData != null && xmlData.Elements().Any())
                    {
                        var entry = archive.CreateEntry(partName, CompressionLevel.Fastest);
                        using var es = entry.Open();
                        using var sw = new StreamWriter(es, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
                        var innerDoc = new XDocument(new XDeclaration("1.0", "utf-8", "yes"), xmlData.Elements().First());
                        innerDoc.Save(sw);
                    }
                    else if (binaryData != null && !string.IsNullOrWhiteSpace(binaryData.Value))
                    {
                        var cleanedBase64 = Regex.Replace(binaryData.Value, @"\s+", string.Empty, RegexOptions.None, RegexTimeout);
                        byte[] bytes;
                        try
                        {
                            bytes = Convert.FromBase64String(cleanedBase64);
                        }
                        catch (FormatException) when (partName.StartsWith("word/media/", StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }
                        totalDecodedBytes += bytes.Length;
                        if (totalDecodedBytes > MaxUncompressedBytes)
                        {
                            throw new InvalidDataException(
                                $"Flat OPC package binary content exceeds maximum allowed limit of {MaxUncompressedBytes / (1024 * 1024)} MB.");
                        }

                        var entry = archive.CreateEntry(partName, CompressionLevel.Fastest);
                        using var es = entry.Open();
                        es.Write(bytes, 0, bytes.Length);
                    }
                }
            }

            zipStream.Position = 0;
            return ExtractDocumentFromStream(zipStream, sourceFileName, overrideId, overrideTitle);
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

            if (archive.Entries.Count > MaxZipEntries)
            {
                throw new InvalidDataException($"OpenXML archive contains too many entries ({archive.Entries.Count} > {MaxZipEntries}).");
            }

            var budget = new ArchiveReadBudget(MaxUncompressedBytes);

            var docXml = LoadXmlEntry(archive, "word/document.xml", budget)
                ?? throw new InvalidDataException("Invalid .docx/.dotx archive: missing word/document.xml.");
            var stylesXml = LoadXmlEntry(archive, "word/styles.xml", budget);
            var numberingXml = LoadXmlEntry(archive, "word/numbering.xml", budget);
            var relsXml = LoadXmlEntry(archive, "word/_rels/document.xml.rels", budget);
            var coreXml = LoadXmlEntry(archive, "docProps/core.xml", budget);

            var rels = ParseRelationships(relsXml);
            var numberingMap = ParseNumbering(numberingXml);
            var (stylesById, defaultFont, defaultFontSize) = ParseStyles(stylesXml);
            var structureConfig = ParseStructureConfig(archive, budget);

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

                        var paraDto = ParseParagraph(pElem, sdtInfo, stylesById, numberingMap, rels, archive, budget, usedStyleIds);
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
                    var tableDto = ParseTable(child, $"Table{tableCounter}", stylesById, numberingMap, rels, archive, budget, usedStyleIds);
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
                primaryHeadersFooters = ParseHeadersFooters(sectionProps[0].SectPr, rels, archive, budget, stylesById, numberingMap, usedStyleIds);

                for (int i = 0; i < sectionProps.Count - 1; i++)
                {
                    var breakBlock = sectionProps[i].BreakBlock;
                    if (breakBlock != null)
                    {
                        var nextSectPr = sectionProps[i + 1].SectPr;
                        breakBlock.PageSetup = ParsePageSetup(nextSectPr);
                        breakBlock.HeadersFooters = ParseHeadersFooters(nextSectPr, rels, archive, budget, stylesById, numberingMap, usedStyleIds);
                    }
                }
            }

            // Include custom template styles and the base styles needed to re-create them.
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
            ArchiveReadBudget budget,
            HashSet<string> usedStyleIds)
        {
            var pPr = pElem.Element(W + "pPr");
            var styleId = (string?)pPr?.Element(W + "pStyle")?.Attribute(W + "val");
            if (!string.IsNullOrWhiteSpace(styleId))
            {
                usedStyleIds.Add(styleId!);
            }

            var resolvedStyle = ResolveEffectiveStyle(styleId, stylesById, numberingMap);
            string styleName = !string.IsNullOrWhiteSpace(resolvedStyle?.Name) ? resolvedStyle!.Name : "Normal";

            var runs = ExtractRuns(pElem, rels, archive, budget);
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

            // A directly assigned list can carry its own indents in numbering.xml.
            var pNumPr = pPr?.Element(W + "numPr");
            string? numId = (string?)pNumPr?.Element(W + "numId")?.Attribute(W + "val") ?? resolvedStyle?.NumId;
            int ilvl = ParseInt((string?)pNumPr?.Element(W + "ilvl")?.Attribute(W + "val")) ?? resolvedStyle?.NumLevel ?? 0;
            var level = GetNumberingLevel(numId, ilvl, numberingMap);
            var directLevel = pNumPr != null ? level : null;

            // Direct paragraph formatting overrides
            string? alignment = MapAlignment((string?)pPr?.Element(W + "jc")?.Attribute(W + "val")) ?? resolvedStyle?.Alignment;
            var ind = pPr?.Element(W + "ind");
            double? firstLinePt = ParseFirstLineIndent(ind) ?? directLevel?.FirstLineIndentPt ?? resolvedStyle?.FirstLineIndentPt;
            double? leftIndentPt = ParseTwipsToPt((string?)ind?.Attribute(W + "left")) ?? directLevel?.LeftIndentPt ?? resolvedStyle?.LeftIndentPt;
            double? rightIndentPt = ParseTwipsToPt((string?)ind?.Attribute(W + "right")) ?? directLevel?.RightIndentPt ?? resolvedStyle?.RightIndentPt;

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

            bool hasImage = runs.Any(r => r.Image != null);
            bool hasField = runs.Any(r => !string.IsNullOrWhiteSpace(r.FieldCode));
            bool hasMath = runs.Any(r => !string.IsNullOrWhiteSpace(r.MathLatex));
            bool isEmpty = string.IsNullOrWhiteSpace(fullText) && !hasImage && !hasField && !hasMath;

            // Keep Runs only when there is meaningful inline formatting, images, math, fields, or multiple styled segments
            bool hasRichRuns = runs.Any(r =>
                r.Bold.HasValue || r.Italic.HasValue || r.Underline.HasValue || r.AllCaps.HasValue
                || r.FontSize.HasValue || !string.IsNullOrWhiteSpace(r.FontName)
                || !string.IsNullOrWhiteSpace(r.ColorHex) || r.LetterSpacingPt.HasValue
                || !string.IsNullOrWhiteSpace(r.FieldCode) || !string.IsNullOrWhiteSpace(r.MathLatex) || r.Image != null);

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
                PageBreakBefore = pageBreakBefore,
                KeepWithNext = keepWithNext,
                IsEmpty = isEmpty ? true : null,
                ListNumbering = ResolveListNumbering(numId, ilvl, level),
                ContentControl = sdtInfo,
                Runs = hasRichRuns ? runs : null
            };
        }

        private static List<TextRunDto> ExtractRuns(XElement pElem, Dictionary<string, string> rels, ZipArchive archive, ArchiveReadBudget budget)
        {
            var rawRuns = new List<TextRunDto>();
            bool insideFieldInstr = false;
            string? pendingFieldCode = null;

            foreach (var node in EnumerateParagraphContentNodes(pElem))
            {
                if (node.Name == M + "oMathPara" || node.Name == M + "oMath")
                {
                    bool isDisplay = node.Name == M + "oMathPara";
                    var mathNodes = isDisplay
                        ? node.Elements(M + "oMath").ToList()
                        : new List<XElement> { node };

                    foreach (var oMath in mathNodes)
                    {
                        var latex = ConvertOmmlToLatex(oMath).Trim();
                        var plain = NormalizeMathUnicode(string.Concat(oMath.Descendants(M + "t").Select(t => t.Value))).Trim();
                        if (!string.IsNullOrWhiteSpace(latex) || !string.IsNullOrWhiteSpace(plain))
                        {
                            rawRuns.Add(new TextRunDto
                            {
                                Text = string.IsNullOrWhiteSpace(plain) ? latex : plain,
                                MathLatex = string.IsNullOrWhiteSpace(latex) ? plain : latex,
                                MathDisplay = isDisplay ? true : null
                            });
                        }
                    }
                    continue;
                }

                if (node.Name == W + "fldSimple")
                {
                    var instr = ((string?)node.Attribute(W + "instr") ?? string.Empty).Trim();
                    if (!string.IsNullOrWhiteSpace(instr))
                    {
                        var firstInnerRun = node.Element(W + "r");
                        var fieldRun = CloneRunStyle(ParseRunProperties(firstInnerRun?.Element(W + "rPr")));
                        fieldRun.FieldCode = instr;
                        rawRuns.Add(fieldRun);
                    }
                    continue;
                }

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
                        var img = ExtractImageFromDrawing(child, rels, archive, budget);
                        if (img != null)
                        {
                            rawRuns.Add(new TextRunDto { Image = img });
                        }
                    }
                    else if (child.Name == W + "pict")
                    {
                        var img = ExtractImageFromPict(child, rels, archive, budget);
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
                if (child.Name == W + "r"
                    || child.Name == W + "fldSimple"
                    || child.Name == M + "oMath"
                    || child.Name == M + "oMathPara")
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
                    // Take mc:Choice when present; fall back to mc:Fallback if Choice has no renderable content
                    var choice = child.Element(Mc + "Choice");
                    var fallback = child.Element(Mc + "Fallback");
                    var branch = choice ?? fallback;
                    if (branch != null)
                    {
                        foreach (var inner in EnumerateParagraphContentNodes(branch))
                            yield return inner;
                    }
                }
            }
        }

        private static EmbeddedImageDto? ExtractImageFromDrawing(XElement drawingElem, Dictionary<string, string> rels, ZipArchive archive, ArchiveReadBudget budget)
        {
            var blip = drawingElem.Descendants(A + "blip").FirstOrDefault();
            var embedId = (string?)blip?.Attribute(R + "embed") ?? (string?)blip?.Attribute(R + "link");
            if (string.IsNullOrWhiteSpace(embedId) || !rels.TryGetValue(embedId!, out var target))
                return null;

            var entryPath = NormalizeWordTargetPath(target);
            var entry = archive.GetEntry(entryPath);
            if (entry == null) return null;

            var bytes = budget.ReadEntryBytes(entry);

            // Read extent (cx, cy in EMUs: 1 pt = 12700 EMUs)
            var extent = drawingElem.Descendants(Wp + "extent").FirstOrDefault();
            double? widthPt = ParseEmuToPt((string?)extent?.Attribute("cx"));
            double? heightPt = ParseEmuToPt((string?)extent?.Attribute("cy"));

            var cNvPr = drawingElem.Descendants(Pic + "cNvPr").FirstOrDefault()
                        ?? drawingElem.Descendants(Wp + "docPr").FirstOrDefault();
            var name = (string?)cNvPr?.Attribute("name") ?? Path.GetFileName(entryPath);

            return new EmbeddedImageDto
            {
                Name = name,
                ContentType = ResolveImageContentType(entryPath),
                Base64Data = Convert.ToBase64String(bytes),
                WidthPt = widthPt,
                HeightPt = heightPt
            };
        }

        private static EmbeddedImageDto? ExtractImageFromPict(XElement pictElem, Dictionary<string, string> rels, ZipArchive archive, ArchiveReadBudget budget)
        {
            var imageData = pictElem.Descendants(Vml + "imagedata").FirstOrDefault();
            var relId = (string?)imageData?.Attribute(R + "id") ?? (string?)imageData?.Attribute(R + "embed");
            if (string.IsNullOrWhiteSpace(relId) || !rels.TryGetValue(relId!, out var target))
                return null;

            var entryPath = NormalizeWordTargetPath(target);
            var entry = archive.GetEntry(entryPath);
            if (entry == null) return null;

            var bytes = budget.ReadEntryBytes(entry);

            var shapeStyle = (string?)pictElem.Descendants(Vml + "shape").FirstOrDefault()?.Attribute("style") ?? string.Empty;
            double? widthPt = ParseCssPtFromStyle(shapeStyle, "width");
            double? heightPt = ParseCssPtFromStyle(shapeStyle, "height");
            var name = (string?)imageData?.Attribute("title") ?? Path.GetFileName(entryPath);

            return new EmbeddedImageDto
            {
                Name = name,
                ContentType = ResolveImageContentType(entryPath),
                Base64Data = Convert.ToBase64String(bytes),
                WidthPt = widthPt,
                HeightPt = heightPt
            };
        }

        private static string ResolveImageContentType(string entryPath)
        {
            var ext = Path.GetExtension(entryPath).ToLowerInvariant();
            return ext switch
            {
                ".png" => "image/png",
                ".gif" => "image/gif",
                ".bmp" => "image/bmp",
                ".svg" => "image/svg+xml",
                ".webp" => "image/webp",
                ".emf" => "image/x-emf",
                ".wmf" => "image/x-wmf",
                ".tif" or ".tiff" => "image/tiff",
                _ => "image/jpeg"
            };
        }

        private static double? ParseCssPtFromStyle(string style, string propName)
        {
            if (string.IsNullOrWhiteSpace(style)) return null;
            var m = Regex.Match(style, $@"(?:^|;)\s*{propName}\s*:\s*([\d.]+)\s*(pt|in|cm|mm|px)", RegexOptions.IgnoreCase, RegexTimeout);
            if (!m.Success || !double.TryParse(m.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var val))
                return null;

            return m.Groups[2].Value.ToLowerInvariant() switch
            {
                "pt" => Math.Round(val, 2),
                "in" => Math.Round(val * 72.0, 2),
                "cm" => Math.Round(val * 72.0 / 2.54, 2),
                "mm" => Math.Round(val * 72.0 / 25.4, 2),
                "px" => Math.Round(val * 0.75, 2),
                _ => null
            };
        }

        private static TableDto ParseTable(
            XElement tblElem,
            string tableName,
            Dictionary<string, RawStyleInfo> stylesById,
            Dictionary<string, Dictionary<int, NumberingLevelInfo>> numberingMap,
            Dictionary<string, string> rels,
            ZipArchive archive,
            ArchiveReadBudget budget,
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
                var nextVMerge = new Dictionary<int, TableCellDto>();

                int gridCol = 0;
                foreach (var (tc, sdtInfo) in EnumerateRowCells(tr))
                {
                    var tcPr = tc.Element(W + "tcPr");
                    int colSpan = Math.Max(1, ParseInt((string?)tcPr?.Element(W + "gridSpan")?.Attribute(W + "val")) ?? 1);
                    double? cellWidthPt = null;
                    var tcW = tcPr?.Element(W + "tcW");
                    if (tcW != null && string.Equals((string?)tcW.Attribute(W + "type"), "dxa", StringComparison.OrdinalIgnoreCase))
                    {
                        cellWidthPt = ParseTwipsToPt((string?)tcW.Attribute(W + "w"));
                    }

                    var vMergeElem = tcPr?.Element(W + "vMerge");
                    var mergeType = (string?)vMergeElem?.Attribute(W + "val");
                    bool isVMergeContinue = vMergeElem != null && (string.IsNullOrEmpty(mergeType)
                        || string.Equals(mergeType, "continue", StringComparison.OrdinalIgnoreCase));

                    if (isVMergeContinue && activeVMerge.TryGetValue(gridCol, out var originCell) && originCell.ColSpan == colSpan)
                    {
                        originCell.RowSpan++;
                        nextVMerge[gridCol] = originCell;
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
                                var pDto = ParseParagraph(pElem, innerSdt ?? sdtInfo, stylesById, numberingMap, rels, archive, budget, usedStyleIds);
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

                    if (string.Equals(mergeType, "restart", StringComparison.OrdinalIgnoreCase))
                    {
                        nextVMerge[gridCol] = cellDto;
                    }

                    rowDto.Cells.Add(cellDto);
                    plainRow.Add(cellPlainText);
                    gridCol += colSpan;
                }

                activeVMerge = nextVMerge;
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
            ArchiveReadBudget budget,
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
                var content = ParseHeaderFooterPart(rId, rels, archive, budget, stylesById, numberingMap, usedStyleIds);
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
                var content = ParseHeaderFooterPart(rId, rels, archive, budget, stylesById, numberingMap, usedStyleIds);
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
            ArchiveReadBudget budget,
            Dictionary<string, RawStyleInfo> stylesById,
            Dictionary<string, Dictionary<int, NumberingLevelInfo>> numberingMap,
            HashSet<string> usedStyleIds)
        {
            if (string.IsNullOrWhiteSpace(rId) || !rels.TryGetValue(rId!, out var target))
                return null;

            var entryPath = NormalizeWordTargetPath(target);
            var xml = LoadXmlEntry(archive, entryPath, budget);
            if (xml?.Root == null) return null;

            // Load relationships specific to this header/footer part (e.g. word/_rels/header1.xml.rels)
            // so images embedded inside headers/footers resolve properly.
            var partFileName = Path.GetFileName(entryPath);
            var partRelsPath = $"word/_rels/{partFileName}.rels";
            var partRels = ParseRelationships(LoadXmlEntry(archive, partRelsPath, budget));
            var effectiveRels = partRels.Count > 0 ? partRels : rels;

            var hfBlocks = new List<DocumentBlockDto>();
            bool showPageNum = false;
            string? pageNumAlign = null;
            int tblIdx = 0;

            foreach (var child in xml.Root.Elements())
            {
                if (child.Name == W + "tbl")
                {
                    tblIdx++;
                    var tbl = ParseTable(child, $"HeaderFooterTable{tblIdx}", stylesById, numberingMap, effectiveRels, archive, budget, usedStyleIds);
                    hfBlocks.Add(new DocumentBlockDto { Type = "table", Table = tbl });
                }
                else if (child.Name == W + "p" || child.Name == W + "sdt")
                {
                    foreach (var (pElem, sdtInfo) in UnwrapParagraphAndSdt(child))
                    {
                        var para = ParseParagraph(pElem, sdtInfo, stylesById, numberingMap, effectiveRels, archive, budget, usedStyleIds);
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
                    IsCustom = (string?)st.Attribute(W + "customStyle") is "1" or "true" or "on",
                    OutlineLevel = ParseOutlineLevel(pPr?.Element(W + "outlineLvl")),
                    FontName = runInfo.FontName,
                    FontSize = runInfo.FontSize,
                    Bold = runInfo.Bold,
                    Italic = runInfo.Italic,
                    Underline = runInfo.Underline,
                    AllCaps = runInfo.AllCaps,
                    ColorHex = runInfo.ColorHex,
                    Alignment = MapAlignment((string?)pPr?.Element(W + "jc")?.Attribute(W + "val")),
                    FirstLineIndentPt = ParseFirstLineIndent(ind),
                    LeftIndentPt = ParseTwipsToPt((string?)ind?.Attribute(W + "left")),
                    RightIndentPt = ParseTwipsToPt((string?)ind?.Attribute(W + "right")),
                    SpaceBeforePt = ParseTwipsToPt((string?)spacing?.Attribute(W + "before")),
                    SpaceAfterPt = ParseTwipsToPt((string?)spacing?.Attribute(W + "after")),
                    LineSpacingMultiple = ParseLineSpacingMultiple(spacing),
                    PageBreakBefore = pPr?.Element(W + "pageBreakBefore") != null ? ParseOnOff(pPr.Element(W + "pageBreakBefore")) : null,
                    KeepWithNext = pPr?.Element(W + "keepNext") != null ? ParseOnOff(pPr.Element(W + "keepNext")) : null,
                    KeepLinesTogether = pPr?.Element(W + "keepLines") != null ? ParseOnOff(pPr.Element(W + "keepLines")) : null,
                    NumId = (string?)numPr?.Element(W + "numId")?.Attribute(W + "val"),
                    NumLevel = ParseInt((string?)numPr?.Element(W + "ilvl")?.Attribute(W + "val"))
                };

                map[styleId!] = info;
            }

            return (map, defaultFont, defaultFontSize);
        }

        private static RawStyleInfo? ResolveEffectiveStyle(string? styleId, Dictionary<string, RawStyleInfo> stylesById,
            Dictionary<string, Dictionary<int, NumberingLevelInfo>> numberingMap)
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
                if (!string.IsNullOrWhiteSpace(s.NumId) || s.NumLevel.HasValue)
                {
                    if (!string.IsNullOrWhiteSpace(s.NumId)) merged.NumId = s.NumId;
                    if (s.NumLevel.HasValue) merged.NumLevel = s.NumLevel;
                    // The list level overrides the base style, then the current style takes precedence.
                    var level = GetNumberingLevel(merged.NumId, merged.NumLevel ?? 0, numberingMap);
                    merged.FirstLineIndentPt = level?.FirstLineIndentPt ?? merged.FirstLineIndentPt;
                    merged.LeftIndentPt = level?.LeftIndentPt ?? merged.LeftIndentPt;
                    merged.RightIndentPt = level?.RightIndentPt ?? merged.RightIndentPt;
                }
                if (s.FirstLineIndentPt.HasValue) merged.FirstLineIndentPt = s.FirstLineIndentPt;
                if (s.LeftIndentPt.HasValue) merged.LeftIndentPt = s.LeftIndentPt;
                if (s.RightIndentPt.HasValue) merged.RightIndentPt = s.RightIndentPt;
                if (s.SpaceBeforePt.HasValue) merged.SpaceBeforePt = s.SpaceBeforePt;
                if (s.SpaceAfterPt.HasValue) merged.SpaceAfterPt = s.SpaceAfterPt;
                if (s.LineSpacingMultiple.HasValue) merged.LineSpacingMultiple = s.LineSpacingMultiple;
                if (s.PageBreakBefore.HasValue) merged.PageBreakBefore = s.PageBreakBefore;
                if (s.KeepWithNext.HasValue) merged.KeepWithNext = s.KeepWithNext;
                if (s.KeepLinesTogether.HasValue) merged.KeepLinesTogether = s.KeepLinesTogether;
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
            idsToExport.AddRange(stylesById.Values
                .Where(s => s.Type == "paragraph" && (s.IsCustom || usedStyleIds.Contains(s.StyleId)))
                .Select(s => s.StyleId));

            for (int i = 0; i < idsToExport.Count; i++)
            {
                var id = idsToExport[i];
                if (!stylesById.TryGetValue(id, out var raw) || raw.Type != "paragraph") continue;
                if (!addedNames.Add(raw.Name)) continue;
                if (!string.IsNullOrWhiteSpace(raw.BasedOnId)) idsToExport.Add(raw.BasedOnId!);
                var effective = ResolveEffectiveStyle(id, stylesById, numberingMap);
                if (effective == null) continue;

                string? basedOnName = !string.IsNullOrWhiteSpace(raw.BasedOnId) && stylesById.TryGetValue(raw.BasedOnId!, out var parent)
                    ? parent.Name
                    : raw.BasedOnId;

                int ilvl = effective.NumLevel ?? 0;
                var listInfo = ResolveListNumbering(effective.NumId, ilvl, GetNumberingLevel(effective.NumId, ilvl, numberingMap));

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
            // Several list instances can share one abstract definition and must still count independently.
            var instanceCounts = numberingXml.Root.Elements(W + "num")
                .ToLookup(n => (string?)n.Element(W + "abstractNumId")?.Attribute(W + "val"));
            foreach (var abs in numberingXml.Root.Elements(W + "abstractNum"))
            {
                var absId = (string?)abs.Attribute(W + "abstractNumId");
                if (string.IsNullOrWhiteSpace(absId)) continue;
                var listKey = instanceCounts[absId].Count() == 1 ? (string?)abs.Element(W + "name")?.Attribute(W + "val") : null;

                var levels = new Dictionary<int, NumberingLevelInfo>();
                foreach (var lvl in abs.Elements(W + "lvl"))
                {
                    var ilvl = ParseInt((string?)lvl.Attribute(W + "ilvl"));
                    if (!ilvl.HasValue) continue;

                    levels[ilvl.Value] = ParseNumberingLevel(lvl, listKey);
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
                    // A concrete list can replace a level completely (e.g. "3.%1" in the GOST glossary).
                    // Never overwrite the shared abstract definition for sibling lists.
                    var overrides = num.Elements(W + "lvlOverride").Elements(W + "lvl").ToList();
                    if (overrides.Count > 0)
                    {
                        levels = new Dictionary<int, NumberingLevelInfo>(levels);
                        foreach (var lvl in overrides)
                        {
                            int? index = ParseInt((string?)lvl.Parent?.Attribute(W + "ilvl"));
                            if (!index.HasValue) continue;
                            levels.TryGetValue(index.Value, out var original);
                            levels[index.Value] = ParseNumberingLevel(lvl, original?.ListKey, original);
                        }
                    }
                    result[numId!] = levels;
                }
            }

            return result;
        }

        private static NumberingLevelInfo ParseNumberingLevel(XElement lvl, string? listKey, NumberingLevelInfo? original = null)
        {
            var ind = lvl.Element(W + "pPr")?.Element(W + "ind");
            return new NumberingLevelInfo
            {
                ListKey = listKey,
                NumberFormat = (string?)lvl.Element(W + "numFmt")?.Attribute(W + "val") ?? original?.NumberFormat,
                LevelText = (string?)lvl.Element(W + "lvlText")?.Attribute(W + "val") ?? original?.LevelText,
                FirstLineIndentPt = ParseFirstLineIndent(ind) ?? original?.FirstLineIndentPt,
                LeftIndentPt = ParseTwipsToPt((string?)ind?.Attribute(W + "left")) ?? original?.LeftIndentPt,
                RightIndentPt = ParseTwipsToPt((string?)ind?.Attribute(W + "right")) ?? original?.RightIndentPt
            };
        }

        private static NumberingLevelInfo? GetNumberingLevel(string? numId, int level,
            Dictionary<string, Dictionary<int, NumberingLevelInfo>> numberingMap) =>
            numId != null && numId != "0" && numberingMap.TryGetValue(numId, out var levels)
                && levels.TryGetValue(level, out var info) ? info : null;

        private static ParagraphListDto? ResolveListNumbering(string? numId, int level, NumberingLevelInfo? lvlInfo)
        {
            if (string.IsNullOrWhiteSpace(numId) || numId == "0") return null;
            return new ParagraphListDto
            {
                ListKey = lvlInfo?.ListKey ?? $"num-{numId}",
                Level = level,
                NumberFormat = lvlInfo?.NumberFormat ?? "decimal",
                LevelText = lvlInfo?.LevelText
            };
        }

        private static TemplateStructureConfigDto? ParseStructureConfig(ZipArchive archive, ArchiveReadBudget budget)
        {
            var entry = archive.GetEntry("word/udata/data.json");
            if (entry == null) return null;

            try
            {
                var bytes = budget.ReadEntryBytes(entry);
                using var ms = new MemoryStream(bytes, writable: false);
                using var sr = new StreamReader(ms, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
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
                    if (prefEl.TryGetProperty("PictureNumberingMode", out var pm) && pm.ValueKind == JsonValueKind.Number && pm.TryGetInt32(out var pmVal))
                        config.PictureNumberingMode = pmVal;
                    if (prefEl.TryGetProperty("TableNumberingMode", out var tm) && tm.ValueKind == JsonValueKind.Number && tm.TryGetInt32(out var tmVal))
                        config.TableNumberingMode = tmVal;
                    if (prefEl.TryGetProperty("FormulaNumberingMode", out var fm) && fm.ValueKind == JsonValueKind.Number && fm.TryGetInt32(out var fmVal))
                        config.FormulaNumberingMode = fmVal;
                }

                return config.Partitions.Count > 0 || config.PictureNumberingMode.HasValue
                    || config.TableNumberingMode.HasValue || config.FormulaNumberingMode.HasValue ? config : null;
            }
            catch (InvalidDataException)
            {
                throw;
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
                if (string.Equals((string?)rel.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase))
                    continue;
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

            run.LetterSpacingPt = ParseTwipsToPt((string?)rPr.Element(W + "spacing")?.Attribute(W + "val"));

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
            if (!string.IsNullOrWhiteSpace(a.MathLatex) || !string.IsNullOrWhiteSpace(b.MathLatex)) return false;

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
            var m = Regex.Match(instr, @"\\o\s*""?(\d+)\s*-\s*(\d+)""?", RegexOptions.IgnoreCase, RegexTimeout);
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
                .Any(r => r.Descendants(A + "blip").Any() || r.Descendants(Vml + "imagedata").Any());
        }

        /// <summary>
        /// Converts an Office Math Markup Language (OMML, m:oMath) element into clean LaTeX
        /// supporting fractions, subscripts/superscripts, roots, delimiters, functions, n-ary operators,
        /// accents, bars, and matrices.
        /// </summary>
        public static string ConvertOmmlToLatex(XElement elem)
        {
            if (elem == null) return string.Empty;

            if (elem.Name == M + "oMathPara" || elem.Name == M + "oMath" || elem.Name == M + "e" || elem.Name == M + "box"
                || elem.Name == M + "num" || elem.Name == M + "den" || elem.Name == M + "sub" || elem.Name == M + "sup"
                || elem.Name == M + "deg" || elem.Name == M + "fName" || elem.Name == M + "lim")
            {
                return string.Concat(elem.Elements().Select(ConvertOmmlToLatex));
            }

            if (elem.Name == M + "r")
            {
                var raw = string.Concat(elem.Elements(M + "t").Select(t => t.Value));
                return NormalizeMathUnicode(raw);
            }

            if (elem.Name == M + "f")
            {
                var fType = (string?)elem.Element(M + "fPr")?.Element(M + "type")?.Attribute(M + "val");
                var num = ConvertOmmlToLatex(elem.Element(M + "num")!).Trim();
                var den = ConvertOmmlToLatex(elem.Element(M + "den")!).Trim();
                if (string.Equals(fType, "lin", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(fType, "skw", StringComparison.OrdinalIgnoreCase))
                {
                    return $"({num})/({den})";
                }
                return $"\\frac{{{num}}}{{{den}}}";
            }

            if (elem.Name == M + "sSub")
            {
                var basePart = ConvertOmmlToLatex(elem.Element(M + "e")!).Trim();
                var subPart = ConvertOmmlToLatex(elem.Element(M + "sub")!).Trim();
                return $"{WrapBaseIfNeeded(basePart)}_{{{subPart}}}";
            }

            if (elem.Name == M + "sSup")
            {
                var basePart = ConvertOmmlToLatex(elem.Element(M + "e")!).Trim();
                var supPart = ConvertOmmlToLatex(elem.Element(M + "sup")!).Trim();
                return $"{WrapBaseIfNeeded(basePart)}^{{{supPart}}}";
            }

            if (elem.Name == M + "sSubSup")
            {
                var basePart = ConvertOmmlToLatex(elem.Element(M + "e")!).Trim();
                var subPart = ConvertOmmlToLatex(elem.Element(M + "sub")!).Trim();
                var supPart = ConvertOmmlToLatex(elem.Element(M + "sup")!).Trim();
                return $"{WrapBaseIfNeeded(basePart)}_{{{subPart}}}^{{{supPart}}}";
            }

            if (elem.Name == M + "sPre")
            {
                var subPart = ConvertOmmlToLatex(elem.Element(M + "sub")!).Trim();
                var supPart = ConvertOmmlToLatex(elem.Element(M + "sup")!).Trim();
                var basePart = ConvertOmmlToLatex(elem.Element(M + "e")!).Trim();
                return $"{{}}_{{{subPart}}}^{{{supPart}}}{basePart}";
            }

            if (elem.Name == M + "rad")
            {
                var deg = elem.Element(M + "deg");
                var degText = deg != null ? ConvertOmmlToLatex(deg).Trim() : string.Empty;
                var body = ConvertOmmlToLatex(elem.Element(M + "e")!).Trim();
                return string.IsNullOrWhiteSpace(degText)
                    ? $"\\sqrt{{{body}}}"
                    : $"\\sqrt[{degText}]{{{body}}}";
            }

            if (elem.Name == M + "d")
            {
                var dPr = elem.Element(M + "dPr");
                var beg = (string?)dPr?.Element(M + "begChr")?.Attribute(M + "val") ?? "(";
                var end = (string?)dPr?.Element(M + "endChr")?.Attribute(M + "val") ?? ")";
                var sep = (string?)dPr?.Element(M + "sepChr")?.Attribute(M + "val") ?? ",";
                // pmatrix already includes its surrounding parentheses in LaTeX.
                var argument = elem.Element(M + "e");
                if (beg == "(" && end == ")" && argument?.Element(M + "m") != null
                    && !argument.Elements().Skip(1).Any() && !elem.Elements(M + "e").Skip(1).Any())
                    return ConvertOmmlToLatex(argument);
                var parts = elem.Elements(M + "e").Select(e => ConvertOmmlToLatex(e).Trim()).ToList();
                var joined = string.Join(sep + " ", parts);
                var leftToken = MapLatexDelimiter(beg);
                var rightToken = MapLatexDelimiter(end);
                return $"\\left{leftToken}{joined}\\right{rightToken}";
            }

            if (elem.Name == M + "func")
            {
                var fNameElem = elem.Element(M + "fName");
                var fNameRaw = fNameElem != null ? ConvertOmmlToLatex(fNameElem).Trim() : string.Empty;
                var arg = elem.Element(M + "e") != null ? ConvertOmmlToLatex(elem.Element(M + "e")!).Trim() : string.Empty;
                var formattedName = FormatLatexFuncName(fNameRaw);
                return $"{formattedName}{arg}";
            }

            if (elem.Name == M + "nary")
            {
                var chr = (string?)elem.Element(M + "naryPr")?.Element(M + "chr")?.Attribute(M + "val") ?? "∫";
                var op = chr switch
                {
                    "∑" => "\\sum",
                    "∏" => "\\prod",
                    "∫" => "\\int",
                    "∮" => "\\oint",
                    _ => chr
                };
                var sub = elem.Element(M + "sub") != null ? ConvertOmmlToLatex(elem.Element(M + "sub")!).Trim() : string.Empty;
                var sup = elem.Element(M + "sup") != null ? ConvertOmmlToLatex(elem.Element(M + "sup")!).Trim() : string.Empty;
                var body = elem.Element(M + "e") != null ? ConvertOmmlToLatex(elem.Element(M + "e")!).Trim() : string.Empty;
                var sb = new StringBuilder(op);
                if (!string.IsNullOrWhiteSpace(sub)) sb.Append($"_{{{sub}}}");
                if (!string.IsNullOrWhiteSpace(sup)) sb.Append($"^{{{sup}}}");
                if (!string.IsNullOrWhiteSpace(body)) sb.Append(' ').Append(body);
                return sb.ToString();
            }

            if (elem.Name == M + "limLow" || elem.Name == M + "limUpp")
            {
                var basePart = elem.Element(M + "e") != null ? ConvertOmmlToLatex(elem.Element(M + "e")!).Trim() : string.Empty;
                var limPart = elem.Element(M + "lim") != null ? ConvertOmmlToLatex(elem.Element(M + "lim")!).Trim() : string.Empty;
                var op = elem.Name == M + "limLow" ? "_" : "^";
                return $"{FormatLatexFuncName(basePart)}{op}{{{limPart}}}";
            }

            if (elem.Name == M + "acc")
            {
                var chr = (string?)elem.Element(M + "accPr")?.Element(M + "chr")?.Attribute(M + "val") ?? "^";
                var body = elem.Element(M + "e") != null ? ConvertOmmlToLatex(elem.Element(M + "e")!).Trim() : string.Empty;
                var cmd = chr switch
                {
                    "¯" or "̄" => "\\bar",
                    "→" or "⃗" => "\\vec",
                    "~" or "̃" => "\\tilde",
                    _ => "\\hat"
                };
                return $"{cmd}{{{body}}}";
            }

            if (elem.Name == M + "bar")
            {
                var body = elem.Element(M + "e") != null ? ConvertOmmlToLatex(elem.Element(M + "e")!).Trim() : string.Empty;
                return $"\\overline{{{body}}}";
            }

            if (elem.Name == M + "m")
            {
                var rows = elem.Elements(M + "mr")
                    .Select(mr => string.Join(" & ", mr.Elements(M + "e").Select(e => ConvertOmmlToLatex(e).Trim())));
                return "\\begin{pmatrix}" + string.Join(@" \\ ", rows) + "\\end{pmatrix}";
            }

            // Fallback: traverse any unknown container's child math elements
            if (elem.Name.Namespace == M && elem.HasElements && !elem.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal))
            {
                return string.Concat(elem.Elements().Select(ConvertOmmlToLatex));
            }

            return string.Empty;
        }

        private static string WrapBaseIfNeeded(string basePart)
        {
            if (string.IsNullOrEmpty(basePart)) return "{}";
            if (basePart.StartsWith("\\", StringComparison.Ordinal) || basePart.Length == 1) return basePart;
            var formatted = FormatLatexFuncName(basePart).TrimEnd();
            return formatted.StartsWith("\\", StringComparison.Ordinal) ? formatted : $"{{{basePart}}}";
        }

        private static string MapLatexDelimiter(string ch) => ch switch
        {
            "" => ".",
            "{" => "\\{",
            "}" => "\\}",
            "|" or "∣" => "|",
            _ => ch
        };

        private static string FormatLatexFuncName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return string.Empty;
            if (name.StartsWith("\\", StringComparison.Ordinal)) return name + " ";
            var lower = name.Trim().ToLowerInvariant();
            return lower switch
            {
                "max" or "min" or "log" or "ln" or "sin" or "cos" or "tan" or "tg" or "ctg" or "exp" or "lim" or "abs" => $"\\{lower} ",
                _ => name
            };
        }

        /// <summary>
        /// Normalizes Unicode Mathematical Alphanumeric Symbols (e.g. U+1D44E '𝑎' -> 'a') into readable ASCII characters.
        /// </summary>
        private static string NormalizeMathUnicode(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            var sb = new StringBuilder(text.Length);
            for (int i = 0; i < text.Length; i++)
            {
                int cp = char.ConvertToUtf32(text, i);
                if (char.IsHighSurrogate(text[i])) i++;

                if (cp == 0x210E) { sb.Append('h'); continue; } // Planck constant italic h
                if (cp >= 0x1D400 && cp <= 0x1D6A3)
                {
                    // Bold/Italic/Bold-Italic/Sans/Monospace Latin blocks are 52-char cycles (A-Z, a-z)
                    int offset = (cp - 0x1D400) % 52;
                    sb.Append(offset < 26 ? (char)('A' + offset) : (char)('a' + (offset - 26)));
                    continue;
                }
                if (cp >= 0x1D7CE && cp <= 0x1D7FF)
                {
                    int digit = (cp - 0x1D7CE) % 10;
                    sb.Append((char)('0' + digit));
                    continue;
                }

                sb.Append(char.ConvertFromUtf32(cp));
            }
            return sb.ToString();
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

        private static XDocument? LoadXmlEntry(ZipArchive archive, string entryPath, ArchiveReadBudget budget)
        {
            var entry = archive.GetEntry(entryPath);
            if (entry == null) return null;

            var bytes = budget.ReadEntryBytes(entry);
            try
            {
                using var ms = new MemoryStream(bytes, writable: false);
                using var reader = XmlReader.Create(ms, CreateSafeXmlReaderSettings(MaxXmlPartChars));
                return XDocument.Load(reader);
            }
            catch (XmlException ex)
            {
                throw new InvalidDataException($"Invalid or unsafe XML in '{entryPath}': {ex.Message}", ex);
            }
        }

        private static string NormalizeWordTargetPath(string target)
        {
            // Some producers use ../media even for relationships based in word/.
            // Resolve dot segments inside that subtree without ever leaving it.
            var parts = new List<string> { "word" };
            foreach (var segment in target.Split(new[] { '/', '\\' }, StringSplitOptions.RemoveEmptyEntries))
            {
                if (segment == "." || (parts.Count == 1 && segment.Equals("word", StringComparison.OrdinalIgnoreCase)))
                    continue;
                if (segment == "..")
                {
                    if (parts.Count > 1) parts.RemoveAt(parts.Count - 1);
                    continue;
                }
                parts.Add(segment);
            }
            return string.Join("/", parts);
        }

        private static double? ParseFirstLineIndent(XElement? ind) =>
            -ParseTwipsToPt((string?)ind?.Attribute(W + "hanging")) ?? ParseTwipsToPt((string?)ind?.Attribute(W + "firstLine"));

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
