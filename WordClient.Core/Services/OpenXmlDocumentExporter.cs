using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Xml.Linq;
using WordClient.Core.Models;

namespace WordClient.Core.Services
{
    /// <summary>
    /// Generates a valid OpenXML (.docx) package directly from a JSON DocumentDto/TemplateDto in memory
    /// without requiring Microsoft Word on the server. Preserves ordered blocks, styles, alignment,
    /// rich runs, embedded base64 images, structured tables (colSpan/rowSpan/borders/shading),
    /// Content Controls, page/section breaks, page setup margins, and headers/footers with PAGE fields.
    /// </summary>
    public static partial class OpenXmlDocumentExporter
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace CtNs = "http://schemas.openxmlformats.org/package/2006/content-types";
        private static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace Pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        private static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        private static readonly XNamespace Cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
        private static readonly XNamespace Dc = "http://purl.org/dc/elements/1.1/";
        private static readonly XNamespace DcTerms = "http://purl.org/dc/terms/";
        private static readonly XNamespace Xsi = "http://www.w3.org/2001/XMLSchema-instance";

        private sealed class ExportState
        {
            public readonly Dictionary<string, byte[]> MediaParts = new();
            public readonly HashSet<string> MediaExtensions = new(StringComparer.OrdinalIgnoreCase);
            public readonly List<(string PartName, string ContentType, XDocument Doc, Dictionary<string, (string Type, string Target)>? Rels)> ExtraXmlParts = new();
            public readonly Dictionary<string, (string Type, string Target)> DocumentRels = new();
            public readonly Dictionary<string, string> StyleNameToId = new(StringComparer.OrdinalIgnoreCase);
            public readonly Dictionary<string, string> TableStyleIds = new(StringComparer.OrdinalIgnoreCase);
            public readonly Dictionary<string, NumberingDefinition> Numbering = new();
            private readonly HashSet<int> _numberingIds = new();
            private int _nextNumId = 1;

            private int _docRelCounter = 1;
            private readonly Dictionary<string, (string Id, string Target)> _imagesByHash = new();
            private int _headerCounter = 0;
            private int _footerCounter = 0;
            private int _drawingId = 1;

            public string NextDocRelId() => $"rId{++_docRelCounter}";
            public int NextDrawingId() => _drawingId++;

            public NumberingDefinition GetNumbering(string key)
            {
                if (Numbering.TryGetValue(key, out var existing)) return existing;

                // Preserve Word's original numId where possible. Other clients can use named keys.
                if (!key.StartsWith("num-", StringComparison.Ordinal)
                    || !int.TryParse(key.Substring(4), NumberStyles.None, CultureInfo.InvariantCulture, out int id)
                    || id <= 0 || !_numberingIds.Add(id))
                {
                    while (!_numberingIds.Add(_nextNumId)) _nextNumId++;
                    id = _nextNumId++;
                }
                var definition = new NumberingDefinition { Id = id };
                Numbering.Add(key, definition);
                return definition;
            }

            public string? RegisterImage(EmbeddedImageDto img, Dictionary<string, (string Type, string Target)> partRels)
            {
                byte[] bytes;
                try
                {
                    bytes = Convert.FromBase64String(img.Base64Data);
                }
                catch (FormatException)
                {
                    return null;
                }
                if (bytes.Length == 0) return null;

                using var sha = SHA256.Create();
                var hash = Convert.ToBase64String(sha.ComputeHash(bytes));
                if (!_imagesByHash.TryGetValue(hash, out var image))
                {
                    var ext = ContentTypeToExtension(img.ContentType);
                    var index = _imagesByHash.Count + 1;
                    image = ($"rIdImage{index}", $"media/image{index}.{ext}");
                    _imagesByHash.Add(hash, image);
                    MediaExtensions.Add(ext);
                    MediaParts.Add("word/" + image.Target, bytes);
                }

                // Relationships are local to the document, header or footer, even for shared media.
                partRels[image.Id] = ($"{R}/image", image.Target);
                return image.Id;
            }

            public string AddHeaderPart(XDocument hdrDoc, Dictionary<string, (string Type, string Target)> hdrRels)
            {
                var fileName = $"header{++_headerCounter}.xml";
                var partName = $"word/{fileName}";
                ExtraXmlParts.Add((partName, "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml", hdrDoc, hdrRels.Count > 0 ? hdrRels : null));

                var rId = NextDocRelId();
                DocumentRels[rId] = ("http://schemas.openxmlformats.org/officeDocument/2006/relationships/header", fileName);
                return rId;
            }

            public string AddFooterPart(XDocument ftrDoc, Dictionary<string, (string Type, string Target)> ftrRels)
            {
                var fileName = $"footer{++_footerCounter}.xml";
                var partName = $"word/{fileName}";
                ExtraXmlParts.Add((partName, "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml", ftrDoc, ftrRels.Count > 0 ? ftrRels : null));

                var rId = NextDocRelId();
                DocumentRels[rId] = ("http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer", fileName);
                return rId;
            }
        }

        public static byte[] ExportToBytes(DocumentDto doc)
        {
            if (doc == null) throw new ArgumentNullException(nameof(doc));

            using var ms = new MemoryStream();
            ExportToStream(doc, ms);
            return ms.ToArray();
        }

        public static byte[] ExportTemplateToBytes(TemplateDto template)
        {
            if (template == null) throw new ArgumentNullException(nameof(template));

            var doc = new DocumentDto
            {
                Id = template.Id,
                Title = template.Name,
                Metadata = template.Metadata ?? new DocumentMetadataDto(),
                Content = template.Content ?? new DocumentContentDto(),
                Settings = template.Settings ?? new DocumentSettingsDto()
            };
            if (string.IsNullOrWhiteSpace(doc.Metadata.Description) && !string.IsNullOrWhiteSpace(template.Description))
            {
                doc.Metadata.Description = template.Description;
            }

            return ExportToBytes(doc);
        }

        public static void ExportToStream(DocumentDto doc, Stream outputStream)
        {
            if (doc == null) throw new ArgumentNullException(nameof(doc));
            if (outputStream == null) throw new ArgumentNullException(nameof(outputStream));

            var state = new ExportState();
            state.DocumentRels["rId1"] = ("http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", "styles.xml");

            var stylesDoc = BuildStylesXml(doc.Settings ?? new DocumentSettingsDto(), state);
            var documentDoc = BuildDocumentXml(doc, state);
            AddTableStyles(stylesDoc, state);
            if (state.Numbering.Count > 0)
            {
                state.DocumentRels[state.NextDocRelId()] = ($"{R}/numbering", "numbering.xml");
                state.ExtraXmlParts.Add(("word/numbering.xml",
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml", BuildNumberingXml(state), null));
            }

            var config = doc.Settings?.StructureConfig;
            bool hasConfig = config != null && (config.Partitions?.Count > 0 || config.PictureNumberingMode.HasValue
                || config.TableNumberingMode.HasValue || config.FormulaNumberingMode.HasValue);
            if (hasConfig)
            {
                state.DocumentRels[state.NextDocRelId()] =
                    ("http://schemas.kodeks.ru/construct/opc/relationships/CndDocumentConfigJson", "udata/data.json");
            }
            var coreDoc = BuildCorePropsXml(doc);
            var contentTypesDoc = BuildContentTypesXml(state, hasConfig);
            var rootRelsDoc = BuildRootRelsXml();
            var docRelsDoc = BuildRelsXml(state.DocumentRels);

            using var archive = new ZipArchive(outputStream, ZipArchiveMode.Create, leaveOpen: true);
            WriteXmlEntry(archive, "[Content_Types].xml", contentTypesDoc);
            WriteXmlEntry(archive, "_rels/.rels", rootRelsDoc);
            WriteXmlEntry(archive, "docProps/core.xml", coreDoc);
            WriteXmlEntry(archive, "word/styles.xml", stylesDoc);
            WriteXmlEntry(archive, "word/document.xml", documentDoc);
            WriteXmlEntry(archive, "word/_rels/document.xml.rels", docRelsDoc);
            if (hasConfig)
            {
                using var json = archive.CreateEntry("word/udata/data.json", CompressionLevel.Fastest).Open();
                JsonSerializer.Serialize(json, new
                {
                    Structure = new { config!.Partitions },
                    DefaultPreferences = new { config.PictureNumberingMode, config.TableNumberingMode, config.FormulaNumberingMode }
                }, new JsonSerializerOptions { DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull });
            }

            foreach (var extra in state.ExtraXmlParts)
            {
                WriteXmlEntry(archive, extra.PartName, extra.Doc);
                if (extra.Rels != null && extra.Rels.Count > 0)
                {
                    var fileName = Path.GetFileName(extra.PartName);
                    WriteXmlEntry(archive, $"word/_rels/{fileName}.rels", BuildRelsXml(extra.Rels));
                }
            }

            foreach (var kv in state.MediaParts)
            {
                var entry = archive.CreateEntry(kv.Key, CompressionLevel.Fastest);
                using var es = entry.Open();
                es.Write(kv.Value, 0, kv.Value.Length);
            }
        }

        private static XDocument BuildDocumentXml(DocumentDto doc, ExportState state)
        {
            var body = new XElement(W + "body");
            var content = doc.Content ?? new DocumentContentDto();
            var settings = doc.Settings ?? new DocumentSettingsDto();

            // Split blocks into sections so each section gets its exact sectPr (PageSetup + HeadersFooters)
            var sections = SplitIntoSections(doc, content, settings);

            for (int sIdx = 0; sIdx < sections.Count; sIdx++)
            {
                var sec = sections[sIdx];
                bool isLastSection = sIdx == sections.Count - 1;

                foreach (var block in sec.Blocks)
                {
                    var type = (block?.Type ?? "paragraph").ToLowerInvariant();
                    if (type == "paragraph" && block!.Paragraph != null)
                    {
                        body.Add(BuildParagraphElement(block.Paragraph, state, state.DocumentRels));
                    }
                    else if (type == "table" && block!.Table != null)
                    {
                        body.Add(BuildTableElement(block.Table, state, state.DocumentRels));
                    }
                    else if (type == "toc" && block!.Toc != null)
                    {
                        foreach (var tocP in BuildTocElements(block.Toc, state))
                        {
                            body.Add(tocP);
                        }
                    }
                    else if (type == "pagebreak")
                    {
                        body.Add(new XElement(W + "p",
                            new XElement(W + "r",
                                new XElement(W + "br", new XAttribute(W + "type", "page")))));
                    }
                }

                var sectPr = BuildSectPr(sec.PageSetup, sec.HeadersFooters, sec.BreakType, state);
                if (isLastSection)
                {
                    body.Add(sectPr);
                }
                else
                {
                    // In OpenXML, non-final section properties sit inside a trailing paragraph's w:pPr
                    body.Add(new XElement(W + "p", new XElement(W + "pPr", sectPr)));
                }
            }

            var docRoot = new XElement(W + "document",
                new XAttribute(XNamespace.Xmlns + "w", W),
                new XAttribute(XNamespace.Xmlns + "r", R),
                new XAttribute(XNamespace.Xmlns + "wp", Wp),
                new XAttribute(XNamespace.Xmlns + "a", A),
                new XAttribute(XNamespace.Xmlns + "pic", Pic),
                new XAttribute(XNamespace.Xmlns + "m", M),
                body);

            return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), docRoot);
        }

        private sealed class SectionBucket
        {
            public PageSetupDto? PageSetup { get; set; }
            public HeadersFootersDto? HeadersFooters { get; set; }
            public string? BreakType { get; set; }
            public List<DocumentBlockDto> Blocks { get; } = new();
        }

        private static List<SectionBucket> SplitIntoSections(DocumentDto doc, DocumentContentDto content, DocumentSettingsDto settings)
        {
            var result = new List<SectionBucket>();

            if (content.Blocks != null && content.Blocks.Count > 0)
            {
                var current = new SectionBucket
                {
                    PageSetup = settings.PageSetup,
                    HeadersFooters = settings.HeadersFooters
                };
                result.Add(current);

                foreach (var block in content.Blocks)
                {
                    if (string.Equals(block.Type, "sectionBreak", StringComparison.OrdinalIgnoreCase))
                    {
                        var sb = block.SectionBreak ?? new SectionBreakDto();
                        current = new SectionBucket
                        {
                            PageSetup = sb.PageSetup ?? current.PageSetup,
                            // Omitted references already inherit from the previous section in Word.
                            HeadersFooters = sb.HeadersFooters,
                            BreakType = sb.BreakType
                        };
                        result.Add(current);
                    }
                    else
                    {
                        current.Blocks.Add(block);
                    }
                }

                return result;
            }

            // Simple document format (Paragraphs + Tables)
            var single = new SectionBucket
            {
                PageSetup = settings.PageSetup,
                HeadersFooters = settings.HeadersFooters
            };

            bool firstIsHeading = content.Paragraphs.Count > 0
                && (content.Paragraphs[0].Style.Equals("Heading1", StringComparison.OrdinalIgnoreCase)
                    || content.Paragraphs[0].Style.Equals("Heading 1", StringComparison.OrdinalIgnoreCase));

            if (content.SuppressAutoTitle != true && !firstIsHeading && !string.IsNullOrWhiteSpace(doc.Title))
            {
                single.Blocks.Add(new DocumentBlockDto
                {
                    Type = "paragraph",
                    Paragraph = new ParagraphDto { Style = "Heading1", Text = doc.Title }
                });
            }

            foreach (var p in content.Paragraphs)
            {
                single.Blocks.Add(new DocumentBlockDto { Type = "paragraph", Paragraph = p });
            }

            foreach (var t in content.Tables)
            {
                single.Blocks.Add(new DocumentBlockDto { Type = "table", Table = t });
            }

            result.Add(single);
            return result;
        }

        private static XElement BuildParagraphElement(
            ParagraphDto para,
            ExportState state,
            Dictionary<string, (string Type, string Target)> partRels,
            ContentControlDto? cellControl = null)
        {
            var pElem = new XElement(W + "p");
            var pPr = BuildParagraphProperties(para, state);
            if (pPr != null) pElem.Add(pPr);

            if (para.Runs != null && para.Runs.Count > 0)
            {
                foreach (var run in para.Runs)
                {
                    if (!string.IsNullOrWhiteSpace(run.MathLatex))
                    {
                        var oMath = ConvertLatexToOmml(run.MathLatex!);
                        pElem.Add(run.MathDisplay == true ? new XElement(M + "oMathPara", oMath) : oMath);
                        continue;
                    }

                    if (!string.IsNullOrWhiteSpace(run.FieldCode))
                    {
                        pElem.Add(BuildSimpleFieldElement(run));
                        continue;
                    }

                    if (run.Image != null && !string.IsNullOrWhiteSpace(run.Image.Base64Data))
                    {
                        var imgRelId = state.RegisterImage(run.Image, partRels);
                        if (imgRelId != null)
                            pElem.Add(new XElement(W + "r", BuildDrawingElement(run.Image, imgRelId, state.NextDrawingId())));
                    }

                    if (!string.IsNullOrEmpty(run.Text))
                    {
                        pElem.Add(BuildTextRunElement(run.Text, run));
                    }
                }
            }
            else if (!string.IsNullOrEmpty(para.Text))
            {
                pElem.Add(BuildTextRunElement(para.Text, null));
            }

            // The extractor also exposes a cell's control on its paragraphs. JSON round trips
            // lose reference identity, so compare the actual SDT properties before nesting.
            var control = para.ContentControl;
            if (control != null && (cellControl == null || control.Tag != cellControl.Tag
                || control.Alias != cellControl.Alias || control.IsTemporary != cellControl.IsTemporary))
            {
                return WrapInSdt(pElem, control);
            }

            return pElem;
        }

        private static XElement WordValue(string name, object value) =>
            new XElement(W + name, new XAttribute(W + "val", value));

        private static XElement? OnOff(string name, bool? value) =>
            !value.HasValue ? null : value.Value ? new XElement(W + name) : WordValue(name, 0);

        private static XElement? BuildParagraphProperties(ParagraphDto para, ExportState state,
            bool? keepLines = null, string? definitionStyleId = null)
        {
            var pPr = new XElement(W + "pPr");

            if (!string.IsNullOrWhiteSpace(para.Style))
            {
                var styleId = state.StyleNameToId.TryGetValue(para.Style, out var mapped)
                    ? mapped
                    : SanitizeStyleId(para.Style);
                pPr.Add(new XElement(W + "pStyle", new XAttribute(W + "val", styleId)));
            }

            pPr.Add(OnOff("keepNext", para.KeepWithNext), OnOff("keepLines", keepLines),
                OnOff("pageBreakBefore", para.PageBreakBefore));
            if (para.ListNumbering != null)
                pPr.Add(BuildNumberingProperties(para.ListNumbering, state, definitionStyleId));

            if (para.SpaceBeforePt.HasValue || para.SpaceAfterPt.HasValue || para.LineSpacingMultiple.HasValue)
            {
                var sp = new XElement(W + "spacing");
                if (para.SpaceBeforePt.HasValue) sp.Add(new XAttribute(W + "before", PtToTwips(para.SpaceBeforePt.Value)));
                if (para.SpaceAfterPt.HasValue) sp.Add(new XAttribute(W + "after", PtToTwips(para.SpaceAfterPt.Value)));
                if (para.LineSpacingMultiple.HasValue && para.LineSpacingMultiple.Value > 0)
                {
                    sp.Add(new XAttribute(W + "line", (int)Math.Round(para.LineSpacingMultiple.Value * 240.0)));
                    sp.Add(new XAttribute(W + "lineRule", "auto"));
                }
                pPr.Add(sp);
            }

            if (para.FirstLineIndentPt.HasValue || para.LeftIndentPt.HasValue || para.RightIndentPt.HasValue)
            {
                var ind = new XElement(W + "ind");
                if (para.LeftIndentPt.HasValue) ind.Add(new XAttribute(W + "left", PtToTwips(para.LeftIndentPt.Value)));
                if (para.RightIndentPt.HasValue) ind.Add(new XAttribute(W + "right", PtToTwips(para.RightIndentPt.Value)));
                if (para.FirstLineIndentPt is double first)
                    ind.Add(new XAttribute(W + (first < 0 ? "hanging" : "firstLine"), PtToTwips(Math.Abs(first))));
                pPr.Add(ind);
            }

            var jc = MapAlignmentToOpenXml(para.Alignment);
            if (jc != null) pPr.Add(new XElement(W + "jc", new XAttribute(W + "val", jc)));

            if (para.OutlineLevel.HasValue && para.OutlineLevel.Value >= 1 && para.OutlineLevel.Value <= 9)
            {
                pPr.Add(new XElement(W + "outlineLvl", new XAttribute(W + "val", para.OutlineLevel.Value - 1)));
            }

            return pPr.HasElements ? pPr : null;
        }

        private sealed class NumberingDefinition
        {
            public int Id { get; set; }
            public readonly Dictionary<int, (string? Format, string? Text, string? StyleId)> Levels = new();
        }

        private static XElement BuildNumberingProperties(ParagraphListDto list, ExportState state, string? styleId)
        {
            var definition = state.GetNumbering(list.ListKey ?? string.Empty);
            int level = Math.Max(0, Math.Min(8, list.Level));
            definition.Levels.TryGetValue(level, out var prior);
            definition.Levels[level] = (prior.Format ?? list.NumberFormat, prior.Text ?? list.LevelText, prior.StyleId ?? styleId);
            return new XElement(W + "numPr", WordValue("ilvl", level), WordValue("numId", definition.Id));
        }

        private static XDocument BuildNumberingXml(ExportState state)
        {
            var root = new XElement(W + "numbering", new XAttribute(XNamespace.Xmlns + "w", W));
            foreach (var pair in state.Numbering)
            {
                var definition = pair.Value;
                int lastLevel = definition.Levels.Keys.Max();
                var abstractNum = new XElement(W + "abstractNum", new XAttribute(W + "abstractNumId", definition.Id),
                    WordValue("multiLevelType", lastLevel == 0 ? "singleLevel" : "multilevel"));
                if (pair.Key.Length > 0 && pair.Key != $"num-{definition.Id}")
                    abstractNum.Add(WordValue("name", pair.Key));

                // A sparse list can start at level 2 yet reference %1 and %2 in its label.
                for (int level = 0; level <= lastLevel; level++)
                {
                    definition.Levels.TryGetValue(level, out var info);
                    var format = info.Format ?? "decimal";
                    var text = info.Text ?? (format == "bullet" ? "•" : format == "none" ? "" : $"%{level + 1}.");
                    abstractNum.Add(new XElement(W + "lvl", new XAttribute(W + "ilvl", level),
                        WordValue("start", 1), WordValue("numFmt", format),
                        info.StyleId != null ? WordValue("pStyle", info.StyleId) : null,
                        WordValue("suff", "space"), WordValue("lvlText", text)));
                }
                root.Add(abstractNum);
            }
            // All abstract definitions must precede the concrete list instances.
            foreach (var definition in state.Numbering.Values)
                root.Add(new XElement(W + "num", new XAttribute(W + "numId", definition.Id),
                    WordValue("abstractNumId", definition.Id)));
            return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
        }

        private static XElement BuildTextRunElement(string text, TextRunDto? style)
        {
            var rElem = new XElement(W + "r");
            var rPr = BuildRunProperties(style);
            if (rPr != null) rElem.Add(rPr);

            var lines = text.Replace("\r\n", "\n").Split('\n');
            for (int i = 0; i < lines.Length; i++)
            {
                if (i > 0) rElem.Add(new XElement(W + "br"));

                var parts = lines[i].Split('\t');
                for (int j = 0; j < parts.Length; j++)
                {
                    if (j > 0) rElem.Add(new XElement(W + "tab"));
                    if (parts[j].Length > 0)
                    {
                        rElem.Add(new XElement(W + "t",
                            new XAttribute(XNamespace.Xml + "space", "preserve"),
                            parts[j]));
                    }
                }
            }

            return rElem;
        }

        private static XElement BuildSimpleFieldElement(TextRunDto run)
        {
            var rElem = new XElement(W + "r");
            var rPr = BuildRunProperties(run);
            if (rPr != null) rElem.Add(rPr);
            rElem.Add(new XElement(W + "t", "1"));

            return new XElement(W + "fldSimple",
                new XAttribute(W + "instr", $" {run.FieldCode!.Trim()} "),
                rElem);
        }

        private static XElement? BuildRunProperties(TextRunDto? run)
        {
            if (run == null) return null;
            var rPr = new XElement(W + "rPr");

            if (!string.IsNullOrWhiteSpace(run.FontName))
            {
                rPr.Add(new XElement(W + "rFonts",
                    new XAttribute(W + "ascii", run.FontName!),
                    new XAttribute(W + "hAnsi", run.FontName!),
                    new XAttribute(W + "cs", run.FontName!)));
            }
            rPr.Add(OnOff("b", run.Bold), OnOff("i", run.Italic), OnOff("caps", run.AllCaps));
            if (!string.IsNullOrWhiteSpace(run.ColorHex))
            {
                rPr.Add(new XElement(W + "color", new XAttribute(W + "val", run.ColorHex!.TrimStart('#'))));
            }
            if (run.LetterSpacingPt.HasValue)
                rPr.Add(WordValue("spacing", PtToTwips(run.LetterSpacingPt.Value)));
            if (run.FontSize.HasValue && run.FontSize.Value > 0)
            {
                var halfPts = (int)Math.Round(run.FontSize.Value * 2.0);
                rPr.Add(new XElement(W + "sz", new XAttribute(W + "val", halfPts)));
                rPr.Add(new XElement(W + "szCs", new XAttribute(W + "val", halfPts)));
            }

            if (run.Underline.HasValue) rPr.Add(WordValue("u", run.Underline.Value ? "single" : "none"));
            return rPr.HasElements ? rPr : null;
        }

        private static XElement BuildDrawingElement(EmbeddedImageDto img, string rId, int docPrId)
        {
            long cx = PtToEmus(img.WidthPt ?? 240.0);
            long cy = PtToEmus(img.HeightPt ?? 160.0);
            var safeName = string.IsNullOrWhiteSpace(img.Name) ? $"Image{docPrId}" : img.Name;

            return new XElement(W + "drawing",
                new XElement(Wp + "inline",
                    new XAttribute("distT", 0),
                    new XAttribute("distB", 0),
                    new XAttribute("distL", 0),
                    new XAttribute("distR", 0),
                    new XElement(Wp + "extent", new XAttribute("cx", cx), new XAttribute("cy", cy)),
                    new XElement(Wp + "docPr", new XAttribute("id", docPrId), new XAttribute("name", safeName)),
                    new XElement(A + "graphic",
                        new XElement(A + "graphicData",
                            new XAttribute("uri", "http://schemas.openxmlformats.org/drawingml/2006/picture"),
                            new XElement(Pic + "pic",
                                new XElement(Pic + "nvPicPr",
                                    new XElement(Pic + "cNvPr", new XAttribute("id", docPrId), new XAttribute("name", safeName)),
                                    new XElement(Pic + "cNvPicPr")),
                                new XElement(Pic + "blipFill",
                                    new XElement(A + "blip", new XAttribute(R + "embed", rId)),
                                    new XElement(A + "stretch", new XElement(A + "fillRect"))),
                                new XElement(Pic + "spPr",
                                    new XElement(A + "xfrm",
                                        new XElement(A + "off", new XAttribute("x", 0), new XAttribute("y", 0)),
                                        new XElement(A + "ext", new XAttribute("cx", cx), new XAttribute("cy", cy))),
                                    new XElement(A + "prstGeom",
                                        new XAttribute("prst", "rect"),
                                        new XElement(A + "avLst"))))))));
        }

        // StructuredRows contains only origins. Interleave them with the previous row's
        // vertical merges in grid order, counting gridSpan rather than physical cells.
        private static IEnumerable<(TableRowDto Row, List<(TableCellDto Cell, bool Continuation)> Cells)>
            LayoutTableRows(List<TableRowDto> rows)
        {
            var active = new List<(int Column, int LastRow, TableCellDto Cell)>();
            for (int r = 0; r < rows.Count; r++)
            {
                var row = rows[r];
                var cells = new List<(TableCellDto, bool)>();
                var next = new List<(int Column, int LastRow, TableCellDto Cell)>();
                int column = 0, index = 0, merge = 0;
                while (index < row.Cells.Count || merge < active.Count)
                {
                    if (merge < active.Count && active[merge].Column == column)
                    {
                        var continuation = active[merge++];
                        cells.Add((continuation.Cell, true));
                        if (continuation.LastRow > r) next.Add(continuation);
                        column += Math.Max(1, continuation.Cell.ColSpan);
                        continue;
                    }

                    // A short row or an over-wide cell must not shift a later continuation.
                    if (merge < active.Count && (index == row.Cells.Count ||
                        row.Cells[index].ColSpan > active[merge].Column - column))
                    {
                        cells.Add((new TableCellDto { ColSpan = active[merge].Column - column }, false));
                        column = active[merge].Column;
                        continue;
                    }

                    var cell = row.Cells[index++];
                    cells.Add((cell, false));
                    if (cell.RowSpan > 1)
                        next.Add((column, r + Math.Min(cell.RowSpan, rows.Count - r) - 1, cell));
                    column += Math.Max(1, cell.ColSpan);
                }
                active = next;
                yield return (row, cells);
            }
        }

        private static XElement BuildTableElement(
            TableDto table,
            ExportState state,
            Dictionary<string, (string Type, string Target)> partRels)
        {
            var tbl = new XElement(W + "tbl");
            var styleName = string.IsNullOrWhiteSpace(table.StyleName) ? "Table Grid" : table.StyleName!;
            if (!state.TableStyleIds.TryGetValue(styleName, out var styleId))
            {
                styleId = styleName == "Table Grid" ? "TableGrid" : $"TableStyle{state.TableStyleIds.Count + 1}";
                state.TableStyleIds.Add(styleName, styleId);
            }
            var tblPr = new XElement(W + "tblPr", WordValue("tblStyle", styleId));

            if (table.WidthPt.HasValue && table.WidthPt.Value > 0)
            {
                tblPr.Add(new XElement(W + "tblW", new XAttribute(W + "w", PtToTwips(table.WidthPt.Value)), new XAttribute(W + "type", "dxa")));
            }
            else
            {
                tblPr.Add(new XElement(W + "tblW", new XAttribute(W + "w", 5000), new XAttribute(W + "type", "pct")));
            }

            var align = MapAlignmentToOpenXml(table.Alignment);
            if (align != null) tblPr.Add(new XElement(W + "jc", new XAttribute(W + "val", align)));

            var bordersElem = BuildBordersElement(W + "tblBorders", table.Borders);
            if (bordersElem != null) tblPr.Add(bordersElem);
            tbl.Add(tblPr);

            // Fill the grid after placement so continued cells contribute their full width.
            var tblGrid = new XElement(W + "tblGrid");
            int columns = Math.Max(1, table.ColumnWidthsPt?.Count ?? 0);
            tbl.Add(tblGrid);

            if (table.StructuredRows != null && table.StructuredRows.Count > 0)
            {
                foreach (var (row, cells) in LayoutTableRows(table.StructuredRows))
                {
                    columns = Math.Max(columns, cells.Sum(c => Math.Max(1, c.Cell.ColSpan)));
                    var tr = new XElement(W + "tr");
                    var trPr = new XElement(W + "trPr");
                    if (row.HeightPt.HasValue && row.HeightPt.Value > 0)
                    {
                        trPr.Add(new XElement(W + "trHeight", new XAttribute(W + "val", PtToTwips(row.HeightPt.Value))));
                    }
                    if (row.IsHeader == true) trPr.Add(new XElement(W + "tblHeader"));
                    var rAlign = MapAlignmentToOpenXml(row.Alignment);
                    if (rAlign != null) trPr.Add(new XElement(W + "jc", new XAttribute(W + "val", rAlign)));
                    if (trPr.HasElements) tr.Add(trPr);

                    foreach (var (cell, continuation) in cells)
                    {
                        var tc = new XElement(W + "tc");
                        var tcPr = new XElement(W + "tcPr");
                        if (cell.WidthPt.HasValue && cell.WidthPt.Value > 0)
                        {
                            tcPr.Add(new XElement(W + "tcW", new XAttribute(W + "w", PtToTwips(cell.WidthPt.Value)), new XAttribute(W + "type", "dxa")));
                        }
                        if (cell.ColSpan > 1)
                        {
                            tcPr.Add(new XElement(W + "gridSpan", new XAttribute(W + "val", cell.ColSpan)));
                        }
                        if (continuation) tcPr.Add(new XElement(W + "vMerge"));
                        else if (cell.RowSpan > 1) tcPr.Add(WordValue("vMerge", "restart"));
                        var cellBorders = BuildBordersElement(W + "tcBorders", cell.Borders);
                        if (cellBorders != null) tcPr.Add(cellBorders);
                        if (!string.IsNullOrWhiteSpace(cell.ShadingHex))
                        {
                            tcPr.Add(new XElement(W + "shd",
                                new XAttribute(W + "val", "clear"),
                                new XAttribute(W + "color", "auto"),
                                new XAttribute(W + "fill", cell.ShadingHex!.TrimStart('#'))));
                        }
                        if (!string.IsNullOrWhiteSpace(cell.VerticalAlignment))
                        {
                            tcPr.Add(new XElement(W + "vAlign", new XAttribute(W + "val", cell.VerticalAlignment!.ToLowerInvariant())));
                        }
                        if (tcPr.HasElements) tc.Add(tcPr);

                        if (!continuation && cell.Paragraphs.Count > 0)
                        {
                            foreach (var p in cell.Paragraphs)
                            {
                                tc.Add(BuildParagraphElement(p, state, partRels, cell.ContentControl));
                            }
                        }
                        else
                        {
                            tc.Add(new XElement(W + "p"));
                        }

                        tr.Add(!continuation && cell.ContentControl != null ? WrapInSdt(tc, cell.ContentControl) : tc);
                    }

                    tbl.Add(tr);
                }
            }
            else
            {
                for (int r = 0; r < table.Rows.Count; r++)
                {
                    columns = Math.Max(columns, table.Rows[r].Count);
                    var tr = new XElement(W + "tr");
                    bool isHeader = r == 0 && table.HasHeaderRow != false;
                    if (isHeader) tr.Add(new XElement(W + "trPr", new XElement(W + "tblHeader")));

                    foreach (var cellText in table.Rows[r])
                    {
                        var p = new ParagraphDto
                        {
                            Style = "Normal",
                            Text = cellText ?? string.Empty,
                            Runs = isHeader && !string.IsNullOrEmpty(cellText)
                                ? new List<TextRunDto> { new TextRunDto { Text = cellText!, Bold = true } }
                                : null
                        };
                        tr.Add(new XElement(W + "tc", BuildParagraphElement(p, state, partRels)));
                    }

                    tbl.Add(tr);
                }
            }

            int defaultWidth = Math.Max(1000, 9000 / columns);
            for (int i = 0; i < columns; i++)
            {
                int width = table.ColumnWidthsPt != null && i < table.ColumnWidthsPt.Count
                    ? PtToTwips(table.ColumnWidthsPt[i]) : defaultWidth;
                tblGrid.Add(new XElement(W + "gridCol", new XAttribute(W + "w", width)));
            }
            return tbl;
        }

        private static void AddTableStyles(XDocument stylesDoc, ExportState state)
        {
            foreach (var style in state.TableStyleIds)
            {
                stylesDoc.Root!.Add(new XElement(W + "style",
                    new XAttribute(W + "type", "table"), new XAttribute(W + "styleId", style.Value),
                    WordValue("name", style.Key),
                    new XElement(W + "tblPr", BuildBordersElement(W + "tblBorders", DefaultTableBorders()))));
            }
        }

        private static IEnumerable<XElement> BuildTocElements(TableOfContentsDto toc, ExportState state)
        {
            var instr = $@" TOC \o ""{toc.UpperHeadingLevel}-{toc.LowerHeadingLevel}"" {(toc.UseHyperlinks ? @"\h " : "")}\z \u ";
            var entries = toc.SampleEntries;
            int count = Math.Max(1, entries?.Count ?? 0);
            for (int i = 0; i < count; i++)
            {
                var p = new XElement(W + "p");
                if (state.StyleNameToId.TryGetValue("toc 1", out var id))
                    p.Add(new XElement(W + "pPr", WordValue("pStyle", id)));
                if (i == 0)
                {
                    p.Add(new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "begin"))),
                        new XElement(W + "r", new XElement(W + "instrText", new XAttribute(XNamespace.Xml + "space", "preserve"), instr)),
                        new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "separate"))));
                }
                if (entries?.Count > 0) p.Add(BuildTextRunElement(entries[i], null));
                if (i == count - 1)
                    p.Add(new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end"))));
                yield return p;
            }
        }

        private static XElement BuildSectPr(PageSetupDto? ps, HeadersFootersDto? hf, string? breakType, ExportState state)
        {
            var sectPr = new XElement(W + "sectPr");

            if (hf != null)
            {
                if (hf.Header != null)
                {
                    var rId = BuildHeaderFooterXml(hf.Header, isHeader: true, state);
                    if (rId != null) sectPr.Add(new XElement(W + "headerReference", new XAttribute(W + "type", "default"), new XAttribute(R + "id", rId)));
                }
                if (hf.FirstPageHeader != null)
                {
                    var rId = BuildHeaderFooterXml(hf.FirstPageHeader, isHeader: true, state);
                    if (rId != null) sectPr.Add(new XElement(W + "headerReference", new XAttribute(W + "type", "first"), new XAttribute(R + "id", rId)));
                }
                if (hf.Footer != null)
                {
                    var rId = BuildHeaderFooterXml(hf.Footer, isHeader: false, state);
                    if (rId != null) sectPr.Add(new XElement(W + "footerReference", new XAttribute(W + "type", "default"), new XAttribute(R + "id", rId)));
                }
                if (hf.FirstPageFooter != null)
                {
                    var rId = BuildHeaderFooterXml(hf.FirstPageFooter, isHeader: false, state);
                    if (rId != null) sectPr.Add(new XElement(W + "footerReference", new XAttribute(W + "type", "first"), new XAttribute(R + "id", rId)));
                }
            }

            if (string.Equals(breakType, "Continuous", StringComparison.OrdinalIgnoreCase))
            {
                sectPr.Add(new XElement(W + "type", new XAttribute(W + "val", "continuous")));
            }

            // Default A4 size (595.3pt x 841.9pt = 11906 x 16838 twips)
            int wTwips = ps?.WidthPt.HasValue == true ? PtToTwips(ps.WidthPt.Value) : 11906;
            int hTwips = ps?.HeightPt.HasValue == true ? PtToTwips(ps.HeightPt.Value) : 16838;
            var pgSz = new XElement(W + "pgSz", new XAttribute(W + "w", wTwips), new XAttribute(W + "h", hTwips));
            if (string.Equals(ps?.Orientation, "Landscape", StringComparison.OrdinalIgnoreCase))
            {
                pgSz.Add(new XAttribute(W + "orient", "landscape"));
            }
            sectPr.Add(pgSz);

            sectPr.Add(new XElement(W + "pgMar",
                new XAttribute(W + "top", ps?.MarginTopPt.HasValue == true ? PtToTwips(ps.MarginTopPt.Value) : 1134),
                new XAttribute(W + "right", ps?.MarginRightPt.HasValue == true ? PtToTwips(ps.MarginRightPt.Value) : 850),
                new XAttribute(W + "bottom", ps?.MarginBottomPt.HasValue == true ? PtToTwips(ps.MarginBottomPt.Value) : 1134),
                new XAttribute(W + "left", ps?.MarginLeftPt.HasValue == true ? PtToTwips(ps.MarginLeftPt.Value) : 1701),
                new XAttribute(W + "header", ps?.HeaderDistancePt.HasValue == true ? PtToTwips(ps.HeaderDistancePt.Value) : 708),
                new XAttribute(W + "footer", ps?.FooterDistancePt.HasValue == true ? PtToTwips(ps.FooterDistancePt.Value) : 708),
                new XAttribute(W + "gutter", 0)));

            if (!string.IsNullOrWhiteSpace(ps?.PageNumberFormat))
            {
                sectPr.Add(new XElement(W + "pgNumType", new XAttribute(W + "fmt", ps!.PageNumberFormat!)));
            }

            if (ps?.DifferentFirstPage == true || hf?.FirstPageHeader != null || hf?.FirstPageFooter != null)
            {
                sectPr.Add(new XElement(W + "titlePg"));
            }

            return sectPr;
        }

        private static string? BuildHeaderFooterXml(HeaderFooterContentDto part, bool isHeader, ExportState state)
        {
            var partRels = new Dictionary<string, (string Type, string Target)>();

            var root = new XElement(W + (isHeader ? "hdr" : "ftr"),
                new XAttribute(XNamespace.Xmlns + "w", W),
                new XAttribute(XNamespace.Xmlns + "r", R),
                new XAttribute(XNamespace.Xmlns + "wp", Wp),
                new XAttribute(XNamespace.Xmlns + "a", A),
                new XAttribute(XNamespace.Xmlns + "pic", Pic));

            bool hasPageField = false;
            foreach (var blk in part.Blocks)
            {
                var type = (blk?.Type ?? "paragraph").ToLowerInvariant();
                if (type == "paragraph" && blk!.Paragraph != null)
                {
                    if (blk.Paragraph.Runs?.Any(r => !string.IsNullOrWhiteSpace(r.FieldCode) && r.FieldCode!.IndexOf("PAGE", StringComparison.OrdinalIgnoreCase) >= 0) == true)
                    {
                        hasPageField = true;
                    }
                    root.Add(BuildParagraphElement(blk.Paragraph, state, partRels));
                }
                else if (type == "table" && blk!.Table != null)
                {
                    root.Add(BuildTableElement(blk.Table, state, partRels));
                }
            }

            if (part.ShowPageNumber == true && !hasPageField)
            {
                var p = new XElement(W + "p");
                var jc = MapAlignmentToOpenXml(part.PageNumberAlignment) ?? "center";
                p.Add(new XElement(W + "pPr", new XElement(W + "jc", new XAttribute(W + "val", jc))));
                p.Add(new XElement(W + "fldSimple",
                    new XAttribute(W + "instr", " PAGE "),
                    new XElement(W + "r", new XElement(W + "t", "1"))));
                root.Add(p);
            }

            if (!root.HasElements) return null;

            var xdoc = new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
            return isHeader ? state.AddHeaderPart(xdoc, partRels) : state.AddFooterPart(xdoc, partRels);
        }

        private static XDocument BuildStylesXml(DocumentSettingsDto settings, ExportState state)
        {
            var font = string.IsNullOrWhiteSpace(settings.Font) ? "Times New Roman" : settings.Font;
            var halfPts = Math.Max(16, (settings.FontSize > 0 ? settings.FontSize : 12) * 2);

            var root = new XElement(W + "styles",
                new XAttribute(XNamespace.Xmlns + "w", W),
                new XElement(W + "docDefaults",
                    new XElement(W + "rPrDefault",
                        new XElement(W + "rPr",
                            new XElement(W + "rFonts",
                                new XAttribute(W + "ascii", font),
                                new XAttribute(W + "hAnsi", font),
                                new XAttribute(W + "cs", font)),
                            new XElement(W + "sz", new XAttribute(W + "val", halfPts)),
                            new XElement(W + "szCs", new XAttribute(W + "val", halfPts))))));

            // Resolve names to ids in a first pass: a base style may follow its child.
            // Input definitions (including Normal and Heading 1) take precedence over fallbacks.
            var styles = new List<(string Id, StyleDefinitionDto Style, bool Custom)>();
            void Register(StyleDefinitionDto style, bool custom)
            {
                if (string.IsNullOrWhiteSpace(style.Name)) return;
                var id = string.IsNullOrWhiteSpace(style.Id) ? SanitizeStyleId(style.Name) : style.Id!;
                if (state.StyleNameToId.ContainsKey(style.Name)) return;
                if (state.StyleNameToId.ContainsKey(id))
                {
                    if (!custom) return;
                    id = $"ParagraphStyle{styles.Count + 1}";
                }
                state.StyleNameToId[style.Name] = id;
                state.StyleNameToId[id] = id;
                styles.Add((id, style, custom));
            }

            if (settings.Styles != null)
                foreach (var style in settings.Styles) Register(style, true);

            Register(new StyleDefinitionDto { Name = "Normal", FontName = font, FontSize = halfPts / 2.0 }, false);
            for (int level = 1; level <= 3; level++)
            {
                string name = $"Heading {level}";
                Register(new StyleDefinitionDto
                {
                    Name = name, OutlineLevel = level, FontName = font, Bold = true,
                    FontSize = halfPts / 2.0 + (level == 1 ? 4 : level == 2 ? 2 : 1)
                }, false);
                if (state.StyleNameToId.TryGetValue(name, out var headingId))
                    state.StyleNameToId[$"Heading{level}"] = headingId;
            }
            Register(new StyleDefinitionDto { Name = "toc 1", Id = "TOC1" }, false);

            foreach (var (id, style, custom) in styles)
            {
                var st = new XElement(W + "style", new XAttribute(W + "type", "paragraph"), new XAttribute(W + "styleId", id));
                if (id == state.StyleNameToId["Normal"]) st.Add(new XAttribute(W + "default", "1"));
                else if (custom) st.Add(new XAttribute(W + "customStyle", "1"));
                st.Add(WordValue("name", style.Name));
                if (!string.IsNullOrWhiteSpace(style.BasedOn))
                {
                    var baseId = state.StyleNameToId.TryGetValue(style.BasedOn!, out var parent) ? parent : style.BasedOn!;
                    if (baseId != id) st.Add(WordValue("basedOn", baseId));
                }

                st.Add(BuildParagraphProperties(new ParagraphDto
                {
                    Style = string.Empty,
                    OutlineLevel = style.OutlineLevel, Alignment = style.Alignment,
                    FirstLineIndentPt = style.FirstLineIndentPt, LeftIndentPt = style.LeftIndentPt, RightIndentPt = style.RightIndentPt,
                    SpaceBeforePt = style.SpaceBeforePt, SpaceAfterPt = style.SpaceAfterPt, LineSpacingMultiple = style.LineSpacingMultiple,
                    PageBreakBefore = style.PageBreakBefore, KeepWithNext = style.KeepWithNext, ListNumbering = style.ListNumbering
                }, state, style.KeepLinesTogether, id));
                st.Add(BuildRunProperties(new TextRunDto
                {
                    FontName = style.FontName, FontSize = style.FontSize, Bold = style.Bold, Italic = style.Italic,
                    Underline = style.Underline, AllCaps = style.AllCaps, ColorHex = style.ColorHex
                }));
                root.Add(st);
            }

            return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
        }

        private static XDocument BuildCorePropsXml(DocumentDto doc)
        {
            var meta = doc.Metadata ?? new DocumentMetadataDto();
            var created = !string.IsNullOrWhiteSpace(meta.CreatedAt) ? meta.CreatedAt : DateTime.UtcNow.ToString("O");

            var root = new XElement(Cp + "coreProperties",
                new XAttribute(XNamespace.Xmlns + "cp", Cp),
                new XAttribute(XNamespace.Xmlns + "dc", Dc),
                new XAttribute(XNamespace.Xmlns + "dcterms", DcTerms),
                new XAttribute(XNamespace.Xmlns + "xsi", Xsi),
                new XElement(Dc + "title", doc.Title ?? string.Empty),
                new XElement(Dc + "creator", string.IsNullOrWhiteSpace(meta.Author) ? "WordSystem" : meta.Author),
                new XElement(Dc + "description", meta.Description ?? string.Empty),
                new XElement(DcTerms + "created", new XAttribute(Xsi + "type", "dcterms:W3CDTF"), created));

            return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
        }

        private static XDocument BuildContentTypesXml(ExportState state, bool hasConfig)
        {
            var root = new XElement(CtNs + "Types",
                new XElement(CtNs + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
                new XElement(CtNs + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")));

            if (hasConfig)
                root.Add(new XElement(CtNs + "Default", new XAttribute("Extension", "json"), new XAttribute("ContentType", "application/json")));

            foreach (var ext in state.MediaExtensions)
            {
                root.Add(new XElement(CtNs + "Default",
                    new XAttribute("Extension", ext),
                    new XAttribute("ContentType", ExtensionToContentType(ext))));
            }

            root.Add(
                new XElement(CtNs + "Override", new XAttribute("PartName", "/word/document.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")),
                new XElement(CtNs + "Override", new XAttribute("PartName", "/word/styles.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml")),
                new XElement(CtNs + "Override", new XAttribute("PartName", "/docProps/core.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.core-properties+xml")));

            foreach (var extra in state.ExtraXmlParts)
            {
                root.Add(new XElement(CtNs + "Override",
                    new XAttribute("PartName", "/" + extra.PartName.TrimStart('/')),
                    new XAttribute("ContentType", extra.ContentType)));
            }

            return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
        }

        private static XDocument BuildRootRelsXml()
        {
            var rels = new Dictionary<string, (string Type, string Target)>
            {
                ["rId1"] = ("http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", "word/document.xml"),
                ["rId2"] = ("http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml")
            };
            return BuildRelsXml(rels);
        }

        private static XDocument BuildRelsXml(Dictionary<string, (string Type, string Target)> rels)
        {
            var root = new XElement(RelNs + "Relationships");
            foreach (var kv in rels)
            {
                root.Add(new XElement(RelNs + "Relationship",
                    new XAttribute("Id", kv.Key),
                    new XAttribute("Type", kv.Value.Type),
                    new XAttribute("Target", kv.Value.Target)));
            }
            return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
        }

        private static XElement WrapInSdt(XElement innerElement, ContentControlDto cc)
        {
            var sdtPr = new XElement(W + "sdtPr");
            if (!string.IsNullOrWhiteSpace(cc.Alias)) sdtPr.Add(new XElement(W + "alias", new XAttribute(W + "val", cc.Alias!)));
            if (!string.IsNullOrWhiteSpace(cc.Tag)) sdtPr.Add(new XElement(W + "tag", new XAttribute(W + "val", cc.Tag!)));
            if (cc.IsTemporary == true) sdtPr.Add(new XElement(W + "temporary"));

            return new XElement(W + "sdt",
                sdtPr,
                new XElement(W + "sdtContent", innerElement));
        }

        private static XElement? BuildBordersElement(XName name, TableBordersDto? borders)
        {
            if (borders == null) return null;
            var el = new XElement(name);
            AddBorderSide(el, "top", borders.Top);
            AddBorderSide(el, "left", borders.Left);
            AddBorderSide(el, "bottom", borders.Bottom);
            AddBorderSide(el, "right", borders.Right);
            AddBorderSide(el, "insideH", borders.InsideH);
            AddBorderSide(el, "insideV", borders.InsideV);
            return el.HasElements ? el : null;
        }

        private static void AddBorderSide(XElement parent, string side, BorderDto? border)
        {
            if (border == null) return;
            var b = new XElement(W + side,
                new XAttribute(W + "val", string.IsNullOrWhiteSpace(border.Style) ? "single" : border.Style));
            if (!string.Equals(border.Style, "none", StringComparison.OrdinalIgnoreCase))
            {
                int sz = border.SizePt.HasValue && border.SizePt.Value > 0
                    ? Math.Max(2, (int)Math.Round(border.SizePt.Value * 8.0))
                    : 4;
                b.Add(new XAttribute(W + "sz", sz));
                b.Add(new XAttribute(W + "space", 0));
                b.Add(new XAttribute(W + "color", string.IsNullOrWhiteSpace(border.ColorHex) ? "auto" : border.ColorHex!.TrimStart('#')));
            }
            parent.Add(b);
        }

        private static TableBordersDto DefaultTableBorders()
        {
            var single = new BorderDto { Style = "single", SizePt = 0.5, ColorHex = "BFBFBF" };
            return new TableBordersDto
            {
                Top = single,
                Bottom = single,
                Left = single,
                Right = single,
                InsideH = single,
                InsideV = single
            };
        }

        private static void WriteXmlEntry(ZipArchive archive, string entryPath, XDocument xdoc)
        {
            var entry = archive.CreateEntry(entryPath, CompressionLevel.Fastest);
            using var es = entry.Open();
            using var sw = new StreamWriter(es, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
            xdoc.Save(sw);
        }

        private static int PtToTwips(double pt) => (int)Math.Round(pt * 20.0);
        private static long PtToEmus(double pt) => (long)Math.Round(Math.Max(1.0, pt) * 12700.0);

        private static string SanitizeStyleId(string style)
        {
            var cleaned = new string(style.Where(char.IsLetterOrDigit).ToArray());
            return string.IsNullOrWhiteSpace(cleaned) ? "Normal" : cleaned;
        }

        private static string? MapAlignmentToOpenXml(string? alignment)
        {
            if (string.IsNullOrWhiteSpace(alignment)) return null;
            return alignment!.ToLowerInvariant() switch
            {
                "left" => "left",
                "center" => "center",
                "right" => "right",
                "justify" => "both",
                _ => null
            };
        }

        private static string ContentTypeToExtension(string? contentType)
        {
            return (contentType ?? "image/png").ToLowerInvariant() switch
            {
                "image/png" => "png",
                "image/gif" => "gif",
                "image/bmp" => "bmp",
                "image/svg+xml" => "svg",
                "image/webp" => "webp",
                "image/x-emf" or "image/emf" => "emf",
                "image/x-wmf" or "image/wmf" => "wmf",
                "image/tiff" => "tiff",
                _ => "jpg"
            };
        }

        private static string ExtensionToContentType(string ext)
        {
            return ext.ToLowerInvariant() switch
            {
                "png" => "image/png",
                "gif" => "image/gif",
                "bmp" => "image/bmp",
                "svg" => "image/svg+xml",
                "webp" => "image/webp",
                "emf" => "image/x-emf",
                "wmf" => "image/x-wmf",
                "tif" or "tiff" => "image/tiff",
                _ => "image/jpeg"
            };
        }
    }
}
