using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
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
    public static class OpenXmlDocumentExporter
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

            private int _docRelCounter = 1;
            private int _mediaCounter = 0;
            private int _headerCounter = 0;
            private int _footerCounter = 0;
            private int _drawingId = 1;

            public string NextDocRelId() => $"rId{++_docRelCounter}";
            public int NextDrawingId() => _drawingId++;

            public string RegisterImage(EmbeddedImageDto img, Dictionary<string, (string Type, string Target)> partRels, ref int partRelCounter)
            {
                var bytes = Convert.FromBase64String(img.Base64Data);
                var ext = ContentTypeToExtension(img.ContentType);
                MediaExtensions.Add(ext);

                var fileName = $"image{++_mediaCounter}.{ext}";
                var fullPath = $"word/media/{fileName}";
                MediaParts[fullPath] = bytes;

                var rId = $"rId{++partRelCounter}";
                partRels[rId] = ("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", $"media/{fileName}");
                return rId;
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
            var coreDoc = BuildCorePropsXml(doc);
            var contentTypesDoc = BuildContentTypesXml(state);
            var rootRelsDoc = BuildRootRelsXml();
            var docRelsDoc = BuildRelsXml(state.DocumentRels);

            using var archive = new ZipArchive(outputStream, ZipArchiveMode.Create, leaveOpen: true);
            WriteXmlEntry(archive, "[Content_Types].xml", contentTypesDoc);
            WriteXmlEntry(archive, "_rels/.rels", rootRelsDoc);
            WriteXmlEntry(archive, "docProps/core.xml", coreDoc);
            WriteXmlEntry(archive, "word/styles.xml", stylesDoc);
            WriteXmlEntry(archive, "word/document.xml", documentDoc);
            WriteXmlEntry(archive, "word/_rels/document.xml.rels", docRelsDoc);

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
            int docImgRelCounter = 1000;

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
                        body.Add(BuildParagraphElement(block.Paragraph, state, state.DocumentRels, ref docImgRelCounter));
                    }
                    else if (type == "table" && block!.Table != null)
                    {
                        body.Add(BuildTableElement(block.Table, state, state.DocumentRels, ref docImgRelCounter));
                    }
                    else if (type == "toc" && block!.Toc != null)
                    {
                        foreach (var tocP in BuildTocElements(block.Toc))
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
                            HeadersFooters = sb.HeadersFooters ?? current.HeadersFooters,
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
            ref int partRelCounter)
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
                        var mathText = !string.IsNullOrWhiteSpace(run.Text) ? run.Text : run.MathLatex!;
                        var oMath = new XElement(M + "oMath",
                            new XElement(M + "r",
                                new XElement(M + "t",
                                    new XAttribute(XNamespace.Xml + "space", "preserve"),
                                    mathText)));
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
                        var imgRelId = state.RegisterImage(run.Image, partRels, ref partRelCounter);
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

            if (para.ContentControl != null)
            {
                return WrapInSdt(pElem, para.ContentControl);
            }

            return pElem;
        }

        private static XElement? BuildParagraphProperties(ParagraphDto para, ExportState state)
        {
            var pPr = new XElement(W + "pPr");

            if (!string.IsNullOrWhiteSpace(para.Style))
            {
                var styleId = state.StyleNameToId.TryGetValue(para.Style, out var mapped)
                    ? mapped
                    : SanitizeStyleId(para.Style);
                pPr.Add(new XElement(W + "pStyle", new XAttribute(W + "val", styleId)));
            }

            if (para.KeepWithNext == true) pPr.Add(new XElement(W + "keepNext"));
            if (para.PageBreakBefore == true) pPr.Add(new XElement(W + "pageBreakBefore"));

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
                if (para.FirstLineIndentPt.HasValue) ind.Add(new XAttribute(W + "firstLine", PtToTwips(para.FirstLineIndentPt.Value)));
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
            if (run.Bold == true) rPr.Add(new XElement(W + "b"));
            if (run.Italic == true) rPr.Add(new XElement(W + "i"));
            if (run.AllCaps == true) rPr.Add(new XElement(W + "caps"));
            if (run.Underline == true) rPr.Add(new XElement(W + "u", new XAttribute(W + "val", "single")));
            if (!string.IsNullOrWhiteSpace(run.ColorHex))
            {
                rPr.Add(new XElement(W + "color", new XAttribute(W + "val", run.ColorHex!.TrimStart('#'))));
            }
            if (run.FontSize.HasValue && run.FontSize.Value > 0)
            {
                var halfPts = (int)Math.Round(run.FontSize.Value * 2.0);
                rPr.Add(new XElement(W + "sz", new XAttribute(W + "val", halfPts)));
                rPr.Add(new XElement(W + "szCs", new XAttribute(W + "val", halfPts)));
            }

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

        private static XElement BuildTableElement(
            TableDto table,
            ExportState state,
            Dictionary<string, (string Type, string Target)> partRels,
            ref int partRelCounter)
        {
            var tbl = new XElement(W + "tbl");
            var tblPr = new XElement(W + "tblPr",
                new XElement(W + "tblStyle", new XAttribute(W + "val", "TableGrid")));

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

            var bordersElem = BuildBordersElement(W + "tblBorders", table.Borders ?? DefaultTableBorders());
            if (bordersElem != null) tblPr.Add(bordersElem);
            tbl.Add(tblPr);

            // Grid columns
            var tblGrid = new XElement(W + "tblGrid");
            if (table.ColumnWidthsPt != null && table.ColumnWidthsPt.Count > 0)
            {
                foreach (var w in table.ColumnWidthsPt)
                {
                    tblGrid.Add(new XElement(W + "gridCol", new XAttribute(W + "w", PtToTwips(w))));
                }
            }
            else
            {
                int cols = table.StructuredRows != null && table.StructuredRows.Count > 0
                    ? table.StructuredRows.Max(r => r.Cells.Sum(c => Math.Max(1, c.ColSpan)))
                    : table.Rows.Count > 0 ? table.Rows.Max(r => r.Count) : 1;
                int eachW = Math.Max(1000, 9000 / Math.Max(1, cols));
                for (int i = 0; i < cols; i++)
                {
                    tblGrid.Add(new XElement(W + "gridCol", new XAttribute(W + "w", eachW)));
                }
            }
            tbl.Add(tblGrid);

            if (table.StructuredRows != null && table.StructuredRows.Count > 0)
            {
                foreach (var row in table.StructuredRows)
                {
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

                    foreach (var cell in row.Cells)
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

                        if (cell.Paragraphs.Count > 0)
                        {
                            foreach (var p in cell.Paragraphs)
                            {
                                tc.Add(BuildParagraphElement(p, state, partRels, ref partRelCounter));
                            }
                        }
                        else
                        {
                            tc.Add(new XElement(W + "p"));
                        }

                        tr.Add(cell.ContentControl != null ? WrapInSdt(tc, cell.ContentControl) : tc);
                    }

                    tbl.Add(tr);
                }
            }
            else
            {
                for (int r = 0; r < table.Rows.Count; r++)
                {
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
                        tr.Add(new XElement(W + "tc", BuildParagraphElement(p, state, partRels, ref partRelCounter)));
                    }

                    tbl.Add(tr);
                }
            }

            return tbl;
        }

        private static IEnumerable<XElement> BuildTocElements(TableOfContentsDto toc)
        {
            var instr = $@" TOC \o ""{toc.UpperHeadingLevel}-{toc.LowerHeadingLevel}"" {(toc.UseHyperlinks ? @"\h " : "")}\z \u ";
            yield return new XElement(W + "p",
                new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "begin"))),
                new XElement(W + "r", new XElement(W + "instrText", new XAttribute(XNamespace.Xml + "space", "preserve"), instr)),
                new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "separate"))),
                new XElement(W + "r", new XElement(W + "t", toc.SampleEntries?.FirstOrDefault() ?? "Оглавление")),
                new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end"))));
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
            int partRelCounter = 0;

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
                    root.Add(BuildParagraphElement(blk.Paragraph, state, partRels, ref partRelCounter));
                }
                else if (type == "table" && blk!.Table != null)
                {
                    root.Add(BuildTableElement(blk.Table, state, partRels, ref partRelCounter));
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

            var addedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            void AddParagraphStyle(string id, string name, bool isDefault, int? outlineLvl, bool bold, int? sizeHalfPts, string? fontOverride, string? align)
            {
                if (!addedIds.Add(id)) return;
                state.StyleNameToId[name] = id;
                state.StyleNameToId[id] = id;

                var st = new XElement(W + "style",
                    new XAttribute(W + "type", "paragraph"),
                    new XAttribute(W + "styleId", id));
                if (isDefault) st.Add(new XAttribute(W + "default", "1"));
                st.Add(new XElement(W + "name", new XAttribute(W + "val", name)));

                var pPr = new XElement(W + "pPr");
                if (outlineLvl.HasValue && outlineLvl.Value >= 1 && outlineLvl.Value <= 9)
                {
                    pPr.Add(new XElement(W + "outlineLvl", new XAttribute(W + "val", outlineLvl.Value - 1)));
                }
                var jc = MapAlignmentToOpenXml(align);
                if (jc != null) pPr.Add(new XElement(W + "jc", new XAttribute(W + "val", jc)));
                if (pPr.HasElements) st.Add(pPr);

                var rPr = new XElement(W + "rPr");
                if (!string.IsNullOrWhiteSpace(fontOverride))
                {
                    rPr.Add(new XElement(W + "rFonts",
                        new XAttribute(W + "ascii", fontOverride!),
                        new XAttribute(W + "hAnsi", fontOverride!),
                        new XAttribute(W + "cs", fontOverride!)));
                }
                if (bold) rPr.Add(new XElement(W + "b"));
                if (sizeHalfPts.HasValue)
                {
                    rPr.Add(new XElement(W + "sz", new XAttribute(W + "val", sizeHalfPts.Value)));
                    rPr.Add(new XElement(W + "szCs", new XAttribute(W + "val", sizeHalfPts.Value)));
                }
                if (rPr.HasElements) st.Add(rPr);

                root.Add(st);
            }

            AddParagraphStyle("Normal", "Normal", isDefault: true, null, false, halfPts, font, null);
            AddParagraphStyle("Heading1", "Heading 1", false, 1, true, halfPts + 8, font, null);
            AddParagraphStyle("Heading2", "Heading 2", false, 2, true, halfPts + 4, font, null);
            AddParagraphStyle("Heading3", "Heading 3", false, 3, true, halfPts + 2, font, null);

            if (settings.Styles != null)
            {
                foreach (var s in settings.Styles)
                {
                    if (string.IsNullOrWhiteSpace(s.Name)) continue;
                    var sid = !string.IsNullOrWhiteSpace(s.Id) ? s.Id! : SanitizeStyleId(s.Name);
                    AddParagraphStyle(
                        sid,
                        s.Name,
                        isDefault: false,
                        s.OutlineLevel,
                        s.Bold == true,
                        s.FontSize.HasValue ? (int)Math.Round(s.FontSize.Value * 2.0) : null,
                        s.FontName,
                        s.Alignment);
                }
            }

            // Standard TableGrid style
            root.Add(new XElement(W + "style",
                new XAttribute(W + "type", "table"),
                new XAttribute(W + "styleId", "TableGrid"),
                new XElement(W + "name", new XAttribute(W + "val", "Table Grid"))));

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

        private static XDocument BuildContentTypesXml(ExportState state)
        {
            var root = new XElement(CtNs + "Types",
                new XElement(CtNs + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
                new XElement(CtNs + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")));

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
                _ => "image/jpeg"
            };
        }
    }
}
