using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using WordClient.Core.Models;
using Word = Microsoft.Office.Interop.Word;

namespace WordClient.Core.Services
{
    /// <summary>
    /// Extracts a rich JSON DocumentDto structure from a live Microsoft Word document via Word Interop.
    /// When the active document is saved on disk as .docx/.dotx without unsaved modifications,
    /// leverages OpenXmlTemplateExtractor for lossless extraction (images, numbering, custom XML/udata);
    /// otherwise extracts full ordered structure directly through Word COM objects.
    /// </summary>
    internal static class WordDocumentExtractor
    {
        public static DocumentDto Extract(Word.Document doc, string? overrideId = null, string? overrideTitle = null)
        {
            if (doc == null) throw new ArgumentNullException(nameof(doc));

            // 1. Fast, lossless path when the active document is already saved on disk (.docx / .dotx)
            try
            {
                string? fullName = doc.FullName;
                bool isSaved = doc.Saved;
                if (isSaved && !string.IsNullOrWhiteSpace(fullName) && File.Exists(fullName))
                {
                    var ext = Path.GetExtension(fullName);
                    if (string.Equals(ext, ".docx", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(ext, ".dotx", StringComparison.OrdinalIgnoreCase))
                    {
                        ClientLogger.LogInfo($"Extracting template structure via OpenXML from saved file '{fullName}'.");
                        return OpenXmlTemplateExtractor.ExtractDocumentFromFile(fullName!, overrideId, overrideTitle);
                    }
                }
            }
            catch (Exception ex)
            {
                ClientLogger.LogInfo($"Saved-file OpenXML extraction fallback: {ex.Message}");
            }

            // 2. Lossless in-memory path via Word.Document.WordOpenXML (Flat OPC XML):
            // preserves embedded images (base64), headers/footers, PAGE fields, styles, and tables
            // even when the document has unsaved edits or is exclusively locked by Word.
            try
            {
                string? flatOpcXml = doc.WordOpenXML;
                if (!string.IsNullOrWhiteSpace(flatOpcXml))
                {
                    ClientLogger.LogInfo($"Extracting template structure via live WordOpenXML (Flat OPC) from '{doc.Name}'.");
                    return OpenXmlTemplateExtractor.ExtractDocumentFromFlatOpcXml(
                        flatOpcXml!,
                        sourceFileName: doc.Name,
                        overrideId: overrideId,
                        overrideTitle: overrideTitle);
                }
            }
            catch (Exception ex)
            {
                ClientLogger.LogInfo($"WordOpenXML extraction fallback to COM Interop: {ex.Message}");
            }

            return ExtractViaComInterop(doc, overrideId, overrideTitle);
        }

        private static DocumentDto ExtractViaComInterop(Word.Document doc, string? overrideId, string? overrideTitle)
        {
            Word.Paragraphs? paragraphs = null;
            Word.Tables? tables = null;
            Word.Sections? sections = null;
            Word.Range? contentRange = null;

            try
            {
                contentRange = doc.Content;
                paragraphs = doc.Paragraphs;
                tables = doc.Tables;
                sections = doc.Sections;

                // Map table ranges by Start position so we can preserve exact document order
                var tableEntries = new List<(int Start, int End, TableDto Table)>();
                for (int tIdx = 1; tIdx <= tables.Count; tIdx++)
                {
                    Word.Table? table = null;
                    Word.Range? tblRange = null;
                    try
                    {
                        table = tables[tIdx];
                        tblRange = table.Range;
                        var tblDto = ExtractTableViaCom(table, $"Table{tIdx}");
                        tableEntries.Add((tblRange.Start, tblRange.End, tblDto));
                    }
                    finally
                    {
                        WordDocumentService.ReleaseComObject(tblRange);
                        WordDocumentService.ReleaseComObject(table);
                    }
                }

                // Map ContentControl ranges by (Start, End)
                var ccEntries = ExtractContentControlIndex(doc);

                // Track section boundaries
                var sectionPageSetups = new List<(int EndPos, PageSetupDto PageSetup, HeadersFootersDto? HeadersFooters)>();
                for (int sIdx = 1; sIdx <= sections.Count; sIdx++)
                {
                    Word.Section? sec = null;
                    Word.Range? secRange = null;
                    try
                    {
                        sec = sections[sIdx];
                        secRange = sec.Range;
                        var ps = ExtractSectionPageSetup(sec);
                        var hf = ExtractSectionHeadersFooters(sec);
                        sectionPageSetups.Add((secRange.End, ps, hf));
                    }
                    finally
                    {
                        WordDocumentService.ReleaseComObject(secRange);
                        WordDocumentService.ReleaseComObject(sec);
                    }
                }

                // Build ordered Blocks + backward-compatible Paragraphs & Tables lists
                var blocks = new List<DocumentBlockDto>();
                var flatParagraphs = new List<ParagraphDto>();
                var flatTables = tableEntries.Select(t => t.Table).ToList();
                var usedStyleNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                int nextTableIdx = 0;
                int currentSectionIdx = 0;

                for (int i = 1; i <= paragraphs.Count; i++)
                {
                    Word.Paragraph? para = null;
                    Word.Range? range = null;
                    try
                    {
                        para = paragraphs[i];
                        range = para.Range;
                        int pStart = range.Start;

                        // Emit any tables positioned before this paragraph
                        while (nextTableIdx < tableEntries.Count && tableEntries[nextTableIdx].Start <= pStart)
                        {
                            blocks.Add(new DocumentBlockDto
                            {
                                Type = "table",
                                Table = tableEntries[nextTableIdx].Table
                            });
                            nextTableIdx++;
                        }

                        // Skip paragraphs inside tables (already captured inside structured table cells)
                        bool inTable = false;
                        try { inTable = (bool)range.Information[Word.WdInformation.wdWithInTable]; } catch { }
                        if (inTable) continue;

                        string rawText = range.Text ?? string.Empty;

                        // Detect standalone page break
                        if (rawText.Contains("\f") && string.IsNullOrWhiteSpace(rawText.Replace("\f", "").TrimEnd('\r', '\n', '\a')))
                        {
                            blocks.Add(new DocumentBlockDto { Type = "pageBreak" });
                            continue;
                        }

                        // Detect section break transition
                        bool crossesSection = currentSectionIdx < sectionPageSetups.Count - 1
                                              && range.End >= sectionPageSetups[currentSectionIdx].EndPos;

                        var paraDto = ExtractParagraphViaCom(para, range, ccEntries, usedStyleNames);
                        if (paraDto.IsEmpty != true || paraDto.ContentControl != null)
                        {
                            blocks.Add(new DocumentBlockDto { Type = "paragraph", Paragraph = paraDto });
                            flatParagraphs.Add(paraDto);
                        }
                        else if (!crossesSection)
                        {
                            blocks.Add(new DocumentBlockDto { Type = "paragraph", Paragraph = paraDto });
                        }

                        if (crossesSection)
                        {
                            currentSectionIdx++;
                            blocks.Add(new DocumentBlockDto
                            {
                                Type = "sectionBreak",
                                SectionBreak = new SectionBreakDto
                                {
                                    BreakType = "NextPage",
                                    PageSetup = sectionPageSetups[currentSectionIdx].PageSetup,
                                    HeadersFooters = sectionPageSetups[currentSectionIdx].HeadersFooters
                                }
                            });
                        }
                    }
                    finally
                    {
                        WordDocumentService.ReleaseComObject(range);
                        WordDocumentService.ReleaseComObject(para);
                    }
                }

                // Append any remaining trailing tables
                while (nextTableIdx < tableEntries.Count)
                {
                    blocks.Add(new DocumentBlockDto
                    {
                        Type = "table",
                        Table = tableEntries[nextTableIdx].Table
                    });
                    nextTableIdx++;
                }

                var styleDefs = ExtractUsedStyleDefinitions(doc, usedStyleNames);

                string fontName = "Times New Roman";
                int fontSize = 12;
                try
                {
                    if (!string.IsNullOrWhiteSpace(contentRange.Font.Name))
                        fontName = contentRange.Font.Name;
                    if (contentRange.Font.Size > 0 && contentRange.Font.Size < 200)
                        fontSize = (int)Math.Round(contentRange.Font.Size);
                }
                catch { }

                string author = Environment.UserName;
                string title = overrideTitle ?? Path.GetFileNameWithoutExtension(doc.Name);
                try
                {
                    dynamic props = doc.BuiltInDocumentProperties;
                    string? propAuthor = props["Author"]?.Value?.ToString();
                    if (!string.IsNullOrWhiteSpace(propAuthor)) author = propAuthor!;
                    if (string.IsNullOrWhiteSpace(overrideTitle))
                    {
                        string? propTitle = props["Title"]?.Value?.ToString();
                        if (!string.IsNullOrWhiteSpace(propTitle)) title = propTitle!;
                    }
                }
                catch { }

                return new DocumentDto
                {
                    Id = overrideId ?? $"doc-{DateTime.UtcNow:yyyyMMdd-HHmmss}",
                    Title = string.IsNullOrWhiteSpace(title) ? "Untitled Document" : title,
                    Metadata = new DocumentMetadataDto
                    {
                        Author = author,
                        CreatedAt = DateTime.UtcNow.ToString("O"),
                        Description = $"Extracted from Microsoft Word ({blocks.Count} blocks, {flatParagraphs.Count} paragraphs, {flatTables.Count} tables, {styleDefs.Count} styles)",
                        Version = 1,
                        TemplateSource = doc.Name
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
                        Font = fontName,
                        FontSize = fontSize,
                        PageSetup = sectionPageSetups.Count > 0 ? sectionPageSetups[0].PageSetup : null,
                        HeadersFooters = sectionPageSetups.Count > 0 ? sectionPageSetups[0].HeadersFooters : null,
                        Styles = styleDefs.Count > 0 ? styleDefs : null
                    }
                };
            }
            finally
            {
                WordDocumentService.ReleaseComObject(contentRange);
                WordDocumentService.ReleaseComObject(sections);
                WordDocumentService.ReleaseComObject(tables);
                WordDocumentService.ReleaseComObject(paragraphs);
            }
        }

        private static ParagraphDto ExtractParagraphViaCom(
            Word.Paragraph para,
            Word.Range range,
            List<(int Start, int End, ContentControlDto Info)> ccEntries,
            HashSet<string> usedStyleNames)
        {
            string text = (range.Text ?? string.Empty).TrimEnd('\r', '\n', '\a', '\f').Replace('\v', '\n');
            string styleName = "Normal";
            try
            {
                dynamic styleObj = range.get_Style();
                string rawStyle = styleObj?.NameLocal?.ToString() ?? string.Empty;
                styleName = NormalizeStyleName(rawStyle);
                if (!string.IsNullOrWhiteSpace(styleName))
                    usedStyleNames.Add(styleName);
            }
            catch { }

            string? alignment = null;
            double? firstLine = null, leftIndent = null, rightIndent = null, spaceBefore = null, spaceAfter = null, lineSpacingMult = null;
            bool? pageBreakBefore = null, keepWithNext = null;
            int? outlineLevel = null;

            Word.ParagraphFormat? pf = null;
            try
            {
                pf = para.Format;
                alignment = MapComAlignment(pf.Alignment);
                if (pf.FirstLineIndent > 0 && pf.FirstLineIndent < 500) firstLine = Math.Round(pf.FirstLineIndent, 2);
                if (pf.LeftIndent > 0 && pf.LeftIndent < 500) leftIndent = Math.Round(pf.LeftIndent, 2);
                if (pf.RightIndent > 0 && pf.RightIndent < 500) rightIndent = Math.Round(pf.RightIndent, 2);
                if (pf.SpaceBefore > 0 && pf.SpaceBefore < 500) spaceBefore = Math.Round(pf.SpaceBefore, 2);
                if (pf.SpaceAfter > 0 && pf.SpaceAfter < 500) spaceAfter = Math.Round(pf.SpaceAfter, 2);

                if (pf.LineSpacingRule == Word.WdLineSpacing.wdLineSpace1pt5) lineSpacingMult = 1.5;
                else if (pf.LineSpacingRule == Word.WdLineSpacing.wdLineSpaceDouble) lineSpacingMult = 2.0;
                else if (pf.LineSpacingRule == Word.WdLineSpacing.wdLineSpaceSingle) lineSpacingMult = 1.0;

                if (pf.PageBreakBefore == -1) pageBreakBefore = true;
                if (pf.KeepWithNext == -1) keepWithNext = true;

                int ol = (int)pf.OutlineLevel;
                if (ol >= 1 && ol <= 9) outlineLevel = ol;
            }
            catch { }
            finally
            {
                WordDocumentService.ReleaseComObject(pf);
            }

            // Detect list numbering via COM ListFormat
            ParagraphListDto? listInfo = null;
            Word.ListFormat? lf = null;
            try
            {
                lf = range.ListFormat;
                if (lf.ListType != Word.WdListType.wdListNoNumbering)
                {
                    listInfo = new ParagraphListDto
                    {
                        ListKey = $"list-{styleName}",
                        Level = Math.Max(0, lf.ListLevelNumber - 1),
                        NumberFormat = lf.ListType == Word.WdListType.wdListBullet ? "bullet" : "decimal",
                        DisplayLabel = lf.ListString
                    };
                }
            }
            catch { }
            finally
            {
                WordDocumentService.ReleaseComObject(lf);
            }

            // Match ContentControl if paragraph sits inside one
            ContentControlDto? matchedCc = ccEntries
                .Where(c => range.Start >= c.Start && range.Start <= c.End)
                .Select(c => c.Info)
                .FirstOrDefault();

            // Capture paragraph-level font formatting as a single run when styled explicitly
            List<TextRunDto>? runs = null;
            if (!string.IsNullOrEmpty(text))
            {
                Word.Font? font = null;
                try
                {
                    font = range.Font;
                    bool? bold = font.Bold == 1 ? true : null;
                    bool? italic = font.Italic == 1 ? true : null;
                    bool? allCaps = font.AllCaps == 1 ? true : null;
                    bool? underline = font.Underline != Word.WdUnderline.wdUnderlineNone && font.Underline != (Word.WdUnderline)9999999 ? true : null;
                    double? fontSize = font.Size > 0 && font.Size < 200 ? Math.Round(font.Size, 1) : null;
                    string? fontName = !string.IsNullOrWhiteSpace(font.Name) ? font.Name : null;

                    if (bold.HasValue || italic.HasValue || allCaps.HasValue || underline.HasValue || fontSize.HasValue)
                    {
                        runs = new List<TextRunDto>
                        {
                            new TextRunDto
                            {
                                Text = text,
                                FontName = fontName,
                                FontSize = fontSize,
                                Bold = bold,
                                Italic = italic,
                                Underline = underline,
                                AllCaps = allCaps
                            }
                        };
                    }
                }
                catch { }
                finally
                {
                    WordDocumentService.ReleaseComObject(font);
                }
            }

            bool isEmpty = string.IsNullOrWhiteSpace(text);
            return new ParagraphDto
            {
                Style = styleName,
                Text = text,
                OutlineLevel = outlineLevel,
                Alignment = alignment,
                FirstLineIndentPt = firstLine,
                LeftIndentPt = leftIndent,
                RightIndentPt = rightIndent,
                SpaceBeforePt = spaceBefore,
                SpaceAfterPt = spaceAfter,
                LineSpacingMultiple = lineSpacingMult,
                PageBreakBefore = pageBreakBefore,
                KeepWithNext = keepWithNext,
                IsEmpty = isEmpty ? true : null,
                ListNumbering = listInfo,
                ContentControl = matchedCc,
                Runs = runs
            };
        }

        private static TableDto ExtractTableViaCom(Word.Table table, string name)
        {
            int rowCount = table.Rows.Count;
            int colCount = table.Columns.Count;
            var plainRows = new List<List<string>>();
            var structuredRows = new List<TableRowDto>();
            var emptyStyles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var emptyCcs = new List<(int, int, ContentControlDto)>();

            for (int r = 1; r <= rowCount; r++)
            {
                var plainRow = new List<string>();
                var sRow = new TableRowDto();

                Word.Row? wordRow = null;
                try
                {
                    wordRow = table.Rows[r];
                    if (wordRow.Height > 0 && wordRow.Height < 1000) sRow.HeightPt = Math.Round(wordRow.Height, 2);
                    if (wordRow.HeadingFormat == -1) sRow.IsHeader = true;
                }
                catch { }
                finally
                {
                    WordDocumentService.ReleaseComObject(wordRow);
                }

                for (int c = 1; c <= colCount; c++)
                {
                    Word.Cell? cell = null;
                    Word.Range? cellRange = null;
                    Word.Paragraphs? cellParas = null;
                    try
                    {
                        cell = table.Cell(r, c);
                        cellRange = cell.Range;
                        var cellText = (cellRange.Text ?? string.Empty).TrimEnd('\r', '\n', '\a');
                        plainRow.Add(cellText);

                        var cellDto = new TableCellDto
                        {
                            ColSpan = 1,
                            RowSpan = 1,
                            WidthPt = cell.Width > 0 && cell.Width < 1000 ? Math.Round(cell.Width, 2) : null,
                            VerticalAlignment = cell.VerticalAlignment switch
                            {
                                Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter => "Center",
                                Word.WdCellVerticalAlignment.wdCellAlignVerticalBottom => "Bottom",
                                _ => "Top"
                            }
                        };

                        cellParas = cellRange.Paragraphs;
                        for (int p = 1; p <= cellParas.Count; p++)
                        {
                            Word.Paragraph? cp = null;
                            Word.Range? cpr = null;
                            try
                            {
                                cp = cellParas[p];
                                cpr = cp.Range;
                                cellDto.Paragraphs.Add(ExtractParagraphViaCom(cp, cpr, emptyCcs, emptyStyles));
                            }
                            finally
                            {
                                WordDocumentService.ReleaseComObject(cpr);
                                WordDocumentService.ReleaseComObject(cp);
                            }
                        }

                        sRow.Cells.Add(cellDto);
                    }
                    catch
                    {
                        // Merged cell not addressable at (r, c)
                        plainRow.Add(string.Empty);
                    }
                    finally
                    {
                        WordDocumentService.ReleaseComObject(cellParas);
                        WordDocumentService.ReleaseComObject(cellRange);
                        WordDocumentService.ReleaseComObject(cell);
                    }
                }

                plainRows.Add(plainRow);
                structuredRows.Add(sRow);
            }

            return new TableDto
            {
                Name = name,
                Rows = plainRows,
                StructuredRows = structuredRows
            };
        }

        private static List<(int Start, int End, ContentControlDto Info)> ExtractContentControlIndex(Word.Document doc)
        {
            var result = new List<(int, int, ContentControlDto)>();
            Word.ContentControls? controls = null;
            try
            {
                controls = doc.ContentControls;
                for (int i = 1; i <= controls.Count; i++)
                {
                    Word.ContentControl? cc = null;
                    Word.Range? r = null;
                    try
                    {
                        cc = controls[i];
                        r = cc.Range;
                        result.Add((r.Start, r.End, new ContentControlDto
                        {
                            Alias = string.IsNullOrWhiteSpace(cc.Title) ? null : cc.Title,
                            Tag = string.IsNullOrWhiteSpace(cc.Tag) ? null : cc.Tag,
                            PlaceholderText = (r.Text ?? string.Empty).TrimEnd('\r', '\n', '\a'),
                            IsTemporary = cc.Temporary ? true : null
                        }));
                    }
                    catch { }
                    finally
                    {
                        WordDocumentService.ReleaseComObject(r);
                        WordDocumentService.ReleaseComObject(cc);
                    }
                }
            }
            catch { }
            finally
            {
                WordDocumentService.ReleaseComObject(controls);
            }
            return result;
        }

        private static PageSetupDto ExtractSectionPageSetup(Word.Section section)
        {
            Word.PageSetup? ps = null;
            try
            {
                ps = section.PageSetup;
                return new PageSetupDto
                {
                    WidthPt = Math.Round(ps.PageWidth, 2),
                    HeightPt = Math.Round(ps.PageHeight, 2),
                    Orientation = ps.Orientation == Word.WdOrientation.wdOrientLandscape ? "Landscape" : "Portrait",
                    MarginTopPt = Math.Round(ps.TopMargin, 2),
                    MarginBottomPt = Math.Round(ps.BottomMargin, 2),
                    MarginLeftPt = Math.Round(ps.LeftMargin, 2),
                    MarginRightPt = Math.Round(ps.RightMargin, 2),
                    HeaderDistancePt = Math.Round(ps.HeaderDistance, 2),
                    FooterDistancePt = Math.Round(ps.FooterDistance, 2),
                    DifferentFirstPage = ps.DifferentFirstPageHeaderFooter != 0 ? true : null
                };
            }
            catch
            {
                return new PageSetupDto();
            }
            finally
            {
                WordDocumentService.ReleaseComObject(ps);
            }
        }

        private static HeadersFootersDto? ExtractSectionHeadersFooters(Word.Section section)
        {
            var hf = new HeadersFootersDto
            {
                Header = ExtractSingleHeaderFooter(section, isHeader: true, Word.WdHeaderFooterIndex.wdHeaderFooterPrimary),
                FirstPageHeader = ExtractSingleHeaderFooter(section, isHeader: true, Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage),
                Footer = ExtractSingleHeaderFooter(section, isHeader: false, Word.WdHeaderFooterIndex.wdHeaderFooterPrimary),
                FirstPageFooter = ExtractSingleHeaderFooter(section, isHeader: false, Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage)
            };

            bool any = hf.Header != null || hf.FirstPageHeader != null || hf.Footer != null || hf.FirstPageFooter != null;
            return any ? hf : null;
        }

        private static HeaderFooterContentDto? ExtractSingleHeaderFooter(Word.Section section, bool isHeader, Word.WdHeaderFooterIndex index)
        {
            Word.HeadersFooters? coll = null;
            Word.HeaderFooter? hf = null;
            Word.Range? range = null;
            Word.Fields? fields = null;
            try
            {
                coll = isHeader ? section.Headers : section.Footers;
                hf = coll[index];
                if (!hf.Exists) return null;
                range = hf.Range;

                bool showPageNumber = false;
                string? pageNumAlign = null;
                try
                {
                    fields = range.Fields;
                    for (int f = 1; f <= fields.Count; f++)
                    {
                        Word.Field? field = null;
                        try
                        {
                            field = fields[f];
                            if (field.Type == Word.WdFieldType.wdFieldPage)
                            {
                                showPageNumber = true;
                                pageNumAlign = MapComAlignment(range.ParagraphFormat.Alignment) ?? "Center";
                                break;
                            }
                        }
                        finally
                        {
                            WordDocumentService.ReleaseComObject(field);
                        }
                    }
                }
                catch { }

                string txt = (range.Text ?? string.Empty).TrimEnd('\r', '\n', '\a');
                if (string.IsNullOrWhiteSpace(txt) && !showPageNumber) return null;

                var lines = txt.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.RemoveEmptyEntries);
                var blocks = lines.Select(line => new DocumentBlockDto
                {
                    Type = "paragraph",
                    Paragraph = new ParagraphDto
                    {
                        Style = "Normal",
                        Text = line,
                        Alignment = MapComAlignment(range.ParagraphFormat.Alignment)
                    }
                }).ToList();

                return new HeaderFooterContentDto
                {
                    Blocks = blocks,
                    ShowPageNumber = showPageNumber ? true : null,
                    PageNumberAlignment = pageNumAlign
                };
            }
            catch
            {
                return null;
            }
            finally
            {
                WordDocumentService.ReleaseComObject(fields);
                WordDocumentService.ReleaseComObject(range);
                WordDocumentService.ReleaseComObject(hf);
                WordDocumentService.ReleaseComObject(coll);
            }
        }

        private static List<StyleDefinitionDto> ExtractUsedStyleDefinitions(Word.Document doc, HashSet<string> styleNames)
        {
            var result = new List<StyleDefinitionDto>();
            Word.Styles? styles = null;
            try
            {
                styles = doc.Styles;
                foreach (var name in styleNames)
                {
                    Word.Style? style = null;
                    Word.Font? font = null;
                    Word.ParagraphFormat? pf = null;
                    try
                    {
                        style = styles[name];
                        font = style.Font;
                        pf = style.ParagraphFormat;

                        int ol = (int)pf.OutlineLevel;
                        result.Add(new StyleDefinitionDto
                        {
                            Name = name,
                            OutlineLevel = ol >= 1 && ol <= 9 ? ol : null,
                            FontName = !string.IsNullOrWhiteSpace(font.Name) ? font.Name : null,
                            FontSize = font.Size > 0 && font.Size < 200 ? Math.Round(font.Size, 1) : null,
                            Bold = font.Bold == 1 ? true : null,
                            Italic = font.Italic == 1 ? true : null,
                            AllCaps = font.AllCaps == 1 ? true : null,
                            Alignment = MapComAlignment(pf.Alignment),
                            FirstLineIndentPt = pf.FirstLineIndent > 0 && pf.FirstLineIndent < 500 ? Math.Round(pf.FirstLineIndent, 2) : null,
                            SpaceBeforePt = pf.SpaceBefore > 0 && pf.SpaceBefore < 500 ? Math.Round(pf.SpaceBefore, 2) : null,
                            SpaceAfterPt = pf.SpaceAfter > 0 && pf.SpaceAfter < 500 ? Math.Round(pf.SpaceAfter, 2) : null,
                            PageBreakBefore = pf.PageBreakBefore == -1 ? true : null,
                            KeepWithNext = pf.KeepWithNext == -1 ? true : null
                        });
                    }
                    catch { }
                    finally
                    {
                        WordDocumentService.ReleaseComObject(pf);
                        WordDocumentService.ReleaseComObject(font);
                        WordDocumentService.ReleaseComObject(style);
                    }
                }
            }
            finally
            {
                WordDocumentService.ReleaseComObject(styles);
            }
            return result;
        }

        private static string NormalizeStyleName(string rawStyle)
        {
            if (string.IsNullOrWhiteSpace(rawStyle)) return "Normal";
            if (rawStyle.Equals("Heading 1", StringComparison.OrdinalIgnoreCase)
                || rawStyle.Equals("Заголовок 1", StringComparison.OrdinalIgnoreCase))
                return "Heading1";
            if (rawStyle.Equals("Heading 2", StringComparison.OrdinalIgnoreCase)
                || rawStyle.Equals("Заголовок 2", StringComparison.OrdinalIgnoreCase))
                return "Heading2";
            if (rawStyle.Equals("Heading 3", StringComparison.OrdinalIgnoreCase)
                || rawStyle.Equals("Заголовок 3", StringComparison.OrdinalIgnoreCase))
                return "Heading3";
            if (rawStyle.Equals("Обычный", StringComparison.OrdinalIgnoreCase))
                return "Normal";
            return rawStyle.Trim();
        }

        private static string? MapComAlignment(Word.WdParagraphAlignment align) => align switch
        {
            Word.WdParagraphAlignment.wdAlignParagraphLeft => "Left",
            Word.WdParagraphAlignment.wdAlignParagraphCenter => "Center",
            Word.WdParagraphAlignment.wdAlignParagraphRight => "Right",
            Word.WdParagraphAlignment.wdAlignParagraphJustify => "Justify",
            _ => null
        };
    }
}
