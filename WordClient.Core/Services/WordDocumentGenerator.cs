using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using WordClient.Core.Models;
using Word = Microsoft.Office.Interop.Word;

namespace WordClient.Core.Services
{
    /// <summary>
    /// Generates a richly formatted Microsoft Word document (.docx) via Word Interop
    /// from a structured JSON DocumentDto/TemplateDto (supporting sections, page setup,
    /// headers/footers, custom styles, multilevel numbering, ordered blocks, content controls,
    /// TOC, page/section breaks, merged table cells, cell borders, shading, and embedded images),
    /// while remaining fully backward-compatible with simple legacy DocumentDto payloads.
    /// </summary>
    internal static class WordDocumentGenerator
    {
        public static Word.Document Generate(Word.Application app, DocumentDto dto, string? savePath = null)
        {
            if (app == null) throw new ArgumentNullException(nameof(app));
            if (dto == null) throw new ArgumentNullException(nameof(dto));

            Word.Documents? docs = null;
            Word.Document? doc = null;
            Word.Bookmarks? bookmarks = null;
            var createdListTemplates = new Dictionary<string, Word.ListTemplate>(StringComparer.OrdinalIgnoreCase);
            var createdTocs = new List<Word.TableOfContents>();

            try
            {
                docs = app.Documents;
                doc = docs.Add();

                // 1. Configure document metadata properties
                ApplyDocumentProperties(doc, dto);

                // 2. Configure default Normal style & custom styles from Settings.Styles
                ConfigureDefaultNormalStyle(doc, dto.Settings);
                ConfigureCustomStyles(doc, dto.Settings, createdListTemplates);

                // 3. Configure initial section PageSetup & Headers/Footers
                ConfigureSection(doc, 1, dto.Settings?.PageSetup, dto.Settings?.HeadersFooters, dto.Settings, createdListTemplates, isSubsequentSection: false);

                // 4. Render document body
                bool cursorOnEmptyParagraph = true;
                bool hasRichBlocks = dto.Content?.Blocks != null && dto.Content.Blocks.Count > 0;

                if (hasRichBlocks)
                {
                    if (dto.Content!.SuppressAutoTitle != true && !string.IsNullOrWhiteSpace(dto.Title))
                    {
                        RenderParagraph(doc, new ParagraphDto
                        {
                            Style = "Heading1",
                            Text = dto.Title
                        }, dto.Settings, createdListTemplates, ref cursorOnEmptyParagraph);
                    }

                    foreach (var block in dto.Content.Blocks!)
                    {
                        RenderBlock(doc, block, dto.Settings, createdListTemplates, createdTocs, ref cursorOnEmptyParagraph);
                    }
                }
                else
                {
                    // Legacy path: Title + Paragraphs + Tables
                    if (dto.Content?.SuppressAutoTitle != true && !string.IsNullOrWhiteSpace(dto.Title))
                    {
                        RenderParagraph(doc, new ParagraphDto
                        {
                            Style = "Heading1",
                            Text = dto.Title
                        }, dto.Settings, createdListTemplates, ref cursorOnEmptyParagraph);
                    }

                    if (dto.Content?.Paragraphs != null)
                    {
                        foreach (var paraDto in dto.Content.Paragraphs)
                        {
                            RenderParagraph(doc, paraDto, dto.Settings, createdListTemplates, ref cursorOnEmptyParagraph);
                        }
                    }

                    if (dto.Content?.Tables != null)
                    {
                        foreach (var tableDto in dto.Content.Tables)
                        {
                            RenderTable(doc, tableDto, dto.Settings, createdListTemplates, ref cursorOnEmptyParagraph);
                        }
                    }
                }

                // 5. Update all Tables of Contents so heading page numbers are populated
                foreach (var toc in createdTocs)
                {
                    try
                    {
                        toc.Update();
                    }
                    catch
                    {
                        // Ignore TOC update issues when no headings match
                    }
                }

                // 6. Add default bookmark for result insertion
                Word.Range? bookmarkRange = null;
                Word.Bookmark? createdBookmark = null;
                try
                {
                    bookmarks = doc.Bookmarks;
                    bookmarkRange = doc.Content;
                    bookmarkRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    createdBookmark = bookmarks.Add("ResultBookmark", bookmarkRange);
                }
                catch
                {
                    // Optional bookmark
                }
                finally
                {
                    WordDocumentService.ReleaseComObject(createdBookmark);
                    WordDocumentService.ReleaseComObject(bookmarkRange);
                }

                // 7. Save document if path is specified
                if (!string.IsNullOrWhiteSpace(savePath))
                {
                    var fullPath = Path.GetFullPath(savePath);
                    if (File.Exists(fullPath) && WordDocumentService.IsFileLocked(fullPath))
                    {
                        throw new IOException($"Target file '{Path.GetFileName(fullPath)}' is locked or in use by another process.");
                    }

                    var dir = Path.GetDirectoryName(fullPath);
                    if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                    {
                        Directory.CreateDirectory(dir);
                    }

                    doc.SaveAs2(FileName: fullPath, FileFormat: Word.WdSaveFormat.wdFormatXMLDocument);
                    ClientLogger.LogInfo($"Document saved to: {fullPath}");
                }

                return doc;
            }
            finally
            {
                foreach (var toc in createdTocs)
                {
                    WordDocumentService.ReleaseComObject(toc);
                }
                foreach (var lt in createdListTemplates.Values)
                {
                    WordDocumentService.ReleaseComObject(lt);
                }
                WordDocumentService.ReleaseComObject(bookmarks);
                WordDocumentService.ReleaseComObject(docs);
            }
        }

        private static void ApplyDocumentProperties(Word.Document doc, DocumentDto dto)
        {
            try
            {
                dynamic props = doc.BuiltInDocumentProperties;
                if (!string.IsNullOrWhiteSpace(dto.Title))
                    props["Title"].Value = dto.Title;
                if (!string.IsNullOrWhiteSpace(dto.Metadata?.Author))
                    props["Author"].Value = dto.Metadata!.Author;
                if (!string.IsNullOrWhiteSpace(dto.Metadata?.Description))
                    props["Comments"].Value = dto.Metadata!.Description;
            }
            catch
            {
                // Non-critical document properties
            }
        }

        private static void ConfigureDefaultNormalStyle(Word.Document doc, DocumentSettingsDto? settings)
        {
            if (settings == null) return;
            Word.Styles? styles = null;
            Word.Style? normalStyle = null;
            Word.Font? normalFont = null;
            try
            {
                styles = doc.Styles;
                normalStyle = styles[Word.WdBuiltinStyle.wdStyleNormal];
                normalFont = normalStyle.Font;
                if (!string.IsNullOrWhiteSpace(settings.Font))
                    normalFont.Name = settings.Font;
                if (settings.FontSize > 0)
                    normalFont.Size = settings.FontSize;
            }
            catch
            {
                // Fallback applied per range
            }
            finally
            {
                WordDocumentService.ReleaseComObject(normalFont);
                WordDocumentService.ReleaseComObject(normalStyle);
                WordDocumentService.ReleaseComObject(styles);
            }
        }

        private static void ConfigureCustomStyles(
            Word.Document doc,
            DocumentSettingsDto? settings,
            Dictionary<string, Word.ListTemplate> listTemplates)
        {
            if (settings?.Styles == null || settings.Styles.Count == 0) return;

            Word.Styles? styles = null;
            try
            {
                styles = doc.Styles;
                foreach (var def in settings.Styles)
                {
                    if (string.IsNullOrWhiteSpace(def.Name)) continue;

                    Word.Style? style = null;
                    Word.Font? font = null;
                    Word.ParagraphFormat? pf = null;
                    try
                    {
                        style = GetOrCreateParagraphStyle(styles, def.Name);
                        if (style == null) continue;

                        font = style.Font;
                        if (!string.IsNullOrWhiteSpace(def.FontName))
                            font.Name = def.FontName;
                        else if (!string.IsNullOrWhiteSpace(settings.Font))
                            font.Name = settings.Font;

                        if (def.FontSize.HasValue && def.FontSize.Value > 0)
                            font.Size = (float)def.FontSize.Value;
                        if (def.Bold.HasValue)
                            font.Bold = def.Bold.Value ? 1 : 0;
                        if (def.Italic.HasValue)
                            font.Italic = def.Italic.Value ? 1 : 0;
                        if (def.Underline.HasValue)
                            font.Underline = def.Underline.Value ? Word.WdUnderline.wdUnderlineSingle : Word.WdUnderline.wdUnderlineNone;
                        if (def.AllCaps.HasValue)
                            font.AllCaps = def.AllCaps.Value ? 1 : 0;
                        if (!string.IsNullOrWhiteSpace(def.ColorHex) && TryParseColorRgb(def.ColorHex!, out int rgb))
                            font.Color = (Word.WdColor)rgb;

                        pf = style.ParagraphFormat;
                        ApplyParagraphFormatProperties(pf,
                            def.Alignment,
                            def.FirstLineIndentPt,
                            def.LeftIndentPt,
                            def.RightIndentPt,
                            def.SpaceBeforePt,
                            def.SpaceAfterPt,
                            def.LineSpacingMultiple,
                            def.PageBreakBefore,
                            def.KeepWithNext,
                            def.KeepLinesTogether,
                            def.OutlineLevel);

                        if (def.ListNumbering != null && !string.IsNullOrWhiteSpace(def.ListNumbering.ListKey))
                        {
                            try
                            {
                                var lt = GetOrCreateListTemplate(doc, def.ListNumbering, listTemplates);
                                if (lt != null)
                                {
                                    style.LinkToListTemplate(lt, def.ListNumbering.Level + 1);
                                }
                            }
                            catch
                            {
                                // Fallback: numbering applied per paragraph
                            }
                        }
                    }
                    catch
                    {
                        // Ignore style-level COM errors and continue with remaining styles
                    }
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
        }

        private static Word.Style? GetOrCreateParagraphStyle(Word.Styles styles, string styleName)
        {
            // Map well-known canonical names to built-in enums (works on Russian & English Office)
            var builtin = MapBuiltinStyle(styleName);
            if (builtin.HasValue)
            {
                try { return styles[builtin.Value]; } catch { }
            }

            try
            {
                return styles[styleName];
            }
            catch
            {
                try
                {
                    return styles.Add(styleName, Word.WdStyleType.wdStyleTypeParagraph);
                }
                catch
                {
                    return null;
                }
            }
        }

        private static void ConfigureSection(
            Word.Document doc,
            int sectionIndex,
            PageSetupDto? pageSetup,
            HeadersFootersDto? headersFooters,
            DocumentSettingsDto? settings,
            Dictionary<string, Word.ListTemplate> listTemplates,
            bool isSubsequentSection)
        {
            Word.Sections? sections = null;
            Word.Section? section = null;
            Word.PageSetup? ps = null;

            try
            {
                sections = doc.Sections;
                if (sectionIndex < 1 || sectionIndex > sections.Count) return;
                section = sections[sectionIndex];

                if (pageSetup != null)
                {
                    ps = section.PageSetup;
                    try
                    {
                        if (string.Equals(pageSetup.Orientation, "Landscape", StringComparison.OrdinalIgnoreCase))
                            ps.Orientation = Word.WdOrientation.wdOrientLandscape;
                        else if (string.Equals(pageSetup.Orientation, "Portrait", StringComparison.OrdinalIgnoreCase))
                            ps.Orientation = Word.WdOrientation.wdOrientPortrait;

                        if (pageSetup.WidthPt.HasValue && pageSetup.WidthPt.Value > 100)
                            ps.PageWidth = (float)pageSetup.WidthPt.Value;
                        if (pageSetup.HeightPt.HasValue && pageSetup.HeightPt.Value > 100)
                            ps.PageHeight = (float)pageSetup.HeightPt.Value;

                        if (pageSetup.MarginTopPt.HasValue) ps.TopMargin = (float)pageSetup.MarginTopPt.Value;
                        if (pageSetup.MarginBottomPt.HasValue) ps.BottomMargin = (float)pageSetup.MarginBottomPt.Value;
                        if (pageSetup.MarginLeftPt.HasValue) ps.LeftMargin = (float)pageSetup.MarginLeftPt.Value;
                        if (pageSetup.MarginRightPt.HasValue) ps.RightMargin = (float)pageSetup.MarginRightPt.Value;
                        if (pageSetup.HeaderDistancePt.HasValue) ps.HeaderDistance = (float)pageSetup.HeaderDistancePt.Value;
                        if (pageSetup.FooterDistancePt.HasValue) ps.FooterDistance = (float)pageSetup.FooterDistancePt.Value;

                        if (pageSetup.DifferentFirstPage.HasValue)
                            ps.DifferentFirstPageHeaderFooter = pageSetup.DifferentFirstPage.Value ? -1 : 0;
                    }
                    catch
                    {
                        // Ignore unsupported printer margin limits
                    }

                    if (!string.IsNullOrWhiteSpace(pageSetup.PageNumberFormat))
                    {
                        ApplyPageNumberFormat(section, pageSetup.PageNumberFormat!);
                    }
                }

                if (headersFooters != null)
                {
                    RenderHeaderFooterCollection(doc, section, headersFooters, settings, listTemplates, isSubsequentSection);
                }
            }
            finally
            {
                WordDocumentService.ReleaseComObject(ps);
                WordDocumentService.ReleaseComObject(section);
                WordDocumentService.ReleaseComObject(sections);
            }
        }

        private static void ApplyPageNumberFormat(Word.Section section, string format)
        {
            Word.HeadersFooters? footers = null;
            Word.HeaderFooter? primaryFooter = null;
            Word.PageNumbers? pageNumbers = null;
            try
            {
                footers = section.Footers;
                primaryFooter = footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                pageNumbers = primaryFooter.PageNumbers;
                pageNumbers.NumberStyle = format.ToLowerInvariant() switch
                {
                    "upperroman" => Word.WdPageNumberStyle.wdPageNumberStyleUppercaseRoman,
                    "lowerroman" => Word.WdPageNumberStyle.wdPageNumberStyleLowercaseRoman,
                    "upperletter" => Word.WdPageNumberStyle.wdPageNumberStyleUppercaseLetter,
                    "lowerletter" => Word.WdPageNumberStyle.wdPageNumberStyleLowercaseLetter,
                    _ => Word.WdPageNumberStyle.wdPageNumberStyleArabic
                };
            }
            catch
            {
                // Ignore if page numbering style cannot be applied
            }
            finally
            {
                WordDocumentService.ReleaseComObject(pageNumbers);
                WordDocumentService.ReleaseComObject(primaryFooter);
                WordDocumentService.ReleaseComObject(footers);
            }
        }

        private static void RenderHeaderFooterCollection(
            Word.Document doc,
            Word.Section section,
            HeadersFootersDto hfDto,
            DocumentSettingsDto? settings,
            Dictionary<string, Word.ListTemplate> listTemplates,
            bool unlinkPrevious)
        {
            if (hfDto.Header != null)
                RenderSingleHeaderFooter(doc, section, isHeader: true, Word.WdHeaderFooterIndex.wdHeaderFooterPrimary, hfDto.Header, settings, listTemplates, unlinkPrevious);
            if (hfDto.FirstPageHeader != null)
                RenderSingleHeaderFooter(doc, section, isHeader: true, Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage, hfDto.FirstPageHeader, settings, listTemplates, unlinkPrevious);
            if (hfDto.Footer != null)
                RenderSingleHeaderFooter(doc, section, isHeader: false, Word.WdHeaderFooterIndex.wdHeaderFooterPrimary, hfDto.Footer, settings, listTemplates, unlinkPrevious);
            if (hfDto.FirstPageFooter != null)
                RenderSingleHeaderFooter(doc, section, isHeader: false, Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage, hfDto.FirstPageFooter, settings, listTemplates, unlinkPrevious);
        }

        private static void RenderSingleHeaderFooter(
            Word.Document doc,
            Word.Section section,
            bool isHeader,
            Word.WdHeaderFooterIndex index,
            HeaderFooterContentDto content,
            DocumentSettingsDto? settings,
            Dictionary<string, Word.ListTemplate> listTemplates,
            bool unlinkPrevious)
        {
            Word.HeadersFooters? collection = null;
            Word.HeaderFooter? hf = null;
            Word.Range? hfRange = null;

            try
            {
                collection = isHeader ? section.Headers : section.Footers;
                hf = collection[index];
                if (unlinkPrevious)
                {
                    try { hf.LinkToPrevious = false; } catch { }
                }

                hfRange = hf.Range;
                hfRange.Text = string.Empty;

                bool hasWritten = false;
                bool pageFieldInserted = false;

                if (content.Blocks != null && content.Blocks.Count > 0)
                {
                    foreach (var block in content.Blocks)
                    {
                        if (string.Equals(block.Type, "table", StringComparison.OrdinalIgnoreCase) && block.Table != null)
                        {
                            Word.Range? tblTarget = null;
                            try
                            {
                                tblTarget = hf.Range;
                                tblTarget.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                                RenderTableAtRange(doc, tblTarget, block.Table, settings, listTemplates);
                                hasWritten = true;
                            }
                            finally
                            {
                                WordDocumentService.ReleaseComObject(tblTarget);
                            }
                        }
                        else if (block.Paragraph != null)
                        {
                            Word.Range? pTarget = null;
                            try
                            {
                                pTarget = hf.Range;
                                if (hasWritten)
                                {
                                    pTarget.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                                    pTarget.InsertParagraphAfter();
                                    pTarget.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                                }
                                else
                                {
                                    pTarget.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                                }

                                PopulateParagraphRange(doc, pTarget, block.Paragraph, settings, listTemplates, out bool hadPageField);
                                if (hadPageField) pageFieldInserted = true;
                                hasWritten = true;
                            }
                            finally
                            {
                                WordDocumentService.ReleaseComObject(pTarget);
                            }
                        }
                    }
                }

                if (content.ShowPageNumber == true && !pageFieldInserted)
                {
                    Word.Range? pnRange = null;
                    Word.ParagraphFormat? pnPf = null;
                    Word.Fields? fields = null;
                    Word.Field? field = null;
                    try
                    {
                        pnRange = hf.Range;
                        if (hasWritten)
                        {
                            pnRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                            pnRange.InsertParagraphAfter();
                            pnRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                        }
                        pnPf = pnRange.ParagraphFormat;
                        pnPf.Alignment = MapAlignment(content.PageNumberAlignment ?? "Right");
                        fields = pnRange.Fields;
                        field = fields.Add(pnRange, Word.WdFieldType.wdFieldPage, PreserveFormatting: true);
                    }
                    finally
                    {
                        WordDocumentService.ReleaseComObject(field);
                        WordDocumentService.ReleaseComObject(fields);
                        WordDocumentService.ReleaseComObject(pnPf);
                        WordDocumentService.ReleaseComObject(pnRange);
                    }
                }
            }
            catch
            {
                // Non-fatal header/footer rendering error
            }
            finally
            {
                WordDocumentService.ReleaseComObject(hfRange);
                WordDocumentService.ReleaseComObject(hf);
                WordDocumentService.ReleaseComObject(collection);
            }
        }

        private static void RenderBlock(
            Word.Document doc,
            DocumentBlockDto block,
            DocumentSettingsDto? settings,
            Dictionary<string, Word.ListTemplate> listTemplates,
            List<Word.TableOfContents> createdTocs,
            ref bool cursorOnEmptyParagraph)
        {
            if (block == null) return;
            var type = (block.Type ?? "paragraph").ToLowerInvariant();

            switch (type)
            {
                case "paragraph":
                    if (block.Paragraph != null)
                    {
                        RenderParagraph(doc, block.Paragraph, settings, listTemplates, ref cursorOnEmptyParagraph);
                    }
                    break;

                case "table":
                    if (block.Table != null)
                    {
                        RenderTable(doc, block.Table, settings, listTemplates, ref cursorOnEmptyParagraph);
                    }
                    break;

                case "pagebreak":
                    RenderPageBreak(doc, ref cursorOnEmptyParagraph);
                    break;

                case "sectionbreak":
                    RenderSectionBreak(doc, block.SectionBreak, settings, listTemplates, ref cursorOnEmptyParagraph);
                    break;

                case "toc":
                    RenderTableOfContents(doc, block.Toc ?? new TableOfContentsDto(), createdTocs, ref cursorOnEmptyParagraph);
                    break;
            }
        }

        private static void RenderParagraph(
            Word.Document doc,
            ParagraphDto paraDto,
            DocumentSettingsDto? settings,
            Dictionary<string, Word.ListTemplate> listTemplates,
            ref bool cursorOnEmptyParagraph)
        {
            Word.Range? targetRange = null;
            try
            {
                targetRange = PrepareParagraphTargetRange(doc, ref cursorOnEmptyParagraph);
                PopulateParagraphRange(doc, targetRange, paraDto, settings, listTemplates, out _);
                cursorOnEmptyParagraph = false;
            }
            finally
            {
                WordDocumentService.ReleaseComObject(targetRange);
            }
        }

        private static Word.Range PrepareParagraphTargetRange(Word.Document doc, ref bool cursorOnEmptyParagraph)
        {
            if (cursorOnEmptyParagraph)
            {
                Word.Paragraphs? paras = null;
                Word.Paragraph? lastPara = null;
                try
                {
                    paras = doc.Paragraphs;
                    lastPara = paras[paras.Count];
                    var r = lastPara.Range;
                    r.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                    return r;
                }
                finally
                {
                    WordDocumentService.ReleaseComObject(lastPara);
                    WordDocumentService.ReleaseComObject(paras);
                }
            }

            var endRange = doc.Content;
            endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            endRange.InsertParagraphAfter();
            endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            return endRange;
        }

        private static void PopulateParagraphRange(
            Word.Document doc,
            Word.Range startRange,
            ParagraphDto paraDto,
            DocumentSettingsDto? settings,
            Dictionary<string, Word.ListTemplate> listTemplates,
            out bool insertedPageField)
        {
            insertedPageField = false;
            Word.Range? paraRange = null;
            Word.ParagraphFormat? pf = null;
            Word.Font? baseFont = null;

            try
            {
                paraRange = startRange.Duplicate;

                // Clear any direct formatting inherited from the preceding paragraph
                try
                {
                    paraRange.ParagraphFormat.Reset();
                    paraRange.Font.Reset();
                }
                catch { }

                // 1. Apply paragraph style first
                bool isHeading = ApplyParagraphStyle(doc, paraRange, paraDto.Style, out bool customStyleApplied);

                // Reset default font/size if using built-in/legacy style
                if (!customStyleApplied && settings != null)
                {
                    baseFont = paraRange.Font;
                    if (!string.IsNullOrWhiteSpace(settings.Font))
                        baseFont.Name = settings.Font;
                    if (!isHeading && settings.FontSize > 0)
                        baseFont.Size = settings.FontSize;
                }

                // 2. Apply paragraph-level formatting overrides
                pf = paraRange.ParagraphFormat;
                ApplyParagraphFormatProperties(pf,
                    paraDto.Alignment,
                    paraDto.FirstLineIndentPt,
                    paraDto.LeftIndentPt,
                    paraDto.RightIndentPt,
                    paraDto.SpaceBeforePt,
                    paraDto.SpaceAfterPt,
                    paraDto.LineSpacingMultiple,
                    paraDto.PageBreakBefore,
                    paraDto.KeepWithNext,
                    keepLinesTogether: null,
                    paraDto.OutlineLevel);

                // 3. Apply list numbering if specified and not already inherited from style
                if (paraDto.ListNumbering != null && !string.IsNullOrWhiteSpace(paraDto.ListNumbering.ListKey))
                {
                    ApplyListNumberingToRange(doc, paraRange, paraDto.ListNumbering, listTemplates);
                }

                // 4. Insert text runs (or plain text)
                int contentStart = paraRange.Start;
                if (paraDto.Runs != null && paraDto.Runs.Count > 0)
                {
                    Word.Range? cursor = paraRange.Duplicate;
                    try
                    {
                        foreach (var run in paraDto.Runs)
                        {
                            if (run.Image != null && !string.IsNullOrWhiteSpace(run.Image.Base64Data))
                            {
                                InsertEmbeddedImage(cursor, run.Image);
                                cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                            }
                            else if (!string.IsNullOrWhiteSpace(run.FieldCode))
                            {
                                InsertFieldAtRange(cursor, run.FieldCode!, out bool isPage);
                                if (isPage) insertedPageField = true;
                                cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                            }
                            else if (!string.IsNullOrEmpty(run.Text))
                            {
                                // Soft line breaks (\n) inside a paragraph become vertical tab (\v = Shift+Enter)
                                string normalizedText = run.Text.Replace("\r\n", "\v").Replace("\n", "\v");
                                cursor.Text = normalizedText;
                                ApplyRunFormatting(cursor, run);
                                cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                            }
                        }
                        paraRange.SetRange(contentStart, cursor.End);
                    }
                    finally
                    {
                        WordDocumentService.ReleaseComObject(cursor);
                    }
                }
                else if (!string.IsNullOrEmpty(paraDto.Text))
                {
                    string normalizedText = paraDto.Text.Replace("\r\n", "\v").Replace("\n", "\v");
                    paraRange.Text = normalizedText;
                }

                // 5. Wrap in Word ContentControl if specified
                if (paraDto.ContentControl != null)
                {
                    TryWrapInContentControl(doc, paraRange, paraDto.ContentControl);
                }
            }
            finally
            {
                WordDocumentService.ReleaseComObject(baseFont);
                WordDocumentService.ReleaseComObject(pf);
                WordDocumentService.ReleaseComObject(paraRange);
            }
        }

        private static bool ApplyParagraphStyle(Word.Document doc, Word.Range range, string? styleName, out bool customStyleApplied)
        {
            customStyleApplied = false;
            if (string.IsNullOrWhiteSpace(styleName)) return false;

            var builtin = MapBuiltinStyle(styleName!);
            if (builtin.HasValue)
            {
                try
                {
                    range.set_Style(builtin.Value);
                    return builtin.Value == Word.WdBuiltinStyle.wdStyleHeading1
                           || builtin.Value == Word.WdBuiltinStyle.wdStyleHeading2
                           || builtin.Value == Word.WdBuiltinStyle.wdStyleHeading3;
                }
                catch
                {
                    return false;
                }
            }

            try
            {
                range.set_Style(styleName);
                customStyleApplied = true;
                return styleName!.IndexOf("Заголовок", StringComparison.OrdinalIgnoreCase) >= 0
                       || styleName.IndexOf("Heading", StringComparison.OrdinalIgnoreCase) >= 0;
            }
            catch
            {
                try
                {
                    range.set_Style(Word.WdBuiltinStyle.wdStyleNormal);
                }
                catch { }
                return false;
            }
        }

        private static void ApplyParagraphFormatProperties(
            Word.ParagraphFormat pf,
            string? alignment,
            double? firstLineIndentPt,
            double? leftIndentPt,
            double? rightIndentPt,
            double? spaceBeforePt,
            double? spaceAfterPt,
            double? lineSpacingMultiple,
            bool? pageBreakBefore,
            bool? keepWithNext,
            bool? keepLinesTogether,
            int? outlineLevel)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(alignment))
                    pf.Alignment = MapAlignment(alignment!);
                if (firstLineIndentPt.HasValue)
                    pf.FirstLineIndent = (float)firstLineIndentPt.Value;
                if (leftIndentPt.HasValue)
                    pf.LeftIndent = (float)leftIndentPt.Value;
                if (rightIndentPt.HasValue)
                    pf.RightIndent = (float)rightIndentPt.Value;
                if (spaceBeforePt.HasValue)
                    pf.SpaceBefore = (float)spaceBeforePt.Value;
                if (spaceAfterPt.HasValue)
                    pf.SpaceAfter = (float)spaceAfterPt.Value;
                if (lineSpacingMultiple.HasValue && lineSpacingMultiple.Value > 0)
                {
                    if (Math.Abs(lineSpacingMultiple.Value - 1.0) < 0.05)
                        pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                    else if (Math.Abs(lineSpacingMultiple.Value - 1.5) < 0.05)
                        pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpace1pt5;
                    else if (Math.Abs(lineSpacingMultiple.Value - 2.0) < 0.05)
                        pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceDouble;
                    else
                    {
                        pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
                        pf.LineSpacing = (float)(lineSpacingMultiple.Value * 12.0);
                    }
                }
                if (pageBreakBefore.HasValue)
                    pf.PageBreakBefore = pageBreakBefore.Value ? -1 : 0;
                if (keepWithNext.HasValue)
                    pf.KeepWithNext = keepWithNext.Value ? -1 : 0;
                if (keepLinesTogether.HasValue)
                    pf.KeepTogether = keepLinesTogether.Value ? -1 : 0;
                if (outlineLevel.HasValue && outlineLevel.Value >= 1 && outlineLevel.Value <= 9)
                {
                    pf.OutlineLevel = (Word.WdOutlineLevel)outlineLevel.Value;
                }
            }
            catch
            {
                // Ignore unsupported formatting values
            }
        }

        private static void ApplyRunFormatting(Word.Range range, TextRunDto run)
        {
            Word.Font? font = null;
            try
            {
                font = range.Font;
                if (!string.IsNullOrWhiteSpace(run.FontName)) font.Name = run.FontName;
                if (run.FontSize.HasValue && run.FontSize.Value > 0) font.Size = (float)run.FontSize.Value;
                if (run.Bold.HasValue) font.Bold = run.Bold.Value ? 1 : 0;
                if (run.Italic.HasValue) font.Italic = run.Italic.Value ? 1 : 0;
                if (run.Underline.HasValue)
                    font.Underline = run.Underline.Value ? Word.WdUnderline.wdUnderlineSingle : Word.WdUnderline.wdUnderlineNone;
                if (run.AllCaps.HasValue) font.AllCaps = run.AllCaps.Value ? 1 : 0;
                if (!string.IsNullOrWhiteSpace(run.ColorHex) && TryParseColorRgb(run.ColorHex!, out int rgb))
                    font.Color = (Word.WdColor)rgb;
                if (run.LetterSpacingPt.HasValue) font.Spacing = (float)run.LetterSpacingPt.Value;
            }
            catch
            {
                // Ignore font COM errors
            }
            finally
            {
                WordDocumentService.ReleaseComObject(font);
            }
        }

        private static void InsertEmbeddedImage(Word.Range cursor, EmbeddedImageDto img)
        {
            string ext = img.ContentType.ToLowerInvariant() switch
            {
                "image/png" => ".png",
                "image/gif" => ".gif",
                "image/bmp" => ".bmp",
                _ => ".jpg"
            };
            string tempFile = Path.Combine(Path.GetTempPath(), $"word_tpl_img_{Guid.NewGuid():N}{ext}");
            Word.InlineShapes? inlineShapes = null;
            Word.InlineShape? shape = null;
            try
            {
                var bytes = Convert.FromBase64String(img.Base64Data);
                File.WriteAllBytes(tempFile, bytes);

                inlineShapes = cursor.InlineShapes;
                shape = inlineShapes.AddPicture(tempFile, LinkToFile: false, SaveWithDocument: true, Range: cursor);
                if (img.WidthPt.HasValue && img.WidthPt.Value > 0)
                    shape.Width = (float)img.WidthPt.Value;
                if (img.HeightPt.HasValue && img.HeightPt.Value > 0)
                    shape.Height = (float)img.HeightPt.Value;
            }
            catch (Exception ex)
            {
                ClientLogger.LogWarning($"Failed to insert embedded image '{img.Name}': {ex.Message}");
            }
            finally
            {
                WordDocumentService.ReleaseComObject(shape);
                WordDocumentService.ReleaseComObject(inlineShapes);
                try { if (File.Exists(tempFile)) File.Delete(tempFile); } catch { }
            }
        }

        private static void InsertFieldAtRange(Word.Range cursor, string fieldCode, out bool isPageField)
        {
            isPageField = fieldCode.IndexOf("PAGE", StringComparison.OrdinalIgnoreCase) >= 0;
            Word.Fields? fields = null;
            Word.Field? field = null;
            try
            {
                fields = cursor.Fields;
                if (fieldCode.Trim().StartsWith("PAGE", StringComparison.OrdinalIgnoreCase))
                {
                    field = fields.Add(cursor, Word.WdFieldType.wdFieldPage, PreserveFormatting: true);
                }
                else if (fieldCode.Trim().StartsWith("NUMPAGES", StringComparison.OrdinalIgnoreCase))
                {
                    field = fields.Add(cursor, Word.WdFieldType.wdFieldNumPages, PreserveFormatting: true);
                }
                else
                {
                    field = fields.Add(cursor, Word.WdFieldType.wdFieldEmpty, Text: fieldCode, PreserveFormatting: true);
                }
            }
            catch
            {
                // Ignore unsupported field code
            }
            finally
            {
                WordDocumentService.ReleaseComObject(field);
                WordDocumentService.ReleaseComObject(fields);
            }
        }

        private static void TryWrapInContentControl(Word.Document doc, Word.Range range, ContentControlDto ccDto)
        {
            Word.ContentControls? controls = null;
            Word.ContentControl? cc = null;
            try
            {
                controls = doc.ContentControls;
                cc = controls.Add(Word.WdContentControlType.wdContentControlText, range);
                if (!string.IsNullOrWhiteSpace(ccDto.Alias)) cc.Title = ccDto.Alias;
                if (!string.IsNullOrWhiteSpace(ccDto.Tag)) cc.Tag = ccDto.Tag;
                if (ccDto.IsTemporary == true) cc.Temporary = true;
                if (!string.IsNullOrWhiteSpace(ccDto.PlaceholderText))
                {
                    try { cc.SetPlaceholderText(Text: ccDto.PlaceholderText); } catch { }
                }
            }
            catch
            {
                // ContentControl nesting or table boundary restrictions — keep plain text intact
            }
            finally
            {
                WordDocumentService.ReleaseComObject(cc);
                WordDocumentService.ReleaseComObject(controls);
            }
        }

        private static Word.ListTemplate? GetOrCreateListTemplate(
            Word.Document doc,
            ParagraphListDto listDto,
            Dictionary<string, Word.ListTemplate> cache)
        {
            string key = listDto.ListKey ?? "default-list";
            if (cache.TryGetValue(key, out var existing))
            {
                ConfigureListLevel(existing, listDto);
                return existing;
            }

            Word.ListTemplates? docTemplates = null;
            try
            {
                docTemplates = doc.ListTemplates;
                var lt = docTemplates.Add(OutlineNumbered: true);
                ConfigureListLevel(lt, listDto);
                cache[key] = lt;
                return lt;
            }
            catch
            {
                return null;
            }
            finally
            {
                WordDocumentService.ReleaseComObject(docTemplates);
            }
        }

        private static void ConfigureListLevel(Word.ListTemplate lt, ParagraphListDto listDto)
        {
            Word.ListLevels? levels = null;
            Word.ListLevel? lvl = null;
            try
            {
                int idx = Math.Max(1, Math.Min(9, listDto.Level + 1));
                levels = lt.ListLevels;
                lvl = levels[idx];
                lvl.StartAt = 1;
                lvl.NumberStyle = (listDto.NumberFormat ?? "decimal").ToLowerInvariant() switch
                {
                    "russianupper" => Word.WdListNumberStyle.wdListNumberStyleUppercaseRussian,
                    "russianlower" => Word.WdListNumberStyle.wdListNumberStyleLowercaseRussian,
                    "upperroman" => Word.WdListNumberStyle.wdListNumberStyleUppercaseRoman,
                    "lowerroman" => Word.WdListNumberStyle.wdListNumberStyleLowercaseRoman,
                    "upperletter" => Word.WdListNumberStyle.wdListNumberStyleUppercaseLetter,
                    "lowerletter" => Word.WdListNumberStyle.wdListNumberStyleLowercaseLetter,
                    "bullet" => Word.WdListNumberStyle.wdListNumberStyleBullet,
                    "none" => Word.WdListNumberStyle.wdListNumberStyleNone,
                    _ => Word.WdListNumberStyle.wdListNumberStyleArabic
                };

                if (!string.IsNullOrWhiteSpace(listDto.LevelText))
                {
                    lvl.NumberFormat = listDto.LevelText;
                }
                lvl.TrailingCharacter = Word.WdTrailingCharacter.wdTrailingSpace;
                if (idx > 1)
                {
                    lvl.ResetOnHigher = idx - 1;
                }
            }
            catch
            {
                // Ignore COM numbering setup failures
            }
            finally
            {
                WordDocumentService.ReleaseComObject(lvl);
                WordDocumentService.ReleaseComObject(levels);
            }
        }

        private static void ApplyListNumberingToRange(
            Word.Document doc,
            Word.Range range,
            ParagraphListDto listDto,
            Dictionary<string, Word.ListTemplate> cache)
        {
            Word.ListFormat? lf = null;
            try
            {
                lf = range.ListFormat;
                if (lf.ListType != Word.WdListType.wdListNoNumbering) return;

                var lt = GetOrCreateListTemplate(doc, listDto, cache);
                if (lt == null) return;

                lf.ApplyListTemplateWithLevel(
                    lt,
                    ContinuePreviousList: true,
                    ApplyTo: Word.WdListApplyTo.wdListApplyToWholeList,
                    DefaultListBehavior: Word.WdDefaultListBehavior.wdWord10ListBehavior,
                    ApplyLevel: Math.Max(1, Math.Min(9, listDto.Level + 1)));
            }
            catch
            {
                // Non-critical list formatting
            }
            finally
            {
                WordDocumentService.ReleaseComObject(lf);
            }
        }

        private static void RenderTable(
            Word.Document doc,
            TableDto tableDto,
            DocumentSettingsDto? settings,
            Dictionary<string, Word.ListTemplate> listTemplates,
            ref bool cursorOnEmptyParagraph)
        {
            Word.Range? targetRange = null;
            try
            {
                targetRange = PrepareParagraphTargetRange(doc, ref cursorOnEmptyParagraph);
                RenderTableAtRange(doc, targetRange, tableDto, settings, listTemplates);
                // Word always maintains a trailing paragraph after a table
                cursorOnEmptyParagraph = true;
            }
            finally
            {
                WordDocumentService.ReleaseComObject(targetRange);
            }
        }

        private static void RenderTableAtRange(
            Word.Document doc,
            Word.Range targetRange,
            TableDto tableDto,
            DocumentSettingsDto? settings,
            Dictionary<string, Word.ListTemplate> listTemplates)
        {
            if (tableDto.StructuredRows != null && tableDto.StructuredRows.Count > 0)
            {
                RenderStructuredTable(doc, targetRange, tableDto, settings, listTemplates);
                return;
            }

            // Legacy simple matrix table
            if (tableDto.Rows == null || tableDto.Rows.Count == 0) return;
            int numRows = tableDto.Rows.Count;
            int numCols = tableDto.Rows.Where(r => r != null).Select(r => r.Count).DefaultIfEmpty(0).Max();
            if (numCols <= 0) return;

            Word.Tables? tables = null;
            Word.Table? wordTable = null;
            Word.Borders? borders = null;
            try
            {
                tables = targetRange.Tables;
                wordTable = tables.Add(targetRange, numRows, numCols);
                borders = wordTable.Borders;
                borders.Enable = 1;

                bool styleHeaderRow = tableDto.HasHeaderRow ?? true;
                for (int rowIdx = 0; rowIdx < numRows; rowIdx++)
                {
                    var rowData = tableDto.Rows[rowIdx];
                    if (rowData == null) continue;

                    for (int colIdx = 0; colIdx < rowData.Count && colIdx < numCols; colIdx++)
                    {
                        Word.Cell? cell = null;
                        Word.Range? cellRange = null;
                        Word.Font? cellFont = null;
                        Word.Shading? shading = null;
                        try
                        {
                            cell = wordTable.Cell(rowIdx + 1, colIdx + 1);
                            cellRange = cell.Range;
                            cellRange.Text = rowData[colIdx] ?? string.Empty;

                            if (settings != null)
                            {
                                cellFont = cellRange.Font;
                                if (!string.IsNullOrWhiteSpace(settings.Font))
                                    cellFont.Name = settings.Font;
                                if (settings.FontSize > 0)
                                    cellFont.Size = settings.FontSize;
                            }

                            if (styleHeaderRow && rowIdx == 0)
                            {
                                cellRange.Bold = 1;
                                shading = cell.Shading;
                                shading.BackgroundPatternColor = Word.WdColor.wdColorGray15;
                            }
                        }
                        finally
                        {
                            WordDocumentService.ReleaseComObject(shading);
                            WordDocumentService.ReleaseComObject(cellFont);
                            WordDocumentService.ReleaseComObject(cellRange);
                            WordDocumentService.ReleaseComObject(cell);
                        }
                    }
                }
            }
            finally
            {
                WordDocumentService.ReleaseComObject(borders);
                WordDocumentService.ReleaseComObject(wordTable);
                WordDocumentService.ReleaseComObject(tables);
            }
        }

        private static void RenderStructuredTable(
            Word.Document doc,
            Word.Range targetRange,
            TableDto tableDto,
            DocumentSettingsDto? settings,
            Dictionary<string, Word.ListTemplate> listTemplates)
        {
            var rows = tableDto.StructuredRows!;
            int numRows = rows.Count;
            int numCols = Math.Max(
                tableDto.ColumnWidthsPt?.Count ?? 0,
                rows.Select(r => r.Cells.Sum(c => Math.Max(1, c.ColSpan))).DefaultIfEmpty(0).Max());

            if (numRows <= 0 || numCols <= 0) return;

            Word.Tables? tables = null;
            Word.Table? wordTable = null;
            Word.Borders? tableBorders = null;
            Word.Rows? tableRows = null;

            try
            {
                tables = targetRange.Tables;
                wordTable = tables.Add(targetRange, numRows, numCols);

                try
                {
                    tableRows = wordTable.Rows;
                    if (!string.IsNullOrWhiteSpace(tableDto.Alignment))
                    {
                        tableRows.Alignment = MapRowAlignment(tableDto.Alignment!);
                    }
                }
                catch { }

                if (tableDto.WidthPt.HasValue && tableDto.WidthPt.Value > 0)
                {
                    try
                    {
                        wordTable.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
                        wordTable.PreferredWidth = (float)tableDto.WidthPt.Value;
                    }
                    catch { }
                }

                // Apply table-level borders (or enable standard grid if none specified)
                tableBorders = wordTable.Borders;
                if (tableDto.Borders != null)
                {
                    ApplyBorders(tableBorders, tableDto.Borders);
                }
                else
                {
                    tableBorders.Enable = 1;
                }

                // Track vertical merges to execute bottom-to-top after populating cells
                var verticalMerges = new List<(int TopRow, int BottomRow, int Col)>();
                var occupied = new bool[numRows, numCols];

                for (int r = 0; r < numRows; r++)
                {
                    var rowDto = rows[r];

                    // Apply row height & header flag
                    Word.Row? wordRow = null;
                    try
                    {
                        wordRow = wordTable.Rows[r + 1];
                        if (rowDto.HeightPt.HasValue && rowDto.HeightPt.Value > 0)
                        {
                            wordRow.HeightRule = Word.WdRowHeightRule.wdRowHeightAtLeast;
                            wordRow.Height = (float)rowDto.HeightPt.Value;
                        }
                        if (rowDto.IsHeader == true)
                        {
                            wordRow.HeadingFormat = -1;
                        }
                    }
                    catch { }
                    finally
                    {
                        WordDocumentService.ReleaseComObject(wordRow);
                    }

                    // Place each cell in its grid coordinates
                    var placements = new List<(int StartCol, int ColSpan, int RowSpan, TableCellDto Cell)>();
                    int gridCol = 0;
                    foreach (var cellDto in rowDto.Cells)
                    {
                        while (gridCol < numCols && occupied[r, gridCol]) gridCol++;
                        if (gridCol >= numCols) break;

                        int colSpan = Math.Max(1, Math.Min(cellDto.ColSpan, numCols - gridCol));
                        int rowSpan = Math.Max(1, Math.Min(cellDto.RowSpan, numRows - r));

                        for (int rr = r; rr < r + rowSpan; rr++)
                        {
                            for (int cc = gridCol; cc < gridCol + colSpan; cc++)
                            {
                                occupied[rr, cc] = true;
                            }
                        }

                        placements.Add((gridCol, colSpan, rowSpan, cellDto));
                        if (rowSpan > 1)
                        {
                            verticalMerges.Add((r, r + rowSpan - 1, gridCol));
                        }
                        gridCol += colSpan;
                    }

                    // Execute horizontal merges right-to-left so earlier column indices remain valid
                    for (int pIdx = placements.Count - 1; pIdx >= 0; pIdx--)
                    {
                        var p = placements[pIdx];
                        if (p.ColSpan > 1)
                        {
                            Word.Cell? cStart = null;
                            Word.Cell? cEnd = null;
                            try
                            {
                                cStart = wordTable.Cell(r + 1, p.StartCol + 1);
                                cEnd = wordTable.Cell(r + 1, p.StartCol + p.ColSpan);
                                cStart.Merge(cEnd);
                            }
                            catch { }
                            finally
                            {
                                WordDocumentService.ReleaseComObject(cEnd);
                                WordDocumentService.ReleaseComObject(cStart);
                            }
                        }
                    }

                    // Populate each cell (visual cell index in row after horizontal merges)
                    for (int pIdx = 0; pIdx < placements.Count; pIdx++)
                    {
                        var p = placements[pIdx];
                        int visualCol = pIdx + 1;
                        Word.Cell? cell = null;
                        try
                        {
                            cell = wordTable.Cell(r + 1, visualCol);
                            PopulateTableCell(doc, cell, p.Cell, tableDto.ColumnWidthsPt, p.StartCol, p.ColSpan, settings, listTemplates);
                        }
                        catch { }
                        finally
                        {
                            WordDocumentService.ReleaseComObject(cell);
                        }
                    }
                }

                // Execute vertical merges bottom-to-top
                foreach (var vm in verticalMerges.OrderByDescending(v => v.TopRow))
                {
                    Word.Cell? topCell = null;
                    Word.Cell? bottomCell = null;
                    try
                    {
                        topCell = wordTable.Cell(vm.TopRow + 1, vm.Col + 1);
                        bottomCell = wordTable.Cell(vm.BottomRow + 1, vm.Col + 1);
                        topCell.Merge(bottomCell);
                    }
                    catch { }
                    finally
                    {
                        WordDocumentService.ReleaseComObject(bottomCell);
                        WordDocumentService.ReleaseComObject(topCell);
                    }
                }
            }
            finally
            {
                WordDocumentService.ReleaseComObject(tableRows);
                WordDocumentService.ReleaseComObject(tableBorders);
                WordDocumentService.ReleaseComObject(wordTable);
                WordDocumentService.ReleaseComObject(tables);
            }
        }

        private static void PopulateTableCell(
            Word.Document doc,
            Word.Cell cell,
            TableCellDto cellDto,
            List<double>? colWidthsPt,
            int startCol,
            int colSpan,
            DocumentSettingsDto? settings,
            Dictionary<string, Word.ListTemplate> listTemplates)
        {
            Word.Borders? cellBorders = null;
            Word.Shading? shading = null;

            try
            {
                // Width
                double? widthPt = cellDto.WidthPt;
                if (!widthPt.HasValue && colWidthsPt != null && startCol < colWidthsPt.Count)
                {
                    widthPt = colWidthsPt.Skip(startCol).Take(colSpan).Sum();
                }
                if (widthPt.HasValue && widthPt.Value > 0)
                {
                    try
                    {
                        cell.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
                        cell.PreferredWidth = (float)widthPt.Value;
                    }
                    catch { }
                }

                // Vertical alignment
                if (!string.IsNullOrWhiteSpace(cellDto.VerticalAlignment))
                {
                    try
                    {
                        cell.VerticalAlignment = cellDto.VerticalAlignment!.ToLowerInvariant() switch
                        {
                            "center" => Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter,
                            "bottom" => Word.WdCellVerticalAlignment.wdCellAlignVerticalBottom,
                            _ => Word.WdCellVerticalAlignment.wdCellAlignVerticalTop
                        };
                    }
                    catch { }
                }

                // Shading
                if (!string.IsNullOrWhiteSpace(cellDto.ShadingHex) && TryParseColorRgb(cellDto.ShadingHex!, out int rgb))
                {
                    try
                    {
                        shading = cell.Shading;
                        shading.BackgroundPatternColor = (Word.WdColor)rgb;
                    }
                    catch { }
                }

                // Per-cell borders
                if (cellDto.Borders != null)
                {
                    cellBorders = cell.Borders;
                    ApplyBorders(cellBorders, cellDto.Borders);
                }

                // Populate paragraphs inside cell
                if (cellDto.Paragraphs != null && cellDto.Paragraphs.Count > 0)
                {
                    for (int i = 0; i < cellDto.Paragraphs.Count; i++)
                    {
                        Word.Range? cellRange = null;
                        try
                        {
                            cellRange = cell.Range;
                            // Exclude the cell end marker (\r\a = last 2 chars)
                            int endPos = Math.Max(cellRange.Start, cellRange.End - 2);
                            if (i == 0)
                            {
                                cellRange.SetRange(cellRange.Start, cellRange.Start);
                            }
                            else
                            {
                                cellRange.SetRange(endPos, endPos);
                                cellRange.InsertParagraphAfter();
                                cellRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                            }

                            var paraToRender = cellDto.Paragraphs[i];
                            // Avoid double-wrapping ContentControl if cell itself has ContentControl
                            if (cellDto.ContentControl != null && paraToRender.ContentControl != null)
                            {
                                paraToRender = CloneWithoutContentControl(paraToRender);
                            }

                            PopulateParagraphRange(doc, cellRange, paraToRender, settings, listTemplates, out _);
                        }
                        finally
                        {
                            WordDocumentService.ReleaseComObject(cellRange);
                        }
                    }
                }

                // Cell-level ContentControl
                if (cellDto.ContentControl != null)
                {
                    Word.Range? ccRange = null;
                    try
                    {
                        ccRange = cell.Range;
                        if (ccRange.End - 2 > ccRange.Start)
                        {
                            ccRange.SetRange(ccRange.Start, ccRange.End - 2);
                        }
                        TryWrapInContentControl(doc, ccRange, cellDto.ContentControl);
                    }
                    finally
                    {
                        WordDocumentService.ReleaseComObject(ccRange);
                    }
                }
            }
            finally
            {
                WordDocumentService.ReleaseComObject(shading);
                WordDocumentService.ReleaseComObject(cellBorders);
            }
        }

        private static ParagraphDto CloneWithoutContentControl(ParagraphDto src) => new ParagraphDto
        {
            Style = src.Style,
            Text = src.Text,
            OutlineLevel = src.OutlineLevel,
            Alignment = src.Alignment,
            FirstLineIndentPt = src.FirstLineIndentPt,
            LeftIndentPt = src.LeftIndentPt,
            RightIndentPt = src.RightIndentPt,
            SpaceBeforePt = src.SpaceBeforePt,
            SpaceAfterPt = src.SpaceAfterPt,
            LineSpacingMultiple = src.LineSpacingMultiple,
            PageBreakBefore = src.PageBreakBefore,
            KeepWithNext = src.KeepWithNext,
            IsEmpty = src.IsEmpty,
            ListNumbering = src.ListNumbering,
            Runs = src.Runs
        };

        private static void ApplyBorders(Word.Borders borders, TableBordersDto dto)
        {
            ApplySingleBorder(borders, Word.WdBorderType.wdBorderTop, dto.Top);
            ApplySingleBorder(borders, Word.WdBorderType.wdBorderBottom, dto.Bottom);
            ApplySingleBorder(borders, Word.WdBorderType.wdBorderLeft, dto.Left);
            ApplySingleBorder(borders, Word.WdBorderType.wdBorderRight, dto.Right);
            ApplySingleBorder(borders, Word.WdBorderType.wdBorderHorizontal, dto.InsideH);
            ApplySingleBorder(borders, Word.WdBorderType.wdBorderVertical, dto.InsideV);
        }

        private static void ApplySingleBorder(Word.Borders borders, Word.WdBorderType borderType, BorderDto? dto)
        {
            if (dto == null) return;
            Word.Border? border = null;
            try
            {
                border = borders[borderType];
                var lineStyle = MapBorderLineStyle(dto.Style);
                border.LineStyle = lineStyle;
                if (lineStyle != Word.WdLineStyle.wdLineStyleNone)
                {
                    if (dto.SizePt.HasValue && dto.SizePt.Value > 0)
                    {
                        border.LineWidth = MapBorderLineWidth(dto.SizePt.Value);
                    }
                    if (!string.IsNullOrWhiteSpace(dto.ColorHex) && TryParseColorRgb(dto.ColorHex!, out int rgb))
                    {
                        border.Color = (Word.WdColor)rgb;
                    }
                }
            }
            catch
            {
                // Some borders (like InsideH/InsideV on 1-row/1-col tables) are not applicable
            }
            finally
            {
                WordDocumentService.ReleaseComObject(border);
            }
        }

        private static void RenderPageBreak(Word.Document doc, ref bool cursorOnEmptyParagraph)
        {
            Word.Range? range = null;
            try
            {
                range = PrepareParagraphTargetRange(doc, ref cursorOnEmptyParagraph);
                range.InsertBreak(Word.WdBreakType.wdPageBreak);
                cursorOnEmptyParagraph = true;
            }
            finally
            {
                WordDocumentService.ReleaseComObject(range);
            }
        }

        private static void RenderSectionBreak(
            Word.Document doc,
            SectionBreakDto? sectionBreak,
            DocumentSettingsDto? settings,
            Dictionary<string, Word.ListTemplate> listTemplates,
            ref bool cursorOnEmptyParagraph)
        {
            Word.Range? endRange = null;
            Word.Sections? sections = null;
            try
            {
                endRange = doc.Content;
                endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                var breakType = string.Equals(sectionBreak?.BreakType, "Continuous", StringComparison.OrdinalIgnoreCase)
                    ? Word.WdBreakType.wdSectionBreakContinuous
                    : Word.WdBreakType.wdSectionBreakNextPage;
                endRange.InsertBreak(breakType);

                sections = doc.Sections;
                int newSectionIdx = sections.Count;
                ConfigureSection(
                    doc,
                    newSectionIdx,
                    sectionBreak?.PageSetup,
                    sectionBreak?.HeadersFooters,
                    settings,
                    listTemplates,
                    isSubsequentSection: true);

                cursorOnEmptyParagraph = true;
            }
            finally
            {
                WordDocumentService.ReleaseComObject(sections);
                WordDocumentService.ReleaseComObject(endRange);
            }
        }

        private static void RenderTableOfContents(
            Word.Document doc,
            TableOfContentsDto tocDto,
            List<Word.TableOfContents> createdTocs,
            ref bool cursorOnEmptyParagraph)
        {
            Word.Range? targetRange = null;
            Word.TablesOfContents? tocs = null;
            try
            {
                targetRange = PrepareParagraphTargetRange(doc, ref cursorOnEmptyParagraph);
                tocs = doc.TablesOfContents;
                var toc = tocs.Add(
                    Range: targetRange,
                    UseHeadingStyles: true,
                    UpperHeadingLevel: Math.Max(1, tocDto.UpperHeadingLevel),
                    LowerHeadingLevel: Math.Max(tocDto.UpperHeadingLevel, tocDto.LowerHeadingLevel),
                    UseFields: false,
                    RightAlignPageNumbers: true,
                    IncludePageNumbers: true,
                    UseHyperlinks: tocDto.UseHyperlinks,
                    UseOutlineLevels: true);
                createdTocs.Add(toc);
                cursorOnEmptyParagraph = false;
            }
            catch
            {
                // Fallback to sample TOC lines if Word cannot create TOC field
                if (tocDto.SampleEntries != null)
                {
                    foreach (var line in tocDto.SampleEntries)
                    {
                        RenderParagraph(doc, new ParagraphDto { Style = "Normal", Text = line }, null, new Dictionary<string, Word.ListTemplate>(), ref cursorOnEmptyParagraph);
                    }
                }
            }
            finally
            {
                WordDocumentService.ReleaseComObject(tocs);
                WordDocumentService.ReleaseComObject(targetRange);
            }
        }

        private static Word.WdBuiltinStyle? MapBuiltinStyle(string styleName)
        {
            if (styleName.Equals("Normal", StringComparison.OrdinalIgnoreCase)
                || styleName.Equals("Обычный", StringComparison.OrdinalIgnoreCase))
                return Word.WdBuiltinStyle.wdStyleNormal;

            if (styleName.Equals("Heading1", StringComparison.OrdinalIgnoreCase)
                || styleName.Equals("Heading 1", StringComparison.OrdinalIgnoreCase)
                || styleName.Equals("Заголовок 1", StringComparison.OrdinalIgnoreCase))
                return Word.WdBuiltinStyle.wdStyleHeading1;

            if (styleName.Equals("Heading2", StringComparison.OrdinalIgnoreCase)
                || styleName.Equals("Heading 2", StringComparison.OrdinalIgnoreCase)
                || styleName.Equals("Заголовок 2", StringComparison.OrdinalIgnoreCase))
                return Word.WdBuiltinStyle.wdStyleHeading2;

            if (styleName.Equals("Heading3", StringComparison.OrdinalIgnoreCase)
                || styleName.Equals("Heading 3", StringComparison.OrdinalIgnoreCase)
                || styleName.Equals("Заголовок 3", StringComparison.OrdinalIgnoreCase))
                return Word.WdBuiltinStyle.wdStyleHeading3;

            return null;
        }

        private static Word.WdParagraphAlignment MapAlignment(string alignment) => alignment.ToLowerInvariant() switch
        {
            "center" => Word.WdParagraphAlignment.wdAlignParagraphCenter,
            "right" => Word.WdParagraphAlignment.wdAlignParagraphRight,
            "justify" or "both" => Word.WdParagraphAlignment.wdAlignParagraphJustify,
            _ => Word.WdParagraphAlignment.wdAlignParagraphLeft
        };

        private static Word.WdRowAlignment MapRowAlignment(string alignment) => alignment.ToLowerInvariant() switch
        {
            "center" => Word.WdRowAlignment.wdAlignRowCenter,
            "right" => Word.WdRowAlignment.wdAlignRowRight,
            _ => Word.WdRowAlignment.wdAlignRowLeft
        };

        private static Word.WdLineStyle MapBorderLineStyle(string style) => style.ToLowerInvariant() switch
        {
            "none" or "nil" => Word.WdLineStyle.wdLineStyleNone,
            "double" => Word.WdLineStyle.wdLineStyleDouble,
            "thinthicksmallgap" => Word.WdLineStyle.wdLineStyleThinThickSmallGap,
            "thickthinsmallgap" => Word.WdLineStyle.wdLineStyleThickThinSmallGap,
            "dashed" => Word.WdLineStyle.wdLineStyleDashSmallGap,
            "dotted" => Word.WdLineStyle.wdLineStyleDot,
            _ => Word.WdLineStyle.wdLineStyleSingle
        };

        private static Word.WdLineWidth MapBorderLineWidth(double pt)
        {
            if (pt <= 0.35) return Word.WdLineWidth.wdLineWidth025pt;
            if (pt <= 0.6) return Word.WdLineWidth.wdLineWidth050pt;
            if (pt <= 0.9) return Word.WdLineWidth.wdLineWidth075pt;
            if (pt <= 1.25) return Word.WdLineWidth.wdLineWidth100pt;
            if (pt <= 1.9) return Word.WdLineWidth.wdLineWidth150pt;
            if (pt <= 2.6) return Word.WdLineWidth.wdLineWidth225pt;
            if (pt <= 3.75) return Word.WdLineWidth.wdLineWidth300pt;
            if (pt <= 5.25) return Word.WdLineWidth.wdLineWidth450pt;
            return Word.WdLineWidth.wdLineWidth600pt;
        }

        private static bool TryParseColorRgb(string hex, out int bgrColor)
        {
            bgrColor = 0;
            var cleaned = hex.Trim().TrimStart('#');
            if (cleaned.Length != 6) return false;

            if (!int.TryParse(cleaned.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int r)
                || !int.TryParse(cleaned.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int g)
                || !int.TryParse(cleaned.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int b))
            {
                return false;
            }

            // Word WdColor uses 0x00BBGGRR (COLORREF)
            bgrColor = (b << 16) | (g << 8) | r;
            return true;
        }
    }
}
