using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using System.Xml.Linq;
using WordClient.Core.Models;
using WordClient.Core.Services;
using Xunit;
using static WordServer.Tests.TestConstants;

namespace WordServer.Tests
{
    public class OpenXmlTests : IClassFixture<CustomWebApplicationFactory>
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        private readonly HttpClient _client;

        public OpenXmlTests(CustomWebApplicationFactory factory)
        {
            _client = factory.CreateClient();
        }

        private static DocumentDto RoundTrip(DocumentDto input, Action<ZipArchive>? inspect = null)
        {
            var bytes = OpenXmlDocumentExporter.ExportToBytes(input);
            if (inspect != null)
            {
                using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
                inspect(package);
            }
            using var stream = new MemoryStream(bytes);
            return OpenXmlTemplateExtractor.ExtractDocumentFromStream(stream, "roundtrip.docx", input.Id);
        }

        private static XDocument ReadXml(ZipArchive package, string path = "word/document.xml")
        {
            var entry = package.GetEntry(path);
            Assert.NotNull(entry);
            using var stream = entry.Open();
            return XDocument.Load(stream);
        }

        [Fact]
        public void RoundTrip_MergesAcrossGridColumns_WithoutMovingOrDuplicatingCells()
        {
            static TableCellDto Cell(string text, int rows = 1, int columns = 1) => new()
            {
                RowSpan = rows, ColSpan = columns, Paragraphs = { new ParagraphDto { Text = text } }
            };
            var doc = new DocumentDto();
            doc.Content.Tables.Add(new TableDto
            {
                StructuredRows = new()
                {
                    new() { Cells = { Cell("Left"), Cell("Center", 2, 2), Cell("Right", 3) } },
                    new() { Cells = { Cell("Below") } },
                    new() { Cells = { Cell("Bottom", 1, 3) } }
                }
            });

            var result = RoundTrip(doc, package =>
            {
                var table = Assert.Single(ReadXml(package).Descendants(W + "tbl"));
                Assert.Equal(4, table.Descendants(W + "gridCol").Count());
                var rows = table.Elements(W + "tr").Select(r => r.Elements(W + "tc").ToArray()).ToArray();
                Assert.Equal(new[] { 3, 3, 2 }, rows.Select(r => r.Length));
                var origin = rows[0][1].Element(W + "tcPr")!;
                Assert.Equal("restart", (string?)origin.Element(W + "vMerge")?.Attribute(W + "val"));
                var continuation = rows[1][1].Element(W + "tcPr")!;
                Assert.Equal("2", (string?)continuation.Element(W + "gridSpan")?.Attribute(W + "val"));
                Assert.Empty(Assert.Single(continuation.Elements(W + "vMerge")).Attributes());
                Assert.Empty(Assert.Single(rows[1][1].Elements(W + "p")).Elements());
                Assert.Single(rows[2][1].Descendants(W + "vMerge"));
            });

            var rows = Assert.Single(result.Content.Tables).StructuredRows!;
            Assert.Equal(2, rows[0].Cells[1].RowSpan);
            Assert.Equal(2, rows[0].Cells[1].ColSpan);
            Assert.Equal("Center", Assert.Single(rows[0].Cells[1].Paragraphs).Text);
            Assert.Equal(3, rows[0].Cells[2].RowSpan);
            Assert.Equal("Below", Assert.Single(Assert.Single(rows[1].Cells).Paragraphs).Text);
            Assert.Equal(3, Assert.Single(rows[2].Cells).ColSpan);
        }

        [Fact]
        public void RoundTrip_NumberingSharesLevelsBetweenStylesAndParagraphs_AndKeepsListsSeparate()
        {
            var first = new ParagraphListDto { ListKey = "chapters", Level = 0, NumberFormat = "decimal", LevelText = "%1." };
            var second = new ParagraphListDto { ListKey = "chapters", Level = 1, NumberFormat = "lowerLetter", LevelText = "%1.%2)" };
            var bullet = new ParagraphListDto { ListKey = "num-48", Level = 0, NumberFormat = "bullet", LevelText = "–" };
            var doc = new DocumentDto();
            doc.Settings.Styles = new() { new() { Id = "Sub", Name = "Подраздел", ListNumbering = second } };
            doc.Content.Paragraphs.AddRange(new ParagraphDto[]
            {
                new() { Text = "A", ListNumbering = first },
                new() { Text = "B", Style = "Подраздел" },
                new() { Text = "C", ListNumbering = second },
                new() { Text = "D", ListNumbering = bullet }
            });
            var result = RoundTrip(doc, package =>
            {
                Assert.Contains(ReadXml(package, "[Content_Types].xml").Root!.Elements(),
                    e => (string?)e.Attribute("PartName") == "/word/numbering.xml"
                        && (string?)e.Attribute("ContentType") == "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml");
                Assert.Contains(ReadXml(package, "word/_rels/document.xml.rels").Root!.Elements(),
                    e => (string?)e.Attribute("Target") == "numbering.xml"
                        && (string?)e.Attribute("Type") == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering");
                var numbering = ReadXml(package, "word/numbering.xml");
                Assert.Equal(2, numbering.Descendants(W + "num").Count());
                var levels = numbering.Descendants(W + "lvl").ToArray();
                Assert.Equal(3, levels.Length);
                Assert.Equal("Sub", (string?)Assert.Single(levels.Where(l => (int?)l.Attribute(W + "ilvl") == 1))
                    .Element(W + "pStyle")?.Attribute(W + "val"));
                var references = ReadXml(package).Descendants(W + "numPr").ToArray();
                Assert.Equal(new[] { "0", "1", "0" }, references.Select(n => (string?)n.Element(W + "ilvl")?.Attribute(W + "val")));
                var styleRef = Assert.Single(ReadXml(package, "word/styles.xml").Descendants(W + "numPr"));
                Assert.True(XNode.DeepEquals(references[1], styleRef));
                Assert.True(XNode.DeepEquals(references[0].Element(W + "numId"), references[1].Element(W + "numId")));
            });

            var expected = new[] { first, second, second, bullet };
            Assert.Equal(JsonSerializer.Serialize(expected), JsonSerializer.Serialize(result.Content.Paragraphs.Select(p => p.ListNumbering)));
            var style = Assert.Single(result.Settings.Styles!, s => s.Id == "Sub");
            Assert.Equal(JsonSerializer.Serialize(second), JsonSerializer.Serialize(style.ListNumbering));
        }

        [Fact]
        public void RoundTrip_StyleInheritanceHangingIndentsAndExplicitRunResets()
        {
            var child = new StyleDefinitionDto
            {
                Id = "Heading1", Name = "Heading 1", BasedOn = "Базовый стиль", OutlineLevel = 1,
                FontName = "Arial", FontSize = 13.5, Bold = true, Italic = true, Underline = true, AllCaps = true,
                ColorHex = "A12B3C", Alignment = "Justify", FirstLineIndentPt = -18, LeftIndentPt = 36, RightIndentPt = 9,
                SpaceBeforePt = 6, SpaceAfterPt = 12, LineSpacingMultiple = 1.5,
                PageBreakBefore = true, KeepWithNext = true, KeepLinesTogether = true
            };
            var doc = new DocumentDto();
            doc.Settings.Styles = new() { child, new() { Id = "Base", Name = "Базовый стиль", FontSize = 11 } };
            doc.Content.Paragraphs.Add(new ParagraphDto
            {
                Style = child.Name, FirstLineIndentPt = -18, KeepWithNext = false,
                Runs = new() { new() { Text = "Текст", Bold = false, Italic = false, LetterSpacingPt = 1.25 } }
            });
            var result = RoundTrip(doc, package =>
            {
                var style = Assert.Single(ReadXml(package, "word/styles.xml").Descendants(W + "style"),
                    s => (string?)s.Attribute(W + "styleId") == "Heading1");
                Assert.Equal("Base", (string?)style.Element(W + "basedOn")?.Attribute(W + "val"));
                var p = Assert.Single(ReadXml(package).Descendants(W + "p"));
                foreach (var element in new[] { p, style })
                {
                    var ind = Assert.Single(element.Descendants(W + "ind"));
                    Assert.Null(ind.Attribute(W + "firstLine"));
                    Assert.Equal("360", (string?)ind.Attribute(W + "hanging"));
                }
                var rPr = Assert.Single(p.Descendants(W + "rPr"));
                Assert.Equal("0", (string?)rPr.Element(W + "b")?.Attribute(W + "val"));
                Assert.Equal("0", (string?)rPr.Element(W + "i")?.Attribute(W + "val"));
                Assert.Equal("25", (string?)rPr.Element(W + "spacing")?.Attribute(W + "val"));
            });
            var restored = Assert.Single(result.Settings.Styles!, s => s.Id == child.Id);
            Assert.Equal(JsonSerializer.Serialize(child), JsonSerializer.Serialize(restored));
            Assert.Contains(result.Settings.Styles!, s => s.Name == child.BasedOn);
            var paragraph = Assert.Single(result.Content.Paragraphs);
            Assert.Equal(-18, paragraph.FirstLineIndentPt);
            Assert.False(paragraph.KeepWithNext);
            Assert.Equal(1.5, paragraph.LineSpacingMultiple);
            var run = Assert.Single(paragraph.Runs!);
            Assert.False(run.Bold);
            Assert.False(run.Italic);
            Assert.Equal(1.25, run.LetterSpacingPt);
        }

        [Fact]
        public void RoundTrip_MathIsStructuredAndTakesPriorityOverCachedText()
        {
            const string latex = @"\frac{x_i^2+\sqrt{a_{n+1}}}{\sqrt[3]{y^3}}";
            var doc = new DocumentDto();
            doc.Content.Paragraphs.Add(new ParagraphDto
            {
                Runs = new()
                {
                    new() { Text = "cached", MathLatex = latex, MathDisplay = true },
                    new() { MathLatex = @"\max\left(\sin(x),\cos{y},\log_{2}{z}\right)" },
                    new() { MathLatex = @"\sum_{i=1}^{n} x_i+\int_0^1 t^2+\prod^{m}_{j=1} y_j" },
                    new() { MathLatex = @"\begin{pmatrix}a & b \\ \frac{1}{2} & \sqrt{x}\end{pmatrix}" }
                }
            });
            var result = RoundTrip(doc, package =>
            {
                var xml = ReadXml(package);
                var equations = xml.Descendants(M + "oMath").ToArray();
                Assert.Equal(4, equations.Length);
                Assert.DoesNotContain("cached", xml.Root!.Value);
                Assert.DoesNotContain(@"\frac", xml.Root.Value);
                var fraction = Assert.Single(equations[0].Elements(M + "f"));
                var numerator = fraction.Element(M + "num")!;
                Assert.Single(numerator.Elements(M + "sSubSup"));
                Assert.Single(numerator.Element(M + "rad")!.Descendants(M + "sSub"));
                var root = fraction.Element(M + "den")!.Element(M + "rad")!;
                Assert.Equal("3", root.Element(M + "deg")?.Value);
                Assert.Single(root.Descendants(M + "sSup"));
                var outer = Assert.Single(equations[1].Elements(M + "func"));
                Assert.Equal("max", outer.Element(M + "fName")?.Value);
                var args = Assert.Single(outer.Element(M + "e")!.Elements(M + "d"));
                var functions = args.Descendants(M + "func").ToArray();
                Assert.Equal(3, functions.Length);
                Assert.Equal("x", functions[0].Element(M + "e")?.Element(M + "d")?.Value);
                var nary = equations[2].Elements(M + "nary").ToArray();
                Assert.Equal(new[] { "∑", "∫", "∏" },
                    nary.Select(n => (string?)n.Element(M + "naryPr")?.Element(M + "chr")?.Attribute(M + "val")));
                Assert.Equal("j=1", nary[2].Element(M + "sub")?.Value);
                Assert.Equal("m", nary[2].Element(M + "sup")?.Value);
                var matrix = Assert.Single(equations[3].Descendants(M + "m"));
                Assert.Equal(2, matrix.Elements(M + "mr").Count());
                Assert.All(matrix.Elements(M + "mr"), row => Assert.Equal(2, row.Elements(M + "e").Count()));
            });
            var runs = Assert.Single(result.Content.Paragraphs).Runs!;
            Assert.True(runs[0].MathDisplay);
            Assert.Equal(@"\frac{x_{i}^{2}+\sqrt{a_{n+1}}}{\sqrt[3]{y^{3}}}", runs[0].MathLatex);
            Assert.Contains(@"\log_{2}", runs[1].MathLatex);
            Assert.Contains(@"\sum_{i=1}^{n} x_{i}", runs[2].MathLatex);
            Assert.Equal(doc.Content.Paragraphs[0].Runs![3].MathLatex, runs[3].MathLatex);
        }

        [Fact]
        public void RoundTrip_DeduplicatesMediaAcrossParts_SkipsCorruptImages_AndKeepsGostPreferences()
        {
            const string png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aN90AAAAASUVORK5CYII=";
            static TextRunDto Logo(string data, double width) => new()
            {
                Image = new EmbeddedImageDto { Base64Data = data, ContentType = "image/png", WidthPt = width }
            };
            var doc = new DocumentDto();
            doc.Content.Paragraphs.Add(new ParagraphDto
            {
                Runs = new()
                {
                    Logo(png, 25), new() { Text = "kept", Image = new() { Base64Data = "broken!" } }, Logo("\n" + png, 50)
                }
            });
            doc.Settings.HeadersFooters = new HeadersFootersDto
            {
                Header = new() { Blocks = { new() { Paragraph = new() { Runs = new() { Logo(png, 75) } } } } }
            };
            doc.Settings.StructureConfig = new TemplateStructureConfigDto
            {
                Partitions = { new() { Name = "Предисловие", IsRequired = true } },
                PictureNumberingMode = 0, TableNumberingMode = 1, FormulaNumberingMode = 2
            };
            var result = RoundTrip(doc, package =>
            {
                var media = Assert.Single(package.Entries.Where(e => e.FullName.StartsWith("word/media/", StringComparison.Ordinal)));
                foreach (var part in new[] { "document", "header1" })
                {
                    var rels = ReadXml(package, $"word/_rels/{part}.xml.rels");
                    var imageRel = Assert.Single(rels.Root!.Elements(), e => ((string?)e.Attribute("Type"))!.EndsWith("/image", StringComparison.Ordinal));
                    Assert.Equal(media.FullName, "word/" + (string?)imageRel.Attribute("Target"));
                }
                Assert.Equal(2, ReadXml(package).Descendants(W + "drawing").Count());
                using var configStream = package.GetEntry("word/udata/data.json")!.Open();
                using var config = JsonDocument.Parse(configStream);
                Assert.Equal("Предисловие", config.RootElement.GetProperty("Structure").GetProperty("Partitions")[0].GetProperty("Name").GetString());
                Assert.Equal(2, config.RootElement.GetProperty("DefaultPreferences").GetProperty("FormulaNumberingMode").GetInt32());
            });
            var paragraph = Assert.Single(result.Content.Paragraphs);
            Assert.Equal("kept", paragraph.Text);
            var images = paragraph.Runs!.Where(r => r.Image != null).Select(r => r.Image!).ToArray();
            Assert.Equal(new double?[] { 25, 50 }, images.Select(i => i.WidthPt));
            Assert.All(images, img => Assert.Equal(png, img.Base64Data));
            var header = Assert.Single(result.Settings.HeadersFooters!.Header!.Blocks);
            Assert.Equal(75, Assert.Single(header.Paragraph!.Runs!).Image?.WidthPt);
            Assert.Equal(JsonSerializer.Serialize(doc.Settings.StructureConfig), JsonSerializer.Serialize(result.Settings.StructureConfig));

            doc.Settings.StructureConfig = new TemplateStructureConfigDto { FormulaNumberingMode = 0 };
            Assert.Equal(0, RoundTrip(doc).Settings.StructureConfig?.FormulaNumberingMode);
        }

        [Theory]
        [InlineData("emf", "image/x-emf", "../media/")]
        [InlineData("wmf", "image/x-wmf", "/word/tmp/../media/")]
        [InlineData("tif", "image/tiff", "../../word/./media/")]
        [InlineData("tiff", "image/tiff", @"..\media\")]
        public void RoundTrip_ResolvesRelativeImageTargetsAndPreservesContentType(string extension, string mime, string target)
        {
            var flatOpc = $$"""
                <pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
                  <pkg:part pkg:name="/word/document.xml"><pkg:xmlData>
                    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                      <w:body><w:p><w:r><w:drawing><a:blip r:embed="img"/></w:drawing></w:r></w:p></w:body>
                    </w:document>
                  </pkg:xmlData></pkg:part>
                  <pkg:part pkg:name="/word/_rels/document.xml.rels"><pkg:xmlData>
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="img" Target="{{target}}image1.{{extension}}"/>
                    </Relationships>
                  </pkg:xmlData></pkg:part>
                  <pkg:part pkg:name="/word/media/image1.{{extension}}"><pkg:binaryData>AQID</pkg:binaryData></pkg:part>
                </pkg:package>
                """;
            var doc = OpenXmlTemplateExtractor.ExtractDocumentFromFlatOpcXml(flatOpc);
            Assert.Equal(mime, Assert.Single(Assert.Single(doc.Content.Paragraphs).Runs!).Image?.ContentType);
            var result = RoundTrip(doc, package =>
                Assert.Contains(ReadXml(package, "[Content_Types].xml").Root!.Elements(), e => (string?)e.Attribute("ContentType") == mime));
            var image = Assert.Single(Assert.Single(result.Content.Paragraphs).Runs!).Image;
            Assert.Equal(mime, image?.ContentType);
            Assert.Equal("AQID", image?.Base64Data);
        }

        [Fact]
        public void RoundTrip_RealGostDotx_JsonDocxJson_PreservesCompleteDocument()
        {
            var path = Path.Combine(AppContext.BaseDirectory, "TestData", "new_GOST_stend.dotx");
            var source = OpenXmlTemplateExtractor.ExtractDocumentFromFile(path, "gost");
            var json = JsonSerializer.Serialize(source);
            var dto = JsonSerializer.Deserialize<DocumentDto>(json)!;
            var result = RoundTrip(dto, package =>
            {
                Assert.Equal(8, ReadXml(package).Descendants(W + "sdt").Count());
                Assert.Single(ReadXml(package, "word/header1.xml").Descendants(W + "sdt"));
            });

            Assert.Equal(8, Assert.Single(result.Content.Blocks!, b => b.Type == "toc").Toc!.SampleEntries!.Count);
            Assert.Equal("3.%1", Assert.Single(result.Settings.Styles!, s => s.Name == "К Список терминов").ListNumbering?.LevelText);
            var heading = Assert.Single(result.Settings.Styles!, s => s.Name == "К Заголовок 1");
            Assert.Equal("num-48", heading.ListNumbering?.ListKey);
            Assert.Equal(35.45, heading.LeftIndentPt);
            var bibliography = Assert.Single(result.Settings.Styles!, s => s.Name == "К Список литературы");
            Assert.Equal(-35.45, bibliography.FirstLineIndentPt);
            Assert.Equal(42.55, bibliography.LeftIndentPt);
            Assert.Equal(5, result.Settings.StructureConfig!.Partitions.Count);
            // TemplateSource records the current input filename, not document formatting.
            Assert.Equal("roundtrip.docx", result.Metadata.TemplateSource);
            result.Metadata.TemplateSource = source.Metadata.TemplateSource;
            Assert.Equal(json, JsonSerializer.Serialize(result));
        }

        [Fact]
        public void OpenXmlTemplateExtractor_ParsesRealGostDotx_PreservesFullStructure()
        {
            var dotxPath = Path.Combine(AppContext.BaseDirectory, "TestData", "new_GOST_stend.dotx");
            Assert.True(File.Exists(dotxPath), $"Expected sample GOST template at '{dotxPath}'");

            var doc = OpenXmlTemplateExtractor.ExtractDocumentFromFile(dotxPath);

            Assert.Equal("Шаблон КНД 'new_GOST_stend'.", doc.Title);
            Assert.Equal("new_GOST_stend.dotx", doc.Metadata.TemplateSource);
            Assert.True(doc.Content.SuppressAutoTitle);
            Assert.NotNull(doc.Content.Blocks);
            Assert.True(doc.Content.Blocks!.Count > 30);

            // 1. First block is Table1 (title header with ColSpan=3, embedded logo, ContentControl 'НД')
            Assert.Equal("table", doc.Content.Blocks[0].Type);
            var table1 = doc.Content.Blocks[0].Table!;
            Assert.NotNull(table1.StructuredRows);
            Assert.Equal(2, table1.StructuredRows!.Count);
            Assert.Equal(3, table1.StructuredRows[0].Cells[0].ColSpan);
            Assert.Equal(2, table1.StructuredRows[0].Cells[0].Paragraphs.Count);
            Assert.Contains("Акционерное общество", table1.StructuredRows[0].Cells[0].Paragraphs[0].Text);
            Assert.Contains("Кодекс", table1.StructuredRows[0].Cells[0].Paragraphs[1].Text);

            // Embedded logo image in Row 2, Col 1
            var logoImg = table1.StructuredRows[1].Cells[0].Paragraphs
                .SelectMany(p => p.Runs ?? new List<TextRunDto>())
                .Select(r => r.Image)
                .FirstOrDefault(i => i != null);
            Assert.NotNull(logoImg);
            Assert.False(string.IsNullOrWhiteSpace(logoImg!.Base64Data));
            Assert.True(logoImg.WidthPt > 50);

            // Content control in Row 2, Col 3
            Assert.Equal("НД", table1.StructuredRows[1].Cells[2].ContentControl?.Tag);

            // 2. Title page Content Controls
            Assert.Contains(doc.Content.Blocks, b => b.Paragraph?.ContentControl?.Alias == "групповой заголовок");
            Assert.Contains(doc.Content.Blocks, b => b.Paragraph?.ContentControl?.Alias == "заголовок НД");
            Assert.Contains(doc.Content.Blocks, b => b.Paragraph?.ContentControl?.Alias == "подзаголовок");

            // 3. PageSetup & SectionBreak with GOST margins
            Assert.NotNull(doc.Settings.PageSetup);
            Assert.True(doc.Settings.PageSetup!.DifferentFirstPage);
            Assert.Equal("upperRoman", doc.Settings.PageSetup.PageNumberFormat);
            Assert.InRange(doc.Settings.PageSetup.WidthPt!.Value, 590, 600);

            var sectionBreak = doc.Content.Blocks.FirstOrDefault(b => b.Type == "sectionBreak")?.SectionBreak;
            Assert.NotNull(sectionBreak);
            Assert.NotNull(sectionBreak!.PageSetup);
            Assert.InRange(sectionBreak.PageSetup!.MarginLeftPt!.Value, 68, 73); // ~25mm = 70.9pt
            Assert.InRange(sectionBreak.PageSetup.MarginRightPt!.Value, 40, 45); // ~15mm = 42.55pt

            // 4. Headers & Footers
            Assert.NotNull(doc.Settings.HeadersFooters);
            Assert.NotNull(doc.Settings.HeadersFooters!.Header);
            Assert.Contains(doc.Settings.HeadersFooters.Header!.Blocks, b => b.Type == "table");
            Assert.True(doc.Settings.HeadersFooters.Footer?.ShowPageNumber);
            Assert.NotNull(doc.Settings.HeadersFooters.FirstPageFooter);
            Assert.Contains(doc.Settings.HeadersFooters.FirstPageFooter!.Blocks,
                b => b.Paragraph?.Text.Contains("Санкт-Петербург") == true);

            // 5. TOC, explicit PageBreak, Table 2 with thick-thin border & 4 ContentControls
            var tocBlock = doc.Content.Blocks.FirstOrDefault(b => b.Type == "toc")?.Toc;
            Assert.NotNull(tocBlock);
            Assert.Equal(1, tocBlock!.UpperHeadingLevel);
            Assert.Equal(3, tocBlock.LowerHeadingLevel);

            Assert.Contains(doc.Content.Blocks, b => b.Type == "pageBreak");
            Assert.True(doc.Content.Tables.Count >= 2);
            var table2 = doc.Content.Tables[1];
            Assert.Equal("thinThickSmallGap", table2.Borders?.Top?.Style);
            Assert.Equal(4, table2.StructuredRows!.Count);
            Assert.Equal("наименование на английском", table2.StructuredRows[3].Cells[0].ContentControl?.Alias);

            // 6. Custom GOST styles & structure config (word/udata/data.json)
            Assert.NotNull(doc.Settings.Styles);
            var h1Style = doc.Settings.Styles!.FirstOrDefault(s => s.Name == "К Заголовок 1");
            Assert.NotNull(h1Style);
            Assert.Equal(1, h1Style!.OutlineLevel);
            Assert.True(h1Style.Bold);
            Assert.Equal("decimal", h1Style.ListNumbering?.NumberFormat);

            var bodyStyle = doc.Settings.Styles!.FirstOrDefault(s => s.Name == "К Основной текст");
            Assert.NotNull(bodyStyle);
            Assert.Equal("Justify", bodyStyle!.Alignment);
            Assert.Equal(1.5, bodyStyle.LineSpacingMultiple);

            Assert.NotNull(doc.Settings.StructureConfig);
            Assert.Equal(5, doc.Settings.StructureConfig!.Partitions.Count);
            Assert.Contains(doc.Settings.StructureConfig.Partitions, p => p.Name == "Предисловие" && p.IsRequired);
        }

        [Fact]
        public void OpenXmlTemplateExtractor_FlatOpcXml_PreservesBodyImagesHeaderImagesAndSimplePageFooter()
        {
            // Minimal valid 1x1 PNG (base64)
            const string png1x1Base64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aN90AAAAASUVORK5CYII=";

            string flatOpcXml = $@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<pkg:package xmlns:pkg=""http://schemas.microsoft.com/office/2006/xmlPackage"">
  <pkg:part pkg:name=""/word/document.xml"" pkg:contentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"">
    <pkg:xmlData>
      <w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main""
                  xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships""
                  xmlns:wp=""http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing""
                  xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main""
                  xmlns:pic=""http://schemas.openxmlformats.org/drawingml/2006/picture"">
        <w:body>
          <w:p>
            <w:r>
              <w:drawing>
                <wp:inline>
                  <wp:extent cx=""2540000"" cy=""1270000""/>
                  <wp:docPr id=""1"" name=""Diagram1.png""/>
                  <a:graphic><a:graphicData><pic:pic>
                    <pic:nvPicPr><pic:cNvPr id=""1"" name=""Diagram1.png""/></pic:nvPicPr>
                    <pic:blipFill><a:blip r:embed=""rIdImg1""/></pic:blipFill>
                  </pic:pic></a:graphicData></a:graphic>
                </wp:inline>
              </w:drawing>
            </w:r>
          </w:p>
          <w:p><w:r><w:t>Рисунок 1 — Блок-схема</w:t></w:r></w:p>
          <w:sectPr>
            <w:headerReference w:type=""default"" r:id=""rIdHdr1""/>
            <w:footerReference w:type=""default"" r:id=""rIdFtr1""/>
          </w:sectPr>
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name=""/word/_rels/document.xml.rels"" pkg:contentType=""application/vnd.openxmlformats-package.relationships+xml"">
    <pkg:xmlData>
      <Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
        <Relationship Id=""rIdImg1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"" Target=""media/image1.png""/>
        <Relationship Id=""rIdHdr1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"" Target=""header1.xml""/>
        <Relationship Id=""rIdFtr1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"" Target=""footer1.xml""/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name=""/word/header1.xml"" pkg:contentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"">
    <pkg:xmlData>
      <w:hdr xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main""
             xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships""
             xmlns:wp=""http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing""
             xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main""
             xmlns:pic=""http://schemas.openxmlformats.org/drawingml/2006/picture"">
        <w:p>
          <w:r>
            <w:drawing>
              <wp:inline>
                <wp:extent cx=""1270000"" cy=""635000""/>
                <a:graphic><a:graphicData><pic:pic>
                  <pic:nvPicPr><pic:cNvPr id=""2"" name=""HeaderLogo.png""/></pic:nvPicPr>
                  <pic:blipFill><a:blip r:embed=""rIdHdrLogo""/></pic:blipFill>
                </pic:pic></a:graphicData></a:graphic>
              </wp:inline>
            </w:drawing>
          </w:r>
          <w:r><w:t>Верхний колонтитул</w:t></w:r>
        </w:p>
      </w:hdr>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name=""/word/_rels/header1.xml.rels"" pkg:contentType=""application/vnd.openxmlformats-package.relationships+xml"">
    <pkg:xmlData>
      <Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
        <Relationship Id=""rIdHdrLogo"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"" Target=""media/logo.png""/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name=""/word/footer1.xml"" pkg:contentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"">
    <pkg:xmlData>
      <w:ftr xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
        <w:p>
          <w:pPr><w:jc w:val=""center""/></w:pPr>
          <w:fldSimple w:instr="" PAGE ""><w:r><w:t>1</w:t></w:r></w:fldSimple>
        </w:p>
      </w:ftr>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name=""/word/media/image1.png"" pkg:contentType=""image/png"">
    <pkg:binaryData>{png1x1Base64}</pkg:binaryData>
  </pkg:part>
  <pkg:part pkg:name=""/word/media/logo.png"" pkg:contentType=""image/png"">
    <pkg:binaryData>{png1x1Base64}</pkg:binaryData>
  </pkg:part>
</pkg:package>";

            var doc = OpenXmlTemplateExtractor.ExtractDocumentFromFlatOpcXml(flatOpcXml, "Lab1.docx");

            Assert.NotNull(doc.Content.Blocks);
            Assert.Equal(2, doc.Content.Blocks!.Count);

            // Body image preserved with base64, content type, and dimensions
            var bodyImg = doc.Content.Blocks[0].Paragraph?.Runs?.Select(r => r.Image).FirstOrDefault(i => i != null);
            Assert.NotNull(bodyImg);
            Assert.Equal("Diagram1.png", bodyImg!.Name);
            Assert.Equal("image/png", bodyImg.ContentType);
            Assert.Equal(png1x1Base64, bodyImg.Base64Data);
            Assert.Equal(200, bodyImg.WidthPt);

            // Header image resolved via word/_rels/header1.xml.rels
            Assert.NotNull(doc.Settings.HeadersFooters?.Header);
            var hdrImg = doc.Settings.HeadersFooters!.Header!.Blocks
                .SelectMany(b => b.Paragraph?.Runs ?? new List<TextRunDto>())
                .Select(r => r.Image)
                .FirstOrDefault(i => i != null);
            Assert.NotNull(hdrImg);
            Assert.Equal("HeaderLogo.png", hdrImg!.Name);
            Assert.Equal(png1x1Base64, hdrImg.Base64Data);

            // Footer PAGE simple field detected cleanly
            Assert.NotNull(doc.Settings.HeadersFooters.Footer);
            Assert.True(doc.Settings.HeadersFooters.Footer!.ShowPageNumber);
            Assert.Equal("Center", doc.Settings.HeadersFooters.Footer.PageNumberAlignment);
        }

        [Fact]
        public void OpenXmlTemplateExtractor_ExtractsOmmlMathFormulas_ToLatexAndRoundTrips()
        {
            // Real OMML <m:oMathPara> representing max(log_{|num/10|+2}((1-num)/sin(x+num)), |cos(ln(x))/num|)
            const string flatOpcWithMath = @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<pkg:package xmlns:pkg=""http://schemas.microsoft.com/office/2006/xmlPackage"">
  <pkg:part pkg:name=""/word/document.xml"" pkg:contentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"">
    <pkg:xmlData>
      <w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main""
                  xmlns:m=""http://schemas.openxmlformats.org/officeDocument/2006/math"">
        <w:body>
          <w:p><w:r><w:t>Расчётное выражение:</w:t></w:r></w:p>
          <w:p>
            <m:oMathPara>
              <m:oMath>
                <m:func>
                  <m:fName><m:r><m:t>max</m:t></m:r></m:fName>
                  <m:e>
                    <m:d>
                      <m:dPr><m:begChr m:val=""(""/><m:endChr m:val="")""/></m:dPr>
                      <m:e>
                        <m:sSub>
                          <m:e><m:r><m:t>𝑙𝑜𝑔</m:t></m:r></m:e>
                          <m:sub>
                            <m:d>
                              <m:dPr><m:begChr m:val=""|""/><m:endChr m:val=""|""/></m:dPr>
                              <m:e>
                                <m:f>
                                  <m:num><m:r><m:t>𝑛𝑢𝑚</m:t></m:r></m:num>
                                  <m:den><m:r><m:t>10</m:t></m:r></m:den>
                                </m:f>
                              </m:e>
                            </m:d>
                            <m:r><m:t>+2</m:t></m:r>
                          </m:sub>
                        </m:sSub>
                        <m:f>
                          <m:num><m:r><m:t>1−𝑛𝑢𝑚</m:t></m:r></m:num>
                          <m:den><m:func><m:fName><m:r><m:t>sin</m:t></m:r></m:fName><m:e><m:d><m:e><m:r><m:t>𝑥+𝑛𝑢𝑚</m:t></m:r></m:e></m:d></m:e></m:func></m:den>
                        </m:f>
                      </m:e>
                      <m:e>
                        <m:d>
                          <m:dPr><m:begChr m:val=""|""/><m:endChr m:val=""|""/></m:dPr>
                          <m:e>
                            <m:f>
                              <m:num><m:func><m:fName><m:r><m:t>cos</m:t></m:r></m:fName><m:e><m:d><m:e><m:r><m:t>ln(𝑥)</m:t></m:r></m:e></m:d></m:e></m:func></m:num>
                              <m:den><m:r><m:t>𝑛𝑢𝑚</m:t></m:r></m:den>
                            </m:f>
                          </m:e>
                        </m:d>
                      </m:e>
                    </m:d>
                  </m:e>
                </m:func>
              </m:oMath>
            </m:oMathPara>
          </w:p>
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>";

            var doc = OpenXmlTemplateExtractor.ExtractDocumentFromFlatOpcXml(flatOpcWithMath, "MathLab.docx");
            Assert.NotNull(doc.Content.Blocks);
            Assert.Equal(2, doc.Content.Blocks!.Count);

            var mathRun = doc.Content.Blocks[1].Paragraph?.Runs?.FirstOrDefault(r => !string.IsNullOrWhiteSpace(r.MathLatex));
            Assert.NotNull(mathRun);
            Assert.True(mathRun!.MathDisplay);
            Assert.Contains("\\max", mathRun.MathLatex);
            Assert.Contains("\\log", mathRun.MathLatex);
            Assert.Contains("\\frac{num}{10}", mathRun.MathLatex);
            Assert.Contains("\\sin", mathRun.MathLatex);
            Assert.Contains("\\cos", mathRun.MathLatex);
            Assert.DoesNotContain("𝑛", mathRun.MathLatex); // Unicode math italic normalized to ASCII

            // Round-trip through OpenXmlDocumentExporter -> ExtractDocumentFromStream
            var docxBytes = OpenXmlDocumentExporter.ExportToBytes(doc);
            using var ms = new MemoryStream(docxBytes);
            var roundTripped = OpenXmlTemplateExtractor.ExtractDocumentFromStream(ms, "MathLab.docx");
            var rtMathRun = roundTripped.Content.Blocks!
                .SelectMany(b => b.Paragraph?.Runs ?? new List<TextRunDto>())
                .FirstOrDefault(r => !string.IsNullOrWhiteSpace(r.MathLatex));
            Assert.NotNull(rtMathRun);
            Assert.True(rtMathRun!.MathDisplay);
        }

        [Fact]
        public async Task ExportTemplateDocx_RoundTripsImagesTablesAndHeadersFooters_ViaOpenXml()
        {
            var req = new HttpRequestMessage(HttpMethod.Get, "/api/templates/tpl-gost-stend/export-docx");
            req.Headers.Add("X-API-Key", ValidApiKey);
            var resp = await _client.SendAsync(req);

            Assert.Equal(HttpStatusCode.OK, resp.StatusCode);
            Assert.Equal("application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                resp.Content.Headers.ContentType?.MediaType);

            var bytes = await resp.Content.ReadAsByteArrayAsync();
            Assert.True(bytes.Length > 5_000, $"Expected non-trivial .docx payload, got {bytes.Length} bytes");

            // Round-trip exported .docx back through OpenXmlTemplateExtractor (no MS Word required!)
            using var ms = new MemoryStream(bytes);
            var roundTripped = OpenXmlTemplateExtractor.ExtractDocumentFromStream(ms, "tpl-gost-stend.docx");

            Assert.NotNull(roundTripped.Content.Blocks);
            Assert.True(roundTripped.Content.Blocks!.Count > 20);
            Assert.True(roundTripped.Content.Tables.Count >= 2);
            Assert.NotNull(roundTripped.Settings.HeadersFooters?.FirstPageFooter);
            Assert.NotNull(roundTripped.Settings.HeadersFooters?.Header);

            // Verify embedded logo image survived JSON -> .docx -> JSON round-trip
            var logo = roundTripped.Content.Blocks
                .Where(b => b.Type == "table" && b.Table?.StructuredRows != null)
                .SelectMany(b => b.Table!.StructuredRows!)
                .SelectMany(r => r.Cells)
                .SelectMany(c => c.Paragraphs)
                .SelectMany(p => p.Runs ?? new List<TextRunDto>())
                .Select(r => r.Image)
                .FirstOrDefault(i => i != null && !string.IsNullOrWhiteSpace(i.Base64Data));
            Assert.NotNull(logo);
        }

        [Fact]
        public async Task OpenXmlImport_WithDtdXxe_RejectedWithInvalidDataAndBadRequest()
        {
            const string xxeFlatOpcXml = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<!DOCTYPE pkg [
  <!ENTITY xxe SYSTEM ""file:///etc/passwd"">
]>
<pkg:package xmlns:pkg=""http://schemas.microsoft.com/office/2006/xmlPackage"">
  <pkg:part pkg:name=""/word/document.xml"">
    <pkg:xmlData>
      <w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
        <w:body><w:p><w:r><w:t>&xxe;</w:t></w:r></w:p></w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>";

            Assert.Throws<InvalidDataException>(() =>
                OpenXmlTemplateExtractor.ExtractDocumentFromFlatOpcXml(xxeFlatOpcXml, "xxe.docx"));

            // Also build a .docx ZIP whose word/document.xml contains DTD/XXE
            byte[] xxeDocxBytes;
            using (var ms = new MemoryStream())
            {
                using (var archive = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
                {
                    var entry = archive.CreateEntry("word/document.xml");
                    using var sw = new StreamWriter(entry.Open(), Encoding.UTF8);
                    sw.Write(@"<?xml version=""1.0"" encoding=""UTF-8""?>
<!DOCTYPE doc [ <!ENTITY xxe SYSTEM ""file:///c:/windows/win.ini""> ]>
<w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:body><w:p><w:r><w:t>&xxe;</w:t></w:r></w:p></w:body>
</w:document>");
                }
                xxeDocxBytes = ms.ToArray();
            }

            using (var stream = new MemoryStream(xxeDocxBytes))
            {
                Assert.Throws<InvalidDataException>(() =>
                    OpenXmlTemplateExtractor.ExtractDocumentFromStream(stream, "xxe.docx"));
            }

            using var multipart = new MultipartFormDataContent();
            multipart.Add(new ByteArrayContent(xxeDocxBytes), "file", "xxe.docx");
            var req = new HttpRequestMessage(HttpMethod.Post, "/api/templates/import") { Content = multipart };
            req.Headers.Add("X-API-Key", ValidApiKey);

            var resp = await _client.SendAsync(req);
            Assert.Equal(HttpStatusCode.BadRequest, resp.StatusCode);
        }

        [Fact]
        public void OpenXmlTemplateExtractor_ExcessiveZipEntries_ThrowsInvalidDataException()
        {
            byte[] manyEntriesZip;
            using (var ms = new MemoryStream())
            {
                using (var archive = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
                {
                    for (int i = 0; i < 1005; i++)
                    {
                        archive.CreateEntry($"junk/file_{i}.txt");
                    }
                }
                manyEntriesZip = ms.ToArray();
            }

            using var readStream = new MemoryStream(manyEntriesZip);
            Assert.Throws<InvalidDataException>(() =>
                OpenXmlTemplateExtractor.ExtractDocumentFromStream(readStream, "bomb.docx"));
        }

        [Fact]
        public async Task MixedRunsParagraph_PutSaveExportDocxAndExtract_PreservesPerWordBoldAndExplicitReset()
        {
            var docId = $"doc-mixed-runs-{Guid.NewGuid():N}".Substring(0, 24);
            var initialDoc = new DocumentDto
            {
                Id = docId,
                Title = "Документ со смешанным начертанием",
                Content = new DocumentContentDto
                {
                    SuppressAutoTitle = true,
                    Blocks = new List<DocumentBlockDto>
                    {
                        new()
                        {
                            Type = "paragraph",
                            Paragraph = new ParagraphDto
                            {
                                Style = "Normal",
                                Text = "по дисциплине «Алгоритмизация и программирование»"
                            }
                        }
                    }
                },
                Settings = new DocumentSettingsDto { Font = "Times New Roman", FontSize = 14 }
            };

            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(JsonSerializer.Serialize(initialDoc, JsonOptions), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(createReq)).StatusCode);

            // Simulate web editor PUT after highlighting only "Алгоритмизация" and clicking Bold (B)
            var updatedDoc = new DocumentDto
            {
                Id = docId,
                Title = initialDoc.Title,
                Content = new DocumentContentDto
                {
                    SuppressAutoTitle = true,
                    Blocks = new List<DocumentBlockDto>
                    {
                        new()
                        {
                            Type = "paragraph",
                            Paragraph = new ParagraphDto
                            {
                                Style = "Normal",
                                Text = "по дисциплине «Алгоритмизация и программирование»",
                                Runs = new List<TextRunDto>
                                {
                                    new() { Text = "по дисциплине «", Bold = false, FontName = "Times New Roman", FontSize = 14 },
                                    new() { Text = "Алгоритмизация", Bold = true, FontName = "Times New Roman", FontSize = 14 },
                                    new() { Text = " и программирование»", Bold = false, FontName = "Times New Roman", FontSize = 14 }
                                }
                            }
                        }
                    }
                },
                Settings = initialDoc.Settings
            };

            var putReq = new HttpRequestMessage(HttpMethod.Put, $"/api/documents/{docId}");
            putReq.Headers.Add("X-API-Key", ValidApiKey);
            putReq.Content = new StringContent(JsonSerializer.Serialize(updatedDoc, JsonOptions), Encoding.UTF8, "application/json");
            var putResp = await _client.SendAsync(putReq);
            Assert.Equal(HttpStatusCode.OK, putResp.StatusCode);

            // Export .docx from server
            var expReq = new HttpRequestMessage(HttpMethod.Get, $"/api/documents/{docId}/export-docx");
            expReq.Headers.Add("X-API-Key", ValidApiKey);
            var expResp = await _client.SendAsync(expReq);
            Assert.Equal(HttpStatusCode.OK, expResp.StatusCode);

            var docxBytes = await expResp.Content.ReadAsByteArrayAsync();

            // Inspect raw word/document.xml for separate <w:r> elements with explicit <w:b w:val="0"/> and <w:b/>
            using (var package = new ZipArchive(new MemoryStream(docxBytes), ZipArchiveMode.Read))
            {
                var xml = ReadXml(package);
                var p = Assert.Single(xml.Descendants(W + "p"));
                var rElems = p.Elements(W + "r").ToArray();
                Assert.Equal(3, rElems.Length);

                Assert.Equal("по дисциплине «", rElems[0].Value);
                Assert.Equal("0", (string?)rElems[0].Element(W + "rPr")?.Element(W + "b")?.Attribute(W + "val"));

                Assert.Equal("Алгоритмизация", rElems[1].Value);
                var boldEl = rElems[1].Element(W + "rPr")?.Element(W + "b");
                Assert.NotNull(boldEl);
                Assert.Null(boldEl!.Attribute(W + "val"));

                Assert.Equal(" и программирование»", rElems[2].Value);
                Assert.Equal("0", (string?)rElems[2].Element(W + "rPr")?.Element(W + "b")?.Attribute(W + "val"));
            }

            // Round-trip via OpenXmlTemplateExtractor
            using (var ms = new MemoryStream(docxBytes))
            {
                var extracted = OpenXmlTemplateExtractor.ExtractDocumentFromStream(ms, $"{docId}.docx", docId);
                var extractedPara = Assert.Single(extracted.Content.Paragraphs);
                Assert.Equal("по дисциплине «Алгоритмизация и программирование»", extractedPara.Text);
                Assert.NotNull(extractedPara.Runs);
                Assert.Equal(3, extractedPara.Runs!.Count);

                Assert.Equal("по дисциплине «", extractedPara.Runs[0].Text);
                Assert.False(extractedPara.Runs[0].Bold);

                Assert.Equal("Алгоритмизация", extractedPara.Runs[1].Text);
                Assert.True(extractedPara.Runs[1].Bold);

                Assert.Equal(" и программирование»", extractedPara.Runs[2].Text);
                Assert.False(extractedPara.Runs[2].Bold);
            }
        }
    }
}
