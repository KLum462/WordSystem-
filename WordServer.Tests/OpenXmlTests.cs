using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Threading.Tasks;
using WordClient.Core.Models;
using WordClient.Core.Services;
using Xunit;
using static WordServer.Tests.TestConstants;

namespace WordServer.Tests
{
    public class OpenXmlTests : IClassFixture<CustomWebApplicationFactory>
    {
        private readonly HttpClient _client;

        public OpenXmlTests(CustomWebApplicationFactory factory)
        {
            _client = factory.CreateClient();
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
    }
}
