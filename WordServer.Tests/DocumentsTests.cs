using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.Data.Sqlite;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging.Abstractions;
using WordClient.Core.Models;
using WordClient.Core.Operations;
using WordClient.Core.Services;
using WordServer.Api.Data;
using WordServer.Api.Services;
using Xunit;
using static WordServer.Tests.TestConstants;

namespace WordServer.Tests
{
    public class DocumentsTests : IClassFixture<CustomWebApplicationFactory>
    {
        private readonly CustomWebApplicationFactory _factory;
        private readonly HttpClient _client;

        public DocumentsTests(CustomWebApplicationFactory factory)
        {
            _factory = factory;
            _client = factory.CreateClient();
        }

        [Fact]
        public async Task GetDocument_ExistingDoc001_ReturnsExpectedStructure()
        {
            var request = new HttpRequestMessage(HttpMethod.Get, "/api/documents/doc-001");
            request.Headers.Add("X-API-Key", ValidApiKey);

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);

            var content = await response.Content.ReadAsStringAsync();
            var doc = JsonSerializer.Deserialize<DocumentDto>(content, JsonOptions);

            Assert.NotNull(doc);
            Assert.Equal("doc-001", doc.Id);
            Assert.Equal("Report", doc.Title);
            Assert.Equal("Ivan", doc.Metadata.Author);
            Assert.Equal("Times New Roman", doc.Settings.Font);
            Assert.Equal(12, doc.Settings.FontSize);
            Assert.NotEmpty(doc.Content.Paragraphs);
            Assert.NotEmpty(doc.Content.Tables);
        }

        [Fact]
        public async Task GetDocument_NonExistent_Returns404NotFound()
        {
            var request = new HttpRequestMessage(HttpMethod.Get, "/api/documents/non-existent-doc-999");
            request.Headers.Add("X-API-Key", ValidApiKey);

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.NotFound, response.StatusCode);
        }

        [Fact]
        public async Task GetDocument_EmptyId_ReturnsBadRequest()
        {
            var request = new HttpRequestMessage(HttpMethod.Get, "/api/documents/%20");
            request.Headers.Add("X-API-Key", ValidApiKey);

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        }

        [Fact]
        public async Task GetAllDocuments_ReturnsSeededDoc001()
        {
            var req = new HttpRequestMessage(HttpMethod.Get, "/api/documents");
            req.Headers.Add("X-API-Key", ValidApiKey);

            var resp = await _client.SendAsync(req);
            Assert.Equal(HttpStatusCode.OK, resp.StatusCode);

            var docs = JsonSerializer.Deserialize<List<DocumentSummaryDto>>(await resp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(docs);
            Assert.Contains(docs, d => d.Id == "doc-001" && d.Title == "Report");
        }

        [Fact]
        public async Task CreateDocument_ValidDocument_ReturnsCreated()
        {
            var newDoc = new DocumentDto
            {
                Id = $"new-doc-{Guid.NewGuid():N}",
                Title = "Newly Created Document",
                Metadata = new DocumentMetadataDto { Author = "Tester", CreatedAt = DateTime.UtcNow.ToString("O") },
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto> { new ParagraphDto { Style = "Normal", Text = "Sample text" } }
                },
                Settings = new DocumentSettingsDto { Font = "Calibri", FontSize = 11 }
            };

            var request = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(JsonSerializer.Serialize(newDoc), Encoding.UTF8, "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.Created, response.StatusCode);

            // Fetch to verify persistence
            var getReq = new HttpRequestMessage(HttpMethod.Get, $"/api/documents/{newDoc.Id}");
            getReq.Headers.Add("X-API-Key", ValidApiKey);
            var getResp = await _client.SendAsync(getReq);
            Assert.Equal(HttpStatusCode.OK, getResp.StatusCode);
        }

        [Fact]
        public async Task CreateDocument_DuplicateId_ReturnsConflict()
        {
            var duplicateDoc = new DocumentDto
            {
                Id = "doc-001", // Already seeded in DB
                Title = "Duplicate Document"
            };

            var request = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(JsonSerializer.Serialize(duplicateDoc), Encoding.UTF8, "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.Conflict, response.StatusCode);
        }

        [Fact]
        public async Task CreateDocumentAndTemplate_InvalidIdOrTooLongTitle_ReturnsBadRequest()
        {
            // Invalid document & template IDs
            foreach (var badId in new[] { "../bad", "doc/1", "doc\\1", "doc?1", "doc#1" })
            {
                var docReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
                docReq.Headers.Add("X-API-Key", ValidApiKey);
                docReq.Content = new StringContent(
                    JsonSerializer.Serialize(new DocumentDto { Id = badId, Title = "Valid Title" }, JsonOptions),
                    Encoding.UTF8,
                    "application/json");

                var docResp = await _client.SendAsync(docReq);
                Assert.Equal(HttpStatusCode.BadRequest, docResp.StatusCode);

                var tplReq = new HttpRequestMessage(HttpMethod.Post, "/api/templates");
                tplReq.Headers.Add("X-API-Key", ValidApiKey);
                tplReq.Content = new StringContent(
                    JsonSerializer.Serialize(new TemplateDto { Id = badId, Name = "Valid Name" }, JsonOptions),
                    Encoding.UTF8,
                    "application/json");

                var tplResp = await _client.SendAsync(tplReq);
                Assert.Equal(HttpStatusCode.BadRequest, tplResp.StatusCode);
            }

            // Too long Title (> 255)
            var longTitleReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            longTitleReq.Headers.Add("X-API-Key", ValidApiKey);
            longTitleReq.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentDto
                {
                    Id = $"doc-long-{Guid.NewGuid():N}".Substring(0, 20),
                    Title = new string('T', 256)
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.BadRequest, (await _client.SendAsync(longTitleReq)).StatusCode);

            // Too long Template Name (> 255)
            var longNameReq = new HttpRequestMessage(HttpMethod.Post, "/api/templates");
            longNameReq.Headers.Add("X-API-Key", ValidApiKey);
            longNameReq.Content = new StringContent(
                JsonSerializer.Serialize(new TemplateDto
                {
                    Id = $"tpl-long-{Guid.NewGuid():N}".Substring(0, 20),
                    Name = new string('N', 256)
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.BadRequest, (await _client.SendAsync(longNameReq)).StatusCode);
        }

        [Fact]
        public async Task ProcessText_UppercaseOperation_ReturnsUpperResult()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/text/process");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new TextProcessRequest { Text = "hello world", Operation = UppercaseOperation.OperationName }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);

            var content = await response.Content.ReadAsStringAsync();
            var result = JsonSerializer.Deserialize<TextProcessResponse>(content, JsonOptions);
            Assert.NotNull(result);
            Assert.Equal("HELLO WORLD", result.Result);
        }

        [Fact]
        public async Task ProcessText_ReverseOperation_ReturnsReversedText()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/text/process");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new TextProcessRequest { Text = "Internship 2026", Operation = ReverseOperation.OperationName }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);

            var content = await response.Content.ReadAsStringAsync();
            var result = JsonSerializer.Deserialize<TextProcessResponse>(content, JsonOptions);
            Assert.NotNull(result);
            Assert.Equal("6202 pihsnretnI", result.Result);
        }

        [Fact]
        public async Task ProcessText_WordCountOperation_ReturnsWordCount()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/text/process");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new TextProcessRequest { Text = "one two three four", Operation = WordCountOperation.OperationName }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);

            var content = await response.Content.ReadAsStringAsync();
            var result = JsonSerializer.Deserialize<TextProcessResponse>(content, JsonOptions);
            Assert.NotNull(result);
            Assert.Equal("Word count: 4", result.Result);
        }

        [Fact]
        public async Task ProcessText_InvalidOperation_ReturnsBadRequest()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/text/process");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new TextProcessRequest { Text = "test", Operation = "invalid_op_xyz" }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        }

        [Theory]
        [InlineData(LowercaseOperation.OperationName, "HELLO WORLD", "hello world")]
        [InlineData(TrimOperation.OperationName, "   padded text   ", "padded text")]
        [InlineData(CapitalizeOperation.OperationName, "capitalized", "Capitalized")]
        public async Task ProcessText_Operations_ReturnExpectedOutput(string operation, string input, string expected)
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/text/process");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new TextProcessRequest { Text = input, Operation = operation }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);

            var content = await response.Content.ReadAsStringAsync();
            var result = JsonSerializer.Deserialize<TextProcessResponse>(content, JsonOptions);
            Assert.NotNull(result);
            Assert.Equal(expected, result.Result);
        }

        [Fact]
        public async Task ProcessText_NullText_ReturnsBadRequest()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/text/process");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new TextProcessRequest { Text = null!, Operation = UppercaseOperation.OperationName }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        }

        [Fact]
        public async Task TextProcess_MalformedJson_ReturnsBadRequest()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/text/process");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent("{ malformed_json: true, missing_quotes }", Encoding.UTF8, "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        }

        [Fact]
        public async Task ProcessDocument_ValidText_ReturnsProcessedStats()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/documents/process");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentProcessRequest
                {
                    Id = "doc-001",
                    Text = "Paragraph 1\r\nParagraph 2\r\nParagraph 3",
                    Operation = UppercaseOperation.OperationName
                }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);

            var content = await response.Content.ReadAsStringAsync();
            var result = JsonSerializer.Deserialize<DocumentProcessResponse>(content, JsonOptions);
            Assert.NotNull(result);
            Assert.Equal("PARAGRAPH 1\r\nPARAGRAPH 2\r\nPARAGRAPH 3", result.Result);
            Assert.Equal(3, result.ParagraphsCount);
        }

        [Fact]
        public async Task ProcessDocument_EmptyText_ReturnsBadRequest()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/documents/process");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentProcessRequest { Text = "" }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        }

        [Fact]
        public async Task CheckDocument_DetectsEmptyParagraphsAndStats()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/documents/check");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentCheckRequest
                {
                    DocumentId = "doc-001",
                    Text = "First paragraph\r\n\r\nThird paragraph",
                    Paragraphs = new List<string> { "First paragraph", "", "Third paragraph" },
                    TableCount = 1
                }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);

            var content = await response.Content.ReadAsStringAsync();
            var checkResult = JsonSerializer.Deserialize<DocumentCheckResult>(content, JsonOptions);
            Assert.NotNull(checkResult);
            Assert.Equal(1, checkResult.EmptyParagraphCount);
            Assert.Equal(3, checkResult.ParagraphCount);
            Assert.Equal(1, checkResult.TableCount);
            Assert.NotEmpty(checkResult.Issues);
        }

        [Fact]
        public async Task CheckDocument_NullRequestBody_ReturnsBadRequest()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/documents/check");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent("null", Encoding.UTF8, "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        }

        [Fact]
        public async Task CheckDocument_DetectsPiiAndDoubleSpaces()
        {
            var longSentence = string.Join(" ", Enumerable.Repeat("слово", 45)) + ".";
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/documents/check");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(JsonSerializer.Serialize(new DocumentCheckRequest
            {
                DocumentId = "doc-pii",
                Text = $"Привет  мир! Пишите на secret@corp.local или звоните +7 (999) 123-45-67. \n\n{longSentence}",
                Paragraphs = new List<string>
                {
                    "Привет  мир! Пишите на secret@corp.local или звоните +7 (999) 123-45-67. ",
                    "",
                    longSentence
                },
                TableCount = 2
            }), Encoding.UTF8, "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);
            var checkResult = JsonSerializer.Deserialize<DocumentCheckResult>(await response.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(checkResult);
            Assert.Contains(checkResult.Issues, i => i.Contains("пустой абзац"));
            Assert.Contains(checkResult.Issues, i => i.Contains("множественных пробелов подряд"));
            Assert.Contains(checkResult.Issues, i => i.Contains("с лишними пробелами в конце строки"));
            Assert.Contains(checkResult.Issues, i => i.Contains("слишком длинное предложение"));
            Assert.Contains(checkResult.Issues, i => i.Contains("возможные персональные данные"));
            Assert.Contains("Проверка документа завершена:", checkResult.Summary);
            Assert.DoesNotContain(checkResult.Issues, i => i.Contains("Found ") || i.Contains("Potential PII"));
        }

        [Fact]
        public async Task SmartTextProcessing_AnonymizeExtractSummarizeStats_WorkCorrectly()
        {
            // Anonymize PII
            var anonReq = new HttpRequestMessage(HttpMethod.Post, "/api/text/process");
            anonReq.Headers.Add("X-API-Key", ValidApiKey);
            anonReq.Content = new StringContent(JsonSerializer.Serialize(new TextProcessRequest
            {
                Text = "Contact ivan@example.com or +7 (999) 123-45-67, INN: 7701234567, card 4276 1234 5678 9012.",
                Operation = AnonymizeOperation.OperationName
            }), Encoding.UTF8, "application/json");
            var anonResp = await _client.SendAsync(anonReq);
            Assert.Equal(HttpStatusCode.OK, anonResp.StatusCode);
            var anonResult = JsonSerializer.Deserialize<TextProcessResponse>(await anonResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.Contains("[EMAIL]", anonResult!.Result);
            Assert.Contains("[PHONE]", anonResult.Result);
            Assert.Contains("[INN]", anonResult.Result);
            Assert.Contains("[CARD]", anonResult.Result);

            // Extract entities
            var extReq = new HttpRequestMessage(HttpMethod.Post, "/api/text/process");
            extReq.Headers.Add("X-API-Key", ValidApiKey);
            extReq.Content = new StringContent(JsonSerializer.Serialize(new TextProcessRequest
            {
                Text = "Invoice dated 15.10.2026 for 125 000 руб. sent to billing@acme.org see https://acme.org/inv",
                Operation = ExtractEntitiesOperation.OperationName
            }), Encoding.UTF8, "application/json");
            var extResp = await _client.SendAsync(extReq);
            Assert.Equal(HttpStatusCode.OK, extResp.StatusCode);
            var extResult = JsonSerializer.Deserialize<TextProcessResponse>(await extResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.Contains("15.10.2026", extResult!.Result);
            Assert.Contains("billing@acme.org", extResult.Result);
            Assert.Contains("125 000 руб.", extResult.Result);
            Assert.Contains("https://acme.org/inv", extResult.Result);

            // Summarize & Stats
            var sumReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents/process");
            sumReq.Headers.Add("X-API-Key", ValidApiKey);
            sumReq.Content = new StringContent(JsonSerializer.Serialize(new DocumentProcessRequest
            {
                Id = "doc-summary-test",
                Text = "Enterprise document automation reduces manual errors. Teams generate contracts from structured server templates. Server templates enforce consistent typography and tables. Automated checks detect formatting issues and personal data leaks.",
                Operation = SummarizeOperation.OperationName
            }), Encoding.UTF8, "application/json");
            var sumResp = await _client.SendAsync(sumReq);
            Assert.Equal(HttpStatusCode.OK, sumResp.StatusCode);
            var sumResult = JsonSerializer.Deserialize<DocumentProcessResponse>(await sumResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.False(string.IsNullOrWhiteSpace(sumResult!.Result));

            var statsReq = new HttpRequestMessage(HttpMethod.Post, "/api/text/process");
            statsReq.Headers.Add("X-API-Key", ValidApiKey);
            statsReq.Content = new StringContent(JsonSerializer.Serialize(new TextProcessRequest
            {
                Text = "Server automation improves document quality. Automation speeds up reporting.",
                Operation = StatsOperation.OperationName
            }), Encoding.UTF8, "application/json");
            var statsResp = await _client.SendAsync(statsReq);
            Assert.Equal(HttpStatusCode.OK, statsResp.StatusCode);
            var statsResult = JsonSerializer.Deserialize<TextProcessResponse>(await statsResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.Contains("Text Analytics", statsResult!.Result);
            Assert.Contains("automation", statsResult.Result);
        }

        [Fact]
        public async Task DocumentVersioning_CreateAndUpdateDocument_CreatesVersions()
        {
            var docId = $"ver-doc-{Guid.NewGuid():N}";
            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(JsonSerializer.Serialize(new DocumentDto
            {
                Id = docId,
                Title = "Contract Draft",
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto> { new ParagraphDto { Style = "Normal", Text = "Version 1 text" } }
                }
            }), Encoding.UTF8, "application/json");

            var createResp = await _client.SendAsync(createReq);
            Assert.Equal(HttpStatusCode.Created, createResp.StatusCode);

            var updateReq = new HttpRequestMessage(HttpMethod.Put, $"/api/documents/{docId}");
            updateReq.Headers.Add("X-API-Key", ValidApiKey);
            updateReq.Content = new StringContent(JsonSerializer.Serialize(new DocumentDto
            {
                Id = docId,
                Title = "Contract Final",
                Metadata = new DocumentMetadataDto { Description = "Approved by legal" },
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto> { new ParagraphDto { Style = "Normal", Text = "Version 2 text" } }
                }
            }), Encoding.UTF8, "application/json");

            var updateResp = await _client.SendAsync(updateReq);
            Assert.Equal(HttpStatusCode.OK, updateResp.StatusCode);

            var versionsReq = new HttpRequestMessage(HttpMethod.Get, $"/api/management/versions/{docId}");
            versionsReq.Headers.Add("X-API-Key", ValidApiKey);
            var versionsResp = await _client.SendAsync(versionsReq);
            Assert.Equal(HttpStatusCode.OK, versionsResp.StatusCode);

            using var versionsJson = JsonDocument.Parse(await versionsResp.Content.ReadAsStringAsync());
            Assert.Equal(2, versionsJson.RootElement.GetArrayLength());
            Assert.Equal(2, versionsJson.RootElement[0].GetProperty("versionNumber").GetInt32());
            Assert.Equal(1, versionsJson.RootElement[1].GetProperty("versionNumber").GetInt32());
        }

        [Fact]
        public async Task UploadDocument_ValidDocx_SavesToUploadsAndCanBeListedAndDownloaded()
        {
            var sampleBytes = OpenXmlDocumentExporter.ExportToBytes(new DocumentDto
            {
                Id = "upload-test-doc",
                Title = "Quarterly Report",
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto>
                    {
                        new ParagraphDto { Style = "Normal", Text = "Integration test valid .docx content" }
                    }
                }
            });
            using var multipart = new MultipartFormDataContent();
            var fileContent = new ByteArrayContent(sampleBytes);
            fileContent.Headers.ContentType = new MediaTypeHeaderValue("application/vnd.openxmlformats-officedocument.wordprocessingml.document");
            multipart.Add(fileContent, "file", "quarterly-report.docx");

            var uploadReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents/upload")
            {
                Content = multipart
            };
            uploadReq.Headers.Add("X-API-Key", ValidApiKey);

            var uploadResp = await _client.SendAsync(uploadReq);
            Assert.Equal(HttpStatusCode.Created, uploadResp.StatusCode);

            var uploaded = JsonSerializer.Deserialize<DocumentUploadResponse>(await uploadResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(uploaded);
            Assert.Equal("quarterly-report.docx", uploaded.FileName);
            Assert.Equal(sampleBytes.Length, uploaded.SizeBytes);
            Assert.StartsWith("App_Data/uploads/", uploaded.RelativePath);
            Assert.True(File.Exists(Path.Combine(_factory.UploadsTestDir, uploaded.StoredFileName)));

            // List uploaded files
            var listReq = new HttpRequestMessage(HttpMethod.Get, "/api/documents/uploads");
            listReq.Headers.Add("X-API-Key", ValidApiKey);
            var listResp = await _client.SendAsync(listReq);
            Assert.Equal(HttpStatusCode.OK, listResp.StatusCode);
            var list = JsonSerializer.Deserialize<List<DocumentUploadResponse>>(await listResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(list);
            Assert.Contains(list, f => f.StoredFileName == uploaded.StoredFileName);

            // Download uploaded file
            var downloadReq = new HttpRequestMessage(HttpMethod.Get, $"/api/documents/uploads/{uploaded.StoredFileName}");
            downloadReq.Headers.Add("X-API-Key", ValidApiKey);
            var downloadResp = await _client.SendAsync(downloadReq);
            Assert.Equal(HttpStatusCode.OK, downloadResp.StatusCode);
            var downloadedBytes = await downloadResp.Content.ReadAsByteArrayAsync();
            Assert.Equal(sampleBytes, downloadedBytes);

            // Non-existent upload returns 404
            var missingReq = new HttpRequestMessage(HttpMethod.Get, "/api/documents/uploads/does-not-exist.docx");
            missingReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.NotFound, (await _client.SendAsync(missingReq)).StatusCode);
        }

        [Fact]
        public async Task UploadDocument_NonDocxOrEmpty_ReturnsBadRequest()
        {
            using var multipart = new MultipartFormDataContent();
            multipart.Add(new ByteArrayContent(Encoding.UTF8.GetBytes("plain text")), "file", "notes.txt");

            var req = new HttpRequestMessage(HttpMethod.Post, "/api/documents/upload") { Content = multipart };
            req.Headers.Add("X-API-Key", ValidApiKey);

            var resp = await _client.SendAsync(req);
            Assert.Equal(HttpStatusCode.BadRequest, resp.StatusCode);
        }

        [Fact]
        public async Task UploadDocument_FakeDocxContent_ReturnsBadRequest()
        {
            // 1. Plain text disguised as .docx
            using (var multipart = new MultipartFormDataContent())
            {
                multipart.Add(new ByteArrayContent(Encoding.UTF8.GetBytes("This is plain text, not a ZIP")), "file", "fake.docx");
                var req = new HttpRequestMessage(HttpMethod.Post, "/api/documents/upload") { Content = multipart };
                req.Headers.Add("X-API-Key", ValidApiKey);

                var resp = await _client.SendAsync(req);
                Assert.Equal(HttpStatusCode.BadRequest, resp.StatusCode);
            }

            // 2. Valid ZIP archive without word/document.xml
            byte[] zipWithoutDocumentXml;
            using (var ms = new MemoryStream())
            {
                using (var archive = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
                {
                    var entry = archive.CreateEntry("readme.txt");
                    using var sw = new StreamWriter(entry.Open(), Encoding.UTF8);
                    sw.Write("not a docx");
                }
                zipWithoutDocumentXml = ms.ToArray();
            }

            using (var multipart2 = new MultipartFormDataContent())
            {
                multipart2.Add(new ByteArrayContent(zipWithoutDocumentXml), "file", "no-docxml.docx");
                var req2 = new HttpRequestMessage(HttpMethod.Post, "/api/documents/upload") { Content = multipart2 };
                req2.Headers.Add("X-API-Key", ValidApiKey);

                var resp2 = await _client.SendAsync(req2);
                Assert.Equal(HttpStatusCode.BadRequest, resp2.StatusCode);
            }
        }

        [Fact]
        public async Task DownloadUploadedFile_Gitkeep_ReturnsBadRequest()
        {
            var gitkeepPath = Path.Combine(_factory.UploadsTestDir, ".gitkeep");
            await File.WriteAllTextAsync(gitkeepPath, string.Empty);

            var req = new HttpRequestMessage(HttpMethod.Get, "/api/documents/uploads/.gitkeep");
            req.Headers.Add("X-API-Key", ValidApiKey);

            var resp = await _client.SendAsync(req);
            Assert.Equal(HttpStatusCode.BadRequest, resp.StatusCode);
        }

        [Fact]
        public async Task PayloadExceedingConfiguredLimit_Returns413PayloadTooLarge()
        {
            using var isolatedFactory = new CustomWebApplicationFactory();
            using var limitedFactory = isolatedFactory.WithWebHostBuilder(builder =>
            {
                builder.UseSetting("Storage:MaxFileSizeBytes", "512");
            });
            using var limitedClient = limitedFactory.CreateClient();

            // 1. Oversized text processing payload -> 413
            var bigText = new string('A', 1024);
            var procReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents/process");
            procReq.Headers.Add("X-API-Key", ValidApiKey);
            procReq.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentProcessRequest { Id = "big-doc", Text = bigText, Operation = UppercaseOperation.OperationName }),
                Encoding.UTF8,
                "application/json");

            var procResp = await limitedClient.SendAsync(procReq);
            Assert.Equal(HttpStatusCode.RequestEntityTooLarge, procResp.StatusCode);

            // 2. Oversized .docx upload -> 413
            using var multipart = new MultipartFormDataContent();
            multipart.Add(new ByteArrayContent(new byte[2048]), "file", "oversized.docx");

            var uploadReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents/upload") { Content = multipart };
            uploadReq.Headers.Add("X-API-Key", ValidApiKey);

            var uploadResp = await limitedClient.SendAsync(uploadReq);
            Assert.Equal(HttpStatusCode.RequestEntityTooLarge, uploadResp.StatusCode);
        }

        [Fact]
        public async Task UpdateDocument_WebEditUpdatesTextAndIncrementsVersion_AndIsSearchable()
        {
            var docId = $"doc-webedit-{Guid.NewGuid():N}".Substring(0, 20);
            var initialDoc = new DocumentDto
            {
                Id = docId,
                Title = "Документ до правки",
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto>
                    {
                        new ParagraphDto { Style = "Heading1", Text = "Исходный заголовок" },
                        new ParagraphDto { Style = "Normal", Text = "Исходный текст" }
                    },
                    Tables = new List<TableDto>
                    {
                        new TableDto
                        {
                            Name = "Table1",
                            Rows = new List<List<string>> { new() { "Колонка", "Значение" }, new() { "А", "1" } }
                        }
                    }
                }
            };

            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(JsonSerializer.Serialize(initialDoc, JsonOptions), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(createReq)).StatusCode);

            // Edit paragraph and table cell via PUT
            initialDoc.Title = "Документ после веб-правки";
            initialDoc.Content.Paragraphs[1].Text = "Уникальный обновлённый абзац из браузера";
            initialDoc.Content.Tables[0].Rows[1][1] = "999";

            var putReq = new HttpRequestMessage(HttpMethod.Put, $"/api/documents/{docId}");
            putReq.Headers.Add("X-API-Key", ValidApiKey);
            putReq.Content = new StringContent(JsonSerializer.Serialize(initialDoc, JsonOptions), Encoding.UTF8, "application/json");
            var putResp = await _client.SendAsync(putReq);
            Assert.Equal(HttpStatusCode.OK, putResp.StatusCode);

            var updated = JsonSerializer.Deserialize<DocumentDto>(await putResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(updated);
            Assert.Equal(2, updated!.Metadata.Version);
            Assert.Equal("Документ после веб-правки", updated.Title);
            Assert.Equal("999", updated.Content.Tables[0].Rows[1][1]);

            // Search by new Cyrillic content in Documents table
            var searchReq = new HttpRequestMessage(HttpMethod.Get, "/api/documents?search=" + Uri.EscapeDataString("обновлённый абзац"));
            searchReq.Headers.Add("X-API-Key", ValidApiKey);
            var searchResp = await _client.SendAsync(searchReq);
            Assert.Equal(HttpStatusCode.OK, searchResp.StatusCode);
            var found = JsonSerializer.Deserialize<List<DocumentSummaryDto>>(await searchResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(found);
            Assert.Contains(found!, d => d.Id == docId && d.Version == 2);
        }

        [Fact]
        public async Task ExportDocumentDocx_VersionRestore_AndDeleteDocument_WorkEndToEnd()
        {
            var docId = $"doc-demo-{Guid.NewGuid():N}".Substring(0, 18);
            var v1Doc = new DocumentDto
            {
                Id = docId,
                Title = "Версия 1 документа",
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto>
                    {
                        new ParagraphDto { Style = "Heading1", Text = "Заголовок v1" },
                        new ParagraphDto { Style = "Normal", Text = "Исходный абзац первой версии" }
                    },
                    Tables = new List<TableDto>
                    {
                        new TableDto
                        {
                            Name = "Table1",
                            Rows = new List<List<string>> { new() { "Параметр", "Значение" }, new() { "Тест", "OK" } }
                        }
                    }
                },
                Settings = new DocumentSettingsDto { Font = "Times New Roman", FontSize = 12 }
            };

            // 1. Create v1
            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(JsonSerializer.Serialize(v1Doc, JsonOptions), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(createReq)).StatusCode);

            // 2. Update to v2
            v1Doc.Title = "Версия 2 документа";
            v1Doc.Content.Paragraphs[1].Text = "Изменённый абзац второй версии";
            var putReq = new HttpRequestMessage(HttpMethod.Put, $"/api/documents/{docId}");
            putReq.Headers.Add("X-API-Key", ValidApiKey);
            putReq.Content = new StringContent(JsonSerializer.Serialize(v1Doc, JsonOptions), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(putReq)).StatusCode);

            // 3. Export v2 to .docx and verify edited text is inside generated OpenXML
            var expReq = new HttpRequestMessage(HttpMethod.Get, $"/api/documents/{docId}/export-docx");
            expReq.Headers.Add("X-API-Key", ValidApiKey);
            var expResp = await _client.SendAsync(expReq);
            Assert.Equal(HttpStatusCode.OK, expResp.StatusCode);
            using (var ms = new MemoryStream(await expResp.Content.ReadAsByteArrayAsync()))
            {
                var extracted = OpenXmlTemplateExtractor.ExtractDocumentFromStream(ms, $"{docId}.docx");
                Assert.Contains(extracted.Content.Paragraphs, p => p.Text.Contains("Изменённый абзац второй версии"));
                Assert.Single(extracted.Content.Tables);
            }

            // 4. Restore v1 -> creates v3 with v1 text
            var restoreReq = new HttpRequestMessage(HttpMethod.Post, $"/api/documents/{docId}/versions/1/restore");
            restoreReq.Headers.Add("X-API-Key", ValidApiKey);
            var restoreResp = await _client.SendAsync(restoreReq);
            Assert.Equal(HttpStatusCode.OK, restoreResp.StatusCode);
            var restored = JsonSerializer.Deserialize<DocumentDto>(await restoreResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(restored);
            Assert.Equal(3, restored!.Metadata.Version);
            Assert.Equal("Версия 1 документа", restored.Title);
            Assert.Equal("Исходный абзац первой версии", restored.Content.Paragraphs[1].Text);

            // 5. Delete document
            var delReq = new HttpRequestMessage(HttpMethod.Delete, $"/api/documents/{docId}");
            delReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.NoContent, (await _client.SendAsync(delReq)).StatusCode);

            var getDeletedReq = new HttpRequestMessage(HttpMethod.Get, $"/api/documents/{docId}");
            getDeletedReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.NotFound, (await _client.SendAsync(getDeletedReq)).StatusCode);
        }

        [Fact]
        public async Task DocumentService_DirectUnitTest_CreateUpdateRestoreAndDelete_WithoutHttpContext()
        {
            var tempDir = Path.Combine(Path.GetTempPath(), $"WordDocSvc_{Guid.NewGuid():N}");
            Directory.CreateDirectory(tempDir);
            try
            {
                using var conn = new SqliteConnection("DataSource=:memory:");
                conn.Open();
                var dbOpts = new DbContextOptionsBuilder<AppDbContext>().UseSqlite(conn).Options;
                await using var db = new AppDbContext(dbOpts);
                await db.Database.EnsureCreatedAsync();

                var config = new ConfigurationBuilder()
                    .AddInMemoryCollection(new Dictionary<string, string?>
                    {
                        ["Storage:UploadsPath"] = Path.Combine(tempDir, "uploads"),
                        ["Storage:MirrorJsonToDisk"] = "false"
                    })
                    .Build();

                var env = _factory.Services.GetRequiredService<IWebHostEnvironment>();
                var storage = new JsonFileStorageService(env, config, NullLogger<JsonFileStorageService>.Instance);
                IDocumentService svc = new DocumentService(
                    db,
                    new TextProcessingService(),
                    storage,
                    env,
                    config,
                    NullLogger<DocumentService>.Instance);

                var doc = new DocumentDto
                {
                    Id = "doc-unit-1",
                    Title = "Юнит-тест сервиса v1",
                    Content = new DocumentContentDto
                    {
                        Paragraphs = new List<ParagraphDto> { new ParagraphDto { Style = "Normal", Text = "Начальный текст" } }
                    }
                };

                var created = await svc.CreateAsync(doc, authUser: null);
                Assert.Equal(StatusCodes.Status201Created, created.StatusCode);

                doc.Title = "Юнит-тест сервиса v2";
                doc.Content.Paragraphs[0].Text = "Обновлённый текст";
                var updated = await svc.UpdateAsync(doc.Id, doc, authUser: null);
                Assert.Equal(StatusCodes.Status200OK, updated.StatusCode);
                Assert.Equal(2, updated.Value!.Metadata.Version);

                var restored = await svc.RestoreVersionAsync(doc.Id, 1, authUser: null);
                Assert.Equal(StatusCodes.Status200OK, restored.StatusCode);
                Assert.Equal(3, restored.Value!.Metadata.Version);
                Assert.Equal("Начальный текст", restored.Value.Content.Paragraphs[0].Text);

                var deleted = await svc.DeleteAsync(doc.Id);
                Assert.Equal(StatusCodes.Status204NoContent, deleted.StatusCode);
                Assert.Empty(db.DocumentVersions.Where(v => v.DocumentId == doc.Id).ToList());
                Assert.Empty(db.Metadata.Where(m => m.DocumentId == doc.Id).ToList());
            }
            finally
            {
                try { Directory.Delete(tempDir, recursive: true); } catch { }
            }
        }

        [Fact]
        public void TextOperations_SingleSourceOfTruth_AllOperationsUniqueAndResolvable()
        {
            var names = TextOperations.OperationsNames().ToList();
            Assert.Equal(12, names.Count);
            Assert.Equal(names.Count, names.Distinct(StringComparer.OrdinalIgnoreCase).Count());

            foreach (var name in names)
            {
                Assert.True(TextOperations.TryGetOperation(name.ToUpperInvariant(), out var op, out var error));
                Assert.Equal(string.Empty, error);
                Assert.Equal(name, op.Name());
            }

            Assert.False(TextOperations.TryGetOperation("unknown_op", out _, out var errMsg));
            Assert.Contains("Supported operations", errMsg);
        }

        [Fact]
        public async Task DiffDocumentVersions_DetectsAddedRemovedModifiedParagraphsAndTableCells_AndReturns404ForMissing()
        {
            var docId = $"doc-diff-{Guid.NewGuid():N}".Substring(0, 20);
            var v1Doc = new DocumentDto
            {
                Id = docId,
                Title = "Регламент (черновик v1)",
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto>
                    {
                        new ParagraphDto { Style = "Heading1", Text = "Общие положения" },
                        new ParagraphDto { Style = "Normal", Text = "Настоящий регламент определяет базовый порядок согласования." },
                        new ParagraphDto { Style = "Normal", Text = "Устаревший пункт, который будет полностью удалён." },
                        new ParagraphDto { Style = "Normal", Text = "Заключительный раздел остаётся без изменений." }
                    },
                    Tables = new List<TableDto>
                    {
                        new TableDto
                        {
                            Name = "TableMetrics",
                            Rows = new List<List<string>>
                            {
                                new() { "Параметр", "Значение" },
                                new() { "Срок", "10 дней" },
                                new() { "Статус", "Черновик" }
                            }
                        }
                    }
                }
            };

            // 1. Create v1
            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(JsonSerializer.Serialize(v1Doc, JsonOptions), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(createReq)).StatusCode);

            // 2. Update to v2: modify paragraph 2, remove paragraph 3, keep paragraph 4, add paragraph 5, modify table cell & add table row
            var v2Doc = new DocumentDto
            {
                Id = docId,
                Title = "Регламент (финал v2)",
                Metadata = new DocumentMetadataDto { Description = "Внесены правки редакции v2" },
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto>
                    {
                        new ParagraphDto { Style = "Heading1", Text = "Общие положения" },
                        new ParagraphDto { Style = "Normal", Text = "Настоящий регламент определяет обновлённый порядок согласования." },
                        new ParagraphDto { Style = "Normal", Text = "Заключительный раздел остаётся без изменений." },
                        new ParagraphDto { Style = "Normal", Text = "Новый абзац о вступлении документа в силу." }
                    },
                    Tables = new List<TableDto>
                    {
                        new TableDto
                        {
                            Name = "TableMetrics",
                            Rows = new List<List<string>>
                            {
                                new() { "Параметр", "Значение" },
                                new() { "Срок", "5 дней" },
                                new() { "Статус", "Утверждён" },
                                new() { "Ответственный", "Иванов И.И." }
                            }
                        }
                    }
                }
            };

            var putReq = new HttpRequestMessage(HttpMethod.Put, $"/api/documents/{docId}");
            putReq.Headers.Add("X-API-Key", ValidApiKey);
            putReq.Content = new StringContent(JsonSerializer.Serialize(v2Doc, JsonOptions), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(putReq)).StatusCode);

            // 3. Request diff v1 -> v2
            var diffReq = new HttpRequestMessage(HttpMethod.Get, $"/api/documents/{docId}/versions/1/diff/2");
            diffReq.Headers.Add("X-API-Key", ValidApiKey);
            var diffResp = await _client.SendAsync(diffReq);
            Assert.Equal(HttpStatusCode.OK, diffResp.StatusCode);

            var diff = JsonSerializer.Deserialize<DocumentVersionDiffDto>(await diffResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(diff);
            Assert.Equal(docId, diff!.DocumentId);
            Assert.Equal(1, diff.FromVersion);
            Assert.Equal(2, diff.ToVersion);
            Assert.True(diff.TitleChanged);
            Assert.Equal("Регламент (черновик v1)", diff.FromTitle);
            Assert.Equal("Регламент (финал v2)", diff.ToTitle);

            Assert.Equal(1, diff.AddedCount);    // new paragraph
            Assert.Equal(1, diff.RemovedCount);  // deleted paragraph
            Assert.Equal(2, diff.ModifiedCount); // modified paragraph + modified table
            Assert.Equal(2, diff.UnchangedCount); // heading + final paragraph

            // Verify specific paragraph diffs
            Assert.Contains(diff.Blocks, b =>
                b.BlockType == "paragraph" &&
                b.Status == "modified" &&
                b.OldText!.Contains("базовый порядок") &&
                b.NewText!.Contains("обновлённый порядок"));
            Assert.Contains(diff.Blocks, b =>
                b.BlockType == "paragraph" &&
                b.Status == "removed" &&
                b.OldText!.Contains("Устаревший пункт"));
            Assert.Contains(diff.Blocks, b =>
                b.BlockType == "paragraph" &&
                b.Status == "added" &&
                b.NewText!.Contains("Новый абзац"));

            // Verify table cell-level diff
            var tableDiff = diff.Blocks.FirstOrDefault(b => b.BlockType == "table");
            Assert.NotNull(tableDiff);
            Assert.Equal("modified", tableDiff!.Status);
            Assert.NotNull(tableDiff.TableRows);
            Assert.Contains(tableDiff.TableRows!, r =>
                r.Status == "modified" &&
                r.Cells.Any(c => c.Status == "modified" && c.OldText == "10 дней" && c.NewText == "5 дней"));
            Assert.Contains(tableDiff.TableRows!, r =>
                r.Status == "added" &&
                r.Cells.Any(c => c.Status == "added" && c.NewText == "Иванов И.И."));

            // 4. Non-existent version -> 404
            var missingVerReq = new HttpRequestMessage(HttpMethod.Get, $"/api/documents/{docId}/versions/1/diff/99");
            missingVerReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.NotFound, (await _client.SendAsync(missingVerReq)).StatusCode);

            // 5. Non-existent document -> 404
            var missingDocReq = new HttpRequestMessage(HttpMethod.Get, "/api/documents/non-existent-doc-diff/versions/1/diff/2");
            missingDocReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.NotFound, (await _client.SendAsync(missingDocReq)).StatusCode);
        }

        [Fact]
        public async Task DocumentsSearch_PaginationAndVersionsProjection_ExcludeJsonKeysAndContentPayloads()
        {
            // 1. Search by JSON property key ("paragraphs" / "fontSize") must NOT match documents
            var jsonKeyReq = new HttpRequestMessage(HttpMethod.Get, "/api/documents?search=paragraphs");
            jsonKeyReq.Headers.Add("X-API-Key", ValidApiKey);
            var jsonKeyResp = await _client.SendAsync(jsonKeyReq);
            Assert.Equal(HttpStatusCode.OK, jsonKeyResp.StatusCode);
            var keyMatches = JsonSerializer.Deserialize<List<DocumentSummaryDto>>(await jsonKeyResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(keyMatches);
            Assert.Empty(keyMatches!);

            // 2. Paginated GET /api/documents returns X-Total-Count header and exact page size
            var pageReq = new HttpRequestMessage(HttpMethod.Get, "/api/documents?page=1&pageSize=1");
            pageReq.Headers.Add("X-API-Key", ValidApiKey);
            var pageResp = await _client.SendAsync(pageReq);
            Assert.Equal(HttpStatusCode.OK, pageResp.StatusCode);
            Assert.True(pageResp.Headers.TryGetValues("X-Total-Count", out var docTotalVals));
            Assert.True(int.Parse(docTotalVals!.First()) >= 1);
            var pageDocs = JsonSerializer.Deserialize<List<DocumentSummaryDto>>(await pageResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(pageDocs);
            Assert.Single(pageDocs!);

            // 3. Paginated GET /api/management/history returns X-Total-Count header
            var histReq = new HttpRequestMessage(HttpMethod.Get, "/api/management/history?page=1&pageSize=1");
            histReq.Headers.Add("X-API-Key", ValidApiKey);
            var histResp = await _client.SendAsync(histReq);
            Assert.Equal(HttpStatusCode.OK, histResp.StatusCode);
            Assert.True(histResp.Headers.TryGetValues("X-Total-Count", out var histTotalVals));
            Assert.True(int.Parse(histTotalVals!.First()) >= 1);

            // 4. GET /api/management/versions/{docId} returns lightweight summary without ContentJson/SettingsJson
            var verReq = new HttpRequestMessage(HttpMethod.Get, "/api/management/versions/doc-001");
            verReq.Headers.Add("X-API-Key", ValidApiKey);
            var verResp = await _client.SendAsync(verReq);
            Assert.Equal(HttpStatusCode.OK, verResp.StatusCode);
            var rawVersionsJson = await verResp.Content.ReadAsStringAsync();
            Assert.DoesNotContain("\"contentJson\"", rawVersionsJson, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("\"settingsJson\"", rawVersionsJson, StringComparison.OrdinalIgnoreCase);
            var versions = JsonSerializer.Deserialize<List<DocumentVersionSummaryDto>>(rawVersionsJson, JsonOptions);
            Assert.NotNull(versions);
            Assert.NotEmpty(versions!);
        }

        [Fact]
        public async Task RestoreVersion_RestoresFullSnapshotIncludingSettingsJson()
        {
            var docId = $"doc-snap-{Guid.NewGuid():N}".Substring(0, 20);
            var v1Doc = new DocumentDto
            {
                Id = docId,
                Title = "Снимок v1",
                Metadata = new DocumentMetadataDto { Description = "Описание v1" },
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto> { new ParagraphDto { Style = "Normal", Text = "Текст v1" } }
                },
                Settings = new DocumentSettingsDto { Font = "Times New Roman", FontSize = 14 }
            };

            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(JsonSerializer.Serialize(v1Doc, JsonOptions), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(createReq)).StatusCode);

            // Update to v2 with different font, size, description, and text
            var v2Doc = new DocumentDto
            {
                Id = docId,
                Title = "Снимок v2",
                Metadata = new DocumentMetadataDto { Description = "Описание v2" },
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto> { new ParagraphDto { Style = "Normal", Text = "Текст v2" } }
                },
                Settings = new DocumentSettingsDto { Font = "Courier New", FontSize = 9 }
            };

            var putReq = new HttpRequestMessage(HttpMethod.Put, $"/api/documents/{docId}");
            putReq.Headers.Add("X-API-Key", ValidApiKey);
            putReq.Content = new StringContent(JsonSerializer.Serialize(v2Doc, JsonOptions), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(putReq)).StatusCode);

            // Restore v1 -> creates v3 with v1 text AND v1 settings (Times New Roman 14pt)
            var restoreReq = new HttpRequestMessage(HttpMethod.Post, $"/api/documents/{docId}/versions/1/restore");
            restoreReq.Headers.Add("X-API-Key", ValidApiKey);
            var restoreResp = await _client.SendAsync(restoreReq);
            Assert.Equal(HttpStatusCode.OK, restoreResp.StatusCode);

            var restored = JsonSerializer.Deserialize<DocumentDto>(await restoreResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(restored);
            Assert.Equal(3, restored!.Metadata.Version);
            Assert.Equal("Текст v1", restored.Content.Paragraphs[0].Text);
            Assert.Equal("Times New Roman", restored.Settings.Font);
            Assert.Equal(14, restored.Settings.FontSize);
            Assert.Equal("Описание v1", restored.Metadata.Description);

            // Verify compact JSON storage in DB
            using (var scope = _factory.Services.CreateScope())
            {
                var db = scope.ServiceProvider.GetRequiredService<AppDbContext>();
                var entity = await db.Documents.AsNoTracking().FirstOrDefaultAsync(d => d.Id == docId);
                Assert.NotNull(entity);
                Assert.DoesNotContain("\n  \"", entity!.ContentJson);
            }

            // Cleanup
            var delReq = new HttpRequestMessage(HttpMethod.Delete, $"/api/documents/{docId}");
            delReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.NoContent, (await _client.SendAsync(delReq)).StatusCode);
        }

        [Fact]
        public async Task DocumentEntity_ConcurrencyStampAndUniqueVersionIndex_EnforceIntegrity()
        {
            using var conn = new SqliteConnection("DataSource=:memory:");
            conn.Open();
            var dbOpts = new DbContextOptionsBuilder<AppDbContext>().UseSqlite(conn).Options;

            await using (var setupDb = new AppDbContext(dbOpts))
            {
                await setupDb.Database.EnsureCreatedAsync();
                setupDb.Documents.Add(new WordServer.Api.Data.Entities.DocumentEntity
                {
                    Id = "doc-conc-1",
                    Title = "Original",
                    SearchText = "doc-conc-1 original",
                    ConcurrencyStamp = Guid.NewGuid()
                });
                setupDb.DocumentVersions.Add(new WordServer.Api.Data.Entities.DocumentVersionEntity
                {
                    DocumentId = "doc-conc-1",
                    VersionNumber = 1,
                    Title = "Original",
                    ContentJson = "{}"
                });
                await setupDb.SaveChangesAsync();
            }

            // 1. Optimistic concurrency check: two contexts load same row, first updates, second throws DbUpdateConcurrencyException
            await using (var ctx1 = new AppDbContext(dbOpts))
            await using (var ctx2 = new AppDbContext(dbOpts))
            {
                var e1 = await ctx1.Documents.FirstAsync(d => d.Id == "doc-conc-1");
                var e2 = await ctx2.Documents.FirstAsync(d => d.Id == "doc-conc-1");

                e1.Title = "Updated By First";
                e1.ConcurrencyStamp = Guid.NewGuid();
                await ctx1.SaveChangesAsync();

                e2.Title = "Stale Update By Second";
                e2.ConcurrencyStamp = Guid.NewGuid();
                await Assert.ThrowsAsync<DbUpdateConcurrencyException>(() => ctx2.SaveChangesAsync());
            }

            // 2. Unique index on (DocumentId, VersionNumber) prevents duplicate version numbers
            await using (var dupCtx = new AppDbContext(dbOpts))
            {
                dupCtx.DocumentVersions.Add(new WordServer.Api.Data.Entities.DocumentVersionEntity
                {
                    DocumentId = "doc-conc-1",
                    VersionNumber = 1,
                    Title = "Duplicate v1",
                    ContentJson = "{}"
                });
                await Assert.ThrowsAsync<DbUpdateException>(() => dupCtx.SaveChangesAsync());
            }
        }
    }
}
