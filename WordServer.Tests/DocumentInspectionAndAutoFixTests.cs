using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using WordClient.Core.Models;
using WordServer.Api.Services;
using Xunit;
using static WordServer.Tests.TestConstants;

namespace WordServer.Tests
{
    public class DocumentInspectionAndAutoFixTests : IClassFixture<CustomWebApplicationFactory>
    {
        private readonly HttpClient _client;

        public DocumentInspectionAndAutoFixTests(CustomWebApplicationFactory factory)
        {
            _client = factory.CreateClient();
        }

        [Fact]
        public async Task CheckDocument_PageCountLimit_FlagsOver30PagesAndPassesUnderLimit()
        {
            // 1. Over 30 pages -> PageCountExceeded = true, PageLimit issue
            var overReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents/check");
            overReq.Headers.Add("X-API-Key", ValidApiKey);
            overReq.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentCheckRequest
                {
                    DocumentId = "doc-pages-over",
                    Text = "Краткий текст документа.",
                    Paragraphs = new List<string> { "Краткий текст документа." },
                    PageCount = 35
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");

            var overResp = await _client.SendAsync(overReq);
            Assert.Equal(HttpStatusCode.OK, overResp.StatusCode);

            var overResult = JsonSerializer.Deserialize<DocumentCheckResult>(await overResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(overResult);
            Assert.Equal(35, overResult!.PageCount);
            Assert.True(overResult.PageCountExceeded);
            Assert.Contains(overResult.Issues, i => i.Contains("35 стр.") && i.Contains("30 стр."));
            Assert.Contains(overResult.DetailedIssues, d =>
                d.Category == "PageLimit" &&
                d.Code == "PAGE_LIMIT_EXCEEDED" &&
                !d.CanAutoFix);

            // 2. 25 pages -> PageCountExceeded = false
            var okReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents/check");
            okReq.Headers.Add("X-API-Key", ValidApiKey);
            okReq.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentCheckRequest
                {
                    DocumentId = "doc-pages-ok",
                    Text = "Краткий текст документа.",
                    Paragraphs = new List<string> { "Краткий текст документа." },
                    PageCount = 25
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");

            var okResp = await _client.SendAsync(okReq);
            Assert.Equal(HttpStatusCode.OK, okResp.StatusCode);

            var okResult = JsonSerializer.Deserialize<DocumentCheckResult>(await okResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(okResult);
            Assert.Equal(25, okResult!.PageCount);
            Assert.False(okResult.PageCountExceeded);
            Assert.DoesNotContain(okResult.DetailedIssues, d => d.Category == "PageLimit");
        }

        [Fact]
        public async Task CheckDocument_GostRequiredSections_DetectsMissingAndMatchesNumbered()
        {
            var gostDoc = new DocumentDto
            {
                Id = "doc-gost-struct-1",
                Title = "Проект стандарта ГОСТ",
                Content = new DocumentContentDto
                {
                    Blocks = new List<DocumentBlockDto>
                    {
                        new() { Type = "paragraph", Paragraph = new ParagraphDto { Style = "Heading1", OutlineLevel = 1, Text = "1. Предисловие" } },
                        new() { Type = "paragraph", Paragraph = new ParagraphDto { Style = "Normal", Text = "Сведения о стандарте." } }
                    }
                },
                Settings = new DocumentSettingsDto
                {
                    Font = "Times New Roman",
                    FontSize = 14,
                    StructureConfig = new TemplateStructureConfigDto
                    {
                        Partitions = new List<TemplatePartitionDto>
                        {
                            new() { Name = "Предисловие", IsRequired = true },
                            new() { Name = "Область применения", IsRequired = true },
                            new() { Name = "Содержание", IsRequired = false }
                        }
                    }
                }
            };

            var req = new HttpRequestMessage(HttpMethod.Post, "/api/documents/check");
            req.Headers.Add("X-API-Key", ValidApiKey);
            req.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentCheckRequest
                {
                    DocumentId = gostDoc.Id,
                    Document = gostDoc
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");

            var resp = await _client.SendAsync(req);
            Assert.Equal(HttpStatusCode.OK, resp.StatusCode);

            var result = JsonSerializer.Deserialize<DocumentCheckResult>(await resp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(result);
            Assert.Single(result!.MissingRequiredSections);
            Assert.Contains("Область применения", result.MissingRequiredSections);
            Assert.DoesNotContain("Предисловие", result.MissingRequiredSections);
            Assert.DoesNotContain("Содержание", result.MissingRequiredSections);
            Assert.Contains(result.Issues, i => i.Contains("Отсутствует обязательный раздел структуры ГОСТ: «Область применения»."));
            Assert.Contains(result.DetailedIssues, d => d.Category == "Structure" && d.CanAutoFix);
        }

        [Fact]
        public async Task CheckDocument_IntroductionFormattingPerGost_DetectsViolationsAndAvoidsFalsePositives()
        {
            var badIntroDoc = new DocumentDto
            {
                Id = "doc-intro-bad",
                Title = "Отчёт о НИР",
                Content = new DocumentContentDto
                {
                    Blocks = new List<DocumentBlockDto>
                    {
                        new() { Type = "paragraph", Paragraph = new ParagraphDto { Style = "Heading1", OutlineLevel = 1, Text = "Титульный блок" } },
                        new()
                        {
                            Type = "paragraph",
                            Paragraph = new ParagraphDto
                            {
                                Style = "Normal",
                                Text = "1. Введение.",
                                PageBreakBefore = false
                            }
                        },
                        new()
                        {
                            Type = "paragraph",
                            Paragraph = new ParagraphDto
                            {
                                Style = "Normal",
                                Alignment = "Left",
                                FirstLineIndentPt = 0,
                                Text = "Актуальность разработки системы автоматизации документооборота."
                            }
                        },
                        new()
                        {
                            Type = "paragraph",
                            Paragraph = new ParagraphDto
                            {
                                Style = "Heading2",
                                OutlineLevel = 2,
                                Text = "1.1 Цель работы"
                            }
                        }
                    }
                },
                Settings = new DocumentSettingsDto { Font = "Arial", FontSize = 10 }
            };

            var req = new HttpRequestMessage(HttpMethod.Post, "/api/documents/check");
            req.Headers.Add("X-API-Key", ValidApiKey);
            req.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentCheckRequest
                {
                    DocumentId = badIntroDoc.Id,
                    Document = badIntroDoc
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");

            var resp = await _client.SendAsync(req);
            Assert.Equal(HttpStatusCode.OK, resp.StatusCode);

            var result = JsonSerializer.Deserialize<DocumentCheckResult>(await resp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(result);
            var introCodes = result!.DetailedIssues
                .Where(i => i.Category == "Introduction")
                .Select(i => i.Code)
                .ToList();

            Assert.Contains("GOST_INTRO_NUMBERED", introCodes);
            Assert.Contains("GOST_INTRO_TRAILING_DOT", introCodes);
            Assert.Contains("GOST_INTRO_STYLE", introCodes);
            Assert.Contains("GOST_INTRO_NEW_PAGE", introCodes);
            Assert.Contains("GOST_INTRO_SUBSECTIONS", introCodes);
            Assert.Contains("GOST_INTRO_BODY_FORMAT", introCodes);

            // Plain non-GOST document without "Введение" must NOT trigger false Introduction issues
            var plainReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents/check");
            plainReq.Headers.Add("X-API-Key", ValidApiKey);
            plainReq.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentCheckRequest
                {
                    DocumentId = "doc-plain-no-intro",
                    Text = "Обычная служебная записка без введения.",
                    Paragraphs = new List<string> { "Обычная служебная записка без введения." }
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");

            var plainResp = await _client.SendAsync(plainReq);
            Assert.Equal(HttpStatusCode.OK, plainResp.StatusCode);
            var plainRes = JsonSerializer.Deserialize<DocumentCheckResult>(await plainResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(plainRes);
            Assert.DoesNotContain(plainRes!.DetailedIssues, d => d.Category == "Introduction");
        }

        [Fact]
        public async Task AutoFix_PreviewMode_DoesNotModifyDatabase_ReducesIssues_AndReturnsBeforeAfterDiff()
        {
            var docId = $"doc-af-prev-{Guid.NewGuid():N}".Substring(0, 22);
            var doc = BuildFlawedGostDocument(docId);

            // Create v1
            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(JsonSerializer.Serialize(doc, JsonOptions), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(createReq)).StatusCode);

            // Run auto-fix preview (apply: false)
            var previewReq = new HttpRequestMessage(HttpMethod.Post, $"/api/documents/{docId}/auto-fix");
            previewReq.Headers.Add("X-API-Key", ValidApiKey);
            previewReq.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentAutoFixRequest
                {
                    Apply = false,
                    FixWhitespaceAndEmptyParagraphs = true,
                    FixIntroductionFormatting = true,
                    AddMissingRequiredSections = true,
                    AnonymizePii = false
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");

            var previewResp = await _client.SendAsync(previewReq);
            Assert.Equal(HttpStatusCode.OK, previewResp.StatusCode);

            var preview = JsonSerializer.Deserialize<DocumentAutoFixResult>(await previewResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(preview);
            Assert.Equal(docId, preview!.DocumentId);
            Assert.False(preview.Applied);
            Assert.Null(preview.NewVersion);
            Assert.NotEmpty(preview.AppliedFixes);
            Assert.True(preview.AfterCheck.Issues.Count < preview.BeforeCheck.Issues.Count,
                $"Expected issues to decrease: before={preview.BeforeCheck.Issues.Count}, after={preview.AfterCheck.Issues.Count}");

            // Diff "Before / After" must contain real changes
            Assert.NotNull(preview.Diff);
            Assert.True(
                preview.Diff.AddedCount + preview.Diff.RemovedCount + preview.Diff.ModifiedCount > 0,
                "Expected non-empty before/after diff.");
            Assert.Contains(preview.Diff.Blocks, b => b.Status == "modified" && b.OldText == "1. Введение." && b.NewText == "Введение");
            Assert.Contains(preview.Diff.Blocks, b => b.Status == "added" && b.NewText == "Область применения");

            // Verify DB was NOT modified (still v1 and original heading "1. Введение.")
            var getReq = new HttpRequestMessage(HttpMethod.Get, $"/api/documents/{docId}");
            getReq.Headers.Add("X-API-Key", ValidApiKey);
            var getResp = await _client.SendAsync(getReq);
            Assert.Equal(HttpStatusCode.OK, getResp.StatusCode);
            var persisted = JsonSerializer.Deserialize<DocumentDto>(await getResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(persisted);
            Assert.Equal(1, persisted!.Metadata.Version);
            Assert.Contains(persisted.Content.Blocks!, b => b.Paragraph?.Text == "1. Введение.");

            // Also verify standalone /api/documents/auto-fix-preview works for templates/unsaved drafts
            var standaloneReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents/auto-fix-preview");
            standaloneReq.Headers.Add("X-API-Key", ValidApiKey);
            standaloneReq.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentAutoFixRequest
                {
                    Apply = false,
                    AnonymizePii = true,
                    Document = doc
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");
            var standaloneResp = await _client.SendAsync(standaloneReq);
            Assert.Equal(HttpStatusCode.OK, standaloneResp.StatusCode);
            var standaloneRes = JsonSerializer.Deserialize<DocumentAutoFixResult>(await standaloneResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(standaloneRes);
            Assert.False(standaloneRes!.Applied);
            Assert.Contains(standaloneRes.FixedDocument.Content.Blocks!, b => b.Paragraph?.Text != null && b.Paragraph.Text.Contains("[EMAIL]"));
        }

        [Fact]
        public async Task AutoFix_ApplyMode_CreatesNewVersion_PreservesMediaAndTables_LogsHistory_AndEnforcesRbac()
        {
            var docId = $"doc-af-apply-{Guid.NewGuid():N}".Substring(0, 22);
            var doc = BuildFlawedGostDocument(docId);

            // Create v1 as Admin
            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(JsonSerializer.Serialize(doc, JsonOptions), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(createReq)).StatusCode);

            // 1. Intern (not author, not Admin) attempting Apply = true -> 403 Forbidden
            var forbiddenReq = new HttpRequestMessage(HttpMethod.Post, $"/api/documents/{docId}/auto-fix");
            forbiddenReq.Headers.Add("X-API-Key", InternApiKey);
            forbiddenReq.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentAutoFixRequest { Apply = true }, JsonOptions),
                Encoding.UTF8,
                "application/json");
            var forbiddenResp = await _client.SendAsync(forbiddenReq);
            Assert.Equal(HttpStatusCode.Forbidden, forbiddenResp.StatusCode);

            // 2. Admin applying auto-fix -> 200 OK, NewVersion == 2
            var applyReq = new HttpRequestMessage(HttpMethod.Post, $"/api/documents/{docId}/auto-fix");
            applyReq.Headers.Add("X-API-Key", ValidApiKey);
            applyReq.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentAutoFixRequest
                {
                    Apply = true,
                    FixWhitespaceAndEmptyParagraphs = true,
                    FixIntroductionFormatting = true,
                    AddMissingRequiredSections = true,
                    AnonymizePii = false
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");

            var applyResp = await _client.SendAsync(applyReq);
            Assert.Equal(HttpStatusCode.OK, applyResp.StatusCode);

            var applied = JsonSerializer.Deserialize<DocumentAutoFixResult>(await applyResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(applied);
            Assert.True(applied!.Applied);
            Assert.Equal(2, applied.NewVersion);
            Assert.Equal(2, applied.FixedDocument.Metadata.Version);
            Assert.Empty(applied.AfterCheck.MissingRequiredSections);

            // Verify persisted document in DB is v2 and preserved embedded image, math formula, and table
            var getReq = new HttpRequestMessage(HttpMethod.Get, $"/api/documents/{docId}");
            getReq.Headers.Add("X-API-Key", ValidApiKey);
            var getResp = await _client.SendAsync(getReq);
            Assert.Equal(HttpStatusCode.OK, getResp.StatusCode);
            var persisted = JsonSerializer.Deserialize<DocumentDto>(await getResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(persisted);
            Assert.Equal(2, persisted!.Metadata.Version);

            // Image preserved lossless
            Assert.Contains(persisted.Content.Blocks!, b =>
                b.Paragraph?.Runs != null &&
                b.Paragraph.Runs.Any(r => r.Image != null && r.Image.Base64Data == "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="));

            // Math formula preserved lossless
            Assert.Contains(persisted.Content.Blocks!, b =>
                b.Paragraph?.Runs != null &&
                b.Paragraph.Runs.Any(r => r.MathLatex == @"\frac{a+b}{c}"));

            // Table preserved lossless (with cleaned spaces)
            var tableBlock = persisted.Content.Blocks!.FirstOrDefault(b => b.Type == "table" && b.Table != null);
            Assert.NotNull(tableBlock);
            Assert.Equal("Таблица 1", tableBlock!.Table!.Name);
            Assert.Equal("Значение 1", tableBlock.Table.Rows[1][1]);

            // Introduction heading fixed to GOST
            var introBlock = persisted.Content.Blocks!.FirstOrDefault(b => b.Paragraph?.Text == "Введение");
            Assert.NotNull(introBlock);
            Assert.Equal("Heading1", introBlock!.Paragraph!.Style);
            Assert.Equal(1, introBlock.Paragraph.OutlineLevel);
            Assert.True(introBlock.Paragraph.PageBreakBefore);

            // ProcessingHistory recorded "auto_fix"
            var histReq = new HttpRequestMessage(HttpMethod.Get, $"/api/management/history?documentId={docId}");
            histReq.Headers.Add("X-API-Key", ValidApiKey);
            var histResp = await _client.SendAsync(histReq);
            Assert.Equal(HttpStatusCode.OK, histResp.StatusCode);
            var history = JsonSerializer.Deserialize<List<ProcessingHistoryDto>>(await histResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(history);
            Assert.Contains(history!, h => h.DocumentId == docId && h.Operation == "auto_fix");
        }

        [Fact]
        public void AutoFixService_UnitTest_DoesNotMutateSourceDocument()
        {
            var textService = new TextProcessingService();
            var autoFixService = new DocumentAutoFixService(textService);

            var source = BuildFlawedGostDocument("doc-unit-immut");
            var originalJson = JsonSerializer.Serialize(source, JsonOptions);

            var result = autoFixService.AutoFix(source, new DocumentAutoFixRequest
            {
                FixWhitespaceAndEmptyParagraphs = true,
                FixIntroductionFormatting = true,
                AddMissingRequiredSections = true,
                AnonymizePii = true
            });

            var afterJson = JsonSerializer.Serialize(source, JsonOptions);
            Assert.Equal(originalJson, afterJson);
            Assert.NotEmpty(result.AppliedFixes);
            Assert.True(result.AfterCheck.Issues.Count < result.BeforeCheck.Issues.Count);
        }

        [Fact]
        public async Task WebCardIndexHtml_ContainsAutoFixAndBeforeAfterDiffElements()
        {
            var resp = await _client.GetAsync("/");
            Assert.Equal(HttpStatusCode.OK, resp.StatusCode);

            var html = await resp.Content.ReadAsStringAsync();
            Assert.Contains("id=\"autoFixSection\"", html);
            Assert.Contains("id=\"afFixWhitespaceInput\"", html);
            Assert.Contains("id=\"afFixIntroInput\"", html);
            Assert.Contains("id=\"afAddSectionsInput\"", html);
            Assert.Contains("id=\"afAnonymizePiiInput\"", html);
            Assert.Contains("id=\"runAutoFixPreviewBtn\"", html);
            Assert.Contains("id=\"autoFixDiffBanner\"", html);
            Assert.Contains("id=\"applyAutoFixBtn\"", html);
        }

        private static DocumentDto BuildFlawedGostDocument(string docId)
        {
            const string tinyPngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

            return new DocumentDto
            {
                Id = docId,
                Title = "Проект стандарта ГОСТ с нарушениями",
                Metadata = new DocumentMetadataDto
                {
                    Author = "Admin",
                    Version = 1
                },
                Content = new DocumentContentDto
                {
                    Blocks = new List<DocumentBlockDto>
                    {
                        new()
                        {
                            Type = "paragraph",
                            Paragraph = new ParagraphDto
                            {
                                Style = "Heading1",
                                OutlineLevel = 1,
                                Text = "Предисловие"
                            }
                        },
                        new()
                        {
                            Type = "paragraph",
                            Paragraph = new ParagraphDto
                            {
                                Style = "Normal",
                                Text = "",
                                Runs = new List<TextRunDto>
                                {
                                    new()
                                    {
                                        Text = "",
                                        Image = new EmbeddedImageDto
                                        {
                                            Name = "logo.png",
                                            ContentType = "image/png",
                                            Base64Data = tinyPngBase64,
                                            WidthPt = 40,
                                            HeightPt = 40
                                        }
                                    }
                                }
                            }
                        },
                        new()
                        {
                            Type = "paragraph",
                            Paragraph = new ParagraphDto
                            {
                                Style = "Normal",
                                Text = "" // truly empty paragraph -> should be removed
                            }
                        },
                        new()
                        {
                            Type = "paragraph",
                            Paragraph = new ParagraphDto
                            {
                                Style = "Normal",
                                Text = "1. Введение.",
                                PageBreakBefore = false,
                                Runs = new List<TextRunDto>
                                {
                                    new() { Text = "1. Введение.", Bold = false, FontName = "Times New Roman", FontSize = 14 }
                                }
                            }
                        },
                        new()
                        {
                            Type = "paragraph",
                            Paragraph = new ParagraphDto
                            {
                                Style = "Normal",
                                Alignment = "Left",
                                FirstLineIndentPt = 0,
                                Text = "Текст   введения с  двойными пробелами и почтой test@corp.ru   ",
                                Runs = new List<TextRunDto>
                                {
                                    new()
                                    {
                                        Text = "Текст   введения с  двойными пробелами и почтой test@corp.ru   ",
                                        FontName = "Times New Roman",
                                        FontSize = 14
                                    }
                                }
                            }
                        },
                        new()
                        {
                            Type = "paragraph",
                            Paragraph = new ParagraphDto
                            {
                                Style = "Normal",
                                Alignment = "Center",
                                Text = @"\frac{a+b}{c}",
                                Runs = new List<TextRunDto>
                                {
                                    new() { Text = @"\frac{a+b}{c}", MathLatex = @"\frac{a+b}{c}", MathDisplay = true }
                                }
                            }
                        },
                        new()
                        {
                            Type = "table",
                            Table = new TableDto
                            {
                                Name = "Таблица 1",
                                Rows = new List<List<string>>
                                {
                                    new() { "Показатель", "Значение" },
                                    new() { "Параметр  А ", "Значение  1  " }
                                }
                            }
                        }
                    }
                },
                Settings = new DocumentSettingsDto
                {
                    Font = "Times New Roman",
                    FontSize = 14,
                    StructureConfig = new TemplateStructureConfigDto
                    {
                        Partitions = new List<TemplatePartitionDto>
                        {
                            new() { Name = "Предисловие", IsRequired = true },
                            new() { Name = "Область применения", IsRequired = true }
                        }
                    }
                }
            };
        }
    }
}
