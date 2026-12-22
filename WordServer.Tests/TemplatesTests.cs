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
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.Data.Sqlite;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging.Abstractions;
using WordClient.Core.Configuration;
using WordClient.Core.Models;
using WordClient.Core.Services;
using WordServer.Api.Data;
using WordServer.Api.Services;
using Xunit;
using static WordServer.Tests.TestConstants;

namespace WordServer.Tests
{
    public class TemplatesTests : IClassFixture<CustomWebApplicationFactory>
    {
        private readonly CustomWebApplicationFactory _factory;
        private readonly HttpClient _client;

        public TemplatesTests(CustomWebApplicationFactory factory)
        {
            _factory = factory;
            _client = factory.CreateClient();
        }

        [Fact]
        public async Task TemplateCrud_FullLifecycle_Succeeds()
        {
            var newTemplate = new TemplateDto
            {
                Id = $"test-tpl-{Guid.NewGuid():N}",
                Name = "Integration Test Template",
                Description = "Created during test run",
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto>
                    {
                        new ParagraphDto { Style = "Heading1", Text = "Test Heading" }
                    }
                },
                Settings = new DocumentSettingsDto { Font = "Arial", FontSize = 11 }
            };

            // 1. CREATE
            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/templates");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(JsonSerializer.Serialize(newTemplate), Encoding.UTF8, "application/json");

            var createResp = await _client.SendAsync(createReq);
            Assert.Equal(HttpStatusCode.Created, createResp.StatusCode);

            // 2. READ by ID
            var getReq = new HttpRequestMessage(HttpMethod.Get, $"/api/templates/{newTemplate.Id}");
            getReq.Headers.Add("X-API-Key", ValidApiKey);
            var getResp = await _client.SendAsync(getReq);
            Assert.Equal(HttpStatusCode.OK, getResp.StatusCode);

            var fetched = JsonSerializer.Deserialize<TemplateDto>(await getResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(fetched);
            Assert.Equal(newTemplate.Name, fetched.Name);

            // 3. READ ALL
            var getAllReq = new HttpRequestMessage(HttpMethod.Get, "/api/templates");
            getAllReq.Headers.Add("X-API-Key", ValidApiKey);
            var getAllResp = await _client.SendAsync(getAllReq);
            Assert.Equal(HttpStatusCode.OK, getAllResp.StatusCode);

            var allList = JsonSerializer.Deserialize<List<TemplateDto>>(await getAllResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(allList);
            Assert.Contains(allList, t => t.Id == newTemplate.Id);

            // 4. UPDATE
            newTemplate.Name = "Updated Integration Test Template";
            var updateReq = new HttpRequestMessage(HttpMethod.Put, $"/api/templates/{newTemplate.Id}");
            updateReq.Headers.Add("X-API-Key", ValidApiKey);
            updateReq.Content = new StringContent(JsonSerializer.Serialize(newTemplate), Encoding.UTF8, "application/json");
            var updateResp = await _client.SendAsync(updateReq);
            Assert.Equal(HttpStatusCode.OK, updateResp.StatusCode);

            // 5. DELETE
            var deleteReq = new HttpRequestMessage(HttpMethod.Delete, $"/api/templates/{newTemplate.Id}");
            deleteReq.Headers.Add("X-API-Key", ValidApiKey);
            var deleteResp = await _client.SendAsync(deleteReq);
            Assert.Equal(HttpStatusCode.NoContent, deleteResp.StatusCode);

            // 6. CONFIRM 404
            var confirmReq = new HttpRequestMessage(HttpMethod.Get, $"/api/templates/{newTemplate.Id}");
            confirmReq.Headers.Add("X-API-Key", ValidApiKey);
            var confirmResp = await _client.SendAsync(confirmReq);
            Assert.Equal(HttpStatusCode.NotFound, confirmResp.StatusCode);
        }

        [Fact]
        public async Task Template_GetNonExistent_ReturnsNotFound()
        {
            var request = new HttpRequestMessage(HttpMethod.Get, "/api/templates/non-existent-tpl-xyz");
            request.Headers.Add("X-API-Key", ValidApiKey);

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.NotFound, response.StatusCode);
        }

        [Fact]
        public async Task Template_UpdateNonExistent_ReturnsNotFound()
        {
            var request = new HttpRequestMessage(HttpMethod.Put, "/api/templates/non-existent-tpl-xyz");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new TemplateDto { Name = "Updated" }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.NotFound, response.StatusCode);
        }

        [Fact]
        public async Task Template_DeleteNonExistent_ReturnsNotFound()
        {
            var request = new HttpRequestMessage(HttpMethod.Delete, "/api/templates/non-existent-tpl-xyz");
            request.Headers.Add("X-API-Key", ValidApiKey);

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.NotFound, response.StatusCode);
        }

        [Fact]
        public async Task CreateTemplate_MissingName_ReturnsBadRequest()
        {
            var invalidTpl = new TemplateDto
            {
                Id = $"test-tpl-{Guid.NewGuid():N}",
                Name = "" // Empty name
            };

            var request = new HttpRequestMessage(HttpMethod.Post, "/api/templates");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(JsonSerializer.Serialize(invalidTpl), Encoding.UTF8, "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
        }

        [Fact]
        public async Task CreateTemplate_DuplicateId_ReturnsConflict()
        {
            var duplicateTpl = new TemplateDto
            {
                Id = "tpl-001", // Already seeded in DB
                Name = "Duplicate Template"
            };

            var request = new HttpRequestMessage(HttpMethod.Post, "/api/templates");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(JsonSerializer.Serialize(duplicateTpl), Encoding.UTF8, "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.Conflict, response.StatusCode);
        }

        [Fact]
        public async Task TemplateSingularRoute_CrudLifecycle_Succeeds()
        {
            var id = $"singular-tpl-{Guid.NewGuid():N}".Substring(0, 20);
            var dto = new TemplateDto
            {
                Id = id,
                Name = "Singular Endpoint Template",
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto> { new ParagraphDto { Style = "Normal", Text = "Body" } }
                }
            };

            var postReq = new HttpRequestMessage(HttpMethod.Post, "/api/template");
            postReq.Headers.Add("X-API-Key", ValidApiKey);
            postReq.Content = new StringContent(JsonSerializer.Serialize(dto), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(postReq)).StatusCode);

            var getReq = new HttpRequestMessage(HttpMethod.Get, $"/api/template/{id}");
            getReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(getReq)).StatusCode);

            dto.Name = "Updated Singular Template";
            var putReq = new HttpRequestMessage(HttpMethod.Put, $"/api/template/{id}");
            putReq.Headers.Add("X-API-Key", ValidApiKey);
            putReq.Content = new StringContent(JsonSerializer.Serialize(dto), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(putReq)).StatusCode);

            var delReq = new HttpRequestMessage(HttpMethod.Delete, $"/api/template/{id}");
            delReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.NoContent, (await _client.SendAsync(delReq)).StatusCode);
        }

        [Fact]
        public async Task PatchTemplateCategory_OnIsolatedTemplate_SetsAndClearsCategory()
        {
            // Fetch an existing category ID without mutating any seeded template (e.g. tpl-001)
            var catsReq = new HttpRequestMessage(HttpMethod.Get, "/api/management/categories");
            catsReq.Headers.Add("X-API-Key", ValidApiKey);
            var catsResp = await _client.SendAsync(catsReq);
            Assert.Equal(HttpStatusCode.OK, catsResp.StatusCode);
            var categories = JsonSerializer.Deserialize<List<TemplateCategoryDto>>(await catsResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(categories);
            Assert.NotEmpty(categories!);
            var targetCategoryId = categories[0].Id;

            var tplId = $"cat-patch-{Guid.NewGuid():N}".Substring(0, 20);
            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/templates");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(JsonSerializer.Serialize(new TemplateDto
            {
                Id = tplId,
                Name = "Isolated Category Patch Template",
                CategoryId = targetCategoryId
            }, JsonOptions), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(createReq)).StatusCode);

            // Clear category to null
            var clearReq = new HttpRequestMessage(HttpMethod.Patch, $"/api/templates/{tplId}/category");
            clearReq.Headers.Add("X-API-Key", ValidApiKey);
            clearReq.Content = new StringContent("{\"categoryId\":null}", Encoding.UTF8, "application/json");
            var clearResp = await _client.SendAsync(clearReq);
            Assert.Equal(HttpStatusCode.OK, clearResp.StatusCode);
            var cleared = JsonSerializer.Deserialize<TemplateDto>(await clearResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(cleared);
            Assert.Null(cleared!.CategoryId);

            // Set category back
            var setReq = new HttpRequestMessage(HttpMethod.Patch, $"/api/templates/{tplId}/category");
            setReq.Headers.Add("X-API-Key", ValidApiKey);
            setReq.Content = new StringContent($"{{\"categoryId\":{targetCategoryId}}}", Encoding.UTF8, "application/json");
            var setResp = await _client.SendAsync(setReq);
            Assert.Equal(HttpStatusCode.OK, setResp.StatusCode);
            var updated = JsonSerializer.Deserialize<TemplateDto>(await setResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(updated);
            Assert.Equal(targetCategoryId, updated!.CategoryId);

            // Cleanup
            var delReq = new HttpRequestMessage(HttpMethod.Delete, $"/api/templates/{tplId}");
            delReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.NoContent, (await _client.SendAsync(delReq)).StatusCode);
        }

        [Fact]
        public async Task SeededGostTemplate_AndImportEndpoint_WorkEndToEnd()
        {
            // 1. Seeded tpl-gost-stend should be served with full rich structure
            var getSeededReq = new HttpRequestMessage(HttpMethod.Get, "/api/templates/tpl-gost-stend");
            getSeededReq.Headers.Add("X-API-Key", ValidApiKey);
            var getSeededResp = await _client.SendAsync(getSeededReq);
            Assert.Equal(HttpStatusCode.OK, getSeededResp.StatusCode);

            var seeded = JsonSerializer.Deserialize<TemplateDto>(await getSeededResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(seeded);
            Assert.True(seeded!.Content.SuppressAutoTitle);
            Assert.NotNull(seeded.Content.Blocks);
            Assert.NotEmpty(seeded.Content.Blocks!);
            Assert.NotNull(seeded.Settings.PageSetup);
            Assert.NotNull(seeded.Settings.HeadersFooters);
            Assert.NotNull(seeded.Settings.Styles);

            // 2. Upload .dotx via POST /api/templates/import using ApiClient
            var dotxPath = Path.Combine(AppContext.BaseDirectory, "TestData", "new_GOST_stend.dotx");
            using var api = new ApiClient(new ClientConfig
            {
                ServerUrl = _client.BaseAddress!.ToString(),
                ApiKey = ValidApiKey,
                TimeoutSeconds = 30,
                MaxRetries = 1
            }, _factory.CreateClient());

            var imported = await api.ImportTemplateFileAsync(dotxPath, name: "Импортированный ГОСТ");
            Assert.Equal("Импортированный ГОСТ", imported.Name);
            Assert.NotNull(imported.Content.Blocks);
            Assert.True(imported.Content.Tables.Count >= 2);
            Assert.NotNull(imported.Settings.StructureConfig);

            // 3. Invalid extension rejected with 400
            using var badMultipart = new MultipartFormDataContent();
            badMultipart.Add(new ByteArrayContent(Encoding.UTF8.GetBytes("not a template")), "file", "bad.txt");
            var badReq = new HttpRequestMessage(HttpMethod.Post, "/api/templates/import") { Content = badMultipart };
            badReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.BadRequest, (await _client.SendAsync(badReq)).StatusCode);
        }

        [Fact]
        public async Task JsonPersistence_TemplatesAndDocuments_SavedUpdatedAndDeletedOnDisk()
        {
            // 1. Seeded files should automatically exist on disk in UTF-8 without Unicode-escaped Cyrillic
            var seededGostJsonPath = Path.Combine(_factory.TemplatesJsonTestDir, "tpl-gost-stend.json");
            var seededTpl001JsonPath = Path.Combine(_factory.TemplatesJsonTestDir, "tpl-001.json");
            var seededDoc001JsonPath = Path.Combine(_factory.DocumentsJsonTestDir, "doc-001.json");

            Assert.True(File.Exists(seededGostJsonPath), $"Expected seeded GOST JSON at '{seededGostJsonPath}'");
            Assert.True(File.Exists(seededTpl001JsonPath), $"Expected seeded tpl-001 JSON at '{seededTpl001JsonPath}'");
            Assert.True(File.Exists(seededDoc001JsonPath), $"Expected seeded doc-001 JSON at '{seededDoc001JsonPath}'");

            var gostJsonText = await File.ReadAllTextAsync(seededGostJsonPath, Encoding.UTF8);
            Assert.Contains("Типовой шаблон ГОСТ", gostJsonText);
            Assert.Contains("Предисловие", gostJsonText);

            // 2. Create -> Update -> Delete template persists and removes .json file
            var tplId = $"json-tpl-{Guid.NewGuid():N}".Substring(0, 18);
            var tplPath = Path.Combine(_factory.TemplatesJsonTestDir, $"{tplId}.json");

            var createTplReq = new HttpRequestMessage(HttpMethod.Post, "/api/templates");
            createTplReq.Headers.Add("X-API-Key", ValidApiKey);
            createTplReq.Content = new StringContent(JsonSerializer.Serialize(new TemplateDto
            {
                Id = tplId,
                Name = "Тестовый JSON шаблон",
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto> { new ParagraphDto { Style = "Heading1", Text = "Заголовок" } }
                }
            }), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(createTplReq)).StatusCode);
            Assert.True(File.Exists(tplPath));
            Assert.Contains("Тестовый JSON шаблон", await File.ReadAllTextAsync(tplPath, Encoding.UTF8));

            var updateTplReq = new HttpRequestMessage(HttpMethod.Put, $"/api/templates/{tplId}");
            updateTplReq.Headers.Add("X-API-Key", ValidApiKey);
            updateTplReq.Content = new StringContent(JsonSerializer.Serialize(new TemplateDto
            {
                Id = tplId,
                Name = "Обновлённый JSON шаблон"
            }), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(updateTplReq)).StatusCode);
            Assert.Contains("Обновлённый JSON шаблон", await File.ReadAllTextAsync(tplPath, Encoding.UTF8));

            var deleteTplReq = new HttpRequestMessage(HttpMethod.Delete, $"/api/templates/{tplId}");
            deleteTplReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.NoContent, (await _client.SendAsync(deleteTplReq)).StatusCode);
            Assert.False(File.Exists(tplPath));

            // 3. Create & update document persists and updates .json file
            var docId = $"json-doc-{Guid.NewGuid():N}".Substring(0, 18);
            var docPath = Path.Combine(_factory.DocumentsJsonTestDir, $"{docId}.json");

            var createDocReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            createDocReq.Headers.Add("X-API-Key", ValidApiKey);
            createDocReq.Content = new StringContent(JsonSerializer.Serialize(new DocumentDto
            {
                Id = docId,
                Title = "Документ для JSON v1",
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto> { new ParagraphDto { Style = "Normal", Text = "Текст v1" } }
                }
            }), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(createDocReq)).StatusCode);
            Assert.True(File.Exists(docPath));
            Assert.Contains("Документ для JSON v1", await File.ReadAllTextAsync(docPath, Encoding.UTF8));

            var updateDocReq = new HttpRequestMessage(HttpMethod.Put, $"/api/documents/{docId}");
            updateDocReq.Headers.Add("X-API-Key", ValidApiKey);
            updateDocReq.Content = new StringContent(JsonSerializer.Serialize(new DocumentDto
            {
                Id = docId,
                Title = "Документ для JSON v2"
            }), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(updateDocReq)).StatusCode);
            Assert.Contains("Документ для JSON v2", await File.ReadAllTextAsync(docPath, Encoding.UTF8));
        }

        [Fact]
        public async Task TemplatesSearch_FindsTemplateByNameIdAndJsonContent()
        {
            // Search by Cyrillic content nested inside DocumentStructureJson ("Предисловие" / "Кодекс")
            var byJsonReq = new HttpRequestMessage(HttpMethod.Get, "/api/templates?search=" + Uri.EscapeDataString("предисловие"));
            byJsonReq.Headers.Add("X-API-Key", ValidApiKey);
            var byJsonResp = await _client.SendAsync(byJsonReq);
            Assert.Equal(HttpStatusCode.OK, byJsonResp.StatusCode);
            var byJsonItems = JsonSerializer.Deserialize<List<TemplateDto>>(await byJsonResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(byJsonItems);
            Assert.Contains(byJsonItems!, t => t.Id == "tpl-gost-stend");

            // Search by template Name (case-insensitive Cyrillic)
            var byNameReq = new HttpRequestMessage(HttpMethod.Get, "/api/templates?search=" + Uri.EscapeDataString("гост"));
            byNameReq.Headers.Add("X-API-Key", ValidApiKey);
            var byNameResp = await _client.SendAsync(byNameReq);
            Assert.Equal(HttpStatusCode.OK, byNameResp.StatusCode);
            var byNameItems = JsonSerializer.Deserialize<List<TemplateDto>>(await byNameResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(byNameItems);
            Assert.Contains(byNameItems!, t => t.Id == "tpl-gost-stend");

            // Search by ID
            var byIdReq = new HttpRequestMessage(HttpMethod.Get, "/api/templates?search=tpl-001");
            byIdReq.Headers.Add("X-API-Key", ValidApiKey);
            var byIdResp = await _client.SendAsync(byIdReq);
            Assert.Equal(HttpStatusCode.OK, byIdResp.StatusCode);
            var byIdItems = JsonSerializer.Deserialize<List<TemplateDto>>(await byIdResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(byIdItems);
            Assert.Single(byIdItems!);
            Assert.Equal("tpl-001", byIdItems![0].Id);

            // Non-matching search returns empty array
            var emptyReq = new HttpRequestMessage(HttpMethod.Get, "/api/templates?search=nonexistent-xyz-999");
            emptyReq.Headers.Add("X-API-Key", ValidApiKey);
            var emptyResp = await _client.SendAsync(emptyReq);
            Assert.Equal(HttpStatusCode.OK, emptyResp.StatusCode);
            var emptyItems = JsonSerializer.Deserialize<List<TemplateDto>>(await emptyResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(emptyItems);
            Assert.Empty(emptyItems!);
        }

        [Fact]
        public async Task ServerStorage_ContainsNoDotxFiles_AfterSeedAndImport()
        {
            var dotxPath = Path.Combine(AppContext.BaseDirectory, "TestData", "new_GOST_stend.dotx");
            Assert.True(File.Exists(dotxPath));

            using var api = new ApiClient(new ClientConfig
            {
                ServerUrl = _client.BaseAddress!.ToString(),
                ApiKey = ValidApiKey,
                TimeoutSeconds = 30,
                MaxRetries = 1
            }, _factory.CreateClient());

            var imported = await api.ImportTemplateFileAsync(dotxPath, name: "Проверка хранения только JSON");
            Assert.NotNull(imported);

            // Server App_Data/templates in output & test storage must contain ONLY .json files, never .dotx
            var serverTemplatesDir = Path.Combine(AppContext.BaseDirectory, "App_Data", "templates");
            if (Directory.Exists(serverTemplatesDir))
            {
                Assert.Empty(Directory.GetFiles(serverTemplatesDir, "*.dotx", SearchOption.AllDirectories));
            }
            Assert.Empty(Directory.GetFiles(_factory.TemplatesJsonTestDir, "*.dotx", SearchOption.AllDirectories));
            Assert.True(File.Exists(Path.Combine(_factory.TemplatesJsonTestDir, $"{imported.Id}.json")));
        }

        [Fact]
        public async Task UpdateTemplate_WebEditPreservesImagesAndHeadersFooters_AndIsSearchable()
        {
            // Fetch rich GOST template (has embedded logo image, headers/footers, structured tables)
            var getReq = new HttpRequestMessage(HttpMethod.Get, "/api/templates/tpl-gost-stend");
            getReq.Headers.Add("X-API-Key", ValidApiKey);
            var getResp = await _client.SendAsync(getReq);
            Assert.Equal(HttpStatusCode.OK, getResp.StatusCode);
            var template = JsonSerializer.Deserialize<TemplateDto>(await getResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(template);

            // Create an isolated copy to edit via PUT (like the web editor does)
            var copyId = $"tpl-webedit-{Guid.NewGuid():N}".Substring(0, 20);
            template!.Id = copyId;
            template.Name = "Копия ГОСТ для веб-редактирования";

            var postReq = new HttpRequestMessage(HttpMethod.Post, "/api/templates");
            postReq.Headers.Add("X-API-Key", ValidApiKey);
            postReq.Content = new StringContent(JsonSerializer.Serialize(template, JsonOptions), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(postReq)).StatusCode);

            // Simulate web inline edit on a paragraph and template title
            const string editedMarker = "Отредактировано в веб-карточке 2026";
            var firstParaBlock = template.Content.Blocks!.First(b => b.Type == "paragraph" && b.Paragraph != null && !string.IsNullOrWhiteSpace(b.Paragraph.Text));
            firstParaBlock.Paragraph!.Text = editedMarker;
            if (firstParaBlock.Paragraph.Runs != null && firstParaBlock.Paragraph.Runs.Count > 0)
            {
                firstParaBlock.Paragraph.Runs[0].Text = editedMarker;
            }
            template.Name = "ГОСТ после правки в вебе";

            var putReq = new HttpRequestMessage(HttpMethod.Put, $"/api/templates/{copyId}");
            putReq.Headers.Add("X-API-Key", ValidApiKey);
            putReq.Content = new StringContent(JsonSerializer.Serialize(template, JsonOptions), Encoding.UTF8, "application/json");
            var putResp = await _client.SendAsync(putReq);
            Assert.Equal(HttpStatusCode.OK, putResp.StatusCode);

            var updated = JsonSerializer.Deserialize<TemplateDto>(await putResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(updated);
            Assert.Equal("ГОСТ после правки в вебе", updated!.Name);
            Assert.NotNull(updated.Settings.HeadersFooters?.Header);
            Assert.NotNull(updated.Settings.HeadersFooters?.FirstPageFooter);

            // Verify embedded logo image survived PUT intact
            var preservedLogo = updated.Content.Blocks!
                .Where(b => b.Type == "table" && b.Table?.StructuredRows != null)
                .SelectMany(b => b.Table!.StructuredRows!)
                .SelectMany(r => r.Cells)
                .SelectMany(c => c.Paragraphs)
                .SelectMany(p => p.Runs ?? new List<TextRunDto>())
                .Select(r => r.Image)
                .FirstOrDefault(img => img != null && !string.IsNullOrWhiteSpace(img.Base64Data));
            Assert.NotNull(preservedLogo);

            // Verify edited Cyrillic text is immediately searchable in DB
            var searchReq = new HttpRequestMessage(HttpMethod.Get, "/api/templates?search=" + Uri.EscapeDataString("веб-карточке 2026"));
            searchReq.Headers.Add("X-API-Key", ValidApiKey);
            var searchResp = await _client.SendAsync(searchReq);
            Assert.Equal(HttpStatusCode.OK, searchResp.StatusCode);
            var matches = JsonSerializer.Deserialize<List<TemplateDto>>(await searchResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(matches);
            Assert.Contains(matches!, t => t.Id == copyId);
        }

        [Fact]
        public async Task JsonFileStorageService_WhenMirrorDisabled_StoresOnlyInDbAndWritesNoDiskFiles()
        {
            var tempDir = Path.Combine(Path.GetTempPath(), $"WordNoMirror_{Guid.NewGuid():N}");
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
                        ["Storage:TemplatesJsonPath"] = Path.Combine(tempDir, "templates"),
                        ["Storage:DocumentsJsonPath"] = Path.Combine(tempDir, "documents"),
                        ["Storage:MirrorJsonToDisk"] = "false"
                    })
                    .Build();

                var env = _factory.Services.GetRequiredService<IWebHostEnvironment>();
                var storage = new JsonFileStorageService(env, config, NullLogger<JsonFileStorageService>.Instance);
                Assert.False(storage.IsMirrorEnabled);

                ITemplateService svc = new TemplateService(db, storage);
                var created = await svc.CreateAsync(new TemplateDto
                {
                    Id = "tpl-db-only",
                    Name = "Только в БД",
                    Content = new DocumentContentDto
                    {
                        Paragraphs = new List<ParagraphDto> { new ParagraphDto { Style = "Normal", Text = "Хранится строго в БД" } }
                    }
                });

                Assert.True(created.IsSuccess);
                Assert.Equal(StatusCodes.Status201Created, created.StatusCode);

                // DB contains the template and search works, while disk contains ZERO .json files
                var found = await svc.GetAllAsync(search: "строго в БД");
                Assert.Single(found.Items);
                Assert.Equal(1, found.TotalCount);
                Assert.Equal("tpl-db-only", found.Items[0].Id);
                Assert.Empty(Directory.GetFiles(tempDir, "*.json", SearchOption.AllDirectories));
            }
            finally
            {
                try { Directory.Delete(tempDir, recursive: true); } catch { }
            }
        }

        [Fact]
        public async Task BatchGenerateZip_GostTemplateWithRows_ReturnsValidZipWithSubstitutedFieldsAndPreservedLogo()
        {
            var batchRequest = new BatchGenerateRequest
            {
                FileNameTemplate = "{index}_{НД}.docx",
                RegisterDocuments = true,
                Rows = new List<Dictionary<string, string>>
                {
                    new()
                    {
                        ["НД"] = "ГОСТ Р 100.1-2026",
                        ["групповой заголовок"] = "Информационные технологии",
                        ["заголовок НД"] = "Системы электронного документооборота",
                        ["подзаголовок"] = "Часть 1. Общие требования",
                        ["наименование на английском"] = "Electronic document management systems",
                        ["kodeks_construct_hf_fullname"] = "ГОСТ Р 100.1-2026"
                    },
                    new()
                    {
                        ["НД"] = "ГОСТ Р 100.2-2026",
                        ["групповой заголовок"] = "Программная инженерия",
                        ["заголовок НД"] = "Пакетная генерация документов OpenXML",
                        ["подзаголовок"] = "Часть 2. Методы испытаний",
                        ["наименование на английском"] = "Batch OpenXML document generation",
                        ["kodeks_construct_hf_fullname"] = "ГОСТ Р 100.2-2026"
                    },
                    new()
                    {
                        ["НД"] = "ГОСТ Р 100.3-2026",
                        ["групповой заголовок"] = "Безопасность данных",
                        ["заголовок НД"] = "Контроль версий нормативных документов",
                        ["подзаголовок"] = "Часть 3. Визуальный анализ изменений"
                    }
                }
            };

            var req = new HttpRequestMessage(HttpMethod.Post, "/api/templates/tpl-gost-stend/batch-generate");
            req.Headers.Add("X-API-Key", ValidApiKey);
            req.Content = new StringContent(JsonSerializer.Serialize(batchRequest, JsonOptions), Encoding.UTF8, "application/json");

            var resp = await _client.SendAsync(req);
            Assert.Equal(HttpStatusCode.OK, resp.StatusCode);
            Assert.Equal("application/zip", resp.Content.Headers.ContentType?.MediaType);

            var zipBytes = await resp.Content.ReadAsByteArrayAsync();
            Assert.True(zipBytes.Length > 1000);

            using var zipMs = new MemoryStream(zipBytes);
            using var archive = new ZipArchive(zipMs, ZipArchiveMode.Read);

            Assert.Equal(3, archive.Entries.Count);
            Assert.All(archive.Entries, e => Assert.EndsWith(".docx", e.Name, StringComparison.OrdinalIgnoreCase));

            var expectedTitles = new[]
            {
                "Системы электронного документооборота",
                "Пакетная генерация документов OpenXML",
                "Контроль версий нормативных документов"
            };
            var expectedGroups = new[]
            {
                "Информационные технологии",
                "Программная инженерия",
                "Безопасность данных"
            };
            var expectedCodes = new[]
            {
                "ГОСТ Р 100.1-2026",
                "ГОСТ Р 100.2-2026",
                "ГОСТ Р 100.3-2026"
            };

            for (int i = 0; i < archive.Entries.Count; i++)
            {
                var entry = archive.Entries[i];
                using var entryMs = new MemoryStream();
                using (var es = entry.Open())
                {
                    await es.CopyToAsync(entryMs);
                }
                entryMs.Position = 0;

                var extracted = OpenXmlTemplateExtractor.ExtractDocumentFromStream(entryMs, entry.Name);
                Assert.NotNull(extracted);
                Assert.NotNull(extracted.Content.Blocks);

                // Collect all body text (paragraphs + tables)
                var allParagraphTexts = extracted.Content.Paragraphs.Select(p => p.Text).ToList();
                var allTableCellTexts = extracted.Content.Tables
                    .SelectMany(t => t.Rows)
                    .SelectMany(r => r)
                    .ToList();

                Assert.Contains(allParagraphTexts, t => t.Contains(expectedTitles[i]));
                Assert.Contains(allParagraphTexts, t => t.Contains(expectedGroups[i]));
                Assert.Contains(allTableCellTexts, t => t.Contains(expectedCodes[i]));

                // Verify embedded logo image survived Mail Merge and OpenXML export intact
                var embeddedLogo = extracted.Content.Blocks!
                    .Where(b => b.Type == "table" && b.Table?.StructuredRows != null)
                    .SelectMany(b => b.Table!.StructuredRows!)
                    .SelectMany(r => r.Cells)
                    .SelectMany(c => c.Paragraphs)
                    .SelectMany(p => p.Runs ?? new List<TextRunDto>())
                    .Select(r => r.Image)
                    .FirstOrDefault(img => img != null && !string.IsNullOrWhiteSpace(img.Base64Data));
                Assert.NotNull(embeddedLogo);
            }

            // Since RegisterDocuments=true, verify generated documents were registered in Documents table
            var docsReq = new HttpRequestMessage(HttpMethod.Get, "/api/documents");
            docsReq.Headers.Add("X-API-Key", ValidApiKey);
            var docsResp = await _client.SendAsync(docsReq);
            Assert.Equal(HttpStatusCode.OK, docsResp.StatusCode);
            var docs = JsonSerializer.Deserialize<List<DocumentSummaryDto>>(await docsResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(docs);
            foreach (var title in expectedTitles)
            {
                Assert.Contains(docs!, d => d.Title == title && d.Version == 1);
            }
        }

        [Fact]
        public async Task BatchGenerateZip_EmptyRowsOrOver100RowsOrMissingTemplate_ReturnsExpectedErrorStatus()
        {
            // 1. Empty rows list -> 400 Bad Request
            var emptyReq = new HttpRequestMessage(HttpMethod.Post, "/api/templates/tpl-gost-stend/batch-generate");
            emptyReq.Headers.Add("X-API-Key", ValidApiKey);
            emptyReq.Content = new StringContent(
                JsonSerializer.Serialize(new BatchGenerateRequest { Rows = new List<Dictionary<string, string>>() }, JsonOptions),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.BadRequest, (await _client.SendAsync(emptyReq)).StatusCode);

            // 2. > 100 rows (101 rows) -> 400 Bad Request
            var tooManyRows = Enumerable.Range(1, 101)
                .Select(i => new Dictionary<string, string> { ["заголовок НД"] = $"Документ {i}" })
                .ToList();
            var overLimitReq = new HttpRequestMessage(HttpMethod.Post, "/api/templates/tpl-gost-stend/batch-generate");
            overLimitReq.Headers.Add("X-API-Key", ValidApiKey);
            overLimitReq.Content = new StringContent(
                JsonSerializer.Serialize(new BatchGenerateRequest { Rows = tooManyRows }, JsonOptions),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.BadRequest, (await _client.SendAsync(overLimitReq)).StatusCode);

            // 3. Non-existent template -> 404 Not Found
            var missingTplReq = new HttpRequestMessage(HttpMethod.Post, "/api/templates/tpl-does-not-exist/batch-generate");
            missingTplReq.Headers.Add("X-API-Key", ValidApiKey);
            missingTplReq.Content = new StringContent(
                JsonSerializer.Serialize(new BatchGenerateRequest
                {
                    Rows = new List<Dictionary<string, string>> { new() { ["заголовок НД"] = "Тест" } }
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");
            Assert.Equal(HttpStatusCode.NotFound, (await _client.SendAsync(missingTplReq)).StatusCode);
        }

        [Fact]
        public async Task TemplatesList_ReturnsLightweightSummaryWithPaginationAndSqlSearchWithoutJsonKeys()
        {
            // 1. Paginated GET /api/templates returns lightweight summary (no content/base64Data) and X-Total-Count header
            var pageReq = new HttpRequestMessage(HttpMethod.Get, "/api/templates?page=1&pageSize=1");
            pageReq.Headers.Add("X-API-Key", ValidApiKey);
            var pageResp = await _client.SendAsync(pageReq);
            Assert.Equal(HttpStatusCode.OK, pageResp.StatusCode);
            Assert.True(pageResp.Headers.TryGetValues("X-Total-Count", out var totalVals));
            Assert.True(int.Parse(totalVals!.First()) >= 2);

            var rawListJson = await pageResp.Content.ReadAsStringAsync();
            Assert.DoesNotContain("\"base64Data\"", rawListJson, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("\"paragraphs\"", rawListJson, StringComparison.OrdinalIgnoreCase);

            var pageItems = JsonSerializer.Deserialize<List<TemplateSummaryDto>>(rawListJson, JsonOptions);
            Assert.NotNull(pageItems);
            Assert.Single(pageItems!);

            // 2. Searching for JSON structural keys ("fontSize", "base64Data", "structuredRows") must NOT match templates
            foreach (var jsonKey in new[] { "fontSize", "base64Data", "structuredRows" })
            {
                var jsonKeySearchReq = new HttpRequestMessage(HttpMethod.Get, $"/api/templates?search={Uri.EscapeDataString(jsonKey)}");
                jsonKeySearchReq.Headers.Add("X-API-Key", ValidApiKey);
                var jsonKeySearchResp = await _client.SendAsync(jsonKeySearchReq);
                Assert.Equal(HttpStatusCode.OK, jsonKeySearchResp.StatusCode);
                var keyMatches = JsonSerializer.Deserialize<List<TemplateSummaryDto>>(await jsonKeySearchResp.Content.ReadAsStringAsync(), JsonOptions);
                Assert.NotNull(keyMatches);
                Assert.Empty(keyMatches!);
            }

            // 3. tpl-001 has no word "paragraphs" in its text/description, so ?search=paragraphs must NOT match it
            var paraSearchReq = new HttpRequestMessage(HttpMethod.Get, "/api/templates?search=paragraphs");
            paraSearchReq.Headers.Add("X-API-Key", ValidApiKey);
            var paraSearchResp = await _client.SendAsync(paraSearchReq);
            Assert.Equal(HttpStatusCode.OK, paraSearchResp.StatusCode);
            var paraMatches = JsonSerializer.Deserialize<List<TemplateSummaryDto>>(await paraSearchResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(paraMatches);
            Assert.DoesNotContain(paraMatches!, t => t.Id == "tpl-001");
        }

        [Fact]
        public async Task UpdateTemplate_PutWithNullCategoryClearsCategory_AndDbStoresCompactJson()
        {
            var catsReq = new HttpRequestMessage(HttpMethod.Get, "/api/management/categories");
            catsReq.Headers.Add("X-API-Key", ValidApiKey);
            var cats = JsonSerializer.Deserialize<List<TemplateCategoryDto>>(
                await (await _client.SendAsync(catsReq)).Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(cats);
            Assert.NotEmpty(cats!);

            var tplId = $"tpl-catnull-{Guid.NewGuid():N}".Substring(0, 20);
            var dto = new TemplateDto
            {
                Id = tplId,
                Name = "Шаблон для сброса категории через PUT",
                CategoryId = cats![0].Id,
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto> { new ParagraphDto { Style = "Normal", Text = "Компактный JSON в БД" } }
                }
            };

            var postReq = new HttpRequestMessage(HttpMethod.Post, "/api/templates");
            postReq.Headers.Add("X-API-Key", ValidApiKey);
            postReq.Content = new StringContent(JsonSerializer.Serialize(dto, JsonOptions), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(postReq)).StatusCode);

            // Reset CategoryId to null via PUT
            dto.CategoryId = null;
            var putReq = new HttpRequestMessage(HttpMethod.Put, $"/api/templates/{tplId}");
            putReq.Headers.Add("X-API-Key", ValidApiKey);
            putReq.Content = new StringContent(JsonSerializer.Serialize(dto, JsonOptions), Encoding.UTF8, "application/json");
            var putResp = await _client.SendAsync(putReq);
            Assert.Equal(HttpStatusCode.OK, putResp.StatusCode);
            var updated = JsonSerializer.Deserialize<TemplateDto>(await putResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(updated);
            Assert.Null(updated!.CategoryId);

            // Verify compact JSON (WriteIndented = false) stored in DB column
            using (var scope = _factory.Services.CreateScope())
            {
                var db = scope.ServiceProvider.GetRequiredService<AppDbContext>();
                var entity = await db.Templates.AsNoTracking().FirstOrDefaultAsync(t => t.Id == tplId);
                Assert.NotNull(entity);
                Assert.DoesNotContain("\n  \"", entity!.DocumentStructureJson);
                Assert.Contains("компактный json в бд", entity.SearchText);
            }

            // Cleanup
            var delReq = new HttpRequestMessage(HttpMethod.Delete, $"/api/templates/{tplId}");
            delReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.NoContent, (await _client.SendAsync(delReq)).StatusCode);
        }
    }
}
