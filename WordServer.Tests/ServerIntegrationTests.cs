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
using Microsoft.AspNetCore.Mvc.Testing;
using Microsoft.Data.Sqlite;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging.Abstractions;
using WordClient.Core.Configuration;
using WordClient.Core.Models;
using WordClient.Core.Operations;
using WordClient.Core.Services;
using WordServer.Api.Controllers;
using WordServer.Api.Data;
using WordServer.Api.Middleware;
using WordServer.Api.Services;
using Xunit;

namespace WordServer.Tests
{
    public class CustomWebApplicationFactory : WebApplicationFactory<Program>
    {
        private readonly SqliteConnection _inMemoryConnection;
        public string UploadsTestDir { get; }
        public string TemplatesJsonTestDir { get; }
        public string DocumentsJsonTestDir { get; }

        public CustomWebApplicationFactory()
        {
            // True SQLite in-memory database kept open for the lifetime of TestServer
            _inMemoryConnection = new SqliteConnection("DataSource=:memory:");
            _inMemoryConnection.Open();

            UploadsTestDir = Path.Combine(Path.GetTempPath(), $"WordUploadsTest_{Guid.NewGuid():N}");
            TemplatesJsonTestDir = Path.Combine(UploadsTestDir, "templates");
            DocumentsJsonTestDir = Path.Combine(UploadsTestDir, "documents");
            Directory.CreateDirectory(UploadsTestDir);
            Directory.CreateDirectory(TemplatesJsonTestDir);
            Directory.CreateDirectory(DocumentsJsonTestDir);
        }

        protected override void ConfigureWebHost(IWebHostBuilder builder)
        {
            builder.UseSetting("DatabaseProvider", "Sqlite");
            builder.UseSetting("Storage:UploadsPath", UploadsTestDir);
            builder.UseSetting("Storage:TemplatesJsonPath", TemplatesJsonTestDir);
            builder.UseSetting("Storage:DocumentsJsonPath", DocumentsJsonTestDir);

            builder.ConfigureServices(services =>
            {
                // Remove existing AppDbContext descriptor
                var descriptor = services.SingleOrDefault(d => d.ServiceType == typeof(DbContextOptions<AppDbContext>));
                if (descriptor != null)
                {
                    services.Remove(descriptor);
                }

                // Use shared SQLite in-memory connection for TestServer
                services.AddDbContext<AppDbContext>(options =>
                {
                    options.UseSqlite(_inMemoryConnection);
                });

                // Build service provider and initialize schema & seed data
                var sp = services.BuildServiceProvider();
                using var scope = sp.CreateScope();
                var db = scope.ServiceProvider.GetRequiredService<AppDbContext>();
                var jsonStorage = scope.ServiceProvider.GetService<JsonFileStorageService>();
                DbInitializer.InitializeAsync(db, jsonStorage).GetAwaiter().GetResult();
            });
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing)
            {
                _inMemoryConnection.Close();
                _inMemoryConnection.Dispose();
                try
                {
                    if (Directory.Exists(UploadsTestDir))
                    {
                        Directory.Delete(UploadsTestDir, recursive: true);
                    }
                }
                catch
                {
                    // Ignore cleanup error
                }
            }
        }
    }

    public class ServerIntegrationTests : IClassFixture<CustomWebApplicationFactory>
    {
        private readonly CustomWebApplicationFactory _factory;
        private readonly HttpClient _client;
        private const string ValidApiKey = "secret-internship-api-key-2026";
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true
        };

        public ServerIntegrationTests(CustomWebApplicationFactory factory)
        {
            _factory = factory;
            _client = factory.CreateClient();
        }

        [Fact]
        public async Task HealthCheck_ReturnsOkAndHealthyStatus()
        {
            var response = await _client.GetAsync("/api/health");
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);

            var content = await response.Content.ReadAsStringAsync();
            Assert.Contains("Healthy", content);
        }

        [Fact]
        public async Task AuthValidate_WithValidKey_ReturnsSuccess()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/auth/validate");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new AuthValidateRequest { ApiKey = ValidApiKey }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);

            var content = await response.Content.ReadAsStringAsync();
            var auth = JsonSerializer.Deserialize<AuthValidateResponse>(content, JsonOptions);
            Assert.NotNull(auth);
            Assert.True(auth.Valid);
        }

        [Fact]
        public async Task AuthValidate_WithInvalidKey_ReturnsUnauthorized()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/auth/validate");
            request.Headers.Add("X-API-Key", "invalid-key-999");
            request.Content = new StringContent(
                JsonSerializer.Serialize(new AuthValidateRequest { ApiKey = "invalid-key-999" }),
                Encoding.UTF8,
                "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.Unauthorized, response.StatusCode);
        }

        [Fact]
        public async Task ProtectedEndpoint_WithoutApiKey_Returns401Unauthorized()
        {
            var response = await _client.GetAsync("/api/templates");
            Assert.Equal(HttpStatusCode.Unauthorized, response.StatusCode);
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
        public async Task TextProcess_MalformedJson_ReturnsBadRequest()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/text/process");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent("{ malformed_json: true, missing_quotes }", Encoding.UTF8, "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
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
        public async Task GetDocument_EmptyId_ReturnsBadRequest()
        {
            var request = new HttpRequestMessage(HttpMethod.Get, "/api/documents/%20");
            request.Headers.Add("X-API-Key", ValidApiKey);

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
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
        public async Task CheckDocument_NullRequestBody_ReturnsBadRequest()
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "/api/documents/check");
            request.Headers.Add("X-API-Key", ValidApiKey);
            request.Content = new StringContent("null", Encoding.UTF8, "application/json");

            var response = await _client.SendAsync(request);
            Assert.Equal(HttpStatusCode.BadRequest, response.StatusCode);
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
        public async Task AuthValidate_ReturnsRealDatabaseUserAndRole()
        {
            var adminReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/validate");
            adminReq.Headers.Add("X-API-Key", ValidApiKey);
            adminReq.Content = new StringContent("{}", Encoding.UTF8, "application/json");

            var adminResp = await _client.SendAsync(adminReq);
            Assert.Equal(HttpStatusCode.OK, adminResp.StatusCode);
            var adminAuth = JsonSerializer.Deserialize<AuthValidateResponse>(await adminResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(adminAuth);
            Assert.True(adminAuth.Valid);
            Assert.Equal("admin", adminAuth.User);
            Assert.Equal("Admin", adminAuth.Role);

            var internReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/validate");
            internReq.Headers.Add("X-API-Key", "internship-key-demo");
            internReq.Content = new StringContent("{}", Encoding.UTF8, "application/json");

            var internResp = await _client.SendAsync(internReq);
            Assert.Equal(HttpStatusCode.OK, internResp.StatusCode);
            var internAuth = JsonSerializer.Deserialize<AuthValidateResponse>(await internResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(internAuth);
            Assert.Equal("ivan_intern", internAuth.User);
            Assert.Equal("Intern", internAuth.Role);
        }

        [Fact]
        public async Task UserManagement_CreateAndDeactivateUser_ControlsApiAccess()
        {
            var uniqueUser = $"tester_{Guid.NewGuid():N}".Substring(0, 16);
            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/management/users");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(
                JsonSerializer.Serialize(new CreateUserRequest
                {
                    Username = uniqueUser,
                    FullName = "QA Engineer",
                    Email = $"{uniqueUser}@company.local",
                    Role = "Reviewer"
                }),
                Encoding.UTF8,
                "application/json");

            var createResp = await _client.SendAsync(createReq);
            Assert.Equal(HttpStatusCode.Created, createResp.StatusCode);

            using var docJson = JsonDocument.Parse(await createResp.Content.ReadAsStringAsync());
            int userId = docJson.RootElement.GetProperty("id").GetInt32();
            string newApiKey = docJson.RootElement.GetProperty("apiKey").GetString()!;
            Assert.False(string.IsNullOrWhiteSpace(newApiKey));

            // New key works immediately
            var pingReq = new HttpRequestMessage(HttpMethod.Get, "/api/documents");
            pingReq.Headers.Add("X-API-Key", newApiKey);
            var pingResp = await _client.SendAsync(pingReq);
            Assert.Equal(HttpStatusCode.OK, pingResp.StatusCode);

            // Deactivate user
            var deactivateReq = new HttpRequestMessage(HttpMethod.Patch, $"/api/management/users/{userId}/status");
            deactivateReq.Headers.Add("X-API-Key", ValidApiKey);
            deactivateReq.Content = new StringContent(
                JsonSerializer.Serialize(new UpdateUserStatusRequest { IsActive = false }),
                Encoding.UTF8,
                "application/json");
            var deactivateResp = await _client.SendAsync(deactivateReq);
            Assert.Equal(HttpStatusCode.OK, deactivateResp.StatusCode);

            // Deactivated user's key is immediately rejected
            var blockedReq = new HttpRequestMessage(HttpMethod.Get, "/api/documents");
            blockedReq.Headers.Add("X-API-Key", newApiKey);
            var blockedResp = await _client.SendAsync(blockedReq);
            Assert.Equal(HttpStatusCode.Unauthorized, blockedResp.StatusCode);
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
        public async Task ProcessingHistory_RecordedAutomaticallyOnTextAndDocumentProcessing()
        {
            var markerDocId = $"hist-{Guid.NewGuid():N}";

            var textReq = new HttpRequestMessage(HttpMethod.Post, "/api/text/process");
            textReq.Headers.Add("X-API-Key", ValidApiKey);
            textReq.Content = new StringContent(JsonSerializer.Serialize(new TextProcessRequest
            {
                DocumentId = markerDocId,
                Text = "  Hello   world  ,  test! ",
                Operation = NormalizeOperation.OperationName
            }), Encoding.UTF8, "application/json");

            var textResp = await _client.SendAsync(textReq);
            Assert.Equal(HttpStatusCode.OK, textResp.StatusCode);
            var textResult = JsonSerializer.Deserialize<TextProcessResponse>(await textResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(textResult);
            Assert.True(textResult.Id > 0);
            Assert.Equal("Hello world, test!", textResult.Result);

            var histReq = new HttpRequestMessage(HttpMethod.Get, $"/api/management/history?documentId={markerDocId}");
            histReq.Headers.Add("X-API-Key", ValidApiKey);
            var histResp = await _client.SendAsync(histReq);
            Assert.Equal(HttpStatusCode.OK, histResp.StatusCode);

            var history = JsonSerializer.Deserialize<List<ProcessingHistoryDto>>(await histResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(history);
            Assert.Contains(history, h => h.DocumentId == markerDocId && h.Operation == NormalizeOperation.OperationName);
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
        public async Task Management_CategoriesCommentsAndSettings_FullFlow()
        {
            // Create category
            var catReq = new HttpRequestMessage(HttpMethod.Post, "/api/management/categories");
            catReq.Headers.Add("X-API-Key", ValidApiKey);
            catReq.Content = new StringContent(JsonSerializer.Serialize(new CreateCategoryRequest
            {
                Name = $"Legal-{Guid.NewGuid():N}".Substring(0, 14),
                Description = "Legal templates"
            }), Encoding.UTF8, "application/json");
            var catResp = await _client.SendAsync(catReq);
            Assert.Equal(HttpStatusCode.Created, catResp.StatusCode);
            var createdCat = JsonSerializer.Deserialize<TemplateCategoryDto>(await catResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(createdCat);

            // Create template linked to category and filter by categoryId
            var tplId = $"cat-tpl-{Guid.NewGuid():N}";
            var tplReq = new HttpRequestMessage(HttpMethod.Post, "/api/templates");
            tplReq.Headers.Add("X-API-Key", ValidApiKey);
            tplReq.Content = new StringContent(JsonSerializer.Serialize(new TemplateDto
            {
                Id = tplId,
                Name = "NDA Template",
                CategoryId = createdCat.Id
            }), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.Created, (await _client.SendAsync(tplReq)).StatusCode);

            var filterReq = new HttpRequestMessage(HttpMethod.Get, $"/api/templates?categoryId={createdCat.Id}");
            filterReq.Headers.Add("X-API-Key", ValidApiKey);
            var filterResp = await _client.SendAsync(filterReq);
            var filteredTemplates = JsonSerializer.Deserialize<List<TemplateDto>>(await filterResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.Single(filteredTemplates!);
            Assert.Equal(tplId, filteredTemplates![0].Id);

            // Create and resolve comment
            var cmtReq = new HttpRequestMessage(HttpMethod.Post, "/api/management/comments");
            cmtReq.Headers.Add("X-API-Key", ValidApiKey);
            cmtReq.Content = new StringContent(JsonSerializer.Serialize(new CreateCommentRequest
            {
                DocumentId = "doc-001",
                Comment = "Please verify Q4 figures."
            }), Encoding.UTF8, "application/json");
            var cmtResp = await _client.SendAsync(cmtReq);
            Assert.Equal(HttpStatusCode.Created, cmtResp.StatusCode);
            using var cmtJson = JsonDocument.Parse(await cmtResp.Content.ReadAsStringAsync());
            int commentId = cmtJson.RootElement.GetProperty("id").GetInt32();

            var resolveReq = new HttpRequestMessage(HttpMethod.Patch, $"/api/management/comments/{commentId}/resolve");
            resolveReq.Headers.Add("X-API-Key", ValidApiKey);
            resolveReq.Content = new StringContent(JsonSerializer.Serialize(new ResolveCommentRequest { Resolved = true }), Encoding.UTF8, "application/json");
            var resolveResp = await _client.SendAsync(resolveReq);
            Assert.Equal(HttpStatusCode.OK, resolveResp.StatusCode);

            // Upsert setting
            var setReq = new HttpRequestMessage(HttpMethod.Put, "/api/management/settings/DemoMode");
            setReq.Headers.Add("X-API-Key", ValidApiKey);
            setReq.Content = new StringContent(JsonSerializer.Serialize(new UpdateSettingRequest { Value = "false", Description = "Production mode" }), Encoding.UTF8, "application/json");
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(setReq)).StatusCode);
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
        public async Task PayloadExceedingConfiguredLimit_Returns413PayloadTooLarge()
        {
            using var limitedFactory = _factory.WithWebHostBuilder(builder =>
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
        public async Task ManagementAndOperationsGetEndpoints_ReturnOk()
        {
            string[] paths =
            {
                "/api/text/operations",
                "/api/management/users",
                "/api/management/categories",
                "/api/management/comments/doc-001",
                "/api/management/settings"
            };

            foreach (var path in paths)
            {
                var req = new HttpRequestMessage(HttpMethod.Get, path);
                req.Headers.Add("X-API-Key", ValidApiKey);
                var resp = await _client.SendAsync(req);
                Assert.Equal(HttpStatusCode.OK, resp.StatusCode);
            }
        }

        [Fact]
        public async Task ExceptionMiddleware_Handles413And400And500Gracefully()
        {
            // 413 from BadHttpRequestException
            var ctx413 = new DefaultHttpContext();
            ctx413.Response.Body = new MemoryStream();
            var mw413 = new ExceptionMiddleware(
                _ => throw new BadHttpRequestException("Request body too large", StatusCodes.Status413PayloadTooLarge),
                NullLogger<ExceptionMiddleware>.Instance);
            await mw413.InvokeAsync(ctx413);
            Assert.Equal(StatusCodes.Status413PayloadTooLarge, ctx413.Response.StatusCode);

            // 413 from multipart InvalidDataException
            var ctxMultipart = new DefaultHttpContext();
            ctxMultipart.Response.Body = new MemoryStream();
            var mwMultipart = new ExceptionMiddleware(
                _ => throw new InvalidDataException("Multipart body length limit 104857600 exceeded."),
                NullLogger<ExceptionMiddleware>.Instance);
            await mwMultipart.InvokeAsync(ctxMultipart);
            Assert.Equal(StatusCodes.Status413PayloadTooLarge, ctxMultipart.Response.StatusCode);

            // 400 from JsonException
            var ctxJson = new DefaultHttpContext();
            ctxJson.Response.Body = new MemoryStream();
            var mwJson = new ExceptionMiddleware(
                _ => throw new JsonException("Unexpected token"),
                NullLogger<ExceptionMiddleware>.Instance);
            await mwJson.InvokeAsync(ctxJson);
            Assert.Equal(StatusCodes.Status400BadRequest, ctxJson.Response.StatusCode);

            // 500 from unhandled Exception (also persists error log to DB)
            var ctx500 = new DefaultHttpContext
            {
                RequestServices = _factory.Services
            };
            ctx500.Request.Path = "/api/test/crash";
            ctx500.Response.Body = new MemoryStream();
            var mw500 = new ExceptionMiddleware(
                _ => throw new InvalidOperationException("Simulated unhandled server error"),
                NullLogger<ExceptionMiddleware>.Instance);
            await mw500.InvokeAsync(ctx500);
            Assert.Equal(StatusCodes.Status500InternalServerError, ctx500.Response.StatusCode);
        }

        [Fact]
        public async Task ApiClient_Validates100MbLimitAndReadsAppConfigFile()
        {
            var tempCfgPath = Path.Combine(Path.GetTempPath(), $"test_addin_{Guid.NewGuid():N}.config");
            try
            {
                File.WriteAllText(tempCfgPath,
                    "<?xml version=\"1.0\" encoding=\"utf-8\"?><configuration><appSettings>" +
                    "<add key=\"ServerUrl\" value=\"http://localhost:5055\" />" +
                    "<add key=\"ApiKey\" value=\"custom-key-test\" />" +
                    "<add key=\"TimeoutSeconds\" value=\"45\" />" +
                    "<add key=\"MaxRetries\" value=\"4\" />" +
                    "<add key=\"MaxFileSizeBytes\" value=\"1024\" />" +
                    "</appSettings></configuration>");

                var cfg = ClientConfig.LoadFromFile(tempCfgPath);
                Assert.Equal("http://localhost:5055", cfg.ServerUrl);
                Assert.Equal("custom-key-test", cfg.ApiKey);
                Assert.Equal(45, cfg.TimeoutSeconds);
                Assert.Equal(4, cfg.MaxRetries);
                Assert.Equal(1024, cfg.MaxFileSizeBytes);

                using var api = new ApiClient(cfg, _factory.CreateClient());
                await Assert.ThrowsAsync<InvalidOperationException>(() =>
                    api.ProcessDocumentAsync("doc-big", new string('X', 2048), UppercaseOperation.OperationName));
            }
            finally
            {
                if (File.Exists(tempCfgPath)) File.Delete(tempCfgPath);
            }
        }

        [Fact]
        public async Task AuthLoginAndChangePassword_WorksAndRejectsWrongPassword()
        {
            // Valid login for seeded admin
            var loginReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/login")
            {
                Content = new StringContent(
                    JsonSerializer.Serialize(new LoginRequest { Username = "admin", Password = "admin123" }),
                    Encoding.UTF8,
                    "application/json")
            };
            var loginResp = await _client.SendAsync(loginReq);
            Assert.Equal(HttpStatusCode.OK, loginResp.StatusCode);

            var auth = JsonSerializer.Deserialize<AuthValidateResponse>(await loginResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(auth);
            Assert.True(auth!.Valid);
            Assert.Equal("admin", auth.User);
            Assert.Equal("Admin", auth.Role);
            Assert.Equal(ValidApiKey, auth.ApiKey);

            // Wrong password -> 401
            var badReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/login")
            {
                Content = new StringContent(
                    JsonSerializer.Serialize(new LoginRequest { Username = "admin", Password = "wrong-password" }),
                    Encoding.UTF8,
                    "application/json")
            };
            Assert.Equal(HttpStatusCode.Unauthorized, (await _client.SendAsync(badReq)).StatusCode);

            // Change password for ivan_intern
            var cpReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/change-password")
            {
                Content = new StringContent(
                    JsonSerializer.Serialize(new ChangePasswordRequest
                    {
                        Username = "ivan_intern",
                        CurrentPassword = "ivan123",
                        NewPassword = "newpass456"
                    }),
                    Encoding.UTF8,
                    "application/json")
            };
            Assert.Equal(HttpStatusCode.OK, (await _client.SendAsync(cpReq)).StatusCode);

            // Old password now fails -> 401
            var oldLoginReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/login")
            {
                Content = new StringContent(
                    JsonSerializer.Serialize(new LoginRequest { Username = "ivan_intern", Password = "ivan123" }),
                    Encoding.UTF8,
                    "application/json")
            };
            Assert.Equal(HttpStatusCode.Unauthorized, (await _client.SendAsync(oldLoginReq)).StatusCode);

            // New password succeeds -> 200
            var newLoginReq = new HttpRequestMessage(HttpMethod.Post, "/api/auth/login")
            {
                Content = new StringContent(
                    JsonSerializer.Serialize(new LoginRequest { Username = "ivan_intern", Password = "newpass456" }),
                    Encoding.UTF8,
                    "application/json")
            };
            var newLoginResp = await _client.SendAsync(newLoginReq);
            Assert.Equal(HttpStatusCode.OK, newLoginResp.StatusCode);
            var ivanAuth = JsonSerializer.Deserialize<AuthValidateResponse>(await newLoginResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.Equal("internship-key-demo", ivanAuth!.ApiKey);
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
        public async Task WebDocumentCard_ServesStaticPage_WhileProtectingApi()
        {
            // Root serves index.html without requiring X-API-Key
            var rootResp = await _client.GetAsync("/");
            Assert.Equal(HttpStatusCode.OK, rootResp.StatusCode);
            Assert.Equal("text/html", rootResp.Content.Headers.ContentType?.MediaType);
            var html = await rootResp.Content.ReadAsStringAsync();
            Assert.Contains("Карточка документа", html);

            // API remains strictly protected
            var apiResp = await _client.GetAsync("/api/templates");
            Assert.Equal(HttpStatusCode.Unauthorized, apiResp.StatusCode);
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
        public async Task WebDocumentCard_ServesStage2EditAndImportControls()
        {
            var resp = await _client.GetAsync("/");
            Assert.Equal(HttpStatusCode.OK, resp.StatusCode);
            var html = await resp.Content.ReadAsStringAsync();

            Assert.Contains("id=\"editToggleBtn\"", html);
            Assert.Contains("id=\"saveEditBtn\"", html);
            Assert.Contains("id=\"openImportBtn\"", html);
            Assert.Contains("id=\"importModal\"", html);
            Assert.Contains("id=\"toggleHfInput\"", html);
            Assert.Contains("id=\"exportDocxBtn\"", html);
            Assert.Contains("id=\"createDocModal\"", html);
            Assert.Contains("id=\"inspCcSection\"", html);
            Assert.Contains("id=\"formatBar\"", html);
            Assert.Contains("id=\"fmtStyleSelect\"", html);
            Assert.Contains("id=\"fmtBoldBtn\"", html);
            Assert.Contains("id=\"fmtItalicBtn\"", html);
            Assert.Contains("id=\"fmtInsertFormulaBtn\"", html);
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
        public async Task ExportDocumentDocx_VersionRestore_CategoryPatch_AndDeleteDocument_WorkEndToEnd()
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

            // 5. Patch template category (set & clear)
            var patchCatReq = new HttpRequestMessage(HttpMethod.Patch, "/api/templates/tpl-001/category");
            patchCatReq.Headers.Add("X-API-Key", ValidApiKey);
            patchCatReq.Content = new StringContent("{\"categoryId\":null}", Encoding.UTF8, "application/json");
            var patchCatResp = await _client.SendAsync(patchCatReq);
            Assert.Equal(HttpStatusCode.OK, patchCatResp.StatusCode);

            // 6. Delete document
            var delReq = new HttpRequestMessage(HttpMethod.Delete, $"/api/documents/{docId}");
            delReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.NoContent, (await _client.SendAsync(delReq)).StatusCode);

            var getDeletedReq = new HttpRequestMessage(HttpMethod.Get, $"/api/documents/{docId}");
            getDeletedReq.Headers.Add("X-API-Key", ValidApiKey);
            Assert.Equal(HttpStatusCode.NotFound, (await _client.SendAsync(getDeletedReq)).StatusCode);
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

                var config = new Microsoft.Extensions.Configuration.ConfigurationBuilder()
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
                Assert.Single(found);
                Assert.Equal("tpl-db-only", found[0].Id);
                Assert.Empty(Directory.GetFiles(tempDir, "*.json", SearchOption.AllDirectories));
            }
            finally
            {
                try { Directory.Delete(tempDir, recursive: true); } catch { }
            }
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

                var config = new Microsoft.Extensions.Configuration.ConfigurationBuilder()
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
        public async Task CreateDocumentAndTemplate_InvalidIdOrTooLongTitle_ReturnsBadRequest()
        {
            // Invalid document IDs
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
        public async Task CreateComment_NonExistentDocumentId_ReturnsNotFound()
        {
            var req = new HttpRequestMessage(HttpMethod.Post, "/api/management/comments");
            req.Headers.Add("X-API-Key", ValidApiKey);
            req.Content = new StringContent(
                JsonSerializer.Serialize(new CreateCommentRequest
                {
                    DocumentId = "non-existent-doc-404",
                    Author = "SpoofedAuthor",
                    Comment = "This target does not exist."
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");

            var resp = await _client.SendAsync(req);
            Assert.Equal(HttpStatusCode.NotFound, resp.StatusCode);
        }

        [Fact]
        public async Task AuthenticatedRequests_EnforceAuthorIdentity_OverClientSuppliedAuthor()
        {
            var docId = $"auth-doc-{Guid.NewGuid():N}".Substring(0, 20);
            var createReq = new HttpRequestMessage(HttpMethod.Post, "/api/documents");
            createReq.Headers.Add("X-API-Key", ValidApiKey);
            createReq.Content = new StringContent(
                JsonSerializer.Serialize(new DocumentDto
                {
                    Id = docId,
                    Title = "Author Integrity Test",
                    Metadata = new DocumentMetadataDto { Author = "SpoofedUser" }
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");

            var createResp = await _client.SendAsync(createReq);
            Assert.Equal(HttpStatusCode.Created, createResp.StatusCode);
            var created = JsonSerializer.Deserialize<DocumentDto>(await createResp.Content.ReadAsStringAsync(), JsonOptions);
            Assert.NotNull(created);
            Assert.NotEqual("SpoofedUser", created!.Metadata.Author);

            // Comment author is also taken from authenticated user
            var cmtReq = new HttpRequestMessage(HttpMethod.Post, "/api/management/comments");
            cmtReq.Headers.Add("X-API-Key", ValidApiKey);
            cmtReq.Content = new StringContent(
                JsonSerializer.Serialize(new CreateCommentRequest
                {
                    DocumentId = docId,
                    Author = "SpoofedCommenter",
                    Comment = "Verified author check"
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");

            var cmtResp = await _client.SendAsync(cmtReq);
            Assert.Equal(HttpStatusCode.Created, cmtResp.StatusCode);
            using var cmtJson = JsonDocument.Parse(await cmtResp.Content.ReadAsStringAsync());
            Assert.NotEqual("SpoofedCommenter", cmtJson.RootElement.GetProperty("author").GetString());
        }

        [Fact]
        public async Task HealthController_Returns503WhenDbUnavailable_AndHidesDatabaseProvider()
        {
            // Healthy response must not leak databaseProvider
            var okResp = await _client.GetAsync("/api/health");
            Assert.Equal(HttpStatusCode.OK, okResp.StatusCode);
            var okBody = await okResp.Content.ReadAsStringAsync();
            Assert.DoesNotContain("databaseProvider", okBody, StringComparison.OrdinalIgnoreCase);

            // Unreachable DB -> 503 Service Unavailable
            var unreachableDbPath = Path.Combine(Path.GetTempPath(), $"missing_dir_{Guid.NewGuid():N}", "unopened.db");
            var options = new DbContextOptionsBuilder<AppDbContext>()
                .UseSqlite($"Data Source={unreachableDbPath};Mode=ReadOnly")
                .Options;

            await using var unavailableDb = new AppDbContext(options);
            var controller = new HealthController(unavailableDb);
            var actionResult = await controller.GetHealth();

            var objectResult = Assert.IsType<Microsoft.AspNetCore.Mvc.ObjectResult>(actionResult);
            Assert.Equal(StatusCodes.Status503ServiceUnavailable, objectResult.StatusCode);

            var payloadJson = JsonSerializer.Serialize(objectResult.Value, JsonOptions);
            using var doc = JsonDocument.Parse(payloadJson);
            Assert.Equal("Degraded", doc.RootElement.GetProperty("status").GetString());
            Assert.False(doc.RootElement.GetProperty("databaseConnected").GetBoolean());
            Assert.False(doc.RootElement.TryGetProperty("databaseProvider", out _));
        }

        [Fact]
        public async Task ApiClient_UploadDocumentBytesAsync_ValidatesAndUploadsInMemory()
        {
            using var api = new ApiClient(new ClientConfig
            {
                ServerUrl = _client.BaseAddress!.ToString(),
                ApiKey = ValidApiKey,
                TimeoutSeconds = 30,
                MaxRetries = 1,
                MaxFileSizeBytes = 1024 * 1024
            }, _factory.CreateClient());

            var validBytes = OpenXmlDocumentExporter.ExportToBytes(new DocumentDto
            {
                Id = "in-memory-upload",
                Title = "In-Memory Upload",
                Content = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto> { new ParagraphDto { Style = "Normal", Text = "Unsaved edits" } }
                }
            });

            var uploaded = await api.UploadDocumentBytesAsync(validBytes, "live-doc.docx");
            Assert.Equal("live-doc.docx", uploaded.FileName);
            Assert.Equal(validBytes.Length, uploaded.SizeBytes);

            await Assert.ThrowsAsync<InvalidOperationException>(() =>
                api.UploadDocumentBytesAsync(validBytes, "wrong-ext.txt"));
        }
    }
}
