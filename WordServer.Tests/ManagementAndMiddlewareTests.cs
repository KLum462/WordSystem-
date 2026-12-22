using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Http;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Logging.Abstractions;
using WordClient.Core.Models;
using WordClient.Core.Operations;
using WordServer.Api.Controllers;
using WordServer.Api.Data;
using WordServer.Api.Middleware;
using Xunit;
using static WordServer.Tests.TestConstants;

namespace WordServer.Tests
{
    public class ManagementAndMiddlewareTests : IClassFixture<CustomWebApplicationFactory>
    {
        private readonly CustomWebApplicationFactory _factory;
        private readonly HttpClient _client;

        public ManagementAndMiddlewareTests(CustomWebApplicationFactory factory)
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
        public async Task WebIndexHtml_DoesNotExposeHardcodedCredentialsOrAdminApiKey()
        {
            var resp = await _client.GetAsync("/");
            Assert.Equal(HttpStatusCode.OK, resp.StatusCode);
            var html = await resp.Content.ReadAsStringAsync();

            Assert.DoesNotContain("value=\"admin\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("value=\"admin123\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("secret-internship-api-key-2026", html, StringComparison.OrdinalIgnoreCase);
        }
    }
}
