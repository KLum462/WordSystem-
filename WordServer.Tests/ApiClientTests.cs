using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using WordClient.Core.Configuration;
using WordClient.Core.Models;
using WordClient.Core.Operations;
using WordClient.Core.Services;
using Xunit;
using static WordServer.Tests.TestConstants;

namespace WordServer.Tests
{
    public class ApiClientTests : IClassFixture<CustomWebApplicationFactory>
    {
        private readonly CustomWebApplicationFactory _factory;
        private readonly HttpClient _client;

        public ApiClientTests(CustomWebApplicationFactory factory)
        {
            _factory = factory;
            _client = factory.CreateClient();
        }

        private sealed class StubHttpMessageHandler : HttpMessageHandler
        {
            private readonly Func<HttpRequestMessage, int, CancellationToken, Task<HttpResponseMessage>> _handler;
            public int CallCount { get; private set; }

            public StubHttpMessageHandler(Func<HttpRequestMessage, int, CancellationToken, Task<HttpResponseMessage>> handler)
            {
                _handler = handler;
            }

            protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
            {
                int attempt = ++CallCount;
                return _handler(request, attempt, cancellationToken);
            }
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

        [Fact]
        public void ClientConfig_DpapiProtectsApiKeyOnWindows_AndReadsPlaintextFallback()
        {
            var tempCfgPath = Path.Combine(Path.GetTempPath(), $"dpapi_cfg_{Guid.NewGuid():N}.config");
            try
            {
                File.WriteAllText(tempCfgPath,
                    "<?xml version=\"1.0\" encoding=\"utf-8\"?><configuration><appSettings>" +
                    "<add key=\"ServerUrl\" value=\"http://localhost:5000\" />" +
                    "<add key=\"ApiKey\" value=\"plain-legacy-key\" />" +
                    "</appSettings></configuration>");

                // Legacy plaintext config reads transparently
                var plainLoaded = ClientConfig.LoadFromFile(tempCfgPath);
                Assert.Equal("plain-legacy-key", plainLoaded.ApiKey);

                // Saving encrypts on Windows with dpapi: prefix and reads back transparently
                const string secretKey = "ws-key-super-secret-value-2026";
                Assert.True(ClientConfig.TrySaveApiKeyToFile(tempCfgPath, secretKey));

                var rawConfigText = File.ReadAllText(tempCfgPath);
                if (OperatingSystem.IsWindows())
                {
                    Assert.Contains("dpapi:", rawConfigText);
                    Assert.DoesNotContain(secretKey, rawConfigText);
                }

                var decryptedLoaded = ClientConfig.LoadFromFile(tempCfgPath);
                Assert.Equal(secretKey, decryptedLoaded.ApiKey);
            }
            finally
            {
                if (File.Exists(tempCfgPath)) File.Delete(tempCfgPath);
            }
        }

        [Fact]
        public async Task ApiClient_RetriesOn5xxResponses_AndSucceedsWhenServerRecovers()
        {
            var handler = new StubHttpMessageHandler((_, attempt, _) =>
            {
                if (attempt == 1)
                {
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.ServiceUnavailable));
                }
                if (attempt == 2)
                {
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.InternalServerError));
                }

                var payload = JsonSerializer.Serialize(new DocumentDto
                {
                    Id = "doc-retry-ok",
                    Title = "Recovered After 5xx"
                }, JsonOptions);

                return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = new StringContent(payload, Encoding.UTF8, "application/json")
                });
            });

            using var api = new ApiClient(new ClientConfig
            {
                ServerUrl = "http://localhost:5000",
                ApiKey = ValidApiKey,
                TimeoutSeconds = 5,
                MaxRetries = 3
            }, new HttpClient(handler));

            var doc = await api.GetDocumentAsync("doc-retry-ok");

            Assert.Equal(3, handler.CallCount);
            Assert.Equal("doc-retry-ok", doc.Id);
            Assert.Equal("Recovered After 5xx", doc.Title);
        }

        [Fact]
        public async Task ApiClient_RetriesOn5xxResponses_ThrowsAfterMaxRetriesExhausted()
        {
            var handler = new StubHttpMessageHandler((_, _, _) =>
                Task.FromResult(new HttpResponseMessage(HttpStatusCode.BadGateway)));

            using var api = new ApiClient(new ClientConfig
            {
                ServerUrl = "http://localhost:5000",
                ApiKey = ValidApiKey,
                TimeoutSeconds = 5,
                MaxRetries = 2
            }, new HttpClient(handler));

            var ex = await Assert.ThrowsAsync<InvalidOperationException>(() => api.GetDocumentAsync("doc-502"));

            Assert.Equal(2, handler.CallCount);
            Assert.Contains("2 attempts", ex.Message);
            Assert.Contains("502", ex.Message);
        }

        [Theory]
        [InlineData(HttpStatusCode.BadRequest)]
        [InlineData(HttpStatusCode.Unauthorized)]
        [InlineData(HttpStatusCode.NotFound)]
        public async Task ApiClient_DoesNotRetryOn4xxResponses(HttpStatusCode statusCode)
        {
            var handler = new StubHttpMessageHandler((_, _, _) =>
                Task.FromResult(new HttpResponseMessage(statusCode)
                {
                    Content = new StringContent("{\"error\":\"client error\"}", Encoding.UTF8, "application/json")
                }));

            using var api = new ApiClient(new ClientConfig
            {
                ServerUrl = "http://localhost:5000",
                ApiKey = ValidApiKey,
                TimeoutSeconds = 5,
                MaxRetries = 3
            }, new HttpClient(handler));

            await Assert.ThrowsAsync<InvalidOperationException>(() =>
                api.ProcessSelectedTextAsync("sample text", UppercaseOperation.OperationName));

            Assert.Equal(1, handler.CallCount);
        }

        [Fact]
        public async Task ApiClient_HandlesTimeout_RetriesAndThrowsWithInnerTimeoutException()
        {
            var handler = new StubHttpMessageHandler(async (_, _, ct) =>
            {
                // Exceed HttpClient.Timeout (1s) so HttpClient cancels the request with TaskCanceledException
                await Task.Delay(TimeSpan.FromSeconds(10), ct);
                return new HttpResponseMessage(HttpStatusCode.OK);
            });

            using var api = new ApiClient(new ClientConfig
            {
                ServerUrl = "http://localhost:5000",
                ApiKey = ValidApiKey,
                TimeoutSeconds = 1,
                MaxRetries = 2
            }, new HttpClient(handler));

            var ex = await Assert.ThrowsAsync<InvalidOperationException>(() => api.GetDocumentsAsync());

            Assert.Equal(2, handler.CallCount);
            Assert.Contains("2 attempts", ex.Message);
            Assert.IsAssignableFrom<TaskCanceledException>(ex.InnerException);
        }
    }
}
