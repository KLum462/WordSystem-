using System.Net.Http;
using System.Net.Http.Headers;
using System.Reflection;
using System.Text;
using System.Text.Json;
using WordClient.Core.Configuration;
using WordClient.Core.Models;
using WordClient.Core.Operations;

namespace WordClient.Core.Services
{
    public class ApiClient : IDisposable
    {
        private readonly HttpClient _httpClient;
        private readonly ClientConfig _config;
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = true
        };

        public ApiClient(ClientConfig? config = null, HttpClient? httpClient = null)
        {
            _config = config ?? ClientConfig.LoadFromConfiguration(Assembly.GetCallingAssembly());
            _httpClient = httpClient ?? new HttpClient();

            _httpClient.BaseAddress = new Uri(_config.ServerUrl.TrimEnd('/') + "/");
            _httpClient.Timeout = TimeSpan.FromSeconds(_config.TimeoutSeconds);
        }

        public ClientConfig Config => _config;

        public async Task<bool> ValidateAuthAsync()
        {
            var response = await ValidateAuthDetailedAsync().ConfigureAwait(false);
            return response?.Valid ?? false;
        }

        public async Task<AuthValidateResponse?> ValidateAuthDetailedAsync()
        {
            ClientLogger.LogInfo($"Validating API key against {_httpClient.BaseAddress}api/auth/validate...");

            var request = new HttpRequestMessage(HttpMethod.Post, "api/auth/validate");
            AddApiKeyHeader(request);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new AuthValidateRequest { ApiKey = _config.ApiKey }),
                Encoding.UTF8,
                "application/json");

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (response.IsSuccessStatusCode)
            {
                var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                var result = JsonSerializer.Deserialize<AuthValidateResponse>(content, JsonOptions);
                ClientLogger.LogInfo($"Authentication successful: {result?.Message}");
                return result;
            }

            ClientLogger.LogWarning($"Authentication failed with HTTP {(int)response.StatusCode}: {response.ReasonPhrase}");
            return new AuthValidateResponse
            {
                Valid = false,
                Message = $"Authentication failed (HTTP {(int)response.StatusCode})."
            };
        }

        public async Task<AuthValidateResponse> LoginAsync(string username, string password, Assembly? callerAssembly = null)
        {
            if (string.IsNullOrWhiteSpace(username) || string.IsNullOrEmpty(password))
                throw new ArgumentException("Логин и пароль не могут быть пустыми.");

            var targetAssembly = callerAssembly ?? Assembly.GetCallingAssembly();

            ClientLogger.LogInfo($"Logging in user '{username}' against {_httpClient.BaseAddress}api/auth/login...");

            var request = new HttpRequestMessage(HttpMethod.Post, "api/auth/login")
            {
                Content = new StringContent(
                    JsonSerializer.Serialize(new LoginRequest { Username = username.Trim(), Password = password }, JsonOptions),
                    Encoding.UTF8,
                    "application/json")
            };

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);

            if (response.IsSuccessStatusCode)
            {
                var result = JsonSerializer.Deserialize<AuthValidateResponse>(content, JsonOptions) ?? new AuthValidateResponse();
                if (result.Valid && !string.IsNullOrWhiteSpace(result.ApiKey))
                {
                    _config.ApiKey = result.ApiKey!;
                    ClientConfig.SessionUsername = result.User ?? username.Trim();
                    ClientConfig.TryUpdateApiKeyInConfiguration(result.ApiKey!, targetAssembly);
                }
                ClientLogger.LogInfo($"Login successful for '{result.User}' ({result.Role}).");
                return result;
            }

            try
            {
                var errObj = JsonSerializer.Deserialize<AuthValidateResponse>(content, JsonOptions);
                if (errObj != null && !string.IsNullOrWhiteSpace(errObj.Message))
                {
                    return new AuthValidateResponse { Valid = false, Message = errObj.Message };
                }
            }
            catch { }

            return new AuthValidateResponse
            {
                Valid = false,
                Message = $"Ошибка входа (HTTP {(int)response.StatusCode})."
            };
        }

        public async Task<string> ChangePasswordAsync(string username, string currentPassword, string newPassword)
        {
            if (string.IsNullOrWhiteSpace(username) || string.IsNullOrEmpty(currentPassword) || string.IsNullOrWhiteSpace(newPassword))
                throw new ArgumentException("Укажите логин, текущий пароль и новый пароль.");

            ClientLogger.LogInfo($"Changing password for user '{username}'...");

            var request = new HttpRequestMessage(HttpMethod.Post, "api/auth/change-password");
            AddApiKeyHeader(request);
            request.Content = new StringContent(
                JsonSerializer.Serialize(new ChangePasswordRequest
                {
                    Username = username.Trim(),
                    CurrentPassword = currentPassword,
                    NewPassword = newPassword
                }, JsonOptions),
                Encoding.UTF8,
                "application/json");

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);

            if (!response.IsSuccessStatusCode)
            {
                try
                {
                    var err = JsonSerializer.Deserialize<ErrorResponse>(content, JsonOptions);
                    if (!string.IsNullOrWhiteSpace(err?.Error))
                        throw new InvalidOperationException(err!.Error);
                }
                catch (JsonException) { }

                throw new InvalidOperationException($"Не удалось сменить пароль (HTTP {(int)response.StatusCode}): {content}");
            }

            try
            {
                using var doc = JsonDocument.Parse(content);
                if (doc.RootElement.TryGetProperty("message", out var msgProp))
                {
                    return msgProp.GetString() ?? "Пароль успешно изменён.";
                }
            }
            catch { }

            return "Пароль успешно изменён.";
        }

        public async Task<List<DocumentSummaryDto>> GetDocumentsAsync()
        {
            ClientLogger.LogInfo("Fetching documents list from server...");

            var request = new HttpRequestMessage(HttpMethod.Get, "api/documents");
            AddApiKeyHeader(request);

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var err = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"Failed to list documents (HTTP {(int)response.StatusCode}): {err}");
            }

            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<List<DocumentSummaryDto>>(content, JsonOptions) ?? new List<DocumentSummaryDto>();
        }

        public async Task<List<TemplateCategoryDto>> GetCategoriesAsync()
        {
            ClientLogger.LogInfo("Fetching template categories from server...");

            var request = new HttpRequestMessage(HttpMethod.Get, "api/management/categories");
            AddApiKeyHeader(request);

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var err = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"Failed to fetch categories (HTTP {(int)response.StatusCode}): {err}");
            }

            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<List<TemplateCategoryDto>>(content, JsonOptions) ?? new List<TemplateCategoryDto>();
        }

        public async Task<List<string>> GetSupportedOperationsAsync()
        {
            var request = new HttpRequestMessage(HttpMethod.Get, "api/text/operations");
            AddApiKeyHeader(request);

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                return TextOperations.OperationsNames().ToList();
            }

            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<List<string>>(content, JsonOptions) ?? new List<string>();
        }

        public async Task<DocumentDto> GetDocumentAsync(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
                throw new ArgumentException("Document ID cannot be empty.", nameof(id));

            ClientLogger.LogInfo($"Requesting document '{id}' from server...");

            var request = new HttpRequestMessage(HttpMethod.Get, $"api/documents/{Uri.EscapeDataString(id)}");
            AddApiKeyHeader(request);

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var err = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"Failed to get document '{id}'. Server returned {(int)response.StatusCode}: {err}");
            }

            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            var doc = JsonSerializer.Deserialize<DocumentDto>(content, JsonOptions);
            if (doc == null)
            {
                throw new InvalidOperationException($"Unable to parse document JSON for '{id}'.");
            }

            ClientLogger.LogInfo($"Document '{id}' retrieved successfully ({doc.Title}).");
            return doc;
        }

        public async Task<string> ProcessSelectedTextAsync(string text, string operation = TextOperations.DefaultOperationName, string? documentId = null)
        {
            if (text == null)
                throw new ArgumentNullException(nameof(text));

            ClientLogger.LogInfo($"Sending selected text ({text.Length} chars) for '{operation}' operation...");

            var requestPayload = new TextProcessRequest
            {
                DocumentId = documentId,
                Text = text,
                Operation = operation
            };

            var request = new HttpRequestMessage(HttpMethod.Post, "api/text/process");
            AddApiKeyHeader(request);
            request.Content = new StringContent(JsonSerializer.Serialize(requestPayload, JsonOptions), Encoding.UTF8, "application/json");

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var err = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"Text processing failed (HTTP {(int)response.StatusCode}): {err}");
            }

            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            var result = JsonSerializer.Deserialize<TextProcessResponse>(content, JsonOptions);
            return result?.Result ?? string.Empty;
        }

        public async Task<DocumentProcessResponse> ProcessDocumentAsync(string docId, string text, string operation = TextOperations.DefaultOperationName)
        {
            if (string.IsNullOrEmpty(text))
                throw new ArgumentException("Document text cannot be empty.", nameof(text));

            // Enforce 100 MB limit before sending
            long byteCount = Encoding.UTF8.GetByteCount(text);
            if (byteCount > _config.MaxFileSizeBytes)
            {
                throw new InvalidOperationException(
                    $"Document size ({byteCount / 1024.0 / 1024.0:F2} MB) exceeds maximum allowed limit of {_config.MaxFileSizeBytes / 1024.0 / 1024.0:F0} MB.");
            }

            ClientLogger.LogInfo($"Sending entire document '{docId}' ({byteCount / 1024.0:F1} KB) for '{operation}' processing...");

            var requestPayload = new DocumentProcessRequest
            {
                Id = docId,
                Text = text,
                Operation = operation
            };

            var request = new HttpRequestMessage(HttpMethod.Post, "api/documents/process");
            AddApiKeyHeader(request);
            request.Content = new StringContent(JsonSerializer.Serialize(requestPayload, JsonOptions), Encoding.UTF8, "application/json");

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var err = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"Document processing failed (HTTP {(int)response.StatusCode}): {err}");
            }

            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<DocumentProcessResponse>(content, JsonOptions)
                   ?? new DocumentProcessResponse();
        }

        public async Task<DocumentUploadResponse> UploadDocumentFileAsync(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                throw new FileNotFoundException($"File not found for upload: {filePath}", filePath);

            var fileInfo = new FileInfo(filePath);
            if (!string.Equals(fileInfo.Extension, ".docx", StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("Only .docx files can be uploaded to the server.");
            }

            if (fileInfo.Length > _config.MaxFileSizeBytes)
            {
                throw new InvalidOperationException(
                    $"File '{fileInfo.Name}' ({fileInfo.Length / 1024.0 / 1024.0:F2} MB) exceeds maximum allowed limit of {_config.MaxFileSizeBytes / 1024.0 / 1024.0:F0} MB.");
            }

            byte[] fileBytes;
            using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var ms = new MemoryStream())
            {
                await fs.CopyToAsync(ms).ConfigureAwait(false);
                fileBytes = ms.ToArray();
            }

            return await UploadDocumentBytesAsync(fileBytes, fileInfo.Name).ConfigureAwait(false);
        }

        public async Task<DocumentUploadResponse> UploadDocumentBytesAsync(byte[] bytes, string fileName)
        {
            if (bytes == null || bytes.Length == 0)
                throw new ArgumentException("Document content cannot be empty.", nameof(bytes));

            if (string.IsNullOrWhiteSpace(fileName))
                throw new ArgumentException("File name cannot be empty.", nameof(fileName));

            var safeFileName = Path.GetFileName(fileName.Trim());
            var extension = Path.GetExtension(safeFileName);
            if (!string.Equals(extension, ".docx", StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("Only .docx files can be uploaded to the server.");
            }

            if (bytes.Length > _config.MaxFileSizeBytes)
            {
                throw new InvalidOperationException(
                    $"File '{safeFileName}' ({bytes.Length / 1024.0 / 1024.0:F2} MB) exceeds maximum allowed limit of {_config.MaxFileSizeBytes / 1024.0 / 1024.0:F0} MB.");
            }

            ClientLogger.LogInfo($"Uploading .docx file '{safeFileName}' ({bytes.Length / 1024.0:F1} KB) to server...");

            using var multipart = new MultipartFormDataContent();
            var fileContent = new ByteArrayContent(bytes);
            fileContent.Headers.ContentType = new MediaTypeHeaderValue("application/vnd.openxmlformats-officedocument.wordprocessingml.document");
            multipart.Add(fileContent, "file", safeFileName);

            using var request = new HttpRequestMessage(HttpMethod.Post, "api/documents/upload")
            {
                Content = multipart
            };
            AddApiKeyHeader(request);

            using var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var err = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"Document upload failed (HTTP {(int)response.StatusCode}): {err}");
            }

            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<DocumentUploadResponse>(content, JsonOptions)
                   ?? new DocumentUploadResponse();
        }

        public async Task<DocumentCheckResult> CheckDocumentAsync(DocumentCheckRequest checkRequest)
        {
            ClientLogger.LogInfo("Sending document inspection request to server...");

            var request = new HttpRequestMessage(HttpMethod.Post, "api/documents/check");
            AddApiKeyHeader(request);
            request.Content = new StringContent(JsonSerializer.Serialize(checkRequest, JsonOptions), Encoding.UTF8, "application/json");

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var err = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"Document check failed (HTTP {(int)response.StatusCode}): {err}");
            }

            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<DocumentCheckResult>(content, JsonOptions)
                   ?? new DocumentCheckResult();
        }

        public async Task<List<TemplateSummaryDto>> GetTemplatesAsync()
        {
            ClientLogger.LogInfo("Fetching templates from server...");

            var request = new HttpRequestMessage(HttpMethod.Get, "api/templates");
            AddApiKeyHeader(request);

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var err = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"Failed to get templates (HTTP {(int)response.StatusCode}): {err}");
            }

            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<List<TemplateSummaryDto>>(content, JsonOptions) ?? new List<TemplateSummaryDto>();
        }

        public async Task<TemplateDto?> GetTemplateAsync(string id)
        {
            var request = new HttpRequestMessage(HttpMethod.Get, $"api/templates/{Uri.EscapeDataString(id)}");
            AddApiKeyHeader(request);

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (response.StatusCode == System.Net.HttpStatusCode.NotFound)
                return null;

            if (!response.IsSuccessStatusCode)
            {
                var err = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"Failed to get template '{id}' (HTTP {(int)response.StatusCode}): {err}");
            }

            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<TemplateDto>(content, JsonOptions);
        }

        public async Task<TemplateDto> SaveTemplateAsync(TemplateDto template)
        {
            ClientLogger.LogInfo($"Saving template '{template.Name}' to server...");

            var request = new HttpRequestMessage(HttpMethod.Post, "api/templates");
            AddApiKeyHeader(request);
            request.Content = new StringContent(JsonSerializer.Serialize(template, JsonOptions), Encoding.UTF8, "application/json");

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var err = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"Failed to save template (HTTP {(int)response.StatusCode}): {err}");
            }

            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<TemplateDto>(content, JsonOptions) ?? template;
        }

        public async Task<TemplateDto> ImportTemplateFileAsync(
            string filePath,
            string? name = null,
            string? description = null,
            int? categoryId = null)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                throw new FileNotFoundException($"Template file not found: {filePath}", filePath);

            var fileInfo = new FileInfo(filePath);
            if (!string.Equals(fileInfo.Extension, ".docx", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(fileInfo.Extension, ".dotx", StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("Only .docx and .dotx files can be imported as templates.");
            }

            if (fileInfo.Length > _config.MaxFileSizeBytes)
            {
                throw new InvalidOperationException(
                    $"File '{fileInfo.Name}' ({fileInfo.Length / 1024.0 / 1024.0:F2} MB) exceeds maximum allowed limit of {_config.MaxFileSizeBytes / 1024.0 / 1024.0:F0} MB.");
            }

            ClientLogger.LogInfo($"Importing Word template '{fileInfo.Name}' to server JSON template...");

            byte[] fileBytes;
            using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var ms = new MemoryStream())
            {
                await fs.CopyToAsync(ms).ConfigureAwait(false);
                fileBytes = ms.ToArray();
            }

            var multipart = new MultipartFormDataContent();
            var fileContent = new ByteArrayContent(fileBytes);
            fileContent.Headers.ContentType = new MediaTypeHeaderValue("application/vnd.openxmlformats-officedocument.wordprocessingml.document");
            multipart.Add(fileContent, "file", fileInfo.Name);

            if (!string.IsNullOrWhiteSpace(name))
                multipart.Add(new StringContent(name!.Trim(), Encoding.UTF8), "name");
            if (!string.IsNullOrWhiteSpace(description))
                multipart.Add(new StringContent(description!.Trim(), Encoding.UTF8), "description");
            if (categoryId.HasValue)
                multipart.Add(new StringContent(categoryId.Value.ToString(), Encoding.UTF8), "categoryId");

            var request = new HttpRequestMessage(HttpMethod.Post, "api/templates/import")
            {
                Content = multipart
            };
            AddApiKeyHeader(request);

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var err = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"Failed to import template (HTTP {(int)response.StatusCode}): {err}");
            }

            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<TemplateDto>(content, JsonOptions) ?? new TemplateDto();
        }

        public async Task<TemplateDto> UpdateTemplateAsync(string id, TemplateDto template)
        {
            var request = new HttpRequestMessage(HttpMethod.Put, $"api/templates/{Uri.EscapeDataString(id)}");
            AddApiKeyHeader(request);
            request.Content = new StringContent(JsonSerializer.Serialize(template, JsonOptions), Encoding.UTF8, "application/json");

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var err = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                throw new InvalidOperationException($"Failed to update template '{id}' (HTTP {(int)response.StatusCode}): {err}");
            }

            var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<TemplateDto>(content, JsonOptions) ?? template;
        }

        public async Task<bool> DeleteTemplateAsync(string id)
        {
            var request = new HttpRequestMessage(HttpMethod.Delete, $"api/templates/{Uri.EscapeDataString(id)}");
            AddApiKeyHeader(request);

            var response = await SendWithRetryAsync(request).ConfigureAwait(false);
            return response.IsSuccessStatusCode;
        }

        private void AddApiKeyHeader(HttpRequestMessage request)
        {
            if (!string.IsNullOrWhiteSpace(_config.ApiKey))
            {
                request.Headers.Remove("X-API-Key");
                request.Headers.Add("X-API-Key", _config.ApiKey);
            }
        }

        private async Task<HttpResponseMessage> SendWithRetryAsync(HttpRequestMessage originalRequest)
        {
            int maxAttempts = Math.Max(1, _config.MaxRetries);
            Exception? lastException = null;
            int? lastStatusCode = null;

            // Clone request content if any, so we can re-send in retry
            byte[]? contentBytes = null;
            string? contentType = null;
            if (originalRequest.Content != null)
            {
                contentBytes = await originalRequest.Content.ReadAsByteArrayAsync().ConfigureAwait(false);
                contentType = originalRequest.Content.Headers.ContentType?.ToString();
            }

            for (int attempt = 1; attempt <= maxAttempts; attempt++)
            {
                HttpRequestMessage request;
                if (attempt == 1)
                {
                    request = originalRequest;
                }
                else
                {
                    request = new HttpRequestMessage(originalRequest.Method, originalRequest.RequestUri);
                    foreach (var header in originalRequest.Headers)
                    {
                        request.Headers.TryAddWithoutValidation(header.Key, header.Value);
                    }
                    if (contentBytes != null)
                    {
                        request.Content = new ByteArrayContent(contentBytes);
                        if (!string.IsNullOrEmpty(contentType))
                        {
                            request.Content.Headers.TryAddWithoutValidation("Content-Type", contentType);
                        }
                    }
                }

                try
                {
                    ClientLogger.LogInfo($"Sending {request.Method} {request.RequestUri} (Attempt {attempt}/{maxAttempts})...");
                    var response = await _httpClient.SendAsync(request, HttpCompletionOption.ResponseHeadersRead).ConfigureAwait(false);

                    // Don't retry client errors (400, 401, 404, 413)
                    if (response.IsSuccessStatusCode || ((int)response.StatusCode >= 400 && (int)response.StatusCode < 500))
                    {
                        return response;
                    }

                    lastStatusCode = (int)response.StatusCode;
                    ClientLogger.LogWarning($"Server returned {lastStatusCode}. Attempt {attempt}/{maxAttempts} failed.");
                    response.Dispose();
                }
                catch (HttpRequestException ex)
                {
                    lastException = ex;
                    ClientLogger.LogWarning($"Network/Server request error (Attempt {attempt}/{maxAttempts}): {ex.Message}");
                }
                catch (TaskCanceledException ex)
                {
                    lastException = ex;
                    ClientLogger.LogWarning($"Request timed out after {_config.TimeoutSeconds} seconds (Attempt {attempt}/{maxAttempts}).");
                }

                if (attempt < maxAttempts)
                {
                    int delayMs = attempt * 1000;
                    ClientLogger.LogInfo($"Waiting {delayMs}ms before retry attempt {attempt + 1}...");
                    await Task.Delay(delayMs).ConfigureAwait(false);
                }
            }

            string reason = lastException != null
                ? $"Error: {lastException.Message}"
                : (lastStatusCode.HasValue ? $"Last HTTP status: {lastStatusCode.Value}." : "Please check your network and server status.");

            throw new InvalidOperationException(
                $"Server is unavailable or unresponsive after {maxAttempts} attempts. {reason}",
                lastException);
        }

        public void Dispose()
        {
            _httpClient?.Dispose();
        }
    }
}
