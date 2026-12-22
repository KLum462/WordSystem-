using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Hosting;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;
using WordClient.Core.Models;

namespace WordServer.Api.Services
{
    /// <summary>
    /// Persists formed document and template JSON files to disk (App_Data/templates and App_Data/documents)
    /// alongside database storage so every created, imported, or updated item is also stored as a readable .json file.
    /// </summary>
    public class JsonFileStorageService
    {
        private readonly IWebHostEnvironment _environment;
        private readonly IConfiguration _configuration;
        private readonly ILogger<JsonFileStorageService> _logger;

        public static readonly JsonSerializerOptions ReadableJsonOptions = new()
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = true,
            DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
        };

        public JsonFileStorageService(
            IWebHostEnvironment environment,
            IConfiguration configuration,
            ILogger<JsonFileStorageService> logger)
        {
            _environment = environment;
            _configuration = configuration;
            _logger = logger;
        }

        /// <summary>
        /// When false (Storage:MirrorJsonToDisk = false), the database is the sole source of truth
        /// and no duplicate .json files are written to App_Data/templates or App_Data/documents.
        /// </summary>
        public bool IsMirrorEnabled =>
            _configuration.GetValue<bool>("Storage:MirrorJsonToDisk", true);

        public string GetTemplatesDirectory() =>
            ResolveAndEnsureDirectory("Storage:TemplatesJsonPath", Path.Combine("App_Data", "templates"));

        public string GetDocumentsDirectory() =>
            ResolveAndEnsureDirectory("Storage:DocumentsJsonPath", Path.Combine("App_Data", "documents"));

        public string GetTemplateJsonPath(string id) =>
            Path.Combine(GetTemplatesDirectory(), $"{SanitizeFileName(id)}.json");

        public string GetDocumentJsonPath(string id) =>
            Path.Combine(GetDocumentsDirectory(), $"{SanitizeFileName(id)}.json");

        public async Task<string?> SaveTemplateJsonAsync(TemplateDto template)
        {
            if (template == null) throw new ArgumentNullException(nameof(template));
            if (!IsMirrorEnabled)
            {
                _logger.LogDebug("Skipping disk mirror for template '{TemplateId}' (Storage:MirrorJsonToDisk=false).", template.Id);
                return null;
            }

            var path = GetTemplateJsonPath(template.Id);
            var json = JsonSerializer.Serialize(template, ReadableJsonOptions);
            await WriteFileAtomicallyAsync(path, json);

            _logger.LogInformation("Saved template JSON '{TemplateId}' to '{Path}'.", template.Id, path);
            return path;
        }

        public void DeleteTemplateJson(string id)
        {
            if (string.IsNullOrWhiteSpace(id) || !IsMirrorEnabled) return;

            var path = GetTemplateJsonPath(id);
            if (File.Exists(path))
            {
                File.Delete(path);
                _logger.LogInformation("Deleted template JSON '{TemplateId}' from '{Path}'.", id, path);
            }
        }

        public async Task<string?> SaveDocumentJsonAsync(DocumentDto document)
        {
            if (document == null) throw new ArgumentNullException(nameof(document));
            if (!IsMirrorEnabled)
            {
                _logger.LogDebug("Skipping disk mirror for document '{DocumentId}' (Storage:MirrorJsonToDisk=false).", document.Id);
                return null;
            }

            var path = GetDocumentJsonPath(document.Id);
            var json = JsonSerializer.Serialize(document, ReadableJsonOptions);
            await WriteFileAtomicallyAsync(path, json);

            _logger.LogInformation("Saved document JSON '{DocumentId}' to '{Path}'.", document.Id, path);
            return path;
        }

        public void DeleteDocumentJson(string id)
        {
            if (string.IsNullOrWhiteSpace(id) || !IsMirrorEnabled) return;

            var path = GetDocumentJsonPath(id);
            if (File.Exists(path))
            {
                File.Delete(path);
                _logger.LogInformation("Deleted document JSON '{DocumentId}' from '{Path}'.", id, path);
            }
        }

        private string ResolveAndEnsureDirectory(string configKey, string defaultRelativePath)
        {
            var configuredPath = _configuration.GetValue<string>(configKey) ?? defaultRelativePath;
            var fullPath = Path.IsPathRooted(configuredPath)
                ? configuredPath
                : Path.Combine(_environment.ContentRootPath, configuredPath);
            Directory.CreateDirectory(fullPath);
            return fullPath;
        }

        private static async Task WriteFileAtomicallyAsync(string targetPath, string content)
        {
            var directory = Path.GetDirectoryName(targetPath);
            if (!string.IsNullOrEmpty(directory))
            {
                Directory.CreateDirectory(directory);
            }

            var tempPath = $"{targetPath}.{Guid.NewGuid():N}.tmp";
            try
            {
                await File.WriteAllTextAsync(tempPath, content, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
                File.Move(tempPath, targetPath, overwrite: true);
            }
            catch
            {
                try
                {
                    if (File.Exists(tempPath))
                    {
                        File.Delete(tempPath);
                    }
                }
                catch
                {
                    // Ignore best-effort cleanup errors
                }

                throw;
            }
        }

        public static string SanitizeFileName(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return "unnamed";
            }

            var invalid = Path.GetInvalidFileNameChars();
            var cleaned = new string(id.Trim()
                .Select(ch => invalid.Contains(ch) || ch == '/' || ch == '\\' || ch == ':' ? '_' : ch)
                .ToArray());

            cleaned = cleaned.Replace("..", "_");
            return string.IsNullOrWhiteSpace(cleaned) ? "unnamed" : cleaned;
        }
    }
}
