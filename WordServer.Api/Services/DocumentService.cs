using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Hosting;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;
using WordClient.Core.Models;
using WordClient.Core.Operations;
using WordClient.Core.Services;
using WordServer.Api.Data;
using WordServer.Api.Data.Entities;

namespace WordServer.Api.Services
{
    public sealed class DocumentService : IDocumentService
    {
        private const long DefaultMaxAllowedSizeBytes = 104_857_600; // 100 MB
        private readonly AppDbContext _db;
        private readonly TextProcessingService _textService;
        private readonly JsonFileStorageService _jsonStorage;
        private readonly IWebHostEnvironment _environment;
        private readonly IConfiguration _configuration;
        private readonly ILogger<DocumentService> _logger;

        private static readonly JsonSerializerOptions JsonOptions = new()
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = true,
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
        };

        public DocumentService(
            AppDbContext db,
            TextProcessingService textService,
            JsonFileStorageService jsonStorage,
            IWebHostEnvironment environment,
            IConfiguration configuration,
            ILogger<DocumentService> logger)
        {
            _db = db;
            _textService = textService;
            _jsonStorage = jsonStorage;
            _environment = environment;
            _configuration = configuration;
            _logger = logger;
        }

        private long MaxAllowedSizeBytes =>
            _configuration.GetValue<long?>("Storage:MaxFileSizeBytes") ?? DefaultMaxAllowedSizeBytes;

        private string GetUploadsDirectory()
        {
            var configuredPath = _configuration.GetValue<string>("Storage:UploadsPath") ?? Path.Combine("App_Data", "uploads");
            var fullPath = Path.IsPathRooted(configuredPath)
                ? configuredPath
                : Path.Combine(_environment.ContentRootPath, configuredPath);
            Directory.CreateDirectory(fullPath);
            return fullPath;
        }

        public async Task<List<DocumentSummaryDto>> GetAllAsync(string? search = null)
        {
            var docs = await _db.Documents
                .AsNoTracking()
                .OrderByDescending(d => d.UpdatedAt ?? d.CreatedAt)
                .ToListAsync();

            var term = search?.Trim();
            var summaries = new List<DocumentSummaryDto>();

            foreach (var d in docs)
            {
                var meta = JsonSerializer.Deserialize<DocumentMetadataDto>(d.MetadataJson, JsonOptions);
                if (!string.IsNullOrWhiteSpace(term))
                {
                    var content = JsonSerializer.Deserialize<DocumentContentDto>(d.ContentJson, JsonOptions);
                    var searchableJson = JsonSerializer.Serialize(new { d.Id, d.Title, meta, content }, JsonOptions);
                    if (searchableJson.IndexOf(term, StringComparison.OrdinalIgnoreCase) < 0)
                    {
                        continue;
                    }
                }

                summaries.Add(new DocumentSummaryDto
                {
                    Id = d.Id,
                    Title = d.Title,
                    Author = meta?.Author ?? "Unknown",
                    Version = meta?.Version ?? 1,
                    CreatedAt = d.CreatedAt,
                    UpdatedAt = d.UpdatedAt
                });
            }

            return summaries;
        }

        public async Task<ServiceResult<DocumentDto>> GetByIdAsync(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return ServiceResult<DocumentDto>.BadRequest("Document ID cannot be empty.");
            }

            if (!ValidationRules.IsValidSafeId(id))
            {
                return ServiceResult<DocumentDto>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            var entity = await _db.Documents.AsNoTracking().FirstOrDefaultAsync(d => d.Id == id);
            if (entity == null)
            {
                return ServiceResult<DocumentDto>.NotFound($"Document '{id}' was not found.");
            }

            return ServiceResult<DocumentDto>.Ok(MapToDto(entity));
        }

        public async Task<ServiceResult<ExportedFileResult>> ExportDocxAsync(string id)
        {
            var found = await GetByIdAsync(id);
            if (!found.IsSuccess || found.Value == null)
            {
                return found.StatusCode == 400
                    ? ServiceResult<ExportedFileResult>.BadRequest(found.Error!)
                    : ServiceResult<ExportedFileResult>.NotFound(found.Error!);
            }

            var bytes = OpenXmlDocumentExporter.ExportToBytes(found.Value);
            var safeFileName = $"{JsonFileStorageService.SanitizeFileName(found.Value.Id)}.docx";
            return ServiceResult<ExportedFileResult>.Ok(new ExportedFileResult
            {
                Bytes = bytes,
                ContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                FileName = safeFileName
            });
        }

        public async Task<ServiceResult<DocumentDto>> CreateAsync(DocumentDto? doc, UserEntity? authUser)
        {
            if (doc == null || string.IsNullOrWhiteSpace(doc.Id) || string.IsNullOrWhiteSpace(doc.Title))
            {
                return ServiceResult<DocumentDto>.BadRequest("Document must have a valid Id and Title.");
            }

            if (!ValidationRules.IsValidSafeId(doc.Id))
            {
                return ServiceResult<DocumentDto>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            if (doc.Title.Length > ValidationRules.MaxTitleOrNameLength)
            {
                return ServiceResult<DocumentDto>.BadRequest($"Document Title must not exceed {ValidationRules.MaxTitleOrNameLength} characters.");
            }

            if (doc.Metadata?.Description != null && doc.Metadata.Description.Length > ValidationRules.MaxDescriptionLength)
            {
                return ServiceResult<DocumentDto>.BadRequest($"Document Description must not exceed {ValidationRules.MaxDescriptionLength} characters.");
            }

            if (await _db.Documents.AnyAsync(d => d.Id == doc.Id))
            {
                return ServiceResult<DocumentDto>.Conflict($"Document with ID '{doc.Id}' already exists.");
            }

            var author = ResolveAuthor(authUser, doc.Metadata?.Author, "Unknown");

            doc.Metadata ??= new DocumentMetadataDto();
            doc.Metadata.Author = author;
            doc.Metadata.Version = doc.Metadata.Version ?? 1;
            if (string.IsNullOrWhiteSpace(doc.Metadata.CreatedAt))
            {
                doc.Metadata.CreatedAt = DateTime.UtcNow.ToString("O");
            }

            var contentJson = JsonSerializer.Serialize(doc.Content, JsonOptions);
            var entity = new DocumentEntity
            {
                Id = doc.Id,
                Title = doc.Title,
                MetadataJson = JsonSerializer.Serialize(doc.Metadata, JsonOptions),
                ContentJson = contentJson,
                SettingsJson = JsonSerializer.Serialize(doc.Settings, JsonOptions),
                CreatedAt = DateTime.UtcNow
            };

            _db.Documents.Add(entity);

            _db.Metadata.Add(new MetadataEntity
            {
                DocumentId = doc.Id,
                Author = author,
                CreatedAt = DateTime.UtcNow,
                Version = doc.Metadata.Version ?? 1,
                Description = doc.Metadata.Description
            });

            _db.DocumentVersions.Add(new DocumentVersionEntity
            {
                DocumentId = doc.Id,
                VersionNumber = doc.Metadata.Version ?? 1,
                Title = doc.Title,
                ContentJson = contentJson,
                Author = author,
                ChangeNotes = doc.Metadata.Description ?? "Initial document creation",
                CreatedAt = DateTime.UtcNow
            });

            await _db.SaveChangesAsync();
            await _jsonStorage.SaveDocumentJsonAsync(doc);

            return ServiceResult<DocumentDto>.Created(doc);
        }

        public async Task<ServiceResult<DocumentDto>> UpdateAsync(string id, DocumentDto? doc, UserEntity? authUser)
        {
            if (string.IsNullOrWhiteSpace(id) || doc == null)
            {
                return ServiceResult<DocumentDto>.BadRequest("Document ID and body are required.");
            }

            if (!ValidationRules.IsValidSafeId(id))
            {
                return ServiceResult<DocumentDto>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            if (!string.IsNullOrEmpty(doc.Title) && doc.Title.Length > ValidationRules.MaxTitleOrNameLength)
            {
                return ServiceResult<DocumentDto>.BadRequest($"Document Title must not exceed {ValidationRules.MaxTitleOrNameLength} characters.");
            }

            if (doc.Metadata?.Description != null && doc.Metadata.Description.Length > ValidationRules.MaxDescriptionLength)
            {
                return ServiceResult<DocumentDto>.BadRequest($"Document Description must not exceed {ValidationRules.MaxDescriptionLength} characters.");
            }

            var entity = await _db.Documents.FirstOrDefaultAsync(d => d.Id == id);
            if (entity == null)
            {
                return ServiceResult<DocumentDto>.NotFound($"Document '{id}' was not found.");
            }

            var latestVersion = await _db.DocumentVersions
                .Where(v => v.DocumentId == id)
                .MaxAsync(v => (int?)v.VersionNumber) ?? 1;
            var nextVersion = latestVersion + 1;

            var existingMeta = JsonSerializer.Deserialize<DocumentMetadataDto>(entity.MetadataJson, JsonOptions)
                               ?? new DocumentMetadataDto();

            var author = ResolveAuthor(authUser, doc.Metadata?.Author, existingMeta.Author);

            var updatedMeta = new DocumentMetadataDto
            {
                Author = string.IsNullOrWhiteSpace(author) ? "Unknown" : author,
                CreatedAt = string.IsNullOrWhiteSpace(existingMeta.CreatedAt) ? entity.CreatedAt.ToString("O") : existingMeta.CreatedAt,
                Description = doc.Metadata?.Description ?? existingMeta.Description,
                TemplateSource = doc.Metadata?.TemplateSource ?? existingMeta.TemplateSource,
                Version = nextVersion
            };

            entity.Title = string.IsNullOrWhiteSpace(doc.Title) ? entity.Title : doc.Title;
            entity.MetadataJson = JsonSerializer.Serialize(updatedMeta, JsonOptions);
            if (doc.Content != null)
            {
                entity.ContentJson = JsonSerializer.Serialize(doc.Content, JsonOptions);
            }
            if (doc.Settings != null)
            {
                entity.SettingsJson = JsonSerializer.Serialize(doc.Settings, JsonOptions);
            }
            entity.UpdatedAt = DateTime.UtcNow;

            var metadataEntity = await _db.Metadata.FirstOrDefaultAsync(m => m.DocumentId == id);
            if (metadataEntity != null)
            {
                metadataEntity.Version = nextVersion;
                metadataEntity.Author = updatedMeta.Author;
                metadataEntity.Description = updatedMeta.Description;
            }

            _db.DocumentVersions.Add(new DocumentVersionEntity
            {
                DocumentId = id,
                VersionNumber = nextVersion,
                Title = entity.Title,
                ContentJson = entity.ContentJson,
                Author = updatedMeta.Author,
                ChangeNotes = doc.Metadata?.Description ?? $"Updated to version {nextVersion}",
                CreatedAt = DateTime.UtcNow
            });

            await _db.SaveChangesAsync();

            var responseDto = MapToDto(entity, updatedMeta);
            await _jsonStorage.SaveDocumentJsonAsync(responseDto);

            return ServiceResult<DocumentDto>.Ok(responseDto);
        }

        public async Task<ServiceResult<bool>> DeleteAsync(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return ServiceResult<bool>.BadRequest("Document ID cannot be empty.");
            }

            if (!ValidationRules.IsValidSafeId(id))
            {
                return ServiceResult<bool>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            var entity = await _db.Documents.FirstOrDefaultAsync(d => d.Id == id);
            if (entity == null)
            {
                return ServiceResult<bool>.NotFound($"Document '{id}' was not found.");
            }

            var versions = await _db.DocumentVersions.Where(v => v.DocumentId == id).ToListAsync();
            var comments = await _db.DocumentComments.Where(c => c.DocumentId == id).ToListAsync();
            var metas = await _db.Metadata.Where(m => m.DocumentId == id).ToListAsync();

            _db.DocumentVersions.RemoveRange(versions);
            _db.DocumentComments.RemoveRange(comments);
            _db.Metadata.RemoveRange(metas);
            _db.Documents.Remove(entity);
            await _db.SaveChangesAsync();
            _jsonStorage.DeleteDocumentJson(id);

            return ServiceResult<bool>.NoContent();
        }

        public async Task<ServiceResult<DocumentDto>> RestoreVersionAsync(string id, int versionNumber, UserEntity? authUser)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return ServiceResult<DocumentDto>.BadRequest("Document ID cannot be empty.");
            }

            if (!ValidationRules.IsValidSafeId(id))
            {
                return ServiceResult<DocumentDto>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            var entity = await _db.Documents.FirstOrDefaultAsync(d => d.Id == id);
            if (entity == null)
            {
                return ServiceResult<DocumentDto>.NotFound($"Document '{id}' was not found.");
            }

            var version = await _db.DocumentVersions
                .AsNoTracking()
                .FirstOrDefaultAsync(v => v.DocumentId == id && v.VersionNumber == versionNumber);
            if (version == null)
            {
                return ServiceResult<DocumentDto>.NotFound($"Version {versionNumber} for document '{id}' was not found.");
            }

            DocumentContentDto? restoredContent;
            try
            {
                restoredContent = JsonSerializer.Deserialize<DocumentContentDto>(version.ContentJson, JsonOptions);
            }
            catch
            {
                restoredContent = null;
            }

            if (restoredContent == null ||
                ((restoredContent.Blocks == null || restoredContent.Blocks.Count == 0)
                 && restoredContent.Paragraphs.Count == 0
                 && restoredContent.Tables.Count == 0))
            {
                return ServiceResult<DocumentDto>.BadRequest(
                    $"Version {versionNumber} does not contain restorable document content JSON.");
            }

            var latestVersion = await _db.DocumentVersions
                .Where(v => v.DocumentId == id)
                .MaxAsync(v => (int?)v.VersionNumber) ?? 1;
            var nextVersion = latestVersion + 1;

            var existingMeta = JsonSerializer.Deserialize<DocumentMetadataDto>(entity.MetadataJson, JsonOptions)
                               ?? new DocumentMetadataDto();
            var author = authUser?.FullName ?? authUser?.Username ?? existingMeta.Author ?? "Unknown";

            var updatedMeta = new DocumentMetadataDto
            {
                Author = author,
                CreatedAt = string.IsNullOrWhiteSpace(existingMeta.CreatedAt) ? entity.CreatedAt.ToString("O") : existingMeta.CreatedAt,
                Description = existingMeta.Description,
                TemplateSource = existingMeta.TemplateSource,
                Version = nextVersion
            };

            entity.Title = string.IsNullOrWhiteSpace(version.Title) ? entity.Title : version.Title;
            entity.ContentJson = JsonSerializer.Serialize(restoredContent, JsonOptions);
            entity.MetadataJson = JsonSerializer.Serialize(updatedMeta, JsonOptions);
            entity.UpdatedAt = DateTime.UtcNow;

            var metadataEntity = await _db.Metadata.FirstOrDefaultAsync(m => m.DocumentId == id);
            if (metadataEntity != null)
            {
                metadataEntity.Version = nextVersion;
                metadataEntity.Author = author;
            }

            _db.DocumentVersions.Add(new DocumentVersionEntity
            {
                DocumentId = id,
                VersionNumber = nextVersion,
                Title = entity.Title,
                ContentJson = entity.ContentJson,
                Author = author,
                ChangeNotes = $"Восстановлено из версии v{versionNumber}",
                CreatedAt = DateTime.UtcNow
            });

            await _db.SaveChangesAsync();

            var responseDto = new DocumentDto
            {
                Id = entity.Id,
                Title = entity.Title,
                Metadata = updatedMeta,
                Content = restoredContent,
                Settings = JsonSerializer.Deserialize<DocumentSettingsDto>(entity.SettingsJson, JsonOptions) ?? new DocumentSettingsDto()
            };

            await _jsonStorage.SaveDocumentJsonAsync(responseDto);
            return ServiceResult<DocumentDto>.Ok(responseDto);
        }

        public async Task<ServiceResult<DocumentProcessResponse>> ProcessAsync(
            DocumentProcessRequest? request,
            long? requestContentLength,
            string? clientIp)
        {
            if (requestContentLength.HasValue && requestContentLength.Value > MaxAllowedSizeBytes)
            {
                return ServiceResult<DocumentProcessResponse>.PayloadTooLarge(
                    $"Request payload size ({requestContentLength.Value / 1024.0 / 1024.0:F2} MB) exceeds maximum allowed limit of {MaxAllowedSizeBytes / 1024.0 / 1024.0:F0} MB.");
            }

            if (request == null)
            {
                return ServiceResult<DocumentProcessResponse>.BadRequest("Request body cannot be null.");
            }

            if (string.IsNullOrEmpty(request.Text))
            {
                return ServiceResult<DocumentProcessResponse>.BadRequest("Document text cannot be empty.");
            }

            long byteSize = Encoding.UTF8.GetByteCount(request.Text);
            if (byteSize > MaxAllowedSizeBytes)
            {
                return ServiceResult<DocumentProcessResponse>.PayloadTooLarge(
                    $"Document payload size ({byteSize / 1024.0 / 1024.0:F2} MB) exceeds maximum allowed limit of {MaxAllowedSizeBytes / 1024.0 / 1024.0:F0} MB.");
            }

            if (!TextProcessingService.TryGetOperation(request, out var op, out var error))
            {
                return ServiceResult<DocumentProcessResponse>.BadRequest(error);
            }

            _textService.TryProcess(request.Text, op, out var processedText, out _);

            var docId = string.IsNullOrWhiteSpace(request.Id) ? "doc-proc" : request.Id.Trim();
            _db.ProcessingHistory.Add(new ProcessingHistoryEntity
            {
                DocumentId = docId,
                Operation = op.Name(),
                InputLength = request.Text.Length,
                ResultLength = processedText.Length,
                ClientIp = clientIp,
                Timestamp = DateTime.UtcNow
            });
            await _db.SaveChangesAsync();

            var paragraphs = request.Text.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.None);
            var words = TextAnalysisHelper.SplitWords(request.Text);

            return ServiceResult<DocumentProcessResponse>.Ok(new DocumentProcessResponse
            {
                Id = docId,
                Result = processedText,
                CharactersCount = request.Text.Length,
                WordsCount = words.Length,
                ParagraphsCount = paragraphs.Length
            });
        }

        public async Task<ServiceResult<DocumentCheckResult>> CheckAsync(DocumentCheckRequest? request, string? clientIp)
        {
            if (request == null)
            {
                return ServiceResult<DocumentCheckResult>.BadRequest("Request body cannot be null.");
            }

            var result = _textService.InspectDocument(request);

            _db.ProcessingHistory.Add(new ProcessingHistoryEntity
            {
                DocumentId = string.IsNullOrWhiteSpace(request.DocumentId) ? "active-doc" : request.DocumentId.Trim(),
                Operation = "check",
                InputLength = request.Text?.Length ?? 0,
                ResultLength = result.Summary.Length,
                ClientIp = clientIp,
                Timestamp = DateTime.UtcNow
            });
            await _db.SaveChangesAsync();

            return ServiceResult<DocumentCheckResult>.Ok(result);
        }

        public async Task<ServiceResult<DocumentUploadResponse>> UploadDocxAsync(
            Stream? fileStream,
            string? originalFileName,
            long fileLength,
            long? requestContentLength,
            string? clientIp)
        {
            if (requestContentLength.HasValue && requestContentLength.Value > MaxAllowedSizeBytes)
            {
                return ServiceResult<DocumentUploadResponse>.PayloadTooLarge(
                    $"Uploaded file size ({requestContentLength.Value / 1024.0 / 1024.0:F2} MB) exceeds maximum allowed limit of {MaxAllowedSizeBytes / 1024.0 / 1024.0:F0} MB.");
            }

            if (fileStream == null || fileLength == 0 || string.IsNullOrWhiteSpace(originalFileName))
            {
                return ServiceResult<DocumentUploadResponse>.BadRequest("A non-empty .docx file is required.");
            }

            if (fileLength > MaxAllowedSizeBytes)
            {
                return ServiceResult<DocumentUploadResponse>.PayloadTooLarge(
                    $"Uploaded file '{originalFileName}' ({fileLength / 1024.0 / 1024.0:F2} MB) exceeds maximum allowed limit of {MaxAllowedSizeBytes / 1024.0 / 1024.0:F0} MB.");
            }

            var safeOriginalName = Path.GetFileName(originalFileName);
            var extension = Path.GetExtension(safeOriginalName);
            if (!string.Equals(extension, ".docx", StringComparison.OrdinalIgnoreCase))
            {
                return ServiceResult<DocumentUploadResponse>.BadRequest("Only .docx files are supported for upload.");
            }

            byte[] fileBytes;
            using (var ms = new MemoryStream())
            {
                var buffer = new byte[81920];
                long totalRead = 0;
                int bytesRead;
                while ((bytesRead = await fileStream.ReadAsync(buffer, 0, buffer.Length)) > 0)
                {
                    totalRead += bytesRead;
                    if (totalRead > MaxAllowedSizeBytes)
                    {
                        return ServiceResult<DocumentUploadResponse>.PayloadTooLarge(
                            $"Uploaded file '{originalFileName}' exceeds maximum allowed limit of {MaxAllowedSizeBytes / 1024.0 / 1024.0:F0} MB.");
                    }

                    ms.Write(buffer, 0, bytesRead);
                }

                fileBytes = ms.ToArray();
            }

            if (!IsValidDocxArchive(fileBytes))
            {
                return ServiceResult<DocumentUploadResponse>.BadRequest(
                    "Invalid .docx file: expected a valid OpenXML ZIP archive containing word/document.xml.");
            }

            var safeBaseName = new string(Path.GetFileNameWithoutExtension(safeOriginalName)
                .Select(ch => char.IsLetterOrDigit(ch) || ch == '-' || ch == '_' ? ch : '_')
                .ToArray());
            if (string.IsNullOrWhiteSpace(safeBaseName))
            {
                safeBaseName = "document";
            }

            var uploadId = $"upl-{Guid.NewGuid():N}".Substring(0, 12);
            var storedFileName = $"{DateTime.UtcNow:yyyyMMddHHmmss}_{uploadId}_{safeBaseName}.docx";
            var uploadsDir = GetUploadsDirectory();
            var fullFilePath = Path.Combine(uploadsDir, storedFileName);

            await File.WriteAllBytesAsync(fullFilePath, fileBytes);
            var actualLength = fileBytes.LongLength;

            var now = DateTime.UtcNow;
            _db.ProcessingHistory.Add(new ProcessingHistoryEntity
            {
                DocumentId = uploadId,
                Operation = "upload_docx",
                InputLength = (int)Math.Min(int.MaxValue, actualLength),
                ResultLength = (int)Math.Min(int.MaxValue, actualLength),
                ClientIp = clientIp,
                Timestamp = now
            });

            _db.Logs.Add(new LogEntryEntity
            {
                Timestamp = now,
                Level = "Information",
                Message = $"Uploaded file '{safeOriginalName}' ({actualLength} bytes) stored as '{storedFileName}'.",
                Source = "DocumentService.UploadDocxAsync"
            });

            await _db.SaveChangesAsync();

            _logger.LogInformation("Stored uploaded .docx file '{FileName}' ({SizeBytes} bytes) in App_Data/uploads as '{StoredFileName}'.",
                safeOriginalName, actualLength, storedFileName);

            return ServiceResult<DocumentUploadResponse>.Created(new DocumentUploadResponse
            {
                Id = uploadId,
                FileName = safeOriginalName,
                StoredFileName = storedFileName,
                RelativePath = $"App_Data/uploads/{storedFileName}",
                SizeBytes = actualLength,
                UploadedAt = now
            });
        }

        public List<DocumentUploadResponse> ListUploads()
        {
            var uploadsDir = GetUploadsDirectory();
            return Directory.GetFiles(uploadsDir, "*.docx")
                .Select(path => new FileInfo(path))
                .OrderByDescending(fi => fi.CreationTimeUtc)
                .Select(fi => new DocumentUploadResponse
                {
                    Id = fi.Name,
                    FileName = fi.Name,
                    StoredFileName = fi.Name,
                    RelativePath = $"App_Data/uploads/{fi.Name}",
                    SizeBytes = fi.Length,
                    UploadedAt = fi.CreationTimeUtc
                })
                .ToList();
        }

        public ServiceResult<DownloadFileStreamResult> OpenUploadedFile(string fileName)
        {
            var safeName = Path.GetFileName(fileName);
            if (string.IsNullOrWhiteSpace(safeName) || !string.Equals(safeName, fileName, StringComparison.Ordinal))
            {
                return ServiceResult<DownloadFileStreamResult>.BadRequest("Invalid file name.");
            }

            if (!string.Equals(Path.GetExtension(safeName), ".docx", StringComparison.OrdinalIgnoreCase))
            {
                return ServiceResult<DownloadFileStreamResult>.BadRequest("Only .docx files can be downloaded.");
            }

            var uploadsDir = Path.GetFullPath(GetUploadsDirectory());
            var uploadsDirWithSeparator = uploadsDir.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
                ? uploadsDir
                : uploadsDir + Path.DirectorySeparatorChar;
            var fullPath = Path.GetFullPath(Path.Combine(uploadsDir, safeName));
            if (!fullPath.StartsWith(uploadsDirWithSeparator, StringComparison.OrdinalIgnoreCase))
            {
                return ServiceResult<DownloadFileStreamResult>.BadRequest("Invalid file path.");
            }

            if (!File.Exists(fullPath))
            {
                return ServiceResult<DownloadFileStreamResult>.NotFound($"Uploaded file '{safeName}' was not found.");
            }

            var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read);
            return ServiceResult<DownloadFileStreamResult>.Ok(new DownloadFileStreamResult
            {
                Stream = stream,
                ContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                FileName = safeName
            });
        }

        private static string ResolveAuthor(UserEntity? authUser, string? requestedAuthor, string? fallbackAuthor)
        {
            if (authUser != null)
            {
                return !string.IsNullOrWhiteSpace(authUser.FullName)
                    ? authUser.FullName
                    : authUser.Username;
            }

            if (!string.IsNullOrWhiteSpace(requestedAuthor))
            {
                return requestedAuthor.Trim();
            }

            return string.IsNullOrWhiteSpace(fallbackAuthor) ? "Unknown" : fallbackAuthor;
        }

        private static bool IsValidDocxArchive(byte[] bytes)
        {
            if (bytes.Length < 4 ||
                bytes[0] != 0x50 || bytes[1] != 0x4B || bytes[2] != 0x03 || bytes[3] != 0x04)
            {
                return false;
            }

            try
            {
                using var ms = new MemoryStream(bytes, writable: false);
                using var archive = new ZipArchive(ms, ZipArchiveMode.Read, leaveOpen: false);
                return archive.Entries.Any(e =>
                    string.Equals(e.FullName, "word/document.xml", StringComparison.OrdinalIgnoreCase));
            }
            catch (InvalidDataException)
            {
                return false;
            }
        }

        private static DocumentDto MapToDto(DocumentEntity entity, DocumentMetadataDto? overrideMeta = null)
        {
            return new DocumentDto
            {
                Id = entity.Id,
                Title = entity.Title,
                Metadata = overrideMeta ?? JsonSerializer.Deserialize<DocumentMetadataDto>(entity.MetadataJson, JsonOptions) ?? new DocumentMetadataDto(),
                Content = JsonSerializer.Deserialize<DocumentContentDto>(entity.ContentJson, JsonOptions) ?? new DocumentContentDto(),
                Settings = JsonSerializer.Deserialize<DocumentSettingsDto>(entity.SettingsJson, JsonOptions) ?? new DocumentSettingsDto()
            };
        }
    }
}
