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
        private readonly DocumentAutoFixService _autoFixService;
        private readonly JsonFileStorageService _jsonStorage;
        private readonly IWebHostEnvironment _environment;
        private readonly IConfiguration _configuration;
        private readonly ILogger<DocumentService> _logger;

        private static readonly JsonSerializerOptions JsonOptions = new()
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = false,
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
        };

        public DocumentService(
            AppDbContext db,
            TextProcessingService textService,
            JsonFileStorageService jsonStorage,
            IWebHostEnvironment environment,
            IConfiguration configuration,
            ILogger<DocumentService> logger,
            DocumentAutoFixService? autoFixService = null)
        {
            _db = db;
            _textService = textService;
            _autoFixService = autoFixService ?? new DocumentAutoFixService(textService);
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

        public async Task<PagedResult<DocumentSummaryDto>> GetAllAsync(string? search = null, int? page = null, int? pageSize = null)
        {
            var query = _db.Documents.AsNoTracking().AsQueryable();

            var term = search?.Trim();
            if (!string.IsNullOrWhiteSpace(term))
            {
                var normalizedTerm = term.ToLowerInvariant();
                query = query.Where(d => d.SearchText.Contains(normalizedTerm));
            }

            var totalCount = await query.CountAsync();

            var ordered = query
                .OrderByDescending(d => d.UpdatedAt ?? d.CreatedAt)
                .ThenBy(d => d.Id);

            IQueryable<DocumentEntity> pagedQuery = ordered;
            int? appliedPage = null;
            int? appliedPageSize = null;
            if (page.HasValue || pageSize.HasValue)
            {
                appliedPage = Math.Max(1, page ?? 1);
                appliedPageSize = Math.Clamp(pageSize ?? 50, 1, 200);
                pagedQuery = ordered
                    .Skip((appliedPage.Value - 1) * appliedPageSize.Value)
                    .Take(appliedPageSize.Value);
            }

            // SQL projection: do not load ContentJson, SettingsJson, or SearchText into memory
            var rows = await pagedQuery
                .Select(d => new
                {
                    d.Id,
                    d.Title,
                    d.MetadataJson,
                    d.CreatedAt,
                    d.UpdatedAt
                })
                .ToListAsync();

            var summaries = new List<DocumentSummaryDto>(rows.Count);
            foreach (var d in rows)
            {
                var meta = DeserializeMetadataSafe(d.MetadataJson);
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

            return new PagedResult<DocumentSummaryDto>
            {
                Items = summaries,
                TotalCount = totalCount,
                Page = appliedPage,
                PageSize = appliedPageSize
            };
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
            var settingsJson = JsonSerializer.Serialize(doc.Settings, JsonOptions);
            var metadataJson = JsonSerializer.Serialize(doc.Metadata, JsonOptions);
            var entity = new DocumentEntity
            {
                Id = doc.Id,
                Title = doc.Title,
                MetadataJson = metadataJson,
                ContentJson = contentJson,
                SettingsJson = settingsJson,
                SearchText = SearchTextBuilder.BuildForDocument(doc.Id, doc.Title, doc.Metadata, doc.Content, doc.Settings),
                ConcurrencyStamp = Guid.NewGuid(),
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
                SettingsJson = settingsJson,
                MetadataJson = metadataJson,
                Author = author,
                ChangeNotes = doc.Metadata.Description ?? "Initial document creation",
                CreatedAt = DateTime.UtcNow
            });

            try
            {
                await _db.SaveChangesAsync();
            }
            catch (DbUpdateException)
            {
                return ServiceResult<DocumentDto>.Conflict($"Document with ID '{doc.Id}' already exists.");
            }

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

            await using var transaction = _db.Database.IsRelational()
                ? await _db.Database.BeginTransactionAsync()
                : null;

            var entity = await _db.Documents.FirstOrDefaultAsync(d => d.Id == id);
            if (entity == null)
            {
                return ServiceResult<DocumentDto>.NotFound($"Document '{id}' was not found.");
            }

            if (!CanModifyDocument(entity, authUser))
            {
                return ServiceResult<DocumentDto>.Forbidden("Only an Admin or the document author can update this document.");
            }

            var latestVersion = await _db.DocumentVersions
                .Where(v => v.DocumentId == id)
                .MaxAsync(v => (int?)v.VersionNumber) ?? 1;
            var nextVersion = latestVersion + 1;

            var existingMeta = DeserializeMetadataSafe(entity.MetadataJson) ?? new DocumentMetadataDto();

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

            var effectiveContent = doc.Content ?? DeserializeContentSafe(entity.ContentJson);
            var effectiveSettings = doc.Settings ?? DeserializeSettingsSafe(entity.SettingsJson);
            entity.SearchText = SearchTextBuilder.BuildForDocument(entity.Id, entity.Title, updatedMeta, effectiveContent, effectiveSettings);
            entity.ConcurrencyStamp = Guid.NewGuid();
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
                SettingsJson = entity.SettingsJson,
                MetadataJson = entity.MetadataJson,
                Author = updatedMeta.Author,
                ChangeNotes = doc.Metadata?.Description ?? $"Updated to version {nextVersion}",
                CreatedAt = DateTime.UtcNow
            });

            try
            {
                await _db.SaveChangesAsync();
                if (transaction != null)
                {
                    await transaction.CommitAsync();
                }
            }
            catch (DbUpdateConcurrencyException)
            {
                return ServiceResult<DocumentDto>.Conflict("Document was modified concurrently by another request. Reload and retry.");
            }
            catch (DbUpdateException)
            {
                return ServiceResult<DocumentDto>.Conflict("Document version conflict occurred during concurrent update. Please retry.");
            }

            var responseDto = MapToDto(entity, updatedMeta);
            await _jsonStorage.SaveDocumentJsonAsync(responseDto);

            return ServiceResult<DocumentDto>.Ok(responseDto);
        }

        public async Task<ServiceResult<bool>> DeleteAsync(string id, UserEntity? authUser = null)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return ServiceResult<bool>.BadRequest("Document ID cannot be empty.");
            }

            if (!ValidationRules.IsValidSafeId(id))
            {
                return ServiceResult<bool>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            var entity = await _db.Documents.AsNoTracking().FirstOrDefaultAsync(d => d.Id == id);
            if (entity == null)
            {
                return ServiceResult<bool>.NotFound($"Document '{id}' was not found.");
            }

            if (!CanModifyDocument(entity, authUser))
            {
                return ServiceResult<bool>.Forbidden("Only an Admin or the document author can delete this document.");
            }

            if (_db.Database.IsRelational())
            {
                await using var transaction = await _db.Database.BeginTransactionAsync();
                await _db.DocumentComments.Where(c => c.DocumentId == id).ExecuteDeleteAsync();
                await _db.DocumentVersions.Where(v => v.DocumentId == id).ExecuteDeleteAsync();
                await _db.Metadata.Where(m => m.DocumentId == id).ExecuteDeleteAsync();
                var deletedRows = await _db.Documents.Where(d => d.Id == id).ExecuteDeleteAsync();
                await transaction.CommitAsync();

                if (deletedRows == 0)
                {
                    return ServiceResult<bool>.NotFound($"Document '{id}' was not found.");
                }
            }
            else
            {
                var tracked = await _db.Documents.FirstOrDefaultAsync(d => d.Id == id);
                if (tracked == null)
                {
                    return ServiceResult<bool>.NotFound($"Document '{id}' was not found.");
                }

                var versions = await _db.DocumentVersions.Where(v => v.DocumentId == id).ToListAsync();
                var comments = await _db.DocumentComments.Where(c => c.DocumentId == id).ToListAsync();
                var metas = await _db.Metadata.Where(m => m.DocumentId == id).ToListAsync();

                _db.DocumentVersions.RemoveRange(versions);
                _db.DocumentComments.RemoveRange(comments);
                _db.Metadata.RemoveRange(metas);
                _db.Documents.Remove(tracked);
                await _db.SaveChangesAsync();
            }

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

            await using var transaction = _db.Database.IsRelational()
                ? await _db.Database.BeginTransactionAsync()
                : null;

            var entity = await _db.Documents.FirstOrDefaultAsync(d => d.Id == id);
            if (entity == null)
            {
                return ServiceResult<DocumentDto>.NotFound($"Document '{id}' was not found.");
            }

            if (!CanModifyDocument(entity, authUser))
            {
                return ServiceResult<DocumentDto>.Forbidden("Only an Admin or the document author can update this document.");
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

            var existingMeta = DeserializeMetadataSafe(entity.MetadataJson) ?? new DocumentMetadataDto();
            var versionMeta = (!string.IsNullOrWhiteSpace(version.MetadataJson) && version.MetadataJson.Trim() != "{}")
                ? DeserializeMetadataSafe(version.MetadataJson)
                : null;
            var author = authUser?.FullName ?? authUser?.Username ?? existingMeta.Author ?? "Unknown";

            var updatedMeta = new DocumentMetadataDto
            {
                Author = author,
                CreatedAt = string.IsNullOrWhiteSpace(existingMeta.CreatedAt) ? entity.CreatedAt.ToString("O") : existingMeta.CreatedAt,
                Description = versionMeta?.Description ?? existingMeta.Description,
                TemplateSource = versionMeta?.TemplateSource ?? existingMeta.TemplateSource,
                Version = nextVersion
            };

            DocumentSettingsDto? restoredSettings = null;
            if (!string.IsNullOrWhiteSpace(version.SettingsJson) && version.SettingsJson.Trim() != "{}")
            {
                restoredSettings = DeserializeSettingsSafe(version.SettingsJson);
            }

            var effectiveSettings = restoredSettings ?? DeserializeSettingsSafe(entity.SettingsJson);

            entity.Title = string.IsNullOrWhiteSpace(version.Title) ? entity.Title : version.Title;
            entity.ContentJson = JsonSerializer.Serialize(restoredContent, JsonOptions);
            entity.SettingsJson = JsonSerializer.Serialize(effectiveSettings, JsonOptions);
            entity.MetadataJson = JsonSerializer.Serialize(updatedMeta, JsonOptions);
            entity.SearchText = SearchTextBuilder.BuildForDocument(entity.Id, entity.Title, updatedMeta, restoredContent, effectiveSettings);
            entity.ConcurrencyStamp = Guid.NewGuid();
            entity.UpdatedAt = DateTime.UtcNow;

            var metadataEntity = await _db.Metadata.FirstOrDefaultAsync(m => m.DocumentId == id);
            if (metadataEntity != null)
            {
                metadataEntity.Version = nextVersion;
                metadataEntity.Author = author;
                metadataEntity.Description = updatedMeta.Description;
            }

            _db.DocumentVersions.Add(new DocumentVersionEntity
            {
                DocumentId = id,
                VersionNumber = nextVersion,
                Title = entity.Title,
                ContentJson = entity.ContentJson,
                SettingsJson = entity.SettingsJson,
                MetadataJson = entity.MetadataJson,
                Author = author,
                ChangeNotes = $"Восстановлено из версии v{versionNumber}",
                CreatedAt = DateTime.UtcNow
            });

            try
            {
                await _db.SaveChangesAsync();
                if (transaction != null)
                {
                    await transaction.CommitAsync();
                }
            }
            catch (DbUpdateConcurrencyException)
            {
                return ServiceResult<DocumentDto>.Conflict("Document was modified concurrently while restoring version. Please retry.");
            }
            catch (DbUpdateException)
            {
                return ServiceResult<DocumentDto>.Conflict("Document version conflict occurred while restoring version. Please retry.");
            }

            var responseDto = new DocumentDto
            {
                Id = entity.Id,
                Title = entity.Title,
                Metadata = updatedMeta,
                Content = restoredContent,
                Settings = effectiveSettings
            };

            await _jsonStorage.SaveDocumentJsonAsync(responseDto);
            return ServiceResult<DocumentDto>.Ok(responseDto);
        }

        public async Task<ServiceResult<DocumentVersionDiffDto>> GetVersionDiffAsync(string documentId, int fromVersion, int toVersion)
        {
            if (string.IsNullOrWhiteSpace(documentId))
            {
                return ServiceResult<DocumentVersionDiffDto>.BadRequest("Document ID cannot be empty.");
            }

            if (!ValidationRules.IsValidSafeId(documentId))
            {
                return ServiceResult<DocumentVersionDiffDto>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            if (fromVersion <= 0 || toVersion <= 0)
            {
                return ServiceResult<DocumentVersionDiffDto>.BadRequest("Version numbers must be positive integers.");
            }

            var docExists = await _db.Documents.AsNoTracking().AnyAsync(d => d.Id == documentId);
            if (!docExists)
            {
                return ServiceResult<DocumentVersionDiffDto>.NotFound($"Document '{documentId}' was not found.");
            }

            var versions = await _db.DocumentVersions
                .AsNoTracking()
                .Where(v => v.DocumentId == documentId && (v.VersionNumber == fromVersion || v.VersionNumber == toVersion))
                .ToListAsync();

            var fromEntity = versions.FirstOrDefault(v => v.VersionNumber == fromVersion);
            if (fromEntity == null)
            {
                return ServiceResult<DocumentVersionDiffDto>.NotFound($"Version {fromVersion} for document '{documentId}' was not found.");
            }

            var toEntity = versions.FirstOrDefault(v => v.VersionNumber == toVersion);
            if (toEntity == null)
            {
                return ServiceResult<DocumentVersionDiffDto>.NotFound($"Version {toVersion} for document '{documentId}' was not found.");
            }

            var fromContent = DeserializeContentSafe(fromEntity.ContentJson);
            var toContent = DeserializeContentSafe(toEntity.ContentJson);

            var oldBlocks = ExtractComparableBlocks(fromContent);
            var newBlocks = ExtractComparableBlocks(toContent);
            var diffBlocks = ComputeBlockDiff(oldBlocks, newBlocks);

            var diff = new DocumentVersionDiffDto
            {
                DocumentId = documentId,
                FromVersion = fromVersion,
                ToVersion = toVersion,
                FromTitle = fromEntity.Title ?? string.Empty,
                ToTitle = toEntity.Title ?? string.Empty,
                TitleChanged = !string.Equals(fromEntity.Title ?? string.Empty, toEntity.Title ?? string.Empty, StringComparison.Ordinal),
                FromAuthor = fromEntity.Author,
                ToAuthor = toEntity.Author,
                FromCreatedAt = fromEntity.CreatedAt,
                ToCreatedAt = toEntity.CreatedAt,
                AddedCount = diffBlocks.Count(b => b.Status == "added"),
                RemovedCount = diffBlocks.Count(b => b.Status == "removed"),
                ModifiedCount = diffBlocks.Count(b => b.Status == "modified"),
                UnchangedCount = diffBlocks.Count(b => b.Status == "unchanged"),
                Blocks = diffBlocks
            };

            return ServiceResult<DocumentVersionDiffDto>.Ok(diff);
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

        public static DocumentVersionDiffDto ComputeDocumentDiff(
            DocumentDto beforeDoc,
            DocumentDto afterDoc,
            int fromVersion = 0,
            int toVersion = 0)
        {
            var fromContent = beforeDoc?.Content ?? new DocumentContentDto();
            var toContent = afterDoc?.Content ?? new DocumentContentDto();

            var oldBlocks = ExtractComparableBlocks(fromContent);
            var newBlocks = ExtractComparableBlocks(toContent);
            var diffBlocks = ComputeBlockDiff(oldBlocks, newBlocks);

            var fromTitle = beforeDoc?.Title ?? string.Empty;
            var toTitle = afterDoc?.Title ?? string.Empty;

            return new DocumentVersionDiffDto
            {
                DocumentId = afterDoc?.Id ?? beforeDoc?.Id ?? string.Empty,
                FromVersion = fromVersion,
                ToVersion = toVersion,
                FromTitle = fromTitle,
                ToTitle = toTitle,
                TitleChanged = !string.Equals(fromTitle, toTitle, StringComparison.Ordinal),
                FromAuthor = beforeDoc?.Metadata?.Author,
                ToAuthor = afterDoc?.Metadata?.Author,
                AddedCount = diffBlocks.Count(b => b.Status == "added"),
                RemovedCount = diffBlocks.Count(b => b.Status == "removed"),
                ModifiedCount = diffBlocks.Count(b => b.Status == "modified"),
                UnchangedCount = diffBlocks.Count(b => b.Status == "unchanged"),
                Blocks = diffBlocks
            };
        }

        public async Task<ServiceResult<DocumentCheckResult>> CheckAsync(DocumentCheckRequest? request, string? clientIp)
        {
            if (request == null)
            {
                return ServiceResult<DocumentCheckResult>.BadRequest("Request body cannot be null.");
            }

            var effectiveRequest = new DocumentCheckRequest
            {
                DocumentId = request.DocumentId,
                Text = request.Text ?? string.Empty,
                Paragraphs = request.Paragraphs,
                TableCount = request.TableCount,
                PageCount = request.PageCount,
                MaxPageCount = request.MaxPageCount,
                Document = request.Document,
                RequiredSections = request.RequiredSections
            };

            if (effectiveRequest.Document == null
                && !string.IsNullOrWhiteSpace(effectiveRequest.DocumentId)
                && ValidationRules.IsValidSafeId(effectiveRequest.DocumentId.Trim()))
            {
                var docId = effectiveRequest.DocumentId.Trim();
                var entity = await _db.Documents.AsNoTracking().FirstOrDefaultAsync(d => d.Id == docId);
                if (entity != null)
                {
                    var dbDoc = MapToDto(entity);
                    bool callerPassedExplicitText = !string.IsNullOrEmpty(effectiveRequest.Text) || effectiveRequest.Paragraphs != null;
                    if (!callerPassedExplicitText)
                    {
                        effectiveRequest.Document = dbDoc;
                    }
                    else if (dbDoc.Settings?.StructureConfig?.Partitions != null &&
                             dbDoc.Settings.StructureConfig.Partitions.Any(p => p != null && p.IsRequired && !string.IsNullOrWhiteSpace(p.Name)))
                    {
                        var mergedRequired = TextProcessingService.CollectRequiredSections(dbDoc, effectiveRequest.RequiredSections);
                        effectiveRequest.RequiredSections = mergedRequired;
                    }
                }
            }

            var result = _textService.InspectDocument(effectiveRequest);

            _db.ProcessingHistory.Add(new ProcessingHistoryEntity
            {
                DocumentId = string.IsNullOrWhiteSpace(effectiveRequest.DocumentId) ? "active-doc" : effectiveRequest.DocumentId.Trim(),
                Operation = "check",
                InputLength = result.CharacterCount,
                ResultLength = result.Summary.Length,
                ClientIp = clientIp,
                Timestamp = DateTime.UtcNow
            });
            await _db.SaveChangesAsync();

            return ServiceResult<DocumentCheckResult>.Ok(result);
        }

        public async Task<ServiceResult<DocumentAutoFixResult>> AutoFixAsync(
            string id,
            DocumentAutoFixRequest? request,
            UserEntity? authUser,
            string? clientIp)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return ServiceResult<DocumentAutoFixResult>.BadRequest("Document ID cannot be empty.");
            }

            if (!ValidationRules.IsValidSafeId(id))
            {
                return ServiceResult<DocumentAutoFixResult>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            var req = request ?? new DocumentAutoFixRequest();

            if (!req.Apply)
            {
                var roEntity = await _db.Documents.AsNoTracking().FirstOrDefaultAsync(d => d.Id == id);
                if (roEntity == null)
                {
                    return ServiceResult<DocumentAutoFixResult>.NotFound($"Document '{id}' was not found.");
                }

                var previewResult = _autoFixService.AutoFix(MapToDto(roEntity), req);
                previewResult.DocumentId = roEntity.Id;
                previewResult.Applied = false;
                previewResult.NewVersion = null;
                return ServiceResult<DocumentAutoFixResult>.Ok(previewResult);
            }

            await using var transaction = _db.Database.IsRelational()
                ? await _db.Database.BeginTransactionAsync()
                : null;

            var entity = await _db.Documents.FirstOrDefaultAsync(d => d.Id == id);
            if (entity == null)
            {
                return ServiceResult<DocumentAutoFixResult>.NotFound($"Document '{id}' was not found.");
            }

            if (!CanModifyDocument(entity, authUser))
            {
                return ServiceResult<DocumentAutoFixResult>.Forbidden("Only an Admin or the document author can apply auto-fix to this document.");
            }

            var sourceDoc = MapToDto(entity);
            var fixResult = _autoFixService.AutoFix(sourceDoc, req);
            fixResult.DocumentId = entity.Id;

            if (fixResult.AppliedFixes.Count == 0)
            {
                fixResult.Applied = false;
                fixResult.NewVersion = null;
                return ServiceResult<DocumentAutoFixResult>.Ok(fixResult);
            }

            var latestVersion = await _db.DocumentVersions
                .Where(v => v.DocumentId == id)
                .MaxAsync(v => (int?)v.VersionNumber) ?? 1;
            var nextVersion = latestVersion + 1;

            var existingMeta = DeserializeMetadataSafe(entity.MetadataJson) ?? new DocumentMetadataDto();
            var author = ResolveAuthor(authUser, null, existingMeta.Author);
            var updatedMeta = new DocumentMetadataDto
            {
                Author = string.IsNullOrWhiteSpace(author) ? "Unknown" : author,
                CreatedAt = string.IsNullOrWhiteSpace(existingMeta.CreatedAt) ? entity.CreatedAt.ToString("O") : existingMeta.CreatedAt,
                Description = existingMeta.Description,
                TemplateSource = existingMeta.TemplateSource,
                Version = nextVersion
            };

            var fixedDoc = fixResult.FixedDocument;
            fixedDoc.Id = entity.Id;
            fixedDoc.Title = entity.Title;
            fixedDoc.Metadata = updatedMeta;

            var contentJson = JsonSerializer.Serialize(fixedDoc.Content, JsonOptions);
            var settingsJson = JsonSerializer.Serialize(fixedDoc.Settings, JsonOptions);
            var metadataJson = JsonSerializer.Serialize(updatedMeta, JsonOptions);

            entity.ContentJson = contentJson;
            entity.SettingsJson = settingsJson;
            entity.MetadataJson = metadataJson;
            entity.SearchText = SearchTextBuilder.BuildForDocument(entity.Id, entity.Title, updatedMeta, fixedDoc.Content, fixedDoc.Settings);
            entity.ConcurrencyStamp = Guid.NewGuid();
            entity.UpdatedAt = DateTime.UtcNow;

            var metadataEntity = await _db.Metadata.FirstOrDefaultAsync(m => m.DocumentId == id);
            if (metadataEntity != null)
            {
                metadataEntity.Version = nextVersion;
                metadataEntity.Author = updatedMeta.Author;
            }

            var changeNotes = $"Автоисправление: {string.Join("; ", fixResult.AppliedFixes)}";
            if (changeNotes.Length > 1000)
            {
                changeNotes = changeNotes.Substring(0, 997) + "...";
            }

            _db.DocumentVersions.Add(new DocumentVersionEntity
            {
                DocumentId = id,
                VersionNumber = nextVersion,
                Title = entity.Title,
                ContentJson = contentJson,
                SettingsJson = settingsJson,
                MetadataJson = metadataJson,
                Author = updatedMeta.Author,
                ChangeNotes = changeNotes,
                CreatedAt = DateTime.UtcNow
            });

            _db.ProcessingHistory.Add(new ProcessingHistoryEntity
            {
                DocumentId = id,
                Operation = "auto_fix",
                InputLength = fixResult.BeforeCheck.CharacterCount,
                ResultLength = fixResult.AfterCheck.CharacterCount,
                ClientIp = clientIp,
                Timestamp = DateTime.UtcNow
            });

            try
            {
                await _db.SaveChangesAsync();
                if (transaction != null)
                {
                    await transaction.CommitAsync();
                }
            }
            catch (DbUpdateConcurrencyException)
            {
                return ServiceResult<DocumentAutoFixResult>.Conflict("Document was modified concurrently during auto-fix. Reload and retry.");
            }
            catch (DbUpdateException)
            {
                return ServiceResult<DocumentAutoFixResult>.Conflict("Document version conflict occurred during auto-fix. Please retry.");
            }

            await _jsonStorage.SaveDocumentJsonAsync(fixedDoc);

            fixResult.Applied = true;
            fixResult.NewVersion = nextVersion;
            fixResult.Diff.FromVersion = latestVersion;
            fixResult.Diff.ToVersion = nextVersion;

            return ServiceResult<DocumentAutoFixResult>.Ok(fixResult);
        }

        public ServiceResult<DocumentAutoFixResult> AutoFixPreview(DocumentAutoFixRequest? request)
        {
            if (request?.Document == null)
            {
                return ServiceResult<DocumentAutoFixResult>.BadRequest("Document payload is required for auto-fix preview.");
            }

            var previewReq = new DocumentAutoFixRequest
            {
                Apply = false,
                FixWhitespaceAndEmptyParagraphs = request.FixWhitespaceAndEmptyParagraphs,
                FixIntroductionFormatting = request.FixIntroductionFormatting,
                AddMissingRequiredSections = request.AddMissingRequiredSections,
                AnonymizePii = request.AnonymizePii,
                PageCount = request.PageCount,
                MaxPageCount = request.MaxPageCount,
                Document = request.Document
            };

            var result = _autoFixService.AutoFix(request.Document, previewReq);
            result.Applied = false;
            result.NewVersion = null;
            return ServiceResult<DocumentAutoFixResult>.Ok(result);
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

            try
            {
                await _db.SaveChangesAsync();
            }
            catch
            {
                try
                {
                    if (File.Exists(fullFilePath))
                    {
                        File.Delete(fullFilePath);
                    }
                }
                catch
                {
                    // Best-effort cleanup of orphan file on DB save failure
                }

                throw;
            }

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

        private static bool CanModifyDocument(DocumentEntity entity, UserEntity? authUser)
        {
            if (authUser == null)
            {
                return true;
            }

            if (string.Equals(authUser.Role, "Admin", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            var meta = JsonSerializer.Deserialize<DocumentMetadataDto>(entity.MetadataJson, JsonOptions);
            var existingAuthor = meta?.Author?.Trim();
            if (string.IsNullOrWhiteSpace(existingAuthor))
            {
                return false;
            }

            if (!string.IsNullOrWhiteSpace(authUser.Username) &&
                string.Equals(existingAuthor, authUser.Username.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            if (!string.IsNullOrWhiteSpace(authUser.FullName) &&
                string.Equals(existingAuthor, authUser.FullName.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            return false;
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

        private sealed class ComparableBlock
        {
            public string BlockType { get; init; } = "paragraph";
            public int Index { get; init; }
            public string? Style { get; init; }
            public string Text { get; init; } = string.Empty;
            public string? TableName { get; init; }
            public List<List<string>>? Cells { get; init; }
        }

        private enum RawDiffKind { Unchanged, Removed, Added }

        private readonly struct RawDiffOp
        {
            public RawDiffKind Kind { get; init; }
            public ComparableBlock? OldBlock { get; init; }
            public ComparableBlock? NewBlock { get; init; }
        }

        private static DocumentContentDto DeserializeContentSafe(string? json)
        {
            if (string.IsNullOrWhiteSpace(json))
            {
                return new DocumentContentDto();
            }

            try
            {
                return JsonSerializer.Deserialize<DocumentContentDto>(json, JsonOptions) ?? new DocumentContentDto();
            }
            catch
            {
                return new DocumentContentDto();
            }
        }

        private static DocumentSettingsDto DeserializeSettingsSafe(string? json)
        {
            if (string.IsNullOrWhiteSpace(json))
            {
                return new DocumentSettingsDto();
            }

            try
            {
                return JsonSerializer.Deserialize<DocumentSettingsDto>(json, JsonOptions) ?? new DocumentSettingsDto();
            }
            catch
            {
                return new DocumentSettingsDto();
            }
        }

        private static DocumentMetadataDto? DeserializeMetadataSafe(string? json)
        {
            if (string.IsNullOrWhiteSpace(json))
            {
                return null;
            }

            try
            {
                return JsonSerializer.Deserialize<DocumentMetadataDto>(json, JsonOptions);
            }
            catch
            {
                return null;
            }
        }

        private static List<ComparableBlock> ExtractComparableBlocks(DocumentContentDto content)
        {
            var result = new List<ComparableBlock>();
            int idx = 0;

            if (content.Blocks != null && content.Blocks.Count > 0)
            {
                foreach (var block in content.Blocks)
                {
                    if (block == null) continue;
                    var type = (block.Type ?? "paragraph").ToLowerInvariant();
                    if (type == "paragraph" && block.Paragraph != null)
                    {
                        var text = block.Paragraph.Text ?? string.Empty;
                        if (block.Paragraph.IsEmpty == true && string.IsNullOrEmpty(text))
                        {
                            continue;
                        }

                        result.Add(new ComparableBlock
                        {
                            BlockType = "paragraph",
                            Index = idx++,
                            Style = block.Paragraph.Style,
                            Text = text
                        });
                    }
                    else if (type == "table" && block.Table != null)
                    {
                        var cells = ExtractTableCells(block.Table);
                        result.Add(new ComparableBlock
                        {
                            BlockType = "table",
                            Index = idx++,
                            TableName = string.IsNullOrWhiteSpace(block.Table.Name) ? $"Table{idx}" : block.Table.Name,
                            Text = string.Join("\n", cells.Select(r => string.Join(" | ", r))),
                            Cells = cells
                        });
                    }
                }

                return result;
            }

            if (content.Paragraphs != null)
            {
                foreach (var p in content.Paragraphs)
                {
                    if (p == null) continue;
                    var text = p.Text ?? string.Empty;
                    if (p.IsEmpty == true && string.IsNullOrEmpty(text))
                    {
                        continue;
                    }

                    result.Add(new ComparableBlock
                    {
                        BlockType = "paragraph",
                        Index = idx++,
                        Style = p.Style,
                        Text = text
                    });
                }
            }

            if (content.Tables != null)
            {
                int tNum = 1;
                foreach (var t in content.Tables)
                {
                    if (t == null) continue;
                    var cells = ExtractTableCells(t);
                    result.Add(new ComparableBlock
                    {
                        BlockType = "table",
                        Index = idx++,
                        TableName = string.IsNullOrWhiteSpace(t.Name) ? $"Table{tNum}" : t.Name,
                        Text = string.Join("\n", cells.Select(r => string.Join(" | ", r))),
                        Cells = cells
                    });
                    tNum++;
                }
            }

            return result;
        }

        private static List<List<string>> ExtractTableCells(TableDto table)
        {
            if (table.StructuredRows != null && table.StructuredRows.Count > 0)
            {
                var rows = new List<List<string>>(table.StructuredRows.Count);
                foreach (var sr in table.StructuredRows)
                {
                    var row = new List<string>(sr.Cells?.Count ?? 0);
                    if (sr.Cells != null)
                    {
                        foreach (var cell in sr.Cells)
                        {
                            var cellText = cell.Paragraphs != null
                                ? string.Join("\n", cell.Paragraphs.Select(p => p.Text ?? string.Empty).Where(t => t.Length > 0))
                                : string.Empty;
                            row.Add(cellText);
                        }
                    }
                    rows.Add(row);
                }
                return rows;
            }

            if (table.Rows != null && table.Rows.Count > 0)
            {
                return table.Rows
                    .Select(r => r == null ? new List<string>() : r.Select(c => c ?? string.Empty).ToList())
                    .ToList();
            }

            return new List<List<string>>();
        }

        private static bool BlocksEqual(ComparableBlock a, ComparableBlock b)
        {
            if (!string.Equals(a.BlockType, b.BlockType, StringComparison.Ordinal))
            {
                return false;
            }

            if (a.BlockType == "table")
            {
                return TableCellsEqual(a.Cells, b.Cells);
            }

            return string.Equals(a.Text, b.Text, StringComparison.Ordinal);
        }

        private static bool TableCellsEqual(List<List<string>>? a, List<List<string>>? b)
        {
            if (ReferenceEquals(a, b)) return true;
            if (a == null || b == null || a.Count != b.Count) return false;
            for (int r = 0; r < a.Count; r++)
            {
                if (!RowCellsEqual(a[r], b[r])) return false;
            }
            return true;
        }

        private static bool RowCellsEqual(List<string>? a, List<string>? b)
        {
            if (ReferenceEquals(a, b)) return true;
            if (a == null || b == null || a.Count != b.Count) return false;
            for (int c = 0; c < a.Count; c++)
            {
                if (!string.Equals(a[c], b[c], StringComparison.Ordinal)) return false;
            }
            return true;
        }

        private static List<DiffBlockItemDto> ComputeBlockDiff(List<ComparableBlock> oldBlocks, List<ComparableBlock> newBlocks)
        {
            var rawOps = ComputeLcsOps(oldBlocks, newBlocks, BlocksEqual);
            var output = new List<DiffBlockItemDto>();

            int i = 0;
            while (i < rawOps.Count)
            {
                if (rawOps[i].Kind == RawDiffKind.Unchanged)
                {
                    output.Add(BuildUnchangedBlockDto(rawOps[i].OldBlock!, rawOps[i].NewBlock!));
                    i++;
                    continue;
                }

                // Collect contiguous hunk of Removed / Added ops
                var removed = new List<ComparableBlock>();
                var added = new List<ComparableBlock>();
                while (i < rawOps.Count && rawOps[i].Kind != RawDiffKind.Unchanged)
                {
                    if (rawOps[i].Kind == RawDiffKind.Removed && rawOps[i].OldBlock != null)
                    {
                        removed.Add(rawOps[i].OldBlock!);
                    }
                    else if (rawOps[i].Kind == RawDiffKind.Added && rawOps[i].NewBlock != null)
                    {
                        added.Add(rawOps[i].NewBlock!);
                    }
                    i++;
                }

                EmitHunkDiffBlocks(removed, added, output);
            }

            return output;
        }

        private static List<RawDiffOp> ComputeLcsOps(
            IReadOnlyList<ComparableBlock> oldList,
            IReadOnlyList<ComparableBlock> newList,
            Func<ComparableBlock, ComparableBlock, bool> equals)
        {
            int n = oldList.Count;
            int m = newList.Count;

            int prefix = 0;
            while (prefix < n && prefix < m && equals(oldList[prefix], newList[prefix]))
            {
                prefix++;
            }

            int suffix = 0;
            while (suffix < n - prefix && suffix < m - prefix && equals(oldList[n - 1 - suffix], newList[m - 1 - suffix]))
            {
                suffix++;
            }

            var ops = new List<RawDiffOp>(n + m);
            for (int k = 0; k < prefix; k++)
            {
                ops.Add(new RawDiffOp { Kind = RawDiffKind.Unchanged, OldBlock = oldList[k], NewBlock = newList[k] });
            }

            int midN = n - prefix - suffix;
            int midM = m - prefix - suffix;

            if (midN > 0 && midM > 0)
            {
                if ((long)midN * midM <= 4_000_000L)
                {
                    var dp = new int[midN + 1, midM + 1];
                    for (int r = midN - 1; r >= 0; r--)
                    {
                        for (int c = midM - 1; c >= 0; c--)
                        {
                            if (equals(oldList[prefix + r], newList[prefix + c]))
                            {
                                dp[r, c] = dp[r + 1, c + 1] + 1;
                            }
                            else
                            {
                                dp[r, c] = Math.Max(dp[r + 1, c], dp[r, c + 1]);
                            }
                        }
                    }

                    int x = 0, y = 0;
                    while (x < midN && y < midM)
                    {
                        if (equals(oldList[prefix + x], newList[prefix + y]))
                        {
                            ops.Add(new RawDiffOp { Kind = RawDiffKind.Unchanged, OldBlock = oldList[prefix + x], NewBlock = newList[prefix + y] });
                            x++;
                            y++;
                        }
                        else if (dp[x + 1, y] >= dp[x, y + 1])
                        {
                            ops.Add(new RawDiffOp { Kind = RawDiffKind.Removed, OldBlock = oldList[prefix + x] });
                            x++;
                        }
                        else
                        {
                            ops.Add(new RawDiffOp { Kind = RawDiffKind.Added, NewBlock = newList[prefix + y] });
                            y++;
                        }
                    }

                    while (x < midN)
                    {
                        ops.Add(new RawDiffOp { Kind = RawDiffKind.Removed, OldBlock = oldList[prefix + x] });
                        x++;
                    }
                    while (y < midM)
                    {
                        ops.Add(new RawDiffOp { Kind = RawDiffKind.Added, NewBlock = newList[prefix + y] });
                        y++;
                    }
                }
                else
                {
                    for (int x = 0; x < midN; x++)
                    {
                        ops.Add(new RawDiffOp { Kind = RawDiffKind.Removed, OldBlock = oldList[prefix + x] });
                    }
                    for (int y = 0; y < midM; y++)
                    {
                        ops.Add(new RawDiffOp { Kind = RawDiffKind.Added, NewBlock = newList[prefix + y] });
                    }
                }
            }
            else if (midN > 0)
            {
                for (int x = 0; x < midN; x++)
                {
                    ops.Add(new RawDiffOp { Kind = RawDiffKind.Removed, OldBlock = oldList[prefix + x] });
                }
            }
            else if (midM > 0)
            {
                for (int y = 0; y < midM; y++)
                {
                    ops.Add(new RawDiffOp { Kind = RawDiffKind.Added, NewBlock = newList[prefix + y] });
                }
            }

            for (int k = 0; k < suffix; k++)
            {
                ops.Add(new RawDiffOp
                {
                    Kind = RawDiffKind.Unchanged,
                    OldBlock = oldList[n - suffix + k],
                    NewBlock = newList[m - suffix + k]
                });
            }

            return ops;
        }

        private static void EmitHunkDiffBlocks(
            List<ComparableBlock> removed,
            List<ComparableBlock> added,
            List<DiffBlockItemDto> output)
        {
            if (removed.Count == 0)
            {
                foreach (var a in added) output.Add(BuildAddedBlockDto(a));
                return;
            }

            if (added.Count == 0)
            {
                foreach (var r in removed) output.Add(BuildRemovedBlockDto(r));
                return;
            }

            int removedParaCount = removed.Count(b => b.BlockType == "paragraph");
            int addedParaCount = added.Count(b => b.BlockType == "paragraph");
            int removedTblCount = removed.Count(b => b.BlockType == "table");
            int addedTblCount = added.Count(b => b.BlockType == "table");

            var candidates = new List<(int RIdx, int AIdx, double Score)>();
            for (int r = 0; r < removed.Count; r++)
            {
                for (int a = 0; a < added.Count; a++)
                {
                    if (!string.Equals(removed[r].BlockType, added[a].BlockType, StringComparison.Ordinal))
                    {
                        continue;
                    }

                    double score;
                    double threshold;
                    if (removed[r].BlockType == "table")
                    {
                        score = ComputeTableSimilarity(removed[r].Cells, added[a].Cells);
                        if (!string.IsNullOrWhiteSpace(removed[r].TableName) &&
                            string.Equals(removed[r].TableName, added[a].TableName, StringComparison.OrdinalIgnoreCase))
                        {
                            score += 0.35;
                        }
                        threshold = (removedTblCount == 1 && addedTblCount == 1) ? -1.0 : 0.15;
                    }
                    else
                    {
                        score = ComputeTextSimilarity(removed[r].Text, added[a].Text);
                        threshold = (removedParaCount == 1 && addedParaCount == 1) ? -1.0 : 0.25;
                    }

                    if (score >= threshold)
                    {
                        candidates.Add((r, a, score));
                    }
                }
            }

            var matchedAddedByRemoved = new Dictionary<int, int>();
            var matchedAddedSet = new HashSet<int>();
            foreach (var cand in candidates.OrderByDescending(c => c.Score).ThenBy(c => Math.Abs(c.RIdx - c.AIdx)))
            {
                if (matchedAddedByRemoved.ContainsKey(cand.RIdx) || matchedAddedSet.Contains(cand.AIdx))
                {
                    continue;
                }
                matchedAddedByRemoved[cand.RIdx] = cand.AIdx;
                matchedAddedSet.Add(cand.AIdx);
            }

            // Emit in order: walk removed & added, interleaving unmatched added items cleanly
            int nextAddEmit = 0;
            for (int r = 0; r < removed.Count; r++)
            {
                if (matchedAddedByRemoved.TryGetValue(r, out int aIdx))
                {
                    while (nextAddEmit < aIdx)
                    {
                        if (!matchedAddedSet.Contains(nextAddEmit))
                        {
                            output.Add(BuildAddedBlockDto(added[nextAddEmit]));
                        }
                        nextAddEmit++;
                    }
                    output.Add(BuildModifiedBlockDto(removed[r], added[aIdx]));
                    if (nextAddEmit == aIdx) nextAddEmit++;
                }
                else
                {
                    output.Add(BuildRemovedBlockDto(removed[r]));
                }
            }

            while (nextAddEmit < added.Count)
            {
                if (!matchedAddedSet.Contains(nextAddEmit))
                {
                    output.Add(BuildAddedBlockDto(added[nextAddEmit]));
                }
                nextAddEmit++;
            }
        }

        private static DiffBlockItemDto BuildUnchangedBlockDto(ComparableBlock oldBlock, ComparableBlock newBlock)
        {
            if (oldBlock.BlockType == "table")
            {
                var cells = newBlock.Cells ?? new List<List<string>>();
                return new DiffBlockItemDto
                {
                    BlockType = "table",
                    Status = "unchanged",
                    OldIndex = oldBlock.Index,
                    NewIndex = newBlock.Index,
                    TableName = newBlock.TableName ?? oldBlock.TableName,
                    OldCells = oldBlock.Cells,
                    NewCells = newBlock.Cells,
                    TableRows = BuildStaticTableRows(cells, "unchanged")
                };
            }

            return new DiffBlockItemDto
            {
                BlockType = "paragraph",
                Status = "unchanged",
                OldIndex = oldBlock.Index,
                NewIndex = newBlock.Index,
                Style = newBlock.Style ?? oldBlock.Style,
                OldText = oldBlock.Text,
                NewText = newBlock.Text
            };
        }

        private static DiffBlockItemDto BuildAddedBlockDto(ComparableBlock newBlock)
        {
            if (newBlock.BlockType == "table")
            {
                var cells = newBlock.Cells ?? new List<List<string>>();
                return new DiffBlockItemDto
                {
                    BlockType = "table",
                    Status = "added",
                    NewIndex = newBlock.Index,
                    TableName = newBlock.TableName,
                    NewCells = cells,
                    TableRows = BuildStaticTableRows(cells, "added")
                };
            }

            return new DiffBlockItemDto
            {
                BlockType = "paragraph",
                Status = "added",
                NewIndex = newBlock.Index,
                Style = newBlock.Style,
                NewText = newBlock.Text
            };
        }

        private static DiffBlockItemDto BuildRemovedBlockDto(ComparableBlock oldBlock)
        {
            if (oldBlock.BlockType == "table")
            {
                var cells = oldBlock.Cells ?? new List<List<string>>();
                return new DiffBlockItemDto
                {
                    BlockType = "table",
                    Status = "removed",
                    OldIndex = oldBlock.Index,
                    TableName = oldBlock.TableName,
                    OldCells = cells,
                    TableRows = BuildStaticTableRows(cells, "removed")
                };
            }

            return new DiffBlockItemDto
            {
                BlockType = "paragraph",
                Status = "removed",
                OldIndex = oldBlock.Index,
                Style = oldBlock.Style,
                OldText = oldBlock.Text
            };
        }

        private static DiffBlockItemDto BuildModifiedBlockDto(ComparableBlock oldBlock, ComparableBlock newBlock)
        {
            if (oldBlock.BlockType == "table")
            {
                var oldCells = oldBlock.Cells ?? new List<List<string>>();
                var newCells = newBlock.Cells ?? new List<List<string>>();
                return new DiffBlockItemDto
                {
                    BlockType = "table",
                    Status = "modified",
                    OldIndex = oldBlock.Index,
                    NewIndex = newBlock.Index,
                    TableName = newBlock.TableName ?? oldBlock.TableName,
                    OldCells = oldCells,
                    NewCells = newCells,
                    TableRows = ComputeTableRowDiff(oldCells, newCells)
                };
            }

            return new DiffBlockItemDto
            {
                BlockType = "paragraph",
                Status = "modified",
                OldIndex = oldBlock.Index,
                NewIndex = newBlock.Index,
                Style = newBlock.Style ?? oldBlock.Style,
                OldText = oldBlock.Text,
                NewText = newBlock.Text
            };
        }

        private static List<DiffTableRowDto> BuildStaticTableRows(List<List<string>> rows, string status)
        {
            var result = new List<DiffTableRowDto>(rows.Count);
            for (int r = 0; r < rows.Count; r++)
            {
                var rowDto = new DiffTableRowDto { RowIndex = r, Status = status };
                var cells = rows[r];
                for (int c = 0; c < cells.Count; c++)
                {
                    rowDto.Cells.Add(new DiffTableCellDto
                    {
                        ColIndex = c,
                        Status = status,
                        OldText = status == "added" ? null : cells[c],
                        NewText = status == "removed" ? null : cells[c]
                    });
                }
                result.Add(rowDto);
            }
            return result;
        }

        private static List<DiffTableRowDto> ComputeTableRowDiff(List<List<string>> oldRows, List<List<string>> newRows)
        {
            int n = oldRows.Count;
            int m = newRows.Count;

            var dp = new int[n + 1, m + 1];
            for (int r = n - 1; r >= 0; r--)
            {
                for (int c = m - 1; c >= 0; c--)
                {
                    dp[r, c] = RowCellsEqual(oldRows[r], newRows[c])
                        ? dp[r + 1, c + 1] + 1
                        : Math.Max(dp[r + 1, c], dp[r, c + 1]);
                }
            }

            var rawRowOps = new List<(RawDiffKind Kind, List<string>? OldRow, List<string>? NewRow)>();
            int x = 0, y = 0;
            while (x < n && y < m)
            {
                if (RowCellsEqual(oldRows[x], newRows[y]))
                {
                    rawRowOps.Add((RawDiffKind.Unchanged, oldRows[x], newRows[y]));
                    x++;
                    y++;
                }
                else if (dp[x + 1, y] >= dp[x, y + 1])
                {
                    rawRowOps.Add((RawDiffKind.Removed, oldRows[x], null));
                    x++;
                }
                else
                {
                    rawRowOps.Add((RawDiffKind.Added, null, newRows[y]));
                    y++;
                }
            }
            while (x < n) rawRowOps.Add((RawDiffKind.Removed, oldRows[x++], null));
            while (y < m) rawRowOps.Add((RawDiffKind.Added, null, newRows[y++]));

            var result = new List<DiffTableRowDto>();
            int rowIdx = 0;
            int idx = 0;

            while (idx < rawRowOps.Count)
            {
                if (rawRowOps[idx].Kind == RawDiffKind.Unchanged)
                {
                    var row = rawRowOps[idx].NewRow!;
                    var dto = new DiffTableRowDto { RowIndex = rowIdx++, Status = "unchanged" };
                    for (int c = 0; c < row.Count; c++)
                    {
                        dto.Cells.Add(new DiffTableCellDto { ColIndex = c, Status = "unchanged", OldText = row[c], NewText = row[c] });
                    }
                    result.Add(dto);
                    idx++;
                    continue;
                }

                var remRows = new List<List<string>>();
                var addRows = new List<List<string>>();
                while (idx < rawRowOps.Count && rawRowOps[idx].Kind != RawDiffKind.Unchanged)
                {
                    if (rawRowOps[idx].Kind == RawDiffKind.Removed) remRows.Add(rawRowOps[idx].OldRow!);
                    else addRows.Add(rawRowOps[idx].NewRow!);
                    idx++;
                }

                int pairCount = Math.Min(remRows.Count, addRows.Count);
                for (int k = 0; k < pairCount; k++)
                {
                    var oRow = remRows[k];
                    var nRow = addRows[k];
                    int maxCols = Math.Max(oRow.Count, nRow.Count);
                    var dto = new DiffTableRowDto { RowIndex = rowIdx++, Status = "modified" };
                    for (int c = 0; c < maxCols; c++)
                    {
                        bool hasOld = c < oRow.Count;
                        bool hasNew = c < nRow.Count;
                        if (hasOld && hasNew)
                        {
                            bool same = string.Equals(oRow[c], nRow[c], StringComparison.Ordinal);
                            dto.Cells.Add(new DiffTableCellDto
                            {
                                ColIndex = c,
                                Status = same ? "unchanged" : "modified",
                                OldText = oRow[c],
                                NewText = nRow[c]
                            });
                        }
                        else if (hasOld)
                        {
                            dto.Cells.Add(new DiffTableCellDto { ColIndex = c, Status = "removed", OldText = oRow[c] });
                        }
                        else
                        {
                            dto.Cells.Add(new DiffTableCellDto { ColIndex = c, Status = "added", NewText = nRow[c] });
                        }
                    }
                    result.Add(dto);
                }

                for (int k = pairCount; k < remRows.Count; k++)
                {
                    var oRow = remRows[k];
                    var dto = new DiffTableRowDto { RowIndex = rowIdx++, Status = "removed" };
                    for (int c = 0; c < oRow.Count; c++)
                    {
                        dto.Cells.Add(new DiffTableCellDto { ColIndex = c, Status = "removed", OldText = oRow[c] });
                    }
                    result.Add(dto);
                }

                for (int k = pairCount; k < addRows.Count; k++)
                {
                    var nRow = addRows[k];
                    var dto = new DiffTableRowDto { RowIndex = rowIdx++, Status = "added" };
                    for (int c = 0; c < nRow.Count; c++)
                    {
                        dto.Cells.Add(new DiffTableCellDto { ColIndex = c, Status = "added", NewText = nRow[c] });
                    }
                    result.Add(dto);
                }
            }

            return result;
        }

        private static double ComputeTableSimilarity(List<List<string>>? a, List<List<string>>? b)
        {
            if (a == null || b == null || (a.Count == 0 && b.Count == 0)) return 1.0;
            if (a.Count == 0 || b.Count == 0) return 0.0;

            var textA = string.Join(" ", a.SelectMany(r => r));
            var textB = string.Join(" ", b.SelectMany(r => r));
            return ComputeTextSimilarity(textA, textB);
        }

        private static double ComputeTextSimilarity(string a, string b)
        {
            if (string.IsNullOrEmpty(a) && string.IsNullOrEmpty(b)) return 1.0;
            if (string.IsNullOrEmpty(a) || string.IsNullOrEmpty(b)) return 0.0;

            var tokensA = a.Split(new[] { ' ', '\t', '\r', '\n', ',', '.', ';', ':', '!', '?', '(', ')', '"', '«', '»' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(t => t.ToLowerInvariant())
                .ToHashSet();
            var tokensB = b.Split(new[] { ' ', '\t', '\r', '\n', ',', '.', ';', ':', '!', '?', '(', ')', '"', '«', '»' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(t => t.ToLowerInvariant())
                .ToHashSet();

            double tokenScore = 0.0;
            if (tokensA.Count > 0 && tokensB.Count > 0)
            {
                int inter = tokensA.Count(t => tokensB.Contains(t));
                int union = tokensA.Count + tokensB.Count - inter;
                tokenScore = union > 0 ? (double)inter / union : 0.0;
            }

            // Character bigram Dice similarity handles single-word edits/inflections well
            var normA = a.Trim().ToLowerInvariant();
            var normB = b.Trim().ToLowerInvariant();
            if (normA.Length < 2 || normB.Length < 2)
            {
                return Math.Max(tokenScore, normA == normB ? 1.0 : 0.0);
            }

            var biA = new HashSet<string>();
            for (int i = 0; i < normA.Length - 1; i++) biA.Add(normA.Substring(i, 2));
            var biB = new HashSet<string>();
            for (int i = 0; i < normB.Length - 1; i++) biB.Add(normB.Substring(i, 2));

            int biInter = biA.Count(bg => biB.Contains(bg));
            double diceScore = (2.0 * biInter) / (biA.Count + biB.Count);

            return Math.Max(tokenScore, diceScore);
        }
    }
}
