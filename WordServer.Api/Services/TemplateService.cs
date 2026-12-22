using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using Microsoft.EntityFrameworkCore;
using WordClient.Core.Models;
using WordClient.Core.Services;
using WordServer.Api.Data;
using WordServer.Api.Data.Entities;

namespace WordServer.Api.Services
{
    public sealed class TemplateService : ITemplateService
    {
        private const long MaxTemplateFileBytes = 104_857_600; // 100 MB
        private readonly AppDbContext _db;
        private readonly JsonFileStorageService _jsonStorage;

        private static readonly JsonSerializerOptions JsonOptions = new()
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = false,
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
        };

        public TemplateService(AppDbContext db, JsonFileStorageService jsonStorage)
        {
            _db = db;
            _jsonStorage = jsonStorage;
        }

        public async Task<PagedResult<TemplateSummaryDto>> GetAllAsync(
            int? categoryId = null,
            string? search = null,
            int? page = null,
            int? pageSize = null)
        {
            var query = _db.Templates.AsNoTracking().AsQueryable();
            if (categoryId.HasValue)
            {
                query = query.Where(t => t.CategoryId == categoryId.Value);
            }

            var term = search?.Trim();
            if (!string.IsNullOrWhiteSpace(term))
            {
                var normalizedTerm = term.ToLowerInvariant();
                query = query.Where(t => t.SearchText.Contains(normalizedTerm));
            }

            var totalCount = await query.CountAsync();

            var ordered = query
                .OrderByDescending(t => t.CreatedAt)
                .ThenBy(t => t.Id);

            IQueryable<TemplateEntity> pagedQuery = ordered;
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

            // SQL projection: do not load DocumentStructureJson (including base64 images), SettingsJson, or SearchText
            var rows = await pagedQuery
                .Select(t => new
                {
                    t.Id,
                    t.Name,
                    t.Description,
                    t.CategoryId,
                    t.MetadataJson,
                    t.CreatedAt,
                    t.UpdatedAt
                })
                .ToListAsync();

            var items = new List<TemplateSummaryDto>(rows.Count);
            foreach (var row in rows)
            {
                var meta = DeserializeSafe<DocumentMetadataDto>(row.MetadataJson);
                items.Add(new TemplateSummaryDto
                {
                    Id = row.Id,
                    Name = row.Name,
                    Description = row.Description,
                    CategoryId = row.CategoryId,
                    Author = meta?.Author ?? "System",
                    CreatedAt = row.CreatedAt,
                    UpdatedAt = row.UpdatedAt
                });
            }

            return new PagedResult<TemplateSummaryDto>
            {
                Items = items,
                TotalCount = totalCount,
                Page = appliedPage,
                PageSize = appliedPageSize
            };
        }

        public async Task<ServiceResult<TemplateDto>> GetByIdAsync(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return ServiceResult<TemplateDto>.BadRequest("Template ID cannot be empty.");
            }

            if (!ValidationRules.IsValidSafeId(id))
            {
                return ServiceResult<TemplateDto>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            var entity = await _db.Templates.AsNoTracking().FirstOrDefaultAsync(t => t.Id == id);
            if (entity == null)
            {
                return ServiceResult<TemplateDto>.NotFound($"Template '{id}' not found.");
            }

            return ServiceResult<TemplateDto>.Ok(MapToDto(entity));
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

            var bytes = OpenXmlDocumentExporter.ExportTemplateToBytes(found.Value);
            var safeFileName = $"{JsonFileStorageService.SanitizeFileName(found.Value.Id)}.docx";
            return ServiceResult<ExportedFileResult>.Ok(new ExportedFileResult
            {
                Bytes = bytes,
                ContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                FileName = safeFileName
            });
        }

        public async Task<ServiceResult<ExportedFileResult>> BatchGenerateZipAsync(
            string templateId,
            BatchGenerateRequest? request,
            UserEntity? authUser = null)
        {
            if (string.IsNullOrWhiteSpace(templateId))
            {
                return ServiceResult<ExportedFileResult>.BadRequest("Template ID cannot be empty.");
            }

            if (!ValidationRules.IsValidSafeId(templateId))
            {
                return ServiceResult<ExportedFileResult>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            if (request == null || request.Rows == null || request.Rows.Count == 0)
            {
                return ServiceResult<ExportedFileResult>.BadRequest("Batch generation requires a non-empty 'rows' array.");
            }

            if (request.Rows.Count > BatchGenerateRequest.MaxBatchRows)
            {
                return ServiceResult<ExportedFileResult>.BadRequest(
                    $"Batch generation supports at most {BatchGenerateRequest.MaxBatchRows} rows per request (received {request.Rows.Count}).");
            }

            var entity = await _db.Templates.AsNoTracking().FirstOrDefaultAsync(t => t.Id == templateId);
            if (entity == null)
            {
                return ServiceResult<ExportedFileResult>.NotFound($"Template '{templateId}' not found.");
            }

            var usedFileNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var docsToMirror = new List<DocumentDto>();
            var usedDocIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (request.RegisterDocuments)
            {
                var existingIds = await _db.Documents.AsNoTracking().Select(d => d.Id).ToListAsync();
                foreach (var existingId in existingIds)
                {
                    usedDocIds.Add(existingId);
                }
            }

            var author = authUser != null
                ? (!string.IsNullOrWhiteSpace(authUser.FullName) ? authUser.FullName : authUser.Username)
                : "BatchGenerator";
            var now = DateTime.UtcNow;

            byte[] zipBytes;
            using (var zipMs = new MemoryStream())
            {
                using (var archive = new ZipArchive(zipMs, ZipArchiveMode.Create, leaveOpen: true))
                {
                    for (int i = 0; i < request.Rows.Count; i++)
                    {
                        int rowIndex = i + 1;
                        var rawRow = request.Rows[i] ?? new Dictionary<string, string>();
                        var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                        foreach (var kv in rawRow)
                        {
                            if (string.IsNullOrWhiteSpace(kv.Key)) continue;
                            values[kv.Key.Trim()] = kv.Value ?? string.Empty;
                        }

                        var cloned = MapToDto(entity);
                        ApplyMailMergeValues(cloned, values);

                        var docxBytes = OpenXmlDocumentExporter.ExportTemplateToBytes(cloned);
                        var entryName = BuildUniqueDocxFileName(request.FileNameTemplate, templateId, rowIndex, values, usedFileNames);

                        var entry = archive.CreateEntry(entryName, CompressionLevel.Optimal);
                        using (var es = entry.Open())
                        {
                            es.Write(docxBytes, 0, docxBytes.Length);
                        }

                        if (request.RegisterDocuments)
                        {
                            var docDto = BuildRegisteredDocumentDto(cloned, entity.Id, entity.Name, rowIndex, values, author, now, usedDocIds);
                            var contentJson = JsonSerializer.Serialize(docDto.Content, JsonOptions);
                            var settingsJson = JsonSerializer.Serialize(docDto.Settings, JsonOptions);
                            var metadataJson = JsonSerializer.Serialize(docDto.Metadata, JsonOptions);

                            _db.Documents.Add(new DocumentEntity
                            {
                                Id = docDto.Id,
                                Title = docDto.Title,
                                MetadataJson = metadataJson,
                                ContentJson = contentJson,
                                SettingsJson = settingsJson,
                                SearchText = SearchTextBuilder.BuildForDocument(docDto.Id, docDto.Title, docDto.Metadata, docDto.Content, docDto.Settings),
                                ConcurrencyStamp = Guid.NewGuid(),
                                CreatedAt = now
                            });

                            _db.Metadata.Add(new MetadataEntity
                            {
                                DocumentId = docDto.Id,
                                Author = author,
                                CreatedAt = now,
                                Version = 1,
                                Description = docDto.Metadata.Description
                            });

                            _db.DocumentVersions.Add(new DocumentVersionEntity
                            {
                                DocumentId = docDto.Id,
                                VersionNumber = 1,
                                Title = docDto.Title,
                                ContentJson = contentJson,
                                SettingsJson = settingsJson,
                                MetadataJson = metadataJson,
                                Author = author,
                                ChangeNotes = docDto.Metadata.Description ?? $"Пакетная генерация из шаблона {entity.Id}",
                                CreatedAt = now
                            });

                            docsToMirror.Add(docDto);
                        }
                    }
                }

                zipBytes = zipMs.ToArray();
            }

            if (request.RegisterDocuments && docsToMirror.Count > 0)
            {
                await _db.SaveChangesAsync();
                foreach (var docDto in docsToMirror)
                {
                    await _jsonStorage.SaveDocumentJsonAsync(docDto);
                }
            }

            var safeZipName = $"{JsonFileStorageService.SanitizeFileName(entity.Id)}-batch.zip";
            return ServiceResult<ExportedFileResult>.Ok(new ExportedFileResult
            {
                Bytes = zipBytes,
                ContentType = "application/zip",
                FileName = safeZipName
            });
        }

        public async Task<ServiceResult<TemplateDto>> CreateAsync(TemplateDto? dto)
        {
            if (dto == null)
            {
                return ServiceResult<TemplateDto>.BadRequest("Template payload cannot be null.");
            }

            if (string.IsNullOrWhiteSpace(dto.Id))
            {
                dto.Id = $"tpl-{Guid.NewGuid().ToString("N").Substring(0, 8)}";
            }
            else if (!ValidationRules.IsValidSafeId(dto.Id))
            {
                return ServiceResult<TemplateDto>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            if (string.IsNullOrWhiteSpace(dto.Name))
            {
                return ServiceResult<TemplateDto>.BadRequest("Template Name is required.");
            }

            if (dto.Name.Length > ValidationRules.MaxTitleOrNameLength)
            {
                return ServiceResult<TemplateDto>.BadRequest($"Template Name must not exceed {ValidationRules.MaxTitleOrNameLength} characters.");
            }

            if (dto.Description != null && dto.Description.Length > ValidationRules.MaxDescriptionLength)
            {
                return ServiceResult<TemplateDto>.BadRequest($"Template Description must not exceed {ValidationRules.MaxDescriptionLength} characters.");
            }

            if (await _db.Templates.AnyAsync(t => t.Id == dto.Id))
            {
                return ServiceResult<TemplateDto>.Conflict($"Template with ID '{dto.Id}' already exists.");
            }

            if (dto.CategoryId.HasValue && !await _db.TemplateCategories.AnyAsync(c => c.Id == dto.CategoryId.Value))
            {
                return ServiceResult<TemplateDto>.BadRequest($"Template category #{dto.CategoryId.Value} does not exist.");
            }

            var entity = new TemplateEntity
            {
                Id = dto.Id,
                Name = dto.Name,
                Description = dto.Description,
                CategoryId = dto.CategoryId,
                DocumentStructureJson = JsonSerializer.Serialize(dto.Content, JsonOptions),
                SettingsJson = JsonSerializer.Serialize(dto.Settings, JsonOptions),
                MetadataJson = JsonSerializer.Serialize(dto.Metadata, JsonOptions),
                SearchText = SearchTextBuilder.BuildForTemplate(dto.Id, dto.Name, dto.Description, dto.Metadata, dto.Content, dto.Settings),
                ConcurrencyStamp = Guid.NewGuid(),
                CreatedAt = DateTime.UtcNow
            };

            _db.Templates.Add(entity);
            try
            {
                await _db.SaveChangesAsync();
            }
            catch (DbUpdateException)
            {
                return ServiceResult<TemplateDto>.Conflict($"Template with ID '{dto.Id}' already exists.");
            }

            var createdDto = MapToDto(entity);
            await _jsonStorage.SaveTemplateJsonAsync(createdDto);
            return ServiceResult<TemplateDto>.Created(createdDto);
        }

        public async Task<ServiceResult<TemplateDto>> ImportFromWordStreamAsync(
            Stream? fileStream,
            string? originalFileName,
            long fileLength,
            string? id = null,
            string? name = null,
            string? description = null,
            int? categoryId = null)
        {
            if (fileStream == null || fileLength == 0 || string.IsNullOrWhiteSpace(originalFileName))
            {
                return ServiceResult<TemplateDto>.BadRequest("A non-empty .docx or .dotx file is required.");
            }

            if (fileLength > MaxTemplateFileBytes)
            {
                return ServiceResult<TemplateDto>.PayloadTooLarge(
                    $"Template file '{originalFileName}' exceeds maximum allowed limit of 100 MB.");
            }

            var safeName = Path.GetFileName(originalFileName);
            var ext = Path.GetExtension(safeName);
            if (!string.Equals(ext, ".docx", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(ext, ".dotx", StringComparison.OrdinalIgnoreCase))
            {
                return ServiceResult<TemplateDto>.BadRequest("Only .docx and .dotx Word template files are supported.");
            }

            if (!string.IsNullOrWhiteSpace(id) && !ValidationRules.IsValidSafeId(id.Trim()))
            {
                return ServiceResult<TemplateDto>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            if (!string.IsNullOrEmpty(name) && name.Trim().Length > ValidationRules.MaxTitleOrNameLength)
            {
                return ServiceResult<TemplateDto>.BadRequest($"Template Name must not exceed {ValidationRules.MaxTitleOrNameLength} characters.");
            }

            if (!string.IsNullOrEmpty(description) && description.Trim().Length > ValidationRules.MaxDescriptionLength)
            {
                return ServiceResult<TemplateDto>.BadRequest($"Template Description must not exceed {ValidationRules.MaxDescriptionLength} characters.");
            }

            if (categoryId.HasValue && !await _db.TemplateCategories.AnyAsync(c => c.Id == categoryId.Value))
            {
                return ServiceResult<TemplateDto>.BadRequest($"Template category #{categoryId.Value} does not exist.");
            }

            DocumentDto extracted;
            try
            {
                using var ms = new MemoryStream();
                await fileStream.CopyToAsync(ms);
                ms.Position = 0;
                extracted = OpenXmlTemplateExtractor.ExtractDocumentFromStream(ms, safeName, id, name);
            }
            catch (Exception ex)
            {
                return ServiceResult<TemplateDto>.BadRequest($"Failed to parse Word template '{safeName}': {ex.Message}");
            }

            var templateId = string.IsNullOrWhiteSpace(id)
                ? $"tpl-{Guid.NewGuid().ToString("N").Substring(0, 8)}"
                : id.Trim();

            if (await _db.Templates.AnyAsync(t => t.Id == templateId))
            {
                return ServiceResult<TemplateDto>.Conflict($"Template with ID '{templateId}' already exists.");
            }

            var templateName = !string.IsNullOrWhiteSpace(name) ? name.Trim() : extracted.Title;
            var templateDescription = !string.IsNullOrWhiteSpace(description) ? description.Trim() : extracted.Metadata.Description;

            var entity = new TemplateEntity
            {
                Id = templateId,
                Name = templateName,
                Description = templateDescription,
                CategoryId = categoryId,
                DocumentStructureJson = JsonSerializer.Serialize(extracted.Content, JsonOptions),
                SettingsJson = JsonSerializer.Serialize(extracted.Settings, JsonOptions),
                MetadataJson = JsonSerializer.Serialize(extracted.Metadata, JsonOptions),
                SearchText = SearchTextBuilder.BuildForTemplate(templateId, templateName, templateDescription, extracted.Metadata, extracted.Content, extracted.Settings),
                ConcurrencyStamp = Guid.NewGuid(),
                CreatedAt = DateTime.UtcNow
            };

            _db.Templates.Add(entity);
            try
            {
                await _db.SaveChangesAsync();
            }
            catch (DbUpdateException)
            {
                return ServiceResult<TemplateDto>.Conflict($"Template with ID '{templateId}' already exists.");
            }

            var importedDto = MapToDto(entity);
            await _jsonStorage.SaveTemplateJsonAsync(importedDto);
            return ServiceResult<TemplateDto>.Created(importedDto);
        }

        public async Task<ServiceResult<TemplateDto>> UpdateAsync(string id, TemplateDto? dto)
        {
            if (string.IsNullOrWhiteSpace(id) || dto == null)
            {
                return ServiceResult<TemplateDto>.BadRequest("Invalid template update parameters.");
            }

            if (!ValidationRules.IsValidSafeId(id))
            {
                return ServiceResult<TemplateDto>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            if (!string.IsNullOrEmpty(dto.Name) && dto.Name.Length > ValidationRules.MaxTitleOrNameLength)
            {
                return ServiceResult<TemplateDto>.BadRequest($"Template Name must not exceed {ValidationRules.MaxTitleOrNameLength} characters.");
            }

            if (dto.Description != null && dto.Description.Length > ValidationRules.MaxDescriptionLength)
            {
                return ServiceResult<TemplateDto>.BadRequest($"Template Description must not exceed {ValidationRules.MaxDescriptionLength} characters.");
            }

            var entity = await _db.Templates.FirstOrDefaultAsync(t => t.Id == id);
            if (entity == null)
            {
                return ServiceResult<TemplateDto>.NotFound($"Template '{id}' not found.");
            }

            if (dto.CategoryId.HasValue)
            {
                if (!await _db.TemplateCategories.AnyAsync(c => c.Id == dto.CategoryId.Value))
                {
                    return ServiceResult<TemplateDto>.BadRequest($"Template category #{dto.CategoryId.Value} does not exist.");
                }
                entity.CategoryId = dto.CategoryId;
            }
            else
            {
                entity.CategoryId = null;
            }

            entity.Name = string.IsNullOrWhiteSpace(dto.Name) ? entity.Name : dto.Name;
            entity.Description = dto.Description ?? entity.Description;
            if (dto.Content != null)
            {
                entity.DocumentStructureJson = JsonSerializer.Serialize(dto.Content, JsonOptions);
            }
            if (dto.Settings != null)
            {
                entity.SettingsJson = JsonSerializer.Serialize(dto.Settings, JsonOptions);
            }
            if (dto.Metadata != null)
            {
                entity.MetadataJson = JsonSerializer.Serialize(dto.Metadata, JsonOptions);
            }

            var effectiveContent = dto.Content ?? DeserializeSafe<DocumentContentDto>(entity.DocumentStructureJson);
            var effectiveSettings = dto.Settings ?? DeserializeSafe<DocumentSettingsDto>(entity.SettingsJson);
            var effectiveMeta = dto.Metadata ?? DeserializeSafe<DocumentMetadataDto>(entity.MetadataJson);
            entity.SearchText = SearchTextBuilder.BuildForTemplate(entity.Id, entity.Name, entity.Description, effectiveMeta, effectiveContent, effectiveSettings);
            entity.ConcurrencyStamp = Guid.NewGuid();
            entity.UpdatedAt = DateTime.UtcNow;

            try
            {
                await _db.SaveChangesAsync();
            }
            catch (DbUpdateConcurrencyException)
            {
                return ServiceResult<TemplateDto>.Conflict("Template was modified concurrently by another request. Reload and retry.");
            }
            catch (DbUpdateException)
            {
                return ServiceResult<TemplateDto>.Conflict("Template update conflicted with a concurrent write. Please retry.");
            }

            var updatedDto = MapToDto(entity);
            await _jsonStorage.SaveTemplateJsonAsync(updatedDto);
            return ServiceResult<TemplateDto>.Ok(updatedDto);
        }

        public async Task<ServiceResult<TemplateDto>> UpdateCategoryAsync(string id, int? categoryId)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return ServiceResult<TemplateDto>.BadRequest("Template ID cannot be empty.");
            }

            if (!ValidationRules.IsValidSafeId(id))
            {
                return ServiceResult<TemplateDto>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            var entity = await _db.Templates.FirstOrDefaultAsync(t => t.Id == id);
            if (entity == null)
            {
                return ServiceResult<TemplateDto>.NotFound($"Template '{id}' not found.");
            }

            if (categoryId.HasValue && !await _db.TemplateCategories.AnyAsync(c => c.Id == categoryId.Value))
            {
                return ServiceResult<TemplateDto>.BadRequest($"Template category #{categoryId.Value} does not exist.");
            }

            entity.CategoryId = categoryId;
            entity.ConcurrencyStamp = Guid.NewGuid();
            entity.UpdatedAt = DateTime.UtcNow;

            try
            {
                await _db.SaveChangesAsync();
            }
            catch (DbUpdateConcurrencyException)
            {
                return ServiceResult<TemplateDto>.Conflict("Template was modified concurrently. Please retry.");
            }

            var updatedDto = MapToDto(entity);
            await _jsonStorage.SaveTemplateJsonAsync(updatedDto);
            return ServiceResult<TemplateDto>.Ok(updatedDto);
        }

        public async Task<ServiceResult<bool>> DeleteAsync(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return ServiceResult<bool>.BadRequest("Template ID cannot be empty.");
            }

            if (!ValidationRules.IsValidSafeId(id))
            {
                return ServiceResult<bool>.BadRequest(ValidationRules.SafeIdErrorMessage);
            }

            var exists = await _db.Templates.AsNoTracking().AnyAsync(t => t.Id == id);
            if (!exists)
            {
                return ServiceResult<bool>.NotFound($"Template '{id}' not found.");
            }

            if (_db.Database.IsRelational())
            {
                await using var transaction = await _db.Database.BeginTransactionAsync();
                await _db.DocumentComments.Where(c => c.DocumentId == id).ExecuteDeleteAsync();
                var deletedRows = await _db.Templates.Where(t => t.Id == id).ExecuteDeleteAsync();
                await transaction.CommitAsync();

                if (deletedRows == 0)
                {
                    return ServiceResult<bool>.NotFound($"Template '{id}' not found.");
                }
            }
            else
            {
                var entity = await _db.Templates.FirstOrDefaultAsync(t => t.Id == id);
                if (entity == null)
                {
                    return ServiceResult<bool>.NotFound($"Template '{id}' not found.");
                }

                var comments = await _db.DocumentComments.Where(c => c.DocumentId == id).ToListAsync();
                _db.DocumentComments.RemoveRange(comments);
                _db.Templates.Remove(entity);
                await _db.SaveChangesAsync();
            }

            _jsonStorage.DeleteTemplateJson(id);

            return ServiceResult<bool>.NoContent();
        }

        private static T? DeserializeSafe<T>(string? json) where T : class
        {
            if (string.IsNullOrWhiteSpace(json)) return null;
            try
            {
                return JsonSerializer.Deserialize<T>(json, JsonOptions);
            }
            catch
            {
                return null;
            }
        }

        private static TemplateDto MapToDto(TemplateEntity entity)
        {
            return new TemplateDto
            {
                Id = entity.Id,
                Name = entity.Name,
                Description = entity.Description,
                CategoryId = entity.CategoryId,
                Content = JsonSerializer.Deserialize<DocumentContentDto>(entity.DocumentStructureJson, JsonOptions) ?? new DocumentContentDto(),
                Settings = JsonSerializer.Deserialize<DocumentSettingsDto>(entity.SettingsJson, JsonOptions) ?? new DocumentSettingsDto(),
                Metadata = JsonSerializer.Deserialize<DocumentMetadataDto>(entity.MetadataJson, JsonOptions) ?? new DocumentMetadataDto(),
                CreatedAt = entity.CreatedAt,
                UpdatedAt = entity.UpdatedAt
            };
        }

        private static readonly Regex FileNameTokenRegex = new(@"\{([^{}]+)\}", RegexOptions.Compiled);

        private static void ApplyMailMergeValues(TemplateDto template, Dictionary<string, string> values)
        {
            if (values.Count == 0)
            {
                return;
            }

            if (template.Content != null)
            {
                if (template.Content.Blocks != null && template.Content.Blocks.Count > 0)
                {
                    ApplyToBlocks(template.Content.Blocks, values);
                    SyncFlatCollectionsFromBlocks(template.Content);
                }
                else
                {
                    if (template.Content.Paragraphs != null)
                    {
                        foreach (var para in template.Content.Paragraphs)
                        {
                            ApplyToParagraph(para, null, values);
                        }
                    }

                    if (template.Content.Tables != null)
                    {
                        foreach (var table in template.Content.Tables)
                        {
                            ApplyToTable(table, values);
                        }
                    }
                }
            }

            ApplyToHeadersFooters(template.Settings?.HeadersFooters, values);
        }

        private static void ApplyToBlocks(List<DocumentBlockDto>? blocks, Dictionary<string, string> values)
        {
            if (blocks == null || blocks.Count == 0) return;

            foreach (var block in blocks)
            {
                if (block == null) continue;

                if (block.Paragraph != null)
                {
                    ApplyToParagraph(block.Paragraph, null, values);
                }

                if (block.Table != null)
                {
                    ApplyToTable(block.Table, values);
                }

                if (block.SectionBreak?.HeadersFooters != null)
                {
                    ApplyToHeadersFooters(block.SectionBreak.HeadersFooters, values);
                }
            }
        }

        private static void ApplyToHeadersFooters(HeadersFootersDto? hf, Dictionary<string, string> values)
        {
            if (hf == null) return;
            ApplyToBlocks(hf.Header?.Blocks, values);
            ApplyToBlocks(hf.FirstPageHeader?.Blocks, values);
            ApplyToBlocks(hf.Footer?.Blocks, values);
            ApplyToBlocks(hf.FirstPageFooter?.Blocks, values);
        }

        private static void ApplyToTable(TableDto? table, Dictionary<string, string> values)
        {
            if (table?.StructuredRows == null || table.StructuredRows.Count == 0)
            {
                return;
            }

            foreach (var row in table.StructuredRows)
            {
                if (row?.Cells == null) continue;
                foreach (var cell in row.Cells)
                {
                    if (cell == null) continue;

                    if (cell.Paragraphs == null || cell.Paragraphs.Count == 0)
                    {
                        if (TryMatchContentControl(cell.ContentControl, values, out var cellVal))
                        {
                            cell.Paragraphs ??= new List<ParagraphDto>();
                            cell.Paragraphs.Add(new ParagraphDto { Style = "Normal", Text = cellVal });
                        }
                        continue;
                    }

                    bool anyParagraphOwnCc = cell.Paragraphs.Any(p => p?.ContentControl != null);
                    if (anyParagraphOwnCc)
                    {
                        foreach (var p in cell.Paragraphs)
                        {
                            if (p != null)
                            {
                                ApplyToParagraph(p, cell.ContentControl, values);
                            }
                        }
                    }
                    else if (TryMatchContentControl(cell.ContentControl, values, out var inheritedVal))
                    {
                        var firstPara = cell.Paragraphs.FirstOrDefault(p => p != null);
                        if (firstPara != null)
                        {
                            UpdateParagraphTextLossless(firstPara, inheritedVal);
                        }
                    }
                }
            }

            SyncTablePlainRows(table);
        }

        private static void ApplyToParagraph(ParagraphDto? para, ContentControlDto? inheritedCc, Dictionary<string, string> values)
        {
            if (para == null) return;

            if (TryMatchContentControl(para.ContentControl, values, out var matchedVal) ||
                TryMatchContentControl(inheritedCc, values, out matchedVal))
            {
                UpdateParagraphTextLossless(para, matchedVal);
            }
        }

        private static bool TryMatchContentControl(ContentControlDto? cc, Dictionary<string, string> values, out string matchedValue)
        {
            matchedValue = string.Empty;
            if (cc == null) return false;

            if (!string.IsNullOrWhiteSpace(cc.Alias) && values.TryGetValue(cc.Alias.Trim(), out var aliasVal))
            {
                matchedValue = aliasVal;
                return true;
            }

            if (!string.IsNullOrWhiteSpace(cc.Tag) && values.TryGetValue(cc.Tag.Trim(), out var tagVal))
            {
                matchedValue = tagVal;
                return true;
            }

            return false;
        }

        private static void UpdateParagraphTextLossless(ParagraphDto para, string newText)
        {
            para.Text = newText;

            bool hasImages = para.Runs != null && para.Runs.Any(r => r.Image != null && !string.IsNullOrWhiteSpace(r.Image.Base64Data));
            bool hasFields = para.Runs != null && para.Runs.Any(r => !string.IsNullOrWhiteSpace(r.FieldCode));
            bool hasMath = para.Runs != null && para.Runs.Any(r => !string.IsNullOrWhiteSpace(r.MathLatex));

            para.IsEmpty = (string.IsNullOrWhiteSpace(newText) && !hasImages && !hasFields && !hasMath) ? true : null;

            if (para.Runs != null && para.Runs.Count > 0)
            {
                var preservedSpecial = new List<TextRunDto>();
                TextRunDto? templateRun = null;

                foreach (var run in para.Runs)
                {
                    bool isSpecial = (run.Image != null && !string.IsNullOrWhiteSpace(run.Image.Base64Data))
                                     || !string.IsNullOrWhiteSpace(run.FieldCode)
                                     || !string.IsNullOrWhiteSpace(run.MathLatex);
                    if (isSpecial)
                    {
                        preservedSpecial.Add(new TextRunDto
                        {
                            Text = !string.IsNullOrWhiteSpace(run.MathLatex) ? run.Text : string.Empty,
                            FontName = run.FontName,
                            FontSize = run.FontSize,
                            Bold = run.Bold,
                            Italic = run.Italic,
                            Underline = run.Underline,
                            AllCaps = run.AllCaps,
                            ColorHex = run.ColorHex,
                            LetterSpacingPt = run.LetterSpacingPt,
                            FieldCode = run.FieldCode,
                            MathLatex = run.MathLatex,
                            MathDisplay = run.MathDisplay,
                            Image = run.Image
                        });
                    }
                    else if (templateRun == null)
                    {
                        templateRun = run;
                    }
                }

                var nextRuns = new List<TextRunDto>(preservedSpecial);
                if (newText.Length > 0 || preservedSpecial.Count == 0)
                {
                    nextRuns.Add(new TextRunDto
                    {
                        Text = newText,
                        FontName = templateRun?.FontName,
                        FontSize = templateRun?.FontSize,
                        Bold = templateRun?.Bold,
                        Italic = templateRun?.Italic,
                        Underline = templateRun?.Underline,
                        AllCaps = templateRun?.AllCaps,
                        ColorHex = templateRun?.ColorHex,
                        LetterSpacingPt = templateRun?.LetterSpacingPt
                    });
                }

                para.Runs = nextRuns;
            }
        }

        private static void SyncTablePlainRows(TableDto table)
        {
            if (table.StructuredRows == null || table.StructuredRows.Count == 0) return;

            table.Rows = table.StructuredRows
                .Select(row => (row.Cells ?? new List<TableCellDto>())
                    .Select(cell => string.Join("\n",
                        (cell.Paragraphs ?? new List<ParagraphDto>())
                            .Select(p => p?.Text ?? string.Empty)
                            .Where(t => !string.IsNullOrWhiteSpace(t))))
                    .ToList())
                .ToList();
        }

        private static void SyncFlatCollectionsFromBlocks(DocumentContentDto content)
        {
            if (content.Blocks == null || content.Blocks.Count == 0) return;

            var flatParas = new List<ParagraphDto>();
            var flatTables = new List<TableDto>();

            foreach (var blk in content.Blocks)
            {
                var type = (blk?.Type ?? "paragraph").ToLowerInvariant();
                if (type == "paragraph" && blk!.Paragraph != null)
                {
                    if (blk.Paragraph.IsEmpty != true || blk.Paragraph.ContentControl != null)
                    {
                        flatParas.Add(blk.Paragraph);
                    }
                }
                else if (type == "table" && blk!.Table != null)
                {
                    flatTables.Add(blk.Table);
                }
            }

            content.Paragraphs = flatParas;
            content.Tables = flatTables;
        }

        private static string BuildUniqueDocxFileName(
            string? fileNameTemplate,
            string templateId,
            int rowIndex,
            Dictionary<string, string> values,
            HashSet<string> usedNames)
        {
            var pattern = string.IsNullOrWhiteSpace(fileNameTemplate)
                ? "{index}_{id}.docx"
                : fileNameTemplate.Trim();

            var expanded = FileNameTokenRegex.Replace(pattern, m =>
            {
                var token = m.Groups[1].Value.Trim();
                if (string.Equals(token, "index", StringComparison.OrdinalIgnoreCase))
                {
                    return rowIndex.ToString();
                }

                if (string.Equals(token, "templateId", StringComparison.OrdinalIgnoreCase))
                {
                    return templateId;
                }

                if (string.Equals(token, "id", StringComparison.OrdinalIgnoreCase))
                {
                    if (values.TryGetValue("id", out var rowId) && !string.IsNullOrWhiteSpace(rowId))
                    {
                        return rowId;
                    }
                    return templateId;
                }

                return values.TryGetValue(token, out var val) ? val : string.Empty;
            });

            if (expanded.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
            {
                expanded = expanded.Substring(0, expanded.Length - 5);
            }

            var invalidChars = Path.GetInvalidFileNameChars();
            var sb = new System.Text.StringBuilder(expanded.Length);
            bool prevUnderscore = false;
            foreach (var ch in expanded)
            {
                if (ch == '/' || ch == '\\' || ch == ':' || Array.IndexOf(invalidChars, ch) >= 0)
                {
                    if (!prevUnderscore)
                    {
                        sb.Append('_');
                        prevUnderscore = true;
                    }
                    continue;
                }

                if (char.IsWhiteSpace(ch))
                {
                    if (!prevUnderscore)
                    {
                        sb.Append('_');
                        prevUnderscore = true;
                    }
                    continue;
                }

                sb.Append(ch);
                prevUnderscore = ch == '_';
            }

            var safeBase = sb.ToString().Trim('.', '_', ' ');
            while (safeBase.Contains(".."))
            {
                safeBase = safeBase.Replace("..", "_");
            }

            if (string.IsNullOrWhiteSpace(safeBase))
            {
                safeBase = $"{JsonFileStorageService.SanitizeFileName(templateId)}_{rowIndex}";
            }

            if (safeBase.Length > 100)
            {
                safeBase = safeBase.Substring(0, 100).TrimEnd('.', '_');
            }

            var candidate = $"{safeBase}.docx";
            int suffix = 2;
            while (!usedNames.Add(candidate))
            {
                candidate = $"{safeBase}_{suffix}.docx";
                suffix++;
            }

            return candidate;
        }

        private static DocumentDto BuildRegisteredDocumentDto(
            TemplateDto cloned,
            string templateId,
            string templateName,
            int rowIndex,
            Dictionary<string, string> values,
            string author,
            DateTime now,
            HashSet<string> usedDocIds)
        {
            string? preferredId = null;
            if (values.TryGetValue("documentId", out var rowDocId) && ValidationRules.IsValidSafeId(rowDocId.Trim()))
            {
                preferredId = rowDocId.Trim();
            }
            else if (values.TryGetValue("id", out var rowId) && ValidationRules.IsValidSafeId(rowId.Trim()))
            {
                preferredId = rowId.Trim();
            }

            string docId;
            if (!string.IsNullOrWhiteSpace(preferredId) && usedDocIds.Add(preferredId))
            {
                docId = preferredId;
            }
            else
            {
                do
                {
                    var shortGuid = Guid.NewGuid().ToString("N").Substring(0, 8);
                    docId = $"doc-batch-{rowIndex}-{shortGuid}";
                }
                while (!usedDocIds.Add(docId));
            }

            string title = $"{templateName} #{rowIndex}";
            foreach (var key in new[] { "title", "заголовок НД", "название", "name" })
            {
                if (values.TryGetValue(key, out var candidateTitle) && !string.IsNullOrWhiteSpace(candidateTitle))
                {
                    title = candidateTitle.Trim();
                    break;
                }
            }

            if (title.Length > ValidationRules.MaxTitleOrNameLength)
            {
                title = title.Substring(0, ValidationRules.MaxTitleOrNameLength);
            }

            return new DocumentDto
            {
                Id = docId,
                Title = title,
                Metadata = new DocumentMetadataDto
                {
                    Author = author,
                    CreatedAt = now.ToString("O"),
                    Description = $"Пакетная генерация из шаблона {templateId} (строка #{rowIndex})",
                    Version = 1,
                    TemplateSource = templateId
                },
                Content = cloned.Content ?? new DocumentContentDto(),
                Settings = cloned.Settings ?? new DocumentSettingsDto()
            };
        }
    }
}
