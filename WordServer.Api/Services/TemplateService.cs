using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Encodings.Web;
using System.Text.Json;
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
            WriteIndented = true,
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
        };

        public TemplateService(AppDbContext db, JsonFileStorageService jsonStorage)
        {
            _db = db;
            _jsonStorage = jsonStorage;
        }

        public async Task<List<TemplateDto>> GetAllAsync(int? categoryId = null, string? search = null)
        {
            var query = _db.Templates.AsNoTracking().AsQueryable();
            if (categoryId.HasValue)
            {
                query = query.Where(t => t.CategoryId == categoryId.Value);
            }

            var entities = await query.OrderByDescending(t => t.CreatedAt).ToListAsync();
            var dtos = entities.Select(MapToDto).ToList();

            if (!string.IsNullOrWhiteSpace(search))
            {
                var term = search.Trim();
                dtos = dtos.Where(dto => MatchesSearch(dto, term)).ToList();
            }

            return dtos;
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
                CreatedAt = DateTime.UtcNow
            };

            _db.Templates.Add(entity);
            await _db.SaveChangesAsync();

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
                CreatedAt = DateTime.UtcNow
            };

            _db.Templates.Add(entity);
            await _db.SaveChangesAsync();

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

            entity.Name = string.IsNullOrWhiteSpace(dto.Name) ? entity.Name : dto.Name;
            entity.Description = dto.Description ?? entity.Description;
            if (dto.CategoryId.HasValue)
            {
                if (!await _db.TemplateCategories.AnyAsync(c => c.Id == dto.CategoryId.Value))
                {
                    return ServiceResult<TemplateDto>.BadRequest($"Template category #{dto.CategoryId.Value} does not exist.");
                }
                entity.CategoryId = dto.CategoryId;
            }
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
            entity.UpdatedAt = DateTime.UtcNow;

            await _db.SaveChangesAsync();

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
            entity.UpdatedAt = DateTime.UtcNow;
            await _db.SaveChangesAsync();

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

            var entity = await _db.Templates.FirstOrDefaultAsync(t => t.Id == id);
            if (entity == null)
            {
                return ServiceResult<bool>.NotFound($"Template '{id}' not found.");
            }

            var comments = await _db.DocumentComments.Where(c => c.DocumentId == id).ToListAsync();
            _db.DocumentComments.RemoveRange(comments);
            _db.Templates.Remove(entity);
            await _db.SaveChangesAsync();
            _jsonStorage.DeleteTemplateJson(id);

            return ServiceResult<bool>.NoContent();
        }

        private static bool MatchesSearch(TemplateDto dto, string term)
        {
            if (ContainsIgnoreCase(dto.Id, term) ||
                ContainsIgnoreCase(dto.Name, term) ||
                ContainsIgnoreCase(dto.Description, term))
            {
                return true;
            }

            var serialized = JsonSerializer.Serialize(dto, JsonOptions);
            return ContainsIgnoreCase(serialized, term);
        }

        private static bool ContainsIgnoreCase(string? source, string term) =>
            !string.IsNullOrEmpty(source) &&
            source.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0;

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
    }
}
