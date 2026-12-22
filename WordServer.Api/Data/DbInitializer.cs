using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.EntityFrameworkCore;
using WordClient.Core.Models;
using WordClient.Core.Operations;
using WordServer.Api.Data.Entities;
using WordServer.Api.Services;

namespace WordServer.Api.Data
{
    public static class DbInitializer
    {
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = false,
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
        };

        public static async Task InitializeAsync(AppDbContext context, JsonFileStorageService? jsonStorage = null)
        {
            // Ensure schema is created (for both migrations or direct ensure created)
            if (context.Database.IsRelational())
            {
                await context.Database.EnsureCreatedAsync();
                await EnsureUserSecurityColumnsAsync(context);
                await EnsureSchemaUpgradeColumnsAsync(context);
            }

            DocumentEntity? seededDoc001 = null;

            // Seed sample document doc-001 if not present
            if (!await context.Documents.AnyAsync(d => d.Id == "doc-001"))
            {
                var doc001 = new DocumentDto
                {
                    Id = "doc-001",
                    Title = "Report",
                    Metadata = new DocumentMetadataDto
                    {
                        Author = "Ivan",
                        CreatedAt = "2026-10-07T10:00:00Z",
                        Description = "Official quarterly report",
                        Version = 1
                    },
                    Content = new DocumentContentDto
                    {
                        Paragraphs = new List<ParagraphDto>
                        {
                            new ParagraphDto { Style = "Heading1", Text = "Heading" },
                            new ParagraphDto { Style = "Normal", Text = "First paragraph" },
                            new ParagraphDto { Style = "Normal", Text = "Second paragraph" }
                        },
                        Tables = new List<TableDto>
                        {
                            new TableDto
                            {
                                Name = "Table1",
                                Rows = new List<List<string>>
                                {
                                    new List<string> { "Column1", "Column2" },
                                    new List<string> { "Value1", "Value2" }
                                }
                            }
                        }
                    },
                    Settings = new DocumentSettingsDto
                    {
                        Font = "Times New Roman",
                        FontSize = 12
                    }
                };

                var entity = new DocumentEntity
                {
                    Id = doc001.Id,
                    Title = doc001.Title,
                    MetadataJson = JsonSerializer.Serialize(doc001.Metadata, JsonOptions),
                    ContentJson = JsonSerializer.Serialize(doc001.Content, JsonOptions),
                    SettingsJson = JsonSerializer.Serialize(doc001.Settings, JsonOptions),
                    SearchText = SearchTextBuilder.BuildForDocument(doc001.Id, doc001.Title, doc001.Metadata, doc001.Content, doc001.Settings),
                    ConcurrencyStamp = Guid.NewGuid(),
                    CreatedAt = DateTime.UtcNow
                };

                seededDoc001 = entity;
                context.Documents.Add(entity);

                // Add to Metadata table
                context.Metadata.Add(new MetadataEntity
                {
                    DocumentId = doc001.Id,
                    Author = doc001.Metadata.Author,
                    CreatedAt = DateTime.UtcNow,
                    Version = doc001.Metadata.Version ?? 1,
                    Description = doc001.Metadata.Description
                });
            }

            // Seed Template Categories before Templates so we can assign default CategoryId
            if (!await context.TemplateCategories.AnyAsync())
            {
                context.TemplateCategories.AddRange(
                    new TemplateCategoryEntity { Name = "Отчеты (Reports)", Description = "Корпоративные и квартальные отчеты", CreatedAt = DateTime.UtcNow },
                    new TemplateCategoryEntity { Name = "Договоры (Contracts)", Description = "Договоры подряда и соглашения", CreatedAt = DateTime.UtcNow },
                    new TemplateCategoryEntity { Name = "Служебные записки (Memos)", Description = "Внутренний документооборот", CreatedAt = DateTime.UtcNow },
                    new TemplateCategoryEntity { Name = "Стандарты ГОСТ (GOST)", Description = "Типовые шаблоны нормативной документации по ГОСТ", CreatedAt = DateTime.UtcNow }
                );
                await context.SaveChangesAsync();
            }
            else if (!await context.TemplateCategories.AnyAsync(c => c.Name.Contains("GOST")))
            {
                context.TemplateCategories.Add(new TemplateCategoryEntity
                {
                    Name = "Стандарты ГОСТ (GOST)",
                    Description = "Типовые шаблоны нормативной документации по ГОСТ",
                    CreatedAt = DateTime.UtcNow
                });
                await context.SaveChangesAsync();
            }

            var reportsCategoryId = await context.TemplateCategories
                .Where(c => c.Name.Contains("Reports"))
                .Select(c => (int?)c.Id)
                .FirstOrDefaultAsync();

            var gostCategoryId = await context.TemplateCategories
                .Where(c => c.Name.Contains("GOST"))
                .Select(c => (int?)c.Id)
                .FirstOrDefaultAsync();

            // Seed sample template tpl-001 if not present
            if (!await context.Templates.AnyAsync(t => t.Id == "tpl-001"))
            {
                var templateContent = new DocumentContentDto
                {
                    Paragraphs = new List<ParagraphDto>
                    {
                        new ParagraphDto { Style = "Heading1", Text = "Project Status Template" },
                        new ParagraphDto { Style = "Normal", Text = "Fill in the project details below:" }
                    },
                    Tables = new List<TableDto>
                    {
                        new TableDto
                        {
                            Name = "DeliverablesTable",
                            Rows = new List<List<string>>
                            {
                                new List<string> { "Deliverable", "Owner", "Status" },
                                new List<string> { "API Integration", "Intern", "Completed" },
                                new List<string> { "Word Interop Client", "Intern", "In Progress" }
                            }
                        }
                    }
                };

                var templateSettings = new DocumentSettingsDto
                {
                    Font = "Times New Roman",
                    FontSize = 12
                };

                var templateMetadata = new DocumentMetadataDto
                {
                    Author = "System",
                    CreatedAt = "2026-10-07T10:00:00Z",
                    Description = "Default corporate status template",
                    Version = 1
                };

                context.Templates.Add(new TemplateEntity
                {
                    Id = "tpl-001",
                    Name = "Quarterly Status Report Template",
                    Description = "Standard corporate template with milestones and deliverables table",
                    CategoryId = reportsCategoryId,
                    DocumentStructureJson = JsonSerializer.Serialize(templateContent, JsonOptions),
                    SettingsJson = JsonSerializer.Serialize(templateSettings, JsonOptions),
                    MetadataJson = JsonSerializer.Serialize(templateMetadata, JsonOptions),
                    SearchText = SearchTextBuilder.BuildForTemplate(
                        "tpl-001",
                        "Quarterly Status Report Template",
                        "Standard corporate template with milestones and deliverables table",
                        templateMetadata,
                        templateContent,
                        templateSettings),
                    ConcurrencyStamp = Guid.NewGuid(),
                    CreatedAt = DateTime.UtcNow
                });
            }

            // Seed GOST reference template from pre-generated JSON (server stores only JSON, not .dotx files)
            if (!await context.Templates.AnyAsync(t => t.Id == "tpl-gost-stend"))
            {
                var gostJsonPath = ResolveSeedTemplatePath("tpl-gost-stend.json");
                if (gostJsonPath != null)
                {
                    try
                    {
                        var rawJson = await File.ReadAllTextAsync(gostJsonPath, Encoding.UTF8);
                        var gostTemplate = JsonSerializer.Deserialize<TemplateDto>(rawJson, JsonOptions);
                        if (gostTemplate != null)
                        {
                            var gostId = string.IsNullOrWhiteSpace(gostTemplate.Id) ? "tpl-gost-stend" : gostTemplate.Id;
                            var gostName = string.IsNullOrWhiteSpace(gostTemplate.Name) ? "Типовой шаблон ГОСТ (new_GOST_stend)" : gostTemplate.Name;
                            context.Templates.Add(new TemplateEntity
                            {
                                Id = gostId,
                                Name = gostName,
                                Description = gostTemplate.Description,
                                CategoryId = gostCategoryId ?? gostTemplate.CategoryId ?? reportsCategoryId,
                                DocumentStructureJson = JsonSerializer.Serialize(gostTemplate.Content, JsonOptions),
                                SettingsJson = JsonSerializer.Serialize(gostTemplate.Settings, JsonOptions),
                                MetadataJson = JsonSerializer.Serialize(gostTemplate.Metadata, JsonOptions),
                                SearchText = SearchTextBuilder.BuildForTemplate(
                                    gostId,
                                    gostName,
                                    gostTemplate.Description,
                                    gostTemplate.Metadata,
                                    gostTemplate.Content,
                                    gostTemplate.Settings),
                                ConcurrencyStamp = Guid.NewGuid(),
                                CreatedAt = DateTime.UtcNow
                            });
                        }
                    }
                    catch
                    {
                        // Non-fatal if seed JSON cannot be read in constrained environment
                    }
                }
            }

            // Seed default settings
            if (!await context.Settings.AnyAsync())
            {
                context.Settings.AddRange(
                    new SettingEntity { Key = "MaxFileSizeBytes", Value = "104857600", Description = "Maximum file size limit in bytes (100 MB)", UpdatedAt = DateTime.UtcNow },
                    new SettingEntity { Key = "DefaultFont", Value = "Times New Roman", Description = "Default font family for documents", UpdatedAt = DateTime.UtcNow },
                    new SettingEntity { Key = "DefaultFontSize", Value = "12", Description = "Default font size in pt", UpdatedAt = DateTime.UtcNow },
                    new SettingEntity { Key = "RequestTimeoutSeconds", Value = "30", Description = "Client request timeout in seconds", UpdatedAt = DateTime.UtcNow }
                );
            }

            // Seed initial log entry
            if (!await context.Logs.AnyAsync())
            {
                context.Logs.Add(new LogEntryEntity
                {
                    Timestamp = DateTime.UtcNow,
                    Level = "Information",
                    Message = "Database initialized and seeded with default documents, templates, and settings.",
                    Source = "DbInitializer"
                });
            }

            // Seed Users (API keys stored strictly as prefix + SHA-256 hash, never plaintext)
            if (!await context.Users.AnyAsync())
            {
                const string seededAdminApiKey = "secret-internship-api-key-2026";
                const string seededInternApiKey = "internship-key-demo";

                context.Users.AddRange(
                    new UserEntity
                    {
                        Username = "admin",
                        FullName = "Lead Architect",
                        Email = "admin@company.local",
                        ApiKey = string.Empty,
                        ApiKeyPrefix = ApiKeyHelper.GetPrefix(seededAdminApiKey),
                        ApiKeyHash = ApiKeyHelper.ComputeHash(seededAdminApiKey),
                        PasswordHash = PasswordHasher.HashPassword("admin123"),
                        Role = "Admin",
                        CreatedAt = DateTime.UtcNow,
                        IsActive = true
                    },
                    new UserEntity
                    {
                        Username = "ivan_intern",
                        FullName = "Ivan Developer",
                        Email = "ivan@internship.local",
                        ApiKey = string.Empty,
                        ApiKeyPrefix = ApiKeyHelper.GetPrefix(seededInternApiKey),
                        ApiKeyHash = ApiKeyHelper.ComputeHash(seededInternApiKey),
                        PasswordHash = PasswordHasher.HashPassword("ivan123"),
                        Role = "Intern",
                        CreatedAt = DateTime.UtcNow,
                        IsActive = true
                    }
                );
            }
            else
            {
                // Backfill password hashes and API key hashes for existing databases upgraded from older schema
                var allUsers = await context.Users.ToListAsync();
                foreach (var u in allUsers)
                {
                    if (string.IsNullOrEmpty(u.PasswordHash))
                    {
                        u.PasswordHash = u.Username switch
                        {
                            "admin" => PasswordHasher.HashPassword("admin123"),
                            "ivan_intern" => PasswordHasher.HashPassword("ivan123"),
                            _ => PasswordHasher.HashPassword(ApiKeyHelper.GenerateRandomPassword())
                        };
                    }

                    if (string.IsNullOrEmpty(u.ApiKeyHash))
                    {
                        var sourceKey = !string.IsNullOrWhiteSpace(u.ApiKey)
                            ? u.ApiKey.Trim()
                            : ApiKeyHelper.GenerateApiKey();
                        u.ApiKeyPrefix = ApiKeyHelper.GetPrefix(sourceKey);
                        u.ApiKeyHash = ApiKeyHelper.ComputeHash(sourceKey);
                    }
                    else if (string.IsNullOrEmpty(u.ApiKeyPrefix) && !string.IsNullOrWhiteSpace(u.ApiKey))
                    {
                        u.ApiKeyPrefix = ApiKeyHelper.GetPrefix(u.ApiKey.Trim());
                    }

                    // Always clear legacy plaintext ApiKey from the database
                    if (!string.IsNullOrEmpty(u.ApiKey))
                    {
                        u.ApiKey = string.Empty;
                    }
                }
            }

            // Template Categories already seeded above before Templates

            // Seed Document Version for doc-001 (and backfill legacy placeholder ContentJson / SettingsJson so restore works)
            var doc001V1 = await context.DocumentVersions.FirstOrDefaultAsync(v => v.DocumentId == "doc-001" && v.VersionNumber == 1);
            var doc001Entity = seededDoc001 ?? await context.Documents.AsNoTracking().FirstOrDefaultAsync(d => d.Id == "doc-001");
            if (doc001V1 == null)
            {
                context.DocumentVersions.Add(new DocumentVersionEntity
                {
                    DocumentId = "doc-001",
                    VersionNumber = 1,
                    Title = doc001Entity?.Title ?? "Report",
                    ContentJson = doc001Entity?.ContentJson ?? "{\"paragraphs\":[{\"style\":\"Heading1\",\"text\":\"Heading\"},{\"style\":\"Normal\",\"text\":\"First paragraph\"},{\"style\":\"Normal\",\"text\":\"Second paragraph\"}],\"tables\":[{\"name\":\"Table1\",\"rows\":[[\"Column1\",\"Column2\"],[\"Value1\",\"Value2\"]]}]}",
                    SettingsJson = doc001Entity?.SettingsJson ?? "{\"font\":\"Times New Roman\",\"fontSize\":12}",
                    MetadataJson = doc001Entity?.MetadataJson ?? "{\"author\":\"Ivan\",\"createdAt\":\"2026-10-07T10:00:00Z\",\"description\":\"Official quarterly report\",\"version\":1}",
                    Author = "Ivan",
                    ChangeNotes = "Initial generation from internship template",
                    CreatedAt = DateTime.UtcNow
                });
            }
            else if (doc001Entity != null)
            {
                if (doc001V1.ContentJson.Contains("Initial approved release", StringComparison.OrdinalIgnoreCase))
                {
                    doc001V1.Title = doc001Entity.Title;
                    doc001V1.ContentJson = doc001Entity.ContentJson;
                }
                if (string.IsNullOrWhiteSpace(doc001V1.SettingsJson) || doc001V1.SettingsJson == "{}")
                {
                    doc001V1.SettingsJson = doc001Entity.SettingsJson;
                }
                if (string.IsNullOrWhiteSpace(doc001V1.MetadataJson) || doc001V1.MetadataJson == "{}")
                {
                    doc001V1.MetadataJson = doc001Entity.MetadataJson;
                }
            }

            // Seed Document Comment for doc-001
            if (!await context.DocumentComments.AnyAsync(c => c.DocumentId == "doc-001"))
            {
                context.DocumentComments.Add(new DocumentCommentEntity
                {
                    DocumentId = "doc-001",
                    EntityType = "Document",
                    Author = "Mentor",
                    Comment = "Отличная структура отчета, все стили и таблица проверены.",
                    Resolved = true,
                    CreatedAt = DateTime.UtcNow
                });
            }

            // Seed Processing History
            if (!await context.ProcessingHistory.AnyAsync())
            {
                context.ProcessingHistory.Add(new ProcessingHistoryEntity
                {
                    DocumentId = "doc-001",
                    Operation = TextOperations.DefaultOperationName,
                    InputLength = 120,
                    ResultLength = 120,
                    ClientIp = "127.0.0.1",
                    Timestamp = DateTime.UtcNow
                });
            }

            await BackfillSearchAndConcurrencyAsync(context);
            await context.SaveChangesAsync();

            if (context.Database.IsRelational())
            {
                await EnsureUserSecurityIndexesAsync(context);
                await EnsureSchemaUpgradeIndexesAsync(context);
            }

            if (jsonStorage != null && jsonStorage.IsMirrorEnabled)
            {
                await SyncJsonFilesAsync(context, jsonStorage);
            }
        }

        private static async Task BackfillSearchAndConcurrencyAsync(AppDbContext context)
        {
            var docsToBackfill = await context.Documents
                .Where(d => d.SearchText == null || d.SearchText == "" || d.ConcurrencyStamp == Guid.Empty)
                .ToListAsync();
            foreach (var doc in docsToBackfill)
            {
                if (string.IsNullOrEmpty(doc.SearchText))
                {
                    var meta = DeserializeSafe<DocumentMetadataDto>(doc.MetadataJson);
                    var content = DeserializeSafe<DocumentContentDto>(doc.ContentJson);
                    var settings = DeserializeSafe<DocumentSettingsDto>(doc.SettingsJson);
                    doc.SearchText = SearchTextBuilder.BuildForDocument(doc.Id, doc.Title, meta, content, settings);
                }
                if (doc.ConcurrencyStamp == Guid.Empty)
                {
                    doc.ConcurrencyStamp = Guid.NewGuid();
                }
            }

            var templatesToBackfill = await context.Templates
                .Where(t => t.SearchText == null || t.SearchText == "" || t.ConcurrencyStamp == Guid.Empty)
                .ToListAsync();
            foreach (var tpl in templatesToBackfill)
            {
                if (string.IsNullOrEmpty(tpl.SearchText))
                {
                    var meta = DeserializeSafe<DocumentMetadataDto>(tpl.MetadataJson);
                    var content = DeserializeSafe<DocumentContentDto>(tpl.DocumentStructureJson);
                    var settings = DeserializeSafe<DocumentSettingsDto>(tpl.SettingsJson);
                    tpl.SearchText = SearchTextBuilder.BuildForTemplate(tpl.Id, tpl.Name, tpl.Description, meta, content, settings);
                }
                if (tpl.ConcurrencyStamp == Guid.Empty)
                {
                    tpl.ConcurrencyStamp = Guid.NewGuid();
                }
            }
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

        private static async Task SyncJsonFilesAsync(AppDbContext context, JsonFileStorageService jsonStorage)
        {
            // Fetch only lightweight IDs first so warm startups do not load multi-MB JSON/base64 into memory
            var documentIds = await context.Documents.AsNoTracking().Select(d => d.Id).ToListAsync();
            var missingDocIds = documentIds
                .Where(id => !File.Exists(jsonStorage.GetDocumentJsonPath(id)))
                .ToList();

            if (missingDocIds.Count > 0)
            {
                var missingDocs = await context.Documents
                    .AsNoTracking()
                    .Where(d => missingDocIds.Contains(d.Id))
                    .ToListAsync();

                foreach (var entity in missingDocs)
                {
                    var docDto = new DocumentDto
                    {
                        Id = entity.Id,
                        Title = entity.Title,
                        Metadata = JsonSerializer.Deserialize<DocumentMetadataDto>(entity.MetadataJson, JsonOptions) ?? new DocumentMetadataDto(),
                        Content = JsonSerializer.Deserialize<DocumentContentDto>(entity.ContentJson, JsonOptions) ?? new DocumentContentDto(),
                        Settings = JsonSerializer.Deserialize<DocumentSettingsDto>(entity.SettingsJson, JsonOptions) ?? new DocumentSettingsDto()
                    };
                    await jsonStorage.SaveDocumentJsonAsync(docDto);
                }
            }

            var templateIds = await context.Templates.AsNoTracking().Select(t => t.Id).ToListAsync();
            var missingTplIds = templateIds
                .Where(id => !File.Exists(jsonStorage.GetTemplateJsonPath(id)))
                .ToList();

            if (missingTplIds.Count > 0)
            {
                var missingTemplates = await context.Templates
                    .AsNoTracking()
                    .Where(t => missingTplIds.Contains(t.Id))
                    .ToListAsync();

                foreach (var entity in missingTemplates)
                {
                    var tplDto = new TemplateDto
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
                    await jsonStorage.SaveTemplateJsonAsync(tplDto);
                }
            }
        }

        private static string? ResolveSeedTemplatePath(string fileName)
        {
            var candidates = new[]
            {
                Path.Combine(AppContext.BaseDirectory, "App_Data", "templates", fileName),
                Path.Combine(Directory.GetCurrentDirectory(), "App_Data", "templates", fileName),
                Path.Combine(Directory.GetCurrentDirectory(), "WordServer.Api", "App_Data", "templates", fileName)
            };

            return candidates.FirstOrDefault(File.Exists);
        }

        private static async Task EnsureUserSecurityColumnsAsync(AppDbContext context)
        {
            var provider = context.Database.ProviderName ?? string.Empty;
            try
            {
                if (provider.Contains("Sqlite", StringComparison.OrdinalIgnoreCase))
                {
                    var conn = context.Database.GetDbConnection();
                    if (conn.State != System.Data.ConnectionState.Open)
                        await conn.OpenAsync();

                    var existingColumns = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = "PRAGMA table_info('Users');";
                        using var reader = await cmd.ExecuteReaderAsync();
                        while (await reader.ReadAsync())
                        {
                            var colName = reader["name"]?.ToString();
                            if (!string.IsNullOrEmpty(colName))
                            {
                                existingColumns.Add(colName);
                            }
                        }
                    }

                    if (!existingColumns.Contains("PasswordHash"))
                    {
                        using var alter = conn.CreateCommand();
                        alter.CommandText = "ALTER TABLE \"Users\" ADD COLUMN \"PasswordHash\" TEXT NOT NULL DEFAULT '';";
                        await alter.ExecuteNonQueryAsync();
                    }

                    if (!existingColumns.Contains("ApiKeyPrefix"))
                    {
                        using var alter = conn.CreateCommand();
                        alter.CommandText = "ALTER TABLE \"Users\" ADD COLUMN \"ApiKeyPrefix\" TEXT NOT NULL DEFAULT '';";
                        await alter.ExecuteNonQueryAsync();
                    }

                    if (!existingColumns.Contains("ApiKeyHash"))
                    {
                        using var alter = conn.CreateCommand();
                        alter.CommandText = "ALTER TABLE \"Users\" ADD COLUMN \"ApiKeyHash\" TEXT NOT NULL DEFAULT '';";
                        await alter.ExecuteNonQueryAsync();
                    }

                    // Drop legacy unique index on plaintext ApiKey so clearing ApiKey across multiple users succeeds
                    using (var dropIdx = conn.CreateCommand())
                    {
                        dropIdx.CommandText = "DROP INDEX IF EXISTS \"IX_Users_ApiKey\";";
                        await dropIdx.ExecuteNonQueryAsync();
                    }
                }
                else if (provider.Contains("Npgsql", StringComparison.OrdinalIgnoreCase))
                {
                    await context.Database.ExecuteSqlRawAsync(
                        "ALTER TABLE \"Users\" ADD COLUMN IF NOT EXISTS \"PasswordHash\" character varying(500) NOT NULL DEFAULT '';");
                    await context.Database.ExecuteSqlRawAsync(
                        "ALTER TABLE \"Users\" ADD COLUMN IF NOT EXISTS \"ApiKeyPrefix\" character varying(16) NOT NULL DEFAULT '';");
                    await context.Database.ExecuteSqlRawAsync(
                        "ALTER TABLE \"Users\" ADD COLUMN IF NOT EXISTS \"ApiKeyHash\" character varying(128) NOT NULL DEFAULT '';");
                    await context.Database.ExecuteSqlRawAsync(
                        "DROP INDEX IF EXISTS \"IX_Users_ApiKey\";");
                }
                else if (provider.Contains("SqlServer", StringComparison.OrdinalIgnoreCase))
                {
                    await context.Database.ExecuteSqlRawAsync(
                        "IF COL_LENGTH('Users', 'PasswordHash') IS NULL ALTER TABLE [Users] ADD [PasswordHash] nvarchar(500) NOT NULL DEFAULT N'';");
                    await context.Database.ExecuteSqlRawAsync(
                        "IF COL_LENGTH('Users', 'ApiKeyPrefix') IS NULL ALTER TABLE [Users] ADD [ApiKeyPrefix] nvarchar(16) NOT NULL DEFAULT N'';");
                    await context.Database.ExecuteSqlRawAsync(
                        "IF COL_LENGTH('Users', 'ApiKeyHash') IS NULL ALTER TABLE [Users] ADD [ApiKeyHash] nvarchar(128) NOT NULL DEFAULT N'';");
                    await context.Database.ExecuteSqlRawAsync(
                        "IF EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Users_ApiKey' AND object_id = OBJECT_ID('Users')) DROP INDEX [IX_Users_ApiKey] ON [Users];");
                }
            }
            catch
            {
                // Ignore if already exists or non-applicable
            }
        }

        private static async Task EnsureUserSecurityIndexesAsync(AppDbContext context)
        {
            var provider = context.Database.ProviderName ?? string.Empty;
            try
            {
                if (provider.Contains("Sqlite", StringComparison.OrdinalIgnoreCase) ||
                    provider.Contains("Npgsql", StringComparison.OrdinalIgnoreCase))
                {
                    await context.Database.ExecuteSqlRawAsync(
                        "CREATE INDEX IF NOT EXISTS \"IX_Users_ApiKeyPrefix\" ON \"Users\" (\"ApiKeyPrefix\");");
                    await context.Database.ExecuteSqlRawAsync(
                        "CREATE UNIQUE INDEX IF NOT EXISTS \"IX_Users_ApiKeyHash\" ON \"Users\" (\"ApiKeyHash\");");
                }
                else if (provider.Contains("SqlServer", StringComparison.OrdinalIgnoreCase))
                {
                    await context.Database.ExecuteSqlRawAsync(
                        "IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Users_ApiKeyPrefix' AND object_id = OBJECT_ID('Users')) CREATE INDEX [IX_Users_ApiKeyPrefix] ON [Users] ([ApiKeyPrefix]);");
                    await context.Database.ExecuteSqlRawAsync(
                        "IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Users_ApiKeyHash' AND object_id = OBJECT_ID('Users')) CREATE UNIQUE INDEX [IX_Users_ApiKeyHash] ON [Users] ([ApiKeyHash]);");
                }
            }
            catch
            {
                // Ignore if already exists or non-applicable
            }
        }

        private static async Task EnsureSchemaUpgradeColumnsAsync(AppDbContext context)
        {
            var provider = context.Database.ProviderName ?? string.Empty;
            try
            {
                if (provider.Contains("Sqlite", StringComparison.OrdinalIgnoreCase))
                {
                    var conn = context.Database.GetDbConnection();
                    if (conn.State != System.Data.ConnectionState.Open)
                        await conn.OpenAsync();

                    await EnsureSqliteColumnAsync(conn, "Documents", "SearchText", "TEXT NOT NULL DEFAULT ''");
                    await EnsureSqliteColumnAsync(conn, "Documents", "ConcurrencyStamp", "TEXT NOT NULL DEFAULT '00000000-0000-0000-0000-000000000000'");
                    await EnsureSqliteColumnAsync(conn, "Templates", "SearchText", "TEXT NOT NULL DEFAULT ''");
                    await EnsureSqliteColumnAsync(conn, "Templates", "ConcurrencyStamp", "TEXT NOT NULL DEFAULT '00000000-0000-0000-0000-000000000000'");
                    await EnsureSqliteColumnAsync(conn, "DocumentVersions", "SettingsJson", "TEXT NOT NULL DEFAULT '{}'");
                    await EnsureSqliteColumnAsync(conn, "DocumentVersions", "MetadataJson", "TEXT NOT NULL DEFAULT '{}'");
                    await EnsureSqliteColumnAsync(conn, "DocumentComments", "EntityType", "TEXT NOT NULL DEFAULT 'Document'");
                }
                else if (provider.Contains("Npgsql", StringComparison.OrdinalIgnoreCase))
                {
                    await context.Database.ExecuteSqlRawAsync("ALTER TABLE \"Documents\" ADD COLUMN IF NOT EXISTS \"SearchText\" text NOT NULL DEFAULT '';");
                    await context.Database.ExecuteSqlRawAsync("ALTER TABLE \"Documents\" ADD COLUMN IF NOT EXISTS \"ConcurrencyStamp\" uuid NOT NULL DEFAULT '00000000-0000-0000-0000-000000000000';");
                    await context.Database.ExecuteSqlRawAsync("ALTER TABLE \"Templates\" ADD COLUMN IF NOT EXISTS \"SearchText\" text NOT NULL DEFAULT '';");
                    await context.Database.ExecuteSqlRawAsync("ALTER TABLE \"Templates\" ADD COLUMN IF NOT EXISTS \"ConcurrencyStamp\" uuid NOT NULL DEFAULT '00000000-0000-0000-0000-000000000000';");
                    await context.Database.ExecuteSqlRawAsync("ALTER TABLE \"DocumentVersions\" ADD COLUMN IF NOT EXISTS \"SettingsJson\" text NOT NULL DEFAULT '{}';");
                    await context.Database.ExecuteSqlRawAsync("ALTER TABLE \"DocumentVersions\" ADD COLUMN IF NOT EXISTS \"MetadataJson\" text NOT NULL DEFAULT '{}';");
                    await context.Database.ExecuteSqlRawAsync("ALTER TABLE \"DocumentComments\" ADD COLUMN IF NOT EXISTS \"EntityType\" character varying(32) NOT NULL DEFAULT 'Document';");
                }
                else if (provider.Contains("SqlServer", StringComparison.OrdinalIgnoreCase))
                {
                    await context.Database.ExecuteSqlRawAsync("IF COL_LENGTH('Documents', 'SearchText') IS NULL ALTER TABLE [Documents] ADD [SearchText] nvarchar(max) NOT NULL DEFAULT N'';");
                    await context.Database.ExecuteSqlRawAsync("IF COL_LENGTH('Documents', 'ConcurrencyStamp') IS NULL ALTER TABLE [Documents] ADD [ConcurrencyStamp] uniqueidentifier NOT NULL DEFAULT '00000000-0000-0000-0000-000000000000';");
                    await context.Database.ExecuteSqlRawAsync("IF COL_LENGTH('Templates', 'SearchText') IS NULL ALTER TABLE [Templates] ADD [SearchText] nvarchar(max) NOT NULL DEFAULT N'';");
                    await context.Database.ExecuteSqlRawAsync("IF COL_LENGTH('Templates', 'ConcurrencyStamp') IS NULL ALTER TABLE [Templates] ADD [ConcurrencyStamp] uniqueidentifier NOT NULL DEFAULT '00000000-0000-0000-0000-000000000000';");
                    await context.Database.ExecuteSqlRawAsync("IF COL_LENGTH('DocumentVersions', 'SettingsJson') IS NULL ALTER TABLE [DocumentVersions] ADD [SettingsJson] nvarchar(max) NOT NULL DEFAULT N'{}';");
                    await context.Database.ExecuteSqlRawAsync("IF COL_LENGTH('DocumentVersions', 'MetadataJson') IS NULL ALTER TABLE [DocumentVersions] ADD [MetadataJson] nvarchar(max) NOT NULL DEFAULT N'{}';");
                    await context.Database.ExecuteSqlRawAsync("IF COL_LENGTH('DocumentComments', 'EntityType') IS NULL ALTER TABLE [DocumentComments] ADD [EntityType] nvarchar(32) NOT NULL DEFAULT N'Document';");
                }
            }
            catch
            {
                // Ignore if already exists or non-applicable
            }
        }

        private static async Task EnsureSqliteColumnAsync(
            System.Data.Common.DbConnection conn,
            string tableName,
            string columnName,
            string columnDefinition)
        {
            var existing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = $"PRAGMA table_info('{tableName}');";
                using var reader = await cmd.ExecuteReaderAsync();
                while (await reader.ReadAsync())
                {
                    var name = reader["name"]?.ToString();
                    if (!string.IsNullOrEmpty(name))
                    {
                        existing.Add(name);
                    }
                }
            }

            if (!existing.Contains(columnName))
            {
                using var alter = conn.CreateCommand();
                alter.CommandText = $"ALTER TABLE \"{tableName}\" ADD COLUMN \"{columnName}\" {columnDefinition};";
                await alter.ExecuteNonQueryAsync();
            }
        }

        private static async Task EnsureSchemaUpgradeIndexesAsync(AppDbContext context)
        {
            var provider = context.Database.ProviderName ?? string.Empty;
            try
            {
                if (provider.Contains("Sqlite", StringComparison.OrdinalIgnoreCase) ||
                    provider.Contains("Npgsql", StringComparison.OrdinalIgnoreCase))
                {
                    await context.Database.ExecuteSqlRawAsync("CREATE INDEX IF NOT EXISTS \"IX_Documents_CreatedAt\" ON \"Documents\" (\"CreatedAt\");");
                    await context.Database.ExecuteSqlRawAsync("CREATE INDEX IF NOT EXISTS \"IX_Documents_UpdatedAt\" ON \"Documents\" (\"UpdatedAt\");");
                    await context.Database.ExecuteSqlRawAsync("CREATE INDEX IF NOT EXISTS \"IX_Templates_CategoryId\" ON \"Templates\" (\"CategoryId\");");
                    await context.Database.ExecuteSqlRawAsync("CREATE INDEX IF NOT EXISTS \"IX_Templates_CreatedAt\" ON \"Templates\" (\"CreatedAt\");");
                    await context.Database.ExecuteSqlRawAsync("CREATE INDEX IF NOT EXISTS \"IX_Metadata_DocumentId\" ON \"Metadata\" (\"DocumentId\");");
                    await context.Database.ExecuteSqlRawAsync("CREATE INDEX IF NOT EXISTS \"IX_Logs_Timestamp\" ON \"Logs\" (\"Timestamp\");");
                    await context.Database.ExecuteSqlRawAsync("CREATE INDEX IF NOT EXISTS \"IX_ProcessingHistory_DocumentId\" ON \"ProcessingHistory\" (\"DocumentId\");");
                    await context.Database.ExecuteSqlRawAsync("CREATE INDEX IF NOT EXISTS \"IX_DocumentComments_DocumentId_EntityType\" ON \"DocumentComments\" (\"DocumentId\", \"EntityType\");");
                    await context.Database.ExecuteSqlRawAsync("CREATE UNIQUE INDEX IF NOT EXISTS \"IX_DocumentVersions_DocumentId_VersionNumber\" ON \"DocumentVersions\" (\"DocumentId\", \"VersionNumber\");");
                }
                else if (provider.Contains("SqlServer", StringComparison.OrdinalIgnoreCase))
                {
                    await context.Database.ExecuteSqlRawAsync("IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Documents_CreatedAt' AND object_id = OBJECT_ID('Documents')) CREATE INDEX [IX_Documents_CreatedAt] ON [Documents] ([CreatedAt]);");
                    await context.Database.ExecuteSqlRawAsync("IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Documents_UpdatedAt' AND object_id = OBJECT_ID('Documents')) CREATE INDEX [IX_Documents_UpdatedAt] ON [Documents] ([UpdatedAt]);");
                    await context.Database.ExecuteSqlRawAsync("IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Templates_CategoryId' AND object_id = OBJECT_ID('Templates')) CREATE INDEX [IX_Templates_CategoryId] ON [Templates] ([CategoryId]);");
                    await context.Database.ExecuteSqlRawAsync("IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Templates_CreatedAt' AND object_id = OBJECT_ID('Templates')) CREATE INDEX [IX_Templates_CreatedAt] ON [Templates] ([CreatedAt]);");
                    await context.Database.ExecuteSqlRawAsync("IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Metadata_DocumentId' AND object_id = OBJECT_ID('Metadata')) CREATE INDEX [IX_Metadata_DocumentId] ON [Metadata] ([DocumentId]);");
                    await context.Database.ExecuteSqlRawAsync("IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Logs_Timestamp' AND object_id = OBJECT_ID('Logs')) CREATE INDEX [IX_Logs_Timestamp] ON [Logs] ([Timestamp]);");
                    await context.Database.ExecuteSqlRawAsync("IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_ProcessingHistory_DocumentId' AND object_id = OBJECT_ID('ProcessingHistory')) CREATE INDEX [IX_ProcessingHistory_DocumentId] ON [ProcessingHistory] ([DocumentId]);");
                    await context.Database.ExecuteSqlRawAsync("IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_DocumentComments_DocumentId_EntityType' AND object_id = OBJECT_ID('DocumentComments')) CREATE INDEX [IX_DocumentComments_DocumentId_EntityType] ON [DocumentComments] ([DocumentId], [EntityType]);");
                }
            }
            catch
            {
                // Ignore if already exists or non-applicable
            }
        }
    }
}
