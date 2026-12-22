using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.EntityFrameworkCore;
using WordClient.Core.Models;
using WordServer.Api.Data;
using WordServer.Api.Data.Entities;
using WordServer.Api.Middleware;
using WordServer.Api.Services;

namespace WordServer.Api.Controllers
{
    [Authorize]
    [ApiController]
    [Route("api/[controller]")]
    public class ManagementController : ControllerBase
    {
        private static readonly Dictionary<string, string> AllowedRoles = new(StringComparer.OrdinalIgnoreCase)
        {
            ["Admin"] = "Admin",
            ["Intern"] = "Intern",
            ["User"] = "User",
            ["Reviewer"] = "Reviewer"
        };

        private const int MinimumPasswordLength = 8;

        private readonly AppDbContext _db;

        public ManagementController(AppDbContext db)
        {
            _db = db;
        }

        [Authorize(Roles = "Admin")]
        [HttpGet("users")]
        public async Task<IActionResult> GetUsers()
        {
            var users = await _db.Users
                .AsNoTracking()
                .OrderBy(u => u.Id)
                .Select(u => new
                {
                    u.Id,
                    u.Username,
                    u.FullName,
                    u.Email,
                    u.Role,
                    u.IsActive,
                    u.CreatedAt
                })
                .ToListAsync();

            return Ok(users);
        }

        [Authorize(Roles = "Admin")]
        [HttpPost("users")]
        public async Task<IActionResult> CreateUser([FromBody] CreateUserRequest request)
        {
            if (request == null || string.IsNullOrWhiteSpace(request.Username))
            {
                return BadRequest(new ErrorResponse { Error = "Username is required." });
            }

            var requestedRole = string.IsNullOrWhiteSpace(request.Role) ? "User" : request.Role.Trim();
            if (!AllowedRoles.TryGetValue(requestedRole, out var normalizedRole))
            {
                return BadRequest(new ErrorResponse
                {
                    Error = $"Invalid role '{requestedRole}'. Allowed roles: Admin, Intern, User, Reviewer."
                });
            }

            string effectivePassword;
            if (string.IsNullOrEmpty(request.Password))
            {
                effectivePassword = ApiKeyHelper.GenerateRandomPassword();
            }
            else if (request.Password.Length < MinimumPasswordLength)
            {
                return BadRequest(new ErrorResponse
                {
                    Error = $"Password must be at least {MinimumPasswordLength} characters long."
                });
            }
            else
            {
                effectivePassword = request.Password;
            }

            var username = request.Username.Trim();
            if (await _db.Users.AnyAsync(u => u.Username == username))
            {
                return Conflict(new ErrorResponse { Error = $"User '{username}' already exists." });
            }

            var rawApiKey = string.IsNullOrWhiteSpace(request.ApiKey)
                ? ApiKeyHelper.GenerateApiKey()
                : request.ApiKey.Trim();

            var apiKeyPrefix = ApiKeyHelper.GetPrefix(rawApiKey);
            var apiKeyHash = ApiKeyHelper.ComputeHash(rawApiKey);

            if (await _db.Users.AnyAsync(u => u.ApiKeyHash == apiKeyHash))
            {
                return Conflict(new ErrorResponse { Error = "Specified API key is already assigned to another user." });
            }

            var user = new UserEntity
            {
                Username = username,
                FullName = string.IsNullOrWhiteSpace(request.FullName) ? username : request.FullName.Trim(),
                Email = request.Email?.Trim() ?? string.Empty,
                Role = normalizedRole,
                ApiKey = string.Empty,
                ApiKeyPrefix = apiKeyPrefix,
                ApiKeyHash = apiKeyHash,
                PasswordHash = PasswordHasher.HashPassword(effectivePassword),
                IsActive = true,
                CreatedAt = DateTime.UtcNow
            };

            _db.Users.Add(user);
            try
            {
                await _db.SaveChangesAsync();
            }
            catch (DbUpdateException)
            {
                return Conflict(new ErrorResponse { Error = $"User '{username}' or specified API key already exists." });
            }

            // Return plaintext API key ONCE upon creation; DB only stores ApiKeyPrefix + ApiKeyHash
            return CreatedAtAction(nameof(GetUsers), new { id = user.Id }, new
            {
                user.Id,
                user.Username,
                user.FullName,
                user.Email,
                user.Role,
                user.IsActive,
                apiKey = rawApiKey,
                user.CreatedAt
            });
        }

        [Authorize(Roles = "Admin")]
        [HttpPatch("users/{id:int}/status")]
        public async Task<IActionResult> UpdateUserStatus(int id, [FromBody] UpdateUserStatusRequest request)
        {
            if (request == null)
            {
                return BadRequest(new ErrorResponse { Error = "Request body is required." });
            }

            var user = await _db.Users.FirstOrDefaultAsync(u => u.Id == id);
            if (user == null)
            {
                return NotFound(new ErrorResponse { Error = $"User #{id} not found." });
            }

            user.IsActive = request.IsActive;
            await _db.SaveChangesAsync();

            return Ok(new
            {
                user.Id,
                user.Username,
                user.IsActive
            });
        }

        [HttpGet("categories")]
        public async Task<IActionResult> GetCategories()
        {
            var categories = await _db.TemplateCategories
                .AsNoTracking()
                .OrderBy(c => c.Name)
                .ToListAsync();

            return Ok(categories);
        }

        [Authorize(Roles = "Admin")]
        [HttpPost("categories")]
        public async Task<IActionResult> CreateCategory([FromBody] CreateCategoryRequest request)
        {
            if (request == null || string.IsNullOrWhiteSpace(request.Name))
            {
                return BadRequest(new ErrorResponse { Error = "Category name is required." });
            }

            var name = request.Name.Trim();
            if (await _db.TemplateCategories.AnyAsync(c => c.Name == name))
            {
                return Conflict(new ErrorResponse { Error = $"Category '{name}' already exists." });
            }

            var entity = new TemplateCategoryEntity
            {
                Name = name,
                Description = request.Description?.Trim(),
                CreatedAt = DateTime.UtcNow
            };

            _db.TemplateCategories.Add(entity);
            try
            {
                await _db.SaveChangesAsync();
            }
            catch (DbUpdateException)
            {
                return Conflict(new ErrorResponse { Error = $"Category '{name}' already exists." });
            }

            return CreatedAtAction(nameof(GetCategories), new { id = entity.Id }, entity);
        }

        [HttpGet("versions/{documentId}")]
        public async Task<IActionResult> GetDocumentVersions(string documentId)
        {
            // Lightweight SQL projection without ContentJson/SettingsJson/MetadataJson payloads
            var versions = await _db.DocumentVersions
                .AsNoTracking()
                .Where(v => v.DocumentId == documentId)
                .OrderByDescending(v => v.VersionNumber)
                .Select(v => new DocumentVersionSummaryDto
                {
                    Id = v.Id,
                    DocumentId = v.DocumentId,
                    VersionNumber = v.VersionNumber,
                    Title = v.Title,
                    Author = v.Author,
                    ChangeNotes = v.ChangeNotes,
                    CreatedAt = v.CreatedAt
                })
                .ToListAsync();

            return Ok(versions);
        }

        [HttpGet("comments/{documentId}")]
        public async Task<IActionResult> GetDocumentComments(string documentId)
        {
            var comments = await _db.DocumentComments
                .AsNoTracking()
                .Where(c => c.DocumentId == documentId)
                .OrderByDescending(c => c.CreatedAt)
                .ToListAsync();

            return Ok(comments);
        }

        [HttpPost("comments")]
        public async Task<IActionResult> CreateDocumentComment([FromBody] CreateCommentRequest request)
        {
            if (request == null || string.IsNullOrWhiteSpace(request.DocumentId) || string.IsNullOrWhiteSpace(request.Comment))
            {
                return BadRequest(new ErrorResponse { Error = "DocumentId and Comment are required." });
            }

            var docId = request.DocumentId.Trim();
            if (!ValidationRules.IsValidSafeId(docId))
            {
                return BadRequest(new ErrorResponse { Error = ValidationRules.SafeIdErrorMessage });
            }

            var trimmedComment = request.Comment.Trim();
            if (trimmedComment.Length > ValidationRules.MaxCommentLength)
            {
                return BadRequest(new ErrorResponse { Error = $"Comment must not exceed {ValidationRules.MaxCommentLength} characters." });
            }

            bool isDocument = await _db.Documents.AsNoTracking().AnyAsync(d => d.Id == docId);
            bool isTemplate = !isDocument && await _db.Templates.AsNoTracking().AnyAsync(t => t.Id == docId);
            if (!isDocument && !isTemplate)
            {
                return NotFound(new ErrorResponse { Error = $"Document or template '{docId}' was not found." });
            }

            var authUser = HttpContext.Items.TryGetValue(ApiKeyAuthenticationHandler.AuthenticatedUserItemKey, out var uObj)
                ? uObj as UserEntity
                : null;

            var author = authUser != null
                ? (!string.IsNullOrWhiteSpace(authUser.FullName) ? authUser.FullName : authUser.Username)
                : (!string.IsNullOrWhiteSpace(request.Author) ? request.Author.Trim() : "Unknown");

            var comment = new DocumentCommentEntity
            {
                DocumentId = docId,
                EntityType = isDocument ? "Document" : "Template",
                Author = author,
                Comment = trimmedComment,
                Resolved = false,
                CreatedAt = DateTime.UtcNow
            };

            _db.DocumentComments.Add(comment);
            await _db.SaveChangesAsync();

            return CreatedAtAction(nameof(GetDocumentComments), new { documentId = comment.DocumentId }, comment);
        }

        [HttpPatch("comments/{id:int}/resolve")]
        public async Task<IActionResult> ResolveDocumentComment(int id, [FromBody] ResolveCommentRequest? request)
        {
            var comment = await _db.DocumentComments.FirstOrDefaultAsync(c => c.Id == id);
            if (comment == null)
            {
                return NotFound(new ErrorResponse { Error = $"Comment #{id} not found." });
            }

            comment.Resolved = request?.Resolved ?? true;
            await _db.SaveChangesAsync();

            return Ok(comment);
        }

        [HttpGet("history")]
        public async Task<IActionResult> GetProcessingHistory(
            [FromQuery] int limit = 50,
            [FromQuery] string? documentId = null,
            [FromQuery] int? page = null,
            [FromQuery] int? pageSize = null)
        {
            var query = _db.ProcessingHistory.AsNoTracking().AsQueryable();
            if (!string.IsNullOrWhiteSpace(documentId))
            {
                query = query.Where(h => h.DocumentId == documentId);
            }

            var totalCount = await query.CountAsync();
            Response.Headers["X-Total-Count"] = totalCount.ToString();

            var ordered = query
                .OrderByDescending(h => h.Timestamp)
                .ThenByDescending(h => h.Id);

            List<ProcessingHistoryEntity> history;
            if (page.HasValue || pageSize.HasValue)
            {
                var effectivePage = Math.Max(1, page ?? 1);
                var effectivePageSize = Math.Clamp(pageSize ?? limit, 1, 500);
                history = await ordered
                    .Skip((effectivePage - 1) * effectivePageSize)
                    .Take(effectivePageSize)
                    .ToListAsync();
            }
            else
            {
                history = await ordered
                    .Take(Math.Clamp(limit, 1, 500))
                    .ToListAsync();
            }

            return Ok(history);
        }

        [HttpGet("settings")]
        public async Task<IActionResult> GetSettings()
        {
            var settings = await _db.Settings
                .AsNoTracking()
                .OrderBy(s => s.Key)
                .ToListAsync();

            return Ok(settings);
        }

        [Authorize(Roles = "Admin")]
        [HttpPut("settings/{key}")]
        public async Task<IActionResult> UpsertSetting(string key, [FromBody] UpdateSettingRequest request)
        {
            if (string.IsNullOrWhiteSpace(key) || request == null || request.Value == null)
            {
                return BadRequest(new ErrorResponse { Error = "Setting key and value are required." });
            }

            var normalizedKey = key.Trim();
            var setting = await _db.Settings.FirstOrDefaultAsync(s => s.Key == normalizedKey);
            if (setting == null)
            {
                setting = new SettingEntity
                {
                    Key = normalizedKey,
                    Value = request.Value,
                    Description = request.Description,
                    UpdatedAt = DateTime.UtcNow
                };
                _db.Settings.Add(setting);
            }
            else
            {
                setting.Value = request.Value;
                if (request.Description != null)
                {
                    setting.Description = request.Description;
                }
                setting.UpdatedAt = DateTime.UtcNow;
            }

            await _db.SaveChangesAsync();
            return Ok(setting);
        }
    }
}
