using System;
using System.ComponentModel.DataAnnotations;

namespace WordClient.Core.Models
{
    public class DocumentSummaryDto
    {
        [StringLength(ValidationRules.MaxIdLength)]
        public string Id { get; set; } = string.Empty;

        [StringLength(ValidationRules.MaxTitleOrNameLength)]
        public string Title { get; set; } = string.Empty;

        [StringLength(ValidationRules.MaxTitleOrNameLength)]
        public string Author { get; set; } = string.Empty;

        public int Version { get; set; } = 1;
        public DateTime CreatedAt { get; set; }
        public DateTime? UpdatedAt { get; set; }
    }

    public class TemplateSummaryDto
    {
        [StringLength(ValidationRules.MaxIdLength)]
        public string Id { get; set; } = string.Empty;

        [StringLength(ValidationRules.MaxTitleOrNameLength)]
        public string Name { get; set; } = string.Empty;

        [StringLength(ValidationRules.MaxDescriptionLength)]
        public string? Description { get; set; }

        public int? CategoryId { get; set; }

        [StringLength(ValidationRules.MaxTitleOrNameLength)]
        public string Author { get; set; } = string.Empty;

        public DateTime CreatedAt { get; set; }
        public DateTime? UpdatedAt { get; set; }
    }

    public class DocumentVersionSummaryDto
    {
        public int Id { get; set; }
        public string DocumentId { get; set; } = string.Empty;
        public int VersionNumber { get; set; }
        public string Title { get; set; } = string.Empty;
        public string Author { get; set; } = string.Empty;
        public string? ChangeNotes { get; set; }
        public DateTime CreatedAt { get; set; }
    }

    public class TemplateCategoryDto
    {
        public int Id { get; set; }

        [StringLength(100)]
        public string Name { get; set; } = string.Empty;

        [StringLength(500)]
        public string? Description { get; set; }

        public DateTime CreatedAt { get; set; }
    }

    public class CreateCategoryRequest
    {
        [StringLength(100)]
        public string Name { get; set; } = string.Empty;

        [StringLength(500)]
        public string? Description { get; set; }
    }

    public class CreateUserRequest
    {
        [StringLength(100)]
        public string Username { get; set; } = string.Empty;

        [StringLength(ValidationRules.MaxTitleOrNameLength)]
        public string FullName { get; set; } = string.Empty;

        [StringLength(ValidationRules.MaxTitleOrNameLength)]
        public string Email { get; set; } = string.Empty;

        [StringLength(50)]
        public string Role { get; set; } = "User";

        [StringLength(ValidationRules.MaxTitleOrNameLength)]
        public string? ApiKey { get; set; }

        public string? Password { get; set; }
    }

    public class UpdateUserStatusRequest
    {
        public bool IsActive { get; set; }
    }

    public class CreateCommentRequest
    {
        [StringLength(ValidationRules.MaxIdLength)]
        [RegularExpression(ValidationRules.SafeIdPattern, ErrorMessage = ValidationRules.SafeIdErrorMessage)]
        public string DocumentId { get; set; } = string.Empty;

        [StringLength(ValidationRules.MaxTitleOrNameLength)]
        public string? Author { get; set; }

        [StringLength(ValidationRules.MaxCommentLength)]
        public string Comment { get; set; } = string.Empty;
    }

    public class ResolveCommentRequest
    {
        public bool Resolved { get; set; } = true;
    }

    public class UpdateTemplateCategoryRequest
    {
        public int? CategoryId { get; set; }
    }

    public class UpdateSettingRequest
    {
        public string Value { get; set; } = string.Empty;

        [StringLength(500)]
        public string? Description { get; set; }
    }

    public class ProcessingHistoryDto
    {
        public int Id { get; set; }
        public string DocumentId { get; set; } = string.Empty;
        public string Operation { get; set; } = string.Empty;
        public int InputLength { get; set; }
        public int ResultLength { get; set; }
        public string? ClientIp { get; set; }
        public DateTime Timestamp { get; set; }
    }
}
