using System.Collections.Generic;
using System.Text.Json.Serialization;

namespace WordClient.Core.Models
{
    public class DocumentCheckRequest
    {
        public string? DocumentId { get; set; }
        public string Text { get; set; } = string.Empty;
        public List<string>? Paragraphs { get; set; }
        public int? TableCount { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? PageCount { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? MaxPageCount { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public DocumentDto? Document { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public List<string>? RequiredSections { get; set; }
    }

    public class DocumentCheckIssueDto
    {
        public string Code { get; set; } = string.Empty;

        /// <summary>
        /// Issue category: "Quality" | "PageLimit" | "Structure" | "Introduction" | "Pii".
        /// </summary>
        public string Category { get; set; } = "Quality";

        /// <summary>
        /// Issue severity: "Error" | "Warning" | "Info".
        /// </summary>
        public string Severity { get; set; } = "Warning";

        public string Message { get; set; } = string.Empty;
        public bool CanAutoFix { get; set; }
    }

    public class DocumentCheckResult
    {
        public int WordCount { get; set; }
        public int ParagraphCount { get; set; }
        public int EmptyParagraphCount { get; set; }
        public int TableCount { get; set; }
        public int CharacterCount { get; set; }
        public int PageCount { get; set; }
        public bool PageCountExceeded { get; set; }
        public List<string> MissingRequiredSections { get; set; } = new List<string>();
        public List<DocumentCheckIssueDto> DetailedIssues { get; set; } = new List<DocumentCheckIssueDto>();
        public List<string> Issues { get; set; } = new List<string>();
        public string Summary { get; set; } = string.Empty;
    }

    public class DocumentAutoFixRequest
    {
        public bool Apply { get; set; } = false;
        public bool FixWhitespaceAndEmptyParagraphs { get; set; } = true;
        public bool FixIntroductionFormatting { get; set; } = true;
        public bool AddMissingRequiredSections { get; set; } = true;
        public bool AnonymizePii { get; set; } = false;

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? PageCount { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? MaxPageCount { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public DocumentDto? Document { get; set; }
    }

    public class DocumentAutoFixResult
    {
        public string DocumentId { get; set; } = string.Empty;
        public bool Applied { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? NewVersion { get; set; }

        public List<string> AppliedFixes { get; set; } = new List<string>();
        public DocumentCheckResult BeforeCheck { get; set; } = new DocumentCheckResult();
        public DocumentCheckResult AfterCheck { get; set; } = new DocumentCheckResult();
        public DocumentVersionDiffDto Diff { get; set; } = new DocumentVersionDiffDto();
        public DocumentDto FixedDocument { get; set; } = new DocumentDto();
    }
}
