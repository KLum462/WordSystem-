using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;

namespace WordClient.Core.Models
{
    public class DocumentVersionDiffDto
    {
        public string DocumentId { get; set; } = string.Empty;
        public int FromVersion { get; set; }
        public int ToVersion { get; set; }

        public string FromTitle { get; set; } = string.Empty;
        public string ToTitle { get; set; } = string.Empty;
        public bool TitleChanged { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? FromAuthor { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? ToAuthor { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public DateTime? FromCreatedAt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public DateTime? ToCreatedAt { get; set; }

        public int AddedCount { get; set; }
        public int RemovedCount { get; set; }
        public int ModifiedCount { get; set; }
        public int UnchangedCount { get; set; }

        public List<DiffBlockItemDto> Blocks { get; set; } = new List<DiffBlockItemDto>();
    }

    public class DiffBlockItemDto
    {
        /// <summary>
        /// Block kind: "paragraph" or "table".
        /// </summary>
        public string BlockType { get; set; } = "paragraph";

        /// <summary>
        /// Diff status: "unchanged", "added", "removed", "modified".
        /// </summary>
        public string Status { get; set; } = "unchanged";

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? OldIndex { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? NewIndex { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? Style { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? OldText { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? NewText { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? TableName { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public List<List<string>>? OldCells { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public List<List<string>>? NewCells { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public List<DiffTableRowDto>? TableRows { get; set; }
    }

    public class DiffTableRowDto
    {
        public int RowIndex { get; set; }

        /// <summary>
        /// Row diff status: "unchanged", "added", "removed", "modified".
        /// </summary>
        public string Status { get; set; } = "unchanged";

        public List<DiffTableCellDto> Cells { get; set; } = new List<DiffTableCellDto>();
    }

    public class DiffTableCellDto
    {
        public int ColIndex { get; set; }

        /// <summary>
        /// Cell diff status: "unchanged", "added", "removed", "modified".
        /// </summary>
        public string Status { get; set; } = "unchanged";

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? OldText { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? NewText { get; set; }
    }
}
