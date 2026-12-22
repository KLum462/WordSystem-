using System.Collections.Generic;

namespace WordClient.Core.Models
{
    public class BatchGenerateRequest
    {
        public const int MaxBatchRows = 100;

        /// <summary>
        /// List of key-value maps where each key matches a Content Control Alias or Tag in the template.
        /// Maximum 100 rows per batch request.
        /// </summary>
        public List<Dictionary<string, string>> Rows { get; set; } = new List<Dictionary<string, string>>();

        /// <summary>
        /// Optional file name pattern inside the resulting ZIP archive, e.g. "{index}_{id}.docx".
        /// </summary>
        public string? FileNameTemplate { get; set; }

        /// <summary>
        /// When true, registers every generated document in the Documents table (with initial v1 in DocumentVersions).
        /// </summary>
        public bool RegisterDocuments { get; set; } = false;
    }
}
