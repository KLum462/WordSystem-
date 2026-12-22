using System;
using System.Collections.Generic;
using System.Text;
using WordClient.Core.Models;

namespace WordServer.Api.Services
{
    /// <summary>
    /// Builds a clean, pre-lowercased plain-text search projection from document/template DTOs.
    /// Excludes JSON structural keys (e.g. "paragraphs", "bold") and embedded base64 media payloads,
    /// enabling fast SQL-level search that works case-insensitively for Cyrillic on SQLite, PostgreSQL, and SQL Server.
    /// </summary>
    public static class SearchTextBuilder
    {
        public static string BuildForDocument(
            string id,
            string title,
            DocumentMetadataDto? metadata,
            DocumentContentDto? content,
            DocumentSettingsDto? settings)
        {
            var collector = new SearchTextCollector();
            collector.Add(id);
            collector.Add(title);
            AppendMetadata(collector, metadata);
            AppendContent(collector, content);
            AppendSettings(collector, settings);
            return collector.Build();
        }

        public static string BuildForTemplate(
            string id,
            string name,
            string? description,
            DocumentMetadataDto? metadata,
            DocumentContentDto? content,
            DocumentSettingsDto? settings)
        {
            var collector = new SearchTextCollector();
            collector.Add(id);
            collector.Add(name);
            collector.Add(description);
            AppendMetadata(collector, metadata);
            AppendContent(collector, content);
            AppendSettings(collector, settings);
            return collector.Build();
        }

        private static void AppendMetadata(SearchTextCollector collector, DocumentMetadataDto? metadata)
        {
            if (metadata == null) return;
            collector.Add(metadata.Author);
            collector.Add(metadata.Description);
            collector.Add(metadata.TemplateSource);
        }

        private static void AppendContent(SearchTextCollector collector, DocumentContentDto? content)
        {
            if (content == null) return;

            if (content.Blocks != null && content.Blocks.Count > 0)
            {
                AppendBlocks(collector, content.Blocks);
            }

            if (content.Paragraphs != null)
            {
                foreach (var para in content.Paragraphs)
                {
                    AppendParagraph(collector, para);
                }
            }

            if (content.Tables != null)
            {
                foreach (var table in content.Tables)
                {
                    AppendTable(collector, table);
                }
            }
        }

        private static void AppendBlocks(SearchTextCollector collector, List<DocumentBlockDto>? blocks)
        {
            if (blocks == null || blocks.Count == 0) return;

            foreach (var block in blocks)
            {
                if (block == null) continue;
                AppendParagraph(collector, block.Paragraph);
                AppendTable(collector, block.Table);
                AppendHeadersFooters(collector, block.SectionBreak?.HeadersFooters);
            }
        }

        private static void AppendParagraph(SearchTextCollector collector, ParagraphDto? para)
        {
            if (para == null) return;

            collector.Add(para.Text);
            AppendContentControl(collector, para.ContentControl);

            if (para.Runs != null)
            {
                foreach (var run in para.Runs)
                {
                    if (run == null) continue;
                    collector.Add(run.Text);
                    collector.Add(run.MathLatex);
                }
            }
        }

        private static void AppendTable(SearchTextCollector collector, TableDto? table)
        {
            if (table == null) return;

            collector.Add(table.Name);

            if (table.StructuredRows != null && table.StructuredRows.Count > 0)
            {
                foreach (var row in table.StructuredRows)
                {
                    if (row?.Cells == null) continue;
                    foreach (var cell in row.Cells)
                    {
                        if (cell == null) continue;
                        AppendContentControl(collector, cell.ContentControl);
                        if (cell.Paragraphs != null)
                        {
                            foreach (var para in cell.Paragraphs)
                            {
                                AppendParagraph(collector, para);
                            }
                        }
                    }
                }
            }

            if (table.Rows != null && table.Rows.Count > 0)
            {
                foreach (var row in table.Rows)
                {
                    if (row == null) continue;
                    foreach (var cellText in row)
                    {
                        collector.Add(cellText);
                    }
                }
            }
        }

        private static void AppendSettings(SearchTextCollector collector, DocumentSettingsDto? settings)
        {
            if (settings == null) return;
            AppendHeadersFooters(collector, settings.HeadersFooters);

            if (settings.StructureConfig?.Partitions != null)
            {
                foreach (var partition in settings.StructureConfig.Partitions)
                {
                    if (partition == null) continue;
                    collector.Add(partition.Name);
                }
            }
        }

        private static void AppendHeadersFooters(SearchTextCollector collector, HeadersFootersDto? hf)
        {
            if (hf == null) return;
            AppendBlocks(collector, hf.Header?.Blocks);
            AppendBlocks(collector, hf.FirstPageHeader?.Blocks);
            AppendBlocks(collector, hf.Footer?.Blocks);
            AppendBlocks(collector, hf.FirstPageFooter?.Blocks);
        }

        private static void AppendContentControl(SearchTextCollector collector, ContentControlDto? cc)
        {
            if (cc == null) return;
            collector.Add(cc.Alias);
            collector.Add(cc.Tag);
        }

        private sealed class SearchTextCollector
        {
            private readonly HashSet<string> _seen = new(StringComparer.Ordinal);
            private readonly StringBuilder _sb = new();

            public void Add(string? value)
            {
                if (string.IsNullOrWhiteSpace(value)) return;
                var normalized = NormalizeSegment(value);
                if (normalized.Length == 0) return;

                if (_seen.Add(normalized))
                {
                    if (_sb.Length > 0)
                    {
                        _sb.Append('\n');
                    }
                    _sb.Append(normalized);
                }
            }

            public string Build() => _sb.ToString();

            private static string NormalizeSegment(string input)
            {
                var sb = new StringBuilder(input.Length);
                bool prevWs = true;
                foreach (var ch in input)
                {
                    if (char.IsWhiteSpace(ch))
                    {
                        if (!prevWs)
                        {
                            sb.Append(' ');
                            prevWs = true;
                        }
                    }
                    else
                    {
                        sb.Append(char.ToLowerInvariant(ch));
                        prevWs = false;
                    }
                }

                if (sb.Length > 0 && sb[sb.Length - 1] == ' ')
                {
                    sb.Length--;
                }

                return sb.ToString();
            }
        }
    }
}
