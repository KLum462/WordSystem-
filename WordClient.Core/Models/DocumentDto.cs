using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;
using System.Text.Json.Serialization;

namespace WordClient.Core.Models
{
    public class DocumentDto
    {
        [StringLength(ValidationRules.MaxIdLength)]
        [RegularExpression(ValidationRules.SafeIdPattern, ErrorMessage = ValidationRules.SafeIdErrorMessage)]
        public string Id { get; set; } = string.Empty;

        [StringLength(ValidationRules.MaxTitleOrNameLength)]
        public string Title { get; set; } = string.Empty;

        public DocumentMetadataDto Metadata { get; set; } = new DocumentMetadataDto();
        public DocumentContentDto Content { get; set; } = new DocumentContentDto();
        public DocumentSettingsDto Settings { get; set; } = new DocumentSettingsDto();
    }

    public class DocumentMetadataDto
    {
        [StringLength(ValidationRules.MaxTitleOrNameLength)]
        public string Author { get; set; } = string.Empty;

        public string CreatedAt { get; set; } = string.Empty;

        [StringLength(ValidationRules.MaxDescriptionLength)]
        public string? Description { get; set; }

        public int? Version { get; set; } = 1;

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? TemplateSource { get; set; }
    }

    public class DocumentContentDto
    {
        /// <summary>
        /// When true, document generation does not prepend an automatic Heading1 from DocumentDto.Title
        /// because the document body already contains its own title page or heading blocks.
        /// </summary>
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? SuppressAutoTitle { get; set; }

        /// <summary>
        /// Ordered sequence of document body blocks (paragraphs, tables, TOC, page/section breaks).
        /// Preserves exact layout order for complex templates (e.g., GOST templates).
        /// </summary>
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public List<DocumentBlockDto>? Blocks { get; set; }

        /// <summary>
        /// Flat list of body paragraphs (kept for backward compatibility with legacy clients/tests).
        /// </summary>
        public List<ParagraphDto> Paragraphs { get; set; } = new List<ParagraphDto>();

        /// <summary>
        /// Flat list of body tables (kept for backward compatibility with legacy clients/tests).
        /// </summary>
        public List<TableDto> Tables { get; set; } = new List<TableDto>();
    }

    public class DocumentBlockDto
    {
        /// <summary>
        /// Block kind: "paragraph", "table", "toc", "pageBreak", "sectionBreak".
        /// </summary>
        public string Type { get; set; } = "paragraph";

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public ParagraphDto? Paragraph { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public TableDto? Table { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public TableOfContentsDto? Toc { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public SectionBreakDto? SectionBreak { get; set; }
    }

    public class ParagraphDto
    {
        public string Style { get; set; } = "Normal";
        public string Text { get; set; } = string.Empty;

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? OutlineLevel { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? Alignment { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? FirstLineIndentPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? LeftIndentPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? RightIndentPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? SpaceBeforePt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? SpaceAfterPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? LineSpacingMultiple { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? PageBreakBefore { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? KeepWithNext { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? IsEmpty { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public ParagraphListDto? ListNumbering { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public ContentControlDto? ContentControl { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public List<TextRunDto>? Runs { get; set; }
    }

    public class TextRunDto
    {
        public string Text { get; set; } = string.Empty;

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? FontName { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? FontSize { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? Bold { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? Italic { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? Underline { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? AllCaps { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? ColorHex { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? LetterSpacingPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? FieldCode { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? MathLatex { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? MathDisplay { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public EmbeddedImageDto? Image { get; set; }
    }

    public class EmbeddedImageDto
    {
        public string Name { get; set; } = string.Empty;
        public string ContentType { get; set; } = "image/jpeg";
        public string Base64Data { get; set; } = string.Empty;

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? WidthPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? HeightPt { get; set; }
    }

    public class ContentControlDto
    {
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? Alias { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? Tag { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? PlaceholderText { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? IsTemporary { get; set; }
    }

    public class ParagraphListDto
    {
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? ListKey { get; set; }

        public int Level { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? NumberFormat { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? LevelText { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? DisplayLabel { get; set; }
    }

    public class TableDto
    {
        public string Name { get; set; } = string.Empty;
        public List<List<string>> Rows { get; set; } = new List<List<string>>();

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? StyleName { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? Alignment { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? WidthPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public List<double>? ColumnWidthsPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public TableBordersDto? Borders { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? HasHeaderRow { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public List<TableRowDto>? StructuredRows { get; set; }
    }

    public class TableRowDto
    {
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? HeightPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? IsHeader { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? Alignment { get; set; }

        public List<TableCellDto> Cells { get; set; } = new List<TableCellDto>();
    }

    public class TableCellDto
    {
        public int ColSpan { get; set; } = 1;
        public int RowSpan { get; set; } = 1;

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? WidthPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? VerticalAlignment { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? ShadingHex { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public TableBordersDto? Borders { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public ContentControlDto? ContentControl { get; set; }

        public List<ParagraphDto> Paragraphs { get; set; } = new List<ParagraphDto>();
    }

    public class TableBordersDto
    {
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public BorderDto? Top { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public BorderDto? Bottom { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public BorderDto? Left { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public BorderDto? Right { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public BorderDto? InsideH { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public BorderDto? InsideV { get; set; }
    }

    public class BorderDto
    {
        public string Style { get; set; } = "single";

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? SizePt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? ColorHex { get; set; }
    }

    public class TableOfContentsDto
    {
        public int UpperHeadingLevel { get; set; } = 1;
        public int LowerHeadingLevel { get; set; } = 3;
        public bool UseHyperlinks { get; set; } = true;

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public List<string>? SampleEntries { get; set; }
    }

    public class SectionBreakDto
    {
        public string BreakType { get; set; } = "NextPage";

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public PageSetupDto? PageSetup { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public HeadersFootersDto? HeadersFooters { get; set; }
    }

    public class DocumentSettingsDto
    {
        public string Font { get; set; } = "Times New Roman";
        public int FontSize { get; set; } = 12;

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public PageSetupDto? PageSetup { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public HeadersFootersDto? HeadersFooters { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public List<StyleDefinitionDto>? Styles { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public TemplateStructureConfigDto? StructureConfig { get; set; }
    }

    public class PageSetupDto
    {
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? WidthPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? HeightPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? Orientation { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? MarginTopPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? MarginBottomPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? MarginLeftPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? MarginRightPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? HeaderDistancePt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? FooterDistancePt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? DifferentFirstPage { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? PageNumberFormat { get; set; }
    }

    public class HeadersFootersDto
    {
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public HeaderFooterContentDto? Header { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public HeaderFooterContentDto? FirstPageHeader { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public HeaderFooterContentDto? Footer { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public HeaderFooterContentDto? FirstPageFooter { get; set; }
    }

    public class HeaderFooterContentDto
    {
        public List<DocumentBlockDto> Blocks { get; set; } = new List<DocumentBlockDto>();

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? ShowPageNumber { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? PageNumberAlignment { get; set; }
    }

    public class StyleDefinitionDto
    {
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? Id { get; set; }

        public string Name { get; set; } = string.Empty;

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? BasedOn { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? OutlineLevel { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? FontName { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? FontSize { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? Bold { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? Italic { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? Underline { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? AllCaps { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? ColorHex { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? Alignment { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? FirstLineIndentPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? LeftIndentPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? RightIndentPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? SpaceBeforePt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? SpaceAfterPt { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public double? LineSpacingMultiple { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? PageBreakBefore { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? KeepWithNext { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public bool? KeepLinesTogether { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public ParagraphListDto? ListNumbering { get; set; }
    }

    public class TemplateStructureConfigDto
    {
        public List<TemplatePartitionDto> Partitions { get; set; } = new List<TemplatePartitionDto>();

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? PictureNumberingMode { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? TableNumberingMode { get; set; }

        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public int? FormulaNumberingMode { get; set; }
    }

    public class TemplatePartitionDto
    {
        public string Name { get; set; } = string.Empty;
        public bool IsRequired { get; set; }
    }
}
