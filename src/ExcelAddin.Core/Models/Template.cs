using System.ComponentModel.DataAnnotations;
using System.Text.Json;
using ExcelAddin.Core.Enums;

namespace ExcelAddin.Core.Models;

/// <summary>
/// Template model - tương đương với Python template system
/// </summary>
public class Template
{
    public int Id { get; set; }

    [Required]
    [MaxLength(100)]
    public string Name { get; set; } = string.Empty;

    [MaxLength(500)]
    public string? Description { get; set; }

    public TemplateType Type { get; set; }

    [Required]
    public string Content { get; set; } = string.Empty;

    public bool IsActive { get; set; } = true;

    [MaxLength(100)]
    public string? CreatedBy { get; set; }

    public DateTime CreatedAt { get; set; } = DateTime.UtcNow;

    public DateTime UpdatedAt { get; set; } = DateTime.UtcNow;

    // Computed properties
    public TemplateConfiguration? Configuration
    {
        get
        {
            if (string.IsNullOrEmpty(Content)) return null;
            try
            {
                return JsonSerializer.Deserialize<TemplateConfiguration>(Content);
            }
            catch
            {
                return null;
            }
        }
        set
        {
            Content = value != null ? JsonSerializer.Serialize(value) : string.Empty;
        }
    }
}

/// <summary>
/// Template configuration - cấu hình chi tiết cho template
/// </summary>
public class TemplateConfiguration
{
    public string[] Headers { get; set; } = Array.Empty<string>();
    public object[][]? SampleData { get; set; }
    public TemplateFormatting? Formatting { get; set; }
    public Dictionary<string, object>? Options { get; set; }
}

/// <summary>
/// Template formatting - định dạng template
/// </summary>
public class TemplateFormatting
{
    public CellStyle? HeaderStyle { get; set; }
    public CellStyle? DataStyle { get; set; }
    public string? TableStyle { get; set; } = "TableStyleMedium2";
    public bool AutoFitColumns { get; set; } = true;
    public bool CreateAsTable { get; set; } = true;
}

/// <summary>
/// Cell style - định dạng ô
/// </summary>
public class CellStyle
{
    public bool Bold { get; set; }
    public string? BackgroundColor { get; set; }
    public string? FontColor { get; set; }
    public string? BorderStyle { get; set; }
    public int? FontSize { get; set; }
    public string? FontFamily { get; set; }
}

/// <summary>
/// Excel template - template cho Excel workbook
/// </summary>
public class ExcelTemplate
{
    public string Name { get; set; } = string.Empty;
    public TemplateType Type { get; set; }
    public string[] Headers { get; set; } = Array.Empty<string>();
    public object[][]? SampleData { get; set; }
    public TemplateFormatting? Formatting { get; set; }
    public string WorksheetName { get; set; } = string.Empty;
    public Dictionary<string, object>? Metadata { get; set; }
}

/// <summary>
/// Template options - tùy chọn khi tạo template
/// </summary>
public class TemplateOptions
{
    public bool IncludeSampleData { get; set; } = true;
    public bool ApplyFormatting { get; set; } = true;
    public bool CreateAsTable { get; set; } = true;
    public string? CustomTableStyle { get; set; }
    public Dictionary<string, object>? CustomOptions { get; set; }
}

/// <summary>
/// Worksheet data - dữ liệu từ worksheet
/// </summary>
public class WorksheetData
{
    public string Name { get; set; } = string.Empty;
    public string[] Headers { get; set; } = Array.Empty<string>();
    public object[][] Rows { get; set; } = Array.Empty<object[]>();
    public int RowCount => Rows.Length;
    public int ColumnCount => Headers.Length;
    public Dictionary<string, object>? Metadata { get; set; }
}