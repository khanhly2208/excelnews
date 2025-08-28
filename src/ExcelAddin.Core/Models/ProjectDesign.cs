using System.ComponentModel.DataAnnotations;
using ExcelAddin.Core.Enums;

namespace ExcelAddin.Core.Models;

/// <summary>
/// Domain model cho ProjectDesign - thiết kế dự án
/// </summary>
public class ProjectDesign
{
    public int Id { get; set; }

    [Required]
    [MaxLength(200)]
    public string Name { get; set; } = string.Empty;

    [MaxLength(100)]
    public string Version { get; set; } = "1.0";

    [MaxLength(500)]
    public string? Description { get; set; }

    public DesignStatus Status { get; set; } = DesignStatus.Draft;

    [MaxLength(200)]
    public string? Designer { get; set; }

    public DateTime CreatedDate { get; set; } = DateTime.Now;

    public DateTime? ReviewDate { get; set; }

    public DateTime? ApprovalDate { get; set; }

    [MaxLength(200)]
    public string? Reviewer { get; set; }

    [MaxLength(200)]
    public string? Approver { get; set; }

    [MaxLength(200)]
    public string? ApprovedBy { get; set; }

    [MaxLength(1000)]
    public string? ReviewComments { get; set; }

    [MaxLength(500)]
    public string? FilePath { get; set; }

    [MaxLength(100)]
    public string? FileType { get; set; } // CAD, PDF, IMAGE, etc.

    public long FileSize { get; set; } = 0; // in bytes

    [MaxLength(500)]
    public string? Notes { get; set; }

    public DateTime CreatedAt { get; set; } = DateTime.Now;

    public DateTime UpdatedAt { get; set; } = DateTime.Now;

    // Foreign key
    public int ProjectId { get; set; }
    public virtual Project Project { get; set; } = null!;

    // Computed properties
    public bool IsApproved => Status == DesignStatus.Approved;

    public bool IsRejected => Status == DesignStatus.Rejected;

    public bool IsUnderReview => Status == DesignStatus.UnderReview;

    public bool HasFile => !string.IsNullOrEmpty(FilePath);

    public string FormattedFileSize
    {
        get
        {
            if (FileSize == 0) return "0 B";
            string[] sizes = { "B", "KB", "MB", "GB" };
            int order = 0;
            double size = FileSize;
            while (size >= 1024 && order < sizes.Length - 1)
            {
                order++;
                size /= 1024;
            }
            return $"{size:0.##} {sizes[order]}";
        }
    }

    public int DaysSinceCreated => (DateTime.Now - CreatedDate).Days;

    public int DaysSinceReview => ReviewDate.HasValue ? (DateTime.Now - ReviewDate.Value).Days : 0;
}