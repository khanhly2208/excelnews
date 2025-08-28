using System.ComponentModel.DataAnnotations;
using ExcelAddin.Core.Enums;

namespace ExcelAddin.Core.Models;

/// <summary>
/// Domain model cho ProjectTask - nhiệm vụ chi tiết của dự án
/// </summary>
public class ProjectTask
{
    public int Id { get; set; }

    [Required]
    [MaxLength(200)]
    public string Name { get; set; } = string.Empty;

    [MaxLength(500)]
    public string? Description { get; set; }

    public DateTime? StartDate { get; set; }

    public DateTime? EndDate { get; set; }

    public Enums.TaskStatus Status { get; set; } = Enums.TaskStatus.NotStarted;

    [MaxLength(100)]
    public string? ResponsiblePerson { get; set; }

    public decimal Progress { get; set; } = 0;

    [MaxLength(500)]
    public string? Notes { get; set; }

    public int Priority { get; set; } = 1; // 1-5 scale

    public decimal EstimatedHours { get; set; } = 0;

    public decimal ActualHours { get; set; } = 0;

    public DateTime CreatedAt { get; set; } = DateTime.Now;

    public DateTime UpdatedAt { get; set; } = DateTime.Now;

    // Foreign key
    public int ProjectId { get; set; }
    public virtual Project Project { get; set; } = null!;

    // Computed properties
    public bool IsOverdue => EndDate.HasValue && EndDate < DateTime.Now && Status != Enums.TaskStatus.Completed;

    public TimeSpan? Duration => StartDate.HasValue && EndDate.HasValue ? EndDate - StartDate : null;

    public int DaysRemaining
    {
        get
        {
            if (!EndDate.HasValue) return 0;
            var remaining = EndDate.Value - DateTime.Now;
            return remaining.Days > 0 ? remaining.Days : 0;
        }
    }

    public bool IsHighPriority => Priority >= 4;

    public decimal ProgressPercentage => Math.Min(Progress, 100);

    public string FormattedDuration => Duration?.ToString(@"dd\.hh\:mm") ?? "N/A";
}