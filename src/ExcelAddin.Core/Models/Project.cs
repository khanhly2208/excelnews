using System.ComponentModel.DataAnnotations;
using ExcelAddin.Core.Enums;

namespace ExcelAddin.Core.Models;

/// <summary>
/// Domain model cho Project - tương đương với Python project models
/// </summary>
public class Project
{
    public int Id { get; set; }

    [Required]
    [MaxLength(200)]
    public string Name { get; set; } = string.Empty;

    [Required]
    [MaxLength(50)]
    public string Code { get; set; } = string.Empty;

    [MaxLength(1000)]
    public string? Description { get; set; }

    public DateTime CreatedDate { get; set; } = DateTime.Now;

    public DateTime? StartDate { get; set; }

    public DateTime? EndDate { get; set; }

    public ProjectStatus Status { get; set; } = ProjectStatus.Planning;

    [MaxLength(100)]
    public string? ResponsiblePerson { get; set; }

    public decimal Budget { get; set; } = 0;

    public decimal ActualCost { get; set; } = 0;

    [MaxLength(500)]
    public string? Notes { get; set; }

    [MaxLength(200)]
    public string? Owner { get; set; }

    [MaxLength(200)]
    public string? Location { get; set; }

    public decimal Area { get; set; } = 0;

    public ProjectType Type { get; set; } = ProjectType.Other;

    public DateTime CreatedAt { get; set; } = DateTime.Now;

    public DateTime UpdatedAt { get; set; } = DateTime.Now;

    // Navigation properties
    public virtual ICollection<ProjectTask> Tasks { get; set; } = new List<ProjectTask>();
    public virtual ICollection<ProjectTask> ProjectTasks { get; set; } = new List<ProjectTask>();
    public virtual ICollection<ProjectDesign> ProjectDesigns { get; set; } = new List<ProjectDesign>();
    public virtual ICollection<ProjectCost> Costs { get; set; } = new List<ProjectCost>();

    // Add Designs navigation property for DbContext
    public virtual ICollection<ProjectDesign> Designs { get; set; } = new List<ProjectDesign>();

    // Computed properties
    public decimal Progress
    {
        get
        {
            if (!Tasks.Any()) return 0;
            var completedTasks = Tasks.Count(t => t.Status == Enums.TaskStatus.Completed);
            return (decimal)completedTasks / Tasks.Count * 100;
        }
    }

    public bool IsOverdue => EndDate.HasValue && EndDate < DateTime.Now && Status != ProjectStatus.Completed;

    public decimal RemainingBudget => Budget - ActualCost;

    public bool IsOverBudget => ActualCost > Budget;

    public int TotalTasks => Tasks.Count;

    public int CompletedTasks => Tasks.Count(t => t.Status == Enums.TaskStatus.Completed);

    public int PendingTasks => Tasks.Count(t => t.Status == Enums.TaskStatus.InProgress || t.Status == Enums.TaskStatus.NotStarted);
}

/// <summary>
/// Domain model cho ProjectCost - chi phí của project
/// </summary>
public class ProjectCost
{
    public int Id { get; set; }

    [Required]
    [MaxLength(200)]
    public string Category { get; set; } = string.Empty;

    [Required]
    [MaxLength(500)]
    public string Description { get; set; } = string.Empty;

    public decimal Amount { get; set; }

    public DateTime Date { get; set; } = DateTime.Now;

    [MaxLength(100)]
    public string? Vendor { get; set; }

    [MaxLength(500)]
    public string? Notes { get; set; }

    public CostStatus Status { get; set; } = CostStatus.Planned;

    public decimal PlannedAmount { get; set; } = 0;

    public decimal ActualAmount { get; set; } = 0;

    [MaxLength(200)]
    public string? ResponsiblePerson { get; set; }

    public DateTime CreatedAt { get; set; } = DateTime.Now;

    public DateTime UpdatedAt { get; set; } = DateTime.Now;

    // Foreign key
    public int ProjectId { get; set; }
    public virtual Project Project { get; set; } = null!;

    // Computed properties
    public bool IsExpense => Amount > 0;
    public bool IsIncome => Amount < 0;
    public string FormattedAmount => Amount.ToString("C");
}

/// <summary>
/// Domain model cho User - tương đương với Python user models
/// </summary>
public class User
{
    public int Id { get; set; }

    [Required]
    [MaxLength(100)]
    public string Username { get; set; } = string.Empty;

    [Required]
    [MaxLength(200)]
    public string Email { get; set; } = string.Empty;

    [MaxLength(100)]
    public string? FullName { get; set; }

    [MaxLength(50)]
    public string? Department { get; set; }

    public UserRole Role { get; set; } = UserRole.User;

    public bool IsActive { get; set; } = true;

    public DateTime CreatedDate { get; set; } = DateTime.Now;

    public DateTime? LastLoginDate { get; set; }

    // Navigation properties
    public virtual ICollection<Project> Projects { get; set; } = new List<Project>();

    // Computed properties
    public string DisplayName => !string.IsNullOrEmpty(FullName) ? FullName : Username;
    public bool IsAdmin => Role == UserRole.Admin;
    public bool IsManager => Role == UserRole.Manager || Role == UserRole.Admin;
}

/// <summary>
/// Domain model cho Settings - cấu hình ứng dụng
/// </summary>
public class Settings
{
    public int Id { get; set; }

    [Required]
    [MaxLength(100)]
    public string Key { get; set; } = string.Empty;

    [Required]
    public string Value { get; set; } = string.Empty;

    [MaxLength(500)]
    public string? Description { get; set; }

    public SettingsCategory Category { get; set; } = SettingsCategory.General;

    public bool IsReadOnly { get; set; } = false;

    public DateTime LastModified { get; set; } = DateTime.Now;

    [MaxLength(100)]
    public string? ModifiedBy { get; set; }
}