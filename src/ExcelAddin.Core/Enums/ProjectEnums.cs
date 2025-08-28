using System.ComponentModel;

namespace ExcelAddin.Core.Enums;

/// <summary>
/// Project status enum
/// </summary>
public enum ProjectStatus
{
    Planning,
    NotStarted,
    InProgress,
    OnHold,
    Completed,
    Cancelled
}

/// <summary>
/// Project type enum
/// </summary>
public enum ProjectType
{
    Construction,
    Software,
    Infrastructure,
    Research,
    Marketing,
    Other
}

/// <summary>
/// Cost status enum
/// </summary>
public enum CostStatus
{
    Planned,
    Approved,
    InProgress,
    Completed,
    Cancelled,
    Overdue
}

/// <summary>
/// Task status enum
/// </summary>
public enum TaskStatus
{
    NotStarted,
    InProgress,
    OnHold,
    Completed,
    Cancelled
}

/// <summary>
/// Task priority enum
/// </summary>
public enum TaskPriority
{
    Low,
    Medium,
    High,
    Critical
}

/// <summary>
/// Design status enum
/// </summary>
public enum DesignStatus
{
    Draft,
    UnderReview,
    Approved,
    Rejected,
    Final
}

/// <summary>
/// Template type enum
/// </summary>
public enum TemplateType
{
    ProjectInfo,
    ProjectDesign,
    ProjectCost,
    ProjectTask,
    Custom
}

/// <summary>
/// Database type enum
/// </summary>
public enum DatabaseType
{
    [Description("SQLite")]
    SQLite,

    [Description("MySQL")]
    MySQL,

    [Description("PostgreSQL")]
    PostgreSQL,

    [Description("SQL Server")]
    SQLServer
}

/// <summary>
/// User role enum
/// </summary>
public enum UserRole
{
    Admin,
    Manager,
    User,
    Viewer
}

/// <summary>
/// Settings category enum
/// </summary>
public enum SettingsCategory
{
    General,
    Database,
    UI,
    Security,
    Advanced
}

/// <summary>
/// Notification type enum
/// </summary>
public enum NotificationType
{
    Success,
    Information,
    Warning,
    Error
}