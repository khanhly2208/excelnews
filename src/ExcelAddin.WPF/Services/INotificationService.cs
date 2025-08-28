using ExcelAddin.Core.Enums;

namespace ExcelAddin.WPF.Services;

/// <summary>
/// Notification service interface
/// </summary>
public interface INotificationService
{
    /// <summary>
    /// Show success notification
    /// </summary>
    void ShowSuccess(string message, string title = "Success");

    /// <summary>
    /// Show information notification
    /// </summary>
    void ShowInfo(string message, string title = "Information");

    /// <summary>
    /// Show warning notification
    /// </summary>
    void ShowWarning(string message, string title = "Warning");

    /// <summary>
    /// Show error notification
    /// </summary>
    void ShowError(string message, string title = "Error");

    /// <summary>
    /// Show notification with type
    /// </summary>
    void ShowNotification(string message, string title, NotificationType type);

    /// <summary>
    /// Show notification with type and duration
    /// </summary>
    void ShowNotification(string message, string title, NotificationType type, TimeSpan duration);

    /// <summary>
    /// Clear all notifications
    /// </summary>
    void ClearAll();
}