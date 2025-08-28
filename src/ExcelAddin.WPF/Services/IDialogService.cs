using ExcelAddin.Core.Models;
using SystemTask = System.Threading.Tasks.Task;

namespace ExcelAddin.WPF.Services;

/// <summary>
/// Dialog service interface
/// </summary>
public interface IDialogService
{
    /// <summary>
    /// Show information message
    /// </summary>
    void ShowInfo(string message, string title = "Information");

    /// <summary>
    /// Show warning message
    /// </summary>
    void ShowWarning(string message, string title = "Warning");

    /// <summary>
    /// Show error message
    /// </summary>
    void ShowError(string message, string title = "Error");

    /// <summary>
    /// Show confirmation dialog
    /// </summary>
    System.Threading.Tasks.Task<bool> ShowConfirmationAsync(string message, string title = "Confirmation");

    /// <summary>
    /// Show input dialog
    /// </summary>
    System.Threading.Tasks.Task<string?> ShowInputDialogAsync(string message, string title = "Input", string defaultValue = "");

    /// <summary>
    /// Show file open dialog
    /// </summary>
    string? ShowOpenFileDialog(string filter = "All files (*.*)|*.*", string title = "Open File");

    /// <summary>
    /// Show file save dialog
    /// </summary>
    string? ShowSaveFileDialog(string filter = "All files (*.*)|*.*", string title = "Save File");

    /// <summary>
    /// Show database connection dialog
    /// </summary>
    System.Threading.Tasks.Task<DatabaseConnectionModel?> ShowDatabaseConnectionDialogAsync(DatabaseConnectionModel? currentConnection = null);

    /// <summary>
    /// Show settings dialog
    /// </summary>
    SystemTask ShowSettingsDialogAsync();
}