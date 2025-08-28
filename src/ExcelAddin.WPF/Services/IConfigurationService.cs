using ExcelAddin.Core.Models;
using SystemTask = System.Threading.Tasks.Task;

namespace ExcelAddin.WPF.Services;

/// <summary>
/// Configuration service interface
/// </summary>
public interface IConfigurationService
{
    /// <summary>
    /// Get database configuration
    /// </summary>
    DatabaseConfiguration GetDatabaseConfiguration();

    /// <summary>
    /// Save database configuration
    /// </summary>
    SystemTask SaveDatabaseConfigurationAsync(DatabaseConfiguration config);

    /// <summary>
    /// Get configuration value by key
    /// </summary>
    T? GetValue<T>(string key);

    /// <summary>
    /// Set configuration value
    /// </summary>
    SystemTask SetValueAsync<T>(string key, T value);

    /// <summary>
    /// Check if key exists
    /// </summary>
    bool HasKey(string key);

    /// <summary>
    /// Remove configuration key
    /// </summary>
    SystemTask RemoveKeyAsync(string key);

    /// <summary>
    /// Get configuration file path
    /// </summary>
    string GetConfigurationFilePath();

    /// <summary>
    /// Reload configuration from file
    /// </summary>
    SystemTask ReloadAsync();

    /// <summary>
    /// Save configuration to file
    /// </summary>
    SystemTask SaveAsync();

    /// <summary>
    /// Reset to default configuration
    /// </summary>
    SystemTask ResetToDefaultAsync();
}