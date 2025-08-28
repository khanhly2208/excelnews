using System;
using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace ExcelAddin.VBA
{
    /// <summary>
    /// Database Credentials Manager - tương đương Python config.py
    /// Manages saving/loading database connection credentials
    /// </summary>
    public static class DatabaseCredentialsManager
    {
        private static readonly string ConfigFilePath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "ExcelAddin_CSharp",
            "database_credentials.json"
        );

        /// <summary>
        /// Database credentials model
        /// </summary>
        public class DatabaseCredentials
        {
            public string DatabaseType { get; set; } = "PostgreSQL";
            public string Host { get; set; } = "localhost";
            public string Port { get; set; } = "5432";
            public string DatabaseName { get; set; } = "excel_addin";
            public string Username { get; set; } = "postgres";

            [JsonIgnore] // Don't save password to JSON for security
            public string Password { get; set; } = "";

            public bool RememberCredentials { get; set; } = true;
            public DateTime LastSaved { get; set; } = DateTime.Now;
        }

        /// <summary>
        /// Save database credentials - tương đương Python config.save_config()
        /// </summary>
        public static bool SaveCredentials(DatabaseCredentials credentials)
        {
            try
            {
                // Create directory if not exists
                var directory = Path.GetDirectoryName(ConfigFilePath);
                if (!Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                // Only save if user wants to remember credentials
                if (!credentials.RememberCredentials)
                {
                    // Delete existing file if user unchecked remember
                    if (File.Exists(ConfigFilePath))
                    {
                        File.Delete(ConfigFilePath);
                    }
                    return true;
                }

                // Update last saved time
                credentials.LastSaved = DateTime.Now;

                // Serialize to JSON with indentation
                var options = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    PropertyNamingPolicy = JsonNamingPolicy.CamelCase
                };

                var json = JsonSerializer.Serialize(credentials, options);
                File.WriteAllText(ConfigFilePath, json);

                return true;
            }
            catch (Exception ex)
            {
                // Log error but don't throw - credentials saving is not critical
                System.Diagnostics.Debug.WriteLine($"Error saving credentials: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Load database credentials - tương đương Python config.load_config()
        /// </summary>
        public static DatabaseCredentials LoadCredentials()
        {
            try
            {
                if (!File.Exists(ConfigFilePath))
                {
                    // Return default credentials if no file exists
                    return new DatabaseCredentials();
                }

                var json = File.ReadAllText(ConfigFilePath);

                var options = new JsonSerializerOptions
                {
                    PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
                    PropertyNameCaseInsensitive = true
                };

                var credentials = JsonSerializer.Deserialize<DatabaseCredentials>(json, options);

                // Ensure we have valid credentials
                if (credentials == null)
                {
                    return new DatabaseCredentials();
                }

                // Don't load password from file for security - user must enter it each time
                credentials.Password = "";

                return credentials;
            }
            catch (Exception ex)
            {
                // Log error and return defaults
                System.Diagnostics.Debug.WriteLine($"Error loading credentials: {ex.Message}");
                return new DatabaseCredentials();
            }
        }

        /// <summary>
        /// Check if credentials file exists and is recent
        /// </summary>
        public static bool HasSavedCredentials()
        {
            try
            {
                if (!File.Exists(ConfigFilePath))
                    return false;

                var credentials = LoadCredentials();

                // Check if credentials are recent (within 30 days)
                var daysSinceLastSave = (DateTime.Now - credentials.LastSaved).TotalDays;
                return daysSinceLastSave <= 30;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// Clear saved credentials - tương đương Python sign_out()
        /// </summary>
        public static bool ClearCredentials()
        {
            try
            {
                if (File.Exists(ConfigFilePath))
                {
                    File.Delete(ConfigFilePath);
                }
                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error clearing credentials: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Get config file info for debugging
        /// </summary>
        public static string GetConfigInfo()
        {
            try
            {
                if (!File.Exists(ConfigFilePath))
                    return "No credentials file found";

                var fileInfo = new FileInfo(ConfigFilePath);
                var credentials = LoadCredentials();

                return $"Config file: {ConfigFilePath}\n" +
                       $"Last modified: {fileInfo.LastWriteTime}\n" +
                       $"Database Type: {credentials.DatabaseType}\n" +
                       $"Host: {credentials.Host}:{credentials.Port}\n" +
                       $"Database: {credentials.DatabaseName}\n" +
                       $"Username: {credentials.Username}\n" +
                       $"Remember: {credentials.RememberCredentials}";
            }
            catch (Exception ex)
            {
                return $"Error reading config: {ex.Message}";
            }
        }
    }
}