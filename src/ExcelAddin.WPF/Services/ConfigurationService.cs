using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;
using System.Text.Json;
using System.IO;
using ExcelAddin.Core.Models;
using ExcelAddin.Core.Enums;

namespace ExcelAddin.WPF.Services;

/// <summary>
/// Configuration service - tương đương Python config.py
/// </summary>
public class ConfigurationService : IConfigurationService
{
    private readonly ILogger<ConfigurationService> _logger;
    private readonly string _configFilePath;
    private Dictionary<string, object> _configData;
    private readonly object _lock = new();

    public ConfigurationService(ILogger<ConfigurationService> logger)
    {
        _logger = logger;
        _configFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "appsettings.json");
        _configData = new Dictionary<string, object>();
        LoadConfiguration();
    }

    /// <summary>
    /// Tạo cấu hình mặc định - tương đương create_default_config()
    /// </summary>
    public Dictionary<string, object> CreateDefaultConfiguration()
    {
        return new Dictionary<string, object>
        {
            ["Authentication"] = new Dictionary<string, object>
            {
                ["RememberSession"] = true,
                ["SessionFile"] = ".session",
                ["AutoLogin"] = false
            },
            ["Server"] = new Dictionary<string, object>
            {
                ["Host"] = "localhost",
                ["Port"] = 5000,
                ["Timeout"] = 30
            },
            ["Database"] = new Dictionary<string, object>
            {
                ["UseMockDatabase"] = true,
                ["DatabaseType"] = "postgresql",
                ["Host"] = "localhost",
                ["Port"] = "5432",
                ["Username"] = "postgres",
                ["Password"] = "",
                ["DatabaseName"] = "excel_addin",
                ["Timeout"] = 10
            },
            ["UI"] = new Dictionary<string, object>
            {
                ["ShowTooltips"] = true,
                ["Theme"] = "light"
            },
            ["Logging"] = new Dictionary<string, object>
            {
                ["Level"] = "Information",
                ["File"] = "addin.log",
                ["MaxSize"] = 1048576, // 1MB
                ["BackupCount"] = 5
            }
        };
    }

    /// <summary>
    /// Tải cấu hình - tương đương load_config()
    /// </summary>
    public void LoadConfiguration()
    {
        lock (_lock)
        {
            try
            {
                if (File.Exists(_configFilePath))
                {
                    var jsonString = File.ReadAllText(_configFilePath);
                    var config = JsonSerializer.Deserialize<Dictionary<string, object>>(jsonString);

                    if (config != null)
                    {
                        _configData = config;
                        _logger.LogInformation("Đã tải cấu hình từ {ConfigFile}", _configFilePath);
                        return;
                    }
                }

                _logger.LogWarning("Không tìm thấy file cấu hình, tạo cấu hình mặc định");
                _configData = CreateDefaultConfiguration();
                SaveConfiguration();
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Lỗi khi tải cấu hình, sử dụng cấu hình mặc định");
                _configData = CreateDefaultConfiguration();
            }
        }
    }

    /// <summary>
    /// Lưu cấu hình - tương đương save_config()
    /// </summary>
    public void SaveConfiguration()
    {
        lock (_lock)
        {
            try
            {
                var options = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    PropertyNamingPolicy = JsonNamingPolicy.CamelCase
                };

                var jsonString = JsonSerializer.Serialize(_configData, options);
                File.WriteAllText(_configFilePath, jsonString);

                _logger.LogInformation("Đã lưu cấu hình vào {ConfigFile}", _configFilePath);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Lỗi khi lưu cấu hình");
                throw;
            }
        }
    }

    /// <summary>
    /// Lấy giá trị cấu hình - tương đương config.get()
    /// </summary>
    public T? GetValue<T>(string key)
    {
        return GetValue<T>(key, default(T));
    }

    /// <summary>
    /// Lấy giá trị cấu hình với default value
    /// </summary>
    public T? GetValue<T>(string key, T? defaultValue = default)
    {
        lock (_lock)
        {
            try
            {
                var keys = key.Split(':');
                object? current = _configData;

                foreach (var k in keys)
                {
                    if (current is Dictionary<string, object> dict && dict.ContainsKey(k))
                    {
                        current = dict[k];
                    }
                    else
                    {
                        return defaultValue;
                    }
                }

                if (current == null)
                    return defaultValue;

                // Chuyển đổi kiểu dữ liệu
                if (current is JsonElement jsonElement)
                {
                    return JsonSerializer.Deserialize<T>(jsonElement.GetRawText());
                }

                if (typeof(T) == typeof(string))
                    return (T)(object)current.ToString()!;

                if (typeof(T) == typeof(int) && int.TryParse(current.ToString(), out var intValue))
                    return (T)(object)intValue;

                if (typeof(T) == typeof(bool) && bool.TryParse(current.ToString(), out var boolValue))
                    return (T)(object)boolValue;

                return (T)current;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Lỗi khi lấy giá trị cấu hình cho key: {Key}", key);
                return defaultValue;
            }
        }
    }

    /// <summary>
    /// Thiết lập giá trị cấu hình
    /// </summary>
    public async System.Threading.Tasks.Task SetValueAsync<T>(string key, T value)
    {
        await System.Threading.Tasks.Task.Run(() => SetValue(key, value));
    }

    /// <summary>
    /// Thiết lập giá trị cấu hình - sync version
    /// </summary>
    public void SetValue<T>(string key, T value)
    {
        lock (_lock)
        {
            try
            {
                var keys = key.Split(':');
                var current = _configData;

                for (int i = 0; i < keys.Length - 1; i++)
                {
                    if (!current.ContainsKey(keys[i]))
                    {
                        current[keys[i]] = new Dictionary<string, object>();
                    }
                    current = (Dictionary<string, object>)current[keys[i]];
                }

                current[keys[^1]] = value!;
                _logger.LogDebug("Đã thiết lập cấu hình {Key} = {Value}", key, value);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Lỗi khi thiết lập giá trị cấu hình cho key: {Key}", key);
                throw;
            }
        }
    }

    /// <summary>
    /// Kiểm tra key có tồn tại không
    /// </summary>
    public bool HasKey(string key)
    {
        lock (_lock)
        {
            try
            {
                var keys = key.Split(':');
                object? current = _configData;

                foreach (var k in keys)
                {
                    if (current is Dictionary<string, object> dict && dict.ContainsKey(k))
                    {
                        current = dict[k];
                    }
                    else
                    {
                        return false;
                    }
                }

                return true;
            }
            catch
            {
                return false;
            }
        }
    }

    /// <summary>
    /// Xóa key
    /// </summary>
    public async System.Threading.Tasks.Task RemoveKeyAsync(string key)
    {
        await System.Threading.Tasks.Task.Run(() =>
        {
            lock (_lock)
            {
                try
                {
                    var keys = key.Split(':');
                    if (keys.Length == 1)
                    {
                        _configData.Remove(key);
                    }
                    else
                    {
                        var current = _configData;
                        for (int i = 0; i < keys.Length - 1; i++)
                        {
                            if (current.ContainsKey(keys[i]) && current[keys[i]] is Dictionary<string, object> dict)
                            {
                                current = dict;
                            }
                            else
                            {
                                return; // Key path doesn't exist
                            }
                        }
                        current.Remove(keys[^1]);
                    }
                    _logger.LogDebug("Đã xóa key cấu hình: {Key}", key);
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Lỗi khi xóa key cấu hình: {Key}", key);
                }
            }
        });
    }

    /// <summary>
    /// Lấy đường dẫn file cấu hình
    /// </summary>
    public string GetConfigurationFilePath()
    {
        return _configFilePath;
    }

    /// <summary>
    /// Reload cấu hình từ file - async
    /// </summary>
    public async System.Threading.Tasks.Task ReloadAsync()
    {
        await System.Threading.Tasks.Task.Run(() => ReloadConfiguration());
    }

    /// <summary>
    /// Lưu cấu hình - async
    /// </summary>
    public async System.Threading.Tasks.Task SaveAsync()
    {
        await System.Threading.Tasks.Task.Run(() => SaveConfiguration());
    }

    /// <summary>
    /// Reset về cấu hình mặc định - async
    /// </summary>
    public async System.Threading.Tasks.Task ResetToDefaultAsync()
    {
        await System.Threading.Tasks.Task.Run(() => ResetToDefault());
    }

    /// <summary>
    /// Lưu cấu hình database - async
    /// </summary>
    public async System.Threading.Tasks.Task SaveDatabaseConfigurationAsync(DatabaseConfiguration config)
    {
        await System.Threading.Tasks.Task.Run(() => SetDatabaseConfiguration(config));
    }

    /// <summary>
    /// Lấy cấu hình database - tương đương config.get('database')
    /// </summary>
    public DatabaseConfiguration GetDatabaseConfiguration()
    {
        try
        {
            var dbConfig = GetValue<Dictionary<string, object>>("Database");

            if (dbConfig == null)
            {
                _logger.LogWarning("Cấu hình database không tồn tại, sử dụng cấu hình mặc định");
                return new DatabaseConfiguration();
            }

            return new DatabaseConfiguration
            {
                UseMockDatabase = GetValue("Database:UseMockDatabase", false),
                DatabaseType = Enum.Parse<DatabaseType>(GetValue("Database:DatabaseType", "PostgreSQL")!, true),
                Host = GetValue("Database:Host", "localhost")!,
                Port = GetValue("Database:Port", 5432),
                Username = GetValue("Database:Username", "postgres")!,
                Password = GetValue("Database:Password", "")!,
                DatabaseName = GetValue("Database:DatabaseName", "excel_addin")!,
                Timeout = GetValue("Database:Timeout", 30),
                MaxRetries = GetValue("Database:MaxRetries", 3),
                AutoReconnect = GetValue("Database:AutoReconnect", true)
            };
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Lỗi khi lấy cấu hình database");
            return new DatabaseConfiguration();
        }
    }

    /// <summary>
    /// Lưu cấu hình database
    /// </summary>
    public void SetDatabaseConfiguration(DatabaseConfiguration config)
    {
        try
        {
            SetValue("Database:UseMockDatabase", config.UseMockDatabase);
            SetValue("Database:DatabaseType", config.DatabaseType.ToString());
            SetValue("Database:Host", config.Host);
            SetValue("Database:Port", config.Port);
            SetValue("Database:Username", config.Username);
            SetValue("Database:Password", config.Password);
            SetValue("Database:DatabaseName", config.DatabaseName);
            SetValue("Database:Timeout", config.Timeout);
            SetValue("Database:MaxRetries", config.MaxRetries);
            SetValue("Database:AutoReconnect", config.AutoReconnect);

            SaveConfiguration();
            _logger.LogInformation("Đã lưu cấu hình database");
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Lỗi khi lưu cấu hình database");
            throw;
        }
    }

    /// <summary>
    /// Reset cấu hình về mặc định
    /// </summary>
    public void ResetToDefault()
    {
        lock (_lock)
        {
            _configData = CreateDefaultConfiguration();
            SaveConfiguration();
            _logger.LogInformation("Đã reset cấu hình về mặc định");
        }
    }

    /// <summary>
    /// Reload cấu hình từ file
    /// </summary>
    public void ReloadConfiguration()
    {
        LoadConfiguration();
        _logger.LogInformation("Đã reload cấu hình");
    }

    /// <summary>
    /// Kiểm tra cấu hình có hợp lệ không
    /// </summary>
    public bool ValidateConfiguration()
    {
        try
        {
            var dbConfig = GetDatabaseConfiguration();

            // Kiểm tra các trường bắt buộc
            if (string.IsNullOrEmpty(dbConfig.Host))
            {
                _logger.LogError("Database host không được để trống");
                return false;
            }

            if (dbConfig.Port <= 0 || dbConfig.Port > 65535)
            {
                _logger.LogError("Database port không hợp lệ: {Port}", dbConfig.Port);
                return false;
            }

            if (string.IsNullOrEmpty(dbConfig.DatabaseName) && !dbConfig.UseMockDatabase)
            {
                _logger.LogError("Database name không được để trống");
                return false;
            }

            return true;
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Lỗi khi validate cấu hình");
            return false;
        }
    }

    /// <summary>
    /// Lấy toàn bộ cấu hình
    /// </summary>
    public Dictionary<string, object> GetAllConfiguration()
    {
        lock (_lock)
        {
            return new Dictionary<string, object>(_configData);
        }
    }
}