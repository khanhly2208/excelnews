using System.ComponentModel.DataAnnotations;
using ExcelAddin.Core.Enums;

namespace ExcelAddin.Core.Models;

/// <summary>
/// Database connection model - tương đương Python database connection
/// </summary>
public class DatabaseConnectionModel
{
    [Required]
    public DatabaseType DatabaseType { get; set; } = DatabaseType.PostgreSQL;

    [Required]
    [MaxLength(200)]
    public string Host { get; set; } = "localhost";

    [Range(1, 65535)]
    public int Port { get; set; } = 5432;

    [Required]
    [MaxLength(100)]
    public string Username { get; set; } = string.Empty;

    [Required]
    [MaxLength(100)]
    public string Password { get; set; } = string.Empty;

    [Required]
    [MaxLength(100)]
    public string DatabaseName { get; set; } = string.Empty;

    [Range(1, 300)]
    public int Timeout { get; set; } = 30;

    public bool UseMockDatabase { get; set; } = false;

    // Computed properties
    public string ConnectionString
    {
        get
        {
            return DatabaseType switch
            {
                DatabaseType.MySQL => $"Server={Host};Port={Port};Database={DatabaseName};Uid={Username};Pwd={Password};Connect Timeout={Timeout};",
                DatabaseType.PostgreSQL => $"Host={Host};Port={Port};Database={DatabaseName};Username={Username};Password={Password};Timeout={Timeout};",
                DatabaseType.SQLite => $"Data Source={DatabaseName}.db;Version=3;",
                DatabaseType.SQLServer => $"Server={Host},{Port};Database={DatabaseName};User Id={Username};Password={Password};Connection Timeout={Timeout};",
                _ => throw new NotSupportedException($"Database type {DatabaseType} is not supported")
            };
        }
    }

    public string DisplayName => $"{DatabaseType} - {Host}:{Port}/{DatabaseName}";

    public string ProviderName
    {
        get
        {
            return DatabaseType switch
            {
                DatabaseType.MySQL => "MySql.Data.MySqlClient",
                DatabaseType.PostgreSQL => "Npgsql",
                DatabaseType.SQLite => "System.Data.SQLite",
                DatabaseType.SQLServer => "Microsoft.Data.SqlClient",
                _ => throw new NotSupportedException($"Database type {DatabaseType} is not supported")
            };
        }
    }
}

/// <summary>
/// Operation result for database operations - để handle success/error
/// </summary>
public class OperationResult
{
    public bool IsSuccess { get; set; }
    public string Message { get; set; } = string.Empty;
    public Exception? Exception { get; set; }

    public static OperationResult Success(string message = "Operation completed successfully")
    {
        return new OperationResult { IsSuccess = true, Message = message };
    }

    public static OperationResult Failure(string message, Exception? exception = null)
    {
        return new OperationResult { IsSuccess = false, Message = message, Exception = exception };
    }
}

/// <summary>
/// Database configuration - tương đương Python database config
/// </summary>
public class DatabaseConfiguration
{
    public bool UseMockDatabase { get; set; } = false;
    public DatabaseType DatabaseType { get; set; } = DatabaseType.PostgreSQL;
    public string Host { get; set; } = "localhost";
    public int Port { get; set; } = 5432;
    public string Username { get; set; } = string.Empty;
    public string Password { get; set; } = string.Empty;
    public string DatabaseName { get; set; } = string.Empty;
    public int Timeout { get; set; } = 30;
    public int MaxRetries { get; set; } = 3;
    public bool AutoReconnect { get; set; } = true;
    public string? BackupDatabasePath { get; set; }
}

/// <summary>
/// Connection status - tương đương Python connection state
/// </summary>
public class ConnectionStatus
{
    public bool IsConnected { get; set; }
    public DatabaseType DatabaseType { get; set; }
    public string ConnectionString { get; set; } = string.Empty;
    public DateTime? LastConnectionTime { get; set; }
    public string? LastError { get; set; }
    public string? ServerVersion { get; set; }
    public DatabaseConnectionModel? ConnectionModel { get; set; }
    public TimeSpan? ConnectionDuration => LastConnectionTime.HasValue ? DateTime.UtcNow - LastConnectionTime.Value : null;
}

/// <summary>
/// Query result - tương đương Python execute_query result
/// </summary>
public class QueryResult
{
    public bool IsSuccess { get; set; }
    public string Message { get; set; } = string.Empty;
    public List<Dictionary<string, object>> Data { get; set; } = new();
    public List<string> Columns { get; set; } = new();
    public int RowsAffected { get; set; }
    public TimeSpan? ExecutionTime { get; set; }
    public string? Query { get; set; }
    public object[]? Parameters { get; set; }
}

/// <summary>
/// Database table information
/// </summary>
public class DatabaseTableInfo
{
    public string TableName { get; set; } = string.Empty;
    public string Schema { get; set; } = "public";
    public List<DatabaseColumnInfo> Columns { get; set; } = new();
    public int RowCount { get; set; }
    public string? Description { get; set; }
    public DateTime? CreatedDate { get; set; }
    public DateTime? ModifiedDate { get; set; }
}

/// <summary>
/// Database column information
/// </summary>
public class DatabaseColumnInfo
{
    public string ColumnName { get; set; } = string.Empty;
    public string DataType { get; set; } = string.Empty;
    public bool IsNullable { get; set; }
    public bool IsPrimaryKey { get; set; }
    public bool IsAutoIncrement { get; set; }
    public string? DefaultValue { get; set; }
    public int? MaxLength { get; set; }
    public int? Precision { get; set; }
    public int? Scale { get; set; }
    public string? Description { get; set; }
}

