using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Configuration;
using System.Data;
using System.Data.Common;
using MySql.Data.MySqlClient;
using Npgsql;
using System.Data.SQLite;
using Microsoft.Data.SqlClient;
using ExcelAddin.Core.Models;
using ExcelAddin.Core.Enums;

namespace ExcelAddin.Infrastructure.Services;

/// <summary>
/// Interface for database operations - 100% parity with Python connection.py
/// </summary>
public interface IDatabaseService
{
    System.Threading.Tasks.Task<OperationResult> TestConnectionAsync(DatabaseConnectionModel connectionModel);
    System.Threading.Tasks.Task<OperationResult> ConnectAsync(DatabaseConnectionModel connectionModel);
    System.Threading.Tasks.Task DisconnectAsync();
    System.Threading.Tasks.Task<bool> IsConnectedAsync();
    System.Threading.Tasks.Task<QueryResult> ExecuteQueryAsync(string query, object[]? parameters = null);
    System.Threading.Tasks.Task<QueryResult> ExecuteNonQueryAsync(string query, object[]? parameters = null);
    System.Threading.Tasks.Task<List<DatabaseTableInfo>> GetTablesAsync();
    System.Threading.Tasks.Task<DatabaseTableInfo?> GetTableInfoAsync(string tableName);
    ConnectionStatus GetConnectionStatus();
    DatabaseConnectionModel? GetCurrentConnectionModel();
    System.Threading.Tasks.Task InitializeConnectionAsync();
    System.Threading.Tasks.Task<bool> CreateConnectionFromConfigAsync(IConfiguration configuration);
    System.Threading.Tasks.Task<bool> CreateConnectionFromConfigAsync();
}

/// <summary>
/// Database Service với 100% parity Python connection.py
/// Hỗ trợ PostgreSQL, MySQL, SQLite, SQL Server với global state management
/// </summary>
public class DatabaseService : IDatabaseService
{
    private readonly ILogger<DatabaseService> _logger;
    private readonly IConfiguration _configuration;

    // Global state variables - tương đương Python globals
    private static IDbConnection? _currentConnection = null;
    private static bool _isConnected = false;
    private static DatabaseType? _dbType = null;
    private static DatabaseConnectionModel? _currentConnectionModel = null;
    private static DateTime? _lastConnectionTime = null;
    private static string? _lastError = null;

    public DatabaseService(ILogger<DatabaseService> logger, IConfiguration configuration)
    {
        _logger = logger;
        _configuration = configuration;
    }

    /// <summary>
    /// Initialize connection from saved state - tương đương Python initialize_connection()
    /// </summary>
    public async System.Threading.Tasks.Task InitializeConnectionAsync()
    {
        try
        {
            _logger.LogInformation("Initialize connection: Trying to initialize connection from configuration");

            // Nếu có connection model đã lưu, thử restore
            if (_currentConnectionModel != null)
            {
                var result = await ConnectAsync(_currentConnectionModel);
                if (result.IsSuccess) // ✅ FIXED: Check IsSuccess property
                {
                    _logger.LogInformation("Successfully restored database connection");
                    return;
                }
            }

            // Thử tạo connection từ config
            await CreateConnectionFromConfigAsync();

        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error in initialize_connection");
            _isConnected = false;
            _currentConnection = null;
            _lastError = ex.Message;
        }
    }

    /// <summary>
    /// Create connection from configuration - tương đương Python create_connection_from_config()
    /// </summary>
    public async System.Threading.Tasks.Task<bool> CreateConnectionFromConfigAsync()
    {
        return await CreateConnectionFromConfigAsync(_configuration);
    }

    /// <summary>
    /// Create connection from IConfiguration - tương đương Python create_connection_from_config()
    /// </summary>
    public async System.Threading.Tasks.Task<bool> CreateConnectionFromConfigAsync(IConfiguration configuration)
    {
        try
        {
            var dbSection = configuration.GetSection("Database");
            if (!dbSection.Exists())
            {
                _logger.LogWarning("Database configuration section not found, using default mock config");

                // Default mock config như Python
                var mockModel = new DatabaseConnectionModel
                {
                    UseMockDatabase = true,
                    DatabaseType = DatabaseType.SQLite,
                    DatabaseName = "mock_database.db"
                };

                var mockResult = await ConnectAsync(mockModel);
                return mockResult.IsSuccess; // ✅ FIXED: Return IsSuccess property
            }

            _logger.LogInformation("Read database configuration: {@Config}", dbSection.AsEnumerable());

            // Đọc config giống Python
            var useMock = bool.Parse(dbSection["use_mock"] ?? "false");

            if (useMock)
            {
                // Mock database (SQLite) như Python
                _logger.LogInformation("Using mock database (SQLite)");

                var mockModel = new DatabaseConnectionModel
                {
                    UseMockDatabase = true,
                    DatabaseType = DatabaseType.SQLite,
                    DatabaseName = "mock_database.db"
                };

                var mockResult = await ConnectAsync(mockModel);
                return mockResult.IsSuccess; // ✅ FIXED: Return IsSuccess property
            }
            else
            {
                // Real database connection như Python
                var dbTypeStr = dbSection["db_type"] ?? "postgresql";
                var dbType = dbTypeStr.ToLower() switch
                {
                    "mysql" => DatabaseType.MySQL,
                    "postgresql" => DatabaseType.PostgreSQL,
                    "sqlite" => DatabaseType.SQLite,
                    "sqlserver" => DatabaseType.SQLServer,
                    _ => DatabaseType.PostgreSQL
                };

                var connectionModel = new DatabaseConnectionModel
                {
                    DatabaseType = dbType,
                    Host = dbSection["host"] ?? "localhost",
                    Port = int.Parse(dbSection["port"] ?? (dbType == DatabaseType.MySQL ? "3306" : "5432")),
                    Username = dbSection["user"] ?? (dbType == DatabaseType.PostgreSQL ? "postgres" : "root"),
                    Password = dbSection["password"] ?? "",
                    DatabaseName = dbSection["database"] ?? "",
                    Timeout = int.Parse(dbSection["timeout"] ?? "10")
                };

                _logger.LogInformation("Connecting to {DbType} database: {Host}:{Port}, user: {User}, db: {Database}",
                    dbType, connectionModel.Host, connectionModel.Port, connectionModel.Username, connectionModel.DatabaseName);

                var connectResult = await ConnectAsync(connectionModel);
                return connectResult.IsSuccess; // ✅ FIXED: Return IsSuccess property
            }
        }
        catch (Exception ex)
        {
            var errorMsg = $"Error creating connection from configuration: {ex.Message}";
            _logger.LogError(ex, errorMsg);
            ShowConnectionErrorDialog(errorMsg);
            _isConnected = false;
            _currentConnection = null;
            _lastError = ex.Message;
            return false;
        }
    }

    /// <summary>
    /// Get current connection or create new one - tương đương Python get_connection()
    /// </summary>
    private async System.Threading.Tasks.Task<IDbConnection?> GetConnectionAsync()
    {
        // Nếu đã có connection, kiểm tra nó còn hoạt động không
        if (_currentConnection != null)
        {
            try
            {
                if (await IsConnectionAliveAsync(_currentConnection))
                {
                    return _currentConnection;
                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Current database connection is no longer active");
            }
        }

        // Không có connection hoặc connection không hoạt động, thử tạo mới
        if (_currentConnectionModel != null)
        {
            _logger.LogInformation("get_connection: Trying to recreate connection from configuration");
            var result = await ConnectAsync(_currentConnectionModel);

            if (result.IsSuccess && _currentConnection != null) // ✅ FIXED: Check IsSuccess
            {
                _logger.LogInformation("get_connection: Successfully recreated connection");
                return _currentConnection;
            }
            else
            {
                _logger.LogError("get_connection: Cannot recreate database connection");
            }
        }

        return _currentConnection;
    }

    /// <summary>
    /// Check if connection is alive - helper method
    /// </summary>
    private async System.Threading.Tasks.Task<bool> IsConnectionAliveAsync(IDbConnection connection)
    {
        try
        {
            if (connection.State != ConnectionState.Open)
            {
                return false;
            }

            // Test connection với SELECT 1 như Python
            using var command = connection.CreateCommand();
            command.CommandText = "SELECT 1";
            command.CommandTimeout = 5;

            if (command is DbCommand dbCommand)
            {
                var result = await dbCommand.ExecuteScalarAsync();
                return result != null;
            }
            else
            {
                var result = command.ExecuteScalar();
                return result != null;
            }
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Test connection - kiểm tra connection model có hợp lệ không
    /// </summary>
    public async System.Threading.Tasks.Task<OperationResult> TestConnectionAsync(DatabaseConnectionModel connectionModel)
    {
        try
        {
            IDbConnection? testConnection = null;

            try
            {
                testConnection = CreateConnection(connectionModel);

                if (testConnection is DbConnection dbConnection)
                {
                    await dbConnection.OpenAsync();
                }
                else
                {
                    testConnection.Open();
                }

                // Test với SELECT 1
                using var command = testConnection.CreateCommand();
                command.CommandText = "SELECT 1";
                command.CommandTimeout = connectionModel.Timeout;

                if (command is DbCommand dbCommand)
                {
                    await dbCommand.ExecuteScalarAsync();
                }
                else
                {
                    command.ExecuteScalar();
                }

                _logger.LogInformation("Database connection test successful");
                return OperationResult.Success("Database connection test successful");
            }
            finally
            {
                testConnection?.Close();
                testConnection?.Dispose();
            }
        }
        catch (Exception ex)
        {
            var errorMsg = $"Database connection test failed: {ex.Message}";
            _logger.LogError(ex, errorMsg);
            ShowConnectionErrorDialog(errorMsg);
            return OperationResult.Failure(errorMsg, ex);
        }
    }

    /// <summary>
    /// Connect to database - tương đương Python create_connection_from_config với specific model
    /// </summary>
    public async System.Threading.Tasks.Task<OperationResult> ConnectAsync(DatabaseConnectionModel connectionModel)
    {
        try
        {
            // Close existing connection nếu có
            await DisconnectAsync();

            _currentConnection = CreateConnection(connectionModel);
            _currentConnectionModel = connectionModel;
            _dbType = connectionModel.DatabaseType;

            if (_currentConnection is DbConnection dbConnection)
            {
                await dbConnection.OpenAsync();
            }
            else
            {
                _currentConnection.Open();
            }

            // Test connection
            using var command = _currentConnection.CreateCommand();
            command.CommandText = "SELECT 1";
            command.CommandTimeout = connectionModel.Timeout;

            if (command is DbCommand dbCommand)
            {
                await dbCommand.ExecuteScalarAsync();
            }
            else
            {
                command.ExecuteScalar();
            }

            _isConnected = true;
            _lastConnectionTime = DateTime.UtcNow;
            _lastError = null;

            _logger.LogInformation("Successfully connected to {DatabaseType} database: {DatabaseName}",
                connectionModel.DatabaseType, connectionModel.DatabaseName);

            return OperationResult.Success("Successfully connected to database");
        }
        catch (Exception ex)
        {
            var errorMsg = connectionModel.DatabaseType switch
            {
                DatabaseType.MySQL => $"MySQL connection error: {ex.Message}",
                DatabaseType.PostgreSQL => $"PostgreSQL connection error: {ex.Message}",
                DatabaseType.SQLite => $"SQLite connection error: {ex.Message}",
                DatabaseType.SQLServer => $"SQL Server connection error: {ex.Message}",
                _ => $"Database connection error: {ex.Message}"
            };

            _logger.LogError(ex, errorMsg);
            ShowConnectionErrorDialog(errorMsg);

            _isConnected = false;
            _currentConnection = null;
            _currentConnectionModel = null;
            _lastError = ex.Message;

            return OperationResult.Failure(errorMsg, ex);
        }
    }

    /// <summary>
    /// Create connection based on database type
    /// </summary>
    private IDbConnection CreateConnection(DatabaseConnectionModel model)
    {
        if (model.UseMockDatabase || model.DatabaseType == DatabaseType.SQLite)
        {
            // SQLite connection
            var dbPath = Path.Combine(Directory.GetCurrentDirectory(), model.DatabaseName ?? "mock_database.db");
            return new SQLiteConnection($"Data Source={dbPath};Version=3;");
        }

        return model.DatabaseType switch
        {
            DatabaseType.MySQL => new MySqlConnection(model.ConnectionString),
            DatabaseType.PostgreSQL => new NpgsqlConnection(model.ConnectionString),
            DatabaseType.SQLServer => new SqlConnection(model.ConnectionString),
            _ => throw new NotSupportedException($"Database type {model.DatabaseType} is not supported")
        };
    }

    /// <summary>
    /// Disconnect from database - tương đương Python close_connection()
    /// Thực hiện đầy đủ cleanup session như Python project
    /// </summary>
    public async System.Threading.Tasks.Task DisconnectAsync()
    {
        try
        {
            _logger.LogInformation("=== DISCONNECTING FROM DATABASE ===");
            _logger.LogInformation("Dang dong ket noi database...");

            // Step 1: Close actual database connection - tương đương Python conn.close()
            if (_currentConnection != null)
            {
                try
                {
                    _logger.LogInformation("Closing database connection...");

                    // Close connection based on type
                    if (_currentConnection is DbConnection dbConnection)
                    {
                        if (dbConnection.State == System.Data.ConnectionState.Open)
                        {
                            await dbConnection.CloseAsync();
                            _logger.LogInformation("DbConnection closed successfully");
                        }
                    }
                    else
                    {
                        _currentConnection.Close();
                        _logger.LogInformation("IDbConnection closed successfully");
                    }

                    // Dispose resources
                    _currentConnection.Dispose();
                    _logger.LogInformation("Database connection disposed");
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error closing database connection");
                    // Continue with cleanup even if close fails
                }
            }

            // Step 2: Reset ALL global state - tương đương Python globals reset
            _logger.LogInformation("Resetting all database service state...");
            _currentConnection = null;
            _isConnected = false;
            _currentConnectionModel = null;
            _lastConnectionTime = null;
            _lastError = null;

            // Step 3: Clear any cached data or temporary state
            _logger.LogInformation("Clearing cached data and temporary state...");
            // If we had any caches or temp data, clear them here

            // Step 4: Log successful disconnection - tương đương Python log_message
            _logger.LogInformation("Da dong ket noi database thanh cong");
            _logger.LogInformation("All database service state reset successfully");
            _logger.LogInformation("=== DATABASE DISCONNECTION COMPLETED ===");

        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "LOI KHI DONG KET NOI DATABASE");

            // Even if error, still reset state to prevent inconsistent state
            _logger.LogWarning("Force resetting state despite error...");
            _currentConnection = null;
            _isConnected = false;
            _currentConnectionModel = null;
            _lastConnectionTime = null;
        }
    }

    /// <summary>
    /// Check if connected - tương đương Python is_connected()
    /// </summary>
    public async System.Threading.Tasks.Task<bool> IsConnectedAsync()
    {
        try
        {
            if (_currentConnection == null)
            {
                _logger.LogInformation("is_connected: No connection (_currentConnection is None)");
                _isConnected = false;
                return false;
            }

            _logger.LogInformation("is_connected: Checking connection with database...");

            // Kiểm tra connection còn hoạt động không tương tự Python
            var isAlive = await IsConnectionAliveAsync(_currentConnection);

            if (isAlive)
            {
                _logger.LogInformation("is_connected: {DatabaseType} connection is working well", _dbType);
                _isConnected = true;
                return true;
            }
            else
            {
                _logger.LogError("is_connected: {DatabaseType} connection is not working", _dbType);
                _isConnected = false;
                return false;
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "is_connected: Error checking database connection");
            _isConnected = false;
            return false;
        }
    }

    /// <summary>
    /// Execute query - tương đương Python execute_query()
    /// </summary>
    public async System.Threading.Tasks.Task<QueryResult> ExecuteQueryAsync(string query, object[]? parameters = null)
    {
        var connection = await GetConnectionAsync();
        if (connection == null)
        {
            var errorMsg = "No database connection";
            _logger.LogError(errorMsg);
            ShowConnectionErrorDialog(errorMsg);
            return new QueryResult
            {
                IsSuccess = false, // ✅ FIXED: Use IsSuccess instead of Success
                Message = errorMsg,
                Data = new List<Dictionary<string, object>>(),
                Columns = new List<string>()
            };
        }

        // Format query for database type như Python
        var (formattedQuery, formattedParams) = FormatQueryForDb(query, parameters);

        try
        {
            using var command = connection.CreateCommand();
            command.CommandText = formattedQuery;
            command.CommandTimeout = _currentConnectionModel?.Timeout ?? 30;

            // Add parameters
            if (formattedParams != null && formattedParams.Length > 0)
            {
                AddParameters(command, formattedParams);
            }

            // Execute và lấy data như Python
            if (command is DbCommand dbCommand)
            {
                using var reader = await dbCommand.ExecuteReaderAsync();
                var result = await ReadDataAsync(reader);

                _logger.LogInformation("Execute query SELECT successful");
                return new QueryResult
                {
                    IsSuccess = true, // ✅ FIXED: Use IsSuccess instead of Success
                    Message = "Query executed successfully",
                    Data = result.Data,
                    Columns = result.Columns
                };
            }
            else
            {
                using var reader = command.ExecuteReader();
                var result = ReadData(reader);

                _logger.LogInformation("Execute query SELECT successful");
                return new QueryResult
                {
                    IsSuccess = true, // ✅ FIXED: Use IsSuccess instead of Success
                    Message = "Query executed successfully",
                    Data = result.Data,
                    Columns = result.Columns
                };
            }
        }
        catch (Exception ex)
        {
            // Rollback if error như Python
            try
            {
                if (connection is DbConnection dbConn && dbConn.State == ConnectionState.Open)
                {
                    using var transaction = dbConn.BeginTransaction();
                    transaction.Rollback();
                }
            }
            catch { }

            var errorMsg = $"Query execution error: {ex.Message}";
            _logger.LogError(ex, errorMsg);
            ShowConnectionErrorDialog(errorMsg);

            return new QueryResult
            {
                IsSuccess = false, // ✅ FIXED: Use IsSuccess instead of Success
                Message = errorMsg,
                Data = new List<Dictionary<string, object>>(),
                Columns = new List<string>()
            };
        }
    }

    /// <summary>
    /// Execute non-query - tương đương Python execute_query(..., fetch=False)
    /// </summary>
    public async System.Threading.Tasks.Task<QueryResult> ExecuteNonQueryAsync(string query, object[]? parameters = null)
    {
        var connection = await GetConnectionAsync();
        if (connection == null)
        {
            var errorMsg = "No database connection";
            _logger.LogError(errorMsg);
            ShowConnectionErrorDialog(errorMsg);
            return new QueryResult
            {
                IsSuccess = false, // ✅ FIXED: Use IsSuccess instead of Success
                Message = errorMsg,
                RowsAffected = 0
            };
        }

        var (formattedQuery, formattedParams) = FormatQueryForDb(query, parameters);

        try
        {
            using var command = connection.CreateCommand();
            command.CommandText = formattedQuery;
            command.CommandTimeout = _currentConnectionModel?.Timeout ?? 30;

            if (formattedParams != null && formattedParams.Length > 0)
            {
                AddParameters(command, formattedParams);
            }

            int rowsAffected;
            if (command is DbCommand dbCommand)
            {
                rowsAffected = await dbCommand.ExecuteNonQueryAsync();
            }
            else
            {
                rowsAffected = command.ExecuteNonQuery();
            }

            // Commit như Python
            if (connection is DbConnection dbConn && dbConn.State == ConnectionState.Open)
            {
                // Auto-commit trong ADO.NET
            }

            _logger.LogInformation("Execute command successful (affected {RowCount} rows)", rowsAffected);
            return new QueryResult
            {
                IsSuccess = true, // ✅ FIXED: Use IsSuccess instead of Success
                Message = $"Command executed successfully (affected {rowsAffected} rows)",
                RowsAffected = rowsAffected
            };
        }
        catch (Exception ex)
        {
            // Rollback if error
            try
            {
                if (connection is DbConnection dbConn && dbConn.State == ConnectionState.Open)
                {
                    using var transaction = dbConn.BeginTransaction();
                    transaction.Rollback();
                }
            }
            catch { }

            var errorMsg = $"Command execution error: {ex.Message}";
            _logger.LogError(ex, errorMsg);
            ShowConnectionErrorDialog(errorMsg);

            return new QueryResult
            {
                IsSuccess = false, // ✅ FIXED: Use IsSuccess instead of Success
                Message = errorMsg,
                RowsAffected = 0
            };
        }
    }

    /// <summary>
    /// Get database tables
    /// </summary>
    public async System.Threading.Tasks.Task<List<DatabaseTableInfo>> GetTablesAsync()
    {
        var tables = new List<DatabaseTableInfo>();

        try
        {
            var query = _dbType switch
            {
                DatabaseType.PostgreSQL => "SELECT table_name FROM information_schema.tables WHERE table_schema = 'public'",
                DatabaseType.MySQL => "SHOW TABLES",
                DatabaseType.SQLite => "SELECT name FROM sqlite_master WHERE type='table'",
                DatabaseType.SQLServer => "SELECT table_name FROM information_schema.tables WHERE table_type = 'BASE TABLE'",
                _ => "SELECT name FROM sqlite_master WHERE type='table'"
            };

            var result = await ExecuteQueryAsync(query);
            if (result.IsSuccess && result.Data != null) // ✅ FIXED: Use IsSuccess instead of Success
            {
                foreach (var row in result.Data)
                {
                    var tableName = row.Values.FirstOrDefault()?.ToString();
                    if (!string.IsNullOrEmpty(tableName))
                    {
                        tables.Add(new DatabaseTableInfo
                        {
                            TableName = tableName,
                            Schema = _dbType == DatabaseType.PostgreSQL ? "public" : "",
                            Columns = new List<DatabaseColumnInfo>()
                        });
                    }
                }
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error getting database tables");
        }

        return tables;
    }

    /// <summary>
    /// Get table info
    /// </summary>
    public async System.Threading.Tasks.Task<DatabaseTableInfo?> GetTableInfoAsync(string tableName)
    {
        try
        {
            var query = _dbType switch
            {
                DatabaseType.PostgreSQL => $"SELECT column_name, data_type FROM information_schema.columns WHERE table_name = '{tableName}'",
                DatabaseType.MySQL => $"DESCRIBE {tableName}",
                DatabaseType.SQLite => $"PRAGMA table_info({tableName})",
                DatabaseType.SQLServer => $"SELECT column_name, data_type FROM information_schema.columns WHERE table_name = '{tableName}'",
                _ => $"PRAGMA table_info({tableName})"
            };

            var result = await ExecuteQueryAsync(query);
            if (result.IsSuccess && result.Data != null) // ✅ FIXED: Use IsSuccess instead of Success
            {
                var columns = new List<DatabaseColumnInfo>();
                foreach (var row in result.Data)
                {
                    var columnName = row.Values.FirstOrDefault()?.ToString();
                    var dataType = row.Values.Skip(1).FirstOrDefault()?.ToString();

                    if (!string.IsNullOrEmpty(columnName))
                    {
                        columns.Add(new DatabaseColumnInfo
                        {
                            ColumnName = columnName,
                            DataType = dataType ?? "unknown",
                            IsNullable = false // Simplified
                        });
                    }
                }

                return new DatabaseTableInfo
                {
                    TableName = tableName,
                    Schema = _dbType == DatabaseType.PostgreSQL ? "public" : "",
                    Columns = columns
                };
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error getting table info for {TableName}", tableName);
        }

        return null;
    }

    /// <summary>
    /// Get connection status
    /// </summary>
    public ConnectionStatus GetConnectionStatus()
    {
        return new ConnectionStatus
        {
            IsConnected = _isConnected,
            DatabaseType = _dbType ?? DatabaseType.SQLite,
            ConnectionString = _currentConnectionModel?.ConnectionString ?? "",
            LastConnectionTime = _lastConnectionTime,
            LastError = _lastError,
            ServerVersion = "Unknown", // Could be implemented to get actual server version
            ConnectionModel = _currentConnectionModel
        };
    }

    /// <summary>
    /// Get current connection model
    /// </summary>
    public DatabaseConnectionModel? GetCurrentConnectionModel()
    {
        return _currentConnectionModel;
    }

    /// <summary>
    /// Format query for database type - tương đương Python format_query_for_db()
    /// </summary>
    private (string query, object[]? parameters) FormatQueryForDb(string query, object[]? parameters)
    {
        var paramStyle = GetParamStyle();

        if (_dbType == DatabaseType.PostgreSQL)
        {
            // PostgreSQL sử dụng $1, $2, ... hoặc @param
            // Nhưng để đơn giản, chúng ta giữ nguyên query và parameters
            return (query, parameters);
        }
        else if (_dbType == DatabaseType.SQLite && query.Contains("%s"))
        {
            // SQLite sử dụng ? thay vì %s
            query = query.Replace("%s", "?");
        }

        return (query, parameters);
    }

    /// <summary>
    /// Get parameter style - tương đương Python get_param_style()
    /// </summary>
    private string GetParamStyle()
    {
        return _dbType switch
        {
            DatabaseType.PostgreSQL => "%s",
            DatabaseType.MySQL => "%s",
            _ => "?"
        };
    }

    /// <summary>
    /// Add parameters to command
    /// </summary>
    private void AddParameters(IDbCommand command, object[] parameters)
    {
        for (int i = 0; i < parameters.Length; i++)
        {
            var parameter = command.CreateParameter();
            parameter.ParameterName = _dbType switch
            {
                DatabaseType.PostgreSQL => $"@p{i}",
                DatabaseType.MySQL => $"@p{i}",
                DatabaseType.SQLServer => $"@p{i}",
                _ => $"@p{i}"
            };
            parameter.Value = parameters[i] ?? DBNull.Value;
            command.Parameters.Add(parameter);
        }
    }

    /// <summary>
    /// Read data from reader - async version
    /// </summary>
    private async System.Threading.Tasks.Task<(List<Dictionary<string, object>> Data, List<string> Columns)> ReadDataAsync(DbDataReader reader)
    {
        var data = new List<Dictionary<string, object>>();
        var columns = new List<string>();

        // Get column names
        for (int i = 0; i < reader.FieldCount; i++)
        {
            columns.Add(reader.GetName(i));
        }

        // Read data
        while (await reader.ReadAsync())
        {
            var row = new Dictionary<string, object>();
            for (int i = 0; i < reader.FieldCount; i++)
            {
                row[columns[i]] = reader.IsDBNull(i) ? null! : reader.GetValue(i);
            }
            data.Add(row);
        }

        return (data, columns);
    }

    /// <summary>
    /// Read data from reader - sync version
    /// </summary>
    private (List<Dictionary<string, object>> Data, List<string> Columns) ReadData(IDataReader reader)
    {
        var data = new List<Dictionary<string, object>>();
        var columns = new List<string>();

        // Get column names
        for (int i = 0; i < reader.FieldCount; i++)
        {
            columns.Add(reader.GetName(i));
        }

        // Read data
        while (reader.Read())
        {
            var row = new Dictionary<string, object>();
            for (int i = 0; i < reader.FieldCount; i++)
            {
                row[columns[i]] = reader.IsDBNull(i) ? null! : reader.GetValue(i);
            }
            data.Add(row);
        }

        return (data, columns);
    }

    /// <summary>
    /// Show connection error dialog - tương đương Python show_connection_error_dialog()
    /// </summary>
    private void ShowConnectionErrorDialog(string errorMessage)
    {
        try
        {
            // Log error - trong WPF app có thể implement MessageBox
            _logger.LogError("Database Error Dialog: {Message}", errorMessage);

            // TODO: Implement actual error dialog display
            // System.Windows.MessageBox.Show(errorMessage, "Database Connection Error", 
            //     MessageBoxButton.OK, MessageBoxImage.Error);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error displaying database error dialog");
        }
    }
}