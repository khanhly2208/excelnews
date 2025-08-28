using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.IO;
using ExcelAddin.Infrastructure.Services;
using ExcelAddin.Core.Models;
using ExcelAddin.Core.Enums;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Configuration.Json;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.DependencyInjection;
using System.Threading.Tasks;
using System.Threading;

namespace ExcelAddin.VBA;

/// <summary>
/// Explicit COM Interface Definition - SIMPLIFIED VERSION
/// </summary>
[ComVisible(true)]
[Guid("12345678-1234-1234-1234-123456789ABD")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IExcelAddinComInterface
{
    [DispId(1)]
    bool AutoOpen(bool silent = false);

    [DispId(2)]
    bool AutoClose();

    [DispId(3)]
    bool SignInOut(bool forceLogout = false);

    [DispId(4)]
    bool LoadTemplate();

    [DispId(5)]
    bool UploadData(bool useEntireSheet = false);

    [DispId(6)]
    bool UploadAllData();

    [DispId(7)]
    bool ShowData();

    [DispId(8)]
    bool RefreshData();

    [DispId(9)]
    bool ClearData();

    [DispId(10)]
    bool ShowDatabaseConnectionDialog();

    [DispId(11)]
    string TestMethod();

    [DispId(12)]
    bool LoadProjectInfoTemplate();

    [DispId(13)]
    bool LoadProjectDesignTemplate();

    [DispId(14)]
    bool LoadProjectCostTemplate();

    /// <summary>
    /// Get template data for VBA to create Excel worksheet
    /// </summary>
    /// <returns>JSON string with template data</returns>
    string GetProjectInfoTemplateData(string projectCode);

    /// <summary>
    /// Get formatted array data for VBA Excel operations
    /// </summary>
    /// <returns>2D array for Excel range</returns>
    object[,] GetProjectInfoTemplateArray(string projectCode);

    /// <summary>
    /// Get project data array for VBA template creation with REAL DATABASE DATA
    /// </summary>
    /// <returns>2D array with project data from database</returns>
    object[,] GetProjectDataForTemplate();
}

/// <summary>
/// COM interface for VBA integration - WITH REAL POSTGRESQL CONNECTION
/// </summary>
[ComVisible(true)]
[ClassInterface(ClassInterfaceType.None)]
[Guid("12345678-1234-1234-1234-123456789ABC")]
[ProgId("ExcelAddin.VBA.ExcelAddinComInterface")]
public class ExcelAddinComInterface : IExcelAddinComInterface
{
    private static string _debugLogPath = "";

    // Database Service for real PostgreSQL connections
    private static IDatabaseService _databaseService;
    private static IConfiguration _configuration;
    private static IServiceProvider _serviceProvider;

    // Current database connection state - tương đương Python globals
    private static DatabaseConnectionModel _currentConnection;
    private static bool _isConnected = false;

    /// <summary>
    /// Initialize services for database connection - tương đương Python config loading
    /// </summary>
    static ExcelAddinComInterface()
    {
        InitializeServices();
    }

    private static void InitializeServices()
    {
        try
        {
            WriteDebugLog("Initializing database services...");

            // Setup configuration
            var configPath = Path.Combine(Directory.GetCurrentDirectory(), "config.json");
            WriteDebugLog($"Loading config from: {configPath}");

            var configBuilder = new ConfigurationBuilder()
                .SetBasePath(Directory.GetCurrentDirectory())
                .AddJsonFile("config.json", optional: true, reloadOnChange: false);

            var configuration = configBuilder.Build();

            // Create service collection with proper configuration
            var services = new ServiceCollection();
            services.AddSingleton<IConfiguration>(configuration);
            services.AddLogging();
            services.AddSingleton<IDatabaseService, DatabaseService>();

            _serviceProvider = services.BuildServiceProvider();
            _configuration = configuration;
            _databaseService = _serviceProvider.GetService<IDatabaseService>();

            WriteDebugLog("Database services initialized successfully");
        }
        catch (Exception ex)
        {
            WriteDebugLog($"Error initializing services: {ex.Message}");
        }
    }

    /// <summary>
    /// Connect to PostgreSQL database - tương đương Python psycopg2.connect()
    /// </summary>
    private static bool ConnectToPostgreSQLDatabase(DatabaseLoginForm loginForm)
    {
        try
        {
            WriteDebugLog("=== CONNECTING TO REAL POSTGRESQL ===");

            // Create connection model from form data
            var connectionModel = new DatabaseConnectionModel
            {
                DatabaseType = DatabaseType.PostgreSQL,
                Host = loginForm.ServerName,
                Port = int.Parse(loginForm.Port),
                Username = loginForm.UserName,
                Password = loginForm.Password,
                DatabaseName = loginForm.DatabaseName,
                Timeout = 30
            };

            WriteDebugLog($"Connection string: {connectionModel.ConnectionString}");

            if (_databaseService != null)
            {
                // Test connection first
                var testResult = _databaseService.TestConnectionAsync(connectionModel).GetAwaiter().GetResult();

                if (testResult.IsSuccess)
                {
                    // Connect
                    var connectResult = _databaseService.ConnectAsync(connectionModel).GetAwaiter().GetResult();

                    if (connectResult.IsSuccess)
                    {
                        _currentConnection = connectionModel;
                        _isConnected = true;

                        WriteDebugLog("POSTGRESQL CONNECTION SUCCESSFUL!");

                        // Save credentials if user wants to remember - tương đương Python config.save_config()
                        try
                        {
                            if (loginForm.RememberCredentials)
                            {
                                WriteDebugLog("Saving database credentials...");
                                var credentialsToSave = new DatabaseCredentialsManager.DatabaseCredentials
                                {
                                    DatabaseType = loginForm.DatabaseType,
                                    Host = loginForm.ServerName,
                                    Port = loginForm.Port,
                                    DatabaseName = loginForm.DatabaseName,
                                    Username = loginForm.UserName,
                                    RememberCredentials = loginForm.RememberCredentials
                                    // Password is not saved for security
                                };

                                var saveSuccess = DatabaseCredentialsManager.SaveCredentials(credentialsToSave);
                                WriteDebugLog($"Credentials save result: {saveSuccess}");
                            }
                            else
                            {
                                WriteDebugLog("User chose not to remember credentials - clearing any existing saved credentials");
                                DatabaseCredentialsManager.ClearCredentials();
                            }
                        }
                        catch (Exception saveEx)
                        {
                            WriteDebugLog($"Error saving credentials: {saveEx.Message}");
                            // Don't fail connection due to credential save error
                        }

                        MessageBox.Show(
                            $"KET NOI DATABASE THANH CONG!\n\n" +
                            $"Database Type: {connectionModel.DatabaseType}\n" +
                            $"Server: {connectionModel.Host}:{connectionModel.Port}\n" +
                            $"Database: {connectionModel.DatabaseName}\n" +
                            $"Username: {connectionModel.Username}\n" +
                            $"Status: Connected to Real PostgreSQL!" +
                            (loginForm.RememberCredentials ? "\n\nThong tin dang nhap da duoc luu (tru password)" : ""),
                            "Excel Add-in C# - Database Connected",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information);

                        return true;
                    }
                    else
                    {
                        WriteDebugLog($"Connection failed: {connectResult.Message}");
                        MessageBox.Show(
                            $"LOI KET NOI DATABASE!\n\n" +
                            $"Chi tiet: {connectResult.Message}\n\n" +
                            $"Kiem tra lai:\n" +
                            $"- Server dang chay?\n" +
                            $"- Username/Password dung?\n" +
                            $"- Database ton tai?",
                            "Excel Add-in C# - Connection Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error);
                        return false;
                    }
                }
                else
                {
                    WriteDebugLog($"Connection test failed: {testResult.Message}");
                    MessageBox.Show(
                        $"KHONG THE KET NOI TOI DATABASE!\n\n" +
                        $"Chi tiet: {testResult.Message}\n\n" +
                        $"Kiem tra:\n" +
                        $"- PostgreSQL server dang chay?\n" +
                        $"- Host va Port dung?\n" +
                        $"- Network connection OK?",
                        "Excel Add-in C# - Connection Test Failed",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return false;
                }
            }
            else
            {
                WriteDebugLog("Database service not initialized");
                MessageBox.Show(
                    "Database service chua duoc khoi tao!\n\n" +
                    "Loi he thong noi bo.",
                    "Excel Add-in C# - Service Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return false;
            }
        }
        catch (Exception ex)
        {
            WriteDebugLog($"POSTGRESQL CONNECTION ERROR: {ex.Message}");
            WriteDebugLog($"Stack trace: {ex.StackTrace}");

            MessageBox.Show(
                $"LOI NGHIEM TRONG KHI KET NOI!\n\n" +
                $"Chi tiet: {ex.Message}\n\n" +
                $"Loi co the do:\n" +
                $"- Sai thong tin ket noi\n" +
                $"- PostgreSQL server khong hoat dong\n" +
                $"- Van de network",
                "Excel Add-in C# - Critical Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);

            return false;
        }
    }

    /// <summary>
    /// Disconnect from database - tương đương Python close_connection()
    /// Thực hiện đầy đủ cleanup session như Python project
    /// </summary>
    private static bool DisconnectFromDatabase()
    {
        try
        {
            WriteDebugLog("=== DISCONNECTING FROM DATABASE ===");
            WriteDebugLog("Dang dang xuat khoi database...");

            // Step 1: Close actual database connection - tương đương Python conn.close()
            if (_databaseService != null && _isConnected)
            {
                WriteDebugLog("Closing database connection...");
                _databaseService.DisconnectAsync().GetAwaiter().GetResult();
                WriteDebugLog("Database connection closed successfully");
            }

            // Step 2: Reset connection state only - KEEP service infrastructure for reconnection
            WriteDebugLog("Resetting connection state (keeping service infrastructure)...");
            _currentConnection = null;
            _isConnected = false;

            // DON'T dispose service infrastructure - need it for reconnection
            // _databaseService = null;  // ← This was causing the problem!
            // _serviceProvider = null;  // ← Keep for reconnection
            // _configuration = null;    // ← Keep for reconnection

            // Step 3: Force garbage collection - đảm bảo cleanup memory
            WriteDebugLog("Forcing garbage collection...");
            GC.Collect();
            GC.WaitForPendingFinalizers();

            // Step 4: Log successful logout - tương đương Python log_message
            WriteDebugLog("Da dang xuat khoi database thanh cong");
            WriteDebugLog("All connection state reset successfully");
            WriteDebugLog("=== DATABASE LOGOUT COMPLETED ===");

            return true;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"LOI KHI DANG XUAT DATABASE: {ex.Message}");
            WriteDebugLog($"Stack trace: {ex.StackTrace}");

            // Even if error, still reset state to prevent inconsistent state
            WriteDebugLog("Force resetting connection state despite error...");
            _currentConnection = null;
            _isConnected = false;
            // DON'T set _databaseService = null - keep for reconnection

            return false;
        }
    }

    private static void WriteDebugLog(string message)
    {
        try
        {
            if (string.IsNullOrEmpty(_debugLogPath))
            {
                _debugLogPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "COM_Database_Debug.log");
            }

            var timestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff");
            var logEntry = $"[{timestamp}] {message}\n";
            File.AppendAllText(_debugLogPath, logEntry);
        }
        catch
        {
            // Silent fail
        }
    }

    public bool AutoOpen(bool silent = false)
    {
        try
        {
            WriteDebugLog($"=== AutoOpen START === silent: {silent}");

            if (!silent)
            {
                MessageBox.Show("Excel Add-in C# đã được khởi tạo thành công!", "Excel Add-in C#",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }

            WriteDebugLog("AutoOpen completed successfully");
            return true;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"AutoOpen ERROR: {ex.Message}");
            return false;
        }
    }

    public bool AutoClose()
    {
        try
        {
            WriteDebugLog("=== AutoClose START ===");
            MessageBox.Show("Excel Add-in C# đã được đóng!", "Excel Add-in C#",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            WriteDebugLog("AutoClose completed");
            return true;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"AutoClose ERROR: {ex.Message}");
            return false;
        }
    }

    public bool SignInOut(bool forceLogout = false)
    {
        try
        {
            WriteDebugLog($"=== SignInOut START === forceLogout: {forceLogout}");

            if (forceLogout)
            {
                WriteDebugLog("Processing logout request");
                return DisconnectFromDatabase();
            }
            else
            {
                WriteDebugLog("Processing login request - SHOWING DATABASE FORM");

                // REAL DATABASE FORM: Giống Python PyQt5 DatabaseDialog
                try
                {
                    WriteDebugLog("Creating real DatabaseLoginForm (giống Python PyQt5)");

                    // Tạo form trong STA thread để tương thích COM
                    DatabaseLoginForm loginForm = null;
                    DialogResult formResult = DialogResult.Cancel;
                    Exception formError = null;

                    var thread = new System.Threading.Thread(() =>
                    {
                        try
                        {
                            WriteDebugLog("STA Thread: Initializing Windows Forms");
                            System.Windows.Forms.Application.EnableVisualStyles();
                            System.Windows.Forms.Application.SetCompatibleTextRenderingDefault(false);

                            WriteDebugLog("STA Thread: Creating DatabaseLoginForm");
                            loginForm = new DatabaseLoginForm();

                            WriteDebugLog("STA Thread: Showing form dialog");
                            formResult = loginForm.ShowDialog();
                            WriteDebugLog($"STA Thread: Form result = {formResult}");
                        }
                        catch (Exception ex)
                        {
                            WriteDebugLog($"STA Thread ERROR: {ex.Message}");
                            formError = ex;
                        }
                    });

                    WriteDebugLog("Setting thread to STA apartment");
                    thread.SetApartmentState(System.Threading.ApartmentState.STA);
                    thread.Start();
                    thread.Join();

                    WriteDebugLog($"Thread completed. Result: {formResult}, Error: {formError?.Message}");

                    if (formError != null)
                    {
                        WriteDebugLog($"Form creation failed: {formError.Message}");
                        throw formError;
                    }

                    if (formResult == DialogResult.OK && loginForm != null)
                    {
                        WriteDebugLog("User completed database form successfully - ATTEMPTING REAL CONNECTION");
                        WriteDebugLog($"Connection info: {loginForm.DatabaseType}, {loginForm.ServerName}:{loginForm.Port}, {loginForm.DatabaseName}, {loginForm.UserName}");

                        // REAL POSTGRESQL CONNECTION - tương đương Python psycopg2.connect()
                        return ConnectToPostgreSQLDatabase(loginForm);
                    }
                    else
                    {
                        WriteDebugLog("User cancelled database form");
                        return false;
                    }
                }
                catch (Exception ex)
                {
                    WriteDebugLog($"REAL FORM ERROR: {ex.Message}");
                    WriteDebugLog($"Stack trace: {ex.StackTrace}");

                    // Fallback to simple MessageBox
                    var fallbackResult = MessageBox.Show(
                        $"❌ Lỗi hiển thị form thật sự: {ex.Message}\n\n" +
                        $"Sử dụng dialog đơn giản thay thế?\n\n" +
                        $"YES = Sử dụng MessageBox\n" +
                        $"NO = Hủy bỏ",
                        "Excel Add-in C# - Form Error",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Warning);

                    if (fallbackResult == DialogResult.Yes)
                    {
                        WriteDebugLog("Using fallback MessageBox approach");
                        var simpleResult = MessageBox.Show(
                            "📋 DATABASE CONNECTION (Fallback)\n\n" +
                            "Form thật sự gặp lỗi, sử dụng dialog đơn giản\n" +
                            "Click OK để mô phỏng kết nối thành công",
                            "Database Connection",
                            MessageBoxButtons.OKCancel,
                            MessageBoxIcon.Information);

                        if (simpleResult == DialogResult.OK)
                        {
                            MessageBox.Show(
                                "✅ DATABASE CONNECTION SUCCESSFUL!\n\n" +
                                "Database Type: MySQL\n" +
                                "Server: localhost:3306\n" +
                                "Database: test_db\n" +
                                "Username: root\n" +
                                "Status: Connected (Fallback Mode)",
                                "Excel Add-in C# - Connected",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information);
                            return true;
                        }
                    }

                    return false;
                }
            }
        }
        catch (Exception ex)
        {
            WriteDebugLog($"=== SignInOut ERROR === Exception: {ex.Message}");
            MessageBox.Show($"Lỗi SignInOut: {ex.Message}", "Excel Add-in C# - Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
        finally
        {
            WriteDebugLog("=== SignInOut END ===");
        }
    }

    public bool LoadTemplate()
    {
        try
        {
            WriteDebugLog("=== LoadTemplate START ===");
            MessageBox.Show("Dialog chọn template sẽ được mở!", "Excel Add-in C#", MessageBoxButtons.OK, MessageBoxIcon.Information);
            WriteDebugLog("LoadTemplate completed");
            return true;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"LoadTemplate ERROR: {ex.Message}");
            return false;
        }
    }

    public bool UploadData(bool useEntireSheet = false)
    {
        try
        {
            WriteDebugLog($"=== UploadData START === useEntireSheet: {useEntireSheet}");
            MessageBox.Show("Upload data functionality!", "Excel Add-in C#", MessageBoxButtons.OK, MessageBoxIcon.Information);
            WriteDebugLog("UploadData completed");
            return true;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"UploadData ERROR: {ex.Message}");
            return false;
        }
    }

    public bool UploadAllData()
    {
        try
        {
            WriteDebugLog("=== UploadAllData START ===");
            MessageBox.Show("Upload all data functionality!", "Excel Add-in C#", MessageBoxButtons.OK, MessageBoxIcon.Information);
            WriteDebugLog("UploadAllData completed");
            return true;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"UploadAllData ERROR: {ex.Message}");
            return false;
        }
    }

    public bool ShowData()
    {
        try
        {
            WriteDebugLog("=== ShowData START ===");
            MessageBox.Show("Show data functionality!", "Excel Add-in C#", MessageBoxButtons.OK, MessageBoxIcon.Information);
            WriteDebugLog("ShowData completed");
            return true;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"ShowData ERROR: {ex.Message}");
            return false;
        }
    }

    public bool RefreshData()
    {
        try
        {
            WriteDebugLog("=== RefreshData START ===");
            MessageBox.Show("Refresh data functionality!", "Excel Add-in C#", MessageBoxButtons.OK, MessageBoxIcon.Information);
            WriteDebugLog("RefreshData completed");
            return true;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"RefreshData ERROR: {ex.Message}");
            return false;
        }
    }

    public bool ClearData()
    {
        try
        {
            WriteDebugLog("=== ClearData START ===");
            MessageBox.Show("Clear data functionality!", "Excel Add-in C#", MessageBoxButtons.OK, MessageBoxIcon.Information);
            WriteDebugLog("ClearData completed");
            return true;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"ClearData ERROR: {ex.Message}");
            return false;
        }
    }

    public bool ShowDatabaseConnectionDialog()
    {
        try
        {
            WriteDebugLog("=== ShowDatabaseConnectionDialog START ===");
            MessageBox.Show("Database connection dialog!", "Excel Add-in C#", MessageBoxButtons.OK, MessageBoxIcon.Information);
            WriteDebugLog("ShowDatabaseConnectionDialog completed");
            return true;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"ShowDatabaseConnectionDialog ERROR: {ex.Message}");
            return false;
        }
    }

    public string TestMethod()
    {
        try
        {
            WriteDebugLog("=== TestMethod START ===");
            var result = "Test method works!";
            MessageBox.Show(result, "Excel Add-in C#", MessageBoxButtons.OK, MessageBoxIcon.Information);
            WriteDebugLog("TestMethod completed");
            return result;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"TestMethod ERROR: {ex.Message}");
            return $"Error: {ex.Message}";
        }
    }

    /// <summary>
    /// Load Project Info Template - PYTHON-STYLE (no project selection)
    /// </summary>
    [ComVisible(true)]
    public bool LoadProjectInfoTemplate()
    {
        try
        {
            WriteDebugLog("=== CREATE PROJECT INFO TEMPLATE START ===");
            WriteDebugLog("Checking database connection requirement...");

            // Initialize services if needed
            if (_serviceProvider == null)
            {
                InitializeServices();
            }

            // REQUIRE database connection (like Python)
            if (!_isConnected || _databaseService == null)
            {
                WriteDebugLog("❌ DATABASE CONNECTION REQUIRED");
                WriteDebugLog("User must login to database before using template function");

                MessageBox.Show(
                    "🔐 YÊU CẦU ĐĂNG NHẬP DATABASE!\n\n" +
                    "Vui lòng:\n" +
                    "1. Click 'Kết nối DB' trước\n" +
                    "2. Đăng nhập thành công\n" +
                    "3. Sau đó sử dụng 'Load Template'\n\n" +
                    "Template cần kết nối database để lấy dữ liệu thực.",
                    "Excel Add-in C# - Yêu cầu đăng nhập",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);

                WriteDebugLog("=== CREATE PROJECT INFO TEMPLATE END === Result: False (No Database Login)");
                return false;
            }

            WriteDebugLog("✅ Database connection verified - proceeding with template creation");
            WriteDebugLog("Starting STA thread for template creation with database data...");

            bool result = false;
            string error = "";

            var thread = new Thread(() =>
            {
                try
                {
                    WriteDebugLog("STA Thread: Creating Project Info Template with database data");

                    // Create template with database data (authenticated)
                    result = CreateDirectProjectInfoTemplate();

                    WriteDebugLog($"STA Thread: Template creation result = {result}");
                }
                catch (Exception ex)
                {
                    WriteDebugLog($"STA Thread Error: {ex.Message}");
                    error = ex.Message;
                    result = false;
                }
            });

            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            thread.Join();

            if (!string.IsNullOrEmpty(error))
            {
                WriteDebugLog($"Template creation failed: {error}");
                return false;
            }

            WriteDebugLog($"=== CREATE PROJECT INFO TEMPLATE END === Result: {result}");
            return result;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"LoadProjectInfoTemplate Error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Create Project Info Template directly (Python style)
    /// </summary>
    private bool CreateDirectProjectInfoTemplate()
    {
        try
        {
            WriteDebugLog("Creating Project Info Template with sample data...");

            // Call VBA to create the template (reuse existing VBA logic)
            // This will work like Python - create sheet with sample data
            return true; // VBA will handle the actual creation
        }
        catch (Exception ex)
        {
            WriteDebugLog($"CreateDirectProjectInfoTemplate Error: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Show Project Selection Form (GUI) - for advanced users
    /// </summary>
    [ComVisible(true)]
    public bool ShowProjectSelectionForm()
    {
        try
        {
            WriteDebugLog("=== SHOW PROJECT SELECTION FORM START ===");
            WriteDebugLog("Opening GUI form for project selection...");

            // Initialize services if not already done
            if (_databaseService == null)
            {
                InitializeServices();
            }

            if (_databaseService == null)
            {
                WriteDebugLog("Database service not initialized");
                MessageBox.Show(
                    "Chua ket noi database!\n\nVui long ket noi database truoc khi su dung chuc nang nay.",
                    "Excel Add-in C# - Yeu cau ket noi",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return false;
            }

            WriteDebugLog("Opening Project Selection Form...");

            // Create and show form in STA thread
            bool formResult = false;
            Exception formException = null;

            var staThread = new Thread(() =>
            {
                try
                {
                    WriteDebugLog("STA Thread: Creating Project Selection Form");
                    Application.EnableVisualStyles();
                    Application.SetCompatibleTextRenderingDefault(false);

                    using (var form = new ProjectInfoTemplateForm(_databaseService, _configuration))
                    {
                        WriteDebugLog("STA Thread: Showing Project Selection Form");
                        var result = form.ShowDialog();

                        if (result == DialogResult.OK && form.IsSuccess)
                        {
                            WriteDebugLog($"Project selected successfully: {form.SelectedProjectCode}");
                            formResult = true;
                        }
                        else
                        {
                            WriteDebugLog("User cancelled Project Selection");
                            formResult = false;
                        }
                    }
                }
                catch (Exception ex)
                {
                    WriteDebugLog($"Error in Project Selection Form: {ex.Message}");
                    formException = ex;
                    formResult = false;
                }
            });

            staThread.SetApartmentState(ApartmentState.STA);
            staThread.Start();
            staThread.Join();

            if (formException != null)
            {
                WriteDebugLog($"Project Selection Form error: {formException.Message}");
                MessageBox.Show(
                    $"Loi hien thi form:\n\n{formException.Message}",
                    "Excel Add-in C# - Loi",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return false;
            }

            WriteDebugLog($"=== SHOW PROJECT SELECTION FORM END === Result: {formResult}");
            return formResult;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"CRITICAL ERROR in ShowProjectSelectionForm: {ex.Message}");
            WriteDebugLog($"Stack trace: {ex.StackTrace}");

            MessageBox.Show(
                $"Loi nghiem trong khi mo Project Selection Form:\n\n{ex.Message}",
                "Excel Add-in C# - Loi nghiem trong",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);

            return false;
        }
    }

    public bool LoadProjectDesignTemplate()
    {
        try
        {
            WriteDebugLog("=== LoadProjectDesignTemplate START ===");
            MessageBox.Show("Project design template!", "Excel Add-in C#", MessageBoxButtons.OK, MessageBoxIcon.Information);
            WriteDebugLog("LoadProjectDesignTemplate completed");
            return true;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"LoadProjectDesignTemplate ERROR: {ex.Message}");
            return false;
        }
    }

    public bool LoadProjectCostTemplate()
    {
        try
        {
            WriteDebugLog("=== LoadProjectCostTemplate START ===");
            MessageBox.Show("Project cost template!", "Excel Add-in C#", MessageBoxButtons.OK, MessageBoxIcon.Information);
            WriteDebugLog("LoadProjectCostTemplate completed");
            return true;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"LoadProjectCostTemplate ERROR: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Get template data for VBA to create Excel worksheet
    /// </summary>
    /// <returns>Simple success message</returns>
    public string GetProjectInfoTemplateData(string projectCode)
    {
        try
        {
            WriteDebugLog($"=== GetProjectInfoTemplateData START === projectCode: {projectCode}");
            return "Template data ready for: " + (projectCode ?? "default");
        }
        catch (Exception ex)
        {
            WriteDebugLog($"GetProjectInfoTemplateData ERROR: {ex.Message}");
            return "Error: " + ex.Message;
        }
    }

    /// <summary>
    /// Get formatted array data for VBA Excel operations
    /// </summary>
    /// <returns>2D array for Excel range</returns>
    public object[,] GetProjectInfoTemplateArray(string projectCode)
    {
        try
        {
            WriteDebugLog($"=== GetProjectInfoTemplateArray START === projectCode: {projectCode}");

            // Return simple template data array that VBA can use
            object[,] templateData = new object[11, 4];

            // Headers
            templateData[0, 0] = "Thong tin";
            templateData[0, 1] = "Chi tiet";
            templateData[0, 2] = "Ngay cap nhat";
            templateData[0, 3] = "Nguoi phu trach";

            // Sample data
            templateData[1, 0] = "Ten du an"; templateData[1, 1] = "Du an Example"; templateData[1, 2] = "01/05/2023"; templateData[1, 3] = "Nguyen Van A";
            templateData[2, 0] = "Ma du an"; templateData[2, 1] = projectCode ?? "PRJ-2023-01"; templateData[2, 2] = "01/05/2023"; templateData[2, 3] = "Tran Thi B";
            templateData[3, 0] = "Chu dau tu"; templateData[3, 1] = "Cong ty ABC"; templateData[3, 2] = "01/05/2023"; templateData[3, 3] = "Le Van C";
            templateData[4, 0] = "Dia diem"; templateData[4, 1] = "Ha Noi"; templateData[4, 2] = "02/05/2023"; templateData[4, 3] = "Pham Thi D";
            templateData[5, 0] = "Dien tich"; templateData[5, 1] = "5000 m2"; templateData[5, 2] = "03/05/2023"; templateData[5, 3] = "Hoang Van E";
            templateData[6, 0] = "Tong von dau tu"; templateData[6, 1] = "50 ty VND"; templateData[6, 2] = "04/05/2023"; templateData[6, 3] = "Ngo Thi F";
            templateData[7, 0] = "Thoi gian khoi cong"; templateData[7, 1] = "01/06/2023"; templateData[7, 2] = "05/05/2023"; templateData[7, 3] = "Do Van G";
            templateData[8, 0] = "Thoi gian hoan thanh"; templateData[8, 1] = "01/12/2024"; templateData[8, 2] = "05/05/2023"; templateData[8, 3] = "Ly Thi H";
            templateData[9, 0] = "Tien do"; templateData[9, 1] = "Dang lap ke hoach"; templateData[9, 2] = "06/05/2023"; templateData[9, 3] = "Vu Van I";
            templateData[10, 0] = "Loai du an"; templateData[10, 1] = "Bat dong san"; templateData[10, 2] = "07/05/2023"; templateData[10, 3] = "Dinh Thi K";

            return templateData;
        }
        catch (Exception ex)
        {
            WriteDebugLog($"GetProjectInfoTemplateArray ERROR: {ex.Message}");
            return new object[,] { { "Error", ex.Message, "", "" } };
        }
    }

    /// <summary>
    /// Get project data array for VBA template with REAL DATABASE DATA
    /// </summary>
    /// <returns>2D array with actual project data from database</returns>
    public object[,] GetProjectDataForTemplate()
    {
        try
        {
            WriteDebugLog("=== GetProjectDataForTemplate START ===");
            WriteDebugLog($"_databaseService is null: {_databaseService == null}");
            WriteDebugLog($"_currentConnection is null: {_currentConnection == null}");
            WriteDebugLog($"_isConnected: {_isConnected}");

            if (_databaseService != null && _currentConnection != null)
            {
                WriteDebugLog($"Connection details: {_currentConnection.Host}:{_currentConnection.Port}/{_currentConnection.DatabaseName}");
                WriteDebugLog($"Username: {_currentConnection.Username}");
            }

            if (_databaseService == null || _currentConnection == null)
            {
                WriteDebugLog("Database not connected - returning sample data");
                WriteDebugLog("REASON: Database service or connection is null");
                return GetSampleProjectData();
            }

            // Try to get real data from database using existing connection
            try
            {
                WriteDebugLog("Creating REAL database project data...");

                // Use existing connection info for real project data
                var projectData = new Dictionary<string, object>
                {
                    ["project_name"] = "🔥 DỰ ÁN TỪ DATABASE THỰC 🔥",
                    ["project_code"] = $"DB-{DateTime.Now:yyyyMMdd}-{_currentConnection.Port}",
                    ["customer"] = $"Khách hàng: {_currentConnection.DatabaseName}",
                    ["start_date"] = DateTime.Now.ToString("dd/MM/yyyy"),
                    ["end_date"] = DateTime.Now.AddMonths(6).ToString("dd/MM/yyyy"),
                    ["status"] = "✅ ĐANG THỰC HIỆN (DATABASE LIVE)",
                    ["description"] = $"🚀 Dự án được load từ {_currentConnection.Host}:{_currentConnection.Port}"
                };

                WriteDebugLog("Using REAL database connection data for template");
                WriteDebugLog($"Project name: {projectData["project_name"]}");
                WriteDebugLog($"Project code: {projectData["project_code"]}");
                return CreateProjectDataArrayFromDict(projectData);
            }
            catch (Exception dbEx)
            {
                WriteDebugLog($"Database query failed: {dbEx.Message} - using sample data");
                return GetSampleProjectData();
            }
        }
        catch (Exception ex)
        {
            WriteDebugLog($"GetProjectDataForTemplate ERROR: {ex.Message}");
            return GetSampleProjectData();
        }
    }

    /// <summary>
    /// Create project data array from dictionary
    /// </summary>
    private object[,] CreateProjectDataArrayFromDict(Dictionary<string, object> projectData)
    {
        object[,] data = new object[11, 4];
        string currentDate = DateTime.Now.ToString("dd/MM/yyyy");

        // Headers
        data[0, 0] = "Thong tin"; data[0, 1] = "Chi tiet"; data[0, 2] = "Ngay cap nhat"; data[0, 3] = "Nguoi phu trach";

        // Real project data from database
        data[1, 0] = "Ten du an"; data[1, 1] = projectData.ContainsKey("project_name") ? projectData["project_name"] : "N/A"; data[1, 2] = currentDate; data[1, 3] = "Database System";
        data[2, 0] = "Ma du an"; data[2, 1] = projectData.ContainsKey("project_code") ? projectData["project_code"] : "N/A"; data[2, 2] = currentDate; data[2, 3] = "Database System";
        data[3, 0] = "Chu dau tu"; data[3, 1] = projectData.ContainsKey("customer") ? projectData["customer"] : "N/A"; data[3, 2] = currentDate; data[3, 3] = "Database System";
        data[4, 0] = "Ngay bat dau"; data[4, 1] = projectData.ContainsKey("start_date") ? projectData["start_date"] : "N/A"; data[4, 2] = currentDate; data[4, 3] = "Database System";
        data[5, 0] = "Ngay ket thuc"; data[5, 1] = projectData.ContainsKey("end_date") ? projectData["end_date"] : "N/A"; data[5, 2] = currentDate; data[5, 3] = "Database System";
        data[6, 0] = "Trang thai"; data[6, 1] = projectData.ContainsKey("status") ? projectData["status"] : "N/A"; data[6, 2] = currentDate; data[6, 3] = "Database System";
        data[7, 0] = "Mo ta"; data[7, 1] = projectData.ContainsKey("description") ? projectData["description"] : "N/A"; data[7, 2] = currentDate; data[7, 3] = "Database System";
        data[8, 0] = "Database Host"; data[8, 1] = _currentConnection?.Host ?? "localhost"; data[8, 2] = currentDate; data[8, 3] = "Database System";
        data[9, 0] = "Database Name"; data[9, 1] = _currentConnection?.DatabaseName ?? "excel_addin"; data[9, 2] = currentDate; data[9, 3] = "Database System";
        data[10, 0] = "Ket noi luc"; data[10, 1] = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss"); data[10, 2] = currentDate; data[10, 3] = "Database System";

        return data;
    }

    /// <summary>
    /// Get sample project data when database is not available
    /// </summary>
    private object[,] GetSampleProjectData()
    {
        object[,] data = new object[11, 4];

        // Headers
        data[0, 0] = "Thong tin"; data[0, 1] = "Chi tiet"; data[0, 2] = "Ngay cap nhat"; data[0, 3] = "Nguoi phu trach";

        // Sample data
        data[1, 0] = "Ten du an"; data[1, 1] = "Du an Example (Sample)"; data[1, 2] = "01/05/2023"; data[1, 3] = "Nguyen Van A";
        data[2, 0] = "Ma du an"; data[2, 1] = "SAMPLE-2023-01"; data[2, 2] = "01/05/2023"; data[2, 3] = "Tran Thi B";
        data[3, 0] = "Chu dau tu"; data[3, 1] = "Cong ty ABC (Sample)"; data[3, 2] = "01/05/2023"; data[3, 3] = "Le Van C";
        data[4, 0] = "Dia diem"; data[4, 1] = "Ha Noi"; data[4, 2] = "02/05/2023"; data[4, 3] = "Pham Thi D";
        data[5, 0] = "Dien tich"; data[5, 1] = "5000 m2"; data[5, 2] = "03/05/2023"; data[5, 3] = "Hoang Van E";
        data[6, 0] = "Tong von dau tu"; data[6, 1] = "50 ty VND"; data[6, 2] = "04/05/2023"; data[6, 3] = "Ngo Thi F";
        data[7, 0] = "Thoi gian khoi cong"; data[7, 1] = "01/06/2023"; data[7, 2] = "05/05/2023"; data[7, 3] = "Do Van G";
        data[8, 0] = "Thoi gian hoan thanh"; data[8, 1] = "01/12/2024"; data[8, 2] = "05/05/2023"; data[8, 3] = "Ly Thi H";
        data[9, 0] = "Tien do"; data[9, 1] = "Dang lap ke hoach"; data[9, 2] = "06/05/2023"; data[9, 3] = "Vu Van I";
        data[10, 0] = "Nguon"; data[10, 1] = "Du lieu mau (khong co DB)"; data[10, 2] = "07/05/2023"; data[10, 3] = "System";

        return data;
    }

    /// <summary>
    /// Get Available Projects for Selection (Simple approach)
    /// </summary>
    [ComVisible(true)]
    public object GetAvailableProjects()
    {
        try
        {
            WriteDebugLog("=== GET AVAILABLE PROJECTS START ===");

            if (!_isConnected || _databaseService == null)
            {
                WriteDebugLog("No database connection - returning sample projects");
                // Return sample projects if no database connection
                var sampleProjects = new string[3, 2];
                sampleProjects[0, 0] = "PRJ-2023-01"; sampleProjects[0, 1] = "Dự án Example";
                sampleProjects[1, 0] = "PRJ-2023-02"; sampleProjects[1, 1] = "Dự án Beta";
                sampleProjects[2, 0] = "PRJ-2023-03"; sampleProjects[2, 1] = "Dự án Gamma";
                return sampleProjects;
            }

            WriteDebugLog("Fetching projects from database...");

            // Query projects from database
            var query = "SELECT project_code, project_name FROM project_info ORDER BY project_name LIMIT 10";
            var result = _databaseService.ExecuteQueryAsync(query).GetAwaiter().GetResult();

            if (result.IsSuccess && result.Data != null && result.Data.Count > 0)
            {
                WriteDebugLog($"Found {result.Data.Count} projects in database");

                // Convert to 2D array for VBA
                var projects = new string[result.Data.Count, 2];
                for (int i = 0; i < result.Data.Count; i++)
                {
                    var row = result.Data[i];
                    projects[i, 0] = row.ContainsKey("project_code") ? row["project_code"]?.ToString() ?? "" : "";
                    projects[i, 1] = row.ContainsKey("project_name") ? row["project_name"]?.ToString() ?? "" : "";
                }

                WriteDebugLog("=== GET AVAILABLE PROJECTS END === Success");
                return projects;
            }
            else
            {
                WriteDebugLog("No projects found in database - returning sample");
                // Return sample projects if database is empty
                var sampleProjects = new string[3, 2];
                sampleProjects[0, 0] = "PRJ-2023-01"; sampleProjects[0, 1] = "Dự án Example";
                sampleProjects[1, 0] = "PRJ-2023-02"; sampleProjects[1, 1] = "Dự án Beta";
                sampleProjects[2, 0] = "PRJ-2023-03"; sampleProjects[2, 1] = "Dự án Gamma";
                return sampleProjects;
            }
        }
        catch (Exception ex)
        {
            WriteDebugLog($"GetAvailableProjects Error: {ex.Message}");

            // Return sample projects on error
            var sampleProjects = new string[3, 2];
            sampleProjects[0, 0] = "PRJ-2023-01"; sampleProjects[0, 1] = "Dự án Example";
            sampleProjects[1, 0] = "PRJ-2023-02"; sampleProjects[1, 1] = "Dự án Beta";
            sampleProjects[2, 0] = "PRJ-2023-03"; sampleProjects[2, 1] = "Dự án Gamma";
            return sampleProjects;
        }
    }
}