using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows.Input;
using System.IO;
using Microsoft.Extensions.Logging;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using ExcelAddin.Infrastructure.Services;
using ExcelAddin.WPF.Services;
using ExcelAddin.Core.Models;
using SystemTask = System.Threading.Tasks.Task;
using ExcelAddin.Core.Enums;

namespace ExcelAddin.WPF.ViewModels;

/// <summary>
/// Main ViewModel cho Control Panel - tương đương Python main UI
/// </summary>
public partial class MainViewModel : ObservableObject
{
    private readonly ILogger<MainViewModel> _logger;
    private readonly IDatabaseService _databaseService;
    private readonly IExcelService _excelService;
    private readonly IDialogService _dialogService;
    private readonly INotificationService _notificationService;

    [ObservableProperty]
    private string _statusMessage = "Sẵn sàng";

    [ObservableProperty]
    private bool _isConnected;

    [ObservableProperty]
    private bool _isLoading;

    [ObservableProperty]
    private string _loadingMessage = "";

    [ObservableProperty]
    private string _currentOperation = "Sẵn sàng";

    [ObservableProperty]
    private double _progressValue;

    [ObservableProperty]
    private string _databaseInfo = "Chưa kết nối";

    [ObservableProperty]
    private ObservableCollection<ActivityItem> _recentActivities = new();

    public bool IsDisconnected => !IsConnected;

    public MainViewModel(
        ILogger<MainViewModel> logger,
        IDatabaseService databaseService,
        IExcelService excelService,
        IDialogService dialogService,
        INotificationService notificationService)
    {
        _logger = logger;
        _databaseService = databaseService;
        _excelService = excelService;
        _dialogService = dialogService;
        _notificationService = notificationService;

        InitializeCommands();
        InitializeRecentActivities();
    }

    #region Commands

    [RelayCommand]
    private async SystemTask ConnectDatabase()
    {
        try
        {
            SetLoading(true, "Đang kết nối database...");
            AddActivity("🔌", "Kết nối Database", "Đang thiết lập kết nối...");

            var connectionModel = await _dialogService.ShowDatabaseConnectionDialogAsync();
            if (connectionModel == null) return;

            var result = await _databaseService.ConnectAsync(connectionModel);

            if (result.IsSuccess)
            {
                IsConnected = true;
                DatabaseInfo = $"Đã kết nối: {connectionModel.DisplayName}";
                StatusMessage = "Kết nối database thành công";
                AddActivity("✅", "Kết nối thành công", connectionModel.DisplayName);
                _notificationService.ShowSuccess("Kết nối database thành công!");
            }
            else
            {
                _notificationService.ShowError($"Kết nối thất bại: {result.Message}");
                AddActivity("❌", "Kết nối thất bại", result.Message);
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error connecting to database");
            _notificationService.ShowError($"Lỗi kết nối: {ex.Message}");
            AddActivity("❌", "Lỗi kết nối", ex.Message);
        }
        finally
        {
            SetLoading(false);
        }
    }

    [RelayCommand]
    private async SystemTask DisconnectDatabase()
    {
        try
        {
            SetLoading(true, "Đang ngắt kết nối...");

            await _databaseService.DisconnectAsync();

            IsConnected = false;
            DatabaseInfo = "Chưa kết nối";
            StatusMessage = "Đã ngắt kết nối database";
            AddActivity("🔌", "Ngắt kết nối", "Database disconnected");
            _notificationService.ShowInfo("Đã ngắt kết nối database");
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error disconnecting from database");
            _notificationService.ShowError($"Lỗi ngắt kết nối: {ex.Message}");
        }
        finally
        {
            SetLoading(false);
        }
    }

    [RelayCommand]
    private async SystemTask TestConnection()
    {
        try
        {
            SetLoading(true, "Đang kiểm tra kết nối...");

            var isConnected = await _databaseService.IsConnectedAsync();

            if (isConnected)
            {
                _notificationService.ShowSuccess("Kết nối database hoạt động bình thường!");
                AddActivity("✅", "Kiểm tra kết nối", "Connection OK");
            }
            else
            {
                _notificationService.ShowWarning("Không có kết nối database hoạt động");
                AddActivity("⚠️", "Kiểm tra kết nối", "No active connection");
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error testing connection");
            _notificationService.ShowError($"Lỗi kiểm tra kết nối: {ex.Message}");
        }
        finally
        {
            SetLoading(false);
        }
    }

    [RelayCommand]
    private async SystemTask LoadTemplate()
    {
        try
        {
            if (!await EnsureConnected()) return;

            SetLoading(true, "Đang tải template...");
            AddActivity("📄", "Load Template", "Tạo template mặc định");

            // Create default Project Info template
            await _excelService.CreateProjectInfoTemplateAsync();

            _notificationService.ShowSuccess("Đã tạo template thành công!");
            AddActivity("✅", "Template tạo thành công", "Project Info");
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error loading template");
            _notificationService.ShowError($"Lỗi tải template: {ex.Message}");
            AddActivity("❌", "Lỗi tải template", ex.Message);
        }
        finally
        {
            SetLoading(false);
        }
    }

    [RelayCommand]
    private async SystemTask LoadProjectInfo()
    {
        await LoadSpecificTemplate(TemplateType.ProjectInfo, "Thông tin dự án");
    }

    [RelayCommand]
    private async SystemTask LoadProjectDesign()
    {
        await LoadSpecificTemplate(TemplateType.ProjectDesign, "Thiết kế dự án");
    }

    [RelayCommand]
    private async SystemTask LoadProjectCost()
    {
        await LoadSpecificTemplate(TemplateType.ProjectCost, "Chi phí dự án");
    }

    [RelayCommand]
    private async SystemTask UploadData()
    {
        try
        {
            if (!await EnsureConnected()) return;

            SetLoading(true, "Đang upload dữ liệu...");
            AddActivity("📤", "Upload dữ liệu", "Đang xử lý...");

            var worksheetData = await _excelService.ReadCurrentWorksheetAsync();
            if (worksheetData.RowCount == 0)
            {
                _notificationService.ShowWarning("Không có dữ liệu để upload");
                return;
            }

            var tableName = NormalizeTableName(worksheetData.Name);
            var success = await _excelService.UploadDataToDatabaseAsync(worksheetData, tableName);

            if (success)
            {
                _notificationService.ShowSuccess($"Đã upload {worksheetData.RowCount} dòng dữ liệu!");
                AddActivity("✅", "Upload thành công", $"{worksheetData.RowCount} rows");
            }
            else
            {
                _notificationService.ShowError("Upload dữ liệu thất bại");
                AddActivity("❌", "Upload thất bại", "Unknown error");
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error uploading data");
            _notificationService.ShowError($"Lỗi upload: {ex.Message}");
            AddActivity("❌", "Lỗi upload", ex.Message);
        }
        finally
        {
            SetLoading(false);
        }
    }

    [RelayCommand]
    private async SystemTask UploadAllData()
    {
        var confirmed = await _dialogService.ShowConfirmationAsync(
            "Upload toàn bộ dữ liệu",
            "Bạn có chắc chắn muốn upload toàn bộ dữ liệu trong sheet hiện tại?\n\n" +
            "Lưu ý: Dữ liệu hiện có trong bảng sẽ bị xóa.");

        if (confirmed)
        {
            await UploadData();
        }
    }

    [RelayCommand]
    private async SystemTask ShowData()
    {
        try
        {
            if (!await EnsureConnected()) return;

            AddActivity("👁️", "Xem dữ liệu", "Hiển thị data trong Excel");
            _notificationService.ShowInfo("Chức năng xem dữ liệu đang được phát triển");
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error showing data");
            _notificationService.ShowError($"Lỗi hiển thị dữ liệu: {ex.Message}");
        }
    }

    [RelayCommand]
    private async SystemTask RefreshData()
    {
        try
        {
            if (!await EnsureConnected()) return;

            var worksheetData = await _excelService.ReadCurrentWorksheetAsync();
            var confirmed = await _dialogService.ShowConfirmationAsync(
                "Làm mới dữ liệu",
                $"Bạn có chắc muốn làm mới dữ liệu trong bảng '{worksheetData.Name}'?\n" +
                "Dữ liệu hiện tại sẽ được thay thế bằng dữ liệu từ database.");

            if (!confirmed) return;

            SetLoading(true, "Đang làm mới dữ liệu...");
            AddActivity("🔄", "Refresh dữ liệu", worksheetData.Name);

            await _excelService.RefreshWorksheetDataAsync(worksheetData.Name);

            _notificationService.ShowSuccess("Đã làm mới dữ liệu thành công!");
            AddActivity("✅", "Refresh thành công", worksheetData.Name);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error refreshing data");
            _notificationService.ShowError($"Lỗi làm mới: {ex.Message}");
            AddActivity("❌", "Lỗi refresh", ex.Message);
        }
        finally
        {
            SetLoading(false);
        }
    }

    [RelayCommand]
    private async SystemTask ClearData()
    {
        try
        {
            var worksheetData = await _excelService.ReadCurrentWorksheetAsync();
            var confirmed = await _dialogService.ShowConfirmationAsync(
                "Xóa dữ liệu",
                $"Bạn có chắc muốn xóa dữ liệu trong bảng '{worksheetData.Name}'?");

            if (!confirmed) return;

            SetLoading(true, "Đang xóa dữ liệu...");
            AddActivity("🗑️", "Xóa dữ liệu", worksheetData.Name);

            await _excelService.ClearWorksheetDataAsync(worksheetData.Name);

            _notificationService.ShowSuccess("Đã xóa dữ liệu thành công!");
            AddActivity("✅", "Xóa thành công", worksheetData.Name);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error clearing data");
            _notificationService.ShowError($"Lỗi xóa dữ liệu: {ex.Message}");
            AddActivity("❌", "Lỗi xóa", ex.Message);
        }
        finally
        {
            SetLoading(false);
        }
    }

    [RelayCommand]
    private async SystemTask ExportExcel()
    {
        try
        {
            SetLoading(true, "Đang export Excel...");
            AddActivity("📊", "Export Excel", "Đang tạo file...");

            var worksheetData = await _excelService.ReadCurrentWorksheetAsync();
            var fileBytes = await _excelService.ExportWorksheetToExcelAsync(worksheetData.Name);

            var filePath = _dialogService.ShowSaveFileDialog(
                "Excel Files|*.xlsx",
                "Export Excel File");

            if (!string.IsNullOrEmpty(filePath))
            {
                await File.WriteAllBytesAsync(filePath, fileBytes);
                _notificationService.ShowSuccess($"Đã export thành công: {Path.GetFileName(filePath)}");
                AddActivity("✅", "Export thành công", Path.GetFileName(filePath));
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error exporting Excel");
            _notificationService.ShowError($"Lỗi export: {ex.Message}");
            AddActivity("❌", "Lỗi export", ex.Message);
        }
        finally
        {
            SetLoading(false);
        }
    }

    [RelayCommand]
    private async SystemTask OpenSettings()
    {
        try
        {
            AddActivity("⚙️", "Cài đặt", "Mở dialog cài đặt");
            await _dialogService.ShowSettingsDialogAsync();
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error opening settings");
            _notificationService.ShowError($"Lỗi mở cài đặt: {ex.Message}");
        }
    }

    #endregion

    #region Helper Methods

    private async SystemTask LoadSpecificTemplate(TemplateType templateType, string templateName)
    {
        try
        {
            if (!await EnsureConnected()) return;

            SetLoading(true, $"Đang tạo template {templateName}...");
            AddActivity("📄", $"Load {templateName}", "Đang tạo template...");

            var template = CreateTemplateByType(templateType);
            await _excelService.CreateWorksheetFromTemplateAsync(template);

            _notificationService.ShowSuccess($"Đã tạo template {templateName} thành công!");
            AddActivity("✅", "Template tạo thành công", templateName);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error loading template {TemplateType}", templateType);
            _notificationService.ShowError($"Lỗi tải template: {ex.Message}");
            AddActivity("❌", "Lỗi tải template", ex.Message);
        }
        finally
        {
            SetLoading(false);
        }
    }

    private ExcelTemplate CreateTemplateByType(TemplateType templateType)
    {
        return templateType switch
        {
            TemplateType.ProjectInfo => new ExcelTemplate
            {
                Name = "Thông tin dự án",
                Type = TemplateType.ProjectInfo,
                Headers = new[] { "Thông tin", "Chi tiết", "Ngày cập nhật", "Người phụ trách" },
                SampleData = new object[][]
                {
                    new object[] { "Tên dự án", "Dự án Example", DateTime.Now.ToString("dd/MM/yyyy"), "Nguyễn Văn A" },
                    new object[] { "Mã dự án", "PRJ-2023-01", DateTime.Now.ToString("dd/MM/yyyy"), "Trần Thị B" },
                    new object[] { "Chủ đầu tư", "Công ty ABC", DateTime.Now.ToString("dd/MM/yyyy"), "Lê Văn C" }
                },
                WorksheetName = "Thông tin dự án",
                Formatting = new TemplateFormatting
                {
                    TableStyle = "TableStyleMedium2",
                    AutoFitColumns = true
                }
            },
            TemplateType.ProjectDesign => new ExcelTemplate
            {
                Name = "Thiết kế dự án",
                Type = TemplateType.ProjectDesign,
                Headers = new[] { "Tên thiết kế", "Phiên bản", "Người thiết kế", "Trạng thái", "Ngày thiết kế" },
                SampleData = new object[][]
                {
                    new object[] { "Thiết kế tổng thể", "v1.0", "KTS Nguyễn A", "Hoàn thành", DateTime.Now.ToString("dd/MM/yyyy") },
                    new object[] { "Thiết kế kỹ thuật", "v1.0", "KS Trần B", "Đang thực hiện", DateTime.Now.ToString("dd/MM/yyyy") }
                },
                WorksheetName = "Thiết kế dự án",
                Formatting = new TemplateFormatting
                {
                    TableStyle = "TableStyleMedium3",
                    AutoFitColumns = true
                }
            },
            TemplateType.ProjectCost => new ExcelTemplate
            {
                Name = "Chi phí dự án",
                Type = TemplateType.ProjectCost,
                Headers = new[] { "Hạng mục", "Chi phí dự kiến", "Chi phí thực tế", "Chênh lệch", "Trạng thái" },
                SampleData = new object[][]
                {
                    new object[] { "Vật liệu xây dựng", 50000000, 52000000, 2000000, "Vượt dự toán" },
                    new object[] { "Nhân công", 30000000, 28000000, -2000000, "Tiết kiệm" }
                },
                WorksheetName = "Chi phí dự án",
                Formatting = new TemplateFormatting
                {
                    TableStyle = "TableStyleMedium4",
                    AutoFitColumns = true
                }
            },
            _ => throw new NotSupportedException($"Template type {templateType} not supported")
        };
    }

    private async System.Threading.Tasks.Task<bool> EnsureConnected()
    {
        if (IsConnected && await _databaseService.IsConnectedAsync())
        {
            return true;
        }

        _notificationService.ShowWarning("Vui lòng kết nối database trước khi sử dụng chức năng này");
        return false;
    }

    private void SetLoading(bool isLoading, string message = "")
    {
        IsLoading = isLoading;
        LoadingMessage = message;
        CurrentOperation = isLoading ? message : "Sẵn sàng";
    }

    private void AddActivity(string icon, string action, string details)
    {
        var activity = new ActivityItem
        {
            Icon = icon,
            Action = action,
            Details = details,
            Timestamp = DateTime.Now
        };

        RecentActivities.Insert(0, activity);

        // Keep only recent 50 activities
        while (RecentActivities.Count > 50)
        {
            RecentActivities.RemoveAt(RecentActivities.Count - 1);
        }
    }

    private string NormalizeTableName(string tableName)
    {
        return tableName.Replace(" ", "_")
                       .Replace("-", "_")
                       .Replace("(", "")
                       .Replace(")", "")
                       .ToLowerInvariant();
    }

    private void InitializeCommands()
    {
        // Commands are auto-generated by RelayCommand attributes
    }

    private void InitializeRecentActivities()
    {
        AddActivity("🚀", "Ứng dụng khởi động", "Excel Add-in C# Control Panel");
    }

    #endregion

    #region Public Methods

    public void Initialize()
    {
        try
        {
            _logger.LogInformation("Initializing MainViewModel");

            // Check initial connection status
            var connectionStatus = _databaseService.GetConnectionStatus();
            IsConnected = connectionStatus.IsConnected;

            if (IsConnected && connectionStatus.ConnectionModel != null)
            {
                DatabaseInfo = $"Đã kết nối: {connectionStatus.ConnectionModel.DisplayName}";
            }

            StatusMessage = "Ứng dụng đã sẵn sàng";
            AddActivity("✅", "Khởi tạo thành công", "Control Panel ready");
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error initializing MainViewModel");
            _notificationService.ShowError($"Lỗi khởi tạo: {ex.Message}");
        }
    }

    public async void Cleanup()
    {
        try
        {
            _logger.LogInformation("Cleaning up MainViewModel");

            if (IsConnected)
            {
                await _databaseService.DisconnectAsync();
            }

            AddActivity("👋", "Ứng dụng đóng", "Cleanup completed");
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error during cleanup");
        }
    }

    #endregion
}

/// <summary>
/// Activity item for recent activities list
/// </summary>
public class ActivityItem
{
    public string Icon { get; set; } = "";
    public string Action { get; set; } = "";
    public string Details { get; set; } = "";
    public DateTime Timestamp { get; set; }
}
