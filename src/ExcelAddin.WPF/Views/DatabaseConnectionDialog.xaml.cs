using System;
using System.Windows;
using System.Windows.Controls;
using System.Threading.Tasks;
using Microsoft.Extensions.Logging;
using ExcelAddin.Core.Models;
using ExcelAddin.Core.Enums;
using ExcelAddin.Infrastructure.Services;

namespace ExcelAddin.WPF.Views;

/// <summary>
/// Database Connection Dialog - tương đương Python DatabaseDialog
/// </summary>
public partial class DatabaseConnectionDialog : Window
{
    private readonly ILogger<DatabaseConnectionDialog> _logger;
    private readonly IDatabaseService _databaseService;
    private DatabaseConnectionModel? _connectionResult;
    private bool _isConnecting = false;

    public DatabaseConnectionModel? ConnectionResult => _connectionResult;
    public bool IsConnected { get; private set; }

    public DatabaseConnectionDialog(ILogger<DatabaseConnectionDialog> logger, IDatabaseService databaseService)
    {
        InitializeComponent();
        _logger = logger;
        _databaseService = databaseService;

        InitializeDefaults();
        UpdateConnectionString();
    }

    private void InitializeDefaults()
    {
        // Set default database type to MySQL
        DatabaseTypeCombo.SelectedIndex = 0;

        // Load from current connection if exists
        var currentConnection = _databaseService.GetConnectionStatus();
        if (currentConnection.IsConnected && currentConnection.ConnectionString != null)
        {
            LoadFromConnectionString(currentConnection.ConnectionString);
        }

        // Hook up events for live connection string preview
        HostTextBox.TextChanged += (s, e) => UpdateConnectionString();
        PortTextBox.TextChanged += (s, e) => UpdateConnectionString();
        UsernameTextBox.TextChanged += (s, e) => UpdateConnectionString();
        DatabaseNameTextBox.TextChanged += (s, e) => UpdateConnectionString();
        TimeoutTextBox.TextChanged += (s, e) => UpdateConnectionString();
    }

    private void LoadFromConnectionString(string connectionString)
    {
        try
        {
            // Parse connection string to populate fields
            // This is a simplified parser - in real app you'd use proper connection string builders
            if (connectionString.Contains("Server=") || connectionString.Contains("Host="))
            {
                // Extract values from connection string
                var parts = connectionString.Split(';');
                foreach (var part in parts)
                {
                    var keyValue = part.Split('=');
                    if (keyValue.Length == 2)
                    {
                        var key = keyValue[0].Trim().ToLower();
                        var value = keyValue[1].Trim();

                        switch (key)
                        {
                            case "server":
                            case "host":
                                HostTextBox.Text = value;
                                break;
                            case "port":
                                PortTextBox.Text = value;
                                break;
                            case "user":
                            case "uid":
                            case "username":
                                UsernameTextBox.Text = value;
                                break;
                            case "database":
                            case "initial catalog":
                                DatabaseNameTextBox.Text = value;
                                break;
                            case "connection timeout":
                            case "timeout":
                                TimeoutTextBox.Text = value;
                                break;
                        }
                    }
                }
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error parsing connection string");
        }
    }

    private void UseMockCheckBox_Checked(object sender, RoutedEventArgs e)
    {
        // Disable all input fields when using mock database
        SetInputFieldsEnabled(false);
        ShowStatus("Sẽ sử dụng cơ sở dữ liệu ảo để test", StatusType.Info);
        UpdateConnectionString();
    }

    private void UseMockCheckBox_Unchecked(object sender, RoutedEventArgs e)
    {
        // Enable all input fields
        SetInputFieldsEnabled(true);
        ShowStatus("Nhập thông tin kết nối thực", StatusType.Info);
        UpdateConnectionString();
    }

    private void SetInputFieldsEnabled(bool enabled)
    {
        DatabaseTypeCombo.IsEnabled = enabled;
        HostTextBox.IsEnabled = enabled;
        PortTextBox.IsEnabled = enabled;
        UsernameTextBox.IsEnabled = enabled;
        PasswordBox.IsEnabled = enabled;
        DatabaseNameTextBox.IsEnabled = enabled;
        TimeoutTextBox.IsEnabled = enabled;
    }

    private void DatabaseTypeCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (DatabaseTypeCombo.SelectedItem is ComboBoxItem selectedItem)
        {
            var dbType = selectedItem.Tag?.ToString();

            // Update default port based on database type
            switch (dbType)
            {
                case "mysql":
                    PortTextBox.Text = "3306";
                    break;
                case "postgresql":
                    PortTextBox.Text = "5432";
                    break;
                case "sqlserver":
                    PortTextBox.Text = "1433";
                    break;
                case "sqlite":
                    PortTextBox.Text = "";
                    HostTextBox.Text = "";
                    break;
            }

            UpdateConnectionString();
        }
    }

    private void UpdateConnectionString()
    {
        try
        {
            if (UseMockCheckBox.IsChecked == true)
            {
                ConnectionStringPreview.Text = "Mock Database - Không cần connection string";
                return;
            }

            var selectedItem = DatabaseTypeCombo.SelectedItem as ComboBoxItem;
            var dbType = selectedItem?.Tag?.ToString() ?? "mysql";

            string connectionString = dbType switch
            {
                "mysql" => $"Server={HostTextBox.Text};Port={PortTextBox.Text};Database={DatabaseNameTextBox.Text};Uid={UsernameTextBox.Text};Connection Timeout={TimeoutTextBox.Text};",
                "postgresql" => $"Host={HostTextBox.Text};Port={PortTextBox.Text};Database={DatabaseNameTextBox.Text};Username={UsernameTextBox.Text};Timeout={TimeoutTextBox.Text};",
                "sqlserver" => $"Server={HostTextBox.Text},{PortTextBox.Text};Database={DatabaseNameTextBox.Text};User Id={UsernameTextBox.Text};Connection Timeout={TimeoutTextBox.Text};",
                "sqlite" => $"Data Source={DatabaseNameTextBox.Text}.db;",
                _ => ""
            };

            ConnectionStringPreview.Text = connectionString;
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error updating connection string preview");
            ConnectionStringPreview.Text = "Error generating connection string";
        }
    }

    private async void TestConnectionButton_Click(object sender, RoutedEventArgs e)
    {
        if (_isConnecting) return;

        try
        {
            _isConnecting = true;
            SetButtonsEnabled(false);
            ShowProgress("Đang test kết nối...");

            var connectionModel = CreateConnectionModel();

            var result = await _databaseService.TestConnectionAsync(connectionModel);

            if (result.IsSuccess)
            {
                ShowStatus("✓ Kết nối thành công!", StatusType.Success);
            }
            else
            {
                ShowStatus($"✗ Kết nối thất bại: {result.Message}", StatusType.Error);
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error testing database connection");
            ShowStatus($"✗ Lỗi test kết nối: {ex.Message}", StatusType.Error);
        }
        finally
        {
            _isConnecting = false;
            SetButtonsEnabled(true);
            HideProgress();
        }
    }

    private async void ConnectButton_Click(object sender, RoutedEventArgs e)
    {
        if (_isConnecting) return;

        try
        {
            _isConnecting = true;
            SetButtonsEnabled(false);
            ShowProgress("Đang kết nối database...");

            var connectionModel = CreateConnectionModel();

            var result = await _databaseService.ConnectAsync(connectionModel);

            if (result.IsSuccess)
            {
                _connectionResult = connectionModel;
                IsConnected = true;
                ShowStatus("✓ Kết nối thành công!", StatusType.Success);

                // Wait a moment to show success message, then close
                await Task.Delay(1000);
                DialogResult = true;
                Close();
            }
            else
            {
                ShowStatus($"✗ Kết nối thất bại: {result.Message}", StatusType.Error);
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error connecting to database");
            ShowStatus($"✗ Lỗi kết nối: {ex.Message}", StatusType.Error);
        }
        finally
        {
            _isConnecting = false;
            SetButtonsEnabled(true);
            HideProgress();
        }
    }

    private void CancelButton_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }

    private DatabaseConnectionModel CreateConnectionModel()
    {
        var selectedItem = DatabaseTypeCombo.SelectedItem as ComboBoxItem;
        var dbType = selectedItem?.Tag?.ToString() ?? "mysql";

        var databaseType = dbType switch
        {
            "mysql" => DatabaseType.MySQL,
            "postgresql" => DatabaseType.PostgreSQL,
            "sqlserver" => DatabaseType.SQLServer,  // Fixed: SQLServer not SqlServer
            "sqlite" => DatabaseType.SQLite,
            _ => DatabaseType.MySQL
        };

        return new DatabaseConnectionModel
        {
            DatabaseType = databaseType,
            Host = HostTextBox.Text,
            Port = int.TryParse(PortTextBox.Text, out var port) ? port : GetDefaultPort(databaseType),
            Username = UsernameTextBox.Text,
            Password = PasswordBox.Password,
            DatabaseName = DatabaseNameTextBox.Text,
            Timeout = int.TryParse(TimeoutTextBox.Text, out var timeout) ? timeout : 30,  // Fixed: Timeout not ConnectionTimeout
            UseMockDatabase = UseMockCheckBox.IsChecked == true
        };
    }

    private static int GetDefaultPort(DatabaseType dbType)
    {
        return dbType switch
        {
            DatabaseType.MySQL => 3306,
            DatabaseType.PostgreSQL => 5432,
            DatabaseType.SQLServer => 1433,  // Fixed: SQLServer not SqlServer
            DatabaseType.SQLite => 0,
            _ => 3306
        };
    }

    private void ShowStatus(string message, StatusType type)
    {
        StatusBorder.Visibility = Visibility.Visible;
        StatusText.Text = message;

        switch (type)
        {
            case StatusType.Success:
                StatusBorder.Background = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(232, 245, 233));
                StatusBorder.BorderBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(76, 175, 80));
                StatusIcon.Text = "✓";
                StatusIcon.Foreground = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(76, 175, 80));
                break;
            case StatusType.Error:
                StatusBorder.Background = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(255, 235, 238));
                StatusBorder.BorderBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(244, 67, 54));
                StatusIcon.Text = "✗";
                StatusIcon.Foreground = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(244, 67, 54));
                break;
            case StatusType.Info:
                StatusBorder.Background = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(227, 242, 253));
                StatusBorder.BorderBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(33, 150, 243));
                StatusIcon.Text = "ℹ";
                StatusIcon.Foreground = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(33, 150, 243));
                break;
        }
    }

    private void ShowProgress(string message)
    {
        ProgressBar.Visibility = Visibility.Visible;
        ShowStatus(message, StatusType.Info);
    }

    private void HideProgress()
    {
        ProgressBar.Visibility = Visibility.Collapsed;
    }

    private void SetButtonsEnabled(bool enabled)
    {
        TestConnectionButton.IsEnabled = enabled;
        ConnectButton.IsEnabled = enabled;
        CancelButton.IsEnabled = enabled;
    }

    private enum StatusType
    {
        Info,
        Success,
        Error
    }
}