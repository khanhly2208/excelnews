using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Configuration;
using Microsoft.EntityFrameworkCore;
using System.Windows;
using ExcelAddin.Infrastructure.Data;
using ExcelAddin.Infrastructure.Services;
using ExcelAddin.WPF.ViewModels;
using ExcelAddin.WPF.Views;
using ExcelAddin.WPF.Services;

namespace ExcelAddin.WPF;

/// <summary>
/// Interaction logic for App.xaml
/// </summary>
public partial class App : Application
{
    private IHost? _host;

    protected override async void OnStartup(StartupEventArgs e)
    {
        try
        {
            // Create and configure host
            _host = CreateHostBuilder(e.Args).Build();

            // Initialize database
            await InitializeDatabaseAsync();

            // Start services
            await _host.StartAsync();

            // Show main window
            var mainWindow = _host.Services.GetRequiredService<MainWindow>();
            mainWindow.Show();

            base.OnStartup(e);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Application startup error: {ex.Message}", "Error",
                          MessageBoxButton.OK, MessageBoxImage.Error);
            Shutdown(1);
        }
    }

    protected override async void OnExit(ExitEventArgs e)
    {
        try
        {
            if (_host != null)
            {
                await _host.StopAsync();
                _host.Dispose();
            }
        }
        catch (Exception ex)
        {
            // Log error but don't prevent shutdown
            System.Diagnostics.Debug.WriteLine($"Error during shutdown: {ex.Message}");
        }

        base.OnExit(e);
    }

    private static IHostBuilder CreateHostBuilder(string[] args) =>
        Host.CreateDefaultBuilder(args)
            .ConfigureAppConfiguration((context, config) =>
            {
                config.AddJsonFile("appsettings.json", optional: false, reloadOnChange: true);
                config.AddJsonFile($"appsettings.{context.HostingEnvironment.EnvironmentName}.json",
                                 optional: true, reloadOnChange: true);
                config.AddEnvironmentVariables();
                config.AddCommandLine(args);
            })
            .ConfigureLogging((context, logging) =>
            {
                logging.ClearProviders();
                logging.AddConsole();
                logging.AddDebug();
                if (OperatingSystem.IsWindows())
                {
                    if (OperatingSystem.IsWindows()) logging.AddEventLog();
                }

                if (context.HostingEnvironment.IsDevelopment())
                {
                    logging.SetMinimumLevel(LogLevel.Debug);
                }
            })
            .ConfigureServices((context, services) =>
            {
                ConfigureServices(context.Configuration, services);
            });

    private static void ConfigureServices(IConfiguration configuration, IServiceCollection services)
    {
        // Configuration
        services.AddSingleton(configuration);

        // Database
        services.AddDbContext<ExcelAddinDbContext>(options =>
        {
            var connectionString = configuration.GetConnectionString("DefaultConnection");
            if (string.IsNullOrEmpty(connectionString))
            {
                // Use SQLite as default for development
                connectionString = "Data Source=excel_addin.db";
                options.UseSqlite(connectionString);
            }
            else
            {
                // Determine database type from connection string
                if (connectionString.Contains("Host=") || connectionString.Contains("Server=") && connectionString.Contains("Port="))
                {
                    options.UseNpgsql(connectionString); // PostgreSQL
                }
                else if (connectionString.Contains("Server=") && connectionString.Contains("Database="))
                {
                    options.UseSqlServer(connectionString); // SQL Server
                }
                else if (connectionString.Contains("Data Source=") && connectionString.EndsWith(".db"))
                {
                    options.UseSqlite(connectionString); // SQLite
                }
                else
                {
                    options.UseSqlite(connectionString); // Default to SQLite
                }
            }
        });

        // Infrastructure Services
        services.AddSingleton<IDatabaseService, DatabaseService>(); // Singleton để duy trì global state
        services.AddScoped<IExcelService, ExcelService>();

        // UI Services (Simple implementations for now)
        services.AddSingleton<IDialogService>(provider =>
        {
            var logger = provider.GetRequiredService<ILogger<SimpleDialogService>>();
            return new SimpleDialogService(logger);
        });
        services.AddSingleton<INotificationService>(provider =>
        {
            var logger = provider.GetRequiredService<ILogger<SimpleNotificationService>>();
            return new SimpleNotificationService(logger);
        });
        services.AddSingleton<IConfigurationService, ConfigurationService>();

        // ViewModels
        services.AddTransient<MainViewModel>();

        // Views
        services.AddTransient<MainWindow>();
    }

    private async System.Threading.Tasks.Task InitializeDatabaseAsync()
    {
        try
        {
            using var scope = _host!.Services.CreateScope();
            var dbContext = scope.ServiceProvider.GetRequiredService<ExcelAddinDbContext>();

            // Ensure database is created
            await dbContext.Database.EnsureCreatedAsync();

            // Apply any pending migrations
            var pendingMigrations = await dbContext.Database.GetPendingMigrationsAsync();
            if (pendingMigrations.Any())
            {
                await dbContext.Database.MigrateAsync();
            }
        }
        catch (Exception ex)
        {
            var logger = _host!.Services.GetService<ILogger<App>>();
            logger?.LogError(ex, "Failed to initialize database");
            throw;
        }
    }
}

/// <summary>
/// Simple dialog service implementation
/// </summary>
public class SimpleDialogService : IDialogService
{
    private readonly ILogger<SimpleDialogService> _logger;

    public SimpleDialogService(ILogger<SimpleDialogService> logger)
    {
        _logger = logger;
    }

    public void ShowInfo(string message, string title = "Information")
    {
        MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Information);
    }

    public void ShowWarning(string message, string title = "Warning")
    {
        MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Warning);
    }

    public void ShowError(string message, string title = "Error")
    {
        MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Error);
    }

    public async System.Threading.Tasks.Task<bool> ShowConfirmationAsync(string message, string title = "Confirmation")
    {
        return await System.Threading.Tasks.Task.FromResult(
            MessageBox.Show(message, title, MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes);
    }

    public async System.Threading.Tasks.Task<string?> ShowInputDialogAsync(string message, string title = "Input", string defaultValue = "")
    {
        return await System.Threading.Tasks.Task.FromResult(Microsoft.VisualBasic.Interaction.InputBox(message, title, defaultValue));
    }

    public string? ShowOpenFileDialog(string filter = "All files (*.*)|*.*", string title = "Open File")
    {
        var dialog = new Microsoft.Win32.OpenFileDialog
        {
            Filter = filter,
            Title = title
        };
        return dialog.ShowDialog() == true ? dialog.FileName : null;
    }

    public string? ShowSaveFileDialog(string filter = "All files (*.*)|*.*", string title = "Save File")
    {
        var dialog = new Microsoft.Win32.SaveFileDialog
        {
            Filter = filter,
            Title = title
        };
        return dialog.ShowDialog() == true ? dialog.FileName : null;
    }

    public async System.Threading.Tasks.Task<ExcelAddin.Core.Models.DatabaseConnectionModel?> ShowDatabaseConnectionDialogAsync(ExcelAddin.Core.Models.DatabaseConnectionModel? currentConnection = null)
    {
        // Simple implementation - return a default connection for now
        await System.Threading.Tasks.Task.Delay(100);
        return new ExcelAddin.Core.Models.DatabaseConnectionModel
        {
            DatabaseType = ExcelAddin.Core.Enums.DatabaseType.PostgreSQL,
            Host = "localhost",
            Port = 5432,
            Username = "postgres",
            Password = "",
            DatabaseName = "excel_addin"
        };
    }

    public async System.Threading.Tasks.Task ShowSettingsDialogAsync()
    {
        await System.Threading.Tasks.Task.Run(() =>
        {
            MessageBox.Show("Settings dialog not yet implemented", "Settings", MessageBoxButton.OK, MessageBoxImage.Information);
        });
    }
}

/// <summary>
/// Simple notification service implementation
/// </summary>
public class SimpleNotificationService : INotificationService
{
    private readonly ILogger<SimpleNotificationService> _logger;

    public SimpleNotificationService(ILogger<SimpleNotificationService> logger)
    {
        _logger = logger;
    }

    public void ShowSuccess(string message, string title = "Success")
    {
        _logger.LogInformation("Success: {Message}", message);
        MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Information);
    }

    public void ShowInfo(string message, string title = "Information")
    {
        _logger.LogInformation("Info: {Message}", message);
        MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Information);
    }

    public void ShowWarning(string message, string title = "Warning")
    {
        _logger.LogWarning("Warning: {Message}", message);
        MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Warning);
    }

    public void ShowError(string message, string title = "Error")
    {
        _logger.LogError("Error: {Message}", message);
        MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Error);
    }

    public void ShowNotification(string message, string title, ExcelAddin.Core.Enums.NotificationType type)
    {
        ShowNotification(message, title, type, TimeSpan.Zero);
    }

    public void ShowNotification(string message, string title, ExcelAddin.Core.Enums.NotificationType type, TimeSpan duration)
    {
        var image = type switch
        {
            ExcelAddin.Core.Enums.NotificationType.Success => MessageBoxImage.Information,
            ExcelAddin.Core.Enums.NotificationType.Information => MessageBoxImage.Information,
            ExcelAddin.Core.Enums.NotificationType.Warning => MessageBoxImage.Warning,
            ExcelAddin.Core.Enums.NotificationType.Error => MessageBoxImage.Error,
            _ => MessageBoxImage.Information
        };

        _logger.LogInformation("{Type}: {Message}", type, message);
        MessageBox.Show(message, title, MessageBoxButton.OK, image);
    }

    public void ClearAll()
    {
        // No-op for MessageBox implementation
        _logger.LogDebug("ClearAll notifications called");
    }
}
