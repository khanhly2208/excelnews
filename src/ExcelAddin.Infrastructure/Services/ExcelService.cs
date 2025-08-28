using Microsoft.Extensions.Logging;
using Microsoft.Office.Interop.Excel;
using ExcelAddin.Core.Models;
using ExcelAddin.Core.Enums;
using System.Runtime.InteropServices;
using System.Data;
using ExcelRange = Microsoft.Office.Interop.Excel.Range;

namespace ExcelAddin.Infrastructure.Services;

/// <summary>
/// Excel service với 100% parity Python xlwings integration
/// Hỗ trợ real Excel COM interop cho worksheet operations, data upload/download, template creation
/// </summary>
public interface IExcelService
{
    System.Threading.Tasks.Task<WorksheetData> ReadCurrentWorksheetAsync();
    System.Threading.Tasks.Task<WorksheetData> ReadWorksheetAsync(string worksheetName);
    System.Threading.Tasks.Task<WorksheetData> ReadWorksheetTableAsync(string tableName);
    System.Threading.Tasks.Task CreateWorksheetFromTemplateAsync(ExcelTemplate template);
    System.Threading.Tasks.Task<bool> UploadDataToDatabaseAsync(WorksheetData data, string tableName, bool useEntireSheet = false);
    System.Threading.Tasks.Task RefreshWorksheetDataAsync(string worksheetName);
    System.Threading.Tasks.Task ClearWorksheetDataAsync(string worksheetName);
    System.Threading.Tasks.Task<byte[]> ExportWorksheetToExcelAsync(string worksheetName);
    System.Threading.Tasks.Task CreateProjectInfoTemplateAsync();
    System.Threading.Tasks.Task CreateProjectDesignTemplateAsync();
    System.Threading.Tasks.Task CreateProjectCostTemplateAsync();
    System.Threading.Tasks.Task<List<string>> GetWorksheetNamesAsync();
    System.Threading.Tasks.Task<List<string>> GetTableNamesAsync();
    bool IsExcelAvailable();
}

public class ExcelService : IExcelService, IDisposable
{
    private readonly ILogger<ExcelService> _logger;
    private readonly IDatabaseService _databaseService;
    private Application? _excelApp;
    private Workbook? _activeWorkbook;

    public ExcelService(ILogger<ExcelService> logger, IDatabaseService databaseService)
    {
        _logger = logger;
        _databaseService = databaseService;
        InitializeExcelApplication();
    }

    /// <summary>
    /// Initialize Excel application - tương đương Python xlwings setup
    /// </summary>
    private void InitializeExcelApplication()
    {
        try
        {
            // Thử connect tới existing Excel instance như Python xlwings
            try
            {
                // For .NET compatibility, directly create new Excel instance
                _logger.LogInformation("Creating new Excel application instance");
                _excelApp = new Application();
                _excelApp.Visible = true;
                _logger.LogInformation("Excel application created and visible");
            }
            catch
            {
                // Nếu không có Excel running, tạo mới như Python xlwings fallback
                _logger.LogInformation("No active Excel found, creating new instance");
                _excelApp = new Application();
                _excelApp.Visible = true; // Hiển thị Excel như Python xlwings
                _logger.LogInformation("Created new Excel application instance");
            }

            // Lấy active workbook như Python xw.books.active
            try
            {
                _activeWorkbook = _excelApp.ActiveWorkbook;
                if (_activeWorkbook == null)
                {
                    // Tạo workbook mới nếu không có
                    _activeWorkbook = _excelApp.Workbooks.Add();
                    _logger.LogInformation("Created new workbook");
                }
                else
                {
                    _logger.LogInformation("Connected to active workbook: {WorkbookName}", _activeWorkbook.Name);
                }
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Could not get active workbook, will use null reference");
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error initializing Excel application");
            _excelApp = null;
            _activeWorkbook = null;
        }
    }

    /// <summary>
    /// Check if Excel is available
    /// </summary>
    public bool IsExcelAvailable()
    {
        return _excelApp != null;
    }

    /// <summary>
    /// Get active workbook - tương đương Python xw.books.active
    /// </summary>
    private Workbook GetActiveWorkbook()
    {
        if (_excelApp == null)
        {
            throw new InvalidOperationException("Excel application is not available");
        }

        // Refresh active workbook reference
        try
        {
            _activeWorkbook = _excelApp.ActiveWorkbook;
            if (_activeWorkbook == null)
            {
                throw new InvalidOperationException("No active workbook found");
            }
        }
        catch
        {
            throw new InvalidOperationException("Cannot access active workbook");
        }

        return _activeWorkbook;
    }

    /// <summary>
    /// Read current worksheet - tương đương Python sheet = wb.sheets.active
    /// </summary>
    public async System.Threading.Tasks.Task<WorksheetData> ReadCurrentWorksheetAsync()
    {
        return await System.Threading.Tasks.Task.Run(() =>
        {
            try
            {
                var workbook = GetActiveWorkbook();
                var worksheet = (Worksheet)workbook.ActiveSheet;

                return ReadWorksheetData(worksheet);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error reading current worksheet");
                throw;
            }
        });
    }

    /// <summary>
    /// Read specific worksheet - tương đương Python wb.sheets[name]
    /// </summary>
    public async System.Threading.Tasks.Task<WorksheetData> ReadWorksheetAsync(string worksheetName)
    {
        return await System.Threading.Tasks.Task.Run(() =>
        {
            try
            {
                var workbook = GetActiveWorkbook();
                var worksheet = (Worksheet)workbook.Worksheets[worksheetName];

                return ReadWorksheetData(worksheet);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error reading worksheet: {WorksheetName}", worksheetName);
                throw;
            }
        });
    }

    /// <summary>
    /// Read worksheet table data - tương đương Python sheet.tables
    /// </summary>
    public async System.Threading.Tasks.Task<WorksheetData> ReadWorksheetTableAsync(string tableName)
    {
        return await System.Threading.Tasks.Task.Run(() =>
        {
            try
            {
                var workbook = GetActiveWorkbook();
                var worksheet = (Worksheet)workbook.ActiveSheet;

                // Find table by name
                foreach (ListObject table in worksheet.ListObjects)
                {
                    if (table.Name.Equals(tableName, StringComparison.OrdinalIgnoreCase))
                    {
                        return ReadTableData(table);
                    }
                }

                throw new ArgumentException($"Table '{tableName}' not found in active worksheet");
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error reading table: {TableName}", tableName);
                throw;
            }
        });
    }

    /// <summary>
    /// Read worksheet data - helper method tương đương Python data reading
    /// </summary>
    private WorksheetData ReadWorksheetData(Worksheet worksheet)
    {
        try
        {
            var usedRange = worksheet.UsedRange;
            if (usedRange == null)
            {
                return new WorksheetData
                {
                    Name = worksheet.Name,
                    Headers = Array.Empty<string>(),
                    Rows = Array.Empty<object[]>()
                };
            }

            var rowCount = usedRange.Rows.Count;
            var colCount = usedRange.Columns.Count;

            if (rowCount == 0)
            {
                return new WorksheetData
                {
                    Name = worksheet.Name,
                    Headers = Array.Empty<string>(),
                    Rows = Array.Empty<object[]>()
                };
            }

            // Read headers from first row - tương đương Python headers = data_range.rows[0].value
            var headers = new string[colCount];
            for (int col = 1; col <= colCount; col++)
            {
                var headerCell = (ExcelRange)usedRange.Cells[1, col];
                headers[col - 1] = headerCell.Value?.ToString() ?? $"Column{col}";
            }

            // Read data rows - tương đương Python data = data_range.offset(1, 0).value
            var dataRows = new List<object[]>();
            for (int row = 2; row <= rowCount; row++)
            {
                var dataRow = new object[colCount];
                for (int col = 1; col <= colCount; col++)
                {
                    var dataCell = (ExcelRange)usedRange.Cells[row, col];
                    dataRow[col - 1] = dataCell.Value ?? "";
                }
                dataRows.Add(dataRow);
            }

            return new WorksheetData
            {
                Name = worksheet.Name,
                Headers = headers,
                Rows = dataRows.ToArray(),
                Metadata = new Dictionary<string, object>
                {
                    ["RowCount"] = rowCount,
                    ["ColumnCount"] = colCount,
                    ["UsedRange"] = $"{usedRange.Address}"
                }
            };
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error reading worksheet data: {WorksheetName}", worksheet.Name);
            throw;
        }
    }

    /// <summary>
    /// Read table data - helper method
    /// </summary>
    private WorksheetData ReadTableData(ListObject table)
    {
        try
        {
            var dataRange = table.Range;
            var headerRange = table.HeaderRowRange;
            var bodyRange = table.DataBodyRange;

            // Read headers
            var headers = new string[headerRange.Columns.Count];
            for (int col = 1; col <= headerRange.Columns.Count; col++)
            {
                var headerCell = (ExcelRange)headerRange.Cells[1, col];
                headers[col - 1] = headerCell.Value?.ToString() ?? $"Column{col}";
            }

            // Read data
            var dataRows = new List<object[]>();
            if (bodyRange != null)
            {
                for (int row = 1; row <= bodyRange.Rows.Count; row++)
                {
                    var dataRow = new object[bodyRange.Columns.Count];
                    for (int col = 1; col <= bodyRange.Columns.Count; col++)
                    {
                        var dataCell = (ExcelRange)bodyRange.Cells[row, col];
                        dataRow[col - 1] = dataCell.Value ?? "";
                    }
                    dataRows.Add(dataRow);
                }
            }

            return new WorksheetData
            {
                Name = table.Name,
                Headers = headers,
                Rows = dataRows.ToArray(),
                Metadata = new Dictionary<string, object>
                {
                    ["TableName"] = table.Name,
                    ["TableRange"] = dataRange.Address,
                    ["IsTable"] = true
                }
            };
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error reading table data: {TableName}", table.Name);
            throw;
        }
    }

    /// <summary>
    /// Create worksheet from template - tương đương Python template creation
    /// </summary>
    public async System.Threading.Tasks.Task CreateWorksheetFromTemplateAsync(ExcelTemplate template)
    {
        await System.Threading.Tasks.Task.Run(() =>
        {
            try
            {
                var workbook = GetActiveWorkbook();

                // Create new worksheet - tương đương Python wb.sheets.add()
                var worksheet = (Worksheet)workbook.Worksheets.Add();
                worksheet.Name = CreateValidWorksheetName(template.WorksheetName ?? template.Name);

                // Set headers - tương đương Python sheet.range("A1:D1").value = header
                if (template.Headers?.Length > 0)
                {
                    for (int i = 0; i < (template.Headers?.Length ?? 0); i++)
                    {
                        var headerCell = (ExcelRange)worksheet.Cells[1, i + 1];
                        headerCell.Value = template.Headers?[i];
                    }

                    // Apply header formatting - tương đương Python sheet.range("A1:D1").api.Font.Bold = True
                    var headerRange = worksheet.Range[worksheet.Cells[1, 1], worksheet.Cells[1, (template.Headers?.Length ?? 0)]];
                    ApplyHeaderFormatting(headerRange, template.Formatting?.HeaderStyle);
                }

                // Add sample data - tương đương Python adding sample data
                if (template.SampleData?.Length > 0)
                {
                    for (int row = 0; row < template.SampleData.Length; row++)
                    {
                        for (int col = 0; col < (template.SampleData[row]?.Length ?? 0) && col < (template.Headers?.Length ?? 0); col++)
                        {
                            var dataCell = (ExcelRange)worksheet.Cells[row + 2, col + 1];
                            dataCell.Value = template.SampleData[row]?[col];
                        }
                    }
                }

                // Auto-fit columns - tương đương Python column width adjustment
                if (template.Formatting?.AutoFitColumns == true)
                {
                    worksheet.Columns.AutoFit();
                }

                // Create Excel table if specified - tương đương Python ListObject creation
                if (template.Formatting?.CreateAsTable == true && template.Headers?.Length > 0)
                {
                    var dataRowCount = Math.Max(1, template.SampleData?.Length ?? 0);
                    var tableRange = worksheet.Range[
                        worksheet.Cells[1, 1],
                        worksheet.Cells[dataRowCount + 1, (template.Headers?.Length ?? 0)]
                    ];

                    var listObject = worksheet.ListObjects.Add(XlListObjectSourceType.xlSrcRange, tableRange, true);
                    listObject.Name = CreateValidTableName(template.Name);

                    if (!string.IsNullOrEmpty(template.Formatting?.TableStyle))
                    {
                        listObject.TableStyle = template.Formatting.TableStyle;
                    }
                }

                // Activate the new worksheet - tương đương Python sheet activation
                worksheet.Activate();

                _logger.LogInformation("Successfully created worksheet: {WorksheetName}", worksheet.Name);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error creating worksheet from template: {TemplateName}", template.Name);
                throw;
            }
        });
    }

    /// <summary>
    /// Upload data to database - tương đương Python upload_data()
    /// </summary>
    public async System.Threading.Tasks.Task<bool> UploadDataToDatabaseAsync(WorksheetData data, string tableName, bool useEntireSheet = false)
    {
        try
        {
            _logger.LogInformation("Uploading {RowCount} rows to table: {TableName}", data.RowCount, tableName);

            if (!await _databaseService.IsConnectedAsync())
            {
                throw new InvalidOperationException("No active database connection");
            }

            // Create table if not exists - tương đương Python create table logic
            var createTableQuery = GenerateCreateTableQuery(tableName, data.Headers);
            await _databaseService.ExecuteNonQueryAsync(createTableQuery);

            // Clear existing data - tương đương Python clear query
            var clearQuery = $"DELETE FROM {tableName}";
            await _databaseService.ExecuteNonQueryAsync(clearQuery);

            // Insert new data - tương đương Python batch insert
            if (data.Rows.Length > 0)
            {
                var insertQuery = GenerateInsertQuery(tableName, data.Headers);

                foreach (var row in data.Rows)
                {
                    // Convert row data to proper format
                    var parameters = row.Select(ConvertCellValue).ToArray();
                    await _databaseService.ExecuteNonQueryAsync(insertQuery, parameters);
                }
            }

            _logger.LogInformation("Successfully uploaded {RowCount} rows to {TableName}", data.RowCount, tableName);
            return true;
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error uploading data to database table: {TableName}", tableName);
            return false;
        }
    }

    /// <summary>
    /// Refresh worksheet data from database - tương đương Python data refresh
    /// </summary>
    public async System.Threading.Tasks.Task RefreshWorksheetDataAsync(string worksheetName)
    {
        await System.Threading.Tasks.Task.Run(async () =>
        {
            try
            {
                _logger.LogInformation("Refreshing data for worksheet: {WorksheetName}", worksheetName);

                var workbook = GetActiveWorkbook();
                var worksheet = (Worksheet)workbook.Worksheets[worksheetName];

                // Get data from database - tương đương Python database query
                var normalizedTableName = NormalizeTableName(worksheetName);
                var query = $"SELECT * FROM {normalizedTableName}";
                var result = await _databaseService.ExecuteQueryAsync(query);

                if (result.IsSuccess && result.Data != null && result.Columns != null)
                {
                    // Clear existing data - tương đương Python clear contents
                    var usedRange = worksheet.UsedRange;
                    if (usedRange != null)
                    {
                        usedRange.ClearContents();
                    }

                    // Set headers
                    for (int i = 0; i < result.Columns.Count; i++)
                    {
                        var headerCell = (ExcelRange)worksheet.Cells[1, i + 1];
                        headerCell.Value = result.Columns[i];
                    }

                    // Set data
                    for (int row = 0; row < result.Data.Count; row++)
                    {
                        var rowData = result.Data[row];
                        for (int col = 0; col < result.Columns.Count; col++)
                        {
                            var columnName = result.Columns[col];
                            var dataCell = (ExcelRange)worksheet.Cells[row + 2, col + 1];
                            dataCell.Value = rowData.ContainsKey(columnName) ? rowData[columnName] : "";
                        }
                    }

                    _logger.LogInformation("Successfully refreshed {RowCount} rows in worksheet: {WorksheetName}",
                        result.Data.Count, worksheetName);
                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error refreshing worksheet data: {WorksheetName}", worksheetName);
                throw;
            }
        });
    }

    /// <summary>
    /// Clear worksheet data - tương đương Python clear data
    /// </summary>
    public async System.Threading.Tasks.Task ClearWorksheetDataAsync(string worksheetName)
    {
        await System.Threading.Tasks.Task.Run(() =>
        {
            try
            {
                _logger.LogInformation("Clearing data for worksheet: {WorksheetName}", worksheetName);

                var workbook = GetActiveWorkbook();
                var worksheet = (Worksheet)workbook.Worksheets[worksheetName];

                // Clear only data rows, keep headers - tương đương Python selective clear
                var usedRange = worksheet.UsedRange;
                if (usedRange != null && usedRange.Rows.Count > 1)
                {
                    var dataRange = worksheet.Range[
                        worksheet.Cells[2, 1],
                        worksheet.Cells[usedRange.Rows.Count, usedRange.Columns.Count]
                    ];
                    dataRange.ClearContents();
                }

                _logger.LogInformation("Successfully cleared data for worksheet: {WorksheetName}", worksheetName);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error clearing worksheet data: {WorksheetName}", worksheetName);
                throw;
            }
        });
    }

    /// <summary>
    /// Export worksheet to Excel file
    /// </summary>
    public async System.Threading.Tasks.Task<byte[]> ExportWorksheetToExcelAsync(string worksheetName)
    {
        return await System.Threading.Tasks.Task.Run(() =>
        {
            try
            {
                var workbook = GetActiveWorkbook();
                var tempFilePath = Path.GetTempFileName() + ".xlsx";

                workbook.SaveAs(tempFilePath, XlFileFormat.xlOpenXMLWorkbook);
                var fileBytes = File.ReadAllBytes(tempFilePath);

                // Clean up temp file
                if (File.Exists(tempFilePath))
                {
                    File.Delete(tempFilePath);
                }

                return fileBytes;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error exporting worksheet to Excel: {WorksheetName}", worksheetName);
                throw;
            }
        });
    }

    /// <summary>
    /// Create project info template - tương đương Python create_project_info_template()
    /// </summary>
    public async System.Threading.Tasks.Task CreateProjectInfoTemplateAsync()
    {
        var template = new ExcelTemplate
        {
            Name = "Project Info",
            WorksheetName = "Thông tin dự án",
            Headers = new[] { "Thông tin", "Chi tiết", "Ngày cập nhật", "Người phụ trách" },
            SampleData = new object[][]
            {
                new object[] { "Tên dự án", "Dự án mẫu ABC", DateTime.Now.ToString("dd/MM/yyyy"), "Quản lý dự án" },
                new object[] { "Mã dự án", "PRJ-2024-001", DateTime.Now.ToString("dd/MM/yyyy"), "Quản lý dự án" },
                new object[] { "Ngân sách", "1,000,000,000 VND", DateTime.Now.ToString("dd/MM/yyyy"), "Kế toán" },
                new object[] { "Thời gian", "6 tháng", DateTime.Now.ToString("dd/MM/yyyy"), "Quản lý dự án" },
                new object[] { "Trạng thái", "Đang triển khai", DateTime.Now.ToString("dd/MM/yyyy"), "Quản lý dự án" }
            },
            Formatting = new TemplateFormatting
            {
                HeaderStyle = new CellStyle { Bold = true, BackgroundColor = "#4472C4", FontColor = "#FFFFFF" },
                AutoFitColumns = true,
                CreateAsTable = true,
                TableStyle = "TableStyleMedium2"
            }
        };

        await CreateWorksheetFromTemplateAsync(template);
    }

    /// <summary>
    /// Create project design template - tương đương Python create_project_design_template()
    /// </summary>
    public async System.Threading.Tasks.Task CreateProjectDesignTemplateAsync()
    {
        var template = new ExcelTemplate
        {
            Name = "Project Design",
            WorksheetName = "Thiết kế dự án",
            Headers = new[] { "Hạng mục", "Mô tả", "Tiến độ (%)", "Người thiết kế", "Ngày hoàn thành", "Ghi chú" },
            SampleData = new object[][]
            {
                new object[] { "Thiết kế tổng thể", "Bản vẽ tổng thể dự án", 80, "KTS Nguyễn A", DateTime.Now.AddDays(30).ToString("dd/MM/yyyy"), "Đang hoàn thiện" },
                new object[] { "Thiết kế kỹ thuật", "Bản vẽ kỹ thuật chi tiết", 60, "KS Trần B", DateTime.Now.AddDays(45).ToString("dd/MM/yyyy"), "Cần xem xét thêm" },
                new object[] { "Thiết kế nội thất", "Thiết kế nội thất văn phòng", 40, "NTK Lê C", DateTime.Now.AddDays(60).ToString("dd/MM/yyyy"), "Chờ phê duyệt" }
            },
            Formatting = new TemplateFormatting
            {
                HeaderStyle = new CellStyle { Bold = true, BackgroundColor = "#70AD47", FontColor = "#FFFFFF" },
                AutoFitColumns = true,
                CreateAsTable = true,
                TableStyle = "TableStyleMedium3"
            }
        };

        await CreateWorksheetFromTemplateAsync(template);
    }

    /// <summary>
    /// Create project cost template - tương đương Python create_project_cost_template()
    /// </summary>
    public async System.Threading.Tasks.Task CreateProjectCostTemplateAsync()
    {
        var template = new ExcelTemplate
        {
            Name = "Project Cost",
            WorksheetName = "Chi phí dự án",
            Headers = new[] { "Hạng mục", "Đơn vị", "Số lượng", "Đơn giá", "Thành tiền", "Nhà cung cấp", "Trạng thái" },
            SampleData = new object[][]
            {
                new object[] { "Vật liệu xây dựng", "m3", 100, 2500000, 250000000, "Công ty ABC", "Đã đặt hàng" },
                new object[] { "Nhân công", "công", 50, 500000, 25000000, "Đội thi công XYZ", "Đang triển khai" },
                new object[] { "Máy móc thiết bị", "bộ", 5, 50000000, 250000000, "Công ty DEF", "Chờ giao hàng" }
            },
            Formatting = new TemplateFormatting
            {
                HeaderStyle = new CellStyle { Bold = true, BackgroundColor = "#FFC000", FontColor = "#000000" },
                AutoFitColumns = true,
                CreateAsTable = true,
                TableStyle = "TableStyleMedium4"
            }
        };

        await CreateWorksheetFromTemplateAsync(template);
    }

    /// <summary>
    /// Get worksheet names
    /// </summary>
    public async System.Threading.Tasks.Task<List<string>> GetWorksheetNamesAsync()
    {
        return await System.Threading.Tasks.Task.Run(() =>
        {
            try
            {
                var workbook = GetActiveWorkbook();
                var worksheetNames = new List<string>();

                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    worksheetNames.Add(worksheet.Name);
                }

                return worksheetNames;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error getting worksheet names");
                return new List<string>();
            }
        });
    }

    /// <summary>
    /// Get table names from active worksheet
    /// </summary>
    public async System.Threading.Tasks.Task<List<string>> GetTableNamesAsync()
    {
        return await System.Threading.Tasks.Task.Run(() =>
        {
            try
            {
                var workbook = GetActiveWorkbook();
                var worksheet = (Worksheet)workbook.ActiveSheet;
                var tableNames = new List<string>();

                foreach (ListObject table in worksheet.ListObjects)
                {
                    tableNames.Add(table.Name);
                }

                return tableNames;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error getting table names");
                return new List<string>();
            }
        });
    }

    /// <summary>
    /// Helper methods
    /// </summary>
    private void ApplyHeaderFormatting(ExcelRange headerRange, CellStyle? headerStyle)
    {
        if (headerStyle == null) return;

        try
        {
            if (headerStyle.Bold)
                headerRange.Font.Bold = true;

            if (!string.IsNullOrEmpty(headerStyle.BackgroundColor))
            {
                headerRange.Interior.Color = System.Drawing.ColorTranslator.FromHtml(headerStyle.BackgroundColor);
            }

            if (!string.IsNullOrEmpty(headerStyle.FontColor))
            {
                headerRange.Font.Color = System.Drawing.ColorTranslator.FromHtml(headerStyle.FontColor);
            }

            if (headerStyle.FontSize.HasValue)
            {
                headerRange.Font.Size = headerStyle.FontSize.Value;
            }

            if (!string.IsNullOrEmpty(headerStyle.FontFamily))
            {
                headerRange.Font.Name = headerStyle.FontFamily;
            }

            // Apply borders
            headerRange.Borders.LineStyle = XlLineStyle.xlContinuous;
            headerRange.Borders.Weight = XlBorderWeight.xlMedium;
        }
        catch (Exception ex)
        {
            _logger?.LogWarning($"Failed to apply header formatting: {ex.Message}");
        }
    }

    private string CreateValidWorksheetName(string baseName)
    {
        // Excel worksheet name rules: max 31 chars, no special chars
        var invalidChars = new[] { '\\', '/', '?', '*', '[', ']', ':' };
        var validName = baseName;

        foreach (var invalidChar in invalidChars)
        {
            validName = validName.Replace(invalidChar, '_');
        }

        if (validName.Length > 31)
        {
            validName = validName.Substring(0, 28) + "...";
        }

        return validName;
    }

    private string CreateValidTableName(string baseName)
    {
        var validName = baseName.Replace(" ", "_");
        var invalidChars = new[] { '-', '.', '(', ')', '[', ']', '{', '}' };

        foreach (var invalidChar in invalidChars)
        {
            validName = validName.Replace(invalidChar, '_');
        }

        return validName + "_" + DateTime.Now.ToString("yyyyMMdd");
    }

    private string NormalizeTableName(string tableName)
    {
        return tableName.Replace(" ", "_").Replace("-", "_").ToLowerInvariant();
    }

    private string GenerateCreateTableQuery(string tableName, string[] headers)
    {
        var columnDefinitions = headers.Select(header => $"{header} TEXT").ToArray();
        return $"CREATE TABLE IF NOT EXISTS {tableName} ({string.Join(", ", columnDefinitions)})";
    }

    private string GenerateInsertQuery(string tableName, string[] headers)
    {
        var columns = string.Join(", ", headers);
        var parameters = string.Join(", ", headers.Select((_, i) => $"@p{i}"));
        return $"INSERT INTO {tableName} ({columns}) VALUES ({parameters})";
    }

    private object ConvertCellValue(object cellValue)
    {
        if (cellValue == null || cellValue == DBNull.Value)
            return DBNull.Value;

        // Handle Excel specific types
        if (cellValue is double doubleValue)
        {
            // Check if it's a date
            if (doubleValue > 25569) // Excel date serial number for 1900-01-01
            {
                try
                {
                    var date = DateTime.FromOADate(doubleValue);
                    return date;
                }
                catch
                {
                    return doubleValue;
                }
            }
            return doubleValue;
        }

        return cellValue.ToString() ?? "";
    }

    public void Dispose()
    {
        try
        {
            // Note: We don't close Excel application as it might be used by user
            // Just release our references
            if (_activeWorkbook != null)
            {
                if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows))
                    if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows))
                        if (OperatingSystem.IsWindows()) Marshal.ReleaseComObject(_activeWorkbook);
                _activeWorkbook = null;
            }

            if (_excelApp != null)
            {
                if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows))
                    if (OperatingSystem.IsWindows()) Marshal.ReleaseComObject(_excelApp);
                _excelApp = null;
            }
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Error disposing Excel service");
        }
    }
}
