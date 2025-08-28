using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Microsoft.Extensions.Logging;
using ExcelAddin.Core.Models;
using ExcelAddin.Core.Enums;

namespace ExcelAddin.WPF.Views;

/// <summary>
/// Template Selection Dialog - tương đương Python TemplateDialog
/// </summary>
public partial class TemplateSelectionDialog : Window
{
    private readonly ILogger<TemplateSelectionDialog>? _logger;
    private List<TemplateItemViewModel> _allTemplates;
    private TemplateItemViewModel? _selectedTemplate;

    public TemplateItemViewModel? SelectedTemplate => _selectedTemplate;
    public bool IsTemplateSelected { get; private set; }

    public TemplateSelectionDialog(ILogger<TemplateSelectionDialog>? logger = null)
    {
        InitializeComponent();
        _logger = logger;
        _allTemplates = new List<TemplateItemViewModel>();

        InitializeTemplates();
        LoadTemplates("all");
    }

    private void InitializeTemplates()
    {
        _allTemplates = new List<TemplateItemViewModel>
        {
            // Project Templates
            new TemplateItemViewModel
            {
                Name = "Thông tin Dự án",
                Description = "Template để nhập thông tin cơ bản của dự án: tên, mã, chủ đầu tư, ngày bắt đầu, etc.",
                Type = TemplateType.ProjectInfo,
                Category = "project",
                Icon = "📋",
                IconColor = "#2196F3",
                TypeName = "Dự án",
                TypeColor = "#1976D2"
            },
            new TemplateItemViewModel
            {
                Name = "Thiết kế Dự án",
                Description = "Template để quản lý thông tin thiết kế: tên thiết kế, phiên bản, người thiết kế, trạng thái duyệt.",
                Type = TemplateType.ProjectDesign,
                Category = "project",
                Icon = "🎨",
                IconColor = "#FF9800",
                TypeName = "Dự án",
                TypeColor = "#F57C00"
            },
            new TemplateItemViewModel
            {
                Name = "Chi phí Dự án",
                Description = "Template để theo dõi chi phí: hạng mục, chi phí dự kiến, thực tế, chênh lệch.",
                Type = TemplateType.ProjectCost,
                Category = "project",
                Icon = "💰",
                IconColor = "#4CAF50",
                TypeName = "Dự án",
                TypeColor = "#388E3C"
            },
            new TemplateItemViewModel
            {
                Name = "Nhiệm vụ Dự án",
                Description = "Template để quản lý task: tên nhiệm vụ, người phụ trách, thời hạn, trạng thái hoàn thành.",
                Type = TemplateType.ProjectTask,
                Category = "project",
                Icon = "✅",
                IconColor = "#9C27B0",
                TypeName = "Dự án",
                TypeColor = "#7B1FA2"
            },
            
            // Financial Templates
            new TemplateItemViewModel
            {
                Name = "Báo cáo Doanh thu",
                Description = "Template để theo dõi doanh thu theo tháng, quý với biểu đồ và phân tích.",
                Type = TemplateType.Custom,
                Category = "finance",
                Icon = "📊",
                IconColor = "#3F51B5",
                TypeName = "Tài chính",
                TypeColor = "#303F9F"
            },
            new TemplateItemViewModel
            {
                Name = "Ngân sách",
                Description = "Template lập ngân sách chi tiết với phân loại thu chi và dự báo.",
                Type = TemplateType.Custom,
                Category = "finance",
                Icon = "🏦",
                IconColor = "#009688",
                TypeName = "Tài chính",
                TypeColor = "#00796B"
            },
            
            // Report Templates
            new TemplateItemViewModel
            {
                Name = "Báo cáo Tiến độ",
                Description = "Template báo cáo tiến độ công việc với timeline và milestone.",
                Type = TemplateType.Custom,
                Category = "report",
                Icon = "📈",
                IconColor = "#FF5722",
                TypeName = "Báo cáo",
                TypeColor = "#D84315"
            },
            new TemplateItemViewModel
            {
                Name = "Phân tích Dữ liệu",
                Description = "Template phân tích dữ liệu với pivot table và dashboard tự động.",
                Type = TemplateType.Custom,
                Category = "report",
                Icon = "🔍",
                IconColor = "#795548",
                TypeName = "Báo cáo",
                TypeColor = "#5D4037"
            },
            
            // Other Templates
            new TemplateItemViewModel
            {
                Name = "Danh sách Liên hệ",
                Description = "Template quản lý danh bạ với thông tin chi tiết và phân nhóm.",
                Type = TemplateType.Custom,
                Category = "other",
                Icon = "👥",
                IconColor = "#607D8B",
                TypeName = "Khác",
                TypeColor = "#455A64"
            },
            new TemplateItemViewModel
            {
                Name = "Lịch công việc",
                Description = "Template lập lịch công việc hàng ngày, tuần với reminder.",
                Type = TemplateType.Custom,
                Category = "other",
                Icon = "📅",
                IconColor = "#E91E63",
                TypeName = "Khác",
                TypeColor = "#C2185B"
            }
        };
    }

    private void CategoryListBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (CategoryListBox.SelectedItem is ListBoxItem selectedItem)
        {
            var category = selectedItem.Tag?.ToString() ?? "all";
            LoadTemplates(category);
        }
    }

    private void LoadTemplates(string category)
    {
        var filteredTemplates = category == "all"
            ? _allTemplates
            : _allTemplates.Where(t => t.Category == category).ToList();

        TemplateItemsControl.ItemsSource = filteredTemplates;
    }

    private void TemplateCard_Click(object sender, MouseButtonEventArgs e)
    {
        if (sender is Border border && border.Tag is TemplateItemViewModel template)
        {
            _selectedTemplate = template;
            ShowSelectedTemplate(template);
        }
    }

    private void ShowSelectedTemplate(TemplateItemViewModel template)
    {
        SelectedTemplateBorder.Visibility = Visibility.Visible;
        SelectedTemplateIcon.Text = template.Icon;
        SelectedTemplateName.Text = template.Name;
        SelectedTemplateDescription.Text = template.Description;
        CreateButton.IsEnabled = true;
    }

    private void PreviewButton_Click(object sender, RoutedEventArgs e)
    {
        if (_selectedTemplate == null) return;

        try
        {
            // Show preview dialog or generate preview data
            var previewData = GeneratePreviewData(_selectedTemplate);

            MessageBox.Show(
                $"Preview cho template: {_selectedTemplate.Name}\n\n" +
                $"Cấu trúc:\n{previewData}",
                "Template Preview",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            _logger?.LogError(ex, "Error showing template preview");
            MessageBox.Show($"Lỗi hiển thị preview: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void CreateButton_Click(object sender, RoutedEventArgs e)
    {
        if (_selectedTemplate == null) return;

        try
        {
            IsTemplateSelected = true;
            _logger?.LogInformation("Template selected: {TemplateName}", _selectedTemplate.Name);
            DialogResult = true;
            Close();
        }
        catch (Exception ex)
        {
            _logger?.LogError(ex, "Error creating template");
            MessageBox.Show($"Lỗi tạo template: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void CancelButton_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }

    private string GeneratePreviewData(TemplateItemViewModel template)
    {
        return template.Type switch
        {
            TemplateType.ProjectInfo =>
                "• Tên dự án\n• Mã dự án\n• Chủ đầu tư\n• Ngày bắt đầu\n• Ngày kết thúc\n• Trạng thái\n• Mô tả",

            TemplateType.ProjectDesign =>
                "• Tên thiết kế\n• Phiên bản\n• Người thiết kế\n• Ngày thiết kế\n• Trạng thái duyệt\n• Ghi chú",

            TemplateType.ProjectCost =>
                "• Hạng mục\n• Chi phí dự kiến\n• Chi phí thực tế\n• Chênh lệch\n• Tỷ lệ %\n• Trạng thái",

            TemplateType.ProjectTask =>
                "• Tên nhiệm vụ\n• Người phụ trách\n• Ngày bắt đầu\n• Thời hạn\n• Trạng thái\n• Ưu tiên",

            _ => "• Cột 1\n• Cột 2\n• Cột 3\n• Cột 4\n• Cột 5"
        };
    }
}

/// <summary>
/// ViewModel for template items in the dialog
/// </summary>
public class TemplateItemViewModel
{
    public string Name { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public TemplateType Type { get; set; }
    public string Category { get; set; } = string.Empty;
    public string Icon { get; set; } = "📄";
    public string IconColor { get; set; } = "#2196F3";
    public string TypeName { get; set; } = string.Empty;
    public string TypeColor { get; set; } = "#2196F3";
}