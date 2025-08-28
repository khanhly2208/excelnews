using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelAddin.Core.Models;
using ExcelAddin.Core.Enums;
using ExcelAddin.Infrastructure.Services;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Configuration;

namespace ExcelAddin.VBA
{
    /// <summary>
    /// Project Info Template Form - tuong duong Python ProjectTemplateDialog
    /// Hien thi danh sach projects va tao Excel template
    /// </summary>
    public partial class ProjectInfoTemplateForm : Form
    {
        private IDatabaseService _databaseService;
        private IConfiguration _configuration;

        // UI Controls
        private ComboBox cmbProjects;
        private TextBox txtProjectCode;
        private TextBox txtProjectName;
        private TextBox txtCustomer;
        private DateTimePicker dtpStartDate;
        private DateTimePicker dtpEndDate;
        private ComboBox cmbStatus;
        private TextBox txtDescription;
        private Button btnCreateTemplate;
        private Button btnCancel;
        private Label lblStatus;

        // Properties
        public bool IsSuccess { get; private set; }
        public string SelectedProjectCode { get; private set; }

        public ProjectInfoTemplateForm(IDatabaseService databaseService, IConfiguration configuration)
        {
            _databaseService = databaseService;
            _configuration = configuration;
            InitializeComponent();
            LoadProjectsAsync();
        }

        private void InitializeComponent()
        {
            // Form setup - IMPROVED VISIBILITY
            this.Text = "CHON DU AN TU DATABASE - Tao Template Excel";
            this.Size = new Size(700, 600);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.ShowInTaskbar = true;
            this.TopMost = true; // Always on top
            this.BackColor = Color.White;

            // Add icon and better styling
            this.Font = new Font("Segoe UI", 9F, FontStyle.Regular);

            // Show loading message prominently
            this.WindowState = FormWindowState.Normal;
            this.BringToFront();
            this.Activate();
            this.Focus();

            // Main panel
            var mainPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(10),
                RowCount = 10,
                ColumnCount = 2
            };

            // Project selection
            mainPanel.Controls.Add(new Label { Text = "Chon Du An:", AutoSize = true }, 0, 0);
            cmbProjects = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = 300,
                Anchor = AnchorStyles.Left | AnchorStyles.Right
            };
            cmbProjects.SelectedIndexChanged += CmbProjects_SelectedIndexChanged;
            mainPanel.Controls.Add(cmbProjects, 1, 0);

            // Project details
            mainPanel.Controls.Add(new Label { Text = "Ma Du An:", AutoSize = true }, 0, 1);
            txtProjectCode = new TextBox { Width = 300, ReadOnly = true, BackColor = SystemColors.Control };
            mainPanel.Controls.Add(txtProjectCode, 1, 1);

            mainPanel.Controls.Add(new Label { Text = "Ten Du An:", AutoSize = true }, 0, 2);
            txtProjectName = new TextBox { Width = 300, ReadOnly = true, BackColor = SystemColors.Control };
            mainPanel.Controls.Add(txtProjectName, 1, 2);

            mainPanel.Controls.Add(new Label { Text = "Khach Hang:", AutoSize = true }, 0, 3);
            txtCustomer = new TextBox { Width = 300, ReadOnly = true, BackColor = SystemColors.Control };
            mainPanel.Controls.Add(txtCustomer, 1, 3);

            mainPanel.Controls.Add(new Label { Text = "Ngay Bat Dau:", AutoSize = true }, 0, 4);
            dtpStartDate = new DateTimePicker { Width = 300, Enabled = false };
            mainPanel.Controls.Add(dtpStartDate, 1, 4);

            mainPanel.Controls.Add(new Label { Text = "Ngay Ket Thuc:", AutoSize = true }, 0, 5);
            dtpEndDate = new DateTimePicker { Width = 300, Enabled = false };
            mainPanel.Controls.Add(dtpEndDate, 1, 5);

            mainPanel.Controls.Add(new Label { Text = "Trang Thai:", AutoSize = true }, 0, 6);
            cmbStatus = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = 300,
                Enabled = false
            };
            cmbStatus.Items.AddRange(new[] { "Dang lap ke hoach", "Dang thuc hien", "Hoan thanh", "Tam dung" });
            mainPanel.Controls.Add(cmbStatus, 1, 6);

            mainPanel.Controls.Add(new Label { Text = "Mo Ta:", AutoSize = true }, 0, 7);
            txtDescription = new TextBox
            {
                Width = 300,
                Height = 60,
                Multiline = true,
                ReadOnly = true,
                BackColor = SystemColors.Control,
                ScrollBars = ScrollBars.Vertical
            };
            mainPanel.Controls.Add(txtDescription, 1, 7);

            // Status label
            lblStatus = new Label
            {
                Text = "Dang tai danh sach du an...",
                AutoSize = true,
                ForeColor = Color.Blue
            };
            mainPanel.Controls.Add(lblStatus, 0, 8);
            mainPanel.SetColumnSpan(lblStatus, 2);

            // Buttons
            var buttonPanel = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.RightToLeft,
                Dock = DockStyle.None,
                AutoSize = true
            };

            btnCancel = new Button
            {
                Text = "Huy",
                Size = new Size(100, 30),
                DialogResult = DialogResult.Cancel
            };
            btnCancel.Click += BtnCancel_Click;

            btnCreateTemplate = new Button
            {
                Text = "Tao Template",
                Size = new Size(120, 30),
                Enabled = false
            };
            btnCreateTemplate.Click += BtnCreateTemplate_Click;

            buttonPanel.Controls.Add(btnCancel);
            buttonPanel.Controls.Add(btnCreateTemplate);
            mainPanel.Controls.Add(buttonPanel, 1, 9);

            // Set row styles - FIXED
            for (int i = 0; i < 9; i++)
            {
                mainPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            }
            mainPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            // FIXED: Use ColumnStyle not RowStyle
            mainPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            mainPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

            this.Controls.Add(mainPanel);
        }

        private async void LoadProjectsAsync()
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("=== LOADING PROJECTS FROM DATABASE ===");
                lblStatus.Text = "Dang tai danh sach du an tu database...";
                lblStatus.ForeColor = Color.Blue;

                if (_databaseService == null)
                {
                    lblStatus.Text = "LOI: Database service khong kha dung";
                    lblStatus.ForeColor = Color.Red;
                    return;
                }

                // FIXED: Use ExecuteQueryAsync instead of GetAllProjectsAsync
                var query = "SELECT project_code, project_name, customer, start_date, end_date, status, description FROM project_info ORDER BY project_name";
                var result = await _databaseService.ExecuteQueryAsync(query);
                System.Diagnostics.Debug.WriteLine($"Query result success: {result.IsSuccess}");

                if (result.IsSuccess && result.Data != null && result.Data.Count > 0)
                {
                    var projects = ConvertToProjectList(result.Data);

                    cmbProjects.DataSource = projects;
                    cmbProjects.DisplayMember = "Name";
                    cmbProjects.ValueMember = "Code";

                    lblStatus.Text = $"Da tai {projects.Count} du an thanh cong!";
                    lblStatus.ForeColor = Color.Green;
                    btnCreateTemplate.Enabled = true;

                    System.Diagnostics.Debug.WriteLine($"Successfully loaded {projects.Count} projects into ComboBox");
                }
                else
                {
                    System.Diagnostics.Debug.WriteLine("No projects found, creating sample data...");
                    lblStatus.Text = "Khong co du an nao trong database. Dang tao du lieu mau...";
                    lblStatus.ForeColor = Color.Orange;

                    // Auto-create sample projects if none exist
                    await CreateSampleProjectsAsync();

                    // FIXED: Retry loading - simple recursive call
                    LoadProjectsAsync();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"ERROR loading projects: {ex.Message}");
                lblStatus.Text = $"LOI tai du an: {ex.Message}";
                lblStatus.ForeColor = Color.Red;

                MessageBox.Show(
                    $"LOI TAI DANH SACH DU AN:\n\n{ex.Message}",
                    "Loi Database",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        // FIXED: Convert database result to Project list using correct model
        private List<Project> ConvertToProjectList(List<Dictionary<string, object>> data)
        {
            var projects = new List<Project>();

            foreach (var row in data)
            {
                var project = new Project
                {
                    Code = row.ContainsKey("project_code") ? row["project_code"]?.ToString() ?? "" : "",
                    Name = row.ContainsKey("project_name") ? row["project_name"]?.ToString() ?? "" : "",
                    // Note: Customer property doesn't exist in Project model, we'll use Description for now
                    Description = row.ContainsKey("description") ? row["description"]?.ToString() : "",
                    StartDate = row.ContainsKey("start_date") && row["start_date"] != null ? Convert.ToDateTime(row["start_date"]) : (DateTime?)null,
                    EndDate = row.ContainsKey("end_date") && row["end_date"] != null ? Convert.ToDateTime(row["end_date"]) : (DateTime?)null,
                    Status = row.ContainsKey("status") ? ParseProjectStatus(row["status"]?.ToString()) : ProjectStatus.Planning
                };
                projects.Add(project);
            }

            return projects;
        }

        private ProjectStatus ParseProjectStatus(string status)
        {
            return status?.ToLower() switch
            {
                "dang thuc hien" => ProjectStatus.InProgress,
                "hoan thanh" => ProjectStatus.Completed,
                "tam dung" => ProjectStatus.OnHold,
                _ => ProjectStatus.Planning
            };
        }

        private async Task CreateSampleProjectsAsync()
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("Creating sample projects...");

                // FIXED: Use ExecuteNonQueryAsync instead of CreateProjectInfoAsync
                var insertQuery = @"
                    INSERT INTO project_info (project_code, project_name, customer, start_date, end_date, status, description) VALUES
                    ('PRJ-2023-01', 'Du an Xay dung Chung cu ABC', 'Cong ty ABC', CURRENT_DATE - INTERVAL '30 days', CURRENT_DATE + INTERVAL '180 days', 'Dang thuc hien', 'Du an xay dung chung cu cao cap 20 tang'),
                    ('PRJ-2023-02', 'Du an Nha may san xuat XYZ', 'Cong ty XYZ', CURRENT_DATE - INTERVAL '60 days', CURRENT_DATE + INTERVAL '120 days', 'Dang thuc hien', 'Du an xay dung nha may san xuat hang dien tu'),
                    ('PRJ-2023-03', 'Du an Cao oc Van phong DEF', 'Cong ty DEF', CURRENT_DATE, CURRENT_DATE + INTERVAL '365 days', 'Dang lap ke hoach', 'Du an cao oc van phong 35 tang tai trung tam thanh pho')
                    ON CONFLICT (project_code) DO NOTHING";

                var result = await _databaseService.ExecuteNonQueryAsync(insertQuery);

                if (result.IsSuccess)
                {
                    System.Diagnostics.Debug.WriteLine("Created sample projects successfully");
                }
                else
                {
                    System.Diagnostics.Debug.WriteLine($"Error creating sample projects: {result.Message}");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error creating sample projects: {ex.Message}");
            }
        }

        private void CmbProjects_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbProjects.SelectedItem is Project selectedProject)
            {
                txtProjectCode.Text = selectedProject.Code;
                txtProjectName.Text = selectedProject.Name;
                txtCustomer.Text = selectedProject.Description ?? ""; // Using Description as Customer

                if (selectedProject.StartDate.HasValue)
                    dtpStartDate.Value = selectedProject.StartDate.Value;

                if (selectedProject.EndDate.HasValue)
                    dtpEndDate.Value = selectedProject.EndDate.Value;

                cmbStatus.SelectedIndex = cmbStatus.Items.Contains(selectedProject.Status.ToString()) ?
                    cmbStatus.Items.IndexOf(selectedProject.Status.ToString()) : 0;

                txtDescription.Text = selectedProject.Description ?? "";

                SelectedProjectCode = selectedProject.Code;
                btnCreateTemplate.Enabled = true;
            }
        }

        private void BtnCreateTemplate_Click(object sender, EventArgs e)
        {
            try
            {
                if (cmbProjects.SelectedItem is Project selectedProject)
                {
                    btnCreateTemplate.Enabled = false;
                    lblStatus.Text = "Dang tao template Excel...";
                    lblStatus.ForeColor = Color.Blue;

                    // Create Excel template with database data
                    bool success = CreateExcelWorkbookWithData(selectedProject);

                    if (success)
                    {
                        lblStatus.Text = "Da tao template thanh cong!";
                        lblStatus.ForeColor = Color.Green;
                        IsSuccess = true;

                        // Auto close form after success
                        this.DialogResult = DialogResult.OK;
                        this.Close();
                    }
                    else
                    {
                        lblStatus.Text = "LOI: Khong the tao template";
                        lblStatus.ForeColor = Color.Red;
                    }
                }
                else
                {
                    MessageBox.Show("Vui long chon du an truoc khi tao template!", "Chua chon du an",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                // Handle any unexpected errors
                lblStatus.Text = $"LOI: {ex.Message}";
                lblStatus.ForeColor = Color.Red;

                MessageBox.Show($"LOI NGHIEM TRONG:\n\n{ex.Message}\n\nStack trace:\n{ex.StackTrace}",
                    "Loi he thong", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                // Ensure UI is always restored
                btnCreateTemplate.Enabled = true;
            }
        }

        private bool CreateExcelWorkbookWithData(Project project)
        {
            try
            {
                System.Diagnostics.Debug.WriteLine($"=== CREATE EXCEL TEMPLATE START === Project: {project.Code}");

                // Use Activator.CreateInstance instead of Marshal.GetActiveObject for .NET 8 compatibility
                dynamic excel = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
                if (excel == null)
                {
                    MessageBox.Show(
                        "Excel application khong tim thay hoac khong the truy cap.\n\nKhong co active workbook nao duoc tim thay.",
                        "Excel Khong kha dung",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return false;
                }

                excel.Visible = true;

                // Try to use existing workbook, create new only if none exists
                dynamic workbook = excel.ActiveWorkbook;
                if (workbook == null)
                {
                    System.Diagnostics.Debug.WriteLine("No active workbook found, creating new one...");
                    workbook = excel.Workbooks.Add();
                }

                dynamic worksheet = workbook.ActiveSheet;
                System.Diagnostics.Debug.WriteLine($"Using worksheet: {worksheet.Name}");

                // CLEAR EXISTING CONTENT
                worksheet.Cells.Clear();

                // Create project info template
                worksheet.Cells[1, 1].Value = $"THONG TIN DU AN: {project.Name}";
                worksheet.Cells[1, 1].Font.Bold = true;
                worksheet.Cells[1, 1].Font.Size = 14;

                // Project data rows
                var data = new object[,]
                {
                    { "Ma Du An", project.Code, DateTime.Now.ToString("dd/MM/yyyy"), "System" },
                    { "Ten Du An", project.Name, DateTime.Now.ToString("dd/MM/yyyy"), "System" },
                    { "Mo ta", project.Description ?? "N/A", DateTime.Now.ToString("dd/MM/yyyy"), "System" },
                    { "Ngay Bat Dau", project.StartDate?.ToString("dd/MM/yyyy") ?? "N/A", DateTime.Now.ToString("dd/MM/yyyy"), "System" },
                    { "Ngay Ket Thuc", project.EndDate?.ToString("dd/MM/yyyy") ?? "N/A", DateTime.Now.ToString("dd/MM/yyyy"), "System" },
                    { "Trang Thai", project.Status.ToString(), DateTime.Now.ToString("dd/MM/yyyy"), "System" },
                    { "Ngay Tao", project.CreatedDate.ToString("dd/MM/yyyy"), DateTime.Now.ToString("dd/MM/yyyy"), "System" }
                };

                // Headers
                worksheet.Cells[3, 1].Value = "Thong Tin";
                worksheet.Cells[3, 2].Value = "Gia Tri";
                worksheet.Cells[3, 3].Value = "Ngay Cap Nhat";
                worksheet.Cells[3, 4].Value = "Nguoi Cap Nhat";

                // Make headers bold
                var headerRange = worksheet.Range[worksheet.Cells[3, 1], worksheet.Cells[3, 4]];
                headerRange.Font.Bold = true;
                headerRange.Interior.Color = 0xD3D3D3; // Light gray

                // Insert data using bulk assignment for better performance
                var dataRange = worksheet.Range[worksheet.Cells[4, 1], worksheet.Cells[4 + data.GetLength(0) - 1, 4]];
                dataRange.Value = data;

                // Auto-fit columns
                worksheet.Columns.AutoFit();

                // Add borders
                var allDataRange = worksheet.Range[worksheet.Cells[3, 1], worksheet.Cells[3 + data.GetLength(0), 4]];
                allDataRange.Borders.LineStyle = 1; // xlContinuous

                System.Diagnostics.Debug.WriteLine("Excel template created successfully in CURRENT sheet");

                MessageBox.Show(
                    $"Template '{project.Name}' da duoc tao thanh cong!\n\nDu lieu tu database da duoc load vao sheet hien tai.",
                    "Template Excel - Thanh cong",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);

                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"ERROR creating Excel template: {ex.Message}");

                MessageBox.Show($"LOI TAO TEMPLATE:\n\n{ex.Message}", "Loi nghiem trong",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;
            this.Close();
        }

        // Helper method to show success message
        public static void ShowSuccessMessage(string projectCode)
        {
            MessageBox.Show(
                $"Da tao Project Info Template cho du an: {projectCode}\n\nTemplate da duoc them vao Excel workbook hien tai.",
                "Excel Add-in C# - Thanh cong",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            );
        }

        // Method to display form in STA thread for COM operations
        public static bool ShowFormInSTAThread(IDatabaseService databaseService, IConfiguration configuration)
        {
            bool result = false;
            Exception threadException = null;

            var staThread = new System.Threading.Thread(() =>
            {
                try
                {
                    System.Diagnostics.Debug.WriteLine("STA Thread: Creating Project Info Template Form");
                    using (var form = new ProjectInfoTemplateForm(databaseService, configuration))
                    {
                        System.Diagnostics.Debug.WriteLine("STA Thread: Showing form dialog");
                        var dialogResult = form.ShowDialog();
                        result = (dialogResult == DialogResult.OK && form.IsSuccess);
                        System.Diagnostics.Debug.WriteLine($"STA Thread: Dialog result = {dialogResult}, IsSuccess = {form.IsSuccess}");
                    }
                }
                catch (Exception ex)
                {
                    threadException = ex;
                    System.Diagnostics.Debug.WriteLine($"STA Thread ERROR: {ex.Message}");
                }
            });

            staThread.SetApartmentState(System.Threading.ApartmentState.STA);
            staThread.Start();
            staThread.Join();

            if (threadException != null)
            {
                MessageBox.Show(
                    $"LOI STA THREAD:\n\n{threadException.Message}",
                    "Loi he thong",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return false;
            }

            return result;
        }
    }
}