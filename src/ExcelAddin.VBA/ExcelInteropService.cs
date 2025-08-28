using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace ExcelAddin.VBA
{
    /// <summary>
    /// Excel Interop Service - SIMPLIFIED for VBA integration
    /// Since we're running from Excel add-in, we'll use VBA for Excel operations
    /// </summary>
    public static class ExcelInteropService
    {
        /// <summary>
        /// Create Project Info Template - SIMPLIFIED VERSION
        /// Returns data for VBA to create the worksheet
        /// </summary>
        [System.Runtime.InteropServices.ComVisible(false)]
        public static bool CreateProjectInfoTemplate(string projectCode, Dictionary<string, object> projectData)
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("=== Excel Template Creation - DATA ONLY ===");

                // Instead of direct Excel manipulation, return success
                // The actual Excel work will be done by VBA
                System.Diagnostics.Debug.WriteLine($"Project Code: {projectCode}");
                System.Diagnostics.Debug.WriteLine($"Project Data Count: {projectData?.Count ?? 0}");

                // Always return true - VBA will handle Excel operations
                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"ERROR in Excel template creation: {ex.Message}");
                System.Windows.Forms.MessageBox.Show(
                    $"Loi tao template data:\n\n{ex.Message}",
                    "Loi Data Processing",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
                return false;
            }
        }

        /// <summary>
        /// Create template in current active worksheet - FOR VBA TO CALL
        /// </summary>
        [System.Runtime.InteropServices.ComVisible(true)]
        public static bool CreateTemplateInCurrentSheet(string projectCode)
        {
            try
            {
                System.Diagnostics.Debug.WriteLine($"=== CreateTemplateInCurrentSheet START === Project: {projectCode}");

                // Return success - VBA should call this AFTER creating a new workbook
                // This just signals that data processing is ready
                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"ERROR in CreateTemplateInCurrentSheet: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Get project data for VBA to use
        /// </summary>
        public static List<object[]> GetProjectInfoData(string projectCode, Dictionary<string, object> projectData)
        {
            var data = new List<object[]>();

            try
            {
                if (projectData != null && projectData.Count > 0)
                {
                    // Load real data from database
                    data.Add(new object[] { "Ten du an", projectData.ContainsKey("project_name") ? projectData["project_name"] : "N/A", DateTime.Now.ToString("dd/MM/yyyy"), "System" });
                    data.Add(new object[] { "Ma du an", projectData.ContainsKey("project_code") ? projectData["project_code"] : projectCode, DateTime.Now.ToString("dd/MM/yyyy"), "System" });
                    data.Add(new object[] { "Chu dau tu", projectData.ContainsKey("customer") ? projectData["customer"] : "N/A", DateTime.Now.ToString("dd/MM/yyyy"), "System" });
                    data.Add(new object[] { "Ngay bat dau", projectData.ContainsKey("start_date") ? projectData["start_date"] : "N/A", DateTime.Now.ToString("dd/MM/yyyy"), "System" });
                    data.Add(new object[] { "Ngay ket thuc", projectData.ContainsKey("end_date") ? projectData["end_date"] : "N/A", DateTime.Now.ToString("dd/MM/yyyy"), "System" });
                    data.Add(new object[] { "Trang thai", projectData.ContainsKey("status") ? projectData["status"] : "N/A", DateTime.Now.ToString("dd/MM/yyyy"), "System" });
                    data.Add(new object[] { "Mo ta", projectData.ContainsKey("description") ? projectData["description"] : "N/A", DateTime.Now.ToString("dd/MM/yyyy"), "System" });
                }
                else
                {
                    // Default template data
                    data.Add(new object[] { "Ten du an", "Du an Example", "01/05/2023", "Nguyen Van A" });
                    data.Add(new object[] { "Ma du an", projectCode ?? "PRJ-2023-01", "01/05/2023", "Tran Thi B" });
                    data.Add(new object[] { "Chu dau tu", "Cong ty ABC", "01/05/2023", "Le Van C" });
                    data.Add(new object[] { "Dia diem", "Ha Noi", "02/05/2023", "Pham Thi D" });
                    data.Add(new object[] { "Dien tich", "5000 m2", "03/05/2023", "Hoang Van E" });
                    data.Add(new object[] { "Tong von dau tu", "50 ty VND", "04/05/2023", "Ngo Thi F" });
                    data.Add(new object[] { "Thoi gian khoi cong", "01/06/2023", "05/05/2023", "Do Van G" });
                    data.Add(new object[] { "Thoi gian hoan thanh", "01/12/2024", "05/05/2023", "Ly Thi H" });
                    data.Add(new object[] { "Tien do", "Dang lap ke hoach", "06/05/2023", "Vu Van I" });
                    data.Add(new object[] { "Loai du an", "Bat dong san", "07/05/2023", "Dinh Thi K" });
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error creating project data: {ex.Message}");
            }

            return data;
        }

        /// <summary>
        /// Create Project Design Template - để implement sau
        /// </summary>
        public static bool CreateProjectDesignTemplate(string projectCode, List<Dictionary<string, object>> designData)
        {
            return false;
        }

        /// <summary>
        /// Create Project Cost Template - để implement sau  
        /// </summary>
        public static bool CreateProjectCostTemplate(string projectCode, List<Dictionary<string, object>> costData)
        {
            return false;
        }

        /// <summary>
        /// Show success message
        /// </summary>
        public static void ShowSuccessMessage(string sheetName)
        {
            System.Windows.Forms.MessageBox.Show(
                $"Da tao template '{sheetName}' thanh cong!\n\nTemplate da duoc them vao Excel workbook hien tai.",
                "Excel Add-in C# - Thanh cong",
                System.Windows.Forms.MessageBoxButtons.OK,
                System.Windows.Forms.MessageBoxIcon.Information
            );
        }
    }
}