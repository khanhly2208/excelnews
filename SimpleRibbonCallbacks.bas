��Attribute VB_Name = "SimpleRibbonCallbacks"
'==============================================================================
' Excel Add-in C# - Ribbon Callbacks & COM Interface Integration
' Version: 3.0 Professional - Clean & Optimized
' 
' CHỨC NĂNG CHÍNH:
' - Database Connection Dialog qua SignInOut method
' - Template Management (Project Info, Design, Cost)
' - Data Operations (Upload, Show, Refresh, Clear)
' - Report Generation & Formula Updates
'==============================================================================
Option Explicit

' ============================================================================
' CONSTANTS & GLOBAL VARIABLES
' ============================================================================

' COM Interface Configuration
Private Const COM_PROG_ID As String = "ExcelAddin.VBA.ExcelAddinComInterface"
Private Const ADDIN_NAME As String = "Excel Add-in C#"
Private Const ADDIN_VERSION As String = "3.0 Professional"

' Global Variables
Private ExcelAddinCOM As Object
Public MyRibbon As IRibbonUI

' Error Handling
Private Const ERROR_COM_UNAVAILABLE As String = "COM interface khong kha dung. Vui long kiem tra cai dat Add-in."
Private Const ERROR_COM_CREATION As String = "Khong the tao COM object. Kiem tra .NET 8 Runtime va COM registration."

'==============================================================================
' RIBBON INITIALIZATION
'==============================================================================

Public Sub OnRibbonLoad(ribbon As IRibbonUI)
    ' Khởi tạo ribbon interface
    Set MyRibbon = ribbon
    LogDebug "Ribbon loaded successfully"
    
    ' Khởi tạo COM ngay khi ribbon load
    InitializeAddin
End Sub

'==============================================================================
' COM INTERFACE MANAGEMENT - Quản lý COM Interface
'==============================================================================

Public Sub InitializeAddin()
    ' Khởi tạo COM interface với error handling cải tiến
    On Error GoTo ErrorHandler
    
    If ExcelAddinCOM Is Nothing Then
        Set ExcelAddinCOM = CreateObject(COM_PROG_ID)
        
        If Not ExcelAddinCOM Is Nothing Then
            LogDebug "COM interface initialized successfully"
            
            ' Gọi AutoOpen để khởi tạo C# backend
            ExcelAddinCOM.AutoOpen True
        Else
            LogError "Failed to create COM object"
        End If
    End If
    
    Exit Sub
    
ErrorHandler:
    LogError "InitializeAddin Error: " & Err.Description
    Set ExcelAddinCOM = Nothing
End Sub

Public Sub CleanupAddin()
    ' Dọn dẹp COM interface
    On Error Resume Next
    
    If Not ExcelAddinCOM Is Nothing Then
        ' Gọi AutoClose trước khi cleanup
        ExcelAddinCOM.AutoClose
        Set ExcelAddinCOM = Nothing
        LogDebug "COM interface cleaned up successfully"
    End If
End Sub

Private Function EnsureCOMAvailable() As Boolean
    ' Đảm bảo COM interface sẵn sàng
    If ExcelAddinCOM Is Nothing Then
        InitializeAddin
    End If
    
    EnsureCOMAvailable = Not ExcelAddinCOM Is Nothing
End Function

'==============================================================================
' DATABASE OPERATIONS - Kết nối & Quản lý Database
'==============================================================================

Public Sub OnSignInClick(control As IRibbonControl)
    ' Hiển thị Database Connection Dialog
    On Error GoTo ErrorHandler
    
    If Not EnsureCOMAvailable() Then
        ShowError ERROR_COM_UNAVAILABLE
        Exit Sub
    End If
    
    LogDebug "Opening Database Connection Dialog..."
    
    ' Sử dụng SignInOut(False) để hiển thị database dialog
    Dim result As Boolean
    result = ExcelAddinCOM.SignInOut(False)
    
    If result Then
        LogDebug "Database connection successful"
        ShowSuccess "Ket noi database thanh cong!"
    Else
        LogDebug "Database connection cancelled by user"
        ShowInfo "Database login da bi huy boi nguoi dung."
    End If
    
    Exit Sub
    
ErrorHandler:
    LogError "OnSignInClick Error: " & Err.Description
    ShowError "Loi ket noi database: " & Err.Description
End Sub

Public Sub OnSignOutClick(control As IRibbonControl)
    ' Ngắt kết nối database
    On Error GoTo ErrorHandler
    
    If Not EnsureCOMAvailable() Then
        ShowError ERROR_COM_UNAVAILABLE
        Exit Sub
    End If
    
    LogDebug "Processing database logout..."
    
    Dim result As Boolean
    result = ExcelAddinCOM.SignInOut(True)
    
    If result Then
        LogDebug "Database logout successful"
        ShowSuccess "Da ngat ket noi database thanh cong!"
    End If
    
    Exit Sub
    
ErrorHandler:
    LogError "OnSignOutClick Error: " & Err.Description
    ShowError "Loi ngat ket noi database: " & Err.Description
End Sub

'==============================================================================
' TEMPLATE OPERATIONS - Quản lý Template
'==============================================================================

Public Sub OnLoadTemplateClick(control As IRibbonControl)
    ' Load template với dialog chọn template như Python
    On Error GoTo ErrorHandler
    
    LogDebug "=== OnLoadTemplateClick START ==="
    LogDebug "Opening multi-template selection dialog (Python style)..."
    
    If Not EnsureCOMAvailable() Then
        ShowError ERROR_COM_UNAVAILABLE
        Exit Sub
    End If
    
    ' Kiểm tra có workbook đang mở không
    If Application.Workbooks.Count = 0 Then
        LogDebug "❌ No workbook open - cannot load template"
        ShowError "Vui long mo Excel workbook truoc khi load template!"
        Exit Sub
    Else
        LogDebug "Using existing workbook: " & ActiveWorkbook.Name
    End If
    
    ' Hiển thị dialog chọn template như Python
    Dim templateChoice As String
    templateChoice = ShowTemplateSelectionDialog()
    
    If templateChoice <> "" Then
        LogDebug "User selected template: " & templateChoice
        
        ' Tạo template dựa trên lựa chọn
        Select Case templateChoice
            Case "PROJECT_INFO"
                LogDebug "Creating Project Info Template..."
                CreateProjectInfoTemplateInVBA "SELECTED-PROJECT"
                ShowSuccess "Template 'Thong tin du an' da duoc tao thanh cong!"
                
            Case "PROJECT_DESIGN"
                LogDebug "Creating Project Design Template..."
                CreateProjectDesignTemplateInVBA "DESIGN-PROJECT"
                ShowSuccess "Template 'Thiet ke du an' da duoc tao thanh cong!"
                
            Case "PROJECT_COST"
                LogDebug "Creating Project Cost Template..."
                CreateProjectCostTemplateInVBA "COST-PROJECT"
                ShowSuccess "Template 'Chi phí dự án' đã được tạo thành công!"
                
            Case "SALES_REPORT"
                LogDebug "Creating Sales Report Template..."
                CreateSalesReportTemplateInVBA
                ShowSuccess "Template 'Báo cáo doanh số' đã được tạo thành công!"
                
            Case "INVENTORY"
                LogDebug "Creating Inventory Template..."
                CreateInventoryTemplateInVBA
                ShowSuccess "Template 'Quản lý tồn kho' đã được tạo thành công!"
                
            Case "BUDGET"
                LogDebug "Creating Budget Template..."
                CreateBudgetTemplateInVBA
                ShowSuccess "Template 'Kế hoạch ngân sách' đã được tạo thành công!"
                
            Case "TIMELINE"
                LogDebug "Creating Timeline Template..."
                CreateTimelineTemplateInVBA
                ShowSuccess "Template 'Tiến độ dự án' đã được tạo thành công!"
                
            Case Else
                LogDebug "Unknown template choice: " & templateChoice
                ShowWarning "Template không được hỗ trợ: " & templateChoice
        End Select
    Else
        LogDebug "User cancelled template selection"
        ShowInfo "Không có template nào được chọn."
    End If
    
    LogDebug "=== OnLoadTemplateClick COMPLETED ==="
    Exit Sub
    
ErrorHandler:
    LogError "OnLoadTemplateClick Error: " & Err.Description
    ShowError "Lỗi load template: " & Err.Description
End Sub

Public Sub OnProjectInfoClick(control As IRibbonControl)
    ' Tạo template trực tiếp với dữ liệu mẫu (Python style)
    On Error GoTo ErrorHandler
    
    LogDebug "=== OnProjectInfoClick START ==="
    LogDebug "Creating template directly (Python style)..."
    
    ' Kiểm tra có workbook đang mở không
    If Application.Workbooks.Count = 0 Then
        LogDebug "❌ No workbook open - cannot load template"
        ShowError "Vui long mo Excel workbook truoc khi load template!"
        Exit Sub
    Else
        LogDebug "Using existing workbook: " & ActiveWorkbook.Name
    End If
    
    LogDebug "Loading template into current active sheet..."
    
    ' Tạo template trực tiếp bằng VBA vào sheet hiện tại
    CreateProjectInfoTemplateInVBA "SAMPLE-PROJECT"
    
    LogDebug "=== OnProjectInfoClick COMPLETED ==="
    Exit Sub
    
ErrorHandler:
    LogError "OnProjectInfoClick Error: " & Err.Description
    ShowError "Loi load template: " & Err.Description
End Sub

Public Sub OnProjectDesignClick(control As IRibbonControl)
    ' Load template vào sheet hiện tại (KHÔNG tạo workbook mới)
    On Error GoTo ErrorHandler
    
    LogDebug "=== OnProjectDesignClick START ==="
    LogDebug "Loading design template into current sheet..."
    
    ' Kiểm tra có workbook đang mở không - NEVER CREATE NEW WORKBOOK
    If Application.Workbooks.Count = 0 Then
        LogDebug "❌ No workbook open - cannot load template"
        ShowError "Vui long mo Excel workbook truoc khi load template!"
        Exit Sub
    Else
        LogDebug "Using existing workbook: " & ActiveWorkbook.Name
    End If
    
    ' Load template thiết kế dự án
    CreateProjectDesignTemplateInVBA "DESIGN-SAMPLE"
    ShowSuccess "Template 'Thiết kế dự án' đã được tạo thành công!"
    
    Exit Sub
    
ErrorHandler:
    LogError "OnProjectDesignClick Error: " & Err.Description
    ShowError "Loi tao template: " & Err.Description
End Sub

Public Sub OnProjectCostClick(control As IRibbonControl)
    ' Load template vào sheet hiện tại (KHÔNG tạo workbook mới)
    On Error GoTo ErrorHandler
    
    LogDebug "=== OnProjectCostClick START ==="
    LogDebug "Loading cost template into current sheet..."
    
    ' Kiểm tra có workbook đang mở không - NEVER CREATE NEW WORKBOOK
    If Application.Workbooks.Count = 0 Then
        LogDebug "❌ No workbook open - cannot load template"
        ShowError "Vui long mo Excel workbook truoc khi load template!"
        Exit Sub
    Else
        LogDebug "Using existing workbook: " & ActiveWorkbook.Name
    End If
    
    ' Load template chi phí dự án
    CreateProjectCostTemplateInVBA "COST-SAMPLE"
    ShowSuccess "Template 'Chi phí dự án' đã được tạo thành công!"
    
    LogDebug "=== OnProjectCostClick COMPLETED ==="
    Exit Sub
    
ErrorHandler:
    LogError "OnProjectCostClick Error: " & Err.Description
    ShowError "Loi load template: " & Err.Description
End Sub

'==============================================================================
' TEMPLATE SELECTION DIALOG - Python Style
'==============================================================================

Function ShowTemplateSelectionDialog() As String
    ' Hien thi dialog chon template giong nhu Python ProjectTemplateDialog
    On Error GoTo ErrorHandler
    
    LogDebug "=== ShowTemplateSelectionDialog START ==="
    
    Dim templateList As String
    Dim selectedTemplate As String
    
    ' Tao danh sach template giong Python
    templateList = "CHON TEMPLATE (Giong Python ProjectTemplateDialog):" & vbCrLf & vbCrLf
    
    ' PROJECT TEMPLATES
    templateList = templateList & "=== DU AN ===" & vbCrLf
    templateList = templateList & "1. PROJECT_INFO - Thong tin du an" & vbCrLf
    templateList = templateList & "2. PROJECT_DESIGN - Thiet ke du an" & vbCrLf
    templateList = templateList & "3. PROJECT_COST - Chi phi du an" & vbCrLf & vbCrLf
    
    ' GENERAL TEMPLATES
    templateList = templateList & "=== CHUNG ===" & vbCrLf
    templateList = templateList & "4. SALES_REPORT - Bao cao doanh so" & vbCrLf
    templateList = templateList & "5. INVENTORY - Quan ly ton kho" & vbCrLf
    templateList = templateList & "6. BUDGET - Ke hoach ngan sach" & vbCrLf
    templateList = templateList & "7. TIMELINE - Tien do du an" & vbCrLf & vbCrLf
    
    templateList = templateList & "Nhap so (1-7) hoac ma template:"
    
    ' Hien thi InputBox
    selectedTemplate = InputBox( _
        templateList, _
        "Load Template - Excel Add-in C#", _
        "1")
    
    If selectedTemplate <> "" Then
        ' Parse user input
        Select Case selectedTemplate
            Case "1", "PROJECT_INFO"
                ShowTemplateSelectionDialog = "PROJECT_INFO"
            Case "2", "PROJECT_DESIGN"
                ShowTemplateSelectionDialog = "PROJECT_DESIGN"
            Case "3", "PROJECT_COST"
                ShowTemplateSelectionDialog = "PROJECT_COST"
            Case "4", "SALES_REPORT"
                ShowTemplateSelectionDialog = "SALES_REPORT"
            Case "5", "INVENTORY"
                ShowTemplateSelectionDialog = "INVENTORY"
            Case "6", "BUDGET"
                ShowTemplateSelectionDialog = "BUDGET"
            Case "7", "TIMELINE"
                ShowTemplateSelectionDialog = "TIMELINE"
            Case Else
                LogDebug "Invalid template selection: " & selectedTemplate
                ShowWarning "Lựa chọn không hợp lệ: " & selectedTemplate
                ShowTemplateSelectionDialog = ""
        End Select
    Else
        LogDebug "User cancelled template selection"
        ShowTemplateSelectionDialog = ""
    End If
    
    LogDebug "=== ShowTemplateSelectionDialog END === Result: " & ShowTemplateSelectionDialog
    Exit Function
    
ErrorHandler:
    LogError "ShowTemplateSelectionDialog Error: " & Err.Description
    ShowTemplateSelectionDialog = ""
End Function

'==============================================================================
' TEMPLATE CREATION FUNCTIONS
'==============================================================================

Private Sub CreateProjectInfoTemplateInVBA(projectCode As String)
    ' Tạo template Project Info trực tiếp bằng VBA với dữ liệu từ database
    On Error GoTo ErrorHandler
    
    LogDebug "=== CreateProjectInfoTemplateInVBA START ==="
    
    Dim ws As Worksheet
    Set ws = ActiveSheet
    
    ' Clear existing content
    ws.Cells.Clear
    
    ' Set column widths
    ws.Columns("A:A").ColumnWidth = 25
    ws.Columns("B:B").ColumnWidth = 35
    ws.Columns("C:C").ColumnWidth = 25
    ws.Columns("D:D").ColumnWidth = 25
    
    ' Create headers
    With ws.Range("A1:D1")
        .Value = Array("Thong tin", "Chi tiet", "Ngay cap nhat", "Nguoi phu trach")
        .Font.Bold = True
        .Interior.Color = RGB(217, 217, 217) ' Light gray
        .HorizontalAlignment = xlCenter
    End With
    
    ' Add sample data rows
    Dim dataRows As Variant
    dataRows = Array( _
        Array("Ten du an", "Du an Example", "01/05/2023", "Nguyen Van A"), _
        Array("Ma du an", projectCode, "01/05/2023", "Tran Thi B"), _
        Array("Chu dau tu", "Cong ty ABC", "01/05/2023", "Le Van C"), _
        Array("Dia diem", "Ha Noi", "02/05/2023", "Pham Thi D"), _
        Array("Dien tich", "5000 m2", "03/05/2023", "Hoang Van E"), _
        Array("Tong von dau tu", "50 ty VND", "04/05/2023", "Ngo Thi F"), _
        Array("Thoi gian khoi cong", "01/06/2023", "05/05/2023", "Do Van G"), _
        Array("Thoi gian hoan thanh", "01/12/2024", "05/05/2023", "Ly Thi H"), _
        Array("Tien do", "Dang lap ke hoach", "06/05/2023", "Vu Van I") _
    )
    
    ' Populate sample data
    Dim k As Integer
    For k = 0 To UBound(dataRows)
        ws.Range("A" & (k + 2) & ":D" & (k + 2)).Value = dataRows(k)
    Next k
    
    ' Rename worksheet
    On Error Resume Next
    ws.Name = "Thong tin du an"
    On Error GoTo ErrorHandler
    
    LogDebug "=== CreateProjectInfoTemplateInVBA COMPLETED ==="
    Exit Sub
    
ErrorHandler:
    LogError "CreateProjectInfoTemplateInVBA Error: " & Err.Description
    ShowError "Loi tao template: " & Err.Description
End Sub

Sub CreateProjectDesignTemplateInVBA(projectCode As String)
    ' Template thiết kế dự án
    LogDebug "CreateProjectDesignTemplateInVBA: " & projectCode
    
    ActiveSheet.Cells.Clear
    ActiveSheet.Range("A1").Value = "TEMPLATE: Thiết kế dự án - " & projectCode
    ActiveSheet.Range("A2").Value = "Tên thiết kế"
    ActiveSheet.Range("B2").Value = "Thiết kế Example"
    ActiveSheet.Range("A3").Value = "Phiên bản"
    ActiveSheet.Range("B3").Value = "v1.0"
    ActiveSheet.Range("A4").Value = "Người thiết kế"
    ActiveSheet.Range("B4").Value = "Nguyen Van A"
    ActiveSheet.Range("A5").Value = "Trạng thái"
    ActiveSheet.Range("B5").Value = "Đang thiết kế"
    
    On Error Resume Next
    ActiveSheet.Name = "Thiet ke du an"
    On Error GoTo 0
End Sub

Sub CreateProjectCostTemplateInVBA(projectCode As String)
    ' Template chi phí dự án
    LogDebug "CreateProjectCostTemplateInVBA: " & projectCode
    
    ActiveSheet.Cells.Clear
    ActiveSheet.Range("A1").Value = "TEMPLATE: Chi phí dự án - " & projectCode
    ActiveSheet.Range("A2").Value = "Hạng mục"
    ActiveSheet.Range("B2").Value = "Chi phí dự kiến"
    ActiveSheet.Range("C2").Value = "Chi phí thực tế"
    ActiveSheet.Range("D2").Value = "Chênh lệch"
    ActiveSheet.Range("A3").Value = "Xây dựng"
    ActiveSheet.Range("B3").Value = 1000000000
    ActiveSheet.Range("A4").Value = "Thiết kế"
    ActiveSheet.Range("B4").Value = 200000000
    
    On Error Resume Next
    ActiveSheet.Name = "Chi phi du an"
    On Error GoTo 0
End Sub

Sub CreateSalesReportTemplateInVBA()
    ' Template báo cáo doanh số
    LogDebug "CreateSalesReportTemplateInVBA"
    
    ActiveSheet.Cells.Clear
    ActiveSheet.Range("A1").Value = "TEMPLATE: Báo cáo doanh số"
    ActiveSheet.Range("A2").Value = "Tháng"
    ActiveSheet.Range("B2").Value = "Doanh thu"
    ActiveSheet.Range("C2").Value = "Chi phí"
    ActiveSheet.Range("D2").Value = "Lợi nhuận"
    ActiveSheet.Range("A3").Value = "01/2023"
    ActiveSheet.Range("B3").Value = 5000000
    ActiveSheet.Range("C3").Value = 3000000
    ActiveSheet.Range("D3").Value = "=B3-C3"
    
    On Error Resume Next
    ActiveSheet.Name = "Bao cao doanh so"
    On Error GoTo 0
End Sub

Sub CreateInventoryTemplateInVBA()
    ' Template quản lý tồn kho
    LogDebug "CreateInventoryTemplateInVBA"
    
    ActiveSheet.Cells.Clear
    ActiveSheet.Range("A1").Value = "TEMPLATE: Quản lý tồn kho"
    ActiveSheet.Range("A2").Value = "Sản phẩm"
    ActiveSheet.Range("B2").Value = "Số lượng"
    ActiveSheet.Range("C2").Value = "Đơn vị"
    ActiveSheet.Range("D2").Value = "Giá"
    ActiveSheet.Range("A3").Value = "Sản phẩm A"
    ActiveSheet.Range("B3").Value = 100
    ActiveSheet.Range("C3").Value = "Cái"
    ActiveSheet.Range("D3").Value = 50000
    
    On Error Resume Next
    ActiveSheet.Name = "Quan ly ton kho"
    On Error GoTo 0
End Sub

Sub CreateBudgetTemplateInVBA()
    ' Template kế hoạch ngân sách
    LogDebug "CreateBudgetTemplateInVBA"
    
    ActiveSheet.Cells.Clear
    ActiveSheet.Range("A1").Value = "TEMPLATE: Kế hoạch ngân sách"
    ActiveSheet.Range("A2").Value = "Khoản mục"
    ActiveSheet.Range("B2").Value = "Ngân sách"
    ActiveSheet.Range("C2").Value = "Thực chi"
    ActiveSheet.Range("D2").Value = "Còn lại"
    ActiveSheet.Range("A3").Value = "Marketing"
    ActiveSheet.Range("B3").Value = 10000000
    ActiveSheet.Range("A4").Value = "Nhân sự"
    ActiveSheet.Range("B4").Value = 50000000
    
    On Error Resume Next
    ActiveSheet.Name = "Ke hoach ngan sach"
    On Error GoTo 0
End Sub

Sub CreateTimelineTemplateInVBA()
    ' Template tiến độ dự án
    LogDebug "CreateTimelineTemplateInVBA"
    
    ActiveSheet.Cells.Clear
    ActiveSheet.Range("A1").Value = "TEMPLATE: Tiến độ dự án"
    ActiveSheet.Range("A2").Value = "Công việc"
    ActiveSheet.Range("B2").Value = "Ngày bắt đầu"
    ActiveSheet.Range("C2").Value = "Ngày kết thúc"
    ActiveSheet.Range("D2").Value = "Trạng thái"
    ActiveSheet.Range("A3").Value = "Phân tích yêu cầu"
    ActiveSheet.Range("B3").Value = "01/01/2023"
    ActiveSheet.Range("C3").Value = "15/01/2023"
    ActiveSheet.Range("D3").Value = "Hoàn thành"
    ActiveSheet.Range("A4").Value = "Thiết kế"
    ActiveSheet.Range("B4").Value = "16/01/2023"
    ActiveSheet.Range("C4").Value = "31/01/2023"
    ActiveSheet.Range("D4").Value = "Đang thực hiện"
    
    On Error Resume Next
    ActiveSheet.Name = "Tien do du an"
    On Error GoTo 0
End Sub

'==============================================================================
' DATA OPERATIONS - Quản lý dữ liệu
'==============================================================================

Public Sub OnUploadDataClick(control As IRibbonControl)
    ShowInfo "Chuc nang upload du lieu dang duoc phat trien!"
End Sub

Public Sub OnUploadAllDataClick(control As IRibbonControl)
    ShowInfo "Chuc nang upload toan bo du lieu dang duoc phat trien!"
End Sub

Public Sub OnShowDataClick(control As IRibbonControl)
    ShowInfo "Chuc nang xem du lieu dang duoc phat trien!"
End Sub

Public Sub OnRefreshDataClick(control As IRibbonControl)
    ShowInfo "Chuc nang lam moi du lieu dang duoc phat trien!"
End Sub

'==============================================================================
' REPORTS & FORMULAS - Báo cáo và công thức
'==============================================================================

Public Sub OnCreateReportClick(control As IRibbonControl)
    ShowInfo "Chuc nang tao bao cao dang duoc phat trien!"
End Sub

Public Sub OnUpdateFormulaValuesClick(control As IRibbonControl)
    ShowInfo "Chuc nang cap nhat cong thuc dang duoc phat trien!"
End Sub

'==============================================================================
' ICON LOADING - Tải icon cho ribbon buttons
'==============================================================================

Public Sub LoadImage(control As IRibbonControl, ByRef returnedVal)
    ' Load hình ảnh cho ribbon buttons với error handling
    On Error GoTo ErrorHandler
    
    Dim iconPath As String
    Dim basePath As String
    
    ' Thử các đường dẫn khác nhau cho icons
    basePath = ThisWorkbook.Path
    
    ' Kiểm tra thư mục Icons trước
    iconPath = basePath & "\Icons\"
    If Dir(iconPath, vbDirectory) = "" Then
        iconPath = basePath & "\icons\"
        If Dir(iconPath, vbDirectory) = "" Then
            iconPath = basePath & "\ExcelAddin_CSharp\Icons\"
            If Dir(iconPath, vbDirectory) = "" Then
                iconPath = basePath & "\ExcelAddin_CSharp\icons\"
            End If
        End If
    End If
    
    ' Map control ID với file icon
    Select Case control.ID
        Case "signin"
            iconPath = iconPath & "01. Sign-in.bmp"
        Case "signout"
            iconPath = iconPath & "01. Sign-out.bmp"
        Case "loadTemplate", "loadTemplateMenu", "projectInfo", "projectDesign", "projectCost", "quickTemplateMenu"
            iconPath = iconPath & "02. Open-template.bmp"
        Case "uploadData", "uploadAllData"
            iconPath = iconPath & "03. Download-data.bmp"
        Case "showData", "refreshData"
            iconPath = iconPath & "3.Refresh-data.bmp"
        Case "createReport", "updateFormula"
            iconPath = iconPath & "3.Refresh-data.bmp"
        Case Else
            LogDebug "No icon mapping for control: " & control.ID
            Exit Sub
    End Select
    
    ' Tải icon nếu file tồn tại
    If Dir(iconPath) <> "" Then
        Set returnedVal = LoadPicture(iconPath)
        LogDebug "Icon loaded successfully for " & control.ID
    Else
        LogDebug "Icon file not found: " & iconPath
    End If
    
    Exit Sub
    
ErrorHandler:
    LogError "LoadImage Error for " & control.ID & ": " & Err.Description
End Sub

'==============================================================================
' MESSAGE & LOGGING FUNCTIONS - Hiển thị thông báo và logging
'==============================================================================

Private Sub ShowSuccess(message As String)
    MsgBox message, vbInformation + vbOKOnly, ADDIN_NAME & " - Thanh cong"
End Sub

Private Sub ShowError(message As String)
    MsgBox message, vbCritical + vbOKOnly, ADDIN_NAME & " - Loi"
End Sub

Private Sub ShowWarning(message As String)
    MsgBox message, vbExclamation + vbOKOnly, ADDIN_NAME & " - Canh bao"
End Sub

Private Sub ShowInfo(message As String, Optional title As String = "")
    If title = "" Then title = ADDIN_NAME & " - Thong tin"
    MsgBox message, vbInformation + vbOKOnly, title
End Sub

Private Sub LogDebug(message As String)
    ' Log debug message
    Debug.Print "[" & ADDIN_NAME & "] " & Format(Now, "hh:mm:ss") & " - " & message
End Sub

Private Sub LogError(message As String)
    ' Log error message
    Debug.Print "[" & ADDIN_NAME & "] ERROR " & Format(Now, "hh:mm:ss") & " - " & message
End Sub

'==============================================================================
' ICON TESTING - Debug icon paths
'==============================================================================

Public Sub TestIconPaths()
    ' Test function để debug icon loading
    Dim basePath As String
    Dim iconPath As String
    
    basePath = ThisWorkbook.Path
    Debug.Print "=== ICON PATH TESTING ==="
    Debug.Print "ThisWorkbook.Path: " & basePath
    
    ' Test các đường dẫn icon
    iconPath = basePath & "\Icons\"
    Debug.Print "Testing path 1: " & iconPath
    Debug.Print "Directory exists: " & (Dir(iconPath, vbDirectory) <> "")
    
    If Dir(iconPath, vbDirectory) = "" Then
        iconPath = basePath & "\icons\"
        Debug.Print "Testing path 2: " & iconPath
        Debug.Print "Directory exists: " & (Dir(iconPath, vbDirectory) <> "")
        
        If Dir(iconPath, vbDirectory) = "" Then
            iconPath = basePath & "\ExcelAddin_CSharp\Icons\"
            Debug.Print "Testing path 3: " & iconPath
            Debug.Print "Directory exists: " & (Dir(iconPath, vbDirectory) <> "")
            
            If Dir(iconPath, vbDirectory) = "" Then
                iconPath = basePath & "\ExcelAddin_CSharp\icons\"
                Debug.Print "Testing path 4: " & iconPath
                Debug.Print "Directory exists: " & (Dir(iconPath, vbDirectory) <> "")
            End If
        End If
    End If
    
    ' Test file template icon
    Dim templateIconPath As String
    templateIconPath = iconPath & "02. Open-template.bmp"
    Debug.Print "Final icon path: " & templateIconPath
    Debug.Print "Icon file exists: " & (Dir(templateIconPath) <> "")
    
    Debug.Print "=== END ICON PATH TEST ==="
End Sub

'==============================================================================
' EXCEL EVENT HANDLERS - Xử lý sự kiện Excel
'==============================================================================

Public Sub Auto_Open()
    ' Được gọi khi workbook mở
    On Error Resume Next
    LogDebug "Auto_Open - Starting Add-in initialization"
    InitializeAddin
End Sub

Public Sub Auto_Close()
    ' Được gọi khi workbook đóng
    On Error Resume Next
    LogDebug "Auto_Close - Shutting down Add-in"
    CleanupAddin
End Sub