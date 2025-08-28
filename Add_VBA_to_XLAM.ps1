# Add_VBA_to_XLAM.ps1
# Script tự động thêm VBA code vào file XLAM

param(
    [string]$XlamPath = "ExcelAddin_CSharp.xlam",
    [string]$VbaPath = "SimpleRibbonCallbacks.bas"
)

try {
    Write-Host "🔧 ĐANG THÊM VBA CODE VÀO XLAM..." -ForegroundColor Yellow
    Write-Host ""

    # Kiểm tra files
    if (-not (Test-Path $XlamPath)) {
        throw "❌ Không tìm thấy file XLAM: $XlamPath"
    }
    
    if (-not (Test-Path $VbaPath)) {
        throw "❌ Không tìm thấy file VBA: $VbaPath" 
    }

    Write-Host "✅ File XLAM: $XlamPath" -ForegroundColor Green
    Write-Host "✅ File VBA: $VbaPath" -ForegroundColor Green
    Write-Host ""

    # Đọc VBA code
    $vbaCode = Get-Content $VbaPath -Raw -Encoding UTF8
    Write-Host "✅ Đã đọc VBA code ($(($vbaCode -split "`n").Count) dòng)" -ForegroundColor Green

    # Tạo Excel Application
    Write-Host "🔧 Đang khởi động Excel..." -ForegroundColor Yellow
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    # Mở XLAM
    Write-Host "📂 Đang mở file XLAM..." -ForegroundColor Yellow
    $fullPath = (Resolve-Path $XlamPath).Path
    $workbook = $excel.Workbooks.Open($fullPath)

    # Kiểm tra VBA Project
    Write-Host "🔍 Đang kiểm tra VBA Project..." -ForegroundColor Yellow
    $vbProject = $workbook.VBProject

    # Xóa module cũ nếu có
    try {
        $oldModule = $vbProject.VBComponents.Item("SimpleRibbonCallbacks")
        if ($oldModule) {
            Write-Host "🗑️ Xóa module cũ..." -ForegroundColor Yellow
            $vbProject.VBComponents.Remove($oldModule)
        }
    } catch {
        # Module không tồn tại - OK
    }

    # Thêm module mới
    Write-Host "➕ Đang thêm module VBA mới..." -ForegroundColor Yellow
    $newModule = $vbProject.VBComponents.Add(1) # 1 = vbext_ct_StdModule
    $newModule.Name = "SimpleRibbonCallbacks"

    # Thêm code
    Write-Host "📝 Đang thêm VBA code..." -ForegroundColor Yellow
    $newModule.CodeModule.AddFromString($vbaCode)

    # Lưu và đóng
    Write-Host "💾 Đang lưu file..." -ForegroundColor Yellow
    $workbook.Save()
    $workbook.Close()
    $excel.Quit()

    # Cleanup COM objects
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($newModule) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($vbProject) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null

    Write-Host ""
    Write-Host "🎉 THÀNH CÔNG!" -ForegroundColor Green
    Write-Host "✅ VBA code đã được thêm vào XLAM" -ForegroundColor Green
    Write-Host ""
    Write-Host "🎯 TIẾP THEO CẦN LÀM:" -ForegroundColor Cyan
    Write-Host "1. Thêm Ribbon XML bằng Office RibbonX Editor" -ForegroundColor White
    Write-Host "2. Enable Add-in trong Excel Options" -ForegroundColor White
    Write-Host ""

} catch {
    Write-Host ""
    Write-Host "❌ LỖI: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host ""
    Write-Host "🔧 CÁCH SỬA THỦ CÔNG:" -ForegroundColor Yellow
    Write-Host "1. Mở file XLAM trong Excel" -ForegroundColor White
    Write-Host "2. Alt + F11 (VBA Editor)" -ForegroundColor White
    Write-Host "3. Insert > Module" -ForegroundColor White
    Write-Host "4. Đặt tên: SimpleRibbonCallbacks" -ForegroundColor White
    Write-Host "5. Copy code từ SimpleRibbonCallbacks.bas" -ForegroundColor White
    Write-Host "6. Paste vào Module" -ForegroundColor White
    Write-Host "7. Ctrl+S để lưu" -ForegroundColor White
    
    # Cleanup nếu có lỗi
    try {
        if ($workbook) { $workbook.Close() }
        if ($excel) { $excel.Quit() }
    } catch {}
    
    exit 1
} 