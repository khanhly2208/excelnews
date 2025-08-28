-- =====================================================
-- COMPLETE DATABASE SCHEMA FOR C# EXCEL ADD-IN
-- Tương đương 100% với Python project database
-- =====================================================

-- Tạo các bảng báo cáo (từ Python report_schema.sql)
CREATE TABLE IF NOT EXISTS bao_cao (
    ma VARCHAR(10) PRIMARY KEY,
    ten VARCHAR(100) NOT NULL,
    mo_ta TEXT,
    loai VARCHAR(50),
    ngay_tao TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    nguoi_tao VARCHAR(50)
);

-- Tạo bảng dữ liệu báo cáo
CREATE TABLE IF NOT EXISTS du_lieu (
    id SERIAL PRIMARY KEY,
    ma_bao_cao VARCHAR(10) REFERENCES bao_cao(ma),
    ky_bao_cao VARCHAR(10),
    ten_chi_tieu VARCHAR(100),
    ma_chi_tieu VARCHAR(20),
    gia_tri NUMERIC(18,2),
    ngay_cap_nhat TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

-- Tạo bảng chỉ tiêu cho báo cáo formula
CREATE TABLE IF NOT EXISTS chi_tieu (
    ma VARCHAR(20) PRIMARY KEY,
    noi_dung TEXT NOT NULL,
    ma_bao_cao VARCHAR(20),
    stt INTEGER,
    cong_thuc TEXT,
    gia_tri_1_nam DECIMAL(18,2),
    gia_tri_cac_nam TEXT,
    ghi_chu TEXT,
    don_vi VARCHAR(20),
    FOREIGN KEY (ma_bao_cao) REFERENCES bao_cao(ma)
);

-- Tạo bảng tham số cho công thức
CREATE TABLE IF NOT EXISTS tham_so (
    id SERIAL PRIMARY KEY,
    ten VARCHAR(100) NOT NULL,
    mo_ta TEXT,
    gia_tri DECIMAL(18,4),
    ky_bao_cao VARCHAR(20),
    CONSTRAINT unique_ten_ky UNIQUE(ten, ky_bao_cao)
);

-- Tạo bảng cho thông tin dự án
CREATE TABLE IF NOT EXISTS project_info (
    id SERIAL PRIMARY KEY,
    project_code VARCHAR(20) UNIQUE NOT NULL,
    project_name VARCHAR(100) NOT NULL,
    customer VARCHAR(100),
    start_date DATE,
    end_date DATE,
    status VARCHAR(20),
    description TEXT,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

-- Tạo bảng cho thiết kế dự án
CREATE TABLE IF NOT EXISTS project_design (
    id SERIAL PRIMARY KEY,
    project_code VARCHAR(20) REFERENCES project_info(project_code),
    component_name VARCHAR(100) NOT NULL,
    component_type VARCHAR(50),
    specs TEXT,
    quantity INTEGER,
    unit_price NUMERIC(15,2),
    total_price NUMERIC(15,2),
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

-- Tạo bảng cho giá định dự án
CREATE TABLE IF NOT EXISTS project_cost (
    id SERIAL PRIMARY KEY,
    project_code VARCHAR(20) REFERENCES project_info(project_code),
    cost_category VARCHAR(50) NOT NULL,
    cost_item VARCHAR(100) NOT NULL,
    planned_amount NUMERIC(15,2),
    actual_amount NUMERIC(15,2),
    variance NUMERIC(15,2),
    notes TEXT,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

-- Tạo bảng users (từ Python mock_database.py)
CREATE TABLE IF NOT EXISTS users (
    id SERIAL PRIMARY KEY,
    username VARCHAR(50) NOT NULL,
    email VARCHAR(100) NOT NULL,
    password VARCHAR(100) NOT NULL,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

-- Tạo bảng sales_data
CREATE TABLE IF NOT EXISTS sales_data (
    id SERIAL PRIMARY KEY,
    date DATE NOT NULL,
    product VARCHAR(100) NOT NULL,
    quantity INTEGER NOT NULL,
    unit_price NUMERIC(10,2) NOT NULL,
    total NUMERIC(12,2) NOT NULL,
    region VARCHAR(50) NOT NULL,
    sales_person VARCHAR(100) NOT NULL
);

-- Tạo bảng inventory
CREATE TABLE IF NOT EXISTS inventory (
    id SERIAL PRIMARY KEY,
    product_id VARCHAR(20) NOT NULL,
    product_name VARCHAR(100) NOT NULL,
    category VARCHAR(50) NOT NULL,
    stock INTEGER NOT NULL,
    reorder_level INTEGER NOT NULL,
    unit_price NUMERIC(10,2) NOT NULL,
    supplier VARCHAR(100) NOT NULL,
    last_updated TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

-- Tạo bảng generic_data
CREATE TABLE IF NOT EXISTS generic_data (
    id SERIAL PRIMARY KEY,
    category VARCHAR(50),
    name VARCHAR(100),
    value TEXT,
    description TEXT,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

-- =====================================================
-- CHÈN DỮ LIỆU MẪU (TƯƠNG ĐƯƠNG PYTHON PROJECT)
-- =====================================================

-- Dữ liệu mẫu cho bảng báo cáo
INSERT INTO bao_cao (ma, ten, mo_ta, loai, nguoi_tao) VALUES 
('BC001', 'Báo cáo doanh thu', 'Báo cáo doanh thu theo tháng', 'Doanh thu', 'admin'),
('BC002', 'Báo cáo chi phí', 'Báo cáo chi phí theo tháng', 'Chi phí', 'admin'),
('BC003', 'Báo cáo lợi nhuận', 'Báo cáo lợi nhuận theo tháng', 'Lợi nhuận', 'admin')
ON CONFLICT (ma) DO NOTHING;

-- Dữ liệu mẫu cho bảng dữ liệu
INSERT INTO du_lieu (ma_bao_cao, ky_bao_cao, ten_chi_tieu, ma_chi_tieu, gia_tri)
VALUES 
('BC001', '2023', 'Doanh thu bán hàng', 'DT001', 1500000000),
('BC001', '2023', 'Doanh thu dịch vụ', 'DT002', 500000000),
('BC001', '2023', 'Tổng doanh thu', 'DT000', 2000000000),
('BC002', '2023', 'Chi phí nguyên vật liệu', 'CP001', 800000000),
('BC002', '2023', 'Chi phí nhân công', 'CP002', 400000000),
('BC002', '2023', 'Chi phí khác', 'CP003', 200000000),
('BC002', '2023', 'Tổng chi phí', 'CP000', 1400000000),
('BC003', '2023', 'Lợi nhuận gộp', 'LN001', 600000000),
('BC003', '2023', 'Lợi nhuận ròng', 'LN002', 450000000)
ON CONFLICT DO NOTHING;

-- Dữ liệu mẫu cho bảng chỉ tiêu
INSERT INTO chi_tieu (ma, noi_dung, ma_bao_cao, stt, cong_thuc, gia_tri_1_nam, don_vi) VALUES
('CT001', 'Doanh thu từ vận chuyển hành khách', 'BC001', 1, 'so_lot * cong_suat * don_gia_thang * so_thang', 2550765000.00, 'VND'),
('CT002', 'Doanh thu từ dịch vụ khác', 'BC001', 2, 'so_luot_ngay * ngay_nam * don_gia_luot * he_so_khai_thac', 985752000.00, 'VND'),
('CT003', 'Tổng doanh thu', 'BC001', 3, 'CT001 + CT002', 3536517000.00, 'VND'),
('CP001', 'Chi phí nhiên liệu', 'BC002', 1, 'CT001 * 0.3', 765229500.00, 'VND'),
('CP002', 'Chi phí nhân công', 'BC002', 2, 'CT001 * 0.2', 510153000.00, 'VND'),
('CP003', 'Chi phí bảo trì', 'BC002', 3, 'CT001 * 0.1', 255076500.00, 'VND'),
('CP004', 'Tổng chi phí', 'BC002', 4, 'CP001 + CP002 + CP003', 1530459000.00, 'VND')
ON CONFLICT (ma) DO NOTHING;

-- Dữ liệu mẫu cho bảng tham số
INSERT INTO tham_so (ten, mo_ta, gia_tri, ky_bao_cao) VALUES
('so_lot', 'Số lốt xe', 10003, '2023'),
('cong_suat', 'Công suất vận hành', 0.85, '2023'),
('don_gia_thang', 'Đơn giá theo tháng', 25005, '2023'),
('don_gia_luot', 'Đơn giá theo lượt', 25004, '2023'),
('so_thang', 'Số tháng trong năm', 12, '2023'),
('so_luot_ngay', 'Số lượt xe trung bình mỗi ngày', 120, '2023'),
('ngay_nam', 'Số ngày hoạt động trong năm', 365, '2023'),
('he_so_khai_thac', 'Hệ số khai thác', 0.9, '2023')
ON CONFLICT (ten, ky_bao_cao) DO NOTHING;

-- Dữ liệu mẫu cho bảng project_info
INSERT INTO project_info (project_code, project_name, customer, start_date, end_date, status, description) VALUES
('PRJ-2023-01', 'Dự án Example', 'Công ty ABC', '2023-06-01', '2024-12-01', 'Đang lập kế hoạch', 'Dự án bất động sản tại Hà Nội'),
('PRJ-2023-02', 'Dự án Beta', 'Công ty XYZ', '2023-07-01', '2024-11-01', 'Đang thực hiện', 'Dự án phần mềm quản lý'),
('PRJ-2023-03', 'Dự án Gamma', 'Công ty DEF', '2023-08-01', '2025-01-01', 'Hoàn thành', 'Dự án hạ tầng IT')
ON CONFLICT (project_code) DO NOTHING;

-- Dữ liệu mẫu cho bảng project_design
INSERT INTO project_design (project_code, component_name, component_type, specs, quantity, unit_price, total_price) VALUES
('PRJ-2023-01', 'Sảnh chính', 'Khu vực', 'Diện tích 150m², Khu vực tiếp khách', 1, 75000000, 75000000),
('PRJ-2023-01', 'Phòng họp', 'Khu vực', 'Diện tích 75m², Có trang bị máy chiếu', 2, 30000000, 60000000),
('PRJ-2023-01', 'Văn phòng', 'Khu vực', 'Diện tích 200m², Không gian mở', 5, 25000000, 125000000),
('PRJ-2023-01', 'Phòng giám đốc', 'Khu vực', 'Diện tích 30m², Có phòng riêng', 1, 40000000, 40000000),
('PRJ-2023-01', 'Phòng làm việc', 'Khu vực', 'Diện tích 180m², Dành cho nhân viên', 6, 20000000, 120000000)
ON CONFLICT DO NOTHING;

-- Dữ liệu mẫu cho bảng project_cost
INSERT INTO project_cost (project_code, cost_category, cost_item, planned_amount, actual_amount, variance, notes) VALUES
('PRJ-2023-01', 'Xây dựng', 'Chi phí xây dựng cơ bản', 30000000000, 28500000000, -1500000000, 'Tiết kiệm được 5%'),
('PRJ-2023-01', 'Thiết bị', 'Mua sắm thiết bị văn phòng', 5000000000, 5200000000, 200000000, 'Vượt dự toán 4%'),
('PRJ-2023-01', 'Nhân công', 'Chi phí nhân công thi công', 10000000000, 9800000000, -200000000, 'Tiết kiệm 2%'),
('PRJ-2023-01', 'Quản lý', 'Chi phí quản lý dự án', 2000000000, 2100000000, 100000000, 'Vượt 5%'),
('PRJ-2023-01', 'Dự phòng', 'Chi phí dự phòng rủi ro', 3000000000, 1500000000, -1500000000, 'Không phát sinh rủi ro lớn')
ON CONFLICT DO NOTHING;

-- Dữ liệu mẫu cho bảng users
INSERT INTO users (username, email, password) VALUES
('admin', 'admin@example.com', 'admin123'),
('user1', 'user1@example.com', 'user123'),
('manager', 'manager@example.com', 'manager123')
ON CONFLICT DO NOTHING;

-- Dữ liệu mẫu cho bảng sales_data
INSERT INTO sales_data (date, product, quantity, unit_price, total, region, sales_person) VALUES
('2023-01-15', 'Laptop Dell Inspiron', 10, 15000000, 150000000, 'Miền Bắc', 'Nguyễn Văn A'),
('2023-01-20', 'Máy tính để bàn HP', 5, 12000000, 60000000, 'Miền Nam', 'Trần Thị B'),
('2023-02-10', 'Màn hình Samsung', 20, 5000000, 100000000, 'Miền Trung', 'Lê Văn C'),
('2023-02-15', 'Bàn phím cơ Logitech', 50, 2000000, 100000000, 'Miền Bắc', 'Phạm Thị D'),
('2023-03-05', 'Chuột không dây', 100, 500000, 50000000, 'Miền Nam', 'Hoàng Văn E')
ON CONFLICT DO NOTHING;

-- Dữ liệu mẫu cho bảng inventory
INSERT INTO inventory (product_id, product_name, category, stock, reorder_level, unit_price, supplier) VALUES
('PRD001', 'Laptop Dell Inspiron 15', 'Máy tính xách tay', 25, 10, 15000000, 'Dell Vietnam'),
('PRD002', 'Máy tính để bàn HP Pavilion', 'Máy tính để bàn', 15, 5, 12000000, 'HP Vietnam'),
('PRD003', 'Màn hình Samsung 24 inch', 'Thiết bị ngoại vi', 40, 15, 5000000, 'Samsung Electronics'),
('PRD004', 'Bàn phím cơ Logitech MX', 'Thiết bị ngoại vi', 60, 20, 2000000, 'Logitech Vietnam'),
('PRD005', 'Chuột không dây Microsoft', 'Thiết bị ngoại vi', 80, 25, 500000, 'Microsoft Vietnam')
ON CONFLICT DO NOTHING;

-- Dữ liệu mẫu cho bảng generic_data
INSERT INTO generic_data (category, name, value, description) VALUES
('Config', 'Database Version', '1.0', 'Phiên bản cơ sở dữ liệu hiện tại'),
('Config', 'Last Update', '2023-12-01', 'Lần cập nhật cuối cùng'),
('Settings', 'Default Currency', 'VND', 'Đơn vị tiền tệ mặc định'),
('Settings', 'Date Format', 'DD/MM/YYYY', 'Định dạng ngày tháng'),
('System', 'Created By', 'C# Excel Add-in', 'Hệ thống tạo dữ liệu')
ON CONFLICT DO NOTHING;

-- =====================================================
-- TẠO INDEX ĐỂ TỐI ƯU HIỆU SUẤT
-- =====================================================

CREATE INDEX IF NOT EXISTS idx_du_lieu_ma_bao_cao ON du_lieu(ma_bao_cao);
CREATE INDEX IF NOT EXISTS idx_du_lieu_ky_bao_cao ON du_lieu(ky_bao_cao);
CREATE INDEX IF NOT EXISTS idx_chi_tieu_ma_bao_cao ON chi_tieu(ma_bao_cao);
CREATE INDEX IF NOT EXISTS idx_project_design_code ON project_design(project_code);
CREATE INDEX IF NOT EXISTS idx_project_cost_code ON project_cost(project_code);
CREATE INDEX IF NOT EXISTS idx_sales_data_date ON sales_data(date);
CREATE INDEX IF NOT EXISTS idx_inventory_product_id ON inventory(product_id);

-- =====================================================
-- HOÀN THÀNH SCHEMA DATABASE
-- =====================================================

-- Cập nhật thống kê cho PostgreSQL
ANALYZE;

-- Hiển thị thông tin về các bảng đã tạo
SELECT 
    schemaname,
    tablename,
    tableowner
FROM pg_tables 
WHERE schemaname = 'public' 
ORDER BY tablename; 