/**
 * @file 0_Config.gs
 * @description Chứa toàn bộ các biến cấu hình, hằng số, và mapping cho ứng dụng
 * @note File được đặt tên bắt đầu bằng "0_" để đảm bảo load đầu tiên trong Google Apps Script
 * Tạo file này để thuận tiện tham chiếu và chỉnh sửa code
 */

// ==================== SPREADSHEET & SHEETS ====================
/**
 * Object chính của Google Spreadsheet
 */
const SS = SpreadsheetApp.getActiveSpreadsheet();

/**
 * Tên các sheet trong Spreadsheet
 */
const SHEET_NAMES = {
  TONG_HOP: 'Tổng hợp',           // Sheet chứa dữ liệu chính
  EMAILS: 'Emails',                // Sheet quản lý người dùng
  AUDIT_LOG: 'AuditLog',           // Sheet ghi log hành động
  
  // Các sheet danh mục (Catalog)
  CATALOG_XUONG: 'Catalog_Xuong',
  CATALOG_KHAU_THEO_XUONG: 'Catalog_KhauTheoXuong',
  CATALOG_MA_DON_VI: 'Catalog_MaDonVi',
  CATALOG_LOAI_CONG: 'Catalog_LoaiCong',
  CATALOG_KHACH_HANG: 'Catalog_KhachHang',
  PRICEBOOK: 'Pricebook',
  SETTINGS: 'Settings'
};

/**
 * Danh sách các sheet được phép truy cập trong admin
 */
const ALLOWED_CATALOG_SHEETS = [
  SHEET_NAMES.EMAILS,
  SHEET_NAMES.CATALOG_XUONG,
  SHEET_NAMES.CATALOG_KHAU_THEO_XUONG,
  SHEET_NAMES.CATALOG_MA_DON_VI,
  SHEET_NAMES.CATALOG_LOAI_CONG,
  SHEET_NAMES.PRICEBOOK,
  SHEET_NAMES.CATALOG_KHACH_HANG,
  SHEET_NAMES.SETTINGS
];

// ==================== COLUMN MAPPINGS ====================
/**
 * Mapping tên cột trong sheet 'Tổng hợp' (theo thứ tự index)
 * Index bắt đầu từ 0
 */
const COLUMNS = {
  SO_PHIEU: 0,              // A - Số phiếu
  NGAY: 1,                  // B - Ngày
  XUONG: 2,                 // C - Xưởng
  KHAU_CHUYEN: 3,           // D - Khâu/Chuyền
  CODE: 4,                  // E - Code
  MA_DON_VI: 5,             // F - Mã đơn vị
  LOAI_CONG: 6,             // G - Loại công
  SO_LAO_DONG: 7,           // H - Số lao động
  SO_CONG_LD: 8,            // I - Số công/LĐ
  TONG_CONG: 9,             // J - Tổng công
  DON_GIA: 10,              // K - Đơn giá
  QUY_LUONG: 11,            // L - Quỹ lương
  PHAN_BO_KHACH_HANG: 12,   // M - Phân bổ khách hàng
  CONG_VIEC_PHAT_SINH: 13,  // N - Công việc phát sinh
  DIEN_GIAI: 14,            // O - Diễn giải
  XUONG_BI_KHAU_TRU: 15,    // P - Xưởng bị khấu trừ
  KHAU_CHUYEN_BI_KHAU_TRU: 16, // Q - Khâu/Chuyền bị khấu trừ
  TRANG_THAI_DUYET: 17,     // R - TrangThaiDuyet
  NGUOI_TAO: 18,            // S - NguoiTao
  THOI_DIEM_TAO: 19,        // T - ThoiDiemTao
  NGUOI_SUA: 20,            // U - NguoiSua
  THOI_DIEM_SUA: 21,        // V - ThoiDiemSua
  NGUOI_DUYET: 22,          // W - NguoiDuyet
  THOI_DIEM_DUYET: 23,      // X - ThoiDiemDuyet
  GHI_CHU: 24,              // Y - GhiChu (lý do từ chối)
  KHAU_TRU: 25,             // Z - Khấu trừ (Có/Không)
  MA_DON_VI_BI_KHAU_TRU: 26 // AA - Mã đơn vị bị khấu trừ
};

/**
 * Mapping tên header hiển thị với tên cột trong code
 */
const HEADER_NAMES = {
  [COLUMNS.SO_PHIEU]: 'Số phiếu',
  [COLUMNS.NGAY]: 'Ngày',
  [COLUMNS.XUONG]: 'Xưởng',
  [COLUMNS.KHAU_CHUYEN]: 'Khâu/Chuyền',
  [COLUMNS.CODE]: 'Code',
  [COLUMNS.MA_DON_VI]: 'Mã đơn vị',
  [COLUMNS.LOAI_CONG]: 'Loại công',
  [COLUMNS.SO_LAO_DONG]: 'Số lao động',
  [COLUMNS.SO_CONG_LD]: 'Số công/LĐ',
  [COLUMNS.TONG_CONG]: 'Tổng công',
  [COLUMNS.DON_GIA]: 'Đơn giá',
  [COLUMNS.QUY_LUONG]: 'Quỹ lương',
  [COLUMNS.PHAN_BO_KHACH_HANG]: 'Phân bổ khách hàng',
  [COLUMNS.CONG_VIEC_PHAT_SINH]: 'Công việc phát sinh',
  [COLUMNS.DIEN_GIAI]: 'Diễn giải',
  [COLUMNS.XUONG_BI_KHAU_TRU]: 'Xưởng bị khấu trừ',
  [COLUMNS.KHAU_CHUYEN_BI_KHAU_TRU]: 'Khâu/Chuyền bị khấu trừ',
  [COLUMNS.TRANG_THAI_DUYET]: 'TrangThaiDuyet',
  [COLUMNS.NGUOI_TAO]: 'NguoiTao',
  [COLUMNS.THOI_DIEM_TAO]: 'ThoiDiemTao',
  [COLUMNS.NGUOI_SUA]: 'NguoiSua',
  [COLUMNS.THOI_DIEM_SUA]: 'ThoiDiemSua',
  [COLUMNS.NGUOI_DUYET]: 'NguoiDuyet',
  [COLUMNS.THOI_DIEM_DUYET]: 'ThoiDiemDuyet',
  [COLUMNS.GHI_CHU]: 'GhiChu',
  [COLUMNS.KHAU_TRU]: 'Khấu trừ',
  [COLUMNS.MA_DON_VI_BI_KHAU_TRU]: 'Mã đơn vị bị khấu trừ'
};

/**
 * Mapping cho filters - ánh xạ tên field trong filter với tên cột trong sheet
 */
const FILTER_COLUMN_MAPPING = {
  'xuong': 'Xưởng',
  'loaiCong': 'Loại công',
  'trangThai': 'TrangThaiDuyet',
  'khauTru': 'Khấu trừ',
  'xuongBiKhauTru': 'Xưởng bị khấu trừ'
};

// ==================== TRẠNG THÁI & GIÁ TRỊ ====================
/**
 * Các trạng thái duyệt phiếu
 */
const TRANG_THAI = {
  CHO_DUYET: 'choduyệt',
  DA_DUYET: 'dađượcduyệt',
  TU_CHOI: 'bịtừchối',
  HUY: 'huy'
};

/**
 * Các giá trị khấu trừ
 */
const KHAU_TRU = {
  CO: 'Có',
  KHONG: 'Không'
};

/**
 * Các vai trò người dùng
 */
const USER_ROLES = {
  ADMIN: 'admin',
  USER: 'user',
  APPROVER: 'approver',
  VIEWER: 'viewer',
  NONE: 'none'
};

// ==================== CẤU HÌNH SỐ PHIẾU ====================
/**
 * Cấu hình sinh số phiếu
 * Format: [STT]/[mmyyyy]/[VietTat]
 * Ví dụ: 0001/012024/BHA
 */
const SO_PHIEU_CONFIG = {
  STT_PADDING: 4,              // Độ dài STT (0001)
  SEPARATOR: '/',              // Ký tự phân cách
  RESET_MONTHLY: true          // Reset STT về 1 mỗi đầu tháng
};

// ==================== PHÂN TRANG & GIỚI HẠN ====================
/**
 * Cấu hình phân trang và giới hạn dữ liệu
 */
const PAGINATION_CONFIG = {
  DEFAULT_PAGE_SIZE: 10,       // Số bản ghi mặc định trên 1 trang
  MAX_PAGE_SIZE: 100,          // Số bản ghi tối đa trên 1 trang
  MAX_EXPORT_RECORDS: 10000    // Số bản ghi tối đa khi xuất Excel
};

// ==================== CẤU HÌNH TIMEOUT ====================
/**
 * Cấu hình timeout cho các thao tác
 */
const TIMEOUT_CONFIG = {
  CATALOG_LOAD: 8000,          // 8 giây timeout khi tải catalogs
  RECORD_FETCH: 10000,         // 10 giây timeout khi tải records
  EXPORT_EXCEL: 30000          // 30 giây timeout khi xuất Excel
};

// ==================== CẤU HÌNH CACHE ====================
/**
 * Cấu hình cache phía client (sessionStorage)
 */
const CACHE_CONFIG = {
  CATALOGS_TTL: 300000,        // 5 phút (300,000 ms)
  RECORDS_TTL: 300000,         // 5 phút (300,000 ms)
  PREFETCH_IDLE_TIMEOUT: 1500  // 1.5 giây sau khi idle mới prefetch
};

// ==================== CẤU HÌNH ĐỊNH DẠNG ====================
/**
 * Cấu hình định dạng ngày tháng
 */
const DATE_FORMAT = {
  DISPLAY: 'dd/MM/yyyy',       // Định dạng hiển thị
  INPUT: 'yyyy-MM-dd',         // Định dạng input HTML5
  TIMEZONE: 'Asia/Ho_Chi_Minh' // Múi giờ
};

/**
 * Cấu hình định dạng số
 */
const NUMBER_FORMAT = {
  DECIMAL_PLACES: 2,           // Số chữ số thập phân
  THOUSANDS_SEPARATOR: '.',    // Dấu phân cách hàng nghìn (ví dụ: 1.000.000)
  DECIMAL_SEPARATOR: ','       // Dấu phân cách thập phân (ví dụ: 1,50)
};

// ==================== CẤU HÌNH IN ẤN ====================
/**
 * Cấu hình in phiếu A5 landscape
 */
const PRINT_CONFIG = {
  PAGE_SIZE: 'A5',
  ORIENTATION: 'landscape',
  DEFAULT_COLUMNS: [
    'Số phiếu',
    'Ngày',
    'Xưởng',
    'Khâu/Chuyền',
    'Loại công',
    'Số lao động',
    'Số công/LĐ',
    'Tổng công',
    'Đơn giá',
    'Quỹ lương',
    'Phân bổ khách hàng',
    'Công việc phát sinh',
    'Diễn giải',
    'Xưởng bị khấu trừ',
    'Khâu/Chuyền bị khấu trừ',
    'Khấu trừ'
  ]
};

// ==================== CẤU HÌNH XUẤT EXCEL ====================
/**
 * Cấu hình xuất Excel
 */
const EXCEL_CONFIG = {
  HEADER_BACKGROUND: '#0066cc', // Màu nền header (Bitis Blue)
  HEADER_FONT_COLOR: '#ffffff', // Màu chữ header (Trắng)
  DEFAULT_COLUMNS: [
    'Số phiếu',
    'Ngày',
    'Xưởng',
    'Khâu/Chuyền',
    'Loại công',
    'Số lao động',
    'Số công/LĐ',
    'Tổng công',
    'Đơn giá',
    'Quỹ lương',
    'Phân bổ khách hàng',
    'TrangThaiDuyet'
  ],
  FILE_PREFIX: 'Cong_Phat_Sinh_Export_'
};

// ==================== THÔNG ĐIỆP & LABELS ====================
/**
 * Các thông điệp thông báo
 */
const MESSAGES = {
  SUCCESS: {
    SAVE: 'Tạo phiếu thành công!',
    UPDATE: 'Cập nhật phiếu thành công!',
    APPROVE: 'Duyệt phiếu thành công!',
    REJECT: 'Từ chối phiếu thành công!',
    CANCEL: 'Hủy phiếu thành công!',
    EXPORT: 'Xuất Excel thành công!'
  },
  ERROR: {
    NO_PERMISSION: 'Bạn không có quyền thực hiện thao tác này.',
    INVALID_DATA: 'Dữ liệu không hợp lệ.',
    SHEET_NOT_FOUND: 'Không tìm thấy sheet.',
    RECORD_NOT_FOUND: 'Không tìm thấy bản ghi.',
    CONNECTION_FAILED: 'Lỗi kết nối server.',
    TIMEOUT: 'Hết thời gian chờ. Vui lòng thử lại.',
    SYSTEM_ERROR: 'Lỗi hệ thống.'
  },
  WARNING: {
    NO_SELECTION: 'Vui lòng chọn ít nhất một bản ghi.',
    KHAU_TRU_REQUIRED: 'CPS có khấu trừ!\n\nVui lòng kiểm tra kỹ các thông tin:\n- Xưởng bị khấu trừ\n- Khâu/Chuyền bị khấu trừ\n- Mã đơn vị bị khấu trừ\n\nBạn có chắc chắn muốn tiếp tục lưu?',
    CONFIRM_DELETE: 'Bạn có chắc chắn muốn xóa?',
    CONFIRM_CANCEL: 'Bạn có chắc chắn muốn hủy phiếu này?'
  }
};

/**
 * Labels cho các trường dữ liệu
 */
const FIELD_LABELS = {
  SO_PHIEU: 'Số phiếu',
  NGAY: 'Ngày',
  XUONG: 'Xưởng',
  KHAU_CHUYEN: 'Khâu/Chuyền',
  CODE: 'Code',
  MA_DON_VI: 'Mã đơn vị',
  LOAI_CONG: 'Loại công',
  SO_LAO_DONG: 'Số lao động',
  SO_CONG_LD: 'Số công/LĐ',
  TONG_CONG: 'Tổng công',
  DON_GIA: 'Đơn giá',
  QUY_LUONG: 'Quỹ lương',
  PHAN_BO_KHACH_HANG: 'Phân bổ khách hàng',
  CONG_VIEC_PHAT_SINH: 'Công việc phát sinh',
  DIEN_GIAI: 'Diễn giải',
  XUONG_BI_KHAU_TRU: 'Xưởng bị khấu trừ',
  KHAU_CHUYEN_BI_KHAU_TRU: 'Khâu/Chuyền bị khấu trừ',
  MA_DON_VI_BI_KHAU_TRU: 'Mã đơn vị bị khấu trừ',
  KHAU_TRU: 'Khấu trừ'
};

// ==================== VALIDATION RULES ====================
/**
 * Các quy tắc validate dữ liệu
 */
const VALIDATION_RULES = {
  SO_PHIEU: {
    REQUIRED: true,
    PATTERN: /^\d{4}\/\d{6}\/[A-Z]{2,5}$/,
    MESSAGE: 'Số phiếu không đúng định dạng (0001/012024/BHA)'
  },
  NGAY: {
    REQUIRED: true,
    MESSAGE: 'Ngày là bắt buộc'
  },
  XUONG: {
    REQUIRED: true,
    MESSAGE: 'Xưởng là bắt buộc'
  },
  KHAU_CHUYEN: {
    REQUIRED: true,
    MESSAGE: 'Khâu/Chuyền là bắt buộc'
  },
  LOAI_CONG: {
    REQUIRED: true,
    MESSAGE: 'Loại công là bắt buộc'
  },
  SO_LAO_DONG: {
    REQUIRED: true,
    MIN: 0,
    MESSAGE: 'Số lao động phải lớn hơn 0'
  },
  SO_CONG_LD: {
    REQUIRED: true,
    MIN: 0,
    MESSAGE: 'Số công/LĐ phải lớn hơn 0'
  },
  CONG_VIEC_PHAT_SINH: {
    REQUIRED: true,
    MIN_LENGTH: 10,
    MESSAGE: 'Công việc phát sinh phải có ít nhất 10 ký tự'
  },
  PHAN_BO_KHACH_HANG: {
    REQUIRED: true,
    MESSAGE: 'Phân bổ khách hàng là bắt buộc'
  }
};

// ==================== UI COLORS (BITIS BRANDING) ====================
/**
 * Màu sắc UI theo thương hiệu Bitis
 */
const UI_COLORS = {
  PRIMARY: '#0066cc',          // Bitis Blue
  PRIMARY_DARK: '#004499',     // Darker Blue
  SECONDARY: '#cc0000',        // Bitis Red
  SECONDARY_DARK: '#990000',   // Darker Red
  SUCCESS: '#4caf50',          // Green
  WARNING: '#ff9800',          // Orange
  DANGER: '#cc0000',           // Red
  INFO: '#0066cc',             // Blue
  LIGHT: '#f5f5f5',           // Light Gray
  DARK: '#333333'             // Dark Gray
};

// ==================== EXPORT ====================
/**
 * Export các hằng số để sử dụng trong các file khác
 * Lưu ý: Google Apps Script không hỗ trợ ES6 modules,
 * nên các biến này sẽ tự động available globally
 */

// Các hàm helper để truy cập config
function getSheetName(key) {
  return SHEET_NAMES[key];
}

function getColumnIndex(key) {
  return COLUMNS[key];
}

function getHeaderName(columnIndex) {
  return HEADER_NAMES[columnIndex];
}

function getTrangThai(key) {
  return TRANG_THAI[key];
}

function getMessage(category, key) {
  return MESSAGES[category] && MESSAGES[category][key];
}

function getValidationRule(field) {
  return VALIDATION_RULES[field];
}

function getUIColor(key) {
  return UI_COLORS[key];
}

