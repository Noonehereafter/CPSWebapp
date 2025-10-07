# Migration Guide - Chuyển sang Config.gs

## Tổng quan
Đã tạo file `Config.gs` để tập trung quản lý tất cả các biến cấu hình, hằng số, và mapping trong ứng dụng.

## Các thay đổi đã thực hiện

### 1. **WebApp.gs** ✅
- Đã xóa: `const SS = SpreadsheetApp.getActiveSpreadsheet();`
- Sử dụng `SS` từ `Config.gs`
- Thay `'Emails'` → `SHEET_NAMES.EMAILS`
- Thay `'admin'` → `USER_ROLES.ADMIN`
- Thay `'none'` → `USER_ROLES.NONE`

### 2. **Crud.gs** ✅
- Đã xóa: `const TONG_HOP_SHEET_NAME = 'Tổng hợp';`
- Thay `TONG_HOP_SHEET_NAME` → `SHEET_NAMES.TONG_HOP`
- Thay `row[17] !== 'huy'` → `row[COLUMNS.TRANG_THAI_DUYET] !== TRANG_THAI.HUY`
- Sử dụng `FILTER_COLUMN_MAPPING` thay vì hardcode mapping
- Sử dụng `DATE_FORMAT.TIMEZONE` và `DATE_FORMAT.DISPLAY`
- Sử dụng `getMessage('ERROR', 'SHEET_NOT_FOUND')`
- Thay `'cho_duyet'` → `TRANG_THAI.CHO_DUYET`
- Thay `row[0]` → `row[COLUMNS.SO_PHIEU]`

### 3. **Utils.gs** ✅
- Thay `'AuditLog'` → `SHEET_NAMES.AUDIT_LOG`
- Thay `'Tổng hợp'` → `SHEET_NAMES.TONG_HOP`
- Sử dụng `SO_PHIEU_CONFIG.SEPARATOR`, `SO_PHIEU_CONFIG.STT_PADDING`
- Sử dụng `NUMBER_FORMAT.DECIMAL_PLACES`
- Sử dụng `getMessage('ERROR', 'SHEET_NOT_FOUND')`

### 4. **Admin.gs** ✅
- Đã xóa hardcode allowed sheets list
- Sử dụng `ALLOWED_CATALOG_SHEETS` từ Config
- Thay `'admin'` → `USER_ROLES.ADMIN`
- Sử dụng `getMessage('ERROR', 'NO_PERMISSION')`
- Sử dụng `getMessage('ERROR', 'INVALID_DATA')`

### 5. **Approval.gs** ✅
- Thay `'Tổng hợp'` → `SHEET_NAMES.TONG_HOP`
- Thay `'cho_duyet'` → `TRANG_THAI.CHO_DUYET`
- Thay `'admin'` → `USER_ROLES.ADMIN`
- Sử dụng `getMessage('ERROR', 'SHEET_NOT_FOUND')`

## Các file cần cập nhật tiếp (nếu có)

### Validate.gs (chưa kiểm tra)
- Sử dụng `VALIDATION_RULES` từ Config
- Sử dụng các constants từ Config

### Các file khác
- Kiểm tra và cập nhật nếu có sử dụng hardcode strings

## Lợi ích của việc migration

### 1. **Dễ bảo trì**
```javascript
// Trước:
const sheet = SS.getSheetByName('Tổng hợp');
if (row[17] !== 'huy') { ... }

// Sau:
const sheet = SS.getSheetByName(SHEET_NAMES.TONG_HOP);
if (row[COLUMNS.TRANG_THAI_DUYET] !== TRANG_THAI.HUY) { ... }
```

### 2. **Tránh lỗi typo**
```javascript
// Trước: có thể viết nhầm
if (status === 'cho_duyet') // hoặc 'cho duyet' hoặc 'choDuyet'

// Sau: IDE autocomplete, không lo typo
if (status === TRANG_THAI.CHO_DUYET)
```

### 3. **Thay đổi dễ dàng**
```javascript
// Nếu muốn đổi tên sheet 'Tổng hợp' → 'Data'
// Chỉ cần sửa 1 chỗ trong Config.gs:
TONG_HOP: 'Data',
```

### 4. **Tài liệu tự động**
```javascript
// Config.gs đóng vai trò như documentation
// Nhìn vào Config là biết toàn bộ cấu trúc app
```

## Cách sử dụng Config.gs

### Truy cập sheet names
```javascript
const tongHopSheet = SS.getSheetByName(SHEET_NAMES.TONG_HOP);
const emailsSheet = SS.getSheetByName(SHEET_NAMES.EMAILS);
const auditSheet = SS.getSheetByName(SHEET_NAMES.AUDIT_LOG);
```

### Truy cập column index
```javascript
const soPhieuIndex = COLUMNS.SO_PHIEU; // 0
const ngayIndex = COLUMNS.NGAY; // 1
const trangThaiIndex = COLUMNS.TRANG_THAI_DUYET; // 17
```

### Truy cập constants
```javascript
if (status === TRANG_THAI.CHO_DUYET) { ... }
if (status === TRANG_THAI.DA_DUYET) { ... }
if (khauTru === KHAU_TRU.CO) { ... }
```

### Sử dụng helper functions
```javascript
const sheetName = getSheetName('TONG_HOP'); // 'Tổng hợp'
const columnIndex = getColumnIndex('SO_PHIEU'); // 0
const headerName = getHeaderName(0); // 'Số phiếu'
const message = getMessage('ERROR', 'SHEET_NOT_FOUND');
```

### Validation rules
```javascript
const rule = getValidationRule('SO_LAO_DONG');
// { REQUIRED: true, MIN: 0, MESSAGE: '...' }
```

## Checklist Migration

- [x] Config.gs created
- [x] WebApp.gs updated
- [x] Crud.gs updated (partially)
- [x] Utils.gs updated
- [x] Admin.gs updated (partially)
- [x] Approval.gs updated (partially)
- [ ] Validate.gs updated
- [ ] Full testing
- [ ] Update deployment

## Notes

1. **Order of files in Apps Script**: Đảm bảo `Config.gs` được tải trước các file khác
2. **Global scope**: Tất cả constants trong Config.gs đều global, không cần import
3. **Backward compatibility**: Một số chỗ vẫn dùng hardcode để đảm bảo tương thích, sẽ migrate dần

## Testing Checklist

- [ ] Test tạo phiếu mới (createRecord)
- [ ] Test lấy danh sách (getRecords)
- [ ] Test filters
- [ ] Test approval process
- [ ] Test admin functions
- [ ] Test audit log
- [ ] Test số phiếu generation
- [ ] Test validation
- [ ] Test date formatting
- [ ] Test user permissions

## Rollback Plan

Nếu có lỗi, có thể rollback bằng cách:
1. Restore backup files từ folder `Backup/`
2. Hoặc revert từng file về version cũ
3. Config.gs có thể xóa nếu chưa migrate hết

