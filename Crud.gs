/**
 * @file Crud.gs
 * @description Chứa các hàm CRUD (Tạo, Đọc, Cập nhật, Xóa) cho dữ liệu chính.
 * @requires 0_Config.gs - File cấu hình chứa các biến toàn cục
 */

/**
 * Lấy danh sách các bản ghi từ sheet 'Tổng hợp' với tùy chọn lọc và phân trang.
 * @param {object} filters - Đối tượng chứa các bộ lọc. Ví dụ: { xuong: 'Xưởng A', loaiCong: 'Bốc xếp' }.
 * @param {number} page - Số trang hiện tại (bắt đầu từ 1).
 * @param {number} pageSize - Số bản ghi trên mỗi trang.
 * @returns {object} Đối tượng chứa danh sách bản ghi và thông tin phân trang.
 */
function getRecords(filters = {}, page = 1, pageSize = 20) {
  try {
    const sheet = SS.getSheetByName(SHEET_NAMES.TONG_HOP);
    if (!sheet) return createResponse(false, null, getMessage('ERROR', 'SHEET_NOT_FOUND'));

    const data = sheet.getDataRange().getValues();
    const headers = data.shift() || [];

    let filteredData = data.filter(row => row[COLUMNS.TRANG_THAI_DUYET] !== TRANG_THAI.HUY); // Luôn lọc bỏ các phiếu đã hủy

    // Áp dụng bộ lọc
    if (filters) {
      console.log('Applying filters:', filters);
      console.log('Headers:', headers);
      Object.keys(filters).forEach(key => {
        if (key === 'search') {
          // Tìm kiếm toàn văn
          const searchTerm = filters[key].toLowerCase();
          filteredData = filteredData.filter(row => {
            return row.some(cell => 
              cell && cell.toString().toLowerCase().includes(searchTerm)
            );
          });
        } else {
          // Lọc theo cột cụ thể - sử dụng FILTER_COLUMN_MAPPING từ Config
          const columnName = FILTER_COLUMN_MAPPING[key] || key;
          const columnIndex = headers.indexOf(columnName);
          
          if (columnIndex !== -1 && filters[key]) {
            console.log(`Filtering by ${key} (column: ${columnName}, index: ${columnIndex}) with value: ${filters[key]}`);
            const beforeCount = filteredData.length;
            filteredData = filteredData.filter(row => {
              const cellValue = row[columnIndex];
              if (!cellValue) return false;
              const matches = cellValue.toString().toLowerCase().includes(filters[key].toLowerCase());
              console.log(`Cell value: "${cellValue}", Filter: "${filters[key]}", Matches: ${matches}`);
              return matches;
            });
            console.log(`Filter ${key}: ${beforeCount} -> ${filteredData.length} records`);
          } else {
            console.log(`Column ${columnName} not found or no filter value for ${key}`);
          }
        }
      });
    }

    // Phân trang
    const totalRecords = filteredData.length;
    const totalPages = Math.ceil(totalRecords / pageSize);
    const startIndex = (page - 1) * pageSize;
    const pageData = filteredData.slice(startIndex, startIndex + pageSize);

    // Sanitize records before sending to client to prevent serialization errors
    const sanitizedRecords = pageData.map(row => {
      const record = {};
      headers.forEach((header, index) => {
        let value = row[index];
        // If a cell contains a Date object, format it to a string to avoid client-side errors.
        if (value instanceof Date) {
          value = Utilities.formatDate(value, DATE_FORMAT.TIMEZONE, DATE_FORMAT.DISPLAY);
        }
        record[header] = value;
      });
      return record;
    });

    const result = {
      records: sanitizedRecords,
      pagination: {
        currentPage: page,
        pageSize: pageSize,
        totalRecords: totalRecords,
        totalPages: totalPages,
      },
      headers: headers
    };

    return createResponse(true, result);
  } catch (e) {
    console.error(`Lỗi khi lấy danh sách bản ghi: ${e.toString()}`);
    return createResponse(false, null, `Lỗi hệ thống: ${e.message}`);
  }
}

/**
 * Tạo một bản ghi công phát sinh mới.
 * @param {object} recordData - Đối tượng chứa dữ liệu của bản ghi mới.
 * @returns {object} Phản hồi chuẩn.
 */
function createRecord(recordData) {
  try {
    console.log('createRecord called with:', recordData);
    console.log('Available fields in recordData:', Object.keys(recordData));
    
    // 1. Kiểm tra dữ liệu phía server
    const validation = validateRecord(recordData);
    console.log('Validation result:', validation);
    if (!validation.isValid) {
      return createResponse(false, null, validation.message);
    }

    const user = getCurrentUser();
    console.log('Current user:', user);
    
    const sheet = SS.getSheetByName(SHEET_NAMES.TONG_HOP);
    if (!sheet) {
      console.error('Sheet "Tổng hợp" not found');
      return createResponse(false, null, getMessage('ERROR', 'SHEET_NOT_FOUND'));
    }
    
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    console.log('Sheet headers:', headers);

    // 2. Sinh số phiếu và các thông tin khác
    const maXuongVietTat = getMaXuongVietTat(recordData.xuong);
    console.log('MaXuongVietTat for', recordData.xuong, ':', maXuongVietTat);
    if (!maXuongVietTat) {
        return createResponse(false, null, `Không tìm thấy mã viết tắt cho xưởng "${recordData.xuong}".`);
    }
    const soPhieu = generateNewSoPhieu(maXuongVietTat);
    console.log('Generated soPhieu:', soPhieu);

    // 3. Chuẩn bị dòng dữ liệu để ghi
    const newRow = headers.map(header => {
      switch (header) {
        case 'Số phiếu': return soPhieu;
        case 'ThoiDiemTao': return new Date();
        case 'NguoiTao': return user.email;
        case 'ThoiDiemSua': return '';
        case 'NguoiSua': return '';
        case 'TrangThai': return 'hoat_dong';
        case 'TrangThaiDuyet': return TRANG_THAI.CHO_DUYET;
        case 'GhiChuDuyet': return '';
        case 'NguoiDuyet': return '';
        case 'ThoiDiemDuyet': return '';
        case 'GhiChuHuy': return '';
        default: 
          // Mapping dữ liệu theo tên cột với fallback
          let value = recordData[header];
          
          // Nếu không tìm thấy, thử mapping với tên khác
          if (value === undefined) {
            const fieldMapping = {
              'Ngày': 'ngay',
              'Xưởng': 'xuong', 
              'Khâu/Chuyền': 'khauChuyen',
              'Code': 'code',
              'Mã đơn vị': 'maDonVi',
              'Loại công': 'loaiCong',
              'Số lao động': 'soLaoDong',
              'Công việc phát sinh': 'congViecPhatSinh',
              'Số công/LĐ': 'soCongLD',
              'Tổng công': 'tongCong',
              'Đơn giá': 'donGia',
              'Quỹ lương': 'quyLuong',
              'Xưởng bị khấu trừ': 'xuongBiKhauTru',
              'Khâu/Chuyền bị khấu trừ': 'khauChuyenBiKhauTru',
              'Mã đơn vị bị khấu trừ': 'maDonViBiKhauTru',
              'Phân bổ khách hàng': 'phanBoKhachHang',
              'Diễn giải': 'dienGiai',
              'Nhận định lãng phí': 'nhanDinhLangPhi',
              'Tính chất': 'tinhChat',
              'Ghi chú khác': 'ghiChuKhac',
              'Thông tin khấu trừ': 'thongTinKhauTru',
              'Khấu trừ': 'khauTru'
            };
            
            const mappedField = fieldMapping[header];
            if (mappedField) {
              value = recordData[mappedField];
            }
          }
          
          console.log(`Mapping ${header}: ${value} (from field: ${recordData[header] || 'mapped'})`);
          return value !== undefined ? value : '';
      }
    });
    console.log('New row to append:', newRow);

    // 4. Ghi vào sheet
    console.log('Appending row to sheet...');
    sheet.appendRow(newRow);
    console.log('Row appended successfully');

    // 5. Ghi log
    writeAuditLog(soPhieu, 'TẠO MỚI', user.email, null, recordData);
    console.log('Audit log written');

    return createResponse(true, { soPhieu: soPhieu });
  } catch (e) {
    console.error(`Lỗi khi tạo bản ghi: ${e.toString()}`);
    return createResponse(false, null, `Lỗi hệ thống khi tạo bản ghi: ${e.message}`);
  }
}

/**
 * Cập nhật một bản ghi hiện có.
 * @param {string} soPhieu - Số phiếu của bản ghi cần cập nhật.
 * @param {object} updatedData - Đối tượng chứa các trường cần cập nhật.
 * @returns {object} Phản hồi chuẩn.
 */
function updateRecord(soPhieu, updatedData) {
    try {
        const user = getCurrentUser();
        const sheet = SS.getSheetByName(SHEET_NAMES.TONG_HOP);
        const data = sheet.getDataRange().getValues();
        const headers = data.shift();

        const rowIndex = data.findIndex(row => row[COLUMNS.SO_PHIEU] === soPhieu && row[COLUMNS.TRANG_THAI_DUYET] !== TRANG_THAI.HUY);
        if (rowIndex === -1) {
            return createResponse(false, null, getMessage('ERROR', 'RECORD_NOT_FOUND'));
        }

        const oldRecord = headers.reduce((obj, header, index) => ({...obj, [header]: data[rowIndex][index]}), {});

        // Cập nhật các trường
        const newRecord = { ...oldRecord, ...updatedData };

        // Kiểm tra lại dữ liệu sau khi cập nhật
        const validation = validateRecord(newRecord);
        if (!validation.isValid) {
            return createResponse(false, null, validation.message);
        }

        const newRow = headers.map(header => {
            if (header === 'ThoiDiemSua') return new Date();
            if (header === 'NguoiSua') return user.email;
            return newRecord[header];
        });

        // Ghi đè dòng dữ liệu (rowIndex + 2 vì data đã shift() và index bắt đầu từ 1)
        sheet.getRange(rowIndex + 2, 1, 1, newRow.length).setValues([newRow]);

        writeAuditLog(soPhieu, 'CẬP NHẬT', user.email, oldRecord, newRecord);

        return createResponse(true, { soPhieu: soPhieu });
    } catch (e) {
        console.error(`Lỗi khi cập nhật phiếu "${soPhieu}": ${e.toString()}`);
        return createResponse(false, null, `Lỗi hệ thống khi cập nhật: ${e.message}`);
    }
}

/**
 * Lấy các dữ liệu danh mục cần thiết cho form nhập liệu.
 * @returns {object} Phản hồi chứa các danh mục.
 */
function getCatalogs() {
    try {
        const catalogs = {};
        
        // Lấy dữ liệu từng sheet với xử lý lỗi riêng
        const sheetNames = ['Catalog_Xuong', 'Catalog_KhauTheoXuong', 'Catalog_MaDonVi', 'Catalog_LoaiCong', 'Pricebook', 'Catalog_KhachHang'];
        const catalogKeys = ['xuong', 'khauTheoXuong', 'maDonVi', 'loaiCong', 'pricebook', 'khachHang'];
        
        for (let i = 0; i < sheetNames.length; i++) {
            const sheetName = sheetNames[i];
            const key = catalogKeys[i];
            const sheet = SS.getSheetByName(sheetName);
            
            if (sheet) {
                const data = sheet.getDataRange().getValues();
                catalogs[key] = data.length > 1 ? data.slice(1) : [];
            } else {
                console.warn(`Sheet "${sheetName}" không tồn tại. Tạo mảng rỗng.`);
                catalogs[key] = [];
            }
        }
        
        return createResponse(true, catalogs);
    } catch (e) {
        console.error(`Lỗi khi lấy danh mục: ${e.toString()}`);
        return createResponse(false, null, `Không thể tải dữ liệu danh mục. Vui lòng kiểm tra các sheet Catalog. Lỗi: ${e.message}`);
    }
}

/**
 * Lấy mã viết tắt của xưởng từ sheet Catalog_Xuong.
 * @param {string} tenXuong - Tên đầy đủ của xưởng.
 * @returns {string|null} Mã viết tắt hoặc null nếu không tìm thấy.
 */
function getMaXuongVietTat(tenXuong) {
    const xuongSheet = SS.getSheetByName('Catalog_Xuong');
    if (!xuongSheet) {
        console.error('Catalog_Xuong sheet not found');
        return null;
    }
    const data = xuongSheet.getDataRange().getValues();
    const row = data.find(r => r[0] === tenXuong);
    return row ? row[1] : null;
}

/**
 * Test function để kiểm tra kết nối sheet
 */
function testSheetConnection() {
    try {
        console.log('Testing sheet connection...');
        
        // Kiểm tra sheet "Tổng hợp"
        const tongHopSheet = SS.getSheetByName('Tổng hợp');
        if (!tongHopSheet) {
            return createResponse(false, null, 'Sheet "Tổng hợp" không tồn tại');
        }
        
        // Kiểm tra sheet "Catalog_Xuong"
        const xuongSheet = SS.getSheetByName('Catalog_Xuong');
        if (!xuongSheet) {
            return createResponse(false, null, 'Sheet "Catalog_Xuong" không tồn tại');
        }
        
        // Lấy headers của sheet "Tổng hợp"
        const headers = tongHopSheet.getRange(1, 1, 1, tongHopSheet.getLastColumn()).getValues()[0];
        console.log('Tổng hợp headers:', headers);
        
        // Lấy dữ liệu từ Catalog_Xuong
        const xuongData = xuongSheet.getDataRange().getValues();
        console.log('Catalog_Xuong data:', xuongData);
        
        return createResponse(true, {
            message: 'Kết nối sheet thành công',
            tongHopHeaders: headers,
            xuongData: xuongData
        });
        
    } catch (e) {
        console.error('Test sheet connection error:', e);
        return createResponse(false, null, `Lỗi kiểm tra sheet: ${e.message}`);
    }
}

/**
 * Test function để kiểm tra mapping dữ liệu
 */
function testDataMapping() {
    try {
        console.log('Testing data mapping...');
        
        // Dữ liệu test với tên field đúng
        const testData = {
            ngay: '01/01/2025',
            xuong: 'Nhựa - PU - Evaphun',
            khauChuyen: 'Evaphun',
            code: 'TEST001',
            maDonVi: 'MDV001',
            loaiCong: 'CT - Phát sinh sản xuất',
            soLaoDong: 1,
            congViecPhatSinh: 'Sửa chữa máy ép nhựa',
            soCongLD: 1,
            tongCong: 1,
            donGia: 235000,
            quyLuong: 235000,
            xuongBiKhauTru: 'Nhựa - PU - Evaphun',
            khauChuyenBiKhauTru: 'Evaphun',
            maDonViBiKhauTru: 'MDV001',
            phanBoKhachHang: 'Clarks',
            dienGiai: 'test',
            nhanDinhLangPhi: 'Có',
            tinhChat: 'Khách quan',
            ghiChuKhac: 'Ghi chú test',
            thongTinKhauTru: 'Thông tin khấu trừ test'
        };
        
        const sheet = SS.getSheetByName('Tổng hợp');
        if (!sheet) {
            return createResponse(false, null, 'Sheet "Tổng hợp" không tồn tại');
        }
        
        const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        console.log('Headers:', headers);
        
        // Test mapping
        const mappedData = headers.map(header => {
            const value = testData[header];
            console.log(`Header: ${header}, Value: ${value}`);
            return value !== undefined ? value : '';
        });
        
        return createResponse(true, {
            message: 'Test mapping thành công',
            headers: headers,
            testData: testData,
            mappedData: mappedData
        });
        
    } catch (e) {
        console.error('Test data mapping error:', e);
        return createResponse(false, null, `Lỗi test mapping: ${e.message}`);
    }
}

/**
 * Xuất dữ liệu ra Excel
 * @param {Array} records - Danh sách bản ghi cần xuất
 * @param {Array} headers - Danh sách header
 * @returns {object} Phản hồi chứa link download
 */
function exportToExcel(records, headers) {
    try {
        console.log('Exporting to Excel:', records.length, 'records');
        
        // Tạo file Excel mới
        const spreadsheet = SpreadsheetApp.create('Cong_Phat_Sinh_Export_' + new Date().getTime());
        const sheet = spreadsheet.getActiveSheet();
        
        // Thêm headers
        sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
        
        // Thêm dữ liệu
        const data = records.map(record => headers.map(header => record[header] || ''));
        if (data.length > 0) {
            sheet.getRange(2, 1, data.length, headers.length).setValues(data);
        }
        
        // Format header
        const headerRange = sheet.getRange(1, 1, 1, headers.length);
        headerRange.setBackground('#4285f4');
        headerRange.setFontColor('white');
        headerRange.setFontWeight('bold');
        
        // Auto-resize columns
        sheet.autoResizeColumns(1, headers.length);
        
        // Tạo link download
        const fileId = spreadsheet.getId();
        const downloadUrl = `https://docs.google.com/spreadsheets/d/${fileId}/export?format=xlsx`;
        
        return createResponse(true, { downloadUrl: downloadUrl, fileId: fileId });
        
    } catch (e) {
        console.error('Export Excel error:', e);
        return createResponse(false, null, `Lỗi xuất Excel: ${e.message}`);
    }
}

/**
 * Xuất dữ liệu ra Excel với cột được chọn
 * @param {Array} records - Danh sách bản ghi cần xuất
 * @param {Array} selectedColumns - Danh sách cột được chọn
 * @param {object} filters - Bộ lọc hiện tại
 * @param {string} searchTerm - Từ khóa tìm kiếm
 * @returns {object} Phản hồi chứa link download
 */
function exportToExcelWithColumns(records, selectedColumns, filters = {}, searchTerm = '') {
    try {
        console.log('Exporting to Excel with columns:', selectedColumns.length, 'columns');
        console.log('Records:', records.length);
        console.log('Selected columns:', selectedColumns);
        
        // Tạo file Excel mới
        const spreadsheet = SpreadsheetApp.create('Cong_Phat_Sinh_Export_' + new Date().getTime());
        const sheet = spreadsheet.getActiveSheet();
        
        // Thêm headers với cột được chọn
        sheet.getRange(1, 1, 1, selectedColumns.length).setValues([selectedColumns]);
        
        // Thêm dữ liệu với cột được chọn
        const data = records.map(record => selectedColumns.map(column => record[column] || ''));
        if (data.length > 0) {
            sheet.getRange(2, 1, data.length, selectedColumns.length).setValues(data);
        }
        
        // Format header
        const headerRange = sheet.getRange(1, 1, 1, selectedColumns.length);
        headerRange.setBackground('#0066cc');
        headerRange.setFontColor('white');
        headerRange.setFontWeight('bold');
        
        // Auto-resize columns
        sheet.autoResizeColumns(1, selectedColumns.length);
        
        // Thêm thông tin export
        const infoRow = sheet.getLastRow() + 2;
        sheet.getRange(infoRow, 1).setValue('Thông tin xuất file:');
        sheet.getRange(infoRow + 1, 1).setValue(`Số bản ghi: ${records.length}`);
        sheet.getRange(infoRow + 2, 1).setValue(`Số cột: ${selectedColumns.length}`);
        sheet.getRange(infoRow + 3, 1).setValue(`Thời gian: ${new Date().toLocaleString('vi-VN')}`);
        
        // Tạo link download
        const fileId = spreadsheet.getId();
        const downloadUrl = `https://docs.google.com/spreadsheets/d/${fileId}/export?format=xlsx`;
        
        return createResponse(true, { downloadUrl: downloadUrl, fileId: fileId });
        
    } catch (e) {
        console.error('Export Excel with columns error:', e);
        return createResponse(false, null, `Lỗi xuất Excel: ${e.message}`);
    }
}

/**
 * Duyệt hàng loạt các phiếu
 * @param {Array} soPhieuList - Danh sách số phiếu cần duyệt
 * @returns {object} Phản hồi chứa số lượng đã duyệt
 */
function bulkApproveRecords(soPhieuList) {
    try {
        console.log('Bulk approving records:', soPhieuList);
        
        const user = getCurrentUser();
        const sheet = SS.getSheetByName(TONG_HOP_SHEET_NAME);
        const data = sheet.getDataRange().getValues();
        const headers = data.shift();
        
        let approvedCount = 0;
        
        for (const soPhieu of soPhieuList) {
            const rowIndex = data.findIndex(row => row[0] === soPhieu && row[17] !== 'huy');
            if (rowIndex !== -1) {
                // Cập nhật trạng thái duyệt
                const newRow = [...data[rowIndex]];
                const trangThaiDuyetIndex = headers.indexOf('TrangThaiDuyet');
                const nguoiDuyetIndex = headers.indexOf('NguoiDuyet');
                const thoiDiemDuyetIndex = headers.indexOf('ThoiDiemDuyet');
                
                if (trangThaiDuyetIndex !== -1) newRow[trangThaiDuyetIndex] = 'da_duyet';
                if (nguoiDuyetIndex !== -1) newRow[nguoiDuyetIndex] = user.email;
                if (thoiDiemDuyetIndex !== -1) newRow[thoiDiemDuyetIndex] = new Date();
                
                // Ghi đè dòng dữ liệu
                sheet.getRange(rowIndex + 2, 1, 1, newRow.length).setValues([newRow]);
                
                // Ghi audit log
                writeAuditLog(soPhieu, 'DUYỆT HÀNG LOẠT', user.email, null, { trangThaiDuyet: 'da_duyet' });
                
                approvedCount++;
            }
        }
        
        return createResponse(true, { approvedCount: approvedCount });
        
    } catch (e) {
        console.error('Bulk approve error:', e);
        return createResponse(false, null, `Lỗi duyệt hàng loạt: ${e.message}`);
    }
}

/**
 * Từ chối hàng loạt các phiếu
 * @param {Array} soPhieuList - Danh sách số phiếu cần từ chối
 * @returns {object} Phản hồi chứa số lượng đã từ chối
 */
function bulkRejectRecords(soPhieuList) {
    try {
        console.log('Bulk rejecting records:', soPhieuList);
        
        const user = getCurrentUser();
        const sheet = SS.getSheetByName(TONG_HOP_SHEET_NAME);
        const data = sheet.getDataRange().getValues();
        const headers = data.shift();
        
        let rejectedCount = 0;
        
        for (const soPhieu of soPhieuList) {
            const rowIndex = data.findIndex(row => row[0] === soPhieu && row[17] !== 'huy');
            if (rowIndex !== -1) {
                // Cập nhật trạng thái từ chối
                const newRow = [...data[rowIndex]];
                const trangThaiDuyetIndex = headers.indexOf('TrangThaiDuyet');
                const nguoiDuyetIndex = headers.indexOf('NguoiDuyet');
                const thoiDiemDuyetIndex = headers.indexOf('ThoiDiemDuyet');
                
                if (trangThaiDuyetIndex !== -1) newRow[trangThaiDuyetIndex] = 'tu_choi';
                if (nguoiDuyetIndex !== -1) newRow[nguoiDuyetIndex] = user.email;
                if (thoiDiemDuyetIndex !== -1) newRow[thoiDiemDuyetIndex] = new Date();
                
                // Ghi đè dòng dữ liệu
                sheet.getRange(rowIndex + 2, 1, 1, newRow.length).setValues([newRow]);
                
                // Ghi audit log
                writeAuditLog(soPhieu, 'TỪ CHỐI HÀNG LOẠT', user.email, null, { trangThaiDuyet: 'tu_choi' });
                
                rejectedCount++;
            }
        }
        
        return createResponse(true, { rejectedCount: rejectedCount });
        
    } catch (e) {
        console.error('Bulk reject error:', e);
        return createResponse(false, null, `Lỗi từ chối hàng loạt: ${e.message}`);
    }
}