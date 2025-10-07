/**
 * @file Admin.gs
 * @description Chứa các hàm quản trị cho vai trò admin.
 * @requires 0_Config.gs - File cấu hình chứa các biến toàn cục
 */

/**
 * Lấy toàn bộ dữ liệu từ một sheet danh mục.
 * @param {string} sheetName - Tên của sheet danh mục cần lấy dữ liệu.
 * @returns {object} Phản hồi chứa dữ liệu của sheet.
 */
function getCatalogData(sheetName) {
    try {
        const user = getCurrentUser();
        if (user.role !== USER_ROLES.ADMIN) {
            return createResponse(false, null, getMessage('ERROR', 'NO_PERMISSION'));
        }

        if (!ALLOWED_CATALOG_SHEETS.includes(sheetName)) {
            return createResponse(false, null, getMessage('ERROR', 'INVALID_DATA'));
        }

        const sheet = SS.getSheetByName(sheetName);
        if (!sheet) {
            return createResponse(false, null, `Không tìm thấy sheet "${sheetName}".`);
        }

        const data = sheet.getDataRange().getValues();
        return createResponse(true, data);

    } catch (e) {
        console.error(`Lỗi khi lấy dữ liệu danh mục "${sheetName}": ${e.toString()}`);
        return createResponse(false, null, `Lỗi hệ thống: ${e.message}`);
    }
}

/**
 * Cập nhật toàn bộ dữ liệu của một sheet danh mục.
 * Dữ liệu cũ sẽ bị xóa hoàn toàn và thay thế bằng dữ liệu mới.
 * @param {string} sheetName - Tên sheet danh mục cần cập nhật.
 * @param {Array<Array<string>>} data - Mảng 2 chiều chứa dữ liệu mới.
 * @returns {object} Phản hồi về kết quả cập nhật.
 */
function updateCatalogData(sheetName, data) {
    try {
        const user = getCurrentUser();
        if (user.role !== 'admin') {
            return createResponse(false, null, 'Bạn không có quyền thực hiện chức năng này.');
        }

        // Kiểm tra dữ liệu đầu vào
        if (!data || !Array.isArray(data) || data.length === 0) {
            return createResponse(false, null, 'Dữ liệu không hợp lệ.');
        }

        const sheet = SS.getSheetByName(sheetName);
        if (!sheet) {
            return createResponse(false, null, `Không tìm thấy sheet "${sheetName}".`);
        }

        // Ghi log hành động
        writeAuditLog(sheetName, 'CẬP NHẬT DANH MỤC', user.email);

        // Xóa dữ liệu cũ và ghi dữ liệu mới
        sheet.clearContents();
        sheet.getRange(1, 1, data.length, data[0].length).setValues(data);

        return createResponse(true, { message: `Đã cập nhật thành công danh mục "${sheetName}".` });

    } catch (e) {
        console.error(`Lỗi khi cập nhật danh mục "${sheetName}": ${e.toString()}`);
        return createResponse(false, null, `Lỗi hệ thống: ${e.message}`);
    }
}

/**
 * Hủy một phiếu công phát sinh.
 * Hành động này không xóa dòng mà chỉ cập nhật trạng thái thành 'huy'.
 * @param {string} soPhieu - Số phiếu cần hủy.
 * @param {string} reason - Lý do hủy phiếu.
 * @returns {object} Phản hồi về kết quả.
 */
function cancelRecord(soPhieu, reason) {
    try {
        const user = getCurrentUser();
        if (user.role !== 'admin') {
            return createResponse(false, null, 'Bạn không có quyền hủy phiếu.');
        }

        if (!soPhieu || !reason) {
            return createResponse(false, null, 'Số phiếu và lý do hủy là bắt buộc.');
        }

        const sheet = SS.getSheetByName('Tổng hợp');
        const data = sheet.getDataRange().getValues();
        const headers = data[0];
        const soPhieuColIndex = headers.indexOf('Số phiếu');
        const trangThaiColIndex = headers.indexOf('TrangThai');
        const ghiChuHuyColIndex = headers.indexOf('GhiChuHuy'); // Giả sử có cột này

        if (soPhieuColIndex === -1 || trangThaiColIndex === -1) {
            return createResponse(false, null, 'Sheet "Tổng hợp" thiếu cột "Số phiếu" hoặc "TrangThai".');
        }

        const rowIndex = data.findIndex(row => row[soPhieuColIndex] === soPhieu);

        if (rowIndex === -1) {
            return createResponse(false, null, `Không tìm thấy phiếu "${soPhieu}".`);
        }

        const oldStatus = data[rowIndex][trangThaiColIndex];
        if (oldStatus === 'huy') {
            return createResponse(false, null, `Phiếu "${soPhieu}" đã bị hủy trước đó.`);
        }

        // Cập nhật trạng thái và ghi chú
        sheet.getRange(rowIndex + 1, trangThaiColIndex + 1).setValue('huy');
        if (ghiChuHuyColIndex !== -1) {
            sheet.getRange(rowIndex + 1, ghiChuHuyColIndex + 1).setValue(reason);
        }

        // Ghi log
        writeAuditLog(soPhieu, 'HỦY PHIẾU', user.email, { trangThai: oldStatus }, { trangThai: 'huy', lyDo: reason });

        return createResponse(true, { message: `Đã hủy thành công phiếu "${soPhieu}".` });

    } catch (e) {
        console.error(`Lỗi khi hủy phiếu "${soPhieu}": ${e.toString()}`);
        return createResponse(false, null, `Lỗi hệ thống: ${e.message}`);
    }
}