/**
 * @file Approval.gs
 * @description Chứa các hàm xử lý quy trình duyệt công phát sinh.
 * @requires 0_Config.gs - File cấu hình chứa các biến toàn cục
 */

/**
 * Lấy danh sách các phiếu đang chờ duyệt.
 * Superuser và admin có thể xem tất cả, user chỉ xem phiếu họ tạo.
 * @returns {object} Phản hồi chứa danh sách các phiếu chờ duyệt.
 */
function getPendingRecords() {
    try {
        const user = getCurrentUser();
        const sheet = SS.getSheetByName(SHEET_NAMES.TONG_HOP);
        if (!sheet) return createResponse(false, null, getMessage('ERROR', 'SHEET_NOT_FOUND'));

        const data = sheet.getDataRange().getValues();
        const headers = data.shift();

        let pendingRecords = data.filter(row => {
            const trangThaiDuyet = row[headers.indexOf('TrangThaiDuyet')];
            // Lọc các phiếu đang ở trạng thái 'cho_duyet'
            return trangThaiDuyet === TRANG_THAI.CHO_DUYET;
        });

        // Superuser và admin thấy tất cả các phiếu chờ duyệt
        // User thường chỉ thấy phiếu của mình (nếu có quy trình user tự gửi)
        // Hiện tại theo yêu cầu, chỉ superuser và admin duyệt, nên không cần lọc theo user
        if (user.role !== USER_ROLES.ADMIN && user.role !== 'superuser') {
            return createResponse(true, { records: [], headers: headers }); // User thường không có gì để duyệt
        }

        const result = {
            records: pendingRecords.map(row => headers.reduce((obj, header, index) => ({ ...obj, [header]: row[index] }), {})),
            headers: headers
        };

        return createResponse(true, result);
    } catch (e) {
        console.error(`Lỗi khi lấy danh sách chờ duyệt: ${e.toString()}`);
        return createResponse(false, null, `Lỗi hệ thống: ${e.message}`);
    }
}

/**
 * Duyệt hoặc từ chối một hoặc nhiều phiếu.
 * @param {string[]} soPhieuList - Mảng các số phiếu cần xử lý.
 * @param {string} action - Hành động ('approve' hoặc 'reject').
 * @param {string} [notes=''] - Ghi chú cho hành động.
 * @returns {object} Phản hồi về kết quả xử lý.
 */
function processApproval(soPhieuList, action, notes = '') {
    try {
        const user = getCurrentUser();
        if (user.role !== 'admin' && user.role !== 'superuser') {
            return createResponse(false, null, 'Bạn không có quyền thực hiện hành động này.');
        }

        if (!['approve', 'reject'].includes(action)) {
            return createResponse(false, null, 'Hành động không hợp lệ.');
        }

        const sheet = SS.getSheetByName('Tổng hợp');
        const data = sheet.getDataRange().getValues();
        const headers = data[0];
        const soPhieuColIndex = headers.indexOf('Số phiếu');
        const trangThaiDuyetColIndex = headers.indexOf('TrangThaiDuyet');
        const ghiChuDuyetColIndex = headers.indexOf('GhiChuDuyet');
        const nguoiDuyetColIndex = headers.indexOf('NguoiDuyet');
        const thoiDiemDuyetColIndex = headers.indexOf('ThoiDiemDuyet');

        if ([soPhieuColIndex, trangThaiDuyetColIndex, ghiChuDuyetColIndex, nguoiDuyetColIndex, thoiDiemDuyetColIndex].includes(-1)) {
            return createResponse(false, null, 'Cấu trúc sheet "Tổng hợp" không đúng, thiếu các cột duyệt.');
        }

        const newStatus = (action === 'approve') ? 'da_duyet' : 'tu_choi';
        let processedCount = 0;
        const rangeToUpdate = [];

        // Duyệt qua các phiếu cần xử lý
        soPhieuList.forEach(soPhieu => {
            const rowIndex = data.findIndex(row => row[soPhieuColIndex] === soPhieu);
            if (rowIndex > 0) { // rowIndex > 0 để bỏ qua header
                const row = data[rowIndex];
                const oldStatus = row[trangThaiDuyetColIndex];

                // Chỉ xử lý các phiếu đang chờ duyệt
                if (oldStatus === 'cho_duyet') {
                    row[trangThaiDuyetColIndex] = newStatus;
                    row[ghiChuDuyetColIndex] = notes;
                    row[nguoiDuyetColIndex] = user.email;
                    row[thoiDiemDuyetColIndex] = new Date();

                    // Cập nhật lại dòng trong `data` để các lần lặp sau thấy được sự thay đổi
                    data[rowIndex] = row;

                    // Lấy range của dòng để cập nhật sau
                    const range = sheet.getRange(rowIndex + 1, 1, 1, headers.length);
                    range.setValues([row]); // Cập nhật ngay lập tức để đảm bảo tính nhất quán

                    const logAction = (action === 'approve') ? 'DUYỆT' : 'TỪ CHỐI';
                    writeAuditLog(soPhieu, logAction, user.email, { trangThaiDuyet: oldStatus }, { trangThaiDuyet: newStatus, ghiChu: notes });
                    processedCount++;
                }
            }
        });

        if (processedCount === 0) {
            return createResponse(false, null, 'Không có phiếu nào hợp lệ để xử lý.');
        }

        return createResponse(true, { message: `Đã xử lý thành công ${processedCount} / ${soPhieuList.length} phiếu.` });

    } catch (e) {
        console.error(`Lỗi trong quá trình duyệt: ${e.toString()}`);
        return createResponse(false, null, `Lỗi hệ thống khi xử lý duyệt: ${e.message}`);
    }
}