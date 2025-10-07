/**
 * @file Utils.gs
 * @description Chứa các hàm tiện ích dùng chung cho toàn bộ ứng dụng.
 * @requires 0_Config.gs - File cấu hình chứa các biến toàn cục
 */

/**
 * Ghi lại một hành động vào sheet 'AuditLog'.
 * @param {string} soPhieu - Số phiếu liên quan đến hành động.
 * @param {string} hanhDong - Mô tả hành động (ví dụ: 'TẠO MỚI', 'DUYỆT', 'HỦY').
 * @param {string} email - Email của người thực hiện.
 * @param {object} [truoc=null] - Trạng thái dữ liệu trước khi thay đổi (dạng JSON).
 * @param {object} [sau=null] - Trạng thái dữ liệu sau khi thay đổi (dạng JSON).
 */
function writeAuditLog(soPhieu, hanhDong, email, truoc = null, sau = null) {
  try {
    const logSheet = SS.getSheetByName(SHEET_NAMES.AUDIT_LOG);
    if (!logSheet) {
      console.error('Không tìm thấy sheet "AuditLog".');
      return;
    }
    const timestamp = new Date();
    const truocStr = truoc ? JSON.stringify(truoc) : '';
    const sauStr = sau ? JSON.stringify(sau) : '';

    logSheet.appendRow([timestamp, soPhieu, hanhDong, email, truocStr, sauStr]);
  } catch (e) {
    console.error(`Lỗi khi ghi AuditLog: ${e.toString()}`);
  }
}

/**
 * Sinh số phiếu mới theo định dạng [STT]/[mmyyyy]/[VietTat].
 * Số thứ tự (STT) sẽ được reset về 1 vào mỗi đầu tháng.
 * @param {string} maXuongVietTat - Mã viết tắt của xưởng.
 * @returns {string} Số phiếu mới.
 */
function generateNewSoPhieu(maXuongVietTat) {
  const tongHopSheet = SS.getSheetByName(SHEET_NAMES.TONG_HOP);
  if (!tongHopSheet) throw new Error(getMessage('ERROR', 'SHEET_NOT_FOUND'));

  const now = new Date();
  const month = ('0' + (now.getMonth() + 1)).slice(-2);
  const year = now.getFullYear();
  const period = `${month}${year}`;

  // Lấy tất cả số phiếu để tìm STT lớn nhất trong tháng hiện tại
  const soPhieuColumn = tongHopSheet.getRange('A2:A').getValues().flat().filter(String);
  let maxStt = 0;

  soPhieuColumn.forEach(sp => {
    const parts = sp.split(SO_PHIEU_CONFIG.SEPARATOR);
    if (parts.length === 3 && parts[1] === `${month}${year}`) {
      const stt = parseInt(parts[0], 10);
      if (!isNaN(stt) && stt > maxStt) {
        maxStt = stt;
      }
    }
  });

  const newStt = maxStt + 1;
  return `${String(newStt).padStart(SO_PHIEU_CONFIG.STT_PADDING, '0')}${SO_PHIEU_CONFIG.SEPARATOR}${month}${year}${SO_PHIEU_CONFIG.SEPARATOR}${maXuongVietTat}`;
}

/**
 * Chuyển đổi chuỗi ngày tháng từ dd/MM/yyyy hoặc YYYY-MM-DD sang đối tượng Date.
 * @param {string} dateString - Chuỗi ngày tháng (ví dụ: '28/09/2023' hoặc '2023-09-28').
 * @returns {Date|null} Đối tượng Date hoặc null nếu định dạng không hợp lệ.
 */
function parseDate(dateString) {
  if (!dateString || typeof dateString !== 'string') return null;
  
  // Hỗ trợ cả dd/MM/yyyy và YYYY-MM-DD format
  if (dateString.includes('/')) {
    // Parse dd/MM/yyyy format
    const parts = dateString.split('/');
    if (parts.length !== 3) return null;
    // parts[1] - 1 vì tháng trong JavaScript bắt đầu từ 0
    const date = new Date(parts[2], parts[1] - 1, parts[0]);
    return isNaN(date.getTime()) ? null : date;
  } else if (dateString.includes('-')) {
    // Parse YYYY-MM-DD format (from HTML5 date input)
    const parts = dateString.split('-');
    if (parts.length !== 3) return null;
    const date = new Date(parts[0], parts[1] - 1, parts[2]);
    return isNaN(date.getTime()) ? null : date;
  }
  
  return null;
}

/**
 * Làm tròn một số đến số chữ số thập phân cho trước.
 * @param {number} num - Số cần làm tròn.
 * @param {number} [decimals=2] - Số chữ số thập phân.
 * @returns {number} Số sau khi đã làm tròn.
 */
function roundNumber(num, decimals = NUMBER_FORMAT.DECIMAL_PLACES) {
    if (isNaN(num)) return 0;
    const factor = Math.pow(10, decimals);
    return Math.round(num * factor) / factor;
}

/**
 * Trả về một đối tượng phản hồi chuẩn cho client.
 * @param {boolean} ok - Trạng thái thành công.
 * @param {*} [data=null] - Dữ liệu trả về nếu thành công.
 * @param {string} [error=null] - Thông báo lỗi nếu thất bại.
 * @returns {object} Đối tượng phản hồi.
 */
function createResponse(ok, data = null, error = null) {
  return { ok, data, error };
}