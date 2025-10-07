/**
 * @file Validate.gs
 * @description Chứa các hàm kiểm tra dữ liệu phía máy chủ.
 * @requires 0_Config.gs - File cấu hình chứa các biến toàn cục
 */

/**
 * Kiểm tra toàn bộ đối tượng dữ liệu công phát sinh trước khi lưu.
 * @param {object} data - Đối tượng dữ liệu cần kiểm tra.
 * @returns {{isValid: boolean, message: string}} Đối tượng chứa kết quả kiểm tra.
 */
function validateRecord(data) {
  const settings = getSettings(); // Lấy cài đặt để biết cột nào là bắt buộc

  // Sử dụng VALIDATION_RULES từ Config.gs và merge với settings
  const validationRules = {
    'ngay': { 
      required: VALIDATION_RULES.NGAY.REQUIRED, 
      type: 'date', 
      label: FIELD_LABELS.NGAY 
    },
    'xuong': { 
      required: VALIDATION_RULES.XUONG.REQUIRED, 
      type: 'string', 
      label: FIELD_LABELS.XUONG 
    },
    'khauChuyen': { 
      required: VALIDATION_RULES.KHAU_CHUYEN.REQUIRED, 
      type: 'string', 
      label: FIELD_LABELS.KHAU_CHUYEN 
    },
    'loaiCong': { 
      required: VALIDATION_RULES.LOAI_CONG.REQUIRED, 
      type: 'string', 
      label: FIELD_LABELS.LOAI_CONG 
    },
    'soLaoDong': { 
      required: VALIDATION_RULES.SO_LAO_DONG.REQUIRED, 
      type: 'number', 
      min: VALIDATION_RULES.SO_LAO_DONG.MIN, 
      label: FIELD_LABELS.SO_LAO_DONG 
    },
    'soCongLD': { 
      required: VALIDATION_RULES.SO_CONG_LD.REQUIRED, 
      type: 'number', 
      min: VALIDATION_RULES.SO_CONG_LD.MIN, 
      label: FIELD_LABELS.SO_CONG_LD 
    },
    'congViecPhatSinh': { 
      required: VALIDATION_RULES.CONG_VIEC_PHAT_SINH.REQUIRED, 
      type: 'string', 
      minLength: VALIDATION_RULES.CONG_VIEC_PHAT_SINH.MIN_LENGTH,
      label: FIELD_LABELS.CONG_VIEC_PHAT_SINH 
    },
    'phanBoKhachHang': { 
      required: VALIDATION_RULES.PHAN_BO_KHACH_HANG.REQUIRED || settings.requirePhanBoKhachHang, 
      type: 'string', 
      label: FIELD_LABELS.PHAN_BO_KHACH_HANG 
    },
    'dienGiai': { 
      required: settings.requireDienGiai, 
      type: 'string', 
      label: FIELD_LABELS.DIEN_GIAI 
    }
  };

  for (const field in validationRules) {
    const rule = validationRules[field];
    const value = data[field];
    const label = rule.label;

    // 1. Kiểm tra trường bắt buộc
    if (rule.required && (value === null || value === undefined || value === '')) {
      return { isValid: false, message: `Trường "${label}" là bắt buộc.` };
    }

    // Bỏ qua kiểm tra type nếu không bắt buộc và không có giá trị
    if (!rule.required && (value === null || value === undefined || value === '')) {
        continue;
    }

    // 2. Kiểm tra kiểu dữ liệu
    switch (rule.type) {
      case 'string':
        if (typeof value !== 'string' || value.trim() === '') {
           if(rule.required) return { isValid: false, message: `Trường "${label}" phải là một chuỗi ký tự hợp lệ.` };
        }
        // Kiểm tra minLength nếu có
        if (rule.minLength && typeof value === 'string' && value.trim().length < rule.minLength) {
          return { isValid: false, message: `Trường "${label}" phải có ít nhất ${rule.minLength} ký tự.` };
        }
        break;
      case 'number':
        if (typeof value !== 'number' || isNaN(value)) {
          return { isValid: false, message: `Trường "${label}" phải là một số.` };
        }
        if (rule.min !== undefined && value < rule.min) {
            return { isValid: false, message: `Trường "${label}" không được nhỏ hơn ${rule.min}.` };
        }
        break;
      case 'date':
        if (!parseDate(value)) {
          return { isValid: false, message: `Trường "${label}" phải có định dạng ${DATE_FORMAT.DISPLAY} hoặc ${DATE_FORMAT.INPUT}.` };
        }
        break;
    }
  }

  return { isValid: true, message: 'Dữ liệu hợp lệ.' };
}


/**
 * Lấy các cài đặt từ sheet 'Settings'.
 * @returns {object} Đối tượng chứa các cài đặt.
 */
function getSettings() {
    const defaults = {
        requireDienGiai: true,
        requirePhanBoKhachHang: false,
        // Thêm các cài đặt mặc định khác ở đây
    };
    try {
        const settingsSheet = SS.getSheetByName(SHEET_NAMES.SETTINGS);
        if (!settingsSheet) return defaults;

        const data = settingsSheet.getDataRange().getValues();
        const settings = data.slice(1).reduce((acc, row) => {
            if (row[0]) {
                // Chuyển đổi 'TRUE'/'FALSE' thành boolean
                if (row[1].toString().toUpperCase() === 'TRUE') {
                    acc[row[0]] = true;
                } else if (row[1].toString().toUpperCase() === 'FALSE') {
                    acc[row[0]] = false;
                } else {
                    acc[row[0]] = row[1];
                }
            }
            return acc;
        }, {});

        return { ...defaults, ...settings };
    } catch (e) {
        console.error(`Lỗi khi đọc Settings: ${e.toString()}`);
        return defaults; // Trả về mặc định nếu có lỗi
    }
}