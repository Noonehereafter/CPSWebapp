/**
 * @file WebApp.gs
 * @description Điểm vào chính của Web App, xử lý yêu cầu GET và định tuyến.
 * @requires 0_Config.gs - File cấu hình chứa các biến toàn cục (load đầu tiên)
 */

/**
 * Hàm chính được thực thi khi người dùng truy cập vào URL của Web App.
 * @param {GoogleAppsScript.Events.DoGet} e - Đối tượng sự kiện doGet.
 * @returns {HtmlOutput} Giao diện người dùng của ứng dụng.
 */
function doGet(e) {
  const user = getCurrentUser();

  // Kiểm tra quyền truy cập của người dùng
  if (!user.isAllowed) {
    const template = HtmlService.createTemplateFromFile('Unauthorized');
    template.email = user.email;
    return template.evaluate()
      .setTitle('Không có quyền truy cập')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
  }

  // Nếu người dùng hợp lệ, hiển thị trang chính
  const htmlTemplate = HtmlService.createTemplateFromFile('Index');
  htmlTemplate.user = user; // Truyền thông tin người dùng vào template

  return htmlTemplate.evaluate()
    .setTitle('Công phát sinh - Cụm nhà máy Biên Hòa')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * Bao gồm nội dung của một tệp HTML khác vào trong template chính.
 * Hữu ích để tách biệt CSS và JavaScript.
 * @param {string} filename - Tên của tệp cần bao gồm (ví dụ: 'Styles.css').
 * @returns {string} Nội dung của tệp.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Lấy thông tin người dùng hiện tại và kiểm tra quyền truy cập.
 * @returns {object} Đối tượng chứa thông tin người dùng { email, role, isAllowed }.
 */
function getCurrentUser() {
  const email = Session.getActiveUser().getEmail();
  const emailsSheet = SS.getSheetByName(SHEET_NAMES.EMAILS);
  if (!emailsSheet) {
    // Nếu không có sheet Emails, mặc định cho phép truy cập với vai trò admin
    // Điều này hữu ích cho lần thiết lập đầu tiên
    return { email: email, role: USER_ROLES.ADMIN, isAllowed: true };
  }

  const data = emailsSheet.getDataRange().getValues();
  // Bỏ qua dòng tiêu đề
  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString().trim().toLowerCase() === email.toLowerCase()) {
      return {
        email: email,
        role: data[i][1].toString().trim().toLowerCase(),
        isAllowed: true,
      };
    }
  }

  return { email: email, role: USER_ROLES.NONE, isAllowed: false };
}