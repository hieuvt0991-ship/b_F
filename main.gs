function doGet(e) {
  var template = HtmlService.createTemplateFromFile('Index');
  
  // Trả về HTML Output đơn giản nhất để Google tự quản lý quyền
  return template
    .evaluate()
    .setTitle('Hệ thống quản lý ALY GYM CENTER')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

// ✅ Thêm menu thủ công trong giao diện Google Sheets
function onOpen() {
  // Tạo menu trong giao diện Google Sheets
  SpreadsheetApp.getUi()
    .createMenu("🎨 Cập nhật màu học viên")
    .addItem("Cập nhật tất cả", "updateAllRowColors")
    .addToUi();
  // Menu sinh nhật tuần
  SpreadsheetApp.getUi()
    .createMenu("🎂 Sinh nhật tuần")
    .addItem("Cập nhật danh sách sinh nhật tuần", "generateBirthdayThisWeek")
    .addItem("Thiết lập trigger Thứ 2", "createWeeklyBirthdayTrigger")
    .addItem("Thiết lập trigger hằng ngày 22:30", "createDailyBirthdayTrigger2230")
    .addToUi();
  
  setupAllDefaultSchedules();
  
  // Thông tin gói chờ kích hoạt giờ được lưu trực tiếp trong LichSuDangKy
}
