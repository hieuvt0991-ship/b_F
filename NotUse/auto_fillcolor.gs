// Script tự động cập nhật màu sắc hàng ngày
// Tạo trigger để chạy hàm updateAllRowColors() vào cuối mỗi ngày

/**
 * Hàm tạo trigger tự động cập nhật màu sắc hàng ngày
 * Chạy vào lúc 23:30 mỗi ngày để cập nhật màu sắc cho ngày hôm sau
 */
function createDailyColorUpdateTrigger() {
  return setupColorUpdateSchedule();
}

/**
 * Hàm xóa trigger tự động cập nhật màu sắc
 */
function deleteDailyColorUpdateTrigger() {
  return deleteTriggersByHandler('updateAllRowColors');
}

/**
 * Hàm kiểm tra trạng thái trigger hiện tại
 */
function checkColorUpdateTriggerStatus() {
  const res = getTriggersByHandler('updateAllRowColors');
  if (res.status === 'error') return { success: false, error: res.message };
  return {
    hasActiveTrigger: res.triggerCount > 0,
    triggerCount: res.triggerCount,
    triggers: res.triggers,
    message: res.triggerCount > 0 ? `Có ${res.triggerCount} trigger đang hoạt động` : 'Không có trigger tự động cập nhật màu sắc'
  };
}

/**
 * Hàm test chạy thử cập nhật màu sắc
 */
function testColorUpdate() {
  try {
    console.log('=== TEST CẬP NHẬT MÀU SẮC ===');
    console.log('Bắt đầu cập nhật màu sắc...');
    
    const startTime = new Date();
    updateAllRowColors();
    const endTime = new Date();
    
    const duration = endTime - startTime;
    console.log(`Hoàn thành cập nhật màu sắc trong ${duration}ms`);
    
    return {
      success: true,
      message: 'Test cập nhật màu sắc thành công',
      duration: duration,
      timestamp: Utilities.formatDate(endTime, 'GMT+7', 'dd/MM/yyyy HH:mm:ss')
    };
    
  } catch (error) {
    console.error('Lỗi test cập nhật màu:', error.message);
    return {
      success: false,
      error: error.message
    };
  }
}

/**
 * Hàm thiết lập hoàn chỉnh trigger tự động
 * Bao gồm tạo trigger và test chạy thử
 */
function setupAutoColorUpdate() {
  const createResult = createDailyColorUpdateTrigger();
  if (createResult.status === 'error') return createResult;
  const testResult = testColorUpdate();
  if (!testResult.success) return testResult;
  const finalStatus = checkColorUpdateTriggerStatus();
  return { success: true, message: 'Thiết lập tự động cập nhật màu sắc hoàn tất', trigger: createResult, test: testResult, status: finalStatus };
}
