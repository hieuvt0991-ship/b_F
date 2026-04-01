// Moved to NotUse: birthday.gs
// Original content retained for reference
function generateBirthdayThisWeek() {
  try {
    const ss = getSpreadsheet();
    const nonPT = ss.getSheetByName(SHEET_NAMES.STUDENTS_NONPT);
    const pt = ss.getSheetByName(SHEET_NAMES.STUDENTS_PT);
    let out = ss.getSheetByName(SHEET_NAMES.BIRTHDAY_THIS_WEEK);
    if (!out) out = ss.insertSheet(SHEET_NAMES.BIRTHDAY_THIS_WEEK);
    const headers = ['STT', 'Mã HV', 'Họ tên', 'SĐT', 'Hình thức tập','Ngày sinh', 'Sinh nhật năm nay', 'Thứ', 'Ngày tặng (Thứ 4)', 'Trạng thái', 'Ghi chú'];
    out.clearContents();
    out.getRange(1, 1, 1, headers.length).setValues([headers]);
    return { status: 'success' };
  } catch (error) {
    return { status: 'error', message: error.message };
  }
}

function createWeeklyBirthdayTrigger() {
  return setupBirthdayWeeklySchedule();
}

function createDailyBirthdayTrigger2230() {
  return setupBirthdayDaily2230Schedule();
}

function setupBirthdayFeature() {
  const gen = generateBirthdayThisWeek();
  const trig = createWeeklyBirthdayTrigger();
  return { generate: gen, trigger: trig };
}
