// ✅ Centralized Configuration File
// This file contains all configuration constants and settings for the GYM management system

// Spreadsheet Configuration
// Unified Spreadsheet ID used across all modules
const SPREADSHEET_ID = '12xJwJPyrL9JzqWFBBc7DaLmFRgK2QHtMtJ4JzB11i6I';
const TIMEZONE = 'GMT+7';

// Sheet Names
const SHEET_NAMES = {
  STUDENTS_NONPT: 'HV_Gym_NonPT',
  STUDENTS_PT: 'HV_Gym_PT',
  PACKAGES: 'DS_Goi',
  PT_LIST: 'DanhSach_PT',
  CHECKIN_HISTORY: 'LichSuDiemDanh',
  REGISTRATION_HISTORY: 'LichSuDangKy',
  REVENUE: 'DoanhThu',
  PROMOTION: 'Khuyenmai',
  BIRTHDAY_THIS_WEEK: 'Sinh_nhat_Tuan_nay',
  MONTH_CARD: 'TheThang'
};

// Student ID Patterns
const STUDENT_ID_PATTERNS = {
  NONPT: /^AG\d{3}$/i,
  PT: /^APT\d{3}$/i
};

// Color Configuration for Status
const STATUS_COLORS = {
  EXPIRED: { background: '#f44336', text: '#ffffff' },
  WARNING: { background: '#fff176', text: '#000000' },
  NORMAL: { background: '#ffffff', text: '#000000' }
};

// Package Configuration
const PACKAGE_CONFIG = {
  MAX_CARRYOVER_PERCENT: 0.3,
  DEFAULT_DURATION_DAYS: 35,
  WARNING_SESSIONS: 3,
  WARNING_DAYS: 7
};

// Thẻ tháng: cấu hình mặc định
const MONTH_CARD = {
  PRICE: 200000,
  SESSIONS: 26,
  DURATION_DAYS: 30
};

// Utility Functions
function getSpreadsheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// ✅ Utility functions for date formatting
function formatDate(date) {
  if (!date) return '';
  return Utilities.formatDate(new Date(date), Session.getScriptTimeZone(), "dd/MM/yyyy");
}

function formatDateTime(date) {
  if (!date) return '';
  return Utilities.formatDate(new Date(date), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm:ss");
}

function parseDate(str) {
  // Nếu đã là đối tượng Date hợp lệ, trả về trực tiếp
  if (str instanceof Date && !isNaN(str.getTime())) return str;
  
  // Nếu không phải string hoặc rỗng, trả về null
  if (!str || typeof str !== 'string') return null;
  
  // Loại bỏ khoảng trắng
  str = str.trim();
  if (str === '') return null;

  // Kiểm tra các định dạng ngày tháng
  const isoMatch = str.match(/^\d{4}-\d{2}-\d{2}$/);
  const slashMatch = str.match(/^\d{2}\/\d{2}\/\d{4}$/);
  const shortSlashMatch = str.match(/^\d{1,2}\/\d{1,2}\/\d{4}$/);

  if (isoMatch) {
    const date = new Date(str);
    return isNaN(date.getTime()) ? null : date;
  } else if (slashMatch || shortSlashMatch) {
    const [d, m, y] = str.split("/").map(Number);
    const date = new Date(y, m - 1, d);
    return isNaN(date.getTime()) ? null : date;
  }
  
  // Thử parse trực tiếp
  try {
    const date = new Date(str);
    return isNaN(date.getTime()) ? null : date;
  } catch (e) {
    return null;
  }
}

// ✅ Tính số lần gia hạn/phát hành thẻ tháng trong LichSuDangKy của một học viên
function computeMonthCardRenewalCount(studentId) {
  try {
    const ss = getSpreadsheet();
    const history = ss.getSheetByName(SHEET_NAMES.REGISTRATION_HISTORY);
    if (!history) return 0;
    const data = history.getDataRange().getValues();
    const headers = data[0];
    const idx = headers.reduce((a, h, i) => (a[h] = i, a), {});
    const idCol = idx['Mã HV'] ?? 2;
    const regCol = idx['Đăng ký'] ?? 11;
    let count = 0;
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const id = String(row[idCol] || '').toUpperCase().trim();
      const reg = String(row[regCol] || '').toLowerCase();
      if (id === String(studentId).toUpperCase().trim() && reg.includes('thẻ')) {
        count++;
      }
    }
    return count;
  } catch (e) {
    return 0;
  }
}

// ✅ Chuẩn hóa số điện thoại về dạng 0xxxxxxxxx (10 số)
function normalizePhone10(phone) {
  if (phone === null || phone === undefined) return '';
  let s = String(phone).trim();
  // Chỉ giữ chữ số
  s = s.replace(/\D/g, '');
  // Xử lý tiền tố 84/+84
  if (s.startsWith('84')) {
    s = '0' + s.slice(2);
  }
  // Ưu tiên 10 số cuối cùng để loại bỏ tiền tố dài
  if (s.length >= 10) {
    s = s.slice(-10);
  }
  // Nếu còn 9 số (mất số 0 đầu do lưu dạng number), thêm 0
  if (s.length === 9) {
    s = '0' + s;
  }
  return s;
}

// ✅ Định dạng một cột theo tên header
// sheet: Google Sheet cần định dạng
// headerName: tên cột trong hàng header
// numberFormat: định dạng số, ví dụ '#,##0' hoặc '@' (text)
// startRow: bắt đầu áp dụng (mặc định 2, bỏ qua header)
function formatColumnByHeader(sheet, headerName, numberFormat, startRow) {
  if (!sheet || !headerName || !numberFormat) return;
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var colIndex = headers.indexOf(headerName);
  if (colIndex === -1) return;
  var last = sheet.getLastRow();
  var fromRow = startRow || 2;
  if (last >= fromRow) {
    sheet.getRange(fromRow, colIndex + 1, last - (fromRow - 1), 1).setNumberFormat(numberFormat);
  }
}    
function updateAllRowColors() {
  const ss = getSpreadsheet();
    const sheets = [ss.getSheetByName('HV_Gym_NonPT'), ss.getSheetByName('HV_Gym_PT'), ss.getSheetByName('TheThang')];
  const today = new Date();
  today.setHours(0, 0, 0, 0); // Đặt về đầu ngày để tính chính xác

  sheets.forEach(sheet => {
    if (!sheet) return; // Bỏ qua nếu sheet không tồn tại
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return; // Không có dữ liệu

    const headers = data[0];
    const col = name => headers.indexOf(name) + 1;

    const remainCol = col('Số buổi còn lại');
    const endDateCol = col('Ngày kết thúc');
    const statusCol = col('Trạng thái');

    for (let row = 2; row <= data.length; row++) {
      const remain = parseInt(data[row-1][remainCol-1]) || 0;
      const endDateStr = data[row-1][endDateCol-1];
      const currentStatus = data[row-1][statusCol-1];

      // Xử lý ngày kết thúc: Chỉ split nếu là chuỗi, nếu không thì bỏ qua
      let daysLeft = Infinity;
      let endDate = null;
      if (typeof endDateStr === 'string' && endDateStr.trim()) {
        const [d, m, y] = endDateStr.split('/').map(Number);
        endDate = new Date(y, m - 1, d);
        if (!isNaN(endDate.getTime())) {
          daysLeft = Math.ceil((endDate - today) / (86400000)); // Số ngày còn lại
        }
      } else if (typeof endDateStr === 'object' && endDateStr instanceof Date && !isNaN(endDateStr.getTime())) {
        // Xử lý nếu endDateStr là đối tượng Date
        endDate = endDateStr;
        daysLeft = Math.ceil((endDate - today) / (86400000));
      }

      const isEvenRow = (row % 2 === 0);
      let bgColor = isEvenRow ? '#ffffff' : '#f6f8f9'; // Màu xen kẽ cho normal
      let fontColor = '#000000';
      let newStatus = currentStatus; // Giữ nguyên trạng thái hiện tại

      // Xác định trạng thái và màu sắc đồng bộ
      if (remain === 0) {
        bgColor = '#ffdddd'; // Expired - đỏ nhạt
        fontColor = '#000000';
        newStatus = 'Hết gói ĐK';
      } else if (daysLeft < 0) {
        bgColor = '#ffdddd'; // Expired - đỏ nhạt
        fontColor = '#000000';
        newStatus = 'Hết hạn';
      } else if (daysLeft === 0) {
        bgColor = '#ffffcc'; // Warning - vàng nhạt
        fontColor = '#000000';
        newStatus = 'Ngày cuối gói';
      } else if (remain <= 3 || daysLeft <= 7) {
        bgColor = '#ffffcc'; // Warning - vàng nhạt
        fontColor = '#000000';
        // Giữ nguyên trạng thái hiện tại nếu không phải trường hợp đặc biệt
        if (currentStatus === 'Hết hạn' || currentStatus === 'Hết gói ĐK' || currentStatus === 'Ngày cuối gói') {
          // Giữ nguyên trạng thái đặc biệt
        } else {
          newStatus = 'Đang tập';
        }
      } else {
        // Trường hợp bình thường
        if (currentStatus === 'Hết hạn' || currentStatus === 'Hết gói ĐK' || currentStatus === 'Ngày cuối gói') {
          newStatus = 'Đang tập'; // Reset về trạng thái bình thường
        }
      }

      // Cập nhật trạng thái nếu có thay đổi
      if (statusCol > 0 && newStatus !== currentStatus) {
        sheet.getRange(row, statusCol).setValue(newStatus);
      }

      // Áp dụng màu cho toàn bộ hàng
      sheet.getRange(row, 1, 1, sheet.getLastColumn())
        .setBackground(bgColor)
        .setFontColor(fontColor);
    }
  });
  SpreadsheetApp.getUi().alert('Cập nhật màu sắc và trạng thái hoàn tất!');
}



/**
 * Tính ngày kết thúc theo "Ngày sử dụng" của gói (tự tập hoặc có HLV).
 * - Ngày kết thúc = Ngày bắt đầu + Số ngày sử dụng (bao gồm cả chủ nhật).
 * - Không loại trừ chủ nhật trong tính toán.
 *
 * DS_Goi_NonPT, DS_Goi_PT:
 *   Cột D = Mã gói (index 3), Cột H = Ngày sử dụng (index 7)
 */
function tinhNgayKetThucTuGoi(maGoi, ngayBatDau) {
  if (!maGoi || !ngayBatDau) return null;
  if (!(ngayBatDau instanceof Date) || isNaN(ngayBatDau.getTime())) return null;

  const ss = getSpreadsheet();
  let soNgaySuDung = null;
  const parseNumber = v => {
    if (typeof v === 'number') return v;
    const s = String(v || '').trim();
    if (!s) return null;
    const n = parseInt(s.replace(/[^0-9]/g, ''), 10);
    return isNaN(n) ? null : n;
  };
  const target = String(maGoi).trim();
  const cache = CacheService.getScriptCache();
  const cacheKey = 'pkg_days_map_v1';
  let map = null;
  try {
    const cached = cache.get(cacheKey);
    if (cached) map = JSON.parse(cached);
  } catch (e) {}

  if (map && Object.prototype.hasOwnProperty.call(map, target)) {
    soNgaySuDung = parseNumber(map[target]);
  } else {
    const sh = ss.getSheetByName(SHEET_NAMES.PACKAGES);
    if (!sh) return null;
    const values = sh.getDataRange().getValues();
    if (!values || values.length <= 1) return null;
    const headers = values[0].map(h => String(h || '').trim());
    const idx = headers.reduce((a, h, i) => (a[h] = i, a), {});
    const codeIdx = idx['Mã gói'];
    const daysIdx = idx['Ngày sử dụng'];
    const monthsIdx = idx['Số tháng'];
    if (codeIdx === undefined) return null;
    const newMap = {};
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const code = String(row[codeIdx] ?? '').trim();
      if (!code) continue;
      const d = (daysIdx !== undefined) ? parseNumber(row[daysIdx]) : null;
      const m = (monthsIdx !== undefined) ? parseNumber(row[monthsIdx]) : null;
      newMap[code] = d != null ? d : (m != null ? (m * 30) : null);
      if (code === target) {
        soNgaySuDung = newMap[code];
      }
    }
    try { cache.put(cacheKey, JSON.stringify(newMap), 21600); } catch (e) {}
  }
  if (!soNgaySuDung || isNaN(soNgaySuDung)) return null;

  // Chuẩn hóa ngày bắt đầu
  const d = new Date(ngayBatDau);
  d.setHours(0, 0, 0, 0);

  // Tính ngày kết thúc = ngày bắt đầu + số ngày sử dụng
  // Trừ 1 vì ngày bắt đầu được tính là ngày đầu tiên
  d.setDate(d.getDate() + soNgaySuDung - 1);

  return d;
}

function normalizePhoneColumn(sheetOrName, headerName = 'SĐT', startRow = 2) {
    const ss = getSpreadsheet();
    const sheet = typeof sheetOrName === 'string' ? ss.getSheetByName(sheetOrName) : sheetOrName;
    if (!sheet) throw new Error('Không tìm thấy sheet để chuẩn hóa SĐT. Hãy truyền đúng tên sheet hoặc đối tượng Sheet.');

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
    const colIndex = headers.indexOf(headerName);
    if (colIndex === -1) return;
    const lastRow = sheet.getLastRow();
    if (lastRow < startRow) return;

    const range = sheet.getRange(startRow, colIndex + 1, lastRow - startRow + 1, 1);
    const values = range.getValues();
    const normalized = values.map(r => [normalizePhone10(r[0])]);
    range.setValues(normalized);
    range.setNumberFormat('@');
}

function normalizeAllStudentPhones() {
  const ss = getSpreadsheet();
  ['HV_Gym_PT', 'HV_Gym_NonPT'].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) normalizePhoneColumn(name, 'SĐT', 2);
  });
}

function compensateClosureDays(closureStartDateStr, closureDays) {
  const startDate = parseDate(closureStartDateStr);
  if (!startDate) throw new Error('Ngày bắt đầu không hợp lệ');
  const days = Number(closureDays);
  if (!days || days <= 0) throw new Error('Số ngày bù phải > 0');
  startDate.setHours(0, 0, 0, 0);
  const ss = getSpreadsheet();
  const sheetNames = [SHEET_NAMES.STUDENTS_NONPT, SHEET_NAMES.STUDENTS_PT];
  const result = {};
  sheetNames.forEach(name => {
    const sheet = ss.getSheetByName(name);
    if (!sheet) { result[name] = 0; return; }
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) { result[name] = 0; return; }
    const headers = data[0].map(h => String(h).trim());
    const idx = headers.reduce((a, h, i) => (a[h] = i, a), {});
    const endCol = idx['Ngày kết thúc'];
    const remainCol = idx['Số buổi còn lại'];
    const statusCol = idx['Trạng thái'];
    if (endCol === undefined) { result[name] = 0; return; }
    let count = 0;
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const end = parseDate(row[endCol]);
      if (!end) continue;
      const endOnly = new Date(end.getFullYear(), end.getMonth(), end.getDate());
      const remain = remainCol !== undefined ? parseInt(row[remainCol] || 0) : 0;
      const status = statusCol !== undefined ? String(row[statusCol] || '').trim() : '';
      const active = status === 'Đang tập' || status === 'Đang sử dụng' || remain > 0;
      if (!active) continue;
      if (endOnly < startDate) continue;
      const newEnd = new Date(end);
      newEnd.setDate(newEnd.getDate() + days);
      sheet.getRange(i + 1, endCol + 1).setValue(newEnd);
      count++;
    }
    result[name] = count;
  });
  return { updated: result, startDate: formatDate(startDate), days: days };
}

function showClosureCompensationPrompt() {
  const ui = SpreadsheetApp.getUi();
  const r1 = ui.prompt('Nhập ngày bắt đầu nghỉ (dd/MM/yyyy)', ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  const startStr = String(r1.getResponseText() || '').trim();
  const r2 = ui.prompt('Nhập số ngày cần bù', ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  const daysStr = String(r2.getResponseText() || '').trim();
  try {
    const res = compensateClosureDays(startStr, daysStr);
    const msg = 'Đã bù ' + res.days + ' ngày từ ' + res.startDate + '\n' +
                SHEET_NAMES.STUDENTS_NONPT + ': ' + (res.updated[SHEET_NAMES.STUDENTS_NONPT] || 0) + ' học viên\n' +
                SHEET_NAMES.STUDENTS_PT + ': ' + (res.updated[SHEET_NAMES.STUDENTS_PT] || 0) + ' học viên';
    ui.alert(msg);
  } catch (e) {
    ui.alert(String(e && e.message ? e.message : e));
  }
}
