function normalizePhoneNumber(phone) {
  return normalizePhone10(phone);
}

function determineTrainingType(trainingType, packageCode) {
  if (trainingType) {
    var t = trainingType.toString().toLowerCase().trim();
    if (t.includes('nonpt') || t === 'nonpt') return 'Gym_NonPT';
    if (t.includes('pt') || t.startsWith('pt')) return 'Gym_PT';
  }
  if (packageCode) {
    var c = packageCode.toString().toLowerCase().trim();
    if (c.startsWith('pt') || c.includes('pt')) return 'Gym_PT';
    if (c.includes('vip') || c.includes('gym')) return 'Gym_NonPT';
  }
  return 'Gym_NonPT';
}

function getMonthCardPrice(segment) {
  return segment === 'chungCu' ? 200000 : 250000;
}

function logInfo(msg) {
  try { Logger.log(msg); } catch (e) {}
}

function logError(err) {
  try { Logger.log(err); } catch (e) {}
}

function issueMonthCard(ss, studentId, fullName, sessions, startDate, segment, discountPercent, paymentStatus, notes, referrer, regLabelOverride) {
  var sheet = ss.getSheetByName('TheThang') || ss.insertSheet('TheThang');
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1,1,1,14).setValues([[
      'STT','Mã HV','Họ tên','Gói đăng ký','Số buổi ĐK','Số buổi còn lại','Ngày bắt đầu','Ngày kết thúc','Trạng thái','Ngày gia hạn gần nhất','Ngày check-in gần nhất','Giá tiền','Thanh toán','Ghi chú'
    ]]);
  }
  var start = parseDate(startDate) || new Date();
  start.setHours(0,0,0,0);
  var end = new Date(start); end.setDate(end.getDate()+30-1);
  var base = getMonthCardPrice(segment);
  var finalPrice = Math.max(0, base - Math.round(base * (Number(discountPercent||0)/100)));
  sheet.appendRow([
    '', studentId, fullName, 'TheThang:' + sessions, sessions, sessions,
    formatDate(start), formatDate(end), 'Đang tập', formatDate(new Date()), '', finalPrice, (paymentStatus||'Đã thanh toán'),
    (notes||'') + `; đối tượng: ${segment==='chungCu'?'Chung cư':'Ngoài chung cư'}; Giảm: 0 + ${Number(discountPercent||0)}%`
  ]);
  var lr = sheet.getLastRow(); sheet.getRange(lr,1).setValue(lr-1);
  var thHeaders = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(function(h){return String(h).trim();});
  var thPriceCol = thHeaders.indexOf('Giá tiền') + 1;
  if (thPriceCol > 0) { try { sheet.getRange(lr, thPriceCol).setNumberFormat('#,##0'); } catch(e){} }
  var history = ss.getSheetByName('LichSuDangKy');
  var cnt = computeMonthCardRenewalCount(studentId);
  var regLabel = regLabelOverride ? regLabelOverride : (lr>2 ? `Phát hành thẻ lần ${cnt + 1}` : `Phát hành thẻ lần 1`);
  var rec = [
    '', formatDateTime(new Date()), studentId, fullName,
    'Tập có HLV', 'TheThang:' + sessions, '', sessions, finalPrice,
    formatDate(start), formatDate(end), regLabel, '', (notes||''), (referrer||''), ''
  ];
  history.appendRow(rec);
  var lr2 = history.getLastRow(); history.getRange(lr2,1).setValue(lr2-1);
  var hsHeaders = history.getRange(1,1,1,history.getLastColumn()).getValues()[0].map(function(h){return String(h).trim();});
  var hsPriceCol = hsHeaders.indexOf('Giá') + 1;
  if (hsPriceCol > 0) { try { history.getRange(lr2, hsPriceCol).setNumberFormat('#,##0'); } catch(e){} }
  return { price: finalPrice, endDate: end, sessions: sessions };
}

function generatePTGroupId(packageCode) {
  var s = String(packageCode || '').toUpperCase();
  if (!s.includes('PT2:1') && !s.includes('PT3:1')) return '';
  
  var d = new Date();
  var dd = ('0' + d.getDate()).slice(-2);
  var mm = ('0' + (d.getMonth()+1)).slice(-2);
  var yyyy = d.getFullYear();
  var dateStr = dd + mm + yyyy;
  var rand = Math.random().toString(36).slice(2,6).toUpperCase();
  return s + '_' + dateStr + '_' + rand;
}

/**
 * Lấy index của các cột dựa trên header của sheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet 
 * @returns {Object} Object mapping tên cột -> index (0-based)
 */
function getColumnIndexes(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const idx = {};
  headers.forEach((header, i) => {
    if (header) {
      idx[header.toString().trim()] = i;
    }
  });
  return idx;
}

/**
 * Tạo mảng dữ liệu cho một dòng dựa trên mapping header
 * @param {string[]} headers Mảng các header của sheet
 * @param {Object} dataMap Object mapping tên cột -> giá trị
 * @returns {any[]} Mảng dữ liệu cho dòng mới
 */
function createRowFromMap(headers, dataMap) {
  const row = new Array(headers.length).fill('');
  headers.forEach((header, i) => {
    const trimmedHeader = header.toString().trim();
    if (dataMap.hasOwnProperty(trimmedHeader)) {
      row[i] = dataMap[trimmedHeader];
    }
  });
  return row;
}
