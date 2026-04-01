function ensureRevenueSheet() {
  const spreadsheet = getSpreadsheet();
  let sheet = spreadsheet.getSheetByName(SHEET_NAMES.REVENUE);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(SHEET_NAMES.REVENUE);
    const headers = ['STT', 'Thời gian', 'Nhóm', 'Loại', 'Mô tả/Sản phẩm', 'Số lượng', 'Đơn giá', 'Thành tiền', 'Hình thức thanh toán', 'Trạng thái thanh toán', 'Người thực hiện', 'Ghi chú'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function invalidateDailyRevenueCache() {
  try {
    CacheService.getScriptCache().remove('daily_revenue_report');
  } catch (e) {}
}

function appendRevenueTransaction(data) {
  const sheet = ensureRevenueSheet();
  const now = data && data.time ? data.time : new Date();
  const qty = parseInt(String((data && data.quantity) || 1).replace(/[^0-9]/g, '')) || 1;
  const unitPrice = parseInt(String((data && data.unitPrice) || (data && data.price) || 0).replace(/[^0-9]/g, '')) || 0;
  const amount = parseInt(String((data && data.amount) || (qty * unitPrice)).replace(/[^0-9]/g, '')) || 0;
  const status = (data && data.paymentStatus) || 'Đã thanh toán';
  let method = (data && data.paymentMethod) || '';
  if (status === 'Chưa thanh toán') method = '';
  else if (!method) method = 'Tiền mặt';
  const cashPaid = parseInt(String((data && data.cashPaid) || 0).replace(/[^0-9]/g, '')) || 0;
  const transferPaid = parseInt(String((data && data.transferPaid) || 0).replace(/[^0-9]/g, '')) || 0;
  const paid = cashPaid + transferPaid;
  let notes = (data && data.notes) ? String(data.notes) : '';
  const parts = [];
  if (cashPaid > 0) parts.push(`TM: ${cashPaid.toLocaleString('vi-VN')}đ`);
  if (transferPaid > 0) parts.push(`CK: ${transferPaid.toLocaleString('vi-VN')}đ`);
  if (parts.length > 0) {
    notes = notes ? `${notes} | ${parts.join('; ')}` : parts.join('; ');
  }
  if (amount > 0) {
    const debt = amount - paid;
    if (status === 'Chưa thanh toán') {
      notes = notes ? `${notes} | Còn nợ: ${amount.toLocaleString('vi-VN')}đ` : `Còn nợ: ${amount.toLocaleString('vi-VN')}đ`;
    } else if (paid > 0 && debt !== 0) {
      if (debt > 0) notes = notes ? `${notes} | Còn nợ: ${debt.toLocaleString('vi-VN')}đ` : `Còn nợ: ${debt.toLocaleString('vi-VN')}đ`;
      else notes = notes ? `${notes} | Dư: ${Math.abs(debt).toLocaleString('vi-VN')}đ` : `Dư: ${Math.abs(debt).toLocaleString('vi-VN')}đ`;
    }
  }

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const rowMap = {
    'STT': sheet.getLastRow(),
    'Thời gian': formatDateTime(now),
    'Nhóm': (data && data.group) || 'Dịch vụ',
    'Loại': (data && data.type) || '',
    'Mô tả/Sản phẩm': (data && data.description) || '',
    'Số lượng': qty,
    'Đơn giá': unitPrice,
    'Thành tiền': amount,
    'Hình thức thanh toán': method,
    'Trạng thái thanh toán': status,
    'Người thực hiện': (data && data.staff) || 'Lễ tân',
    'Ghi chú': notes
  };

  sheet.appendRow(createRowFromMap(headers, rowMap));
  invalidateDailyRevenueCache();
  return { status: 'success', amount: amount };
}

function recordOtherRevenue(data) {
  try {
    return appendRevenueTransaction({
      group: (data && data.group) || 'Dịch vụ',
      type: (data && data.type) || '',
      description: (data && data.description) || '',
      quantity: (data && data.quantity) || 1,
      unitPrice: (data && data.price) || 0,
      paymentMethod: (data && data.paymentMethod) || '',
      paymentStatus: (data && data.paymentStatus) || 'Đã thanh toán',
      cashPaid: (data && data.cashPaid) || 0,
      transferPaid: (data && data.transferPaid) || 0,
      staff: (data && data.staff) || 'Lễ tân',
      notes: (data && data.notes) || ''
    });
  } catch (error) {
    logError('Lỗi recordOtherRevenue: ' + error.message);
    throw error;
  }
}

function updateRevenuePayment(data) {
  try {
    const stt = parseInt(String((data && data.stt) || '').replace(/[^0-9]/g, ''), 10);
    if (!stt) return { status: 'error', message: 'STT không hợp lệ' };

    const sheet = ensureRevenueSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: 'error', message: 'Chưa có dữ liệu' };
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const headerTrim = headers.map(h => String(h || '').trim());
    const sttIdx = headerTrim.indexOf('STT');
    const statusIdx = headerTrim.indexOf('Trạng thái thanh toán');
    const methodIdx = headerTrim.indexOf('Hình thức thanh toán');
    const staffIdx = headerTrim.indexOf('Người thực hiện');
    const notesIdx = headerTrim.indexOf('Ghi chú');
    const amountIdx = headerTrim.indexOf('Thành tiền');
    if (sttIdx === -1) return { status: 'error', message: 'Thiếu cột STT' };

    const take = Math.min(5000, lastRow - 1);
    const startRow = Math.max(2, lastRow - take + 1);
    const sttCol = sttIdx + 1;
    const sttVals = sheet.getRange(startRow, sttCol, take, 1).getValues();
    let targetRow = -1;
    for (let i = 0; i < sttVals.length; i++) {
      const v = parseInt(String(sttVals[i][0] || '').replace(/[^0-9]/g, ''), 10);
      if (v === stt) { targetRow = startRow + i; break; }
    }
    if (targetRow === -1) return { status: 'error', message: `Không tìm thấy STT ${stt}` };

    const paymentStatus = (data && data.paymentStatus) ? String(data.paymentStatus) : '';
    let paymentMethod = (data && data.paymentMethod) ? String(data.paymentMethod) : '';
    if (paymentStatus === 'Chưa thanh toán') paymentMethod = '';
    else if (paymentStatus && !paymentMethod) paymentMethod = 'Tiền mặt';

    const cashPaid = parseInt(String((data && data.cashPaid) || 0).replace(/[^0-9]/g, '')) || 0;
    const transferPaid = parseInt(String((data && data.transferPaid) || 0).replace(/[^0-9]/g, '')) || 0;
    const paid = cashPaid + transferPaid;

    let amount = 0;
    if (amountIdx !== -1) {
      amount = parseInt(String(sheet.getRange(targetRow, amountIdx + 1).getValue() || '0').replace(/[^0-9]/g, '')) || 0;
    }

    let notes = '';
    if (notesIdx !== -1) notes = String(sheet.getRange(targetRow, notesIdx + 1).getValue() || '');
    const extra = [];
    if (data && data.notes) extra.push(String(data.notes));
    if (cashPaid > 0) extra.push(`TM: ${cashPaid.toLocaleString('vi-VN')}đ`);
    if (transferPaid > 0) extra.push(`CK: ${transferPaid.toLocaleString('vi-VN')}đ`);
    if (amount > 0) {
      if (paymentStatus === 'Chưa thanh toán') extra.push(`Còn nợ: ${amount.toLocaleString('vi-VN')}đ`);
      else if (paid > 0) {
        const debt = amount - paid;
        if (debt > 0) extra.push(`Còn nợ: ${debt.toLocaleString('vi-VN')}đ`);
        else if (debt < 0) extra.push(`Dư: ${Math.abs(debt).toLocaleString('vi-VN')}đ`);
      }
    }
    if (extra.length > 0) {
      notes = notes ? `${notes} | ${extra.join('; ')}` : extra.join('; ');
    }

    if (statusIdx !== -1 && paymentStatus) sheet.getRange(targetRow, statusIdx + 1).setValue(paymentStatus);
    if (methodIdx !== -1) sheet.getRange(targetRow, methodIdx + 1).setValue(paymentMethod);
    if (staffIdx !== -1 && data && data.staff) sheet.getRange(targetRow, staffIdx + 1).setValue(data.staff);
    if (notesIdx !== -1) sheet.getRange(targetRow, notesIdx + 1).setValue(notes);

    invalidateDailyRevenueCache();
    return { status: 'success' };
  } catch (error) {
    logError('Lỗi updateRevenuePayment: ' + error.message);
    return { status: 'error', message: error.message };
  }
}

/**
 * Lấy báo cáo doanh thu trong ngày
 */
function getDailyRevenueReport() {
  try {
    const cache = CacheService.getScriptCache();
    const cached = cache.get('daily_revenue_report');
    if (cached) return JSON.parse(cached);

    const spreadsheet = getSpreadsheet();
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    
    let total = 0;
    const report = {
      registrations: 0,
      renewals: 0,
      other: 0,
      details: []
    };
    const revenueSheet = spreadsheet.getSheetByName(SHEET_NAMES.REVENUE);
    if (revenueSheet) {
      const lastRow = revenueSheet.getLastRow();
      const lastCol = revenueSheet.getLastColumn();
      if (lastRow > 1 && lastCol > 0) {
        const take = Math.min(1000, lastRow - 1);
        const startRow = lastRow - take + 1;
        const data = revenueSheet.getRange(startRow, 1, take, lastCol).getValues();
        const headers = revenueSheet.getRange(1, 1, 1, lastCol).getValues()[0];
        const headerTrim = headers.map(h => String(h || '').trim());
        const sttIdx = headerTrim.indexOf('STT');
        const timeIdx = headerTrim.indexOf('Thời gian');
        const groupIdx = headerTrim.indexOf('Nhóm');
        const typeIdx = headerTrim.indexOf('Loại');
        const descIdx = headerTrim.indexOf('Mô tả/Sản phẩm');
        const qtyIdx = headerTrim.indexOf('Số lượng');
        const unitIdx = headerTrim.indexOf('Đơn giá');
        const amountIdx = headerTrim.indexOf('Thành tiền');
        const methodIdx = headerTrim.indexOf('Hình thức thanh toán');
        const statusIdx = headerTrim.indexOf('Trạng thái thanh toán');

        const details = [];
        let collecting = false;
        for (let i = data.length - 1; i >= 0; i--) {
          const row = data[i];
          const rowTime = parseDateTime(row[timeIdx !== -1 ? timeIdx : 1]);
          if (!rowTime) continue;
          const rowOnly = new Date(rowTime.getFullYear(), rowTime.getMonth(), rowTime.getDate());
          if (sameDay(rowTime, today)) {
            collecting = true;
            const amount = parseInt(String(row[amountIdx !== -1 ? amountIdx : 7] || '0').replace(/[^0-9]/g, '')) || 0;
            const group = String(groupIdx !== -1 ? row[groupIdx] : '').trim();
            total += amount;
            if (group.includes('Đăng ký')) report.registrations += amount;
            else if (group.includes('Gia hạn')) report.renewals += amount;
            else report.other += amount;

            details.push({
              stt: sttIdx !== -1 ? row[sttIdx] : '',
              time: row[timeIdx !== -1 ? timeIdx : 1],
              group: group,
              type: typeIdx !== -1 ? row[typeIdx] : '',
              description: descIdx !== -1 ? row[descIdx] : '',
              quantity: qtyIdx !== -1 ? row[qtyIdx] : '',
              unitPrice: unitIdx !== -1 ? row[unitIdx] : '',
              amount: amount,
              paymentMethod: methodIdx !== -1 ? row[methodIdx] : '',
              paymentStatus: statusIdx !== -1 ? row[statusIdx] : ''
            });
            if (details.length >= 100) break;
            continue;
          }
          if (collecting && rowOnly < today) break;
        }
        report.details = details.slice(0, 50);
      }
    }

    const result = {
      status: 'success',
      date: formatDate(today),
      total: total,
      breakdown: report
    };
    cache.put('daily_revenue_report', JSON.stringify(result), 15);
    return result;
  } catch (error) {
    logError('Lỗi getDailyRevenueReport: ' + error.message);
    throw error;
  }
}

function parseDateTime(str) {
  if (str instanceof Date) return str;
  if (!str) return null;
  // Giả định định dạng dd/MM/yyyy HH:mm:ss
  const [datePart, timePart] = str.split(' ');
  const [d, m, y] = datePart.split('/').map(Number);
  if (timePart) {
    const [h, min, s] = timePart.split(':').map(Number);
    return new Date(y, m - 1, d, h, min, s);
  }
  return new Date(y, m - 1, d);
}
