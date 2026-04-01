// Uses centralized getSpreadsheet() from config.gs

function normalize(str) {
  return String(str || '').trim().toLowerCase().replace(/\s+/g, ' ');
}

function sameDay(d1, d2) {
  return d1 && d2 && d1.getDate() === d2.getDate() &&
         d1.getMonth() === d2.getMonth() &&
         d1.getFullYear() === d2.getFullYear();
}

function updateColor(sheet, row, remain, endDate = null) {
  const now = new Date();
  let daysLeft = null;
  
  if (endDate && !isNaN(endDate)) {
    const endDateOnly = new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate());
    const nowDateOnly = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    daysLeft = Math.ceil((endDateOnly - nowDateOnly) / (1000 * 60 * 60 * 24));
  }
  
  let bgColor = '#ffffff'; // Màu trắng mặc định
  let fontColor = '#000000'; // Màu chữ đen mặc định
  
  // Áp dụng logic màu theo yêu cầu
  if (remain === 0 || (daysLeft !== null && daysLeft < 0)) {
    // Màu đỏ nhạt cho hết gói hoặc hết hạn
    bgColor = '#ffdddd';
  } else if (remain <= 3 || (daysLeft !== null && daysLeft <= 7)) {
    // Màu vàng nhạt cho cảnh báo (≤3 buổi hoặc ≤7 ngày)
    bgColor = '#ffffcc';
  }
  
  sheet.getRange(row, 1, 1, sheet.getLastColumn()).setBackground(bgColor).setFontColor(fontColor);
}

function submitCheckIn(searchCriteria) {
  try {
    // Dùng DocumentLock để tránh xung đột với các tác vụ nền dùng ScriptLock
    //const lock = LockService.getDocumentLock();
    const lock = LockService.getScriptLock();
    // Thử khóa tối đa 8 giây; nếu hệ thống đang bận sẽ báo để thử lại
    const locked = lock.tryLock(8000);
    if (!locked) {
      return '⏳ Hệ thống đang xử lý tác vụ tự động. Vui lòng thử lại sau vài giây.';
    }
    const spreadsheet = getSpreadsheet();
    const allSheets = {
      NonPT: spreadsheet.getSheetByName('HV_Gym_NonPT'),
      PT: spreadsheet.getSheetByName('HV_Gym_PT'),
      OutOfHours: spreadsheet.getSheetByName(SHEET_NAMES.MONTH_CARD)
    };
    const logSheet = spreadsheet.getSheetByName('LichSuDiemDanh');
    const now = new Date();

    let studentData, sheet, rowIndex;

    const inputMaHV = (searchCriteria.studentId || '').toLowerCase().trim();
    const inputPhone = (searchCriteria.phone || '').replace(/\D/g, '').slice(-9);
    const inputName = (searchCriteria.fullName || '').toLowerCase().trim();
    const trainingType = searchCriteria.trainingType;
    let payPerSession = !!searchCriteria.payPerSession;
    let singlePrice = Number(searchCriteria.singlePrice || 0);

    const isValidMaHV = /^ag\d+$/i.test(inputMaHV) || /^apt\d+$/i.test(inputMaHV);

    // Bổ sung logic kiểm tra chặt chẽ điều kiện TrainingType vs MaHV
    if (inputMaHV && isValidMaHV) {
      const isAG = /^ag\d+$/i.test(inputMaHV);
      const isAPT = /^apt\d+$/i.test(inputMaHV);

      if (isAG && trainingType !== 'NonPT') {
        return "⚠️ Mã AG (Non-PT) không hợp lệ với hình thức tập đã chọn. Vui lòng chọn 'Tự tập (NonPT)'.";
      }

      if (isAPT && trainingType === 'NonPT') {
        return "⚠️ Mã APT (PT) không hợp lệ với hình thức 'Tự tập (NonPT)'. Vui lòng chọn 'Tập có HLV (PT)' hoặc 'Tự tập ngoài giờ'.";
      }

      if (trainingType === 'OutOfHours' && !isAPT) {
        return "⚠️ Hình thức 'Tự tập ngoài giờ' chỉ áp dụng cho mã APTxxx.";
      }
    }

    if (trainingType === 'OutOfHours') {
      sheet = allSheets.OutOfHours;
    } else if (isValidMaHV) {
      sheet = /^ag\d+$/i.test(inputMaHV) ? allSheets.NonPT : allSheets.PT;
    } else {
      if (trainingType && allSheets[trainingType]) {
        sheet = allSheets[trainingType];
      } else {
        throw new Error("❌ Không xác định được sheet. Hãy chọn hình thức tập.");
      }
    }
    const lastCol = sheet.getLastColumn();
    const lastRow = sheet.getLastRow();
    const header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const headerTrim = header.map(h => String(h || '').trim());
    const rows = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, lastCol).getValues() : [];
    const cIndex = name => headerTrim.indexOf(name);
    const hvIdx = cIndex('Mã HV');
    const phoneIdx = cIndex('SĐT');
    const nameIdx = cIndex('Họ tên');
    if (rows.length > 0) {
      if (inputMaHV) {
        const target = inputMaHV.toUpperCase();
        if (hvIdx >= 0 && lastRow > 1) {
          const hvRange = sheet.getRange(2, hvIdx + 1, lastRow - 1, 1);
          const found = hvRange.createTextFinder(target).matchCase(false).matchEntireCell(true).findNext();
          if (found) {
            rowIndex = found.getRow();
            studentData = sheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];
          }
        }
        if (!studentData) {
          const idx = rows.findIndex(r => String(r[hvIdx] || '').toUpperCase() === target);
          if (idx !== -1) {
            rowIndex = 2 + idx;
            studentData = rows[idx];
          }
        }
      }
      if (!studentData && inputPhone && phoneIdx >= 0) {
        const targetPhone = inputPhone;
        if (lastRow > 1) {
          const phoneRange = sheet.getRange(2, phoneIdx + 1, lastRow - 1, 1);
          const foundPhone = phoneRange.createTextFinder(targetPhone).matchCase(false).findNext();
          if (foundPhone) {
            rowIndex = foundPhone.getRow();
            studentData = sheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];
          }
        }
        if (!studentData) {
          const idx = rows.findIndex(r => String(r[phoneIdx] || '').replace(/\D/g, '').slice(-9) === targetPhone);
          if (idx !== -1) {
            rowIndex = 2 + idx;
            studentData = rows[idx];
          }
        }
      }
      if (!studentData && inputName && nameIdx >= 0) {
        const targetName = inputName;
        if (lastRow > 1) {
          const nameRange = sheet.getRange(2, nameIdx + 1, lastRow - 1, 1);
          const foundName = nameRange.createTextFinder(targetName).matchCase(false).findNext();
          if (foundName) {
            rowIndex = foundName.getRow();
            studentData = sheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];
          }
        }
        if (!studentData) {
          const idx = rows.findIndex(r => String(r[nameIdx] || '').toLowerCase().includes(targetName));
          if (idx !== -1) {
            rowIndex = 2 + idx;
            studentData = rows[idx];
          }
        }
      }
    }

    // Cảnh báo chọn sai hình thức khi tìm theo SĐT/Họ tên trước khi trả về không tìm thấy
    if (!inputMaHV && !studentData && (inputPhone || inputName)) {
      try {
        const altName = (trainingType === 'NonPT') ? SHEET_NAMES.STUDENTS_PT : SHEET_NAMES.STUDENTS_NONPT;
        const altSheet = spreadsheet.getSheetByName(altName);
        if (altSheet) {
          const altLastRow = altSheet.getLastRow();
          const altLastCol = altSheet.getLastColumn();
          const altHeaderTrim = altSheet.getRange(1,1,1,altLastCol).getValues()[0].map(h=>String(h||'').trim());
          const aIdx = n => altHeaderTrim.indexOf(n);
          let altFoundRow = null;
          if (inputPhone && aIdx('SĐT') >= 0 && altLastRow > 1) {
            const phoneRange = altSheet.getRange(2, aIdx('SĐT')+1, altLastRow-1, 1);
            const foundPhone = phoneRange.createTextFinder(inputPhone).matchCase(false).findNext();
            if (foundPhone) altFoundRow = foundPhone.getRow();
          }
          if (!altFoundRow && inputName && aIdx('Họ tên') >= 0 && altLastRow > 1) {
            const nameRange = altSheet.getRange(2, aIdx('Họ tên')+1, altLastRow-1, 1);
            const foundName = nameRange.createTextFinder(inputName).matchCase(false).findNext();
            if (foundName) altFoundRow = foundName.getRow();
          }
          if (altFoundRow) {
            const hvCell = String(altSheet.getRange(altFoundRow, aIdx('Mã HV')+1).getValue()||'').toUpperCase();
            if (altName === SHEET_NAMES.STUDENTS_PT || /^APT/.test(hvCell)) {
              return "⚠️ Học viên thuộc hình thức PT (APTxxx). Vui lòng chọn 'Tập có HLV' hoặc 'Tự tập ngoài giờ (Thẻ tháng)'.";
            }
            if (altName === SHEET_NAMES.STUDENTS_NONPT || /^AG/.test(hvCell)) {
              return "⚠️ Học viên thuộc hình thức Tự tập (AGxxx). Vui lòng chọn 'Tự tập (NonPT)'.";
            }
          }
        }
      } catch(e) {}
    }
    if (!studentData) return "❌ Không tìm thấy học viên.";

    const col = name => headerTrim.indexOf(name);
    const colNum = name => col(name) + 1; // For sheet operations that need 1-based column numbers

    const maHV = studentData[col('Mã HV')];
    const hoTen = studentData[col('Họ tên')];
    let goi = studentData[col('Gói đăng ký')];
    const buoiDK = parseInt(studentData[col('Số buổi ĐK')]) || 0;

    let remain, endDate, lastCheck;
    let cardRemainCtx = null;
    const isNonPT = trainingType === 'NonPT';
    const isOutOfHours = trainingType === 'OutOfHours';
    const isPTMode = trainingType === 'PT';
    let cardFound = false;
    if (sheet.getName() === SHEET_NAMES.STUDENTS_PT) {
      const cardSheet = spreadsheet.getSheetByName(SHEET_NAMES.MONTH_CARD);
      if (cardSheet) {
        const cardHeaders = cardSheet.getRange(1, 1, 1, cardSheet.getLastColumn()).getValues()[0];
        const cardCol = name => cardHeaders.indexOf(name) + 1;
        const tf = cardSheet.getRange(2, cardCol('Mã HV'), cardSheet.getLastRow() - 1, 1)
          .createTextFinder(String(maHV)).matchCase(false).matchEntireCell(true);
        const found = tf.findNext();
        if (found) {
          const cardRowIndex = found.getRow();
          const cardRow = cardSheet.getRange(cardRowIndex, 1, 1, cardSheet.getLastColumn()).getValues()[0];
          searchCriteria.__cardContext = { cardSheet, cardCol, cardRowIndex };
          cardFound = true;
          try { cardRemainCtx = parseInt(cardRow[cardCol('Số buổi còn lại') - 1]) || 0; } catch (e) { cardRemainCtx = null; }
        }
      }
    }
    if (isPTMode) {
      remain = parseInt(studentData[col('Số buổi còn lại')]);
      if (isNaN(remain)) remain = buoiDK;
      endDate = parseDate(studentData[col('Ngày kết thúc')]);
      lastCheck = parseDate(studentData[col('Ngày check-in gần nhất')]);
    } else {
      if (sheet.getName() === SHEET_NAMES.STUDENTS_PT) {
        if (!cardFound) {
          return `🔎 Mã HV: ${maHV}\n👤 Họ tên: ${hoTen}\n⛔ Học viên chưa phát hành thẻ tháng.`;
        }
        if (isOutOfHours) {
          goi = 'Thẻ tháng';
          const ctxRow = cardSheet.getRange(searchCriteria.__cardContext.cardRowIndex, 1, 1, cardSheet.getLastColumn()).getValues()[0];
          const cCol = searchCriteria.__cardContext.cardCol;
          remain = parseInt(ctxRow[cCol('Số buổi còn lại') - 1]) || 0;
          endDate = parseDate(ctxRow[cCol('Ngày kết thúc') - 1]);
          lastCheck = parseDate(ctxRow[cCol('Ngày check-in gần nhất') - 1]);
        }
      } else {
        // Tự tập (AGxxx) dùng dữ liệu từ sheet HV_Gym_NonPT, không liên quan đến thẻ tháng
        if (isOutOfHours && sheet.getName() === SHEET_NAMES.MONTH_CARD) {
          goi = 'Thẻ tháng';
          remain = parseInt(studentData[col('Số buổi còn lại')]);
          if (isNaN(remain)) remain = parseInt(studentData[col('Số buổi ĐK')]) || 0;
          endDate = parseDate(studentData[col('Ngày kết thúc')]);
          lastCheck = parseDate(studentData[col('Ngày check-in gần nhất')]);
        } else {
          remain = parseInt(studentData[col('Số buổi còn lại')]);
          if (isNaN(remain)) remain = buoiDK;
          endDate = parseDate(studentData[col('Ngày kết thúc')]);
          lastCheck = parseDate(studentData[col('Ngày check-in gần nhất')]);
        }
      }
    }
    // Ngày sinh (có thể là chuỗi dd/MM/yyyy hoặc đối tượng Date)
    const dobRaw = studentData[col('Ngày sinh')];
    let isBirthdayToday = false;
    if (dobRaw) {
      let dobDate = null;
      if (dobRaw instanceof Date && !isNaN(dobRaw)) {
        dobDate = dobRaw;
      } else if (typeof dobRaw === 'string') {
        const parts = dobRaw.split('/');
        if (parts.length === 3) {
          const d = parseInt(parts[0], 10);
          const m = parseInt(parts[1], 10) - 1;
          const y = parseInt(parts[2], 10);
          const tmp = new Date(y, m, d);
          if (!isNaN(tmp)) dobDate = tmp;
        } else {
          const tmp = new Date(dobRaw);
          if (!isNaN(tmp)) dobDate = tmp;
        }
      }
      if (dobDate) {
        isBirthdayToday = (dobDate.getDate() === now.getDate() && dobDate.getMonth() === now.getMonth());
      }
    }

    if (!isNaN(lastCheck) && sameDay(now, lastCheck)) {
      return `🔎 Mã HV: ${maHV}\n👤 Họ tên: ${hoTen}\n✅ Đã điểm danh hôm nay.`;
    }

    if (remain <= 0) {
      const isCardFlow = isOutOfHours || (sheet.getName() === SHEET_NAMES.MONTH_CARD);
      const prefixMsg = isCardFlow ? 'Thẻ tháng đã hết buổi.' : 'Đã hết buổi.';
      sheet.getRange(rowIndex, colNum('Trạng thái')).setValue('Hết gói ĐK');
      updateColor(sheet, rowIndex, 0, endDate);
      return `🔎 Mã HV: ${maHV}\n👤 Họ tên: ${hoTen}\n⛔ ${prefixMsg} Vui lòng gia hạn hoặc chuyển sang buổi lẻ.`;
    }

    // Kiểm tra ngày kết thúc
    const endDateOnly = endDate ? new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate()) : null;
    const nowDateOnly = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    
    // Cho phép điểm danh vào ngày kết thúc nhưng có cảnh báo đặc biệt
    const isLastDay = endDateOnly && nowDateOnly.getTime() === endDateOnly.getTime();
    const isExpired = endDateOnly && nowDateOnly > endDateOnly;
    
    if (isExpired) {
      const isCardFlow = isOutOfHours || (sheet.getName() === SHEET_NAMES.MONTH_CARD);
      const prefixMsg = isCardFlow ? 'Thẻ tháng đã hết hạn' : 'Gói đã hết hạn';
      sheet.getRange(rowIndex, colNum('Trạng thái')).setValue('Hết hạn');
      updateColor(sheet, rowIndex, remain, endDate);
      return `🔎 Mã HV: ${maHV}\n👤 Họ tên: ${hoTen}\n⛔ ${prefixMsg} (${endDate ? endDate.toLocaleDateString('vi-VN') : ''}). Vui lòng gia hạn hoặc chuyển sang buổi lẻ.`;
    }

    if (sheet.getName() === SHEET_NAMES.STUDENTS_PT && isPTMode && payPerSession) {
      const ctx = searchCriteria.__cardContext;
      if (ctx) {
        const cardRemainBefore = parseInt(ctx.cardSheet.getRange(ctx.cardRowIndex, ctx.cardCol('Số buổi còn lại')).getValue()) || 0;
        const cardEndValCheck = parseDate(ctx.cardSheet.getRange(ctx.cardRowIndex, ctx.cardCol('Ngày kết thúc')).getValue());
        const cardEndOnlyCheck = cardEndValCheck ? new Date(cardEndValCheck.getFullYear(), cardEndValCheck.getMonth(), cardEndValCheck.getDate()) : null;
        const nowOnly = new Date(now.getFullYear(), now.getMonth(), now.getDate());
        const cardExpiredCheck = cardEndOnlyCheck && nowOnly > cardEndOnlyCheck;
        if (cardRemainBefore > 0 && !cardExpiredCheck) {
          payPerSession = false;
          singlePrice = 0;
        }
      }
    }

    if (sheet.getName() === SHEET_NAMES.STUDENTS_PT && isPTMode && !payPerSession) {
      const ctx = searchCriteria.__cardContext;
      if (!ctx) {
        return `🔎 Mã HV: ${maHV}\n👤 Họ tên: ${hoTen}\n⛔ Chưa có thẻ tháng. Vui lòng phát hành/gia hạn thẻ hoặc chọn điểm danh buổi lẻ.`;
      }
      const cardRemainBefore = parseInt(ctx.cardSheet.getRange(ctx.cardRowIndex, ctx.cardCol('Số buổi còn lại')).getValue()) || 0;
      const cardEndValCheck = parseDate(ctx.cardSheet.getRange(ctx.cardRowIndex, ctx.cardCol('Ngày kết thúc')).getValue());
      const cardEndOnlyCheck = cardEndValCheck ? new Date(cardEndValCheck.getFullYear(), cardEndValCheck.getMonth(), cardEndValCheck.getDate()) : null;
      const nowOnly = new Date(now.getFullYear(), now.getMonth(), now.getDate());
      const cardExpiredCheck = cardEndOnlyCheck && nowOnly > cardEndOnlyCheck;
      if (cardRemainBefore <= 0 || cardExpiredCheck) {
        return `🔎 Mã HV: ${maHV}\n👤 Họ tên: ${hoTen}\n⛔ Thẻ tháng không hợp lệ (hết buổi/hết hạn). Vui lòng gia hạn thẻ hoặc chọn điểm danh buổi lẻ.`;
      }
    }

    if (sheet.getName() === SHEET_NAMES.STUDENTS_PT && payPerSession && (singlePrice <= 0)) {
      return "❌ Vui lòng nhập số tiền buổi lẻ hợp lệ trước khi điểm danh.";
    }
    if (!(sheet.getName() === SHEET_NAMES.MONTH_CARD && payPerSession)) {
      remain -= 1;
    }
    if (isOutOfHours && sheet.getName() === SHEET_NAMES.STUDENTS_PT && searchCriteria.__cardContext) {
      const { cardSheet, cardCol, cardRowIndex } = searchCriteria.__cardContext;
      const cardRemain = Math.max(0, (parseInt(cardSheet.getRange(cardRowIndex, cardCol('Số buổi còn lại')).getValue()) || 0) - 1);
      cardSheet.getRange(cardRowIndex, cardCol('Số buổi còn lại')).setValue(cardRemain);
      cardSheet.getRange(cardRowIndex, cardCol('Ngày check-in gần nhất')).setValue(Utilities.formatDate(now, 'GMT+7', 'dd/MM/yyyy'));
      let status = 'Đang tập';
      if (cardRemain <= 0) status = 'Hết thẻ';
      const cardEnd = parseDate(cardSheet.getRange(cardRowIndex, cardCol('Ngày kết thúc')).getValue());
      cardSheet.getRange(cardRowIndex, cardCol('Trạng thái')).setValue(status);
      updateColor(cardSheet, cardRowIndex, cardRemain, cardEnd);
      remain = cardRemain;
    } else {
      sheet.getRange(rowIndex, colNum('Số buổi còn lại')).setValue(remain);
      sheet.getRange(rowIndex, colNum('Ngày check-in gần nhất')).setValue(Utilities.formatDate(now, 'GMT+7', 'dd/MM/yyyy'));
      let status = 'Đang tập';
      if (remain <= 0) {
        status = 'Hết gói ĐK';
      } else if (isLastDay) {
        status = 'Ngày cuối gói';
      }
      sheet.getRange(rowIndex, colNum('Trạng thái')).setValue(status);
      updateColor(sheet, rowIndex, remain, endDate);
      if (sheet.getName() === SHEET_NAMES.STUDENTS_PT && searchCriteria.__cardContext && !payPerSession) {
        const { cardSheet, cardCol, cardRowIndex } = searchCriteria.__cardContext;
        const cardRemainBefore = parseInt(cardSheet.getRange(cardRowIndex, cardCol('Số buổi còn lại')).getValue()) || 0;
        const cardRemain = Math.max(0, cardRemainBefore - 1);
        cardSheet.getRange(cardRowIndex, cardCol('Số buổi còn lại')).setValue(cardRemain);
        cardSheet.getRange(cardRowIndex, cardCol('Ngày check-in gần nhất')).setValue(Utilities.formatDate(now, 'GMT+7', 'dd/MM/yyyy'));
        let cardStatus = 'Đang tập';
        if (cardRemain <= 0) cardStatus = 'Hết thẻ';
        const cardEndVal = parseDate(cardSheet.getRange(cardRowIndex, cardCol('Ngày kết thúc')).getValue());
        cardSheet.getRange(cardRowIndex, cardCol('Trạng thái')).setValue(cardStatus);
        updateColor(cardSheet, cardRowIndex, cardRemain, cardEndVal);
        cardRemainCtx = cardRemain;
      }
    }

    // Ghi lịch sử
    const stt = logSheet.getLastRow();
    const time = Utilities.formatDate(now, 'GMT+7', 'dd/MM/yyyy HH:mm:ss');
    let ghiChu = '';
    if (remain <= 3) ghiChu += `⚠️ Còn ${remain} buổi. `;
    const daysLeft = endDate ? Math.ceil((endDate - now) / 86400000) : null;
    if (daysLeft !== null && daysLeft <= 7) ghiChu += `⚠️ Còn ${daysLeft} ngày.`;
    // Không ghi tiền buổi lẻ vào ghi chú điểm danh để tránh trùng thông báo

    let trangThaiLog = ghiChu.trim() === '' ? 'Thành công' : ghiChu.trim();
    if (isPTMode && sheet.getName() === SHEET_NAMES.STUDENTS_PT && payPerSession) {
      const priceNote = singlePrice ? `${singlePrice.toLocaleString('vi-VN')}đ` : 'không ghi số tiền';
      trangThaiLog = `Thành công + Buổi lẻ ${priceNote}`;
    }

    // Đảm bảo 2 cột ghi chú tồn tại
    try {
      const logHeaders = logSheet.getRange(1,1,1,logSheet.getLastColumn()).getValues()[0].map(h => String(h||'').trim());
      let ptRemainCol = logHeaders.indexOf('Số buổi PT còn lại') + 1;
      let cardRemainCol = logHeaders.indexOf('Số buổi Tự tập/Thethang còn lại') + 1;
      if (ptRemainCol === 0) {
        logSheet.insertColumnsAfter(logSheet.getLastColumn(), 1);
        ptRemainCol = logSheet.getLastColumn();
        logSheet.getRange(1, ptRemainCol).setValue('Số buổi PT còn lại');
      }
      if (cardRemainCol === 0) {
        logSheet.insertColumnsAfter(logSheet.getLastColumn(), 1);
        cardRemainCol = logSheet.getLastColumn();
        logSheet.getRange(1, cardRemainCol).setValue('Số buổi Tự tập/Thethang còn lại');
      }

      const finalLogHeaders = logSheet.getRange(1, 1, 1, logSheet.getLastColumn()).getValues()[0];
      let valueForCard = '';
      if (sheet.getName() === SHEET_NAMES.STUDENTS_PT) {
        valueForCard = (cardRemainCtx != null ? cardRemainCtx : '');
      } else if (sheet.getName() === SHEET_NAMES.MONTH_CARD) {
        valueForCard = remain;
      } else {
        valueForCard = isNonPT ? remain : '';
      }

      const logMap = {
        'STT': stt,
        'Thời gian': time,
        'Mã HV': maHV,
        'Họ tên': hoTen,
        'Gói': goi,
        'Trạng thái điểm danh': trangThaiLog,
        'Số buổi PT còn lại': (isNonPT || sheet.getName() === SHEET_NAMES.MONTH_CARD ? '' : remain),
        'Số buổi Tự tập/Thethang còn lại': valueForCard
      };
      logSheet.appendRow(createRowFromMap(finalLogHeaders, logMap));
    } catch (e) {
      // fallback nếu không thể tạo cột
      logSheet.appendRow([stt, time, maHV, hoTen, goi, trangThaiLog, remain]);
    }

    // Thông báo
    let result = `🔎 Mã HV: ${maHV}\n👤 Họ tên: ${hoTen}\n✅ Điểm danh thành công.`;
    // Bổ sung mô tả khấu trừ rõ ràng cho mã APT khi tập có HLV (có thẻ tháng)
    if (sheet.getName() === SHEET_NAMES.STUDENTS_PT && searchCriteria.__cardContext && !payPerSession) {
      const { cardSheet, cardCol, cardRowIndex } = searchCriteria.__cardContext;
      let cardRemainAfter = 0;
      try { cardRemainAfter = parseInt(cardSheet.getRange(cardRowIndex, cardCol('Số buổi còn lại')).getValue()) || 0; } catch(e) {}
      result += `\n🤝 Tập có HLV: Gói PT còn ${remain} buổi; Thẻ tháng còn ${cardRemainAfter} buổi.`;
    }
    // Hiển thị thông báo đúng cho Tự tập (AGxxx)
    if (isNonPT && !payPerSession) {
      result += `\nℹ️ Tự tập: Gói còn ${remain} buổi.`;
    }
    // Hiển thị thông báo đúng cho Tự tập ngoài giờ khi sheet là Thẻ tháng
    if (isOutOfHours && sheet.getName() === SHEET_NAMES.MONTH_CARD && !payPerSession) {
      const cardRemainAfter = remain;
      result += `\nℹ️ APT tự tập ngoài giờ: Chỉ trừ Thẻ tháng. Thẻ tháng còn ${cardRemainAfter} buổi.`;
    }
    if (isPTMode && sheet.getName() === SHEET_NAMES.STUDENTS_PT && payPerSession) {
      result += `\n🤝 Tập có HLV: Gói PT còn ${remain} buổi;\n💵 Buổi lẻ PT: ${singlePrice ? singlePrice.toLocaleString('vi-VN') + 'đ' : 'không ghi số tiền'}.`;
    }

    if (payPerSession) {
      try {
        try {
          recordOtherRevenue({
            group: 'Dịch vụ',
            type: 'Buổi lẻ',
            description: `Buổi lẻ PT - ${maHV} - ${hoTen}`,
            quantity: 1,
            price: singlePrice || 0,
            paymentMethod: searchCriteria.paymentMethod || 'Tiền mặt',
            paymentStatus: searchCriteria.paymentStatus || 'Đã thanh toán',
            cashPaid: searchCriteria.cashPaid || 0,
            transferPaid: searchCriteria.transferPaid || 0,
            staff: searchCriteria.staff || 'Lễ tân',
            notes: 'Điểm danh buổi lẻ'
          });
        } catch (e) {}
      } catch (e) {
        // swallow logging errors
      }
    }
    // Lời chúc sinh nhật nếu hôm nay đúng ngày sinh
    if (isBirthdayToday) {
      result += `\n🎂 Chúc mừng sinh nhật!`;
    }
    
    // Cảnh báo đặc biệt cho ngày cuối cùng
    if (isLastDay) {
      result += `\n🚨 HÔM NAY LÀ NGÀY CUỐI CÙNG CỦA GÓI!\n📞 Vui lòng hạn gói mới để tiếp tục tập.`;
    }
    
    if (ghiChu.trim()) result += `\n${ghiChu.trim()}`;

    return result;

  } catch (error) {
    Logger.log('Lỗi submitCheckIn: ' + error.message);
    return `❌ Lỗi: ${error.message}`;
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
