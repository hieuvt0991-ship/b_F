function detectSheetName(studentId) {
  const code = studentId.trim().toUpperCase();
  if (code.startsWith("APT")) return "HV_Gym_PT";
  if (code.startsWith("AG")) return "HV_Gym_NonPT";
  throw new Error("Không xác định được sheet: Mã HV không hợp lệ.");
}

// ✅ Test function to ensure the file is loaded
function testRenewStudentFile() {
  return "renewStudent.gs is loaded successfully";
}

// getMonthCardPrice moved to utils.gs

function computeEndDateForPackage(packageCode, startDate) {
  const start = parseDate(startDate);
  if (!start || isNaN(start.getTime())) {
    return { status: 'error', message: 'Ngày bắt đầu không hợp lệ' };
  }
  const end = tinhNgayKetThucTuGoi(packageCode, start);
  return { status: 'success', endDate: formatDate(end) };
}

function renewMonthCardOnly(data) {
  try {
    const ss = getSpreadsheet();
    const cardSheet = ss.getSheetByName('TheThang') || ss.insertSheet('TheThang');
    if (cardSheet.getLastRow() === 0) {
      cardSheet.getRange(1,1,1,14).setValues([[
        'STT','Mã HV','Họ tên','Gói đăng ký','Số buổi ĐK','Số buổi còn lại','Ngày bắt đầu','Ngày kết thúc','Trạng thái','Ngày gia hạn gần nhất','Ngày check-in gần nhất','Giá tiền','Thanh toán','Ghi chú'
      ]]);
    }
    const headers = cardSheet.getRange(1,1,1,cardSheet.getLastColumn()).getValues()[0];
    const idx = headers.reduce((a,h,i)=>(a[h]=i,a),{});
    const studentId = String(data.studentId).toUpperCase().trim();
    const studentSheet = ss.getSheetByName(detectSheetName(studentId));
    const sData = studentSheet.getDataRange().getValues();
    const sIdx = sData[0].reduce((a,h,i)=>(a[h]=i,a),{});
    const sRow = sData.find(r => String(r[sIdx['Mã HV']]||'').toUpperCase().trim() === studentId);
    const fullName = sRow ? sRow[sIdx['Họ tên']] : '';
    const monthCardSessions = 26;
    const monthCardDurationDays = 30;
    const today = new Date();
    today.setHours(0,0,0,0);
    const start = parseDate(data.startDate) || new Date();
    start.setHours(0,0,0,0);

    const cardDataAll = cardSheet.getDataRange().getValues();
    const cHeadersAll = cardDataAll[0].map(h => String(h).trim());
    const cIdxAll = cHeadersAll.reduce((a,h,i)=>(a[h]=i,a),{});
    let activeRowIndex = null;
    let activeEnd = null;
    let pendingRowIndex = null;
    let expiredRowIndex = null;
    for (let i = 1; i < cardDataAll.length; i++) {
      const r = cardDataAll[i];
      const idCell = String(r[cIdxAll['Mã HV']] || '').toUpperCase().trim();
      if (idCell !== studentId) continue;
      const state = String(r[cIdxAll['Trạng thái']] || '').trim();
      const remain = parseInt(String(r[cIdxAll['Số buổi còn lại']] || '0').replace(/[^0-9]/g,''), 10) || 0;
      const endTmp = parseDate(r[cIdxAll['Ngày kết thúc']]);
      const endD = endTmp && !isNaN(endTmp) ? new Date(endTmp.getFullYear(), endTmp.getMonth(), endTmp.getDate()) : null;
      if (state === 'Đang tập' && remain > 0 && endD && endD >= today) {
        if (!activeEnd || endD > activeEnd) { activeEnd = endD; activeRowIndex = i + 1; }
      } else if (state === 'Chờ kích hoạt') {
        pendingRowIndex = i + 1;
      } else {
        expiredRowIndex = i + 1;
      }
    }

    let finalStart = new Date(start);
    if (activeEnd && finalStart <= activeEnd) {
      finalStart = new Date(activeEnd);
      finalStart.setDate(finalStart.getDate() + 1);
    }
    if (!activeEnd && finalStart > today) {
      finalStart = new Date(today);
    }
    finalStart.setHours(0,0,0,0);
    const isPending = !!activeEnd && finalStart > today;
    const statusStr = isPending ? 'Chờ kích hoạt' : 'Đang tập';
    const end = new Date(finalStart); end.setDate(end.getDate()+monthCardDurationDays-1);
    const priceBase = getMonthCardPrice(data.monthCardSegment);
    const discountPercent = Number(data.discountPercent||0);
    const finalPrice = Math.max(0, priceBase - Math.round(priceBase * (discountPercent/100)));
    const shouldAppendPending = isPending && !!activeRowIndex;
    const targetRowIndex = shouldAppendPending
      ? null
      : (isPending ? pendingRowIndex : (activeRowIndex || expiredRowIndex));

    if (targetRowIndex) {
      const r = cardSheet.getRange(targetRowIndex,1,1,cardSheet.getLastColumn());
      r.getCell(1, idx['Họ tên']+1).setValue(fullName);
      r.getCell(1, idx['Gói đăng ký']+1).setValue('TheThang:26');
      r.getCell(1, idx['Số buổi ĐK']+1).setValue(monthCardSessions);
      r.getCell(1, idx['Số buổi còn lại']+1).setValue(monthCardSessions);
      r.getCell(1, idx['Ngày bắt đầu']+1).setValue(Utilities.formatDate(finalStart, 'GMT+7', 'dd/MM/yyyy'));
      r.getCell(1, idx['Ngày kết thúc']+1).setValue(Utilities.formatDate(end, 'GMT+7', 'dd/MM/yyyy'));
      r.getCell(1, idx['Trạng thái']+1).setValue(statusStr);
      r.getCell(1, idx['Ngày gia hạn gần nhất']+1).setValue(Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy'));
      r.getCell(1, idx['Giá tiền']+1).setValue(finalPrice);
      r.getCell(1, idx['Thanh toán']+1).setValue(data.paymentStatus || 'Đã thanh toán');
      r.getCell(1, idx['Ghi chú']+1).setValue(isPending ? 'Đăng ký chờ thẻ tháng' : 'Gia hạn thẻ tháng');
      if (idx['STT'] !== undefined) cardSheet.getRange(targetRowIndex, idx['STT']+1).setValue(targetRowIndex-1);
      updateColor(cardSheet, targetRowIndex, monthCardSessions, end);
    } else {
      const cardHeaders = cardSheet.getRange(1, 1, 1, cardSheet.getLastColumn()).getValues()[0];
      const cardMap = {
        'STT': cardSheet.getLastRow(),
        'Mã HV': studentId,
        'Họ tên': fullName,
        'Gói đăng ký': 'TheThang:26',
        'Số buổi ĐK': monthCardSessions,
        'Số buổi còn lại': monthCardSessions,
        'Ngày bắt đầu': formatDate(finalStart),
        'Ngày kết thúc': formatDate(end),
        'Trạng thái': statusStr,
        'Ngày gia hạn gần nhất': formatDate(new Date()),
        'Ngày check-in gần nhất': '',
        'Giá tiền': finalPrice,
        'Thanh toán': data.paymentStatus || 'Đã thanh toán',
        'Ghi chú': isPending ? 'Đăng ký chờ thẻ tháng' : 'Gia hạn thẻ tháng'
      };
      cardSheet.appendRow(createRowFromMap(cardHeaders, cardMap));
      const lastRow = cardSheet.getLastRow();
      updateColor(cardSheet, lastRow, monthCardSessions, end);
    }
    const history = ss.getSheetByName('LichSuDangKy');
    const monthCardCount = computeMonthCardRenewalCount(studentId);
    const isNew = !targetRowIndex && !shouldAppendPending;
    const regLabel = isPending
      ? (`Chờ kích hoạt thẻ lần ${monthCardCount + 1}`)
      : (isNew ? (`Phát hành thẻ lần ${monthCardCount + 1}`) : (`Gia hạn thẻ lần ${monthCardCount + 1}`));
    
    const historyHeaders = history.getRange(1, 1, 1, history.getLastColumn()).getValues()[0];
    const historyMap = {
      'STT': history.getLastRow(),
      'Thời gian': formatDateTime(new Date()),
      'Mã HV': studentId,
      'Họ tên': fullName,
      'Hình thức tập': 'Tập có HLV',
      'Gói': 'TheThang:26',
      'Mã PT': '',
      'Số buổi': monthCardSessions,
      'Giá tiền': finalPrice,
      'Ngày bắt đầu': formatDate(finalStart),
      'Ngày kết thúc': formatDate(end),
      'Ngày kích hoạt dự kiến': isPending ? formatDate(finalStart) : '',
      'Đăng ký (Mới/ Gia hạn/Chờ kích hoạt)': regLabel,
      'Ghi chú': `Gia hạn thẻ tháng; đối tượng: ${data.monthCardSegment==='chungCu'?'Chung cư':'Ngoài chung cư'}; Giảm: ${data.discountAmount||0} + ${data.discountPercent||0}%`,
      'Người giới thiệu': data.referrer || '',
      'Mã nhóm PT': ''
    };
    history.appendRow(createRowFromMap(historyHeaders, historyMap));
    const lr = history.getLastRow(); history.getRange(lr, 1).setValue(lr - 1);
    try {
      appendRevenueTransaction({
        group: 'Gia hạn',
        type: 'Thẻ tháng',
        description: `${studentId} - ${fullName} - Thẻ tháng`,
        quantity: 1,
        unitPrice: finalPrice,
        paymentMethod: data.paymentMethod || 'Tiền mặt',
        paymentStatus: data.paymentStatus || 'Đã thanh toán',
        cashPaid: data.cashPaid || 0,
        transferPaid: data.transferPaid || 0,
        staff: data.staff || 'Lễ tân',
        notes: `Gia hạn thẻ tháng; đối tượng: ${data.monthCardSegment==='chungCu'?'Chung cư':'Ngoài chung cư'}; Giảm: ${data.discountAmount||0} + ${data.discountPercent||0}%${data.notes ? ` | ${data.notes}` : ''}`
      });
    } catch (e) {}
    return { status:'success', studentId, fullName, price: 0, monthCardPrice: finalPrice, totalPrice: finalPrice, startDate: formatDate(finalStart), endDate: formatDate(end) };
  } catch(e) {
    return { status:'error', message: e.message };
  }
}

// ✅ HÀM getStudentForRenew - Tìm kiếm học viên để gia hạn
function getStudentForRenew(studentId, trainingType) {
  try {
    const id = studentId.trim().toUpperCase();
    const ss = getSpreadsheet();
    // Luôn xác định sheet theo lựa chọn Hình thức tập để đảm bảo hiệu năng và đúng yêu cầu UX
    let sheetName = (trainingType && trainingType.startsWith('PT')) ? 'HV_Gym_PT' : 'HV_Gym_NonPT';
    let row;
    const today = new Date();
    today.setHours(0, 0, 0, 0);

    // Kiểm tra sớm: nếu mã HV hợp lệ và đã có gói chờ trong LichSuDangKy, trả về cảnh báo ngay
    const isHVCodeEarly = /^AG\d+$/.test(id) || /^APT\d+$/.test(id);
    if (isHVCodeEarly) {
      try {
        const pendingResEarly = getPendingPackages(id);
        if (pendingResEarly && pendingResEarly.status === 'success' && Array.isArray(pendingResEarly.pendingPackages) && pendingResEarly.pendingPackages.length > 0) {
          const pE = pendingResEarly.pendingPackages[0];
          const expectedStrE = (pE.expectedActivationDate instanceof Date) ? formatDate(pE.expectedActivationDate) : (pE.expectedActivationDate || '');
          // Trả về not_eligible sớm để UI hiển thị cảnh báo "Đã có gói chờ"
          return {
            status: 'not_eligible',
            message: `Học viên đã đăng ký gói chờ (${pE.packageCode}). Ngày kích hoạt dự kiến: ${expectedStrE}. Không cần đăng ký thêm.`,
            studentId: id,
            fullName: pE.hoTen || '',
            phone: '',
            trainingType: (trainingType && trainingType.startsWith('PT')) ? trainingType : (pE.trainingType || 'NonPT'),
            packageCode: '',
            startDate: '',
            endDate: '',
            remainingSessions: 0,
            sheetName,
            hasPending: true,
            pendingPackageCode: pE.packageCode || '',
            pendingExpectedActivationDate: expectedStrE
          };
        }
      } catch (e) {
        // Không chặn luồng nếu lỗi khi kiểm tra gói chờ
      }
    }

    // Nếu mã HV hợp lệ, vẫn tra cứu theo sheet đã chọn từ Hình thức tập
    // Chấp nhận mã HV có từ 1 chữ số trở lên (ví dụ: AG1, AG001, AG1234, APT0123)
    const isHVCode = /^AG\d+$/.test(id) || /^APT\d+$/.test(id);
    if (isHVCode) {
      const sheet = ss.getSheetByName(sheetName);
      if (!sheet) throw new Error(`❌ Không tìm thấy sheet: ${sheetName}`);
      
      let data = sheet.getDataRange().getValues();
      let headers = data[0];
      let idx = headers.reduce((a, h, i) => (a[String(h || '').trim()] = i, a), {});
      row = data.slice(1).find(r => (r[idx["Mã HV"]] + "").toUpperCase() === id);
      if (!row) {
        // Fallback: nếu không tìm thấy trong sheet học viên, kiểm tra gói chờ trong LichSuDangKy
        try {
          const pendingRes = getPendingPackages(id);
          if (pendingRes && pendingRes.status === 'success' && Array.isArray(pendingRes.pendingPackages) && pendingRes.pendingPackages.length > 0) {
            const p = pendingRes.pendingPackages[0];
            const training = p.trainingType || (p.hinhThucTap && p.hinhThucTap.toString().includes('PT') ? 'PT1:1' : 'NonPT');
            const sheetNameFallback = (training && training.startsWith('PT')) ? 'HV_Gym_PT' : 'HV_Gym_NonPT';
            const expectedStr = (p.expectedActivationDate instanceof Date) ? formatDate(p.expectedActivationDate) : (p.expectedActivationDate || '');
            return {
              status: 'not_eligible',
              message: `Học viên đã đăng ký gói chờ (${p.packageCode}). Ngày kích hoạt dự kiến: ${expectedStr}. Không cần đăng ký thêm.`,
              studentId: id,
              fullName: p.hoTen || '',
              phone: '',
              trainingType: training,
              packageCode: '',
              startDate: '',
              endDate: '',
              remainingSessions: 0,
              sheetName: sheetNameFallback,
              hasPending: true,
              pendingPackageCode: p.packageCode || '',
              pendingExpectedActivationDate: expectedStr
            };
          }
        } catch (e) {
          // Bỏ qua lỗi khi kiểm tra gói chờ
        }
        throw new Error("❌ Không tìm thấy học viên.");
      }

      const remainingSessions = parseInt(row[idx["Số buổi còn lại"]] || 0);
      const endDate = parseDate(row[idx["Ngày kết thúc"]]);
      // Chỉ coi là hết hạn khi ngày kết thúc < ngày hiện tại (không bao gồm ngày kết thúc)
      const todayOnly = new Date(today.getFullYear(), today.getMonth(), today.getDate());
      const endDateOnly = endDate ? new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate()) : null;
      const isExpired = remainingSessions <= 0 || (endDateOnly && endDateOnly < todayOnly);

      // Kiểm tra gói chờ kích hoạt hiện có để cảnh báo sớm
      let hasPending = false;
      let pendingInfo = null;
      try {
        const pendingRes = getPendingPackages(row[idx["Mã HV"]]);
        if (pendingRes && pendingRes.status === 'success' && Array.isArray(pendingRes.pendingPackages) && pendingRes.pendingPackages.length > 0) {
          hasPending = true;
          pendingInfo = pendingRes.pendingPackages[0];
        }
      } catch (e) {
        // Bỏ qua lỗi kiểm tra gói chờ, không chặn luồng gia hạn
      }

      if (!isExpired) {
        // Xác định trainingType chính xác từ gói đăng ký hiện tại (cho trả về đầy đủ dữ liệu)
        let currentTrainingType = "NonPT";
        if (sheetName === "HV_Gym_PT") {
          const currentPackage = row[idx["Gói đăng ký"]];
          if (currentPackage && currentPackage.toString().includes('PT')) {
            if (currentPackage.toString().includes('2:1')) {
              currentTrainingType = "PT2:1";
            } else if (currentPackage.toString().includes('3:1')) {
              currentTrainingType = "PT3:1";
            } else {
              currentTrainingType = "PT1:1";
            }
          } else {
            currentTrainingType = "PT1:1";
          }
        }

        // Nếu đã có gói chờ, cảnh báo sớm và không cần đăng ký thêm
        let message = '';
        if (hasPending && pendingInfo) {
          message = `Học viên đã đăng ký gói chờ (${pendingInfo.packageCode}). Ngày kích hoạt dự kiến: ${pendingInfo.expectedActivationDate}. Không cần đăng ký thêm.`;
        } else {
          // Kiểm tra xem có chương trình khuyến mãi đang hoạt động không
          const promotionInfo = getPromotionInfo();
          message = `Học viên ${row[idx["Họ tên"]]} chưa hết hạn. Còn ${remainingSessions} buổi, hạn đến ${formatDate(endDate)}.`;
          if (promotionInfo && promotionInfo.isActive) {
            message += `<br><br>📋 <strong>Đang có khuyến mãi! Vui lòng chọn chế độ \"Đăng ký chờ\" trong phần Gia hạn để đăng ký trước và nhận ưu đãi.</strong>`;
          } else {
            message += ` Không cần gia hạn ngay. Nếu muốn đăng ký trước, chọn chế độ \"Đăng ký chờ\" trong phần Gia hạn.`;
          }
        }

        return {
          status: "not_eligible",
          message: message,
          studentId: row[idx["Mã HV"]],
          fullName: row[idx["Họ tên"]],
          phone: row[idx["SĐT"]],
          trainingType: currentTrainingType,
          packageCode: row[idx["Gói đăng ký"]],
          startDate: formatDate(row[idx["Ngày bắt đầu"]]),
          endDate: formatDate(row[idx["Ngày kết thúc"]]),
          remainingSessions: remainingSessions,
          sheetName,
          hasPending: hasPending,
          pendingPackageCode: pendingInfo ? pendingInfo.packageCode : '',
          pendingExpectedActivationDate: pendingInfo ? pendingInfo.expectedActivationDate : ''
        };
      }

      // Xác định trainingType chính xác từ gói đăng ký hiện tại
      let currentTrainingType = "NonPT";
      if (sheetName === "HV_Gym_PT") {
        const currentPackage = row[idx["Gói đăng ký"]];
        if (currentPackage && currentPackage.toString().includes('PT')) {
          // Xác định loại PT từ gói hiện tại hoặc mặc định PT1:1
          if (currentPackage.toString().includes('2:1')) {
            currentTrainingType = "PT2:1";
          } else if (currentPackage.toString().includes('3:1')) {
            currentTrainingType = "PT3:1";
          } else {
            currentTrainingType = "PT1:1"; // Mặc định PT1:1
          }
        } else {
          currentTrainingType = "PT1:1"; // Mặc định nếu không xác định được
        }
      }

      // Lấy thông tin thẻ tháng ngay trong hàm này để giảm số lần gọi server
      const monthCard = getMonthCardStatus(row[idx["Mã HV"]], currentTrainingType);

      return {
        status: "eligible",
        studentId: row[idx["Mã HV"]],
        fullName: row[idx["Họ tên"]],
        phone: row[idx["SĐT"]],
        trainingType: currentTrainingType,
        packageCode: row[idx["Gói đăng ký"]],
        startDate: formatDate(row[idx["Ngày bắt đầu"]]),
        endDate: formatDate(row[idx["Ngày kết thúc"]]),
        remainingSessions: remainingSessions,
        sheetName,
        hasPending: hasPending,
        pendingPackageCode: pendingInfo ? pendingInfo.packageCode : '',
        pendingExpectedActivationDate: pendingInfo ? pendingInfo.expectedActivationDate : '',
        monthCard: monthCard // Trả về thêm thông tin thẻ tháng
      };
    }

    // Nếu không phải mã HV => tra theo trainingType được chọn
    sheetName = (trainingType && trainingType.startsWith('PT')) ? "HV_Gym_PT" : "HV_Gym_NonPT";
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) throw new Error(`❌ Không tìm thấy sheet: ${sheetName}`);

    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idx = headers.reduce((a, h, i) => (a[String(h).trim()] = i, a), {});
    const keyword = studentId.toLowerCase();
    const lastRowSheet = sheet.getLastRow();
    const lastColSheet = sheet.getLastColumn();
    const phoneTarget = normalizePhone10(studentId);
    if (!row && idx["SĐT"] !== undefined && phoneTarget && lastRowSheet > 1) {
      const phoneRange = sheet.getRange(2, idx["SĐT"] + 1, lastRowSheet - 1, 1);
      const foundPhone = phoneRange.createTextFinder(phoneTarget).matchCase(false).findNext();
      if (foundPhone) {
        const r = sheet.getRange(foundPhone.getRow(), 1, 1, lastColSheet).getValues()[0];
        row = r;
      }
    }
    if (!row && idx["Họ tên"] !== undefined && lastRowSheet > 1) {
      const nameRange = sheet.getRange(2, idx["Họ tên"] + 1, lastRowSheet - 1, 1);
      const foundName = nameRange.createTextFinder(studentId).matchCase(false).findNext();
      if (foundName) {
        const r = sheet.getRange(foundName.getRow(), 1, 1, lastColSheet).getValues()[0];
        row = r;
      }
    }
    if (!row) {
      row = data.slice(1).find(r => {
        const ma = (r[idx["Mã HV"]] + "").toLowerCase();
        const ten = (r[idx["Họ tên"]] + "").toLowerCase();
        const sdt = (r[idx["SĐT"]] + "").toLowerCase();
        return ma.includes(keyword) || ten.includes(keyword) || sdt.includes(keyword);
      });
    }

    if (!row) {
      // Fallback: nếu không tìm thấy trong sheet học viên theo hình thức tập, kiểm tra gói chờ trong LichSuDangKy
      try {
        const pendingRes3 = getPendingPackages(id);
        if (pendingRes3 && pendingRes3.status === 'success' && Array.isArray(pendingRes3.pendingPackages) && pendingRes3.pendingPackages.length > 0) {
          const p3 = pendingRes3.pendingPackages[0];
          const training3 = p3.trainingType || (p3.hinhThucTap && p3.hinhThucTap.toString().includes('PT') ? 'PT1:1' : 'NonPT');
          const sheetNameFallback3 = (training3 && training3.startsWith('PT')) ? 'HV_Gym_PT' : 'HV_Gym_NonPT';
          const expectedStr3 = (p3.expectedActivationDate instanceof Date) ? formatDate(p3.expectedActivationDate) : (p3.expectedActivationDate || '');
          return {
            status: 'not_eligible',
            message: `Học viên đã đăng ký gói chờ (${p3.packageCode}). Ngày kích hoạt dự kiến: ${expectedStr3}. Không cần đăng ký thêm.`,
            studentId: id,
            fullName: p3.hoTen || '',
            phone: '',
            trainingType: training3,
            packageCode: '',
            startDate: '',
            endDate: '',
            remainingSessions: 0,
            sheetName: sheetNameFallback3,
            hasPending: true,
            pendingPackageCode: p3.packageCode || '',
            pendingExpectedActivationDate: expectedStr3
          };
        }
      } catch (e) {
        // Bỏ qua lỗi khi kiểm tra gói chờ
      }
      throw new Error("❌ Không tìm thấy học viên.");
    }

    const remainingSessions = parseInt(row[idx["Số buổi còn lại"]] || 0);
    const endDate = parseDate(row[idx["Ngày kết thúc"]]);
    // Chỉ coi là hết hạn khi ngày kết thúc < ngày hiện tại (không bao gồm ngày kết thúc)
    const todayOnly = new Date(today.getFullYear(), today.getMonth(), today.getDate());
    const endDateOnly = endDate ? new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate()) : null;
    const isExpired = remainingSessions <= 0 || (endDateOnly && endDateOnly < todayOnly);

    // Kiểm tra gói chờ kích hoạt hiện có để cảnh báo sớm
    let hasPending2 = false;
    let pendingInfo2 = null;
    try {
      const pendingRes2 = getPendingPackages(row[idx["Mã HV"]]);
      if (pendingRes2 && pendingRes2.status === 'success' && Array.isArray(pendingRes2.pendingPackages) && pendingRes2.pendingPackages.length > 0) {
        hasPending2 = true;
        pendingInfo2 = pendingRes2.pendingPackages[0];
      }
    } catch (e) {
      // Bỏ qua lỗi kiểm tra gói chờ
    }

    if (!isExpired) {
      // Xác định trainingType chính xác từ gói đăng ký hiện tại
      let finalTrainingType = trainingType;
      if (sheetName === "HV_Gym_PT") {
        const currentPackage = row[idx["Gói đăng ký"]];
        if (currentPackage && currentPackage.toString().includes('PT')) {
          if (currentPackage.toString().includes('2:1')) {
            finalTrainingType = "PT2:1";
          } else if (currentPackage.toString().includes('3:1')) {
            finalTrainingType = "PT3:1";
          } else {
            finalTrainingType = "PT1:1";
          }
        } else {
          finalTrainingType = "PT1:1";
        }
      }

      // Nếu đã có gói chờ, cảnh báo sớm và không cần đăng ký thêm
      let message = '';
      if (hasPending2 && pendingInfo2) {
        message = `Học viên đã đăng ký gói chờ (${pendingInfo2.packageCode}). Ngày kích hoạt dự kiến: ${pendingInfo2.expectedActivationDate}. Không cần đăng ký thêm.`;
      } else {
        // Kiểm tra khuyến mãi và tạo thông điệp phù hợp với luồng gộp tab
        const promotionInfo = getPromotionInfo();
        message = `Học viên ${row[idx["Họ tên"]]} chưa hết hạn. Còn ${remainingSessions} buổi, hạn đến ${formatDate(endDate)}.`;
        if (promotionInfo && promotionInfo.isActive) {
          message += `<br><br>📋 <strong>Đang có khuyến mãi! Chọn chế độ \"Đăng ký chờ\" trong phần Gia hạn để đăng ký trước và nhận ưu đãi.</strong>`;
        } else {
          message += ` Không cần gia hạn ngay. Nếu muốn đăng ký trước, chọn chế độ \"Đăng ký chờ\" trong phần Gia hạn.`;
        }
      }

      // Lấy thông tin thẻ tháng
      const monthCard = getMonthCardStatus(row[idx["Mã HV"]], finalTrainingType);

      return {
        status: "not_eligible",
        message: message,
        studentId: row[idx["Mã HV"]],
        fullName: row[idx["Họ tên"]],
        phone: row[idx["SĐT"]],
        trainingType: finalTrainingType,
        packageCode: row[idx["Gói đăng ký"]],
        startDate: formatDate(row[idx["Ngày bắt đầu"]]),
        endDate: formatDate(row[idx["Ngày kết thúc"]]),
        remainingSessions: remainingSessions,
        sheetName,
        hasPending: hasPending2,
        pendingPackageCode: pendingInfo2 ? pendingInfo2.packageCode : '',
        pendingExpectedActivationDate: pendingInfo2 ? pendingInfo2.expectedActivationDate : '',
        monthCard: monthCard
      };
    }

    // Xác định trainingType chính xác từ gói đăng ký hiện tại
    let finalTrainingType = trainingType;
    if (sheetName === "HV_Gym_PT") {
      const currentPackage = row[idx["Gói đăng ký"]];
      if (currentPackage && currentPackage.toString().includes('PT')) {
        // Xác định loại PT từ gói hiện tại hoặc mặc định PT1:1
        if (currentPackage.toString().includes('2:1')) {
          finalTrainingType = "PT2:1";
        } else if (currentPackage.toString().includes('3:1')) {
          finalTrainingType = "PT3:1";
        } else {
          finalTrainingType = "PT1:1"; // Mặc định PT1:1
        }
      } else {
        finalTrainingType = "PT1:1"; // Mặc định nếu không xác định được
      }
    }

    // Lấy thông tin thẻ tháng
    const monthCard = getMonthCardStatus(row[idx["Mã HV"]], finalTrainingType);

    return {
      status: "eligible",
      studentId: row[idx["Mã HV"]],
      fullName: row[idx["Họ tên"]],
      phone: row[idx["SĐT"]],
      trainingType: finalTrainingType,
      packageCode: row[idx["Gói đăng ký"]],
      startDate: formatDate(row[idx["Ngày bắt đầu"]]),
      endDate: formatDate(row[idx["Ngày kết thúc"]]),
      remainingSessions: remainingSessions,
      sheetName,
      hasPending: hasPending2,
      pendingPackageCode: pendingInfo2 ? pendingInfo2.packageCode : '',
      pendingExpectedActivationDate: pendingInfo2 ? pendingInfo2.expectedActivationDate : '',
      monthCard: monthCard
    };
  } catch (error) {
    Logger.log('Error in renewStudent: ' + error.message);
    throw error;
  }
}

// determineTrainingType moved to utils.gs

// ✅ HÀM getStudentForPending - Tìm kiếm học viên để đăng ký chờ kích hoạt
function getStudentForPending(studentId, trainingType) {
  try {
    const id = studentId.trim().toUpperCase();
    const ss = getSpreadsheet();
    let sheetName = "";
    let row;
    const today = new Date();
    today.setHours(0, 0, 0, 0);

    // Ưu tiên xác định sheet theo mã HV nếu hợp lệ
    const isHVCode = /^AG\d{3}$/.test(id) || /^APT\d{3}$/.test(id);
    if (isHVCode) {
      sheetName = detectSheetName(id);
      const sheet = ss.getSheetByName(sheetName);
      if (!sheet) throw new Error(`❌ Không tìm thấy sheet: ${sheetName}`);
      
      const data = sheet.getDataRange().getValues();
      const headers = data[0];
      const idx = headers.reduce((a, h, i) => (a[String(h || '').trim()] = i, a), {});
      row = data.slice(1).find(r => (r[idx["Mã HV"]] + "").toUpperCase() === id);
      if (!row) throw new Error("❌ Không tìm thấy học viên.");

      const remainingSessions = parseInt(row[idx["Số buổi còn lại"]] || 0);
      const endDate = parseDate(row[idx["Ngày kết thúc"]]);
      // Chỉ coi là hết hạn khi ngày kết thúc < ngày hiện tại (không bao gồm ngày kết thúc)
    const todayOnly = new Date(today.getFullYear(), today.getMonth(), today.getDate());
    const endDateOnly = endDate ? new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate()) : null;
    const isExpired = remainingSessions <= 0 || (endDateOnly && endDateOnly < todayOnly);

      // Kiểm tra xem học viên đã có gói chờ kích hoạt chưa
      const eligibilityCheck = checkEligibleForPendingPackage(row[idx["Mã HV"]]);
      if (!eligibilityCheck.eligible) {
        return {
          status: "error",
          message: eligibilityCheck.message
        };
      }

      // Cho phép đăng ký chờ trong cả hai trường hợp:
      // 1. Học viên đã hết hạn (để gia hạn ngay)
      // 2. Học viên chưa hết hạn (để đăng ký trước và kích hoạt sau)
      let message = "";
      if (isExpired) {
        message = `Học viên ${row[idx["Họ tên"]]} đã hết hạn. Có thể đăng ký gói mới ngay lập tức.`;
      } else {
        message = `Học viên ${row[idx["Họ tên"]]} còn ${remainingSessions} buổi, hạn đến ${formatDate(endDate)}. Có thể đăng ký chờ để nhận ưu đãi và kích hoạt sau khi gói cũ hết hạn.`;
      }

      return {
        status: "success",
        studentId: row[idx["Mã HV"]],
        fullName: row[idx["Họ tên"]],
        phone: row[idx["SĐT"]],
        trainingType: sheetName === "HV_Gym_PT" ? "PT" : "NonPT",
        packageCode: row[idx["Gói đăng ký"]],
        startDate: formatDate(row[idx["Ngày bắt đầu"]]),
        endDate: formatDate(row[idx["Ngày kết thúc"]]),
        remainingSessions: remainingSessions,
        sheetName,
        isExpired: isExpired,
        canRegisterPending: true,
        message: message
      };
    }

    // Nếu không phải mã HV => tra theo trainingType được chọn
    sheetName = (trainingType === "PT") ? "HV_Gym_PT" : "HV_Gym_NonPT";
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) throw new Error(`❌ Không tìm thấy sheet: ${sheetName}`);

    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idx = headers.reduce((a, h, i) => (a[String(h).trim()] = i, a), {});
    const keyword = studentId.toLowerCase();
    const lastRowSheet = sheet.getLastRow();
    const lastColSheet = sheet.getLastColumn();
    const phoneTarget = normalizePhone10(studentId);
    if (!row && idx["SĐT"] !== undefined && phoneTarget && lastRowSheet > 1) {
      const phoneRange = sheet.getRange(2, idx["SĐT"] + 1, lastRowSheet - 1, 1);
      const foundPhone = phoneRange.createTextFinder(phoneTarget).matchCase(false).findNext();
      if (foundPhone) {
        const r = sheet.getRange(foundPhone.getRow(), 1, 1, lastColSheet).getValues()[0];
        row = r;
      }
    }
    if (!row && idx["Họ tên"] !== undefined && lastRowSheet > 1) {
      const nameRange = sheet.getRange(2, idx["Họ tên"] + 1, lastRowSheet - 1, 1);
      const foundName = nameRange.createTextFinder(studentId).matchCase(false).findNext();
      if (foundName) {
        const r = sheet.getRange(foundName.getRow(), 1, 1, lastColSheet).getValues()[0];
        row = r;
      }
    }
    if (!row) {
      row = data.slice(1).find(r => {
        const ma = (r[idx["Mã HV"]] + "").toLowerCase();
        const ten = (r[idx["Họ tên"]] + "").toLowerCase();
        const sdt = (r[idx["SĐT"]] + "").toLowerCase();
        return ma.includes(keyword) || ten.includes(keyword) || sdt.includes(keyword);
      });
    }

    if (!row) throw new Error("❌ Không tìm thấy học viên.");

    const remainingSessions = parseInt(row[idx["Số buổi còn lại"]] || 0);
    const endDate = parseDate(row[idx["Ngày kết thúc"]]);
    // Chỉ coi là hết hạn khi ngày kết thúc < ngày hiện tại (không bao gồm ngày kết thúc)
    const todayOnly = new Date(today.getFullYear(), today.getMonth(), today.getDate());
    const endDateOnly = endDate ? new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate()) : null;
    const isExpired = remainingSessions <= 0 || (endDateOnly && endDateOnly < todayOnly);

    // Kiểm tra xem học viên đã có gói chờ kích hoạt chưa
    const eligibilityCheck = checkEligibleForPendingPackage(row[idx["Mã HV"]]);
    if (!eligibilityCheck.eligible) {
      return {
        status: "error",
        message: eligibilityCheck.message
      };
    }

    // Cho phép đăng ký chờ trong cả hai trường hợp:
    // 1. Học viên đã hết hạn (để gia hạn ngay)
    // 2. Học viên chưa hết hạn (để đăng ký trước và kích hoạt sau)
    let message = "";
    if (isExpired) {
      message = `Học viên ${row[idx["Họ tên"]]} đã hết hạn. Có thể đăng ký gói mới ngay lập tức.`;
    } else {
      message = `Học viên ${row[idx["Họ tên"]]} còn ${remainingSessions} buổi, hạn đến ${formatDate(endDate)}. Có thể đăng ký chờ để nhận ưu đãi và kích hoạt sau khi gói cũ hết hạn.`;
    }

    return {
      status: "success",
      studentId: row[idx["Mã HV"]],
      fullName: row[idx["Họ tên"]],
      phone: row[idx["SĐT"]],
      trainingType: trainingType,
      packageCode: row[idx["Gói đăng ký"]],
      startDate: formatDate(row[idx["Ngày bắt đầu"]]),
      endDate: formatDate(row[idx["Ngày kết thúc"]]),
      remainingSessions: remainingSessions,
      sheetName,
      isExpired: isExpired,
      canRegisterPending: true,
      message: message
    };
  } catch (error) {
    Logger.log('Error in getStudentForPending: ' + error.message);
    return {
      status: "error",
      message: error.message
    };
  }
}

// ✅ HÀM renewStudent - ghi đầy đủ thông tin và xử lý ngày hợp lệ
function getMonthCardStatus(studentId, trainingType) {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName('TheThang');
    const defaultRes = { status: 'success', exists: false, remain: 0, endDate: '', state: '', isActive: false, shouldIssue: (trainingType || '').startsWith('PT') };
    if (!sheet) return defaultRes;
    const headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
    const idx = headers.reduce((a,h,i)=>(a[h]=i,a),{});
    if (idx['Mã HV'] === undefined) return defaultRes;

    const toDay = d => { const x = new Date(d); x.setHours(0,0,0,0); return x; };
    const parseEnd = v => {
      if (v instanceof Date && !isNaN(v)) return toDay(v);
      const s = String(v||'').trim(); if (!s) return null;
      const parts = s.split('/');
      if (parts.length === 3) {
        const y = parseInt(parts[2],10); const m = parseInt(parts[1],10)-1; const d0 = parseInt(parts[0],10);
        const tmp = new Date(y, m, d0); return isNaN(tmp) ? null : toDay(tmp);
      }
      return null;
    };
    const toInt = v => (typeof v === 'number') ? (v||0) : (parseInt(String(v||'').replace(/[^0-9]/g,''))||0);

    const targetId = String(studentId).toUpperCase().trim();
    const rows = sheet.getRange(2,1,sheet.getLastRow()-1,sheet.getLastColumn()).getValues();
    const today = toDay(new Date());

    let active=null, activeEnd=null; let pending=null, pendingEnd=null; let expired=null, expiredEnd=null;
    for (let i=0;i<rows.length;i++) {
      const r = rows[i];
      const idCell = String(r[idx['Mã HV']]||'').toUpperCase().trim();
      if (idCell !== targetId) continue;
      const state = String(r[idx['Trạng thái']]||'').trim();
      const remain = toInt(r[idx['Số buổi còn lại']]);
      const end = parseEnd(r[idx['Ngày kết thúc']]);
      if (state === 'Đang tập' && remain > 0 && end && end >= today) {
        if (!activeEnd || end > activeEnd) { active = r; activeEnd = end; }
      } else if (state === 'Chờ kích hoạt') {
        if (!pendingEnd || (end && end > pendingEnd)) { pending = r; pendingEnd = end; }
      } else {
        if (!expiredEnd || (end && end > expiredEnd)) { expired = r; expiredEnd = end; }
      }
    }

    if (active) {
      return { status: 'success', exists: true, remain: toInt(active[idx['Số buổi còn lại']]), startDate: String(active[idx['Ngày bắt đầu']]||''), endDate: String(active[idx['Ngày kết thúc']]||''), state: 'Đang tập', isActive: true, shouldIssue: false };
    }
    if (pending) {
      return { status: 'success', exists: true, remain: toInt(pending[idx['Số buổi còn lại']]), startDate: String(pending[idx['Ngày bắt đầu']]||''), endDate: String(pending[idx['Ngày kết thúc']]||''), state: 'Chờ kích hoạt', isActive: false, shouldIssue: false };
    }
    if (expired) {
      return { status: 'success', exists: true, remain: toInt(expired[idx['Số buổi còn lại']]), startDate: String(expired[idx['Ngày bắt đầu']]||''), endDate: String(expired[idx['Ngày kết thúc']]||''), state: 'Hết thẻ', isActive: false, shouldIssue: true };
    }
    return defaultRes;
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}


function renewStudent(data) {
  // Không khóa toàn bộ hàm; chỉ khóa ngắn lúc ghi
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(data.sheetName);
  if (!sheet) throw new Error(`Sheet ${data.sheetName} không tồn tại.`);

  let all = sheet.getDataRange().getValues();
  let headers = all[0];
  let idx = headers.reduce((a, h, i) => (a[h] = i, a), {});
  let rowIndex = all.findIndex(r => (r[idx["Mã HV"]] + "") === data.studentId);

  // Hỗ trợ chuyển đổi hình thức: nếu không tìm thấy ở sheet đã chọn, thử tìm ở sheet đối ứng
  if (rowIndex < 1) {
    const altSheetName = (data.sheetName === 'HV_Gym_PT') ? 'HV_Gym_NonPT' : 'HV_Gym_PT';
    const altSheet = ss.getSheetByName(altSheetName);
    if (altSheet) {
      const altAll = altSheet.getDataRange().getValues();
      const altHeaders = altAll[0];
      const altIdx = altHeaders.reduce((a,h,i)=>(a[h]=i,a),{});
      const altRowIndex = altAll.findIndex(r => (r[altIdx['Mã HV']] + '') === data.studentId);
      if (altRowIndex > 0) {
        sheet = altSheet; all = altAll; headers = altHeaders; idx = altIdx; rowIndex = altRowIndex;
      }
    }
  }
  if (rowIndex < 1) throw new Error("Không tìm thấy học viên.");

  const old = all[rowIndex];
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const startDate = parseDate(data.startDate);

  if (!startDate || isNaN(startDate.getTime())) {
    throw new Error("❌ Ngày bắt đầu không hợp lệ.");
  }

  let newSessions = parseInt(data.sessions);
  
  // Bảo lưu số buổi còn lại cho gói PT nếu đã hết hạn
  const currentRemainingSessions = parseInt(old[idx["Số buổi còn lại"]] || 0);
  if (data.trainingType && data.trainingType.startsWith('PT') && currentRemainingSessions > 0) {
    newSessions += currentRemainingSessions;
    console.log(`Bảo lưu ${currentRemainingSessions} buổi PT còn lại từ gói cũ`);
  }
  
  // Tính ngày kết thúc sử dụng hàm tinhNgayKetThucTuGoi (không bảo lưu ngày)
  let endDate = tinhNgayKetThucTuGoi(data.packageCode, startDate);
  if (!endDate) throw new Error('Không thể tính ngày kết thúc cho gói ' + data.packageCode);
  
  let price = parseInt(String(data.price || '0').replace(/[^0-9]/g, '')) || 0;
  
  // Lấy thông tin gói để lấy số tháng
  const packageSheet = ss.getSheetByName(SHEET_NAMES.PACKAGES);
  const packages = packageSheet.getDataRange().getValues();
  const pkgHeaders = packages[0];
  const pkgIdx = pkgHeaders.reduce((a,h,i)=>(a[String(h || '').trim()]=i,a),{});
  const selectedPackage = packages.find(p => p[pkgIdx['Mã gói']] === data.packageCode);
  const months = parseInt(selectedPackage[pkgIdx['Số tháng']]) || 1;
  
  // Apply promotion nếu active - xác định hình thức tập chính xác
  let promotionTrainingType = determineTrainingType(data.trainingType, data.packageCode);
  
  console.log(`Renew student (renewStudent.gs) - Gói: ${data.packageCode}, Loại: ${promotionTrainingType}`);
  const promoDetails = applyPromotion(data.packageCode, price, promotionTrainingType, data.groupSize || 1, months);
  
  if (promoDetails.applied) {
    console.log(`Áp dụng khuyến mãi: ${promoDetails.description}`);
  }
  
  // Áp dụng giảm giá linh hoạt
  let discountAmount = parseFloat(data.discountAmount || 0);
  let discountPercent = parseFloat(data.discountPercent || 0);
  
  if (discountAmount > 0) {
    price = Math.max(0, price - discountAmount);
  } else if (discountPercent > 0) {
    price = Math.max(0, price * (1 - discountPercent / 100));
  }
  
  let promotionNotes = '';
  if (promoDetails.applied) {
    price = promoDetails.finalPrice;
    
    // Áp dụng lại giảm giá sau khi áp dụng khuyến mãi
    if (discountAmount > 0) {
      price = Math.max(0, price - discountAmount);
    } else if (discountPercent > 0) {
      price = Math.max(0, price * (1 - discountPercent / 100));
    }
    
    // Xử lý khuyến mãi cho NonPT (cộng buổi tập)
    if (promoDetails.bonusSessions > 0) {
      newSessions += promoDetails.bonusSessions;
      // Cộng thêm số ngày tương ứng với số buổi bonus
      endDate.setDate(endDate.getDate() + promoDetails.bonusSessions);
    }
    
    // Sử dụng nội dung chi tiết từ cột CT khuyến mãi thay vì tạo ghi chú đơn giản
    if (promoDetails.description && promoDetails.description !== 'Không có khuyến mãi') {
      promotionNotes = `KM: ${promoDetails.description}`;
    }
  }
  
  // Thêm ghi chú về giảm giá
  if (discountAmount > 0) {
    promotionNotes += (promotionNotes ? ' | ' : '') + `Giảm giá: ${discountAmount.toLocaleString('vi-VN')} VNĐ`;
  } else if (discountPercent > 0) {
    promotionNotes += (promotionNotes ? ' | ' : '') + `Giảm giá: ${discountPercent}%`;
  }
  
  if (promotionNotes) {
    data.notes = (data.notes || '') + ` | ${promotionNotes}`;
  }

  // Thêm ghi chú về bảo lưu buổi PT
  if (data.trainingType && data.trainingType.startsWith('PT') && currentRemainingSessions > 0) {
    const preserveNote = `Bảo lưu ${currentRemainingSessions} buổi PT từ gói cũ`;
    data.notes = data.notes ? `${data.notes} | ${preserveNote}` : preserveNote;
  }

  // ✅ Khóa ngắn lúc ghi để tránh tranh chấp
  // const docLock = LockService.getDocumentLock();
  const docLock = LockService.getScriptLock();
  if (!docLock.tryLock(5000)) {
    throw new Error('⏳ Hệ thống đang xử lý tác vụ tự động. Vui lòng thử lại sau vài giây.');
  }
  try {
    let range;
    // Cập nhật/Chuyển đổi vào sheet học viên
    const targetSheetName = (data.trainingType && data.trainingType.startsWith('PT')) ? 'HV_Gym_PT' : 'HV_Gym_NonPT';
    if (sheet.getName() !== targetSheetName) {
      // Chuyển đổi hình thức: tạo bản ghi mới ở sheet đích với mã mới
      const dest = ss.getSheetByName(targetSheetName);
      if (!dest) throw new Error(`Sheet ${targetSheetName} không tồn tại.`);
      const dHeaders = dest.getRange(1,1,1,dest.getLastColumn()).getValues()[0];
      const dIdx = dHeaders.reduce((a,h,i)=>(a[h]=i,a),{});
      // Tạo mã mới theo prefix
      const prefix = targetSheetName === 'HV_Gym_PT' ? 'APT' : 'AG';
      const existingIds = dest.getDataRange().getValues().slice(1).map(r => r[dIdx['Mã HV']]);
      let seq = 1, newId;
      do { newId = prefix + seq.toString().padStart(3,'0'); seq++; } while (existingIds.includes(newId));
      data.studentId = newId;
      // Append row rỗng rồi set các cột cần thiết
      dest.appendRow(new Array(dHeaders.length).fill(''));
      const dRow = dest.getLastRow();
      if (dIdx['STT'] !== undefined) dest.getRange(dRow, dIdx['STT']+1).setValue(dRow-1);
      dest.getRange(dRow, dIdx['Mã HV']+1).setValue(newId);
      dest.getRange(dRow, dIdx['Họ tên']+1).setValue(old[idx['Họ tên']]);
      if (dIdx['Mã PT'] !== undefined) dest.getRange(dRow, dIdx['Mã PT']+1).setValue(data.ptCode || '');
      dest.getRange(dRow, dIdx['Gói đăng ký']+1).setValue(data.packageCode);
      dest.getRange(dRow, dIdx['Số buổi ĐK']+1).setValue(newSessions);
      dest.getRange(dRow, dIdx['Số buổi còn lại']+1).setValue(newSessions);
      dest.getRange(dRow, dIdx['Ngày bắt đầu']+1).setValue(Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'));
      dest.getRange(dRow, dIdx['Ngày kết thúc']+1).setValue(Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'));
      if (dIdx['Trạng thái'] !== undefined) dest.getRange(dRow, dIdx['Trạng thái']+1).setValue('Đang tập');
      if (dIdx['Ngày gia hạn gần nhất'] !== undefined) dest.getRange(dRow, dIdx['Ngày gia hạn gần nhất']+1).setValue(new Date());
      if (dIdx['Giá tiền'] !== undefined) dest.getRange(dRow, dIdx['Giá tiền']+1).setValue(price);
      if (dIdx['Thanh toán'] !== undefined) dest.getRange(dRow, dIdx['Thanh toán']+1).setValue(data.paymentStatus);
      if (dIdx['Ghi chú'] !== undefined) dest.getRange(dRow, dIdx['Ghi chú']+1).setValue((data.notes||'') + ' | Chuyển đổi hình thức');
      sheet = dest; headers = dHeaders; idx = dIdx; rowIndex = dRow-1;
      range = sheet.getRange(rowIndex + 1, 1, 1, sheet.getLastColumn());
    } else {
      range = sheet.getRange(rowIndex + 1, 1, 1, sheet.getLastColumn());
      range.getCell(1, idx["Gói đăng ký"] + 1).setValue(data.packageCode);
      range.getCell(1, idx["Ngày bắt đầu"] + 1).setValue(Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'));
      range.getCell(1, idx["Ngày kết thúc"] + 1).setValue(Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'));
      range.getCell(1, idx["Số buổi ĐK"] + 1).setValue(newSessions);
      range.getCell(1, idx["Số buổi còn lại"] + 1).setValue(newSessions);
      range.getCell(1, idx["Thanh toán"] + 1).setValue(data.paymentStatus);
      range.getCell(1, idx["Ghi chú"] + 1).setValue(data.notes || "");
      range.getCell(1, idx["Ngày gia hạn gần nhất"] + 1).setValue(Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy'));
      range.getCell(1, idx["Giá tiền"] + 1).setValue(price);
    }

    const pkg = (data.packageCode || '').toString();
    const isGroup = pkg.includes('PT2:1') || pkg.includes('PT3:1');
    const autoMarker = isGroup ? generatePTGroupId(pkg) : '';
    const finalGroupMarker = data.ptGroupId || autoMarker;
    if (idx["Mã nhóm PT"] !== undefined) {
      if (data.trainingType === 'PT2:1' || data.trainingType === 'PT3:1') {
        const capacity = data.trainingType === 'PT2:1' ? 2 : 3;
        if (data.ptGroupId) {
          const ptSheet = ss.getSheetByName('HV_Gym_PT');
          if (ptSheet) {
            const pData = ptSheet.getDataRange().getValues();
            const pHeaders = pData[0];
            const pIdx = pHeaders.reduce((a,h,i)=>(a[h]=i,a),{});
            const count = pData.slice(1).filter(r => String(r[pIdx['Mã nhóm PT']]||'') === data.ptGroupId && String(r[pIdx['Gói đăng ký']]||'').includes(data.trainingType) && String(r[pIdx['Trạng thái']]||'') === 'Đang tập').length;
            if (count >= capacity) throw new Error('Nhóm PT đã đủ số lượng');
          }
        }
      }
      sheet.getRange(rowIndex + 1, idx["Mã nhóm PT"] + 1).setValue("");
    }

    // Cập nhật trường Người giới thiệu/tư vấn nếu có
    if (idx["Người giới thiệu/tư vấn"] !== undefined && data.referrer) {
      range.getCell(1, idx["Người giới thiệu/tư vấn"] + 1).setValue(data.referrer);
    }

    if (idx["Trạng thái"] !== undefined) {
      range.getCell(1, idx["Trạng thái"] + 1).setValue("Đang tập");
    }
    if (idx["Mã PT"] !== undefined && data.ptCode) {
      range.getCell(1, idx["Mã PT"] + 1).setValue(data.ptCode);
    }

    // ✅ Ghi lịch sử
    const history = ss.getSheetByName("LichSuDangKy");
    const historyData = history.getDataRange().getValues();
    const existingRegistrations = historyData.slice(1).filter(r => String(r[2]) === data.studentId).length;
    const registrationType = `Gia hạn lần ${existingRegistrations + 1}`;
    const pkg2 = (data.packageCode || '').toString();
    const isGroup2 = pkg2.includes('PT2:1') || pkg2.includes('PT3:1');
    const autoMarker2 = isGroup2 ? generatePTGroupId(pkg2) : '';
    const groupMarker2 = data.ptGroupId || autoMarker2;
    
    const historyHeaders = history.getRange(1, 1, 1, history.getLastColumn()).getValues()[0];
    const historyMap = {
      'STT': history.getLastRow(),
      'Thời gian': formatDateTime(new Date()),
      'Mã HV': data.studentId,
      'Họ tên': old[idx["Họ tên"]],
      'Hình thức tập': data.trainingType && data.trainingType.startsWith('PT') ? 'Tập có HLV' : 'Tự tập',
      'Gói': data.packageCode,
      'Mã PT': data.ptCode || '',
      'Số buổi': newSessions,
      'Giá tiền': price,
      'Ngày bắt đầu': formatDate(startDate),
      'Ngày kết thúc': formatDate(endDate),
      'Đăng ký (Mới/ Gia hạn/Chờ kích hoạt)': (sheet.getName() !== data.sheetName ? 'Chuyển đổi & Gia hạn' : registrationType),
      'Ghi chú': data.notes || "",
      'Người giới thiệu': data.referrer || "",
      'Mã nhóm PT': groupMarker2
    };
    history.appendRow(createRowFromMap(historyHeaders, historyMap));
    const lastRow = history.getLastRow();
    history.getRange(lastRow, 1).setValue(lastRow - 1);

    // Định dạng lại cột "Giá tiền" trong LichSuDangKy (dùng tiện ích chung)
    const hH = history.getRange(1,1,1,history.getLastColumn()).getValues()[0];
    const hC = hH.indexOf('Giá tiền') + 1; const hR = history.getLastRow();
    if (hC>0 && hR>1) { try{ const cell = history.getRange(hR, hC); if (!cell.getDataValidation()) cell.setNumberFormat('#,##0'); } catch(e){} }

    // Phát hành thẻ tháng cho học viên PT khi gia hạn và ghi bổ sung doanh thu thẻ
    let monthCardCreated = false;
    let monthCardPriceComputed = 0;
    try {
      const shouldCheckMonthCard = (data.issueMonthCard === true);
      const monthCardAction = String(data.monthCardAction || '').trim() || 'renewOrPending';
      if (shouldCheckMonthCard && monthCardAction !== 'none') {
        let cardSheet = ss.getSheetByName('TheThang');
        if (!cardSheet) {
          cardSheet = ss.insertSheet('TheThang');
          cardSheet.getRange(1,1,1,15).setValues([[
            'STT','Mã HV','Họ tên','Gói đăng ký','Số buổi ĐK','Số buổi còn lại','Ngày bắt đầu','Ngày kết thúc','Trạng thái','Ngày gia hạn gần nhất','Ngày check-in gần nhất','Giá tiền','Thanh toán','Ghi chú'
          ]]);
        }
        const monthCardSessions = 26;
        const monthCardDurationDays = 30;
        const baseCardPrice = getMonthCardPrice(data.monthCardSegment);
        const discountPercentMC = Number(data.discountPercent||0);
        let monthCardPrice = Math.max(0, baseCardPrice - Math.round(baseCardPrice * (discountPercentMC/100)));
        monthCardPriceComputed = monthCardPrice;
        const todayOnly = new Date(today.getFullYear(), today.getMonth(), today.getDate());
        const cardDataAll = cardSheet.getDataRange().getValues();
        const cHeadersAll = cardDataAll[0].map(h => String(h).trim());
        const cIdxAll = cHeadersAll.reduce((a,h,i)=>(a[h]=i,a),{});
        const targetIdUpper = String(data.studentId).toUpperCase().trim();
        let activeRowIndex = null;
        let activeEnd = null;
        let pendingRowIndex = null;
        for (let i = 1; i < cardDataAll.length; i++) {
          const r = cardDataAll[i];
          const idCell = String(r[cIdxAll['Mã HV']] || '').toUpperCase().trim();
          if (idCell !== targetIdUpper) continue;
          const state = String(r[cIdxAll['Trạng thái']] || '').trim();
          const remain = parseInt(String(r[cIdxAll['Số buổi còn lại']] || '0').replace(/[^0-9]/g,''), 10) || 0;
          const endTmp = parseDate(r[cIdxAll['Ngày kết thúc']]);
          const endD = endTmp && !isNaN(endTmp) ? new Date(endTmp.getFullYear(), endTmp.getMonth(), endTmp.getDate()) : null;
          if (state === 'Đang tập' && remain > 0 && endD && endD >= todayOnly) {
            if (!activeEnd || endD > activeEnd) { activeEnd = endD; activeRowIndex = i + 1; }
          } else if (state === 'Chờ kích hoạt') {
            pendingRowIndex = i + 1;
          }
        }

        if (monthCardAction === 'pendingIfNeeded') {
          if (!activeEnd || !(activeEnd < endDate)) {
            monthCardPriceComputed = 0;
          } else if (pendingRowIndex) {
            monthCardPriceComputed = 0;
          } else {
            const cardStart = new Date(activeEnd);
            cardStart.setDate(cardStart.getDate() + 1);
            cardStart.setHours(0,0,0,0);
            const cardEnd = new Date(cardStart); cardEnd.setDate(cardEnd.getDate() + monthCardDurationDays - 1);
            const statusStr = 'Chờ kích hoạt';
            const cardHeaders = cardSheet.getRange(1, 1, 1, cardSheet.getLastColumn()).getValues()[0];
            const cardMap = {
              'STT': cardSheet.getLastRow(),
              'Mã HV': targetIdUpper,
              'Họ tên': old[idx["Họ tên"]],
              'Gói đăng ký': 'TheThang:26',
              'Số buổi ĐK': monthCardSessions,
              'Số buổi còn lại': monthCardSessions,
              'Ngày bắt đầu': formatDate(cardStart),
              'Ngày kết thúc': formatDate(cardEnd),
              'Trạng thái': statusStr,
              'Ngày gia hạn gần nhất': formatDate(new Date()),
              'Ngày check-in gần nhất': '',
              'Giá tiền': monthCardPrice,
              'Thanh toán': data.paymentStatus || 'Đã thanh toán',
              'Ghi chú': 'Đăng ký chờ thẻ tháng'
            };
            cardSheet.appendRow(createRowFromMap(cardHeaders, cardMap));
            const lastCardRow = cardSheet.getLastRow();
            if (cIdxAll['STT'] !== undefined) cardSheet.getRange(lastCardRow, cIdxAll['STT'] + 1).setValue(lastCardRow - 1);
            updateColor(cardSheet, lastCardRow, monthCardSessions, cardEnd);
            monthCardCreated = true;

            const mcCount = computeMonthCardRenewalCount(data.studentId);
            const historyHeaders2 = history.getRange(1, 1, 1, history.getLastColumn()).getValues()[0];
            const historyMap2 = {
              'STT': history.getLastRow(),
              'Thời gian': formatDateTime(new Date()),
              'Mã HV': targetIdUpper,
              'Họ tên': old[idx["Họ tên"]],
              'Hình thức tập': 'Tập có HLV',
              'Gói': 'TheThang:26',
              'Mã PT': '',
              'Số buổi': monthCardSessions,
              'Giá tiền': monthCardPrice,
              'Ngày bắt đầu': formatDate(cardStart),
              'Ngày kết thúc': formatDate(cardEnd),
              'Đăng ký (Mới/ Gia hạn/Chờ kích hoạt)': `Chờ kích hoạt thẻ lần ${mcCount + 1}`,
              'Ngày kích hoạt dự kiến': formatDate(cardStart),
              'Ghi chú': `Kèm gói PT; đối tượng: ${data.monthCardSegment === 'chungCu' ? 'Chung cư' : 'Ngoài chung cư'}; Giảm: 0 + ${discountPercentMC || 0}%`,
              'Người giới thiệu': data.referrer || "",
              'Mã nhóm PT': ''
            };
            history.appendRow(createRowFromMap(historyHeaders2, historyMap2));
            const lastHistoryRow2 = history.getLastRow();
            history.getRange(lastHistoryRow2, 1).setValue(lastHistoryRow2 - 1);
            const hH2 = history.getRange(1,1,1,history.getLastColumn()).getValues()[0];
            const hC2 = hH2.indexOf('Giá tiền') + 1; const hR2 = history.getLastRow();
            if (hC2>0 && hR2>1) { try{ const cell = history.getRange(hR2, hC2); if (!cell.getDataValidation()) cell.setNumberFormat('#,##0'); } catch(e){} }
          }
        } else {
          let cardStart = new Date(startDate);
          cardStart.setHours(0,0,0,0);
          if (activeEnd && cardStart <= activeEnd) {
            cardStart = new Date(activeEnd);
            cardStart.setDate(cardStart.getDate() + 1);
            cardStart.setHours(0,0,0,0);
          }
          if (!activeEnd && cardStart > todayOnly) {
            cardStart = new Date(todayOnly);
            cardStart.setHours(0,0,0,0);
          }
          const isPending = !!activeEnd && cardStart > todayOnly;
          const statusStr = isPending ? 'Chờ kích hoạt' : 'Đang tập';
          const cardEnd = new Date(cardStart); cardEnd.setDate(cardEnd.getDate() + monthCardDurationDays - 1);

          const cHeaders = cardSheet.getRange(1,1,1,cardSheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
          const cIdx = cHeaders.reduce((a,h,i)=>(a[h]=i,a),{});

          let targetRowIndex = null;
          if (isPending) {
            targetRowIndex = pendingRowIndex || null;
          } else {
            targetRowIndex = activeRowIndex || null;
          }

          if (targetRowIndex && !(isPending && !!activeRowIndex && !pendingRowIndex)) {
            const r = cardSheet.getRange(targetRowIndex,1,1,cardSheet.getLastColumn());
            r.getCell(1, cIdx['Họ tên']+1).setValue(old[idx['Họ tên']]);
            r.getCell(1, cIdx['Gói đăng ký']+1).setValue('TheThang:26');
            r.getCell(1, cIdx['Số buổi ĐK']+1).setValue(monthCardSessions);
            r.getCell(1, cIdx['Số buổi còn lại']+1).setValue(monthCardSessions);
            r.getCell(1, cIdx['Ngày bắt đầu']+1).setValue(Utilities.formatDate(cardStart, 'GMT+7', 'dd/MM/yyyy'));
            r.getCell(1, cIdx['Ngày kết thúc']+1).setValue(Utilities.formatDate(cardEnd, 'GMT+7', 'dd/MM/yyyy'));
            r.getCell(1, cIdx['Trạng thái']+1).setValue(statusStr);
            r.getCell(1, cIdx['Ngày gia hạn gần nhất']+1).setValue(Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy'));
            r.getCell(1, cIdx['Giá tiền']+1).setValue(monthCardPrice);
            r.getCell(1, cIdx['Thanh toán']+1).setValue(data.paymentStatus || 'Đã thanh toán');
            r.getCell(1, cIdx['Ghi chú']+1).setValue(isPending ? 'Đăng ký chờ thẻ tháng' : 'Phát hành thẻ tháng');
            if (cIdx['STT'] !== undefined) cardSheet.getRange(targetRowIndex, cIdx['STT']+1).setValue(targetRowIndex-1);
            updateColor(cardSheet, targetRowIndex, monthCardSessions, cardEnd);
            monthCardCreated = true;
          } else {
            const cardHeaders = cardSheet.getRange(1, 1, 1, cardSheet.getLastColumn()).getValues()[0];
            const cardMap = {
              'STT': cardSheet.getLastRow(),
              'Mã HV': targetIdUpper,
              'Họ tên': old[idx["Họ tên"]],
              'Gói đăng ký': 'TheThang:26',
              'Số buổi ĐK': monthCardSessions,
              'Số buổi còn lại': monthCardSessions,
              'Ngày bắt đầu': formatDate(cardStart),
              'Ngày kết thúc': formatDate(cardEnd),
              'Trạng thái': statusStr,
              'Ngày gia hạn gần nhất': formatDate(new Date()),
              'Ngày check-in gần nhất': '',
              'Giá tiền': monthCardPrice,
              'Thanh toán': data.paymentStatus || 'Đã thanh toán',
              'Ghi chú': isPending ? 'Đăng ký chờ thẻ tháng' : 'Phát hành thẻ tháng'
            };
            cardSheet.appendRow(createRowFromMap(cardHeaders, cardMap));
            const lastCardRow = cardSheet.getLastRow();
            updateColor(cardSheet, lastCardRow, monthCardSessions, cardEnd);
            monthCardCreated = true;
          }

          const cH = cardSheet.getRange(1,1,1,cardSheet.getLastColumn()).getValues()[0];
          const cC = cH.indexOf('Giá tiền') + 1; const cR = cardSheet.getLastRow();
          if (cC>0 && cR>1) { try{ const cell = cardSheet.getRange(cR, cC); if (!cell.getDataValidation()) cell.setNumberFormat('#,##0'); } catch(e){} }

          if (monthCardCreated) {
            const mcCount = computeMonthCardRenewalCount(data.studentId);
            const regLabel2 = isPending ? (`Chờ kích hoạt thẻ lần ${mcCount + 1}`) : (`Gia hạn thẻ lần ${mcCount + 1}`);
            const historyHeaders2 = history.getRange(1, 1, 1, history.getLastColumn()).getValues()[0];
            const historyMap2 = {
              'STT': history.getLastRow(),
              'Thời gian': formatDateTime(new Date()),
              'Mã HV': targetIdUpper,
              'Họ tên': old[idx["Họ tên"]],
              'Hình thức tập': 'Tập có HLV',
              'Gói': 'TheThang:26',
              'Mã PT': '',
              'Số buổi': monthCardSessions,
              'Giá tiền': monthCardPrice,
              'Ngày bắt đầu': formatDate(cardStart),
              'Ngày kết thúc': formatDate(cardEnd),
              'Đăng ký (Mới/ Gia hạn/Chờ kích hoạt)': regLabel2,
              'Ngày kích hoạt dự kiến': isPending ? formatDate(cardStart) : "",
              'Ghi chú': `Kèm gói PT; đối tượng: ${data.monthCardSegment === 'chungCu' ? 'Chung cư' : 'Ngoài chung cư'}; Giảm: 0 + ${discountPercentMC || 0}%`,
              'Người giới thiệu': data.referrer || "",
              'Mã nhóm PT': ''
            };
            history.appendRow(createRowFromMap(historyHeaders2, historyMap2));
            const lastHistoryRow2 = history.getLastRow();
            history.getRange(lastHistoryRow2, 1).setValue(lastHistoryRow2 - 1);
            const hH2 = history.getRange(1,1,1,history.getLastColumn()).getValues()[0];
            const hC2 = hH2.indexOf('Giá tiền') + 1; const hR2 = history.getLastRow();
            if (hC2>0 && hR2>1) { try{ const cell = history.getRange(hR2, hC2); if (!cell.getDataValidation()) cell.setNumberFormat('#,##0'); } catch(e){} }
          } else {
            monthCardPriceComputed = 0;
          }
        }
      }
    } catch (e) {
      // Bỏ qua lỗi phát hành thẻ tháng để không ảnh hưởng luồng gia hạn
      monthCardCreated = false;
      monthCardPriceComputed = 0;
    }

    // Định dạng cột SĐT của sheet học viên là text để giữ số 0 đầu
    const sH = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
    const sC = sH.indexOf('SĐT') + 1; const sR = rowIndex + 1;
    if (sC>0 && sR>1) { try{ const cell = sheet.getRange(sR, sC); if (!cell.getDataValidation()) cell.setNumberFormat('@'); } catch(e){} }

    // ✅ Reset màu về xen kẽ (normal) sau gia hạn
    const sheetRow = rowIndex + 1;
    const isEvenRow = sheetRow % 2 === 0;
    range.setBackground(isEvenRow ? '#ffffff' : '#f6f8f9')
         .setFontColor('#000000');
  } finally {
    try { docLock.releaseLock(); } catch (e) {}
  }

  // Lấy thông tin HLV nếu có
  let ptName = '';
  if (data.ptCode) {
    const ptSheet = ss.getSheetByName('DS_PT');
    if (ptSheet) {
      const ptData = ptSheet.getDataRange().getValues();
      const ptRow = ptData.find(row => row[1] === data.ptCode);
      if (ptRow) {
        ptName = ptRow[2] || '';
      }
    }
  }

  const monthCardPriceNum = monthCardCreated ? Number(monthCardPriceComputed || 0) : 0;
  const totalPriceNum = Number(price) + Number(monthCardPriceNum);
  try {
    appendRevenueTransaction({
      group: 'Gia hạn',
      type: data.trainingType && data.trainingType.startsWith('PT') ? 'Gói PT' : 'Gói NonPT',
      description: `${data.studentId} - ${old[idx["Họ tên"]]} - ${data.packageCode}${monthCardPriceNum ? ' + Thẻ tháng' : ''}`,
      quantity: 1,
      unitPrice: totalPriceNum,
      paymentMethod: data.paymentMethod || 'Tiền mặt',
      paymentStatus: data.paymentStatus || 'Đã thanh toán',
      cashPaid: data.cashPaid || 0,
      transferPaid: data.transferPaid || 0,
      staff: data.staff || 'Lễ tân',
      notes: `${monthCardPriceNum ? `Gói: ${Number(price).toLocaleString('vi-VN')}đ; Thẻ: ${Number(monthCardPriceNum).toLocaleString('vi-VN')}đ` : `Gói: ${Number(price).toLocaleString('vi-VN')}đ`}${data.notes ? ` | ${data.notes}` : ''}`
    });
  } catch (e) {}
  return {
    status: "success",
    studentId: data.studentId,
    fullName: old[idx["Họ tên"]],
    phone: old[idx["SĐT"]],
    packageCode: data.packageCode,
    price: price,
    monthCardPrice: monthCardPriceNum,
    totalPrice: totalPriceNum,
    startDate: formatDate(startDate),
    endDate: formatDate(endDate),
    ptCode: data.ptCode || '',
    ptName: ptName,
    preservedSessions: (data.trainingType && data.trainingType.startsWith('PT')) ? currentRemainingSessions : 0,
    promotion: promoDetails,
    discountPercent: data.discountPercent || 0,
    discountAmount: data.discountAmount || 0
  };
}
