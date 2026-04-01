// pendingPackage.gs - Xử lý tính năng đăng ký gói tập chờ kích hoạt

/**
 * Hàm đăng ký gói tập chờ kích hoạt
 * @param {Object} data - Dữ liệu đăng ký gói tập
 * @return {Object} - Kết quả đăng ký
 */
function registerPendingPackage(data) {
  try {
    // Không khóa toàn bộ hàm; chỉ khóa ngắn lúc ghi
    
    // Lấy thông tin học viên
    const ss = getSpreadsheet();
    const sheetName = data.trainingType === 'NonPT' ? 'HV_Gym_NonPT' : 'HV_Gym_PT';
    const studentSheet = ss.getSheetByName(sheetName);
    const studentData = studentSheet.getDataRange().getValues();
    const headers = studentData[0];
    const idx = headers.reduce((a, h, i) => (a[String(h || '').trim()] = i, a), {});
    
    // Tìm học viên theo mã
    const studentRow = studentData.find(row => row[idx['Mã HV']] === data.studentId);
    if (!studentRow) throw new Error('Không tìm thấy học viên với mã ' + data.studentId);
    
    // Kiểm tra xem học viên đã có gói chờ kích hoạt chưa trong LichSuDangKy
    const historySheet = ss.getSheetByName('LichSuDangKy');
    const historyData = historySheet.getDataRange().getValues();
    const existingPending = historyData.slice(1).find(row => 
      row[2] === data.studentId && row[11] === 'Chờ kích hoạt'
    );
    
    if (existingPending) {
      const pendingPackageCode = existingPending[5];
      const expectedActivation = existingPending[12];
      const expectedStr = expectedActivation instanceof Date 
        ? Utilities.formatDate(expectedActivation, 'GMT+7', 'dd/MM/yyyy') 
        : (expectedActivation || 'N/A');
      throw new Error(`Học viên đã đăng ký gói chờ (${pendingPackageCode}). Ngày kích hoạt dự kiến: ${expectedStr}. Không cần đăng ký thêm.`);
    }
    
    // Lấy thông tin gói tập
    const packageSheet = ss.getSheetByName(SHEET_NAMES.PACKAGES);
    const packages = packageSheet.getDataRange().getValues();
    const pkgHeaders = packages[0];
    const pkgIdx = pkgHeaders.reduce((a,h,i)=>(a[String(h || '').trim()]=i,a),{});
    const selectedPackage = packages.find(p => p[pkgIdx['Mã gói']] === data.packageCode);
    if (!selectedPackage) throw new Error('Gói ' + data.packageCode + ' không tồn tại');
    
    let sessions = parseInt(data.sessions) || parseInt(selectedPackage[pkgIdx['Số buổi']]) || 0;
    let priceValue = parseInt(String(data.price || '0').replace(/[^0-9]/g, '')) || 0;
    
    // Lấy số tháng từ gói
    const months = parseInt(selectedPackage[pkgIdx['Số tháng']]) || 1;
    
    // Apply flexible discount logic first (chỉ áp dụng 1 loại)
    let promotionNotes = '';
    
    // Apply discount amount (fixed amount)
    if (data.discountAmount && parseInt(data.discountAmount) > 0) {
      const discountValue = parseInt(data.discountAmount);
      priceValue = Math.max(0, priceValue - discountValue);
      promotionNotes += `Giảm giá: ${discountValue.toLocaleString()} VNĐ`;
    } else if (data.discountPercent && parseFloat(data.discountPercent) > 0) {
      // Apply discount percentage
      const discountPercent = parseFloat(data.discountPercent);
      const discountValue = Math.round(priceValue * discountPercent / 100);
      priceValue = Math.max(0, priceValue - discountValue);
      promotionNotes += `Giảm giá: ${discountPercent}% (${discountValue.toLocaleString()} VNĐ)`;
    }

    // Apply promotion nếu active - xác định hình thức tập chính xác
    let promotionTrainingType = determineTrainingType(data.trainingType, data.packageCode);
    
    console.log(`Pending package - Gói: ${data.packageCode}, Loại: ${promotionTrainingType}`);
    const promoDetails = applyPromotion(data.packageCode, priceValue, promotionTrainingType, data.groupSize || 1, months);
    
    if (promoDetails.applied) {
      console.log(`Áp dụng khuyến mãi: ${promoDetails.description}`);
    }
    if (promoDetails.applied) {
      priceValue = promoDetails.finalPrice;
      
      // Xử lý khuyến mãi cho NonPT (cộng buổi tập)
      if (promoDetails.bonusSessions > 0) {
        sessions += promoDetails.bonusSessions;
      }
      
      // Sử dụng nội dung chi tiết từ cột CT khuyến mãi thay vì tạo ghi chú đơn giản
      if (promoDetails.description && promoDetails.description !== 'Không có khuyến mãi') {
        if (promotionNotes) promotionNotes += ' | ';
        promotionNotes += `KM: ${promoDetails.description}`;
      }
      // Note: endDate và additional loop sẽ apply khi activate, vì pending không tính endDate lúc này
    }
    
      // Combine promotion notes with existing notes
    if (promotionNotes) {
      data.notes = data.notes ? `${data.notes} | ${promotionNotes}` : promotionNotes;
    }

    // Calculate Month Card Price if applicable (PT only for now based on logic)
    let monthCardPriceComputed = 0;
    let monthCardInfo = null;
    let mcMarker = '';
    if (data.trainingType && data.trainingType.startsWith('PT') && data.issueMonthCard === true) {
        const baseCardPrice = getMonthCardPrice(data.monthCardSegment || 'chungCu');
        const discountPercentMC = Number(data.discountPercent||0);
        monthCardPriceComputed = Math.max(0, baseCardPrice - Math.round(baseCardPrice * (discountPercentMC/100)));
        
        monthCardInfo = {
            segment: data.monthCardSegment || 'chungCu',
            price: monthCardPriceComputed,
            discountAmount: 0,
            discountPercent: discountPercentMC,
            paymentStatus: data.paymentStatus || 'Đã thanh toán'
        };
        
        // Prepare marker but do not append to visible notes
        mcMarker = `[MC_PENDING:${JSON.stringify(monthCardInfo)}]`;
    }
    
    // Tính ngày kích hoạt dự kiến (sau 1 ngày kết thúc gói cũ)
    const currentEndDate = parseDate(studentRow[idx['Ngày kết thúc']]);
    const activationDate = new Date(currentEndDate);
    activationDate.setDate(activationDate.getDate() + 1);
    
    // Thêm dữ liệu vào LichSuDangKy với trạng thái "Chờ kích hoạt" (khóa ngắn lúc ghi)
    const docLock = LockService.getScriptLock();
    if (!docLock.tryLock(5000)) {
      throw new Error('⏳ Hệ thống đang xử lý tác vụ tự động. Vui lòng thử lại sau vài giây.');
    }
    try {
      const now = new Date();
      const nowStr = Utilities.formatDate(now, 'GMT+7', 'yyyyMMdd');
      const tt = (data.trainingType || '').toString();
      const base = tt.includes('PT2:1') ? 'GRP2:1' : (tt.includes('PT3:1') ? 'GRP3:1' : '');
      const rand = Math.random().toString(36).slice(2,6).toUpperCase();
      const autoMarker = base ? `${base}_${nowStr}-${rand}` : '';
      const groupMarker = data.ptGroupId || autoMarker;
      
      const historyHeaders = historySheet.getRange(1, 1, 1, historySheet.getLastColumn()).getValues()[0];
      const historyMap = {
        'STT': historySheet.getLastRow(),
        'Thời gian': Utilities.formatDate(now, 'GMT+7', 'dd/MM/yyyy HH:mm:ss'),
        'Mã HV': data.studentId,
        'Họ tên': studentRow[idx['Họ tên']],
        'Hình thức tập': data.trainingType === 'NonPT' ? 'Tự tập' : 'Tập có HLV',
        'Gói': data.packageCode,
        'Mã PT': data.trainingType !== 'NonPT' ? (data.ptCode || '') : '',
        'Số buổi': sessions,
        'Giá tiền': priceValue,
        'Ngày bắt đầu': '',
        'Ngày kết thúc': '',
        'Đăng ký (Mới/ Gia hạn/Chờ kích hoạt)': 'Chờ kích hoạt',
        'Ngày kích hoạt dự kiến': Utilities.formatDate(activationDate, 'GMT+7', 'dd/MM/yyyy'),
        'Ghi chú': data.notes || '',
        'Người giới thiệu': data.referrer || '',
        'Mã nhóm PT': groupMarker
      };
      historySheet.appendRow(createRowFromMap(historyHeaders, historyMap));
      const hH = historySheet.getRange(1,1,1,historySheet.getLastColumn()).getValues()[0];
      const hC = hH.indexOf('Giá tiền') + 1; const hR = historySheet.getLastRow();
      if (hC>0 && hR>1) { try{ historySheet.getRange(hR, hC).setNumberFormat('#,##0'); } catch(e){} }

      // Save MC_PENDING marker as a cell note to keep the main view clean
      if (mcMarker) {
         try {
             // Column 14 is 'Ghi chú' (index 13 in 0-based array, 14 in 1-based)
             // We can use 14 directly as per pendingRow structure
             historySheet.getRange(hR, 14).setNote(mcMarker);
         } catch(e) {
             console.error('Error setting note for pending package', e);
         }
      }

      // Note: Month Card is now stored in notes and will be activated later
      // Removed immediate write to TheThang sheet
    } finally {
      try { docLock.releaseLock(); } catch (e) {}
    }
    
    try {
      appendRevenueTransaction({
        group: 'Đăng ký',
        type: 'Gói chờ',
        description: `${data.studentId} - ${studentRow[idx['Họ tên']]} - ${data.packageCode} (Chờ kích hoạt)`,
        quantity: 1,
        unitPrice: Number(priceValue) + Number(monthCardPriceComputed),
        paymentMethod: data.paymentMethod || 'Tiền mặt',
        paymentStatus: data.paymentStatus || 'Đã thanh toán',
        cashPaid: data.cashPaid || 0,
        transferPaid: data.transferPaid || 0,
        staff: data.staff || 'Lễ tân',
        notes: `Kích hoạt dự kiến: ${Utilities.formatDate(activationDate, 'GMT+7', 'dd/MM/yyyy')}${data.notes ? ` | ${data.notes}` : ''}`
      });
    } catch (e) {}

    return {
      status: 'success',
      studentId: data.studentId,
      fullName: studentRow[idx['Họ tên']],
      packageCode: data.packageCode,
      price: priceValue,
      monthCardPrice: monthCardPriceComputed,
      totalPrice: Number(priceValue) + Number(monthCardPriceComputed),
      promotion: promoDetails,
      discountPercent: data.discountPercent || 0,
      discountAmount: data.discountAmount || 0
    };
    
  } catch (error) {
    Logger.log('Lỗi registerPendingPackage: ' + error.message);
    throw error;
  }
}

/**
 * Hàm tự động kích hoạt các gói chờ kích hoạt khi đến ngày dự kiến hoặc khi gói cũ hết hạn
 * Hợp nhất từ hai hàm autoActivatePendingPackages và checkAndActivatePendingPackages
 * @param {boolean} checkExpiredOnly - Nếu true, chỉ kích hoạt gói khi gói cũ hết hạn
 * @return {Object} - Kết quả kích hoạt
 */
function autoActivatePendingPackages(checkExpiredOnly) {
  try {
    // Lấy dữ liệu từ sheet LichSuDangKy
    var ss = getSpreadsheet();
    var historySheet = ss.getSheetByName('LichSuDangKy');
    if (!historySheet) {
      return { status: 'error', message: 'Không tìm thấy sheet LichSuDangKy' };
    }
    
    var historyData = historySheet.getDataRange().getValues();
    var headers = historyData[0];
    
    // Tìm vị trí các cột cần thiết
    var studentIdCol = headers.indexOf('Mã HV');
    if (studentIdCol === -1) studentIdCol = 2; // Fallback nếu không tìm thấy header
    
    var registrationTypeCol = headers.indexOf('Đăng ký');
    if (registrationTypeCol === -1) registrationTypeCol = 11;
    
    var activationDateCol = headers.indexOf('Ngày kích hoạt dự kiến');
    if (activationDateCol === -1) activationDateCol = 12;
    
    var sttCol = headers.indexOf('STT');
    if (sttCol === -1) sttCol = 0;
    
    var trainingTypeCol = headers.indexOf('Hình thức tập');
    if (trainingTypeCol === -1) trainingTypeCol = 4;
    
    var registerDateCol = headers.indexOf('Thời gian đăng ký');
    if (registerDateCol === -1) registerDateCol = 1;
    
    var today = new Date();
    today.setHours(0, 0, 0, 0);
    
    var activatedCount = 0;
    var errors = [];
    
    // Kiểm tra từng bản ghi trong LichSuDangKy
    for (var i = 1; i < historyData.length; i++) {
      var row = historyData[i];
      var registrationType = row[registrationTypeCol];
      var activationDate = row[activationDateCol];
      
      // Chỉ xử lý các gói có loại đăng ký "Chờ kích hoạt" và có ngày kích hoạt dự kiến
      if (registrationType === 'Chờ kích hoạt' && activationDate) {
        var studentId = row[studentIdCol];
        var pendingPackageId = row[sttCol];
        var shouldActivate = false;
        
        // Kiểm tra ngày kích hoạt dự kiến
        if (activationDate instanceof Date) {
          activationDate.setHours(0, 0, 0, 0);
          shouldActivate = today.getTime() >= activationDate.getTime();
        }
        
        // Nếu cần kiểm tra gói cũ hết hạn
        if (checkExpiredOnly) {
          // Xác định loại tập luyện từ dữ liệu trong LichSuDangKy
          var trainingType = row[trainingTypeCol] === 'Tự tập' ? 'NonPT' : 
                            (row[trainingTypeCol] && row[trainingTypeCol].includes('PT') ? 
                             row[trainingTypeCol] : 'PT1:1');
          
          // Kiểm tra xem gói cũ của học viên đã hết hạn chưa
          var sheetName = trainingType === 'NonPT' ? 'HV_Gym_NonPT' : 'HV_Gym_PT';
          var studentSheet = ss.getSheetByName(sheetName);
          if (!studentSheet) continue;
          
          var studentData = studentSheet.getDataRange().getValues();
          var studentHeaders = studentData[0];
          
          // Tìm vị trí các cột cần thiết trong sheet học viên
          var studentIdColInSheet = studentHeaders.indexOf('Mã HV');
          var endDateColInSheet = studentHeaders.indexOf('Ngày kết thúc');
          var remainingSessionsColInSheet = studentHeaders.indexOf('Số buổi còn lại');
          
          // Tìm học viên trong sheet
          var studentRow = -1;
          for (var j = 1; j < studentData.length; j++) {
            if (studentData[j][studentIdColInSheet] === studentId) {
              studentRow = j;
              break;
            }
          }
          
          if (studentRow === -1) continue;
          
          var endDate = studentData[studentRow][endDateColInSheet];
          var remainingSessions = studentData[studentRow][remainingSessionsColInSheet];
          
          // Kiểm tra xem gói cũ đã hết hạn chưa
          var isExpired = false;
          
          if (endDate instanceof Date) {
            endDate.setHours(0, 0, 0, 0);
            if (today > endDate || remainingSessions <= 0) {
              isExpired = true;
            }
          } else if (remainingSessions <= 0) {
            isExpired = true;
          }
          
          // Chỉ kích hoạt nếu gói cũ đã hết hạn và đã đến ngày kích hoạt dự kiến
          shouldActivate = isExpired && shouldActivate;
        }
        
        // Kích hoạt gói nếu đủ điều kiện
        if (shouldActivate) {
          try {
            // Tạo ID duy nhất cho gói chờ kích hoạt
            var registerDate = row[registerDateCol] || new Date();
            var uniqueId = generateUniqueId(pendingPackageId, studentId, registerDate);
            
            // Kích hoạt gói chờ
            var result = activatePendingPackage(uniqueId);
            
            if (result.status === 'success') {
              activatedCount++;
              Logger.log('Đã tự động kích hoạt gói chờ cho học viên: ' + studentId + ' với ID: ' + uniqueId);
            } else {
              errors.push('Lỗi kích hoạt gói chờ cho học viên ' + studentId + ': ' + result.message);
            }
          } catch (activationError) {
            errors.push('Lỗi kích hoạt gói chờ cho học viên ' + studentId + ': ' + activationError.message);
          }
        }
      }
    }
    
    return {
      status: 'success',
      message: 'Đã tự động kích hoạt ' + activatedCount + ' gói chờ',
      processedCount: activatedCount,
      errors: errors
    };
  } catch (error) {
    Logger.log('Lỗi khi tự động kích hoạt gói chờ: ' + error.toString());
    return { status: 'error', message: 'Lỗi khi tự động kích hoạt gói chờ: ' + error.toString() };
  }
}

/**
 * Hàm kiểm tra và kích hoạt các gói chờ khi gói cũ hết hạn
 * @return {Object} - Kết quả kích hoạt
 */
function checkAndActivatePendingPackages() {
  // Gọi hàm autoActivatePendingPackages với tham số checkExpiredOnly = true
  return autoActivatePendingPackages(true);
}

/**
 * Hàm kích hoạt gói tập đã đăng ký trước đó cho một học viên cụ thể
 * @param {Object} data - Dữ liệu kích hoạt gói tập
 * @return {Object} - Kết quả kích hoạt
 */
function activatePendingPackageForStudent(data) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    
    const ss = getSpreadsheet();
    const historySheet = ss.getSheetByName('LichSuDangKy');
    
    // Tìm gói tập chờ kích hoạt trong LichSuDangKy
    const historyData = historySheet.getDataRange().getValues();
    
    const foundIndex = historyData.findIndex(row => 
      row[2] === data.studentId && 
      row[11] === 'Chờ kích hoạt'
    );
    
    const rowIndex = data.historyRowIndex || (foundIndex !== -1 ? foundIndex + 1 : -1);
    
    if (rowIndex < 1) {
      throw new Error('Không tìm thấy gói tập chờ kích hoạt cho học viên ' + data.studentId);
    }
    
    const pendingRow = historyData[rowIndex - 1];
    // Xác định trainingType từ cột hình thức tập
    let trainingType = 'NonPT';
    if (pendingRow[4] && pendingRow[4] !== 'Tự tập') {
      // Nếu không phải 'Tự tập' thì là PT, giữ nguyên giá trị gốc
      trainingType = pendingRow[4].includes('PT') ? pendingRow[4] : 'PT1:1';
    }
    const sheetName = trainingType === 'NonPT' ? 'HV_Gym_NonPT' : 'HV_Gym_PT';
    const studentSheet = ss.getSheetByName(sheetName);
    
    // Tìm học viên trong sheet tương ứng
    const studentData = studentSheet.getDataRange().getValues();
    const studentIdx = studentData[0].reduce((a, h, i) => (a[String(h || '').trim()] = i, a), {});
    const studentRowIndex = studentData.findIndex(row => row[studentIdx['Mã HV']] === data.studentId);
    
    if (studentRowIndex < 1) {
      throw new Error('Không tìm thấy học viên với mã ' + data.studentId);
    }
    
    // Lấy thông tin gói tập từ pendingRow
    // [STT, Thời gian, Mã HV, Họ tên, Hình thức tập, Gói, Mã PT, Số buổi, Giá tiền, Ngày bắt đầu, Ngày kết thúc, Đăng ký, Ngày kích hoạt dự kiến, Ghi chú]
    const packageCode = pendingRow[5]; // Gói
    let sessions = parseInt(pendingRow[7]); // Số buổi
    const ptCode = pendingRow[6]; // Mã PT
    const price = pendingRow[8]; // Giá tiền
    const paymentStatus = 'Đã thanh toán'; // Mặc định đã thanh toán khi kích hoạt
    let notes = pendingRow[13] || ''; // Ghi chú
    
    // Parse pending month card info from notes if available
    let mcInfo = null;
    let mcMatch = notes.match(/\[MC_PENDING:(.*?)\]/);
    
    // Fallback: Check cell note if not found in text (new method)
    if (!mcMatch) {
        try {
            const noteCell = historySheet.getRange(rowIndex, 14);
            const cellNote = noteCell.getNote();
            if (cellNote) {
                mcMatch = cellNote.match(/\[MC_PENDING:(.*?)\]/);
            }
        } catch(e) {
            console.error('Error reading note for pending package activation', e);
        }
    }

    if (mcMatch && mcMatch[1]) {
        try {
            mcInfo = JSON.parse(mcMatch[1]);
            // Remove the marker from notes if it was in the text
            notes = notes.replace(/\[MC_PENDING:.*?\]/, '').replace(/\|\s*$/, '').trim();
        } catch(e) {
            console.error('Error parsing MC_PENDING info', e);
        }
    }
    
    // Bảo lưu số buổi còn lại cho gói PT nếu đã hết hạn
    const currentRemainingSessions = parseInt(studentData[studentRowIndex][studentIdx['Số buổi còn lại']] || 0);
    if (trainingType && trainingType.startsWith('PT') && currentRemainingSessions > 0) {
      sessions += currentRemainingSessions;
      const preserveNote = `Bảo lưu ${currentRemainingSessions} buổi PT từ gói cũ`;
      notes = notes ? `${notes} | ${preserveNote}` : preserveNote;
      console.log(`Bảo lưu ${currentRemainingSessions} buổi PT còn lại từ gói cũ khi kích hoạt`);
    }
    
    // Tính ngày bắt đầu và kết thúc
    const startDate = data.startDate ? new Date(data.startDate) : new Date();
    const endDate = tinhNgayKetThucTuGoi(packageCode, startDate);
    if (!endDate) throw new Error('Không thể tính ngày kết thúc cho gói ' + packageCode);
    
    // Ghi dữ liệu: khóa ngắn khi ghi để tránh tranh chấp
    const docLock = LockService.getScriptLock();
    if (!docLock.tryLock(5000)) {
      throw new Error('⏳ Hệ thống đang xử lý tác vụ tự động. Vui lòng thử lại sau vài giây.');
    }
    try {
      // Cập nhật thông tin học viên
      const studentRange = studentSheet.getRange(studentRowIndex + 1, 1, 1, studentSheet.getLastColumn());
    studentRange.getCell(1, studentIdx['Gói đăng ký'] + 1).setValue(packageCode);
    studentRange.getCell(1, studentIdx['Ngày bắt đầu'] + 1).setValue(Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'));
    studentRange.getCell(1, studentIdx['Ngày kết thúc'] + 1).setValue(Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'));
    studentRange.getCell(1, studentIdx['Số buổi ĐK'] + 1).setValue(sessions);
    studentRange.getCell(1, studentIdx['Số buổi còn lại'] + 1).setValue(sessions);
    studentRange.getCell(1, studentIdx['Thanh toán'] + 1).setValue(paymentStatus);
    studentRange.getCell(1, studentIdx['Ghi chú'] + 1).setValue(notes);
    studentRange.getCell(1, studentIdx['Ngày gia hạn gần nhất'] + 1).setValue(Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy'));
    studentRange.getCell(1, studentIdx['Giá tiền'] + 1).setValue(price);
    
    if (studentIdx['Trạng thái'] !== undefined) {
      studentRange.getCell(1, studentIdx['Trạng thái'] + 1).setValue('Đang tập');
    }
    if (studentIdx['Mã PT'] !== undefined && ptCode) {
      studentRange.getCell(1, studentIdx['Mã PT'] + 1).setValue(ptCode);
    }
    const tt2 = (trainingType || '').toString();
      const groupMarker2 = (tt2.includes('PT2:1') || tt2.includes('PT3:1')) ? generatePTGroupId(tt2) : '';
    if (studentIdx['Mã nhóm PT'] !== undefined) {
      // Logic nhóm PT...
      // (Simplified: just clear it or handle if needed. For pending activation, we assume group logic handled at registration or kept same)
      // If we need to regenerate group id for PT2:1/3:1, we should do it here if it was empty
       if (tt2.includes('PT2:1') || tt2.includes('PT3:1')) {
          if (!groupMarker2) {
             // Generate new if missing
             const newG = generatePTGroupId(packageCode);
             studentRange.getCell(1, studentIdx['Mã nhóm PT'] + 1).setValue(newG);
          } else {
             studentRange.getCell(1, studentIdx['Mã nhóm PT'] + 1).setValue(groupMarker2);
          }
       } else {
          studentRange.getCell(1, studentIdx['Mã nhóm PT'] + 1).setValue("");
       }
    }
    
    // Issue Month Card if applicable (from pending info)
    if (mcInfo) {
      try {
        const studentName = studentData[studentRowIndex][studentIdx['Họ tên']];
        // issueMonthCard(ss, studentId, fullName, sessions, startDate, segment, discountPercent, paymentStatus, notes, referrer, regLabelOverride)
        issueMonthCard(
          ss, 
          data.studentId, 
          studentName, 
          26, 
          startDate, 
          mcInfo.segment, 
          mcInfo.discountPercent, 
          mcInfo.paymentStatus, 
          'Kích hoạt từ gói chờ', 
          pendingRow[14], // Referrer
          null
        );
      } catch(e) {
        console.error('Error issuing month card from pending activation', e);
      }
    }
    
    // Cập nhật trạng thái trong LichSuDangKy thành "Đã kích hoạt"
    const historyRange = historySheet.getRange(rowIndex, 1, 1, historySheet.getLastColumn());
    historyRange.getCell(1, 12).setValue('Đã kích hoạt'); // Cột 12 là Trạng thái (index 11)
    historyRange.getCell(1, 13).setValue(Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy')); // Ngày kích hoạt thực tế      
    studentRange.getCell(1, studentIdx['Mã nhóm PT'] + 1).setValue('');
    

    // Parse pending month card info from notes if available
    let mcInfo = null;
    let mcMatch = notes.match(/\[MC_PENDING:(.*?)\]/);
    
    // Fallback: Check cell note if not found in text (new method)
    if (!mcMatch) {
        try {
            const noteCell = historySheet.getRange(rowIndex, 14);
            const cellNote = noteCell.getNote();
            if (cellNote) {
                mcMatch = cellNote.match(/\[MC_PENDING:(.*?)\]/);
                // We don't need to clear the note strictly, but we can if we want.
                // Keeping it for record is safer.
            }
        } catch(e) {
            console.error('Error reading note for pending package activation', e);
        }
    }

    if (mcMatch && mcMatch[1]) {
        try {
            mcInfo = JSON.parse(mcMatch[1]);
            // Remove the marker from notes to clean up display (if it was in text)
            if (notes.includes(mcMatch[0])) {
                notes = notes.replace(mcMatch[0], '').replace(/\|\s*$/, '').trim();
                if (notes.endsWith('|')) notes = notes.slice(0, -1).trim();
            }
        } catch (e) {
            console.error('Error parsing MC info', e);
        }
    }

    // Phát hành thẻ tháng theo dữ liệu pending hoặc tùy chọn UI hoặc khi là PT
    if (mcInfo || (data.issueMonthCard === true) || (trainingType && trainingType.startsWith('PT'))) {
      let cardSheet = ss.getSheetByName(SHEET_NAMES.MONTH_CARD);
      if (!cardSheet) {
        cardSheet = ss.insertSheet(SHEET_NAMES.MONTH_CARD);
        cardSheet.getRange(1,1,1,15).setValues([[
          'STT','Mã HV','Họ tên','Gói đăng ký','Số buổi ĐK','Số buổi còn lại','Ngày bắt đầu','Ngày kết thúc','Trạng thái','Ngày gia hạn gần nhất','Ngày check-in gần nhất','Giá tiền','Thanh toán','Ghi chú'
        ]]);
      }
      
      // Determine values for Month Card
      let mcPrice = MONTH_CARD.PRICE;
      let mcSegment = 'chungCu';
      let mcNoteDetail = '';
      
      if (mcInfo) {
          mcPrice = mcInfo.price;
          mcSegment = mcInfo.segment;
          mcNoteDetail = `Kèm gói PT; đối tượng: ${mcSegment==='chungCu'?'Chung cư':'Ngoài chung cư'}; Giảm: ${mcInfo.discountAmount||0} + ${mcInfo.discountPercent||0}%`;
      } else {
          // Fallback default logic
          mcPrice = MONTH_CARD.PRICE; // Default price if not specified
          mcNoteDetail = 'Phát hành thẻ tháng (Tự động/Kèm gói)';
      }

      const sttCard = cardSheet.getLastRow();
      const cardStart = new Date(startDate);
      const cardEnd = new Date(cardStart); cardEnd.setDate(cardEnd.getDate() + MONTH_CARD.DURATION_DAYS - 1);
      
      const cardHeaders2 = cardSheet.getRange(1, 1, 1, cardSheet.getLastColumn()).getValues()[0];
      const cardMap2 = {
        'STT': sttCard,
        'Mã HV': data.studentId,
        'Họ tên': studentData[studentRowIndex][studentIdx['Họ tên']],
        'Gói đăng ký': 'TheThang:26',
        'Số buổi ĐK': MONTH_CARD.SESSIONS,
        'Số buổi còn lại': MONTH_CARD.SESSIONS,
        'Ngày bắt đầu': Utilities.formatDate(cardStart, 'GMT+7', 'dd/MM/yyyy'),
        'Ngày kết thúc': Utilities.formatDate(cardEnd, 'GMT+7', 'dd/MM/yyyy'),
        'Trạng thái': 'Đang tập',
        'Ngày gia hạn gần nhất': Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy'),
        'Ngày check-in gần nhất': '',
        'Giá tiền': mcPrice,
        'Thanh toán': 'Đã thanh toán',
        'Ghi chú': 'Phát hành thẻ tháng'
      };
      cardSheet.appendRow(createRowFromMap(cardHeaders2, cardMap2));
      
      // Format price in Card Sheet
      const lastCardRow = cardSheet.getLastRow();
      const cardHeaders = cardSheet.getRange(1,1,1,cardSheet.getLastColumn()).getValues()[0];
      const cardPriceCol = cardHeaders.indexOf('Giá tiền') + 1;
      if (cardPriceCol > 0) {
         try { cardSheet.getRange(lastCardRow, cardPriceCol).setNumberFormat('#,##0'); } catch(e){}
      }

      const histForm = (data.monthCardType === 'PT' || (trainingType && trainingType.startsWith('PT'))) ? 'Tập có HLV' : 'Tự tập';
      
      const historyHeaders3 = historySheet.getRange(1, 1, 1, historySheet.getLastColumn()).getValues()[0];
      const historyMap3 = {
        'STT': historySheet.getLastRow(),
        'Thời gian': Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy HH:mm:ss'),
        'Mã HV': data.studentId,
        'Họ tên': studentData[studentRowIndex][studentIdx['Họ tên']],
        'Hình thức tập': histForm,
        'Gói': 'TheThang:26',
        'Mã PT': '',
        'Số buổi': MONTH_CARD.SESSIONS,
        'Giá tiền': mcPrice,
        'Ngày bắt đầu': Utilities.formatDate(cardStart, 'GMT+7', 'dd/MM/yyyy'),
        'Ngày kết thúc': Utilities.formatDate(cardEnd, 'GMT+7', 'dd/MM/yyyy'),
        'Đăng ký (Mới/ Gia hạn/Chờ kích hoạt)': 'Phát hành thẻ tháng',
        'Ghi chú': mcNoteDetail,
        'Người giới thiệu': data.referrer || '',
        'Mã nhóm PT': ''
      };
      historySheet.appendRow(createRowFromMap(historyHeaders3, historyMap3));
      
      // Format price in History Sheet
      const lastHistRow = historySheet.getLastRow();
      const histHeaders = historySheet.getRange(1,1,1,historySheet.getLastColumn()).getValues()[0];
      const histPriceCol = histHeaders.indexOf('Giá tiền') + 1;
      if (histPriceCol > 0) {
         try { historySheet.getRange(lastHistRow, histPriceCol).setNumberFormat('#,##0'); } catch(e){}
      }
    }
    
    // Tính số lần gia hạn hiện tại
    const existingRegistrations = historyData.slice(1)
      .filter(r => String(r[2]) === data.studentId && String(r[11]) !== 'Chờ kích hoạt').length;
    const registrationType = `Gia hạn lần ${existingRegistrations + 1}`;
    
    // Cập nhật trạng thái gói tập chờ kích hoạt trong LichSuDangKy
      historySheet.getRange(rowIndex, 12).setValue(registrationType); // Cột "Đăng ký" - thay đổi từ "Chờ kích hoạt" thành "Gia hạn lần xx"
      historySheet.getRange(rowIndex, 10).setValue(Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy')); // Cập nhật ngày bắt đầu thực tế
      historySheet.getRange(rowIndex, 11).setValue(Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy')); // Cập nhật ngày kết thúc thực tế
      historySheet.getRange(rowIndex, 8).setValue(sessions); // Cập nhật số buổi đã bao gồm bảo lưu
      historySheet.getRange(rowIndex, 14).setValue(notes + ' (Đã kích hoạt)'); // Cập nhật ghi chú với thông tin bảo lưu
    } finally {
      try { docLock.releaseLock(); } catch (e) {}
    }
    
    return {
      status: 'success',
      message: 'Kích hoạt gói tập thành công',
      studentId: data.studentId,
      fullName: pendingRow[2],
      packageCode: packageCode,
      startDate: Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'),
      endDate: Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy')
    };
    
  } catch (error) {
    Logger.log('Lỗi activatePendingPackage: ' + error.message);
    throw error;
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Hàm kích hoạt gói tập chờ kích hoạt (wrapper cho frontend)
 * @param {string} pendingPackageId - ID duy nhất của gói chờ kích hoạt
 * @return {Object} - Kết quả kích hoạt gói tập
 */
function activatePendingPackage(pendingPackageId) {
  try {
    // Tách thông tin từ ID để lấy originalRowIndex và studentId
    const idParts = pendingPackageId.split('_');
    if (idParts.length < 5 || idParts[0] !== 'PKG') {
      throw new Error('ID gói tập không hợp lệ: ' + pendingPackageId);
    }
    
    const studentId = idParts[1];
    const originalRowIndex = parseInt(idParts[idParts.length - 1]);
    
    // Tìm thông tin gói tập trong LichSuDangKy
    const ss = getSpreadsheet();
    const historySheet = ss.getSheetByName('LichSuDangKy');
    const historyData = historySheet.getDataRange().getValues();
    
    const rowIndex = historyData.findIndex(row => 
      row[0] === originalRowIndex && 
      row[2] === studentId &&
      row[11] === 'Chờ kích hoạt'
    );
    
    if (rowIndex < 1) {
      throw new Error('Không tìm thấy gói tập chờ kích hoạt với ID: ' + pendingPackageId);
    }
    
    // Gọi hàm kích hoạt gốc với dữ liệu phù hợp
    return activatePendingPackageForStudent({
      studentId: studentId,
      historyRowIndex: rowIndex + 1, // +1 vì findIndex trả về 0-based index
      startDate: new Date() // Kích hoạt ngay
    });
    
  } catch (error) {
    Logger.log('Lỗi activatePendingPackage: ' + error.message);
    return {
      status: 'error',
      message: error.message
    };
  }
}

/**
 * Tạo ID duy nhất cho gói chờ kích hoạt
 * @param {number} rowIndex - Chỉ số dòng trong sheet
 * @param {string} studentId - Mã học viên
 * @param {Date} registerDate - Ngày đăng ký
 * @return {string} - ID duy nhất
 */
function generateUniqueId(rowIndex, studentId, registerDate) {
  const timestamp = new Date(registerDate).getTime();
  const random = Math.floor(Math.random() * 1000);
  return `PKG_${studentId}_${timestamp}_${random}_${rowIndex}`;
}

/**
 * Hàm lấy danh sách gói tập chờ kích hoạt của học viên từ LichSuDangKy
 * @param {string} studentId - Mã học viên
 * @return {Array} - Danh sách gói tập chờ kích hoạt
 */
function getPendingPackages(studentId) {
  try {
    const ss = getSpreadsheet();
    const historySheet = ss.getSheetByName('LichSuDangKy');
    const historyData = historySheet.getDataRange().getValues();
    
    if (historyData.length <= 1) {
      return {
        status: 'success',
        pendingPackages: []
      };
    }
    
    // Xác định chỉ số cột dựa trên header, tránh phụ thuộc vị trí cột
    const idx = getColumnIndexes(historySheet);

    const sttCol = idx['STT'] !== undefined ? idx['STT'] : 0;
    const thoiGianCol = idx['Thời gian'] !== undefined ? idx['Thời gian'] : 1;
    const maHVCol = idx['Mã HV'] !== undefined ? idx['Mã HV'] : 2;
    const hoTenCol = idx['Họ tên'] !== undefined ? idx['Họ tên'] : 3;
    const hinhThucTapCol = idx['Hình thức tập'] !== undefined ? idx['Hình thức tập'] : 4;
    const goiCol = idx['Gói'] !== undefined ? idx['Gói'] : 5;
    const maPTCol = idx['Mã PT'] !== undefined ? idx['Mã PT'] : 6;
    const soBuoiCol = idx['Số buổi'] !== undefined ? idx['Số buổi'] : 7;
    const thanhTienCol = idx['Giá tiền'] !== undefined ? idx['Giá tiền'] : 8;
    const ngayBatDauCol = idx['Ngày bắt đầu'] !== undefined ? idx['Ngày bắt đầu'] : 9;
    const ngayKetThucCol = idx['Ngày kết thúc'] !== undefined ? idx['Ngày kết thúc'] : 10;
    const dangKyCol = idx['Đăng ký (Mới/ Gia hạn/Chờ kích hoạt)'] !== undefined ? idx['Đăng ký (Mới/ Gia hạn/Chờ kích hoạt)'] : 11;
    const ngayKichHoatDuKienCol = idx['Ngày kích hoạt dự kiến'] !== undefined ? idx['Ngày kích hoạt dự kiến'] : 12;
    const ghiChuCol = idx['Ghi chú'] !== undefined ? idx['Ghi chú'] : 13;
    const nguoiGioiThieuCol = idx['Người giới thiệu'] !== undefined ? idx['Người giới thiệu'] : 14;
    const maNhomPTCol = idx['Mã nhóm PT'] !== undefined ? idx['Mã nhóm PT'] : 15;

    // Lọc các gói tập chờ kích hoạt của học viên (so khớp Mã HV không phân biệt hoa/thường và khoảng trắng)
    const normalizedId = normalize(studentId);
    const pendingPackages = historyData.slice(1)
      .filter(row => {
        const rowId = normalize((maHVCol >= 0 ? row[maHVCol] : row[2]));
        const registerTypeRaw = (dangKyCol >= 0 ? row[dangKyCol] : row[11]);
        const registerType = normalize(registerTypeRaw);
        // Chấp nhận biến thể: 'chờ kích hoạt', 'chờ kích hoạt (..)', v.v.
        return rowId === normalizedId && (registerType.includes('cho kich hoat'));
      })
      .map((row) => {
        const uniqueId = generateUniqueId(
          sttCol >= 0 ? row[sttCol] : row[0],
          maHVCol >= 0 ? row[maHVCol] : row[2],
          thoiGianCol >= 0 ? row[thoiGianCol] : row[1]
        );
        const hinhThucTapVal = hinhThucTapCol >= 0 ? row[hinhThucTapCol] : row[4];
        const expectedActVal = ngayKichHoatDuKienCol >= 0 ? row[ngayKichHoatDuKienCol] : row[12];
        return {
          id: uniqueId,
          stt: sttCol >= 0 ? row[sttCol] : row[0],
          thoiGian: thoiGianCol >= 0 ? row[thoiGianCol] : row[1],
          maHV: maHVCol >= 0 ? row[maHVCol] : row[2],
          hoTen: hoTenCol >= 0 ? row[hoTenCol] : row[3],
          hinhThucTap: hinhThucTapVal,
          goi: goiCol >= 0 ? row[goiCol] : row[5],
          maPT: maPTCol >= 0 ? row[maPTCol] : row[6],
          soBuoi: soBuoiCol >= 0 ? row[soBuoiCol] : row[7],
          thanhTien: thanhTienCol >= 0 ? row[thanhTienCol] : row[8],
          ngayBatDau: ngayBatDauCol >= 0 ? row[ngayBatDauCol] : row[9],
          ngayKetThuc: ngayKetThucCol >= 0 ? row[ngayKetThucCol] : row[10],
          dangKy: dangKyCol >= 0 ? row[dangKyCol] : row[11],
          ngayKichHoatDuKien: expectedActVal,
          ghiChu: ghiChuCol >= 0 ? row[ghiChuCol] : row[13],
          // Thuộc tính tương thích frontend
          packageCode: goiCol >= 0 ? row[goiCol] : row[5],
          trainingType: normalize(hinhThucTapVal) === 'tu tap' ? 'NonPT' : (hinhThucTapVal && hinhThucTapVal.toString().includes('PT') ? hinhThucTapVal : 'PT1:1'),
          sessions: soBuoiCol >= 0 ? row[soBuoiCol] : row[7],
          price: thanhTienCol >= 0 ? row[thanhTienCol] : row[8],
          registerDate: thoiGianCol >= 0 ? row[thoiGianCol] : row[1],
          expectedActivationDate: expectedActVal,
          originalRowIndex: sttCol >= 0 ? row[sttCol] : row[0]
        };
      });
    
    return {
      status: 'success',
      pendingPackages: pendingPackages
    };
    
  } catch (error) {
    Logger.log('Lỗi getPendingPackages: ' + error.message);
    return {
      status: 'error',
      message: error.message,
      pendingPackages: []
    };
  }
}

/**
 * Hàm hủy gói tập chờ kích hoạt trong LichSuDangKy
 * @param {string} pendingPackageId - ID duy nhất của gói chờ kích hoạt
 * @return {Object} - Kết quả hủy gói tập
 */
function cancelPendingPackage(pendingPackageId) {
  try {
    // Không khóa toàn bộ hàm; chỉ khóa ngắn lúc ghi
    
    const ss = getSpreadsheet();
    const historySheet = ss.getSheetByName('LichSuDangKy');
    const historyData = historySheet.getDataRange().getValues();
    
    // Tách thông tin từ ID để lấy originalRowIndex
    const idParts = pendingPackageId.split('_');
    if (idParts.length < 5 || idParts[0] !== 'PKG') {
      throw new Error('ID gói tập không hợp lệ: ' + pendingPackageId);
    }
    
    const originalRowIndex = parseInt(idParts[idParts.length - 1]);
    
    // Tìm gói tập chờ kích hoạt theo STT gốc
    const rowIndex = historyData.findIndex(row => 
      row[0] === originalRowIndex && 
      row[11] === 'Chờ kích hoạt'
    );
    
    if (rowIndex < 1) {
      throw new Error('Không tìm thấy gói tập chờ kích hoạt với ID: ' + pendingPackageId);
    }
    
    // Cập nhật trạng thái (khóa ngắn khi ghi)
    const docLock = LockService.getScriptLock();
    if (!docLock.tryLock(5000)) {
      throw new Error('⏳ Hệ thống đang xử lý tác vụ tự động. Vui lòng thử lại sau vài giây.');
    }
    try {
      historySheet.getRange(rowIndex + 1, 12).setValue('Đã hủy'); // Cột "Đăng ký"
      historySheet.getRange(rowIndex + 1, 14).setValue(
        (historyData[rowIndex][13] || '') + ' | Đã hủy bởi người dùng'
      ); // Cột "Ghi chú"
    } finally {
      try { docLock.releaseLock(); } catch (e) {}
    }
    
    return {
      status: 'success',
      message: 'Hủy gói tập chờ kích hoạt thành công'
    };
    
  } catch (error) {
    Logger.log('Lỗi cancelPendingPackage: ' + error.message);
    return {
      status: 'error',
      message: error.message
    };
  }
}

/**
 * Hàm tạo trigger hàng ngày để tự động kích hoạt gói tập
 */
/**
 * Hàm kiểm tra xem học viên có đủ điều kiện đăng ký gói chờ kích hoạt không
 * @param {string} studentId - Mã học viên
 * @return {Object} - Kết quả kiểm tra
 */
function checkEligibleForPendingPackage(studentId) {
  try {
    // Kiểm tra xem học viên đã có gói chờ kích hoạt chưa
    const pendingPackages = getPendingPackages(studentId);
    if (pendingPackages.length > 0) {
      const p = pendingPackages[0];
      const expectedStr = p.expectedActivationDate || 'N/A';
      const pkgCode = p.packageCode || '';
      return {
        eligible: false,
        message: `Học viên đã đăng ký gói chờ (${pkgCode}). Ngày kích hoạt dự kiến: ${expectedStr}. Không cần đăng ký thêm.`
      };
    }
    
    return {
      eligible: true,
      message: 'Học viên đủ điều kiện đăng ký gói tập chờ kích hoạt'
    };
    
  } catch (error) {
    Logger.log('Lỗi checkEligibleForPendingPackage: ' + error.message);
    throw error;
  }
}

// determineTrainingType moved to utils.gs

/**
 * Hàm thiết lập đầy đủ trigger tự động cho gói chờ kích hoạt
 * Bao gồm tạo trigger và kiểm tra trạng thái
 * @return {Object} - Kết quả thiết lập
 */
function setupPendingPackageTriggers() {
  try {
    const res = setupPendingPackageSchedules();
    if (res.status === 'error') {
      return { status: 'error', message: res.message };
    }
    const testResult = autoActivatePendingPackages();
    return {
      status: 'success',
      message: 'Thiết lập tự động kích hoạt gói chờ hoàn tất',
      details: res,
      testResult: testResult
    };
  } catch (error) {
    return { status: 'error', message: error.message };
  }
}
