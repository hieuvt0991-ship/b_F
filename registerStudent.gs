// registerStudent.gs (updated)

// Hàm kiểm tra và validate thông tin học viên (không check trùng SĐT)
function validateStudentData(studentData) {
  // Kiểm tra định dạng số điện thoại (10 số)
  const phoneRegex = /^[0-9]{10}$/;
  const cleanPhone = String(studentData.phone || '').replace(/\D/g, '');
  
  if (!cleanPhone || !phoneRegex.test(cleanPhone)) {
    return {
      isValid: false,
      error: 'Số điện thoại phải có đúng 10 chữ số'
    };
  }
  
  // Kiểm tra họ tên không được để trống
  if (!studentData.fullName || String(studentData.fullName).trim() === '') {
    return {
      isValid: false,
      error: 'Họ tên không được để trống'
    };
  }
  
  return { isValid: true };
}

// Hàm chuẩn hóa số điện thoại để so sánh
function normalizePhoneNumber(phone) {
  if (!phone) return '';
  
  let cleanPhone = String(phone).replace(/[\s\-\(\)\.]/g, ''); // Loại bỏ dấu gạch, khoảng trắng, dấu ngoặc
  
  // Xử lý +84 hoặc 84 đầu số
  if (cleanPhone.startsWith('+84')) {
    cleanPhone = '0' + cleanPhone.substring(3);
  } else if (cleanPhone.startsWith('84') && cleanPhone.length === 11) {
    cleanPhone = '0' + cleanPhone.substring(2);
  }
  
  // Chỉ lấy 10 số cuối (để xử lý trường hợp số bị lưu dạng số làm mất số 0 đầu)
  cleanPhone = cleanPhone.replace(/\D/g, ''); // Chỉ giữ lại số
  if (cleanPhone.length >= 9) {
    return cleanPhone.slice(-9); // Lấy 9 số cuối để so sánh (bỏ số 0 đầu)
  }
  
  return cleanPhone;
}

// Hàm chuẩn hóa tên để so sánh (xử lý dấu, viết hoa/thường)
function normalizeName(name) {
  if (!name) return '';
  
  // Chuyển về chữ thường và loại bỏ khoảng trắng thừa
  let normalized = String(name).toLowerCase().trim();
  
  // Chuẩn hóa khoảng trắng (nhiều khoảng trắng thành 1)
  normalized = normalized.replace(/\s+/g, ' ');
  
  // Loại bỏ dấu tiếng Việt để so sánh
  const accents = {
    'à|á|ạ|ả|ã|â|ầ|ấ|ậ|ẩ|ẫ|ă|ằ|ắ|ặ|ẳ|ẵ': 'a',
    'è|é|ẹ|ẻ|ẽ|ê|ề|ế|ệ|ể|ễ': 'e',
    'ì|í|ị|ỉ|ĩ': 'i',
    'ò|ó|ọ|ỏ|õ|ô|ồ|ố|ộ|ổ|ỗ|ơ|ờ|ớ|ợ|ở|ỡ': 'o',
    'ù|ú|ụ|ủ|ũ|ư|ừ|ứ|ự|ử|ữ': 'u',
    'ỳ|ý|ỵ|ỷ|ỹ': 'y',
    'đ': 'd'
  };
  
  for (let accent in accents) {
    normalized = normalized.replace(new RegExp(accent, 'g'), accents[accent]);
  }
  
  return normalized;
}

function checkDuplicateStudent(studentData) {
  const spreadsheet = getSpreadsheet();
  const sheetsToCheck = ['HV_Gym_NonPT','HV_Gym_PT'];
  const inputName = normalizeName(studentData.fullName);
  const inputDOB = parseDate(studentData.dob);
  if (!inputName || !inputDOB) return { isDuplicate: false };
  const d0 = new Date(inputDOB.getFullYear(), inputDOB.getMonth(), inputDOB.getDate());
  for (const name of sheetsToCheck) {
    const studentSheet = spreadsheet.getSheetByName(name);
    if (!studentSheet) continue;
    const data = studentSheet.getDataRange().getValues();
    const headers = data[0];
    const idx = headers.reduce((a, h, i) => (a[String(h || '').trim()] = i, a), {});
    if (!idx.hasOwnProperty('Họ tên') || !idx.hasOwnProperty('Ngày sinh')) continue;
    const nameCol = idx['Họ tên'];
    const dobCol = idx['Ngày sinh'];
    for (let i = 1; i < data.length; i++) {
      const rowName = normalizeName(data[i][nameCol]);
      const rowDOB = parseDate(data[i][dobCol]);
      if (!rowDOB) continue;
      const d1 = new Date(rowDOB.getFullYear(), rowDOB.getMonth(), rowDOB.getDate());
      const nameMatch = inputName && rowName && inputName === rowName;
      const dobMatch = d0.getTime() === d1.getTime();
      if (nameMatch && dobMatch) {
        return {
          isDuplicate: true,
          type: 'name_dob_match',
          reason: 'Trùng Họ tên + Ngày sinh',
          existingStudent: {
            id: data[i][1],
            name: data[i][nameCol],
            dob: Utilities.formatDate(rowDOB, 'GMT+7', 'dd/MM/yyyy'),
            sheet: name
          }
        };
      }
    }
  }
  return { isDuplicate: false };
}

function getPTGroupPackageSuggestion(groupId) {
  try {
    const ss = getSpreadsheet();
    const hs = ss.getSheetByName('LichSuDangKy');
    if (!hs || !groupId) return null;
    const data = hs.getDataRange().getValues();
    const headers = data[0];
    const idx = headers.reduce((a,h,i)=>(a[h]=i,a),{});
    const groupCol = idx['Mã nhóm PT'];
    const pkgCol = idx['Gói'];
    if (groupCol === undefined || pkgCol === undefined) return null;
    for (let i=1;i<data.length;i++) {
      if (String(data[i][groupCol]||'').trim() === String(groupId).trim()) {
        return { packageCode: data[i][pkgCol] };
      }
    }
    return null;
  } catch(e) { return null; }
}

function registerStudent(studentData) {
  try {
    // Không khóa toàn bộ hàm; chỉ khóa ngắn lúc ghi để giảm tranh chấp
    
    // Validate dữ liệu đầu vào
    const validation = validateStudentData(studentData);
    if (!validation.isValid) {
      throw new Error(validation.error);
    }
    
    // Kiểm tra trùng lặp thông tin học viên trước khi đăng ký (chỉ check trùng hoàn toàn)
    const duplicateCheck = checkDuplicateStudent(studentData);
      if (duplicateCheck.isDuplicate) {
        const existing = duplicateCheck.existingStudent;
        const errorMessage = 
          `❌ KHÔNG THỂ ĐĂNG KÝ - Học viên đã tồn tại trong hệ thống!<br/><br/>` +
          `📋 Thông tin trùng lặp:<br/>` +
          `• Họ tên: ${existing.name}<br/>` +
          `• Ngày sinh: ${existing.dob}<br/>` +
          `• Mã học viên: ${existing.id}<br/><br/>` +
          `🔍 Lý do từ chối: Trùng Họ tên + Ngày sinh`;
        throw new Error(errorMessage);
      }
    
    const spreadsheet = getSpreadsheet();
    const sheetName = studentData.trainingType === 'NonPT' ? 'HV_Gym_NonPT' : 'HV_Gym_PT';
    const studentSheet = spreadsheet.getSheetByName(sheetName);
    const historySheet = spreadsheet.getSheetByName('LichSuDangKy');

    const prefix = studentData.trainingType === 'NonPT' ? 'AG' : 'APT';
    const studentHeaders = studentSheet.getRange(1, 1, 1, studentSheet.getLastColumn()).getValues()[0];
    const maHVIdx = studentHeaders.indexOf('Mã HV');
    const existingIds = studentSheet.getDataRange().getValues().slice(1).map(row => row[maHVIdx !== -1 ? maHVIdx : 1]);
    let sequence = 1;
    let studentId;
    do {
      studentId = prefix + sequence.toString().padStart(3, '0');
      sequence++;
    } while (existingIds.includes(studentId));

    const startDate = new Date(studentData.startDate);
    const packageSheet = spreadsheet.getSheetByName(SHEET_NAMES.PACKAGES);
    const packages = packageSheet.getDataRange().getValues();
    const pkgHeaders = packages[0];
    const pkgIdx = pkgHeaders.reduce((a,h,i)=>(a[String(h || '').trim()]=i,a),{});
    const selectedPackage = packages.find(p => p[pkgIdx['Mã gói']] === studentData.packageCode);
    if (!selectedPackage) throw new Error('Gói ' + studentData.packageCode + ' không tồn tại');

    // Sử dụng hàm tinhNgayKetThucTuGoi để tính ngày kết thúc
    let endDate = tinhNgayKetThucTuGoi(studentData.packageCode, startDate);
    if (!endDate) throw new Error('Không thể tính ngày kết thúc cho gói ' + studentData.packageCode);

    let sessions = parseInt(studentData.sessions) || parseInt(selectedPackage[pkgIdx['Số buổi']]) || 0;
    let priceValue = parseInt(String(studentData.price || '0').replace(/[^0-9]/g, '')) || 0;
    
    // Lấy số tháng từ gói
    const months = parseInt(selectedPackage[pkgIdx['Số tháng']]) || 1;
    
    // Apply promotion nếu active - xác định hình thức tập chính xác
    let promotionTrainingType = determineTrainingType(studentData.trainingType, studentData.packageCode);
    
    console.log(`Register student - Gói: ${studentData.packageCode}, Loại: ${promotionTrainingType}`);
    const promoDetails = applyPromotion(studentData.packageCode, priceValue, promotionTrainingType, studentData.groupSize || 1, months);
    
    if (promoDetails.applied) {
      console.log(`Áp dụng khuyến mãi: ${promoDetails.description}`);
    }
    
    let promotionNotes = '';
    if (promoDetails.applied) {
      priceValue = promoDetails.finalPrice;
      
      // Xử lý khuyến mãi cho NonPT (cộng buổi tập)
      if (promoDetails.bonusSessions > 0) {
        sessions += promoDetails.bonusSessions;
        // Cộng thêm số ngày tương ứng với số buổi bonus
        endDate.setDate(endDate.getDate() + promoDetails.bonusSessions);
      }
      
      // Sử dụng nội dung chi tiết từ cột CT khuyến mãi thay vì tạo ghi chú đơn giản
      if (promoDetails.description && promoDetails.description !== 'Không có khuyến mãi') {
        promotionNotes = `KM: ${promoDetails.description}`;
      }
    }
    
    // Áp dụng giảm giá linh hoạt nếu có (chỉ áp dụng 1 loại)
    if (studentData.discountAmount && studentData.discountAmount > 0) {
      priceValue = Math.max(0, priceValue - studentData.discountAmount);
      const discountNote = `Giảm giá: ${studentData.discountAmount.toLocaleString()}đ`;
      promotionNotes = promotionNotes ? `${promotionNotes}; ${discountNote}` : discountNote;
    } else if (studentData.discountPercent && studentData.discountPercent > 0) {
      const discountAmount = priceValue * (studentData.discountPercent / 100);
      priceValue = Math.max(0, priceValue - discountAmount);
      const discountNote = `Giảm giá: ${studentData.discountPercent}% (${discountAmount.toLocaleString()}đ)`;
      promotionNotes = promotionNotes ? `${promotionNotes}; ${discountNote}` : discountNote;
    }
    
    // Cập nhật ghi chú với thông tin khuyến mãi và giảm giá
    if (promotionNotes) {
      studentData.notes = (studentData.notes || '') + ` | ${promotionNotes}`;
    }

    // Định dạng ngày sinh
    const dob = studentData.dob ? Utilities.formatDate(new Date(studentData.dob), 'GMT+7', 'dd/MM/yyyy') : '';

    // Ghi dòng mới với trường referrer (sử dụng dynamic mapping để tương thích với cấu trúc sheet)
    const headers = studentSheet.getRange(1, 1, 1, studentSheet.getLastColumn()).getValues()[0];
    const rowData = new Array(headers.length).fill('');
    
    // Mapping dữ liệu với headers theo cấu trúc sheet thực tế
    const headerMap = {
      'STT': studentSheet.getLastRow(),
      'Mã HV': studentId,
      'Họ tên': studentData.fullName,
      'Ngày sinh': dob,
      'SĐT': "'" + normalizePhone10(studentData.phone),
      'Địa chỉ': studentData.address,
      'Gói đăng ký': studentData.packageCode,
      'Mã PT': (studentData.trainingType && studentData.trainingType.startsWith('PT')) ? studentData.ptCode : '',
      'Số buổi ĐK': sessions,
      'Số buổi còn lại': sessions,
      'Ngày bắt đầu': Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'),
      'Ngày kết thúc': Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'),
      'Trạng thái': 'Đang tập',
      'Ngày gia hạn gần nhất': '',
      'Ngày check-in gần nhất': '',
      'Giá tiền': priceValue,
      'Thanh toán': studentData.paymentStatus,
      'Ghi chú': studentData.notes || '',
      'Người giới thiệu/Tư vấn': studentData.referrer || '',
      'Mã nhóm PT': ''
    };
    
    // Điền dữ liệu vào mảng theo thứ tự headers
    headers.forEach((header, index) => {
      const trimmedHeader = String(header || '').trim();
      if (headerMap.hasOwnProperty(trimmedHeader)) {
        rowData[index] = headerMap[trimmedHeader];
      }
    });
    
    // Khóa ngắn lúc ghi dữ liệu để tránh xung đột
    const docLock = LockService.getScriptLock();
    if (!docLock.tryLock(5000)) {
      throw new Error('⏳ Hệ thống đang xử lý tác vụ tự động. Vui lòng thử lại sau vài giây.');
    }
    try {
      studentSheet.appendRow(rowData);

      // ✅ Áp dụng màu xen kẽ dựa trên số dòng
      const newRowIndex = studentSheet.getLastRow();
      const isEvenRow = newRowIndex % 2 === 0;
      studentSheet.getRange(newRowIndex, 1, 1, studentSheet.getLastColumn())
        .setBackground(isEvenRow ? '#ffffff' : '#f6f8f9') // Trắng cho chẵn, xám nhạt cho lẻ
        .setFontColor('#000000');

      // ✅ Ghi lịch sử với quản lý số lần đăng ký
      const historyData = historySheet.getDataRange().getValues();
      const existingRegistrations = historyData.slice(1).filter(r => String(r[2]) === studentId).length;
      const registrationType = 'Mới';
      const groupMarker = studentData.ptGroupId || generatePTGroupId(studentData.packageCode || studentData.trainingType);
      const priceStr = Number(priceValue).toLocaleString('vi-VN');
      
      const historyHeaders = historySheet.getRange(1, 1, 1, historySheet.getLastColumn()).getValues()[0];
      const historyMap = {
        'STT': historySheet.getLastRow(),
        'Thời gian': Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy HH:mm:ss'),
        'Mã HV': studentId,
        'Họ tên': studentData.fullName,
        'Hình thức tập': studentData.trainingType === 'NonPT' ? 'Tự tập' : 'Tập có HLV',
        'Gói': studentData.packageCode,
        'Mã PT': studentData.trainingType && studentData.trainingType.startsWith('PT') ? studentData.ptCode : '',
        'Số buổi': sessions,
        'Giá tiền': priceStr,
        'Ngày bắt đầu': Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'),
        'Ngày kết thúc': Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'),
        'Đăng ký (Mới/ Gia hạn/Chờ kích hoạt)': registrationType,
        'Ghi chú': studentData.notes || '',
        'Người giới thiệu': studentData.referrer || '',
        'Mã nhóm PT': groupMarker
      };
      historySheet.appendRow(createRowFromMap(historyHeaders, historyMap));
      const sHeaders = studentSheet.getRange(1,1,1,studentSheet.getLastColumn()).getValues()[0];
      const sCol = sHeaders.indexOf('SĐT') + 1;
      const sLast = studentSheet.getLastRow();
      if (sCol > 0 && sLast > 1) { try { const cell = studentSheet.getRange(sLast, sCol); if (!cell.getDataValidation()) cell.setNumberFormat('@'); } catch(e) {} }

      // Phát hành thẻ tháng cho học viên PT
      if (studentData.trainingType && studentData.trainingType.startsWith('PT')) {
        let cardSheet = spreadsheet.getSheetByName(SHEET_NAMES.MONTH_CARD);
        if (!cardSheet) {
          cardSheet = spreadsheet.insertSheet(SHEET_NAMES.MONTH_CARD);
          cardSheet.getRange(1,1,1,14).setValues([[
            'STT','Mã HV','Họ tên','Gói đăng ký','Số buổi ĐK','Số buổi còn lại','Ngày bắt đầu','Ngày kết thúc','Trạng thái','Ngày gia hạn gần nhất','Ngày check-in gần nhất','Giá tiền','Thanh toán','Ghi chú'
          ]]);
        }
        const sttCard = cardSheet.getLastRow();
        const cardStart = new Date(startDate);
        const cardEnd = new Date(cardStart); cardEnd.setDate(cardEnd.getDate() + MONTH_CARD.DURATION_DAYS - 1);
        const baseCardPrice = getMonthCardPrice(studentData.monthCardSegment);
        let cardPrice = baseCardPrice;
        if (studentData.discountPercent && studentData.discountPercent > 0) {
          cardPrice = Math.max(0, baseCardPrice - Math.round(baseCardPrice * (studentData.discountPercent/100)));
        }
        const cardPriceStr = Number(cardPrice).toLocaleString('vi-VN');
        const cardDataAll = cardSheet.getDataRange().getValues();
        const cHeadersAll = cardDataAll[0];
        const cIdxAll = cHeadersAll.reduce((a,h,i)=>(a[h]=i,a),{});
        let currentEnd = null, currentRemain = 0, currentStatus = '';
        for (let i=1;i<cardDataAll.length;i++) {
          if (String(cardDataAll[i][cIdxAll['Mã HV']]||'') === String(studentId)) {
            currentStatus = String(cardDataAll[i][cIdxAll['Trạng thái']]||'');
            currentRemain = parseInt(cardDataAll[i][cIdxAll['Số buổi còn lại']]||0) || 0;
            const endStr = cardDataAll[i][cIdxAll['Ngày kết thúc']];
            if (endStr) {
              const parts = String(endStr).split('/');
              currentEnd = new Date(parts[2], parts[1]-1, parts[0]);
            }
            break;
          }
        }
        const nowD = new Date();
        const needPending = (currentEnd && currentStatus === 'Đang tập' && currentRemain > 0 && currentEnd >= nowD);
        if (needPending) { cardStart = new Date(currentEnd); cardStart.setDate(cardStart.getDate()+1); }
        const statusStr = needPending ? 'Chờ kích hoạt' : 'Đang tập';
        const cardHeaders = cardSheet.getRange(1, 1, 1, cardSheet.getLastColumn()).getValues()[0];
        const cardMap = {
          'STT': cardSheet.getLastRow(),
          'Mã HV': studentId,
          'Họ tên': studentData.fullName,
          'Gói đăng ký': 'TheThang:' + MONTH_CARD.SESSIONS,
          'Số buổi ĐK': MONTH_CARD.SESSIONS,
          'Số buổi còn lại': MONTH_CARD.SESSIONS,
          'Ngày bắt đầu': Utilities.formatDate(cardStart, 'GMT+7', 'dd/MM/yyyy'),
          'Ngày kết thúc': Utilities.formatDate(cardEnd, 'GMT+7', 'dd/MM/yyyy'),
          'Trạng thái': statusStr,
          'Ngày gia hạn gần nhất': Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy'),
          'Ngày check-in gần nhất': '',
          'Giá tiền': cardPrice,
          'Thanh toán': studentData.paymentStatus,
          'Ghi chú': (studentData.notes || '') + (needPending ? ' | Chờ kích hoạt sau gói hiện tại' : '')
        };
        cardSheet.appendRow(createRowFromMap(cardHeaders, cardMap));
        const nowStr2 = Utilities.formatDate(new Date(), 'GMT+7', 'yyyyMMdd');
        // const autoGroup2 = (studentData.packageCode && (studentData.packageCode.includes('PT2:1') || studentData.packageCode.includes('PT3:1')))
        //   ? ('GRP' + studentData.packageCode + '_' + nowStr2 + '_' + Math.random().toString(36).slice(2,6).toUpperCase()) : '';
        // const groupCode2 = studentData.ptGroupId || autoGroup2;
        
        const historyHeaders2 = historySheet.getRange(1, 1, 1, historySheet.getLastColumn()).getValues()[0];
        const historyMap2 = {
          'STT': historySheet.getLastRow(),
          'Thời gian': Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy HH:mm:ss'),
          'Mã HV': studentId,
          'Họ tên': studentData.fullName,
          'Hình thức tập': 'Tập có HLV',
          'Gói': 'TheThang:' + MONTH_CARD.SESSIONS,
          'Mã PT': '',
          'Số buổi': MONTH_CARD.SESSIONS,
          'Giá tiền': cardPrice.toLocaleString('vi-VN'),
          'Ngày bắt đầu': Utilities.formatDate(cardStart, 'GMT+7', 'dd/MM/yyyy'),
          'Ngày kết thúc': Utilities.formatDate(cardEnd, 'GMT+7', 'dd/MM/yyyy'),
          'Đăng ký (Mới/ Gia hạn/Chờ kích hoạt)': 'Phát hành thẻ tháng',
          'Ngày kích hoạt dự kiến': needPending ? Utilities.formatDate(cardStart, 'GMT+7', 'dd/MM/yyyy') : '',
          'Ghi chú': `Kèm gói PT; đối tượng: ${studentData.monthCardSegment === 'chungCu' ? 'Chung cư' : 'Ngoài chung cư'}; Giảm: ${studentData.discountPercent || 0}%`,
          'Người giới thiệu': studentData.referrer || '',
          'Mã nhóm PT': ''
        };
        historySheet.appendRow(createRowFromMap(historyHeaders2, historyMap2));
      }
    } finally {
      try { docLock.releaseLock(); } catch (e) {}
    }

    

    // Lấy thông tin HLV nếu có
    let ptName = '';
    if (studentData.ptCode) {
      const ptSheet = spreadsheet.getSheetByName('DS_PT');
      if (ptSheet) {
        const ptData = ptSheet.getDataRange().getValues();
        const ptRow = ptData.find(row => row[1] === studentData.ptCode);
        if (ptRow) {
          ptName = ptRow[2] || '';
        }
      }
    }

    const monthCardPriceNum = (studentData.trainingType && studentData.trainingType.startsWith('PT')) 
      ? (function() {
          const base = getMonthCardPrice(studentData.monthCardSegment);
          const dp = Number(studentData.discountPercent || 0);
          return Math.max(0, base - Math.round(base * (dp / 100)));
        })()
      : 0;
    const totalPriceNum = Number(priceValue) + Number(monthCardPriceNum);
    try {
      appendRevenueTransaction({
        group: 'Đăng ký',
        type: studentData.trainingType && studentData.trainingType.startsWith('PT') ? 'Gói PT' : 'Gói NonPT',
        description: `${studentId} - ${studentData.fullName} - ${studentData.packageCode}${monthCardPriceNum ? ' + Thẻ tháng' : ''}`,
        quantity: 1,
        unitPrice: totalPriceNum,
        paymentMethod: studentData.paymentMethod || 'Tiền mặt',
        paymentStatus: studentData.paymentStatus || 'Đã thanh toán',
        cashPaid: studentData.cashPaid || 0,
        transferPaid: studentData.transferPaid || 0,
        staff: studentData.staff || 'Lễ tân',
        notes: `${monthCardPriceNum ? `Gói: ${Number(priceValue).toLocaleString('vi-VN')}đ; Thẻ: ${Number(monthCardPriceNum).toLocaleString('vi-VN')}đ` : `Gói: ${Number(priceValue).toLocaleString('vi-VN')}đ`}${studentData.notes ? ` | ${studentData.notes}` : ''}`
      });
    } catch (e) {}
    return {
      status: 'success',
      studentId: studentId,
      fullName: studentData.fullName,
      phone: studentData.phone,
      packageCode: studentData.packageCode,
      startDate: Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'),
      endDate: Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'),
      price: priceValue,
      monthCardPrice: monthCardPriceNum,
      totalPrice: totalPriceNum,
      ptCode: studentData.ptCode || '',
      ptName: ptName,
      promotion: promoDetails,
      discountPercent: studentData.discountPercent || 0,
      discountAmount: studentData.discountAmount || 0
    };

  } catch (error) {
    Logger.log('Lỗi registerStudent: ' + error.message);
    throw error;
  }
}

// Đăng ký gói Tự tập (AGxxx) từ học viên PT (APTxxx) có sẵn
// Chỉ cần mã học viên PT và mã gói NonPT; hệ thống tự sao chép thông tin
function registerNonPTFromPT(params) {
  try {
    const ptId = String(params.ptStudentId || '').trim().toUpperCase();
    if (!ptId || !/^APT\d{3}$/i.test(ptId)) {
      throw new Error('Mã học viên PT không hợp lệ (dạng APTxxx)');
    }
    const packageCode = String(params.packageCode || '').trim();
    if (!packageCode) throw new Error('Vui lòng cung cấp mã gói Tự tập để đăng ký');
    const ss = getSpreadsheet();
    const ptSheet = ss.getSheetByName(SHEET_NAMES.STUDENTS_PT);
    const nonPTSheet = ss.getSheetByName(SHEET_NAMES.STUDENTS_NONPT);
    const historySheet = ss.getSheetByName(SHEET_NAMES.REGISTRATION_HISTORY);
    if (!ptSheet || !nonPTSheet || !historySheet) throw new Error('Thiếu sheet dữ liệu');
    const ptData = ptSheet.getDataRange().getValues();
    const ptHeaders = ptData[0].map(h => String(h).trim());
    const pIdx = name => ptHeaders.indexOf(name);
    const row = ptData.slice(1).find(r => String(r[pIdx('Mã HV')]||'').toUpperCase() === ptId);
    if (!row) throw new Error('Không tìm thấy học viên PT với mã ' + ptId);
    const fullName = row[pIdx('Họ tên')] || '';
    const dob = row[pIdx('Ngày sinh')] || '';
    const phone = normalizePhone10(row[pIdx('SĐT')] || '');
    const address = row[pIdx('Địa chỉ')] || '';
    const referrer = params.referrer || (row[pIdx('Người giới thiệu/Tư vấn')] || '');
    const paymentStatus = params.paymentStatus || 'Đã thanh toán';
    const notes = params.notes ? String(params.notes) : ('Chuyển từ PT ' + ptId);
    const startDate = parseDate(params.startDate) || new Date();
    const packageSheet = ss.getSheetByName(SHEET_NAMES.PACKAGES);
    const packages = packageSheet.getDataRange().getValues();
    const pkgHeaders = packages[0];
    const pkgIdx = pkgHeaders.reduce((a,h,i)=>(a[String(h || '').trim()]=i,a),{});
    const selectedPackage = packages.find(p => String(p[pkgIdx['Mã gói']]).trim() === packageCode);
    if (!selectedPackage) throw new Error('Gói ' + packageCode + ' không tồn tại');
    const sessions = parseInt(selectedPackage[pkgIdx['Số buổi']]) || 0;
    let priceValue = parseInt(String(selectedPackage[pkgIdx['Giá']] || '0').replace(/[^0-9]/g, '')) || 0;
    // Áp dụng giảm giá nếu có
    const discountAmount = Number(params.discountAmount || 0);
    const discountPercent = Number(params.discountPercent || 0);
    if (discountAmount > 0) {
      priceValue = Math.max(0, priceValue - discountAmount);
    } else if (discountPercent > 0) {
      priceValue = Math.max(0, priceValue - Math.round(priceValue * discountPercent / 100));
    }
    // Áp dụng khuyến mãi nếu có (NonPT có thể cộng buổi)
    let promotionTrainingType = determineTrainingType('NonPT', packageCode);
    const months = parseInt(selectedPackage[pkgIdx['Số tháng']]) || 1;
    const promoDetails = applyPromotion(packageCode, priceValue, promotionTrainingType, 1, months);
    if (promoDetails && promoDetails.applied) {
      priceValue = promoDetails.finalPrice;
      if (promoDetails.bonusSessions > 0) {
        // cộng buổi thưởng
        const s0 = parseInt(sessions) || 0;
        sessions = s0 + promoDetails.bonusSessions;
      }
    }
    const endDate = tinhNgayKetThucTuGoi(packageCode, startDate);
    if (!endDate) throw new Error('Không thể tính ngày kết thúc cho gói ' + packageCode);
    // Tạo mã AG mới không trùng
    const existingIds = nonPTSheet.getDataRange().getValues().slice(1).map(r => String(r[1]||'').trim());
    let seq = 1, newId = '';
    do {
      newId = 'AG' + seq.toString().padStart(3, '0');
      seq++;
    } while (existingIds.includes(newId));
    // Chuẩn bị dữ liệu ghi
    const headers = nonPTSheet.getRange(1,1,1,nonPTSheet.getLastColumn()).getValues()[0].map(h=>String(h).trim());
    const rowMap = {};
    const set = (h, v) => { const i = headers.indexOf(h); if (i !== -1) rowMap[i] = v; };
    set('STT', nonPTSheet.getLastRow());
    set('Mã HV', newId);
    set('Họ tên', fullName);
    set('Ngày sinh', dob);
    set('SĐT', phone);
    set('Địa chỉ', address);
    set('Gói đăng ký', packageCode);
    set('Số buổi ĐK', sessions);
    set('Số buổi còn lại', sessions);
    set('Ngày bắt đầu', Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'));
    set('Ngày kết thúc', Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'));
    set('Trạng thái', 'Đang tập');
    set('Ngày gia hạn gần nhất', '');
    set('Ngày check-in gần nhất', '');
    set('Giá tiền', priceValue);
    set('Thanh toán', paymentStatus);
    set('Ghi chú', (function(){ 
      var promotionNotes = '';
      var promotionTrainingType = determineTrainingType('NonPT', packageCode);
      var months = parseInt(selectedPackage[6]) || 1;
      var promoDetails = applyPromotion(packageCode, priceValue, promotionTrainingType, 1, months);
      if (promoDetails && promoDetails.applied && promoDetails.description && promoDetails.description !== 'Không có khuyến mãi') {
        promotionNotes = 'KM: ' + promoDetails.description;
      }
      return promotionNotes ? (notes ? (notes + ' | ' + promotionNotes) : promotionNotes) : notes; 
    })());
    set('Người giới thiệu/Tư vấn', referrer);
    // Dòng dữ liệu theo thứ tự header
    const rowData = headers.map((h, i) => rowMap[i] !== undefined ? rowMap[i] : '');
    const docLock = LockService.getScriptLock();
    if (!docLock.tryLock(5000)) throw new Error('⏳ Hệ thống đang bận, vui lòng thử lại');
    try {
      nonPTSheet.appendRow(rowData);
      // Định dạng SĐT dạng text
      const sCol = headers.indexOf('SĐT') + 1;
      const sLast = nonPTSheet.getLastRow();
      if (sCol > 0 && sLast > 1) { try { const cell = nonPTSheet.getRange(sLast, sCol); if (!cell.getDataValidation()) cell.setNumberFormat('@'); } catch(e) {} }
      // Màu xen kẽ
      const isEven = sLast % 2 === 0;
      nonPTSheet.getRange(sLast, 1, 1, nonPTSheet.getLastColumn()).setBackground(isEven ? '#ffffff' : '#f6f8f9').setFontColor('#000000');
      // Ghi lịch sử: đăng ký mới (chuyển từ PT)
      const regType = 'Mới';
      const priceStr = Number(priceValue).toLocaleString('vi-VN');
      
      const historyHeaders = historySheet.getRange(1, 1, 1, historySheet.getLastColumn()).getValues()[0];
      const historyMap = {
        'STT': historySheet.getLastRow(),
        'Thời gian': Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy HH:mm:ss'),
        'Mã HV': newId,
        'Họ tên': fullName,
        'Hình thức tập': 'Tự tập',
        'Gói': packageCode,
        'Mã PT': '',
        'Số buổi': sessions,
        'Giá tiền': priceStr,
        'Ngày bắt đầu': Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'),
        'Ngày kết thúc': Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'),
        'Đăng ký (Mới/ Gia hạn/Chờ kích hoạt)': regType,
        'Ghi chú': (function(){ 
          var promotionNotes = '';
          var promotionTrainingType = determineTrainingType('NonPT', packageCode);
          var months = parseInt(selectedPackage[6]) || 1;
          var promoDetails = applyPromotion(packageCode, priceValue, promotionTrainingType, 1, months);
          if (promoDetails && promoDetails.applied && promoDetails.description && promoDetails.description !== 'Không có khuyến mãi') {
            promotionNotes = 'KM: ' + promoDetails.description;
          }
          return promotionNotes ? (notes ? (notes + ' | ' + promotionNotes) : promotionNotes) : notes; 
        })(),
        'Người giới thiệu': referrer,
        'Mã nhóm PT': ''
      };
      historySheet.appendRow(createRowFromMap(historyHeaders, historyMap));
    } finally {
      try { docLock.releaseLock(); } catch (e) {}
    }
    return {
      status: 'success',
      studentId: newId,
      fullName,
      phone,
      packageCode,
      startDate: Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'),
      endDate: Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'),
      price: priceValue,
      promotion: (function(){ 
        var promotionTrainingType = determineTrainingType('NonPT', packageCode);
        var months = parseInt(selectedPackage[6]) || 1;
        return applyPromotion(packageCode, priceValue, promotionTrainingType, 1, months);
      })()
    };
  } catch (e) {
    Logger.log('Lỗi registerNonPTFromPT: ' + e.message);
    throw e;
  }
}

// Đăng ký gói PT (APTxxx) từ học viên Tự tập (AGxxx) có sẵn
// - Nếu gói NonPT còn hạn/buổi: cộng số buổi còn lại vào thẻ tháng của học viên PT mới và phát hành ngay
// - Nếu đã hết hạn: không bảo lưu buổi/ngày sử dụng
function registerPTFromNonPT(params) {
  try {
    const agId = String(params.nonPtStudentId || '').trim().toUpperCase();
    if (!agId || !/^AG\d{3}$/i.test(agId)) {
      throw new Error('Mã học viên Tự tập không hợp lệ (dạng AGxxx)');
    }
    const packageCode = String(params.packageCode || '').trim();
    if (!packageCode || !packageCode.startsWith('PT')) throw new Error('Vui lòng cung cấp mã gói PT hợp lệ');
    const ptCode = String(params.ptCode || '').trim();
    if (!ptCode) throw new Error('Vui lòng chọn mã HLV');
    const startDate = parseDate(params.startDate) || new Date();
    const paymentStatus = params.paymentStatus || 'Đã thanh toán';
    const notes = params.notes ? String(params.notes) : ('Chuyển từ AG ' + agId);
    const referrer = params.referrer || '';
    const discountAmount = Number(params.discountAmount || 0);
    const discountPercent = Number(params.discountPercent || 0);
    const monthCardSegment = params.monthCardSegment || 'chungCu';

    const ss = getSpreadsheet();
    const nonPTSheet = ss.getSheetByName(SHEET_NAMES.STUDENTS_NONPT);
    const ptSheet = ss.getSheetByName(SHEET_NAMES.STUDENTS_PT);
    const historySheet = ss.getSheetByName(SHEET_NAMES.REGISTRATION_HISTORY);
    const packageSheet = ss.getSheetByName(SHEET_NAMES.PACKAGES);
    if (!nonPTSheet || !ptSheet || !historySheet || !packageSheet) throw new Error('Thiếu sheet dữ liệu');

    const nonData = nonPTSheet.getDataRange().getValues();
    const nHeaders = nonData[0].map(h => String(h).trim());
    const nIdx = name => nHeaders.indexOf(name);
    const row = nonData.slice(1).find(r => String(r[nIdx('Mã HV')]||'').toUpperCase().trim() === agId);
    if (!row) throw new Error('Không tìm thấy học viên Tự tập với mã ' + agId);

    const fullName = row[nIdx('Họ tên')] || '';
    const dob = row[nIdx('Ngày sinh')] || '';
    const phone = normalizePhone10(row[nIdx('SĐT')] || '');
    const address = row[nIdx('Địa chỉ')] || '';
    const currentRemain = parseInt(row[nIdx('Số buổi còn lại')] || 0) || 0;
    const endDateVal = parseDate(row[nIdx('Ngày kết thúc')]);
    const today = new Date(); today.setHours(0,0,0,0);
    const endOnly = endDateVal ? new Date(endDateVal.getFullYear(), endDateVal.getMonth(), endDateVal.getDate()) : null;
    const expired = (currentRemain <= 0) || (endOnly && today > endOnly);

    const packages = packageSheet.getDataRange().getValues();
    const pkgHeaders = packages[0];
    const pkgIdx = pkgHeaders.reduce((a,h,i)=>(a[String(h || '').trim()]=i,a),{});
    const selectedPackage = packages.find(p => String(p[pkgIdx['Mã gói']]).trim() === packageCode);
    if (!selectedPackage) throw new Error('Gói ' + packageCode + ' không tồn tại');
    let sessions = parseInt(selectedPackage[pkgIdx['Số buổi']]) || 0;
    let priceValue = parseInt(String(selectedPackage[pkgIdx['Giá']] || '0').replace(/[^0-9]/g, '')) || 0;

    // Áp dụng giảm giá cho gói PT nếu có
    if (discountAmount > 0) {
      priceValue = Math.max(0, priceValue - discountAmount);
    } else if (discountPercent > 0) {
      priceValue = Math.max(0, priceValue - Math.round(priceValue * discountPercent / 100));
    }

    // Áp dụng khuyến mãi cho PT (không cộng buổi)
    const months = parseInt(selectedPackage[pkgIdx['Số tháng']]) || 1;
    const promoDetails = applyPromotion(packageCode, priceValue, determineTrainingType('PT', packageCode), 1, months);
    if (promoDetails && promoDetails.applied) {
      priceValue = promoDetails.finalPrice;
      if (discountAmount > 0) {
        priceValue = Math.max(0, priceValue - discountAmount);
      } else if (discountPercent > 0) {
        priceValue = Math.max(0, priceValue - Math.round(priceValue * discountPercent / 100));
      }
    }
    var promotionNotes = '';
    if (promoDetails && promoDetails.applied && promoDetails.description && promoDetails.description !== 'Không có khuyến mãi') {
      promotionNotes = 'KM: ' + promoDetails.description;
    }

    const endDate = tinhNgayKetThucTuGoi(packageCode, startDate);
    if (!endDate) throw new Error('Không thể tính ngày kết thúc cho gói ' + packageCode);

    // Tạo mã APT mới
    const existingIds = ptSheet.getDataRange().getValues().slice(1).map(r => String(r[1]||'').trim());
    let seq = 1, newId = '';
    do { newId = 'APT' + seq.toString().padStart(3, '0'); seq++; } while (existingIds.includes(newId));

    // Ghi vào sheet PT
    const pHeaders = ptSheet.getRange(1,1,1,ptSheet.getLastColumn()).getValues()[0].map(h=>String(h).trim());
    const map = {}; const set = (h,v)=>{ const i = pHeaders.indexOf(h); if (i !== -1) map[i] = v; };
    set('STT', ptSheet.getLastRow());
    set('Mã HV', newId);
    set('Họ tên', fullName);
    set('Ngày sinh', dob);
    set('SĐT', phone);
    set('Địa chỉ', address);
    set('Gói đăng ký', packageCode);
    set('Mã PT', ptCode);
    const groupMarker = params.ptGroupId || generatePTGroupId(packageCode);
    set('Mã nhóm PT', '');
    set('Số buổi ĐK', sessions);
    set('Số buổi còn lại', sessions);
    set('Ngày bắt đầu', Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'));
    set('Ngày kết thúc', Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'));
    set('Trạng thái', 'Đang tập');
    set('Ngày gia hạn gần nhất', '');
    set('Ngày check-in gần nhất', '');
    set('Giá tiền', priceValue);
    set('Thanh toán', paymentStatus);
    set('Ghi chú', promotionNotes ? (notes ? (notes + ' | ' + promotionNotes) : promotionNotes) : notes);
    set('Người giới thiệu/Tư vấn', referrer);
    const rowData = pHeaders.map((h,i)=> map[i] !== undefined ? map[i] : '');

    const docLock = LockService.getScriptLock();
    if (!docLock.tryLock(5000)) throw new Error('⏳ Hệ thống đang bận, vui lòng thử lại');
    try {
      ptSheet.appendRow(rowData);
      const sCol = pHeaders.indexOf('SĐT') + 1;
      const sLast = ptSheet.getLastRow();
      if (sCol > 0 && sLast > 1) { try { ptSheet.getRange(sLast, sCol).setNumberFormat('@'); } catch(e){} }
      const isEven = sLast % 2 === 0;
      ptSheet.getRange(sLast, 1, 1, ptSheet.getLastColumn()).setBackground(isEven ? '#ffffff' : '#f6f8f9').setFontColor('#000000');

      // Ghi lịch sử: đăng ký mới (chuyển từ AG)
      const priceStr = Number(priceValue).toLocaleString('vi-VN');
      
      const historyHeaders = historySheet.getRange(1, 1, 1, historySheet.getLastColumn()).getValues()[0];
      const historyMap = {
        'STT': historySheet.getLastRow(),
        'Thời gian': Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy HH:mm:ss'),
        'Mã HV': newId,
        'Họ tên': fullName,
        'Hình thức tập': 'Tập có HLV',
        'Gói': packageCode,
        'Mã PT': ptCode,
        'Số buổi': sessions,
        'Giá tiền': priceStr,
        'Ngày bắt đầu': Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'),
        'Ngày kết thúc': Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'),
        'Đăng ký (Mới/ Gia hạn/Chờ kích hoạt)': 'Mới',
        'Ghi chú': notes,
        'Người giới thiệu': referrer,
        'Mã nhóm PT': groupMarker
      };
      historySheet.appendRow(createRowFromMap(historyHeaders, historyMap));

      // Phát hành thẻ tháng cho học viên PT mới
      // Ưu tiên flag explicit từ UI, fallback logic cũ nếu không có flag
      const shouldIssueCard = (params.issueMonthCard === true) || (!expired && currentRemain > 0);
      let monthCardPrice = 0;
      let monthCardSessionsTotal = 26;
      
      if (shouldIssueCard) {
        const canCarryOver = (!expired && currentRemain > 0);
        let cardDiscountPercent = discountPercent;
        
        if (canCarryOver) {
          if (currentRemain >= 10) {
            // Nếu còn >= 10 buổi: chuyển qua thẻ tháng và miễn phí (giá 0)
            // Khách được hưởng 26 buổi chuẩn + số buổi bảo lưu
            cardDiscountPercent = 100;
            monthCardSessionsTotal = 26 + currentRemain; 
          } else {
            // Nếu còn < 10 buổi: cộng dồn vào thẻ tháng (giá bình thường)
            monthCardSessionsTotal = 26 + currentRemain;
          }
        } else {
           monthCardSessionsTotal = 26;
        }

        const noteDetails = canCarryOver ? `Kèm chuyển từ AG; cộng ${currentRemain} buổi` : `Kèm chuyển từ AG`;
        const issued = issueMonthCard(ss, newId, fullName, monthCardSessionsTotal, startDate, monthCardSegment, cardDiscountPercent, paymentStatus, noteDetails, referrer, 'Mới');
        monthCardPrice = issued.price;
      }

      return {
        status: 'success',
        studentId: newId,
        fullName,
        phone,
        packageCode,
        startDate: Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'),
        endDate: Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'),
        price: priceValue,
        ptCode,
        ptName: (function(){
          const ptLs = ss.getSheetByName('DanhSach_PT');
          if (ptLs) {
            const d = ptLs.getDataRange().getValues();
            const found = d.find(r => String(r[1]||'') === ptCode);
            return found ? (found[2] || '') : '';
          }
          return '';
        })(),
        monthCardPrice,
        monthCardSessions: monthCardSessionsTotal,
        promotion: promoDetails
      };
    } finally {
      try { docLock.releaseLock(); } catch(e) {}
    }
  } catch (e) {
    Logger.log('Lỗi registerPTFromNonPT: ' + e.message);
    throw e;
  }
}
function renewStudentLegacy(renewalData) {
  try {
    // Không dùng ScriptLock toàn hàm
    const spreadsheet = getSpreadsheet();
    const sheetName = renewalData.trainingType === 'NonPT' ? 'HV_Gym_NonPT' : 'HV_Gym_PT';
    const studentSheet = spreadsheet.getSheetByName(sheetName);
    const historySheet = spreadsheet.getSheetByName('LichSuDangKy');
    const data = studentSheet.getDataRange().getValues();
    const rowIndex = data.findIndex(row => row[1] === renewalData.studentId) + 1;

    if (rowIndex === 0) throw new Error('Học viên không tồn tại');

    const startDate = new Date(renewalData.startDate);
    const packageSheet = spreadsheet.getSheetByName(SHEET_NAMES.PACKAGES);
    const packages = packageSheet.getDataRange().getValues();
    const pkgHeaders = packages[0];
    const pkgIdx = pkgHeaders.reduce((a,h,i)=>(a[String(h || '').trim()]=i,a),{});
    const selectedPackage = packages.find(p => p[pkgIdx['Mã gói']] === renewalData.packageCode);
    if (!selectedPackage) throw new Error('Gói ' + renewalData.packageCode + ' không tồn tại');

    // Sử dụng hàm tinhNgayKetThucTuGoi để tính ngày kết thúc (không bảo lưu ngày)
    let endDate = tinhNgayKetThucTuGoi(renewalData.packageCode, startDate);
    if (!endDate) throw new Error('Không thể tính ngày kết thúc cho gói ' + renewalData.packageCode);

    let priceValue = parseInt(String(renewalData.price || '0').replace(/[^0-9]/g, '')) || 0;
    
    // Lấy số tháng từ gói
    const months = parseInt(selectedPackage[pkgIdx['Số tháng']]) || 1;
    
    // Apply promotion nếu active - xác định hình thức tập chính xác
    let promotionTrainingType = determineTrainingType(renewalData.trainingType, renewalData.packageCode);
    
    console.log(`Renew student - Gói: ${renewalData.packageCode}, Loại: ${promotionTrainingType}`);
    const promoDetails = applyPromotion(renewalData.packageCode, priceValue, promotionTrainingType, renewalData.groupSize || 1, months);
    
    if (promoDetails.applied) {
      console.log(`Áp dụng khuyến mãi: ${promoDetails.description}`);
    }
    
    // Áp dụng giảm giá linh hoạt
    let discountAmount = parseFloat(renewalData.discountAmount || 0);
    let discountPercent = parseFloat(renewalData.discountPercent || 0);
    
    if (discountAmount > 0) {
      priceValue = Math.max(0, priceValue - discountAmount);
    } else if (discountPercent > 0) {
      priceValue = Math.max(0, priceValue * (1 - discountPercent / 100));
    }
    
    let promotionNotes = '';
    if (promoDetails.applied) {
      priceValue = promoDetails.finalPrice;
      
      // Áp dụng lại giảm giá sau khi áp dụng khuyến mãi
      if (discountAmount > 0) {
        priceValue = Math.max(0, priceValue - discountAmount);
      } else if (discountPercent > 0) {
        priceValue = Math.max(0, priceValue * (1 - discountPercent / 100));
      }
      
      // Xử lý khuyến mãi cho NonPT (cộng buổi tập)
      if (promoDetails.bonusSessions > 0) {
        renewalData.sessions += promoDetails.bonusSessions;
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
      renewalData.notes = (renewalData.notes || '') + ` | ${promotionNotes}`;
    }

    const updateData = [
      data[rowIndex - 1][0], renewalData.studentId, data[rowIndex - 1][2], data[rowIndex - 1][3], data[rowIndex - 1][4],
      data[rowIndex - 1][5], renewalData.packageCode, ...(renewalData.trainingType && renewalData.trainingType.startsWith('PT') ? [renewalData.ptCode] : []),
      renewalData.sessions, renewalData.sessions, Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'),
      Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'), 'Đang tập', Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy'),
      data[rowIndex - 1][data[rowIndex - 1].length - 4], priceValue, renewalData.paymentStatus,
      renewalData.notes || ''
    ];
    // Khóa ngắn lúc ghi để tránh tranh chấp
    const docLock = LockService.getScriptLock();
    if (!docLock.tryLock(5000)) {
      throw new Error('⏳ Hệ thống đang xử lý tác vụ tự động. Vui lòng thử lại sau vài giây.');
    }
    try {
      studentSheet.getRange(rowIndex, 1, 1, updateData.length).setValues([updateData]);

      // ✅ Áp dụng màu xen kẽ dựa trên số dòng
      const isEvenRow = rowIndex % 2 === 0;
      studentSheet.getRange(rowIndex, 1, 1, studentSheet.getLastColumn())
        .setBackground(isEvenRow ? '#ffffff' : '#f6f8f9')
        .setFontColor('#000000');

      // ✅ Ghi lịch sử với quản lý số lần đăng ký
      const historyData = historySheet.getDataRange().getValues();
      const existingRegistrations = historyData.slice(1).filter(r => String(r[2]) === renewalData.studentId).length;
      const registrationType = `Gia hạn lần ${existingRegistrations + 1}`;
      const priceStr = Number(priceValue).toLocaleString('vi-VN');
      const nowStr = Utilities.formatDate(new Date(), 'GMT+7', 'yyyyMMdd');
      const autoGroup = (renewalData.packageCode && (renewalData.packageCode.includes('PT2:1') || renewalData.packageCode.includes('PT3:1')))
        ? ('GRP' + renewalData.packageCode + '_' + nowStr + '_' + Math.random().toString(36).slice(2,6).toUpperCase()) : '';
      const groupCode = renewalData.ptGroupId || autoGroup;
      
      const historyHeaders = historySheet.getRange(1, 1, 1, historySheet.getLastColumn()).getValues()[0];
      const historyMap = {
        'STT': historySheet.getLastRow(),
        'Thời gian': Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy HH:mm:ss'),
        'Mã HV': renewalData.studentId,
        'Họ tên': data[rowIndex - 1][2],
        'Hình thức tập': renewalData.trainingType === 'NonPT' ? 'Tự tập' : 'Tập có HLV',
        'Gói': renewalData.packageCode,
        'Mã PT': renewalData.trainingType && renewalData.trainingType.startsWith('PT') ? renewalData.ptCode : '',
        'Số buổi': renewalData.sessions,
        'Giá tiền': priceStr,
        'Ngày bắt đầu': Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'),
        'Ngày kết thúc': Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'),
        'Đăng ký (Mới/ Gia hạn/Chờ kích hoạt)': registrationType,
        'Ghi chú': renewalData.notes || '',
        'Người giới thiệu': renewalData.referrer || '',
        'Mã nhóm PT': groupCode
      };
      historySheet.appendRow(createRowFromMap(historyHeaders, historyMap));
    } finally {
      try { docLock.releaseLock(); } catch (e) {}
    }

    return { 
      status: 'success', 
      studentId: renewalData.studentId,
      fullName: data[rowIndex - 1][2],
      packageCode: renewalData.packageCode,
      startDate: Utilities.formatDate(startDate, 'GMT+7', 'dd/MM/yyyy'),
      endDate: Utilities.formatDate(endDate, 'GMT+7', 'dd/MM/yyyy'),
      price: priceValue,
      promotion: promoDetails
    };
  } catch (error) {
    Logger.log('Lỗi renewStudent: ' + error.message);
    throw error;
  }
}

// determineTrainingType moved to utils.gs
