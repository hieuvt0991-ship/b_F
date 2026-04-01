// ===== MODULE BÁO CÁO VÀ THỐNG KÊ QUẢN LÝ TRUNG TÂM =====

// ✅ Test function to ensure the file is loaded
function testReportsFile() {
  return "reports.gs is loaded successfully";
}

// ===== DASHBOARD: TỔNG HỢP RỦI RO & LIÊN HỆ =====
function getOrCreateDashboardSheet() {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName('Dashboard');
  if (!sheet) {
    sheet = ss.insertSheet('Dashboard');
  }
  const headers = [
    'Mã HV','Họ tên','SĐT','Hình thức','Gói đăng ký',
    'Số buổi còn lại','Ngày kết thúc','Số ngày còn lại','Trạng thái',
    'Số lần gia hạn thẻ','Có pending?','Ngày kích hoạt dự kiến'
  ];
  sheet.clear();
  sheet.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold');
  return sheet;
}

function buildDashboard() {
  const ss = getSpreadsheet();
  const nonPT = ss.getSheetByName(SHEET_NAMES.STUDENTS_NONPT);
  const pt = ss.getSheetByName(SHEET_NAMES.STUDENTS_PT);
  const history = ss.getSheetByName(SHEET_NAMES.REGISTRATION_HISTORY);
  if (!nonPT || !pt || !history) {
    return { status:'error', message:'Thiếu sheet dữ liệu (HV_Gym_NonPT/PT hoặc LichSuDangKy)' };
  }
  const dash = getOrCreateDashboardSheet();
  const today = new Date(); today.setHours(0,0,0,0);
  
  const histData = history.getDataRange().getValues();
  const hHeaders = histData[0];
  const hIdx = hHeaders.reduce((a,h,i)=>(a[h]=i,a),{});
  const pendingMap = {};
  const monthCardCountMap = {};
  for (let i=1;i<histData.length;i++) {
    const r = histData[i];
    const id = String(r[hIdx['Mã HV']]||'').toUpperCase().trim();
    if (!id) continue;
    const regType = String(r[hIdx['Đăng ký']]||'');
    if (regType === 'Chờ kích hoạt') {
      pendingMap[id] = r[hIdx['Ngày kích hoạt dự kiến']] || '';
    }
    const isCard = regType.toLowerCase().indexOf('thẻ')>=0;
    if (isCard) {
      monthCardCountMap[id] = (monthCardCountMap[id]||0)+1;
    }
  }
  
  const collectFromSheet = (sheet, trainingTypeLabel) => {
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return [];
    const headers = data[0];
    const idx = headers.reduce((a,h,i)=>(a[h]=i,a),{});
    const rows = [];
    for (let i=1;i<data.length;i++) {
      const row = data[i];
      const id = String(row[idx['Mã HV']]||'').toUpperCase().trim();
      const name = row[idx['Họ tên']] || '';
      const phone = row[idx['SĐT']] || '';
      const pkg = row[idx['Gói đăng ký']] || '';
      const remain = parseInt(row[idx['Số buổi còn lại']] || 0) || 0;
      const end = parseDate(row[idx['Ngày kết thúc']]);
      let daysLeft = '';
      if (end && !isNaN(end)) {
        const endOnly = new Date(end.getFullYear(), end.getMonth(), end.getDate());
        daysLeft = Math.ceil((endOnly - today)/86400000);
      } else {
        daysLeft = '';
      }
      const status = row[idx['Trạng thái']] || '';
      const mcCount = monthCardCountMap[id] || 0;
      const pendingDate = pendingMap[id] || '';
      const hasPending = !!pendingMap[id];
      
      const flagged = (remain <= PACKAGE_CONFIG.WARNING_SESSIONS) || 
                      ((typeof daysLeft==='number') && daysLeft <= PACKAGE_CONFIG.WARNING_DAYS) ||
                      hasPending || 
                      (remain === 0) || ((typeof daysLeft==='number') && daysLeft < 0);
      if (!flagged) continue;
      
      const dashHeaders = ['Mã HV','Họ tên','SĐT','Hình thức','Gói đăng ký','Số buổi còn lại','Ngày kết thúc','Số ngày còn lại','Trạng thái','Số lần gia hạn thẻ','Có pending?','Ngày kích hoạt dự kiến'];
      const dashMap = {
        'Mã HV': id,
        'Họ tên': name,
        'SĐT': phone,
        'Hình thức': trainingTypeLabel,
        'Gói đăng ký': pkg,
        'Số buổi còn lại': remain,
        'Ngày kết thúc': formatDate(end),
        'Số ngày còn lại': (typeof daysLeft === 'number') ? daysLeft : '',
        'Trạng thái': status,
        'Số lần gia hạn thẻ': mcCount,
        'Có pending?': hasPending ? 'Có' : 'Không',
        'Ngày kích hoạt dự kiến': hasPending ? (typeof pendingDate === 'object' ? formatDate(pendingDate) : pendingDate) : ''
      };
      
      rows.push(createRowFromMap(dashHeaders, dashMap));
    }
    return rows;
  };
  
  let rows = [];
  rows = rows.concat(collectFromSheet(nonPT, 'Tự tập'));
  rows = rows.concat(collectFromSheet(pt, 'Tập có HLV'));
  
  rows.sort((a,b)=>{
    const dlA = a[7]; const dlB = b[7];
    const numA = (typeof dlA==='number')?dlA:9999;
    const numB = (typeof dlB==='number')?dlB:9999;
    return numA - numB;
  });
  
  if (rows.length > 0) {
    dash.getRange(2,1,rows.length,rows[0].length).setValues(rows);
    // Format: Giá trị số ngày còn lại là number, còn lại như text/number tùy sheet
    dash.getRange(2,7,rows.length,1).setNumberFormat('@'); // Ngày kết thúc dạng text dd/MM/yyyy
    dash.getRange(2,8,rows.length,1).setNumberFormat('0'); // Số ngày còn lại
  }
  return { status:'success', count: rows.length };
}

// ===== HÀM HELPER TÍNH NGÀY LOẠI TRỪ CHỦ NHẬT =====
function calculateFiveDaysAgoExcludingSundays(today) {
  let daysToSubtract = 0;
  let currentDate = new Date(today);
  
  // Đếm ngược 5 ngày làm việc (loại trừ chủ nhật)
  while (daysToSubtract < 5) {
    currentDate.setDate(currentDate.getDate() - 1);
    // Chủ nhật = 0, không tính vào số ngày
    if (currentDate.getDay() !== 0) {
      daysToSubtract++;
    }
  }
  
  return currentDate;
}

// ===== HÀM HELPER TÍNH NGÀY LOẠI TRỪ CHỦ NHẬT (Giữ lại cho tương thích) =====
function calculateThreeDaysAgoExcludingSundays(today) {
  let daysToSubtract = 0;
  let currentDate = new Date(today);
  
  // Đếm ngược 3 ngày làm việc (loại trừ chủ nhật)
  while (daysToSubtract < 3) {
    currentDate.setDate(currentDate.getDate() - 1);
    // Chủ nhật = 0, không tính vào số ngày
    if (currentDate.getDay() !== 0) {
      daysToSubtract++;
    }
  }
  
  return currentDate;
}

// ===== HÀM TÍNH SỐ NGÀY LOẠI TRỪ CHỦ NHẬT =====
function calculateDaysExcludingSundays(fromDate, toDate) {
  let dayCount = 0;
  let currentDate = new Date(fromDate);
  const endDate = new Date(toDate);
  
  while (currentDate < endDate) {
    currentDate.setDate(currentDate.getDate() + 1);
    // Chủ nhật = 0, không tính vào số ngày
    if (currentDate.getDay() !== 0) {
      dayCount++;
    }
  }
  
  return dayCount;
}

// ===== HÀM QUẢN LÝ THÔNG TIN LIÊN HỆ HỌC VIÊN =====
function getOrCreateContactTrackingSheet() {
  const ss = getSpreadsheet();
  let contactSheet = ss.getSheetByName('Theo_Doi_Lien_He');
  
  if (!contactSheet) {
    contactSheet = ss.insertSheet('Theo_Doi_Lien_He');
    // ✅ OPTIMIZED: Tối ưu header, loại bỏ cột "Ngày tạo" trùng lặp với "Ngày liên hệ"
    const headers = [
      'Mã HV', 'Họ tên', 'SĐT', 'Ngày liên hệ', 'Người liên hệ', 'Trạng thái liên hệ', 
      'Nội dung phản hồi từ HV', 'Ghi chú'
    ];
    contactSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    contactSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    
    // Định dạng cột SĐT để hiển thị đầy đủ số 0 đầu
    const phoneColumn = 3; // Cột C (SĐT)
    contactSheet.getRange(2, phoneColumn, contactSheet.getMaxRows() - 1, 1).setNumberFormat('@'); // Text format
  }
  
  return contactSheet;
}

// ✅ OPTIMIZED: Tìm thông tin học viên CHỈ TRONG SHEET TỰ TẬP (vì cảnh báo chỉ dành cho học viên tự tập)
function markStudentAsContacted(studentId, contactPerson, contactContent, notes = '') {
  try {
    const contactSheet = getOrCreateContactTrackingSheet();
    const today = new Date();
    const ss = getSpreadsheet();
    
    let studentName = '';
    let studentPhone = '';
    
    // ✅ OPTIMIZED: Chỉ tìm trong sheet HV_Gym_NonPT vì cảnh báo chỉ dành cho học viên tự tập
    const nonPTSheet = ss.getSheetByName('HV_Gym_NonPT');
    if (nonPTSheet) {
      const nonPTData = nonPTSheet.getDataRange().getValues();
      const nonPTHeaders = nonPTData[0];
      const nonPTIdx = nonPTHeaders.reduce((a, h, i) => (a[h.trim()] = i, a), {});
      
      for (let i = 1; i < nonPTData.length; i++) {
        const row = nonPTData[i];
        if (row[nonPTIdx['Mã HV']] === studentId) {
          studentName = row[nonPTIdx['Họ tên']] || '';
          studentPhone = formatPhoneNumberForDisplay(row[nonPTIdx['SĐT']] || '');
          break;
        }
      }
    }
    
    // ✅ REMOVED: Không tìm trong sheet PT nữa vì cảnh báo chỉ dành cho học viên tự tập
    
    const contactHeaders = contactSheet.getRange(1, 1, 1, contactSheet.getLastColumn()).getValues()[0];
    const contactMap = {
      'Mã HV': studentId,
      'Họ tên': studentName,
      'SĐT': studentPhone,
      'Ngày liên hệ': formatDate(today),
      'Người liên hệ': contactPerson,
      'Trạng thái liên hệ': 'Đã liên hệ',
      'Nội dung phản hồi từ HV': contactContent,
      'Ghi chú': notes
    };
    
    contactSheet.appendRow(createRowFromMap(contactHeaders, contactMap));
    
    return {
      status: 'success',
      message: 'Đã ghi nhận liên hệ thành công',
      studentName: studentName,
      studentPhone: studentPhone
    };
  } catch (error) {
    Logger.log('Error in markStudentAsContacted: ' + error.message);
    return {
      status: 'error',
      message: error.message
    };
  }
}

// Hàm cập nhật trạng thái liên hệ
function updateContactStatus(studentId, contactStatus, notes = '') {
  try {
    const contactSheet = getOrCreateContactTrackingSheet();
    const data = contactSheet.getDataRange().getValues();
    const headers = data[0];
    const idx = headers.reduce((a, h, i) => (a[h.trim()] = i, a), {});
    const today = new Date();
    
    // Tìm bản ghi gần nhất của học viên
    for (let i = data.length - 1; i >= 1; i--) {
      const row = data[i];
      if (row[idx['Mã HV']] === studentId) {
        // Cập nhật trạng thái liên hệ
        contactSheet.getRange(i + 1, idx['Trạng thái liên hệ'] + 1).setValue(contactStatus);
        contactSheet.getRange(i + 1, idx['Ngày liên hệ'] + 1).setValue(formatDate(today));
        if (notes) {
          contactSheet.getRange(i + 1, idx['Ghi chú'] + 1).setValue(notes);
        }
        break;
      }
    }
    
    return { status: 'success', message: 'Đã cập nhật trạng thái liên hệ' };
  } catch (error) {
    Logger.log('Error in updateContactStatus: ' + error.message);
    return { status: 'error', message: error.message };
  }
}

// ✅ OPTIMIZED: Tìm thông tin học viên CHỈ TRONG SHEET TỰ TẬP (vì cảnh báo chỉ dành cho học viên tự tập)
function markStudentAsContactedWithStatus(studentId, contactPerson, contactContent, contactStatus, notes = '', isCalled = false) {
  try {
    const contactSheet = getOrCreateContactTrackingSheet();
    const today = new Date();
    const ss = getSpreadsheet();
    
    let studentName = '';
    let studentPhone = '';
    
    // ✅ OPTIMIZED: Chỉ tìm trong sheet HV_Gym_NonPT vì cảnh báo chỉ dành cho học viên tự tập
    const nonPTSheet = ss.getSheetByName('HV_Gym_NonPT');
    if (nonPTSheet) {
      const nonPTData = nonPTSheet.getDataRange().getValues();
      const nonPTHeaders = nonPTData[0];
      const nonPTIdx = nonPTHeaders.reduce((a, h, i) => (a[h.trim()] = i, a), {});
      
      for (let i = 1; i < nonPTData.length; i++) {
        const row = nonPTData[i];
        if (row[nonPTIdx['Mã HV']] === studentId) {
          studentName = row[nonPTIdx['Họ tên']] || '';
          studentPhone = formatPhoneNumberForDisplay(row[nonPTIdx['SĐT']] || '');
          break;
        }
      }
    }
    
    // ✅ REMOVED: Không tìm trong sheet PT nữa vì cảnh báo chỉ dành cho học viên tự tập
    
    const newRow = [
      studentId,
      studentName,
      studentPhone,
      formatDate(today),
      contactPerson,
      contactStatus, // Trạng thái liên hệ
      contactContent, // Nội dung phản hồi từ HV
      notes
    ];
    
    contactSheet.appendRow(newRow);
    
    return {
      status: 'success',
      message: 'Đã ghi nhận thông tin liên hệ với trạng thái chi tiết',
      studentName: studentName,
      studentPhone: studentPhone,
      contactStatus: contactStatus
    };
  } catch (error) {
    Logger.log('Error in markStudentAsContactedWithStatus: ' + error.message);
    return {
      status: 'error',
      message: error.message
    };
  }
}

// Hàm định dạng số điện thoại để hiển thị đầy đủ số 0 đầu
function formatPhoneNumberForDisplay(phone) {
  if (!phone) return '';
  
  // Chuyển đổi về string và loại bỏ khoảng trắng
  let cleanPhone = String(phone).trim();
  
  // Loại bỏ các ký tự không phải số
  cleanPhone = cleanPhone.replace(/\D/g, '');
  
  // Nếu số điện thoại có 9 chữ số, thêm số 0 đầu
  if (cleanPhone.length === 9) {
    cleanPhone = '0' + cleanPhone;
  }
  
  // Nếu số điện thoại bắt đầu bằng +84, chuyển về 0
  if (cleanPhone.startsWith('84') && cleanPhone.length === 11) {
    cleanPhone = '0' + cleanPhone.substring(2);
  }
  
  return cleanPhone;
}
// Hàm xử lý trường hợp dùng chung SĐT
function getStudentsByPhone(phoneNumber) {
  try {
    const ss = getSpreadsheet();
    const studentsWithSamePhone = [];
    
    // Kiểm tra trong sheet HV_Gym_NonPT
    const nonPTSheet = ss.getSheetByName('HV_Gym_NonPT');
    if (nonPTSheet) {
      const nonPTData = nonPTSheet.getDataRange().getValues();
      const nonPTHeaders = nonPTData[0];
      const nonPTIdx = nonPTHeaders.reduce((a, h, i) => (a[h.trim()] = i, a), {});
      
      for (let i = 1; i < nonPTData.length; i++) {
        const row = nonPTData[i];
        const studentPhone = formatPhoneNumberForDisplay(row[nonPTIdx['SĐT']]);
        
        if (studentPhone && studentPhone.toString().trim() === formatPhoneNumberForDisplay(phoneNumber).toString().trim()) {
          studentsWithSamePhone.push({
            studentId: row[nonPTIdx['Mã HV']],
            fullName: row[nonPTIdx['Họ tên']],
            phone: studentPhone,
            trainingType: 'Tự tập',
            status: row[nonPTIdx['Trạng thái']]
          });
        }
      }
    }
    
    return studentsWithSamePhone;
  } catch (error) {
    Logger.log('Error in getStudentsByPhone: ' + error.message);
    return [];
  }
}

// Hàm đánh dấu liên hệ cho nhiều học viên cùng SĐT
function markMultipleStudentsAsContacted(phoneNumber, contactPerson, contactContent, studentStatuses, notes = '') {
  try {
    const studentsWithSamePhone = getStudentsByPhone(phoneNumber);
    const results = [];
    
    for (const student of studentsWithSamePhone) {
      const studentStatus = studentStatuses[student.studentId] || 'Đã liên hệ';
      const studentNotes = `${notes} - Liên hệ chung SĐT với ${studentsWithSamePhone.length} học viên`;
      
      // Ghi nhận liên hệ cho từng học viên
      const result = markStudentAsContacted(student.studentId, contactPerson, contactContent, studentNotes);
      
      // Cập nhật trạng thái riêng cho từng học viên
      if (result.status === 'success') {
        updateContactStatus(student.studentId, studentStatus, studentNotes);
      }
      
      results.push({
        studentId: student.studentId,
        studentName: student.fullName,
        status: result.status,
        contactStatus: studentStatus
      });
    }
    
    return {
      status: 'success',
      message: `Đã ghi nhận liên hệ cho ${results.length} học viên cùng SĐT`,
      results: results
    };
  } catch (error) {
    Logger.log('Error in markMultipleStudentsAsContacted: ' + error.message);
    return {
      status: 'error',
      message: error.message
    };
  }
}

// ✅ OPTIMIZED: Hàm lấy danh sách học viên đã liên hệ trong vòng 5 ngày
function getRecentlyContactedStudents() {
  try {
    const startTime = new Date().getTime();
    const contactSheet = getOrCreateContactTrackingSheet();
    const data = contactSheet.getDataRange().getValues();
    
    if (data.length <= 1) return []; // Chỉ có header
    
    const headers = data[0];
    const idx = headers.reduce((a, h, i) => (a[h.trim()] = i, a), {});
    
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const fiveDaysAgo = new Date(today);
    fiveDaysAgo.setDate(today.getDate() - 5);
    
    // ✅ OPTIMIZED: Sử dụng Set để tránh trùng lặp và tăng tốc độ tìm kiếm
    const recentlyContactedSet = new Set();
    
    // ✅ OPTIMIZED: Chỉ lấy các cột cần thiết
    const studentIdCol = idx['Mã HV'];
    const contactDateCol = idx['Ngày liên hệ'];
    const contactStatusCol = idx['Trạng thái liên hệ'];
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const lastContactDate = parseDate(row[contactDateCol]);
      const contactStatus = row[contactStatusCol];
      
      // Nếu đã liên hệ trong vòng 5 ngày và trạng thái không phải "Cần liên hệ lại"
      if (lastContactDate && lastContactDate >= fiveDaysAgo && contactStatus !== 'Cần liên hệ lại') {
        recentlyContactedSet.add(row[studentIdCol]);
      }
    }
    
    const endTime = new Date().getTime();
    Logger.log(`⚡ getRecentlyContactedStudents processed ${data.length - 1} records in ${endTime - startTime}ms`);
    
    return Array.from(recentlyContactedSet);
  } catch (error) {
    Logger.log('Error in getRecentlyContactedStudents: ' + error.message);
    return [];
  }
}

function getContactedStudents() {
  try {
    const contactSheet = getOrCreateContactTrackingSheet();
    const data = contactSheet.getDataRange().getValues();
    
    if (data.length <= 1) return []; // Chỉ có header
    
    const headers = data[0];
    const idx = headers.reduce((a, h, i) => (a[h.trim()] = i, a), {});
    
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    
    const contactedToday = [];
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const contactDate = parseDate(row[idx['Ngày liên hệ']]);
      
      if (contactDate && sameDay(contactDate, today)) {
        contactedToday.push(row[idx['Mã HV']]);
      }
    }
    
    return contactedToday;
  } catch (error) {
    Logger.log('Error in getContactedStudents: ' + error.message);
    return [];
  }
}

// ===== HÀM CẢNH BÁO HỌC VIÊN KHÔNG CHECK-IN QUÁ 5 NGÀY =====
function checkInactiveStudents() {
  try {
    const startTime = new Date().getTime(); // ✅ FIXED: Khai báo startTime để tính thời gian xử lý
    const ss = getSpreadsheet();
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const fiveDaysAgo = calculateFiveDaysAgoExcludingSundays(today);
    
    // Lấy danh sách học viên đã được liên hệ trong vòng 5 ngày (trừ trường hợp cần liên hệ lại)
    const recentlyContactedStudents = getRecentlyContactedStudents();
    
    // Lấy danh sách học viên cần liên hệ lần 2 (đã liên hệ lần 1 nhưng sau 5 ngày vẫn chưa check-in)
    const studentsNeedingSecondReminder = getStudentsNeedingSecondReminder();
    
    let inactiveStudents = [];
    let secondReminderStudents = [];
    
    // ✅ OPTIMIZED: CHỈ XỬ LÝ SHEET HV_Gym_NonPT (TỰ TẬP)
    // Lý do: Cảnh báo chỉ dành cho học viên tự tập, học viên PT đã có HLV theo dõi
    const nonPTSheet = ss.getSheetByName('HV_Gym_NonPT');
    if (nonPTSheet) {
      const nonPTData = nonPTSheet.getDataRange().getValues();
      const nonPTHeaders = nonPTData[0];
      const nonPTIdx = nonPTHeaders.reduce((a, h, i) => (a[h.trim()] = i, a), {});
      
      // ✅ OPTIMIZED: Tạo Set cho tìm kiếm nhanh hơn
      const recentlyContactedSet = new Set(recentlyContactedStudents);
      const secondReminderSet = new Set(studentsNeedingSecondReminder);
      
      // ✅ OPTIMIZED: Chỉ lặp qua dữ liệu một lần
      for (let i = 1; i < nonPTData.length; i++) {
        const row = nonPTData[i];
        const studentId = row[nonPTIdx['Mã HV']];
        const status = row[nonPTIdx['Trạng thái']];
        const remainingSessions = parseInt(row[nonPTIdx['Số buổi còn lại']] || 0);
        
        // ✅ OPTIMIZED: Kiểm tra điều kiện cơ bản trước để thoát sớm
        if (status !== 'Đang tập' || remainingSessions <= 0) {
          continue;
        }
        
        const fullName = row[nonPTIdx['Họ tên']];
        const phone = row[nonPTIdx['SĐT']];
        const lastCheckIn = row[nonPTIdx['Ngày check-in gần nhất']];
        
        let lastCheckInDate = null;
        
        // ✅ OPTIMIZED: Xử lý ngày check-in hiệu quả hơn
        if (lastCheckIn) {
          if (lastCheckIn instanceof Date && !isNaN(lastCheckIn.getTime())) {
            lastCheckInDate = lastCheckIn;
          } else if (typeof lastCheckIn === 'string' && lastCheckIn.trim() !== '') {
            lastCheckInDate = parseDate(lastCheckIn.trim());
          }
        }
        
        // ✅ OPTIMIZED: Sử dụng Set.has() thay vì Array.includes() cho hiệu suất tốt hơn
        if (secondReminderSet.has(studentId)) {
          secondReminderStudents.push({
            studentId: studentId,
            fullName: fullName,
            phone: phone,
            trainingType: 'Tự tập',
            lastCheckIn: lastCheckInDate ? formatDate(lastCheckInDate) : 'Chưa có',
            daysSinceLastCheckIn: lastCheckInDate ? calculateDaysExcludingSundays(lastCheckInDate, today) : 'N/A',
            remainingSessions: remainingSessions,
            reminderType: 'Lần 2'
          });
        }
        // Nếu không có check-in hoặc check-in cuối > 5 ngày và chưa được liên hệ trong vòng 5 ngày
        else if ((!lastCheckInDate || lastCheckInDate < fiveDaysAgo) && !recentlyContactedSet.has(studentId)) {
          inactiveStudents.push({
            studentId: studentId,
            fullName: fullName,
            phone: phone,
            trainingType: 'Tự tập',
            lastCheckIn: lastCheckInDate ? formatDate(lastCheckInDate) : 'Chưa có',
            daysSinceLastCheckIn: lastCheckInDate ? calculateDaysExcludingSundays(lastCheckInDate, today) : 'N/A',
            remainingSessions: remainingSessions,
            packageCode: row[nonPTIdx['Gói đăng ký']] || '',
            reminderType: 'Lần 1'
          });
        }
      }
    }
    
    // ✅ REMOVED: Không xử lý sheet PT nữa vì cảnh báo chỉ dành cho học viên tự tập
    
    // Kết hợp cả hai loại học viên cần chăm sóc
    const allStudentsNeedingCare = [...inactiveStudents, ...secondReminderStudents];
    
    // ✅ OPTIMIZED: Sử dụng map hiệu quả hơn
    const formattedStudents = allStudentsNeedingCare.map(student => ({
      studentId: student.studentId,
      fullName: student.fullName,
      phone: formatPhoneNumberForDisplay(student.phone),
      trainingType: student.trainingType,
      lastCheck: student.lastCheckIn,
      remainingSessions: student.remainingSessions,
      reminderType: student.reminderType,
      packageCode: student.packageCode || ''
    }));
    
    // ✅ PERFORMANCE LOG: Ghi lại thời gian xử lý
    const endTime = new Date().getTime();
    const processingTime = endTime - startTime;
    Logger.log(`checkInactiveStudents completed in ${processingTime}ms - Found ${allStudentsNeedingCare.length} students needing care`);
    
    return {
      status: 'success',
      data: formattedStudents,
      totalInactive: allStudentsNeedingCare.length,
      firstReminders: inactiveStudents.length,
      secondReminders: secondReminderStudents.length,
      checkDate: formatDate(today),
      processingTime: processingTime, // Thêm thông tin thời gian xử lý
      message: `Tìm thấy ${allStudentsNeedingCare.length} học viên cần chăm sóc (${inactiveStudents.length} lần 1, ${secondReminderStudents.length} lần 2) - Xử lý trong ${processingTime}ms`
    };
    
  } catch (error) {
    Logger.log('Error in checkInactiveStudents: ' + error.message);
    return {
      status: 'error',
      message: error.message
    };
  }
}

// ===== HÀM THỐNG KÊ ĐIỂM DANH =====
function generateAttendanceReport(period = 'today', startDate = null, endDate = null) {
  try {
    const ss = getSpreadsheet();
    const attendanceSheet = ss.getSheetByName('LichSuDiemDanh');
    
    if (!attendanceSheet) {
      throw new Error('Không tìm thấy sheet LichSuDiemDanh');
    }
    
    const data = attendanceSheet.getDataRange().getValues();
    const headers = data[0];
    const idx = headers.reduce((a, h, i) => (a[h.trim()] = i, a), {});
    
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    
    let filterStartDate, filterEndDate;
    
    // Xác định khoảng thời gian lọc
    switch (period) {
      case 'today':
        filterStartDate = new Date(today);
        filterEndDate = new Date(today);
        filterEndDate.setHours(23, 59, 59, 999);
        break;
      case 'week':
        const startOfWeek = new Date(today);
        startOfWeek.setDate(today.getDate() - today.getDay() + 1); // Thứ 2
        filterStartDate = startOfWeek;
        filterEndDate = new Date(startOfWeek);
        filterEndDate.setDate(startOfWeek.getDate() + 6); // Chủ nhật
        filterEndDate.setHours(23, 59, 59, 999);
        break;
      case 'month':
        filterStartDate = new Date(today.getFullYear(), today.getMonth(), 1);
        filterEndDate = new Date(today.getFullYear(), today.getMonth() + 1, 0);
        filterEndDate.setHours(23, 59, 59, 999);
        break;
      case 'custom':
        if (!startDate || !endDate) {
          throw new Error('Cần cung cấp startDate và endDate cho period custom');
        }
        filterStartDate = parseDate(startDate);
        filterEndDate = parseDate(endDate);
        filterEndDate.setHours(23, 59, 59, 999);
        break;
      default:
        throw new Error('Period không hợp lệ. Sử dụng: today, week, month, custom');
    }
    
    let totalAttendance = 0;
    let nonPTCount = 0;
    let ptCount = 0;
    let dailyStats = {};
    let studentStats = {};
    
    // Lọc và thống kê dữ liệu
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const checkInDateStr = row[idx['Ngày check-in']];
      const studentId = row[idx['Mã HV']];
      const fullName = row[idx['Họ tên']];
      const trainingType = row[idx['Loại hình tập']];
      
      if (!checkInDateStr) continue;
      
      const checkInDate = parseDate(checkInDateStr);
      if (!checkInDate || checkInDate < filterStartDate || checkInDate > filterEndDate) {
        continue;
      }
      
      totalAttendance++;
      
      // Thống kê theo loại hình tập
      if (trainingType && trainingType.toLowerCase().includes('pt')) {
        ptCount++;
      } else {
        nonPTCount++;
      }
      
      // Thống kê theo ngày
      const dateKey = formatDate(checkInDate);
      if (!dailyStats[dateKey]) {
        dailyStats[dateKey] = { total: 0, nonPT: 0, pt: 0 };
      }
      dailyStats[dateKey].total++;
      if (trainingType && trainingType.toLowerCase().includes('pt')) {
        dailyStats[dateKey].pt++;
      } else {
        dailyStats[dateKey].nonPT++;
      }
      
      // Thống kê theo học viên
      if (!studentStats[studentId]) {
        studentStats[studentId] = {
          fullName: fullName,
          totalSessions: 0,
          trainingType: trainingType
        };
      }
      studentStats[studentId].totalSessions++;
    }
    
    return {
      status: 'success',
      period: period,
      startDate: formatDate(filterStartDate),
      endDate: formatDate(filterEndDate),
      summary: {
        totalAttendance: totalAttendance,
        nonPTAttendance: nonPTCount,
        ptAttendance: ptCount,
        averageDaily: period === 'today' ? totalAttendance : Math.round(totalAttendance / Object.keys(dailyStats).length || 0)
      },
      dailyStats: dailyStats,
      topStudents: Object.entries(studentStats)
        .sort(([,a], [,b]) => b.totalSessions - a.totalSessions)
        .slice(0, 10)
        .map(([id, stats]) => ({ studentId: id, ...stats }))
    };
    
  } catch (error) {
    Logger.log('Error in generateAttendanceReport: ' + error.message);
    return {
      status: 'error',
      message: error.message
    };
  }
}

// ===== HÀM THỐNG KÊ ĐĂNG KÝ =====
function generateRegistrationReport(period = 'today', startDate = null, endDate = null) {
  try {
    const ss = getSpreadsheet();
    const registrationSheet = ss.getSheetByName('LichSuDangKy');
    
    if (!registrationSheet) {
      throw new Error('Không tìm thấy sheet LichSuDangKy');
    }
    
    const data = registrationSheet.getDataRange().getValues();
    const headers = data[0];
    const idx = headers.reduce((a, h, i) => (a[h.trim()] = i, a), {});
    
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    
    let filterStartDate, filterEndDate;
    
    // Xác định khoảng thời gian lọc
    switch (period) {
      case 'today':
        filterStartDate = new Date(today);
        filterEndDate = new Date(today);
        filterEndDate.setHours(23, 59, 59, 999);
        break;
      case 'week':
        const startOfWeek = new Date(today);
        startOfWeek.setDate(today.getDate() - today.getDay() + 1);
        filterStartDate = startOfWeek;
        filterEndDate = new Date(startOfWeek);
        filterEndDate.setDate(startOfWeek.getDate() + 6);
        filterEndDate.setHours(23, 59, 59, 999);
        break;
      case 'month':
        filterStartDate = new Date(today.getFullYear(), today.getMonth(), 1);
        filterEndDate = new Date(today.getFullYear(), today.getMonth() + 1, 0);
        filterEndDate.setHours(23, 59, 59, 999);
        break;
      case 'custom':
        if (!startDate || !endDate) {
          throw new Error('Cần cung cấp startDate và endDate cho period custom');
        }
        filterStartDate = parseDate(startDate);
        filterEndDate = parseDate(endDate);
        filterEndDate.setHours(23, 59, 59, 999);
        break;
      default:
        throw new Error('Period không hợp lệ. Sử dụng: today, week, month, custom');
    }
    
    let totalRegistrations = 0;
    let newRegistrations = 0;
    let renewals = 0;
    let totalRevenue = 0;
    let nonPTRegistrations = 0;
    let ptRegistrations = 0;
    let dailyStats = {};
    let packageStats = {};
    
    // Lọc và thống kê dữ liệu
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const registrationDateStr = row[idx['Ngày đăng ký']];
      const trainingType = row[idx['Loại hình tập']];
      const packageCode = row[idx['Gói đăng ký']];
      const price = parseInt(String(row[idx['Giá tiền']] || '0').replace(/[^0-9]/g, '')) || 0;
      const registrationType = row[idx['Loại đăng ký']];
      
      if (!registrationDateStr) continue;
      
      const registrationDate = parseDate(registrationDateStr);
      if (!registrationDate || registrationDate < filterStartDate || registrationDate > filterEndDate) {
        continue;
      }
      
      totalRegistrations++;
      totalRevenue += price;
      
      // Phân loại đăng ký mới vs gia hạn
      if (registrationType && registrationType.includes('Đăng ký mới')) {
        newRegistrations++;
      } else {
        renewals++;
      }
      
      // Thống kê theo loại hình tập
      if (trainingType && trainingType.toLowerCase().includes('hlv')) {
        ptRegistrations++;
      } else {
        nonPTRegistrations++;
      }
      
      // Thống kê theo ngày
      const dateKey = formatDate(registrationDate);
      if (!dailyStats[dateKey]) {
        dailyStats[dateKey] = { total: 0, new: 0, renewal: 0, revenue: 0 };
      }
      dailyStats[dateKey].total++;
      dailyStats[dateKey].revenue += price;
      if (registrationType && registrationType.includes('Đăng ký mới')) {
        dailyStats[dateKey].new++;
      } else {
        dailyStats[dateKey].renewal++;
      }
      
      // Thống kê theo gói
      if (!packageStats[packageCode]) {
        packageStats[packageCode] = { count: 0, revenue: 0 };
      }
      packageStats[packageCode].count++;
      packageStats[packageCode].revenue += price;
    }
    
    return {
      status: 'success',
      period: period,
      startDate: formatDate(filterStartDate),
      endDate: formatDate(filterEndDate),
      summary: {
        totalRegistrations: totalRegistrations,
        newRegistrations: newRegistrations,
        renewals: renewals,
        totalRevenue: totalRevenue,
        nonPTRegistrations: nonPTRegistrations,
        ptRegistrations: ptRegistrations,
        averageDaily: period === 'today' ? totalRegistrations : Math.round(totalRegistrations / Object.keys(dailyStats).length || 0),
        averageRevenue: Math.round(totalRevenue / totalRegistrations || 0)
      },
      dailyStats: dailyStats,
      topPackages: Object.entries(packageStats)
        .sort(([,a], [,b]) => b.count - a.count)
        .slice(0, 10)
        .map(([code, stats]) => ({ packageCode: code, ...stats }))
    };
    
  } catch (error) {
    Logger.log('Error in generateRegistrationReport: ' + error.message);
    return {
      status: 'error',
      message: error.message
    };
  }
}

// ===== HÀM TẠO DASHBOARD QUẢN LÝ TỔNG THỂ =====
function generateManagementDashboard() {
  try {
    const today = new Date();
    
    // Lấy báo cáo hôm nay
    const todayAttendance = generateAttendanceReport('today');
    const todayRegistration = generateRegistrationReport('today');
    
    // Lấy báo cáo tuần này
    const weekAttendance = generateAttendanceReport('week');
    const weekRegistration = generateRegistrationReport('week');
    
    // Lấy báo cáo tháng này
    const monthAttendance = generateAttendanceReport('month');
    const monthRegistration = generateRegistrationReport('month');
    
    // Kiểm tra học viên cần chăm sóc
    const inactiveStudents = checkInactiveStudents();
    
    // Thống kê tổng quan
    const ss = getSpreadsheet();
    const nonPTSheet = ss.getSheetByName('HV_Gym_NonPT');
    const ptSheet = ss.getSheetByName('HV_Gym_PT');
    
    let totalActiveStudents = 0;
    let totalNonPTActive = 0;
    let totalPTActive = 0;
    
    if (nonPTSheet) {
      const nonPTData = nonPTSheet.getDataRange().getValues();
      const nonPTHeaders = nonPTData[0];
      const nonPTIdx = nonPTHeaders.reduce((a, h, i) => (a[h.trim()] = i, a), {});
      
      for (let i = 1; i < nonPTData.length; i++) {
        const row = nonPTData[i];
        const status = row[nonPTIdx['Trạng thái']];
        const remainingSessions = parseInt(row[nonPTIdx['Số buổi còn lại']] || 0);
        
        if (status === 'Đang tập' && remainingSessions > 0) {
          totalActiveStudents++;
          totalNonPTActive++;
        }
      }
    }
    
    if (ptSheet) {
      const ptData = ptSheet.getDataRange().getValues();
      const ptHeaders = ptData[0];
      const ptIdx = ptHeaders.reduce((a, h, i) => (a[h.trim()] = i, a), {});
      
      for (let i = 1; i < ptData.length; i++) {
        const row = ptData[i];
        const status = row[ptIdx['Trạng thái']];
        const remainingSessions = parseInt(row[ptIdx['Số buổi còn lại']] || 0);
        
        if (status === 'Đang tập' && remainingSessions > 0) {
          totalActiveStudents++;
          totalPTActive++;
        }
      }
    }
    
    return {
      status: 'success',
      generatedAt: formatDateTime(today),
      overview: {
        totalActiveStudents: totalActiveStudents,
        totalNonPTActive: totalNonPTActive,
        totalPTActive: totalPTActive,
        studentsNeedCare: inactiveStudents.totalInactive
      },
      today: {
        attendance: todayAttendance.summary,
        registration: todayRegistration.summary
      },
      thisWeek: {
        attendance: weekAttendance.summary,
        registration: weekRegistration.summary
      },
      thisMonth: {
        attendance: monthAttendance.summary,
        registration: monthRegistration.summary
      },
      alerts: {
        inactiveStudents: inactiveStudents.data.slice(0, 5)
      }
    };
    
  } catch (error) {
    Logger.log('Error in generateManagementDashboard: ' + error.message);
    return {
      status: 'error',
      message: error.message
    };
  }
}

// ===== HÀM XUẤT BÁO CÁO RA HTML =====
function exportReportToHTML(reportType = 'dashboard') {
  try {
    let reportData;
    let htmlContent = '';
    
    switch (reportType) {
      case 'dashboard':
        reportData = generateManagementDashboard();
        htmlContent = generateDashboardHTML(reportData);
        break;
      case 'inactive':
        reportData = checkInactiveStudents();
        htmlContent = generateInactiveStudentsHTML(reportData);
        break;
      case 'attendance':
        reportData = generateAttendanceReport('month');
        htmlContent = generateAttendanceHTML(reportData);
        break;
      case 'registration':
        reportData = generateRegistrationReport('month');
        htmlContent = generateRegistrationHTML(reportData);
        break;
      default:
        throw new Error('Loại báo cáo không hợp lệ');
    }
    
    return {
      status: 'success',
      htmlContent: htmlContent,
      reportData: reportData
    };
    
  } catch (error) {
    Logger.log('Error in exportReportToHTML: ' + error.message);
    return {
      status: 'error',
      message: error.message
    };
  }
}

// ===== HÀM TẠO HTML CHO DASHBOARD =====
function generateDashboardHTML(data) {
  if (data.status !== 'success') {
    return `<div class="error">Lỗi: ${data.message}</div>`;
  }
  
  return `
    <div class="dashboard">
      <h1>📊 DASHBOARD QUẢN LÝ TRUNG TÂM GYM</h1>
      <p><strong>Cập nhật:</strong> ${data.generatedAt}</p>
      
      <div class="overview">
        <h2>🎯 TỔNG QUAN</h2>
        <div class="stats-grid">
          <div class="stat-card">
            <h3>${data.overview.totalActiveStudents}</h3>
            <p>Tổng HV đang tập</p>
          </div>
          <div class="stat-card">
            <h3>${data.overview.totalNonPTActive}</h3>
            <p>HV tự tập</p>
          </div>
          <div class="stat-card">
            <h3>${data.overview.totalPTActive}</h3>
            <p>HV tập có HLV</p>
          </div>
          <div class="stat-card alert">
            <h3>${data.overview.studentsNeedCare}</h3>
            <p>HV cần chăm sóc</p>
          </div>
        </div>
      </div>
      
      <div class="today-stats">
        <h2>📅 HÔM NAY</h2>
        <div class="stats-row">
          <div class="stat-group">
            <h4>Điểm danh: ${data.today.attendance.totalAttendance}</h4>
            <p>Tự tập: ${data.today.attendance.nonPTAttendance} | Có HLV: ${data.today.attendance.ptAttendance}</p>
          </div>
          <div class="stat-group">
            <h4>Đăng ký: ${data.today.registration.totalRegistrations}</h4>
            <p>Doanh thu: ${data.today.registration.totalRevenue.toLocaleString('vi-VN')} VNĐ</p>
          </div>
        </div>
      </div>
      
      <div class="week-stats">
        <h2>📊 TUẦN NÀY</h2>
        <div class="stats-row">
          <div class="stat-group">
            <h4>Điểm danh: ${data.thisWeek.attendance.totalAttendance}</h4>
            <p>TB/ngày: ${data.thisWeek.attendance.averageDaily}</p>
          </div>
          <div class="stat-group">
            <h4>Đăng ký: ${data.thisWeek.registration.totalRegistrations}</h4>
            <p>Doanh thu: ${data.thisWeek.registration.totalRevenue.toLocaleString('vi-VN')} VNĐ</p>
          </div>
        </div>
      </div>
      
      <div class="month-stats">
        <h2>📈 THÁNG NÀY</h2>
        <div class="stats-row">
          <div class="stat-group">
            <h4>Điểm danh: ${data.thisMonth.attendance.totalAttendance}</h4>
            <p>TB/ngày: ${data.thisMonth.attendance.averageDaily}</p>
          </div>
          <div class="stat-group">
            <h4>Đăng ký: ${data.thisMonth.registration.totalRegistrations}</h4>
            <p>Doanh thu: ${data.thisMonth.registration.totalRevenue.toLocaleString('vi-VN')} VNĐ</p>
          </div>
        </div>
      </div>
      
      ${data.alerts.inactiveStudents.length > 0 ? `
      <div class="alerts">
        <h2>⚠️ HỌC VIÊN CẦN CHĂM SÓC</h2>
        <table>
          <tr><th>Mã HV</th><th>Họ tên</th><th>SĐT</th><th>Loại</th><th>Check-in cuối</th><th>Số ngày</th></tr>
          ${data.alerts.inactiveStudents.map(student => `
            <tr>
              <td>${student.studentId}</td>
              <td>${student.fullName}</td>
              <td>${student.phone}</td>
              <td>${student.trainingType}</td>
              <td>${student.lastCheckIn}</td>
              <td>${student.daysSinceLastCheckIn} ngày</td>
            </tr>
          `).join('')}
        </table>
      </div>
      ` : ''}
    </div>
    
    <style>
      .dashboard { font-family: Arial, sans-serif; max-width: 1200px; margin: 0 auto; padding: 20px; }
      .stats-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 15px; margin: 20px 0; }
      .stat-card { background: #f8f9fa; padding: 20px; border-radius: 8px; text-align: center; border: 1px solid #dee2e6; }
      .stat-card.alert { background: #fff3cd; border-color: #ffeaa7; }
      .stat-card h3 { font-size: 2em; margin: 0; color: #495057; }
      .stats-row { display: flex; gap: 20px; margin: 15px 0; }
      .stat-group { flex: 1; background: #e9ecef; padding: 15px; border-radius: 6px; }
      table { width: 100%; border-collapse: collapse; margin: 15px 0; }
      th, td { padding: 8px; text-align: left; border-bottom: 1px solid #ddd; }
      th { background-color: #f2f2f2; }
      .alerts { background: #f8d7da; padding: 15px; border-radius: 8px; margin: 20px 0; }
      h1, h2 { color: #343a40; }
    </style>
  `;
}

// ===== HÀM TẠO HTML CHO DANH SÁCH HỌC VIÊN CẦN CHĂM SÓC =====
function generateInactiveStudentsHTML(data) {
  if (data.status !== 'success') {
    return `<div class="error">Lỗi: ${data.message}</div>`;
  }
  
  // Phân loại học viên theo loại nhắc nhở
  const firstReminderStudents = data.data.filter(s => s.reminderType === 'Lần 1');
  const secondReminderStudents = data.data.filter(s => s.reminderType === 'Lần 2');
  
  return `
    <div class="inactive-report">
      <h1>⚠️ DANH SÁCH HỌC VIÊN CẦN CHĂM SÓC</h1>
      <p><strong>Ngày kiểm tra:</strong> ${data.checkDate}</p>
      <p><strong>Tổng số:</strong> ${data.totalInactive} học viên (${data.firstReminders} lần 1, ${data.secondReminders} lần 2)</p>
      
      ${secondReminderStudents.length > 0 ? `
      <h2 style="color: #dc2626; margin-top: 30px;">🔔🔔 HỌC VIÊN CẦN LIÊN HỆ LẦN 2 (ƯU TIÊN CAO)</h2>
      <table>
        <tr style="background-color: #fecaca;">
          <th>STT</th><th>Mã HV</th><th>Họ tên</th><th>SĐT</th><th>Loại hình</th>
          <th>Check-in cuối</th><th>Số ngày</th><th>Buổi còn lại</th><th>Ghi chú</th>
        </tr>
        ${secondReminderStudents.map((student, index) => `
          <tr style="background-color: #fef2f2;">
            <td>${index + 1}</td>
            <td>${student.id}</td>
            <td><strong>${student.name}</strong></td>
            <td>${student.phone}</td>
            <td>${student.trainingType}</td>
            <td>${student.lastCheckinDate}</td>
            <td><strong style="color: #dc2626;">${student.daysSinceLastCheckin}</strong></td>
            <td>${student.remainingSessions}</td>
            <td style="color: #dc2626; font-weight: bold;">🔔🔔 NHẮC LẦN 2</td>
          </tr>
        `).join('')}
      </table>
      ` : ''}
      
      ${firstReminderStudents.length > 0 ? `
      <h2 style="color: #ea580c; margin-top: 30px;">🔔 HỌC VIÊN CẦN LIÊN HỆ LẦN 1</h2>
      <table>
        <tr style="background-color: #fed7aa;">
          <th>STT</th><th>Mã HV</th><th>Họ tên</th><th>SĐT</th><th>Loại hình</th>
          <th>Check-in cuối</th><th>Số ngày</th><th>Buổi còn lại</th><th>Ghi chú</th>
        </tr>
        ${firstReminderStudents.map((student, index) => `
          <tr>
            <td>${index + 1}</td>
            <td>${student.id}</td>
            <td>${student.name}</td>
            <td>${student.phone}</td>
            <td>${student.trainingType}</td>
            <td>${student.lastCheckinDate}</td>
            <td style="color: #ea580c; font-weight: bold;">${student.daysSinceLastCheckin}</td>
            <td>${student.remainingSessions}</td>
            <td style="color: #ea580c;">🔔 NHẮC LẦN 1</td>
          </tr>
        `).join('')}
      </table>
      ` : ''}
      
      ${data.totalInactive === 0 ? '<p style="color: #16a34a; font-size: 18px; text-align: center; margin: 40px 0;">✅ Không có học viên nào cần chăm sóc.</p>' : ''}
    </div>
    
    <style>
      .inactive-report { font-family: Arial, sans-serif; max-width: 1200px; margin: 0 auto; padding: 20px; }
      table { width: 100%; border-collapse: collapse; margin: 20px 0; }
      th, td { padding: 10px; text-align: left; border: 1px solid #ddd; }
      th { background-color: #f8d7da; color: #721c24; }
      tr:nth-child(even) { background-color: #f9f9f9; }
      h1 { color: #721c24; }
      h2 { border-bottom: 2px solid #ddd; padding-bottom: 10px; }
    </style>
  `;
}

// Test function để chạy tất cả báo cáo
function runAllReports() {
  console.log('=== KIỂM TRA HỌC VIÊN CẦN CHĂM SÓC ===');
  const inactive = checkInactiveStudents();
  console.log(inactive);
  
  console.log('\n=== BÁO CÁO ĐIỂM DANH HÔM NAY ===');
  const todayAttendance = generateAttendanceReport('today');
  console.log(todayAttendance);
  
  console.log('\n=== BÁO CÁO ĐĂNG KÝ THÁNG NÀY ===');
  const monthRegistration = generateRegistrationReport('month');
  console.log(monthRegistration);
  
  console.log('\n=== DASHBOARD TỔNG QUAN ===');
  const dashboard = generateManagementDashboard();
  console.log(dashboard);
  
  return {
    inactive: inactive,
    todayAttendance: todayAttendance,
    monthRegistration: monthRegistration,
    dashboard: dashboard
  };
}

// ✅ OPTIMIZED: Hàm lấy danh sách học viên cần liên hệ lần 2 (đã liên hệ lần 1 nhưng sau 5 ngày vẫn chưa check-in)
function getStudentsNeedingSecondReminder() {
  try {
    const startTime = new Date().getTime();
    const contactSheet = getOrCreateContactTrackingSheet();
    const data = contactSheet.getDataRange().getValues();
    
    if (data.length <= 1) return []; // Chỉ có header
    
    const headers = data[0];
    const idx = headers.reduce((a, h, i) => (a[h.trim()] = i, a), {});
    
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const fiveDaysAgo = new Date(today);
    fiveDaysAgo.setDate(today.getDate() - 5);
    
    // ✅ OPTIMIZED: Sử dụng Set để tránh trùng lặp
    const studentsNeedingSecondReminderSet = new Set();
    
    // ✅ OPTIMIZED: Chỉ lấy các cột cần thiết
    const studentIdCol = idx['Mã HV'];
    const contactDateCol = idx['Ngày liên hệ'];
    const contactStatusCol = idx['Trạng thái liên hệ'];
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const studentId = row[studentIdCol];
      const lastContactDate = parseDate(row[contactDateCol]);
      const contactStatus = row[contactStatusCol];
      
      // Nếu đã liên hệ lần 1 cách đây 5 ngày và trạng thái không phải "Cần liên hệ lại"
      if (lastContactDate && lastContactDate <= fiveDaysAgo && contactStatus !== 'Cần liên hệ lại') {
        // ✅ OPTIMIZED: Chỉ kiểm tra check-in cho học viên tự tập (HV_Gym_NonPT)
        const hasCheckedInAfterContact = checkIfStudentCheckedInAfterDate(studentId, lastContactDate);
        
        if (!hasCheckedInAfterContact) {
          studentsNeedingSecondReminderSet.add(studentId);
        }
      }
    }
    
    const endTime = new Date().getTime();
    Logger.log(`⚡ getStudentsNeedingSecondReminder processed ${data.length - 1} records in ${endTime - startTime}ms`);
    
    return Array.from(studentsNeedingSecondReminderSet);
  } catch (error) {
    Logger.log('Error in getStudentsNeedingSecondReminder: ' + error.message);
    return [];
  }
}

// ✅ OPTIMIZED: Hàm kiểm tra xem học viên có check-in sau ngày được liên hệ không (CHỈ CHO HỌC VIÊN TỰ TẬP)
function checkIfStudentCheckedInAfterDate(studentId, contactDate) {
  try {
    const ss = getSpreadsheet();
    // ✅ OPTIMIZED: Chỉ kiểm tra sheet HV_Gym_NonPT vì cảnh báo chỉ dành cho học viên tự tập
    const nonPTSheet = ss.getSheetByName('HV_Gym_NonPT');
    if (!nonPTSheet) return false;
    
    const data = nonPTSheet.getDataRange().getValues();
    if (data.length <= 1) return false;
    
    const headers = data[0];
    const idx = headers.reduce((a, h, i) => (a[h.trim()] = i, a), {});
    
    // ✅ OPTIMIZED: Chỉ lấy các cột cần thiết
    const studentIdCol = idx['Mã HV'];
    const lastCheckInCol = idx['Ngày check-in gần nhất'];
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (row[studentIdCol] === studentId) {
        const lastCheckIn = row[lastCheckInCol];
        
        if (lastCheckIn) {
          let lastCheckInDate = null;
          
          if (lastCheckIn instanceof Date && !isNaN(lastCheckIn.getTime())) {
            lastCheckInDate = lastCheckIn;
          } else if (typeof lastCheckIn === 'string' && lastCheckIn.trim() !== '') {
            lastCheckInDate = parseDate(lastCheckIn.trim());
          }
          
          // Nếu có check-in sau ngày liên hệ
          if (lastCheckInDate && lastCheckInDate > contactDate) {
            return true;
          }
        }
        break;
      }
    }
    
    return false;
  } catch (error) {
    Logger.log('Error in checkIfStudentCheckedInAfterDate: ' + error.message);
    return false;
  }
}
