function getData(sheetName) {
  const spreadsheet = getSpreadsheet();
  const sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) throw new Error(`Sheet ${sheetName} không tồn tại`);
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) throw new Error(`Sheet ${sheetName} không có dữ liệu`);
  return data.slice(1);
}

function getPackages(trainingType) {
  try {
    const cache = CacheService.getScriptCache();
    const key = `packages_${trainingType}`;
    const cached = cache.get(key);
    if (cached) return JSON.parse(cached);
    const sheetName = SHEET_NAMES.PACKAGES;
    
    const spreadsheet = getSpreadsheet();
    const sheet = spreadsheet.getSheetByName(sheetName);
    if (!sheet) throw new Error(`Sheet ${sheetName} không tồn tại`);
    const allData = sheet.getDataRange().getValues();
    if (allData.length <= 1) throw new Error(`Sheet ${sheetName} không có dữ liệu`);
    
    const headers = allData[0];
    const idx = getColumnIndexes(sheet);
    const maGoiIdx = idx['Mã gói'];
    const hinhThucIdx = idx['Hình thức'] !== undefined ? idx['Hình thức'] : idx['Hình thức tập'];
    const soBuoiIdx = idx['Số buổi'];
    const giaIdx = idx['Giá'] !== undefined ? idx['Giá'] : idx['Giá tiền'];
    const soThangIdx = idx['Số tháng'];
    
    if (maGoiIdx === undefined || hinhThucIdx === undefined) {
      throw new Error(`Sheet ${sheetName} thiếu cột "Mã gói" hoặc "Hình thức/Hình thức tập"`);
    }
    
    // Lọc theo Hình thức (NonPT hoặc PT)
    const targetType = trainingType === 'NonPT' ? 'Gym_NonPT' : 'Gym_PT';
    const data = allData.slice(1)
      .filter(row => {
        const maGoi = row[maGoiIdx];
        const hinhThuc = String(row[hinhThucIdx] || '').trim();
        return maGoi && typeof maGoi === 'string' && hinhThuc === targetType;
      })
      .map(row => ({
        code: row[maGoiIdx],
        sessions: parseInt(row[soBuoiIdx !== undefined ? soBuoiIdx : 3]) || 0,
        price: parseInt(row[giaIdx !== undefined ? giaIdx : 4]) || 0,
        months: parseInt(row[soThangIdx !== undefined ? soThangIdx : 2]) || 1,
        type: targetType
      }));
    
    if (data.length === 0) throw new Error('Không có dữ liệu hợp lệ trong ' + sheetName + ' cho loại ' + targetType);
    cache.put(key, JSON.stringify(data), 300); // cache 5 phút
    return data;
  } catch (error) {
    Logger.log('Lỗi getPackages: ' + error.message);
    throw error;
  }
}

function getPTList() {
  try {
    const cache = CacheService.getScriptCache();
    const key = 'pt_list';
    const cached = cache.get(key);
    if (cached) return JSON.parse(cached);
    
    const spreadsheet = getSpreadsheet();
    const sheet = spreadsheet.getSheetByName(SHEET_NAMES.PT_LIST);
    if (!sheet) throw new Error(`Sheet ${SHEET_NAMES.PT_LIST} không tồn tại`);
    const allData = sheet.getDataRange().getValues();
    if (allData.length <= 1) throw new Error(`Sheet ${SHEET_NAMES.PT_LIST} không có dữ liệu`);
    
    const idx = getColumnIndexes(sheet);
    const maPTIdx = idx['Mã PT'] !== undefined ? idx['Mã PT'] : 1;
    const hoTenIdx = idx['Họ tên PT'] !== undefined ? idx['Họ tên PT'] : 2;

    const data = allData.slice(1)
      .filter(row => row[maPTIdx] && String(row[maPTIdx]).trim() !== '')
      .map(row => ({
        code: row[maPTIdx],
        name: row[hoTenIdx]
      }));
    
    cache.put(key, JSON.stringify(data), 300); // cache 5 phút
    return data;
  } catch (error) {
    Logger.log('Lỗi getPTList: ' + error.message);
    throw error;
  }
}

// ✅ Gộp tải tất cả gói để giảm số lần roundtrip
function getAllPackages() {
  try {
    return {
      NonPT: getPackages('NonPT'),
      PT: getPackages('PT')
    };
  } catch (error) {
    Logger.log('Lỗi getAllPackages: ' + error.message);
    throw error;
  }
}

// ✅ Lấy tóm tắt danh sách học viên để gợi ý khi nhập thủ công
function getAllStudentsSummary() {
  try {
    const cache = CacheService.getScriptCache();
    const cached = cache.get('all_students_summary');
    if (cached) return JSON.parse(cached);

    const ss = getSpreadsheet();
    const results = [];
    
    // Lấy từ cả 2 sheet HV
    ['HV_Gym_NonPT', 'HV_Gym_PT'].forEach(sheetName => {
      const sheet = ss.getSheetByName(sheetName);
      if (!sheet) return;
      
      const data = sheet.getDataRange().getValues();
      if (data.length <= 1) return;
      
      const headers = data[0];
      const idx = headers.reduce((a, h, i) => (a[String(h || '').trim()] = i, a), {});
      
      data.slice(1).forEach(row => {
        const id = String(row[idx['Mã HV']] || '').trim();
        const name = String(row[idx['Họ tên']] || '').trim();
        const phone = String(row[idx['SĐT']] || '').trim();
        if (id && name) {
          results.push({ id, name, phone });
        }
      });
    });

    cache.put('all_students_summary', JSON.stringify(results), 600); // Cache 10 phút
    return results;
  } catch (error) {
    Logger.log('Lỗi getAllStudentsSummary: ' + error.message);
    return [];
  }
}

// ✅ API duy nhất cho trang web: tải cả packages + PT list trong một lần
function getInitialData() {
  try {
    const allPackages = getAllPackages();
    const pt = getPTList();
    const students = getAllStudentsSummary();
    const promotion = typeof getPromotionInfo === 'function' ? getPromotionInfo() : null;
    return { allPackages, pt, students, promotion };
  } catch (error) {
    Logger.log('Lỗi getInitialData: ' + error.message);
    throw error;
  }
}

// function getStudentTypes() {
//   try {
//     return getData('Ti_le');
//   } catch (error) {
//     Logger.log('Lỗi getStudentTypes: ' + error.message);
//     throw error;
//   }
// }