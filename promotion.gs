// promotion.gs - Xử lý tính năng khuyến mãi

// Hàm kiểm tra xem ngày hiện tại có nằm trong thời gian khuyến mãi không
function isPromotionActive() {
  const promoData = getPromotionDataFromSheet();
  return promoData && promoData.isEnabled;
}

// Hàm đọc dữ liệu khuyến mãi từ sheet với kiểm tra cấu trúc động
function getPromotionDataFromSheet() {
  try {
    var cache = CacheService.getScriptCache();
    var cached = cache.get('PROMO_DATA_CACHE');
    if (cached) {
      return JSON.parse(cached);
    }
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAMES.PROMOTION);
    if (!sheet) {
      return null;
    }
    var data = sheet.getDataRange().getValues();
    if (data.length < 2) return null;
    var headers = data[0];
    var columnMap = analyzePromotionHeaders(headers);
    var today = new Date();
    today.setHours(0, 0, 0, 0);
    var promotions = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var maGoi = row[columnMap.maGoi];
      var hinhThuc = row[columnMap.hinhThuc];
      var startDate = parseDate(row[columnMap.ngayBatDau]);
      var endDate = parseDate(row[columnMap.ngayKetThuc]);
      if (!maGoi || String(maGoi).trim() === '') continue;
      var isActive = true;
      if (startDate && endDate) {
        isActive = today >= startDate && today <= endDate;
      }
      if (isActive) {
        promotions.push({
          stt: row[columnMap.stt],
          maGoi: maGoi,
          hinhThuc: hinhThuc || 'Gym_NonPT',
          soBuoiGoc: parseInt(row[columnMap.soBuoi]) || 0,
          giaGoc: parseInt(row[columnMap.giaGoc]) || 0,
          ctKhuyenMai: row[columnMap.ctKhuyenMai] || '',
          dieuKien: row[columnMap.dieuKien] || '',
          giaUuDai: parseInt(row[columnMap.giaUuDai]) || 0,
          thoiGianThem: parseInt(row[columnMap.thoiGianThem]) || 0,
          startDate: startDate,
          endDate: endDate,
          ghiChu: row[columnMap.ghiChu] || ''
        });
      }
    }
    var result = promotions.length > 0 ? { isEnabled: true, details: promotions } : null;
    if (result) {
      cache.put('PROMO_DATA_CACHE', JSON.stringify(result), 300);
    }
    return result;
  } catch (error) {
    return null;
  }
}

// Hàm phân tích header để xác định vị trí cột
function analyzePromotionHeaders(headers) {
  const columnMap = {
    stt: 0,
    maGoi: 1,
    hinhThuc: 2,
    soBuoi: 3,
    giaGoc: 4,
    ctKhuyenMai: 5,
    dieuKien: 6,
    giaUuDai: 7,
    thoiGianThem: 8,
    ngayBatDau: 9,
    ngayKetThuc: 10,
    ghiChu: 11
  };
  
  // Tìm vị trí cột dựa trên tên header
  headers.forEach((header, index) => {
    if (!header) return;
    
    const headerStr = header.toString().toLowerCase().trim();
    
    // Mapping các tên cột có thể có
    if (headerStr.includes('stt') || headerStr.includes('số thứ tự')) {
      columnMap.stt = index;
    } else if (headerStr.includes('mã gói') || headerStr.includes('ma goi') || headerStr.includes('package')) {
      columnMap.maGoi = index;
    } else if (headerStr.includes('hình thức') || headerStr.includes('hinh thuc') || headerStr.includes('training')) {
      columnMap.hinhThuc = index;
    } else if (headerStr.includes('số buổi') || headerStr.includes('so buoi') || headerStr.includes('session')) {
      columnMap.soBuoi = index;
    } else if (headerStr.includes('giá gốc') || headerStr.includes('gia goc') || headerStr.includes('original price')) {
      columnMap.giaGoc = index;
    } else if (headerStr.includes('khuyến mãi') || headerStr.includes('khuyen mai') || headerStr.includes('promotion')) {
      columnMap.ctKhuyenMai = index;
    } else if (headerStr.includes('điều kiện') || headerStr.includes('dieu kien') || headerStr.includes('condition')) {
      columnMap.dieuKien = index;
    } else if (headerStr.includes('ưu đãi') || headerStr.includes('uu dai') || headerStr.includes('discount')) {
      columnMap.giaUuDai = index;
    } else if (headerStr.includes('thời gian thêm') || headerStr.includes('thoi gian them') || headerStr.includes('bonus')) {
      columnMap.thoiGianThem = index;
    } else if (headerStr.includes('bắt đầu') || headerStr.includes('bat dau') || headerStr.includes('start')) {
      columnMap.ngayBatDau = index;
    } else if (headerStr.includes('kết thúc') || headerStr.includes('ket thuc') || headerStr.includes('end')) {
      columnMap.ngayKetThuc = index;
    } else if (headerStr.includes('ghi chú') || headerStr.includes('ghi chu') || headerStr.includes('note')) {
      columnMap.ghiChu = index;
    }
  });
  
  return columnMap;
}



// Hàm lấy thông tin khuyến mãi để hiển thị trên giao diện
function getPromotionInfo() {
  const promoData = getPromotionDataFromSheet();
  if (!promoData || !promoData.isEnabled) return null;
  
  const allPromos = promoData.details;
  if (allPromos.length === 0) return null;

  // Tính toán thời gian khuyến mãi tổng thể (từ ngày bắt đầu sớm nhất đến ngày kết thúc muộn nhất)
  let minStart = allPromos[0].startDate;
  let maxEnd = allPromos[0].endDate;

  allPromos.forEach(p => {
    if (p.startDate < minStart) minStart = p.startDate;
    if (p.endDate > maxEnd) maxEnd = p.endDate;
  });

  // Format dữ liệu cho frontend
  const formattedPromos = allPromos.map(p => ({
    packageCode: p.maGoi,
    type: p.hinhThuc,
    description: p.ctKhuyenMai,
    condition: p.dieuKien,
    originalPrice: p.giaGoc,
    discountedPrice: p.giaUuDai,
    startDate: formatDate(p.startDate),
    endDate: formatDate(p.endDate)
  }));
  
  return {
    isActive: true,
    promotions: formattedPromos,
    specialPackages: formattedPromos.filter(p => p.type === 'Gym_PT'),
    groupDiscounts: formattedPromos.filter(p => p.type === 'Gym_NonPT' && (p.condition.includes('người') || p.condition.includes('nhóm'))),
    startDate: formatDate(minStart),
    endDate: formatDate(maxEnd)
  };
}

// Hàm áp dụng khuyến mãi cho gói tập với xử lý chính xác hơn
function applyPromotion(packageCode, originalPrice, trainingType, groupSize = 1, months = 1) {
  try {
    const promoData = getPromotionDataFromSheet();
    if (!promoData || !promoData.isEnabled) {
      return {
        applied: false,
        originalPrice: originalPrice,
        finalPrice: originalPrice,
        discount: 0,
        bonusSessions: 0,
        saunaBonus: 0,
        description: 'Không có khuyến mãi'
      };
    }

    console.log(`Tìm khuyến mãi cho gói: ${packageCode}, loại: ${trainingType}, nhóm: ${groupSize}`);

    // Tìm khuyến mãi phù hợp
    for (const promo of promoData.details) {
      console.log(`Kiểm tra khuyến mãi: ${promo.maGoi} - ${promo.hinhThuc}`);
      
      // Kiểm tra mã gói khớp
      if (promo.maGoi !== packageCode) continue;
      
      // Kiểm tra hình thức tập khớp (linh hoạt hơn)
      const isTrainingTypeMatch = checkTrainingTypeMatch(promo.hinhThuc, trainingType);
      if (!isTrainingTypeMatch) continue;
      
      console.log(`Tìm thấy khuyến mãi phù hợp: ${promo.ctKhuyenMai}`);
      
      // Xử lý khuyến mãi cho NonPT
      if (promo.hinhThuc === 'Gym_NonPT' || trainingType === 'NonPT') {
        return processNonPTPromotion(promo, originalPrice);
      }
      
      // Xử lý khuyến mãi cho PT
      if (promo.hinhThuc === 'Gym_PT' || trainingType === 'PT' || trainingType.startsWith('PT')) {
        return processPTPromotion(promo, originalPrice);
      }
    }
    
    // Không tìm thấy khuyến mãi phù hợp
    console.log(`Không tìm thấy khuyến mãi cho gói ${packageCode}`);
    return {
      applied: false,
      originalPrice: originalPrice,
      finalPrice: originalPrice,
      discount: 0,
      bonusSessions: 0,
      saunaBonus: 0,
      description: 'Không có khuyến mãi phù hợp'
    };
    
  } catch (error) {
    console.error('Lỗi áp dụng khuyến mãi:', error);
    return {
      applied: false,
      originalPrice: originalPrice,
      finalPrice: originalPrice,
      discount: 0,
      bonusSessions: 0,
      saunaBonus: 0,
      description: 'Lỗi xử lý khuyến mãi'
    };
  }
}

// Hàm kiểm tra khớp loại hình tập
function checkTrainingTypeMatch(promoType, actualType) {
  // Chuẩn hóa chuỗi
  const normalizeType = (type) => {
    if (!type) return '';
    return type.toString().toLowerCase().trim();
  };
  
  const promoTypeNorm = normalizeType(promoType);
  const actualTypeNorm = normalizeType(actualType);
  
  // Kiểm tra khớp trực tiếp
  if (promoTypeNorm === actualTypeNorm) return true;
  
  // Kiểm tra khớp NonPT
  if ((promoTypeNorm.includes('nonpt') || promoTypeNorm.includes('gym_nonpt')) && 
      (actualTypeNorm.includes('nonpt') || actualTypeNorm === 'nonpt')) {
    return true;
  }
  
  // Kiểm tra khớp PT
  if ((promoTypeNorm.includes('pt') || promoTypeNorm.includes('gym_pt')) && 
      (actualTypeNorm.includes('pt') || actualTypeNorm === 'pt' || actualTypeNorm.startsWith('pt'))) {
    return true;
  }
  
  return false;
}

// Hàm xử lý khuyến mãi NonPT
function processNonPTPromotion(promo, originalPrice) {
  const finalPrice = promo.giaUuDai || originalPrice;
  const discount = originalPrice - finalPrice;
  const bonusSessions = promo.thoiGianThem || 0;
  
  // Xử lý đặc biệt cho VIP2 (tặng thêm xông hơi)
  let saunaBonus = 0;
  if (promo.maGoi === 'VIP2' || promo.maGoi === 'VIP2_Out') {
    const saunaMatch = promo.ctKhuyenMai.match(/(\d+)\s*buổi\s*xông\s*hơi/i);
    if (saunaMatch) {
      saunaBonus = parseInt(saunaMatch[1]) || 0;
    }
  }
  
  return {
    applied: true,
    originalPrice: originalPrice,
    finalPrice: finalPrice,
    discount: discount,
    bonusSessions: bonusSessions,
    saunaBonus: saunaBonus,
    description: promo.ctKhuyenMai,
    condition: promo.dieuKien,
    promotionType: bonusSessions > 0 ? 'bonus_sessions' : 'price_discount'
  };
}

// Hàm xử lý khuyến mãi PT
function processPTPromotion(promo, originalPrice) {
  const finalPrice = promo.giaUuDai || originalPrice;
  const discount = originalPrice - finalPrice;
  
  // Trích xuất số buổi xông hơi/VLTL từ mô tả
  let saunaBonus = 0;
  const saunaPatterns = [
    /(\d+)b?\s*xông\s*hơi/i,
    /(\d+)\s*buổi\s*xông\s*hơi/i,
    /(\d+)b?\s*VLTL/i,
    /tặng\s*(\d+)b?/i
  ];
  
  for (const pattern of saunaPatterns) {
    const match = promo.ctKhuyenMai.match(pattern);
    if (match) {
      saunaBonus = parseInt(match[1]) || 0;
      break;
    }
  }
  
  return {
    applied: true,
    originalPrice: originalPrice,
    finalPrice: finalPrice,
    discount: discount,
    bonusSessions: 0, // PT không cộng buổi tập
    saunaBonus: saunaBonus,
    description: promo.ctKhuyenMai,
    condition: promo.dieuKien,
    promotionType: 'sauna_bonus'
  };
}

// Hàm lấy dữ liệu khuyến mãi đầy đủ (cho UI hiển thị danh sách)
function getPromotionsData() {
  const promoData = getPromotionDataFromSheet();
  if (!promoData || !promoData.isEnabled) {
    return [];
  }
  return promoData.details.map(p => ({
    packageCode: p.maGoi,
    type: p.hinhThuc,
    description: p.ctKhuyenMai,
    condition: p.dieuKien,
    originalPrice: p.giaGoc,
    discountedPrice: p.giaUuDai,
    bonus: p.thoiGianThem,
    startDate: formatDate(p.startDate),
    endDate: formatDate(p.endDate),
    note: p.ghiChu
  }));
}

// Hàm lấy chi tiết khuyến mãi cho một gói cụ thể (dùng cho giao diện)
function getPackagePromotionDetails(packageCode, originalPrice) {
  try {
    const promoData = getPromotionDataFromSheet();
    if (!promoData || !promoData.isEnabled) {
      return {
        isEligible: false,
        originalPrice: originalPrice,
        message: 'Hiện tại không có chương trình khuyến mãi nào'
      };
    }

    // Tìm khuyến mãi đầu tiên khớp mã gói
    const promo = promoData.details.find(p => p.maGoi === packageCode);

    if (!promo) {
      return {
        isEligible: false,
        originalPrice: originalPrice,
        message: 'Gói này hiện không có khuyến mãi'
      };
    }

    // Trả về format khớp với register.html
    return {
      isEligible: true,
      message: promo.ctKhuyenMai,
      originalPrice: originalPrice,
      finalPrice: promo.giaUuDai || originalPrice,
      extraMonths: promo.thoiGianThem || 0,
      description: promo.ctKhuyenMai,
      startDate: formatDate(promo.startDate),
      endDate: formatDate(promo.endDate)
    };

  } catch (error) {
    console.error('Lỗi lấy chi tiết khuyến mãi:', error);
    return {
      isEligible: false,
      originalPrice: originalPrice,
      message: 'Lỗi khi kiểm tra khuyến mãi'
    };
  }
}

// Hàm cập nhật dữ liệu khuyến mãi mới theo bảng user cung cấp
function updatePromotionDataNew() {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAMES.PROMOTION);
    
    if (!sheet) {
      throw new Error('Sheet KhuyenMai không tồn tại');
    }
    
    // Xóa dữ liệu cũ (giữ lại header)
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();
    }
    
    // Dữ liệu khuyến mãi mới theo bảng user cung cấp
    const newPromotionData = [
      [1, 'VIP1', 'Gym_NonPT', 78, 600000, 'Tặng 10 buổi', 'ĐK trong kỳ KM', 600000, 10, '15/09/2025', '31/12/2025', ''],
      [2, 'VIP2', 'Gym_NonPT', 156, 1200000, 'ĐK gói VIP1 tặng 1 tháng + 1 buổi xông hơi/VLTL', 'ĐK trong kỳ KM', 1200000, 26, '15/09/2025', '31/12/2025', ''],
      [3, 'VIP1_Out', 'Gym_NonPT', 78, 750000, 'Tặng 10 buổi', 'ĐK trong kỳ KM', 750000, 10, '15/09/2025', '31/12/2025', ''],
      [4, 'VIP2_Out', 'Gym_NonPT', 156, 1500000, 'ĐK gói VIP1 tặng 1 tháng + 1 buổi xông hơi/VLTL', 'ĐK trong kỳ KM', 1500000, 26, '15/09/2025', '31/12/2025', ''],
      [5, 'PT1:1:20', 'Gym_PT', 20, 4000000, 'Tặng 1b xông hơi/VLTL', 'ĐK trong kỳ KM', 4000000, 0, '15/09/2025', '31/12/2025', ''],
      [6, 'PT1:1:30', 'Gym_PT', 30, 6000000, 'Tặng 3b xông hơi/VLTL', 'ĐK trong kỳ KM', 6000000, 0, '15/09/2025', '31/12/2025', ''],
      [7, 'PT1:1:40', 'Gym_PT', 40, 8000000, 'Tặng 7b xông hơi/VLTL', 'ĐK trong kỳ KM', 8000000, 0, '15/09/2025', '31/12/2025', ''],
      [8, 'PT1:1:60', 'Gym_PT', 60, 12000000, 'Tặng 12b xông hơi/VLTL', 'ĐK trong kỳ KM', 12000000, 0, '15/09/2025', '31/12/2025', ''],
      [9, 'PT2:1:20', 'Gym_PT', 20, 2500000, 'Tặng 1b xông hơi/VLTL', 'ĐK trong kỳ KM', 2500000, 0, '15/09/2025', '31/12/2025', ''],
      [10, 'PT2:1:30', 'Gym_PT', 30, 3750000, 'Tặng 3b xông hơi/VLTL', 'ĐK trong kỳ KM', 3750000, 0, '15/09/2025', '31/12/2025', ''],
      [11, 'PT2:1:40', 'Gym_PT', 40, 5000000, 'Tặng 7b xông hơi/VLTL', 'ĐK trong kỳ KM', 5000000, 0, '15/09/2025', '31/12/2025', ''],
      [12, 'PT2:1:60', 'Gym_PT', 60, 7500000, 'Tặng 12b xông hơi/VLTL', 'ĐK trong kỳ KM', 7500000, 0, '15/09/2025', '31/12/2025', ''],
      [13, 'PT3:1:20', 'Gym_PT', 20, 2000000, 'Tặng 1b xông hơi/VLTL', 'ĐK trong kỳ KM', 2000000, 0, '15/09/2025', '31/12/2025', ''],
      [14, 'PT3:1:30', 'Gym_PT', 30, 3000000, 'Tặng 3b xông hơi/VLTL', 'ĐK trong kỳ KM', 3000000, 0, '15/09/2025', '31/12/2025', ''],
      [15, 'PT3:1:40', 'Gym_PT', 40, 4000000, 'Tặng 7b xông hơi/VLTL', 'ĐK trong kỳ KM', 4000000, 0, '15/09/2025', '31/12/2025', ''],
      [16, 'PT3:1:60', 'Gym_PT', 60, 6500000, 'Tặng 12b xông hơi/VLTL', 'ĐK trong kỳ KM', 6500000, 0, '15/09/2025', '31/12/2025', '']
    ];
    
    // Ghi dữ liệu mới vào sheet
    if (newPromotionData.length > 0) {
      const range = sheet.getRange(2, 1, newPromotionData.length, newPromotionData[0].length);
      range.setValues(newPromotionData);
    }
    
    console.log(`Đã cập nhật ${newPromotionData.length} khuyến mãi mới`);
    return { success: true, message: `Đã cập nhật ${newPromotionData.length} khuyến mãi mới` };
    
  } catch (error) {
    console.error('Lỗi cập nhật khuyến mãi:', error);
    return { success: false, error: error.message };
  }
}

// Hàm cập nhật thông tin khuyến mãi (dùng cho giao diện quản lý)
function updatePromotionInfo(promotionData) {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAMES.PROMOTION);
    if (!sheet) {
      throw new Error('Sheet KhuyenMai không tồn tại');
    }

    // Xóa dữ liệu cũ (giữ lại header)
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();
    }

    // Chuẩn bị dữ liệu mới
    const newData = [];
    let stt = 1;

    // Thêm dữ liệu từ promotionData
    if (promotionData.details) {
      // Khuyến mãi nhóm NonPT
      if (promotionData.details.nonPT && promotionData.details.nonPT.groupDiscount) {
        promotionData.details.nonPT.groupDiscount.forEach(item => {
          newData.push([
            stt++,
            item.packageCode,
            'Gym_NonPT',
            item.originalSessions || '',
            item.originalPrice,
            item.discountPercent + '%',
            item.condition,
            item.discountedPrice,
            '',
            promotionData.startDate,
            promotionData.endDate,
            ''
          ]);
        });
      }

      // Khuyến mãi tặng tháng NonPT
      if (promotionData.details.nonPT && promotionData.details.nonPT.extendedMonths) {
        promotionData.details.nonPT.extendedMonths.forEach(item => {
          newData.push([
            stt++,
            item.packageCode,
            'Gym_NonPT',
            item.originalSessions || '',
            item.originalPrice,
            item.description,
            'ĐK trong kỳ KM',
            item.originalPrice,
            item.bonusSessions,
            promotionData.startDate,
            promotionData.endDate,
            ''
          ]);
        });
      }

      // Khuyến mãi PT
      if (promotionData.details.PT && promotionData.details.PT.specialPrices) {
        promotionData.details.PT.specialPrices.forEach(item => {
          newData.push([
            stt++,
            item.packageCode,
            'Gym_PT',
            item.originalSessions || '',
            item.originalPrice,
            item.description,
            'Gói đặc biệt',
            item.discountedPrice,
            '',
            promotionData.startDate,
            promotionData.endDate,
            ''
          ]);
        });
      }
    }

    // Ghi dữ liệu mới vào sheet
    if (newData.length > 0) {
      sheet.getRange(2, 1, newData.length, 12).setValues(newData);
      
      // Định dạng lại
      sheet.getRange(2, 10, newData.length, 2).setNumberFormat('dd/mm/yyyy');
      sheet.getRange(2, 5, newData.length, 1).setNumberFormat('#,##0');
      sheet.getRange(2, 8, newData.length, 1).setNumberFormat('#,##0');
    }

    return { success: true, message: 'Cập nhật thông tin khuyến mãi thành công' };

  } catch (error) {
    console.error('Lỗi cập nhật thông tin khuyến mãi:', error);
    return { success: false, message: 'Lỗi: ' + error.message };
  }
}

// Hàm parseDate đã được định nghĩa trong config.gs
