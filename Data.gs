/**
 * ============================================================================
 * DATA.GS - ĐỌC VÀ GHI DỮ LIỆU GOOGLE SHEETS TỐI ƯU
 * Hệ thống Quản Lý Team Data Annotation (Bản nâng cấp chuyên nghiệp)
 * ============================================================================
 * Quy tắc tối ưu hiệu năng:
 * - Không bao giờ gọi getRange() hay getSheetByName() trong vòng lặp for.
 * - Luôn đọc 1 lần toàn bộ bảng (getDataRange().getValues()), lọc trong bộ nhớ RAM.
 * - Ghi dữ liệu theo khối (batch append/setValues) để không chạm giới hạn 6 phút của Apps Script.
 * - Sử dụng LockService khi ghi dữ liệu để chống xung đột nhiều người dùng cùng lúc (concurrency).
 */

/**
 * Lấy đối tượng Sheet theo tên, kèm kiểm tra tồn tại
 * @param {string} sheetName Tên sheet cần mở
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getSheet(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error('Không tìm thấy bảng tính: "' + sheetName + '". Vui lòng chạy hàm setupDatabase() trước!');
  }
  return sheet;
}

/**
 * Đọc toàn bộ dữ liệu từ sheet và chuyển thành mảng Object dựa vào dòng Header (dòng 1)
 * @param {string} sheetName Tên sheet
 * @returns {Array<Object>} Mảng các đối tượng dữ liệu
 */
function getSheetDataAsObjects(sheetName) {
  var sheet = getSheet(sheetName);
  var values = sheet.getDataRange().getValues();
  if (values.length <= 1) return []; // Không có dữ liệu, chỉ có tiêu đề hoặc rỗng

  var headers = values[0];
  var rows = [];

  for (var i = 1; i < values.length; i++) {
    var rowData = values[i];
    var obj = { _rowIndex: i + 1 }; // Lưu chỉ số dòng trong Sheet (1-based) để tiện cập nhật
    var hasData = false;

    for (var j = 0; j < headers.length; j++) {
      var headerKey = headers[j].toString().trim();
      var val = rowData[j];

      // Chuẩn hóa định dạng ngày tháng nếu gặp Date object
      if (val instanceof Date) {
        // Nếu là cột Date/Ngày thì định dạng yyyy-MM-dd để đồng bộ
        if (headerKey.toLowerCase().indexOf('date') !== -1 || headerKey.toLowerCase().indexOf('ngay') !== -1) {
          val = Utilities.formatDate(val, TIMEZONE, 'yyyy-MM-dd');
        } else {
          val = Utilities.formatDate(val, TIMEZONE, 'dd/MM/yyyy HH:mm:ss');
        }
      }

      obj[headerKey] = val;
      if (val !== '' && val !== null && val !== undefined) {
        hasData = true;
      }
    }

    if (hasData) {
      rows.push(obj);
    }
  }

  return rows;
}

// ============================================================================
// 1. QUẢN LÝ THÀNH VIÊN (MEMBERS)
// ============================================================================

/**
 * Lấy danh sách thành viên
 * @param {boolean} onlyActive Chỉ lấy thành viên đang hoạt động
 * @returns {Array<Object>}
 */
function getMembers(onlyActive) {
  var allMembers = getSheetDataAsObjects(SHEETS.MEMBERS);
  if (!allMembers || allMembers.length === 0) {
    return [];
  }
  if (onlyActive) {
    var activeList = allMembers.filter(function(m) {
      return m.Status === 'Active' || m.Status === 'Đang làm' || !m.Status;
    });
    return activeList.length > 0 ? activeList : allMembers;
  }
  return allMembers;
}

/**
 * Thêm mới hoặc cập nhật thông tin thành viên (Admin only)
 * @param {Object} memberData Dữ liệu thành viên
 */
function saveMember(memberData) {
  checkAdmin();
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var sheet = getSheet(SHEETS.MEMBERS);
    var values = sheet.getDataRange().getValues();
    var headers = values[0];
    var idIndex = headers.indexOf('MemberID');
    var rowIndexToUpdate = -1;

    // Tìm xem ID thành viên đã tồn tại chưa
    if (memberData.MemberID) {
      for (var i = 1; i < values.length; i++) {
        if (values[i][idIndex] == memberData.MemberID) {
          rowIndexToUpdate = i + 1;
          break;
        }
      }
    }

    var newRow = [
      memberData.MemberID || ('MB' + Utilities.formatDate(new Date(), TIMEZONE, 'yyMMddHHmmss')),
      memberData.FullName || '',
      memberData.Email || '',
      memberData.Role || 'ANNOTATOR',
      memberData.DailyTarget || 120,
      memberData.TargetHour || 15,
      memberData.Status || 'Active',
      memberData.TelegramChatId || ''
    ];

    if (rowIndexToUpdate > 0) {
      sheet.getRange(rowIndexToUpdate, 1, 1, newRow.length).setValues([newRow]);
    } else {
      sheet.appendRow(newRow);
    }

    return { success: true, message: 'Đã lưu thông tin thành viên thành công!' };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Xóa thành viên theo ID
 * @param {string} memberId
 */
function deleteMember(memberId) {
  checkAdmin();
  var sheet = getSheet(SHEETS.MEMBERS);
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === String(memberId).trim()) {
      sheet.deleteRow(i + 1);
      return { success: true, message: 'Đã xóa thành viên thành công!' };
    }
  }
  return { success: false, message: 'Không tìm thấy thành viên để xóa!' };
}

// ============================================================================
// 2. QUẢN LÝ DỰ ÁN (PROJECTS)
// ============================================================================

/**
 * Lấy danh sách dự án
 * @param {boolean} onlyActive Chỉ lấy dự án Active
 */
function getProjects(onlyActive) {
  var projects = getSheetDataAsObjects(SHEETS.PROJECTS);
  if (onlyActive) {
    return projects.filter(function(p) { return p.Status === 'Active'; });
  }
  return projects;
}

/**
 * Lưu dự án mới hoặc cập nhật
 * @param {Object} projectData
 */
function saveProject(projectData) {
  checkAdmin();
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var sheet = getSheet(SHEETS.PROJECTS);
    var values = sheet.getDataRange().getValues();
    var rowIndex = -1;

    if (projectData.ProjectID) {
      for (var i = 1; i < values.length; i++) {
        if (values[i][0] == projectData.ProjectID) {
          rowIndex = i + 1;
          break;
        }
      }
    }

    var row = [
      projectData.ProjectID || ('PRJ' + Utilities.formatDate(new Date(), TIMEZONE, 'yyMMddHHmmss')),
      projectData.ProjectName || '',
      projectData.ProjectType || '2D Bounding Box',
      projectData.TargetPerDay || 120,
      projectData.TargetPerHour || 15,
      projectData.Status || 'Active',
      projectData.Description || ''
    ];

    if (rowIndex > 0) {
      sheet.getRange(rowIndex, 1, 1, row.length).setValues([row]);
    } else {
      sheet.appendRow(row);
    }

    return { success: true, message: 'Đã lưu thông tin dự án thành công!' };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Xóa dự án
 */
function deleteProject(projectId) {
  checkAdmin();
  var sheet = getSheet(SHEETS.PROJECTS);
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (values[i][0] == projectId) {
      sheet.deleteRow(i + 1);
      return { success: true, message: 'Đã xóa dự án thành công!' };
    }
  }
  return { success: false, message: 'Không tìm thấy dự án!' };
}

// ============================================================================
// 3. QUẢN LÝ DANH MỤC LỖI (ERROR CATEGORIES)
// ============================================================================

/**
 * Lấy danh sách danh mục lỗi
 */
function getErrorCategories() {
  return getSheetDataAsObjects(SHEETS.ERROR_CATEGORIES);
}

/**
 * Lưu danh mục lỗi
 */
function saveErrorCategory(catData) {
  checkAdmin();
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var sheet = getSheet(SHEETS.ERROR_CATEGORIES);
    var values = sheet.getDataRange().getValues();
    var rowIndex = -1;

    if (catData.CategoryID) {
      for (var i = 1; i < values.length; i++) {
        if (values[i][0] == catData.CategoryID) {
          rowIndex = i + 1;
          break;
        }
      }
    }

    var row = [
      catData.CategoryID || ('CAT' + Utilities.formatDate(new Date(), TIMEZONE, 'yyMMddHHmmss')),
      catData.CategoryName || '',
      catData.Severity || 'Major',
      parseFloat(catData.DefaultPenalty || 5),
      catData.Description || ''
    ];

    if (rowIndex > 0) {
      sheet.getRange(rowIndex, 1, 1, row.length).setValues([row]);
    } else {
      sheet.appendRow(row);
    }

    return { success: true, message: 'Đã lưu danh mục lỗi thành công!' };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Xóa danh mục lỗi
 */
function deleteErrorCategory(catId) {
  checkAdmin();
  var sheet = getSheet(SHEETS.ERROR_CATEGORIES);
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (values[i][0] == catId) {
      sheet.deleteRow(i + 1);
      return { success: true, message: 'Đã xóa danh mục lỗi!' };
    }
  }
  return { success: false, message: 'Không tìm thấy danh mục lỗi để xóa!' };
}

// ============================================================================
// 4. QUẢN LÝ ĐỊNH MỨC THEO NGƯỜI VÀ DỰ ÁN (TARGETS)
// ============================================================================

/**
 * Lấy danh sách targets
 */
function getTargets() {
  return getSheetDataAsObjects(SHEETS.TARGETS);
}

/**
 * Lưu hoặc cập nhật Target
 */
function saveTarget(targetData) {
  checkAdmin();
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var sheet = getSheet(SHEETS.TARGETS);
    var values = sheet.getDataRange().getValues();
    var rowIndex = -1;

    if (targetData.TargetID) {
      for (var i = 1; i < values.length; i++) {
        if (values[i][0] == targetData.TargetID) {
          rowIndex = i + 1;
          break;
        }
      }
    }

    var row = [
      targetData.TargetID || ('TGT' + Utilities.formatDate(new Date(), TIMEZONE, 'yyMMddHHmmss')),
      targetData.MemberID || '',
      targetData.ProjectID || '',
      parseFloat(targetData.DailyTarget || 120),
      parseFloat(targetData.TargetPerHour || 15),
      targetData.EffectiveDate || Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd')
    ];

    if (rowIndex > 0) {
      sheet.getRange(rowIndex, 1, 1, row.length).setValues([row]);
    } else {
      sheet.appendRow(row);
    }

    return { success: true, message: 'Đã lưu định mức thành công!' };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 5. CẤU HÌNH HỆ THỐNG (SETTINGS)
// ============================================================================

/**
 * Lấy cấu hình hệ thống dạng Object key-value
 */
function getSettings() {
  var rows = getSheetDataAsObjects(SHEETS.SETTINGS);
  var settings = {};
  for (var i = 0; i < rows.length; i++) {
    settings[rows[i].SettingKey] = rows[i].SettingValue;
  }
  return settings;
}

/**
 * Lưu cấu hình hệ thống
 * @param {Object} settingsObj Cặp key-value cài đặt
 */
function saveSettings(settingsObj) {
  checkAdmin();
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var sheet = getSheet(SHEETS.SETTINGS);
    var values = sheet.getDataRange().getValues();
    var existingKeys = {};

    for (var i = 1; i < values.length; i++) {
      existingKeys[values[i][0]] = i + 1;
    }

    for (var key in settingsObj) {
      if (settingsObj.hasOwnProperty(key)) {
        var val = settingsObj[key];
        if (existingKeys[key]) {
          sheet.getRange(existingKeys[key], 2).setValue(val);
        } else {
          sheet.appendRow([key, val, 'Cấu hình tự cập nhật']);
        }
      }
    }

    return { success: true, message: 'Đã cập nhật cài đặt hệ thống thành công!' };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Lưu thứ hạng tùy chỉnh do Admin thiết lập cho một khoảng thời gian
 * @param {string} periodKey Mã kỳ ví dụ 'WEEK_2026-10-19' hoặc 'DAY_2026-10-25'
 * @param {Object} rankMap Object dạng { "MB001": 1, "MB002": 2, ... }
 */
function saveCustomRankings(periodKey, rankMap) {
  checkAdmin();
  var key = 'CUSTOM_RANK_' + periodKey;
  var val = JSON.stringify(rankMap || {});
  var obj = {};
  obj[key] = val;
  saveSettings(obj);
  return { success: true, message: 'Đã lưu thay đổi thứ hạng của Admin thành công!' };
}

/**
 * Lấy thứ hạng tùy chỉnh do Admin thiết lập cho một khoảng thời gian
 * @param {string} periodKey
 */
function getCustomRankings(periodKey) {
  var settings = getSettings();
  var key = 'CUSTOM_RANK_' + periodKey;
  if (settings[key]) {
    try {
      return JSON.parse(settings[key]);
    } catch (e) {
      return null;
    }
  }
  return null;
}

// ============================================================================
// 6. NHẬT KÝ SỐ LIỆU HẰNG NGÀY (DAILY LOGS)
// ============================================================================

/**
 * Đọc danh sách Daily Logs với bộ lọc tối ưu trong RAM
 * @param {string} fromDate (yyyy-MM-dd)
 * @param {string} toDate (yyyy-MM-dd)
 * @param {string} memberId (Tùy chọn)
 * @param {string} projectId (Tùy chọn)
 */
function getDailyLogs(fromDate, toDate, memberId, projectId) {
  var logs = getSheetDataAsObjects(SHEETS.DAILY_LOGS);

  return logs.filter(function(row) {
    var matchDate = true;
    var rowDate = row.Date;

    if (fromDate && rowDate < fromDate) matchDate = false;
    if (toDate && rowDate > toDate) matchDate = false;

    var matchMember = !memberId || row.MemberID == memberId;
    var matchProject = !projectId || row.ProjectID == projectId;

    return matchDate && matchMember && matchProject;
  });
}

/**
 * Lưu hoặc cập nhật số liệu nhật ký hằng ngày
 * Có kiểm tra trạng thái khóa (Locked) và tự động tính toán các chỉ số
 * @param {Object} logData Dữ liệu nhập
 */
function saveDailyLog(logData) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var sheet = getSheet(SHEETS.DAILY_LOGS);
    var values = sheet.getDataRange().getValues();
    var headers = values[0];

    var user = getCurrentUser();
    var isUserAdmin = isAdmin();

    // Tự động đăng ký thành viên nếu là tên mới nhập tự do
    if (logData.MemberName) {
      try {
        var mSheet = getSheet(SHEETS.MEMBERS);
        var mValues = mSheet.getDataRange().getValues();
        var exists = false;
        for (var mi = 1; mi < mValues.length; mi++) {
          if (mValues[mi][1] == logData.MemberName || mValues[mi][0] == logData.MemberID) {
            exists = true;
            logData.MemberID = mValues[mi][0]; // Lấy đúng ID nếu đã tồn tại
            break;
          }
        }
        if (!exists) {
          mSheet.appendRow([logData.MemberID, logData.MemberName, '', 'ANNOTATOR', logData.TargetPerDay || 120, 15, 'Active', '']);
        }
      } catch(e) {}
    }

    // Tự động đăng ký dự án nếu là tên mới nhập tự do
    if (logData.ProjectName || logData.ProjectID) {
      try {
        var pSheet = getSheet(SHEETS.PROJECTS);
        var pValues = pSheet.getDataRange().getValues();
        var pExists = false;
        for (var pi = 1; pi < pValues.length; pi++) {
          if (pValues[pi][0] == logData.ProjectID || pValues[pi][1] == (logData.ProjectName || logData.ProjectID)) {
            pExists = true;
            logData.ProjectID = pValues[pi][0]; // Lấy đúng ID nếu đã có
            break;
          }
        }
        if (!pExists) {
          pSheet.appendRow([logData.ProjectID, logData.ProjectName || logData.ProjectID, 'General', logData.TargetPerDay || 120, 15, 'Active', 'Tự động tạo từ nhật ký']);
        }
      } catch(e) {}
    }

    // Kiểm tra dòng đã tồn tại chưa (theo LogID hoặc cặp Date + MemberID + ProjectID)
    var rowIndexToUpdate = -1;
    var isRowLocked = false;

    for (var i = 1; i < values.length; i++) {
      var r = values[i];
      var rLogId = r[headers.indexOf('LogID')];
      var rDate = r[headers.indexOf('Date')];
      var rMember = r[headers.indexOf('MemberID')];
      var rProject = r[headers.indexOf('ProjectID')];
      var rLocked = r[headers.indexOf('IsLocked')];

      if (rDate instanceof Date) {
        rDate = Utilities.formatDate(rDate, TIMEZONE, 'yyyy-MM-dd');
      }

      var match = false;
      if (logData.LogID && rLogId == logData.LogID) {
        match = true;
      } else if (!logData.LogID && rDate == logData.Date && rMember == logData.MemberID && rProject == logData.ProjectID) {
        match = true;
      }

      if (match) {
        rowIndexToUpdate = i + 1;
        isRowLocked = (rLocked === 'Yes' || rLocked === true || rLocked === 'LOCKED');
        break;
      }
    }

    // Nếu đã bị khóa và không phải Admin thì không được sửa
    if (isRowLocked && !isUserAdmin) {
      throw new Error('Dữ liệu ngày này đã bị Khóa bởi Quản trị viên, không thể chỉnh sửa!');
    }

    // Tính toán các chỉ số phái sinh
    var output = parseFloat(logData.Output || 0);
    var hours = parseFloat(logData.WorkHours || 8);
    var rework = parseFloat(logData.ReworkCount || 0);

    var isDoneJob = logData.IsDoneJob === true || logData.isDoneJob === true ||
                    (logData.Note && String(logData.Note).toLowerCase().indexOf('done') !== -1) ||
                    (logData.Note && String(logData.Note).toLowerCase().indexOf('hoàn thành') !== -1);

    var rawTarget = parseFloat(logData.TargetPerDay);
    var target = 2000;
    if (isDoneJob) {
      target = output > 0 ? output : 0;
    } else if (!isNaN(rawTarget) && rawTarget > 0) {
      target = rawTarget;
    }

    var noteToSave = logData.Note || '';
    if (isDoneJob && noteToSave.toLowerCase().indexOf('done') === -1) {
      noteToSave = '[Done job]' + (noteToSave ? ' ' + noteToSave : '');
    }

    // Productivity: Sản lượng / giờ
    var productivity = hours > 0 ? (output / hours) : 0;

    // Target completion rate (Nếu Done job thì luôn 100%, không bao giờ bị trừ % KPI)
    var targetComp = isDoneJob ? 100 : (target > 0 ? (output / target * 100) : (output > 0 ? 100 : 0));

    // Accuracy: Nếu không truyền, mặc định tính theo công thức: (Output - Rework) / Output * 100
    var accuracy = parseFloat(logData.Accuracy);
    if (isNaN(accuracy)) {
      accuracy = output > 0 ? Math.max(0, (output - rework) / output * 100) : 100;
    }

    var logId = logData.LogID || ('LOG' + Utilities.formatDate(new Date(), TIMEZONE, 'yyMMddHHmmss') + Math.floor(Math.random() * 1000));
    var logDateStr = logData.Date;
    if (logDateStr instanceof Date) {
      logDateStr = Utilities.formatDate(logDateStr, TIMEZONE, 'yyyy-MM-dd');
    }

    var rowValues = [
      logId,
      logDateStr,
      logData.MemberID,
      logData.MemberName || '',
      logData.ProjectID,
      output,
      target,
      hours,
      rework,
      parseFloat(accuracy.toFixed(2)),
      parseFloat(productivity.toFixed(2)),
      parseFloat(targetComp.toFixed(2)),
      noteToSave,
      isRowLocked ? 'Yes' : 'No'
    ];

    if (rowIndexToUpdate > 0) {
      sheet.getRange(rowIndexToUpdate, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }

    return {
      success: true,
      message: 'Đã lưu số liệu nhật ký thành công!',
      logId: logId
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Xóa một bản ghi nhật ký nhập số liệu hằng ngày (dành cho trường hợp nhập nhầm)
 * @param {string} logId Mã bản ghi cần xóa
 */
function deleteDailyLog(logId) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var sheet = getSheet(SHEETS.DAILY_LOGS);
    var values = sheet.getDataRange().getValues();
    var headers = values[0];
    var idCol = headers.indexOf('LogID');
    if (idCol === -1) idCol = 0;

    for (var i = 1; i < values.length; i++) {
      if (values[i][idCol] == logId) {
        var dateCol = headers.indexOf('Date');
        var memCol = headers.indexOf('MemberName');
        var deletedDate = values[i][dateCol !== -1 ? dateCol : 1];
        if (deletedDate instanceof Date) {
          deletedDate = Utilities.formatDate(deletedDate, TIMEZONE, 'yyyy-MM-dd');
        }
        var deletedMember = values[i][memCol !== -1 ? memCol : 3] || 'thành viên';

        sheet.deleteRow(i + 1);
        return {
          success: true,
          message: 'Đã xóa bản ghi ngày ' + deletedDate + ' của ' + deletedMember + ' thành công!'
        };
      }
    }

    return {
      success: false,
      message: 'Không tìm thấy bản ghi nhập số liệu có mã: ' + logId
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Lấy danh sách toàn bộ lịch sử nhập số liệu, sắp xếp bản ghi mới nhất lên đầu
 */
function getDailyLogsHistory() {
  var logs = getSheetDataAsObjects(SHEETS.DAILY_LOGS);
  logs.sort(function(a, b) {
    var dateA = a.Date || '';
    var dateB = b.Date || '';
    if (dateB !== dateA) {
      return (dateB > dateA) ? 1 : -1;
    }
    return (b._rowIndex || 0) - (a._rowIndex || 0);
  });
  return logs;
}

/**
 * Khóa hoặc Mở khóa dữ liệu theo ngày (Chỉ Admin)
 * @param {string} dateStr Ngày cần khóa (yyyy-MM-dd)
 * @param {boolean} lockStatus true: Khóa, false: Mở khóa
 */
function lockDayLogs(dateStr, lockStatus) {
  checkAdmin();
  var sheet = getSheet(SHEETS.DAILY_LOGS);
  var values = sheet.getDataRange().getValues();
  var updatedCount = 0;

  for (var i = 1; i < values.length; i++) {
    var rDate = values[i][1];
    if (rDate instanceof Date) {
      rDate = Utilities.formatDate(rDate, TIMEZONE, 'yyyy-MM-dd');
    }
    if (rDate === dateStr) {
      sheet.getRange(i + 1, 14).setValue(lockStatus ? 'Yes' : 'No');
      updatedCount++;
    }
  }

  return {
    success: true,
    message: (lockStatus ? 'Đã khóa' : 'Đã mở khóa') + ' thành công ' + updatedCount + ' dòng số liệu ngày ' + dateStr
  };
}

// ============================================================================
// 7. NHẬT KÝ LỖI (ERROR LOGS) & KHIẾU NẠI (APPEALS)
// ============================================================================

/**
 * Lấy danh sách lỗi có bộ lọc (hỗ trợ lọc theo Người ghi QC)
 */
function getErrorLogs(fromDate, toDate, memberText, projectText, status, qcText) {
  var logs = getSheetDataAsObjects(SHEETS.ERROR_LOGS);

  return logs.filter(function(row) {
    var matchDate = true;
    var rowDate = row.Date;

    if (fromDate && rowDate < fromDate) matchDate = false;
    if (toDate && rowDate > toDate) matchDate = false;

    var matchMember = true;
    if (memberText && memberText.trim()) {
      var mQ = memberText.toLowerCase().trim();
      var mName = (row.MemberName || '').toLowerCase();
      var mId = (row.MemberID || '').toLowerCase();
      matchMember = (mName.indexOf(mQ) !== -1 || mId.indexOf(mQ) !== -1);
    }

    var matchProject = true;
    if (projectText && projectText.trim()) {
      var pQ = projectText.toLowerCase().trim();
      var pId = (row.ProjectID || '').toLowerCase();
      matchProject = (pId.indexOf(pQ) !== -1);
    }

    var matchStatus = !status || row.Status == status;

    var matchQC = true;
    if (qcText && qcText.trim()) {
      var qcQ = qcText.toLowerCase().trim();
      var rowQc = (row.CreatedBy || row.ReportedBy || '').toLowerCase();
      matchQC = (rowQc.indexOf(qcQ) !== -1);
    }

    return matchDate && matchMember && matchProject && matchStatus && matchQC;
  });
}

/**
 * Ghi nhận lỗi mới tinh gọn (QC hoặc Admin)
 * @param {Object} errData
 */
function saveErrorLog(errData) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var sheet = getSheet(SHEETS.ERROR_LOGS);
    var user = getCurrentUser();

    var errId = errData.ErrorID || ('ERR' + Utilities.formatDate(new Date(), TIMEZONE, 'yyMMddHHmmss') + Math.floor(Math.random() * 100));
    var dateStr = errData.Date || Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
    if (dateStr instanceof Date) {
      dateStr = Utilities.formatDate(dateStr, TIMEZONE, 'yyyy-MM-dd');
    }

    // Tự động đối chiếu MemberID nếu nhập tên
    var memberId = errData.MemberID || '';
    var memberName = errData.MemberName || '';
    if (memberName) {
      try {
        var mSheet = getSheet(SHEETS.MEMBERS);
        var mValues = mSheet.getDataRange().getValues();
        for (var mi = 1; mi < mValues.length; mi++) {
          if (mValues[mi][1] == memberName || mValues[mi][0] == memberId) {
            memberId = mValues[mi][0];
            break;
          }
        }
      } catch(e) {}
    }

    // Ưu tiên Người ghi (QC) được chọn từ dropdown giao diện, nếu không có mới dùng user đăng nhập
    var createdBy = (errData.CreatedBy || errData.ReportedBy || '').trim();
    if (!createdBy) {
      createdBy = user.name || user.email || 'QC';
    }

    var row = [
      errId,
      dateStr,
      memberId || ('MB_' + memberName.replace(/\s+/g, '_')),
      memberName,
      errData.ProjectID || 'PRJ_3D_LIDAR',
      errData.TaskId || '',
      errData.Description || '',
      'Đang chờ', // Trạng thái mặc định: Đang chờ
      createdBy,
      Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss')
    ];

    sheet.appendRow(row);

    return {
      success: true,
      message: 'Đã ghi nhận lỗi thành công! (Mã: ' + errId + ')',
      errorId: errId
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Cập nhật trạng thái lỗi ('Đã sửa' hoặc 'Đang chờ')
 * @param {string} errorId Mã lỗi
 * @param {string} newStatus Trạng thái mới
 */
function updateErrorStatus(errorId, newStatus) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var sheet = getSheet(SHEETS.ERROR_LOGS);
    var values = sheet.getDataRange().getValues();

    for (var i = 1; i < values.length; i++) {
      if (values[i][0] == errorId) {
        sheet.getRange(i + 1, 8).setValue(newStatus); // Cột Status (cột 8)
        return {
          success: true,
          message: 'Đã cập nhật trạng thái lỗi thành "' + newStatus + '"!'
        };
      }
    }

    return { success: false, message: 'Không tìm thấy mã lỗi: ' + errorId };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Chỉnh sửa toàn bộ thông tin bản ghi lỗi (QC hoặc Admin)
 * @param {Object} errData { ErrorID, Date, MemberID, MemberName, TaskId, Description, Status, CreatedBy }
 */
function updateErrorLog(errData) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var errorId = errData.ErrorID;
    if (!errorId) return { success: false, message: 'Thiếu mã lỗi (ErrorID)!' };

    var sheet = getSheet(SHEETS.ERROR_LOGS);
    var values = sheet.getDataRange().getValues();

    for (var i = 1; i < values.length; i++) {
      if (values[i][0] == errorId) {
        var rowNum = i + 1;

        if (errData.Date) sheet.getRange(rowNum, 2).setValue(errData.Date);
        if (errData.MemberID) sheet.getRange(rowNum, 3).setValue(errData.MemberID);
        if (errData.MemberName) sheet.getRange(rowNum, 4).setValue(errData.MemberName);
        if (errData.TaskId !== undefined) sheet.getRange(rowNum, 6).setValue(errData.TaskId);
        if (errData.Description !== undefined) sheet.getRange(rowNum, 7).setValue(errData.Description);
        if (errData.Status) sheet.getRange(rowNum, 8).setValue(errData.Status);
        if (errData.CreatedBy) sheet.getRange(rowNum, 9).setValue(errData.CreatedBy);

        return {
          success: true,
          message: 'Đã lưu chỉnh sửa lỗi thành công! (Mã: ' + errorId + ')'
        };
      }
    }

    return { success: false, message: 'Không tìm thấy mã lỗi: ' + errorId };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Xóa một bản ghi lỗi khỏi bảng
 * @param {string} errorId
 */
function deleteErrorLog(errorId) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var sheet = getSheet(SHEETS.ERROR_LOGS);
    var values = sheet.getDataRange().getValues();

    for (var i = 1; i < values.length; i++) {
      if (values[i][0] == errorId) {
        sheet.deleteRow(i + 1);
        return {
          success: true,
          message: 'Đã xóa lỗi khỏi hệ thống thành công!'
        };
      }
    }

    return { success: false, message: 'Không tìm thấy mã lỗi: ' + errorId };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 8. LỊCH SỬ BÁO CÁO (REPORT HISTORY)
// ============================================================================

/**
 * Đọc lịch sử các báo cáo đã lưu
 */
function getReportHistory() {
  return getSheetDataAsObjects(SHEETS.REPORT_HISTORY);
}

/**
 * Xóa một bản ghi lịch sử báo cáo
 */
function deleteReportRecord(reportId) {
  checkAdmin();
  var sheet = getSheet(SHEETS.REPORT_HISTORY);
  var values = sheet.getDataRange().getValues();

  for (var i = 1; i < values.length; i++) {
    if (values[i][0] == reportId) {
      sheet.deleteRow(i + 1);
      return { success: true, message: 'Đã xóa báo cáo khỏi lịch sử!' };
    }
  }
  return { success: false, message: 'Không tìm thấy bản ghi báo cáo để xóa!' };
}

// ============================================================================
// 9. QUẢN LÝ THÀNH VIÊN & PHÂN QUYỀN VAI TRÒ (ROLES MANAGEMENT)
// ============================================================================

/**
 * Lấy danh sách 10 thành viên kèm vai trò hiện tại
 */
function getAllMembersWithRoles() {
  var members = getMembers(false);
  return {
    success: true,
    members: members,
    rolesList: ['Annotator', 'Annotator + QC', 'QC', 'Team Lead']
  };
}

/**
 * Cập nhật vai trò (Role) cho toàn bộ thành viên
 * @param {Object} rolesMap Cặp key-value { "MB001": "Team Lead", "MB002": "Annotator + QC", ... }
 */
function saveAllMemberRoles(rolesMap) {
  checkAdmin(); // Chỉ Team Lead mới có quyền phân quyền
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var sheet = getSheet(SHEETS.MEMBERS);
    var values = sheet.getDataRange().getValues();

    for (var i = 1; i < values.length; i++) {
      var mId = values[i][0];
      if (rolesMap[mId]) {
        sheet.getRange(i + 1, 4).setValue(rolesMap[mId]); // Cột 4 là Role
      }
    }

    return {
      success: true,
      message: 'Đã cập nhật phân quyền vai trò cho đội ngũ thành công!'
    };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 10. ĐIỂM DANH HẰNG NGÀY & TÁC PHONG (ATTENDANCE MANAGEMENT)
// ============================================================================

/**
 * Lấy bảng điểm danh của một ngày cụ thể (Nếu chưa điểm danh thì trả về mặc định Có mặt & Đạt)
 * @param {string} dateStr (yyyy-MM-dd)
 */
function getDailyAttendance(dateStr) {
  dateStr = dateStr || Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');

  var members = getMembers(true);
  var attSheet = getSheet(SHEETS.ATTENDANCE);
  var attData = attSheet.getDataRange().getValues();

  var savedMap = {};
  for (var i = 1; i < attData.length; i++) {
    var rowDate = attData[i][1];
    var rowDateStr = (rowDate instanceof Date) ? Utilities.formatDate(rowDate, TIMEZONE, 'yyyy-MM-dd') : String(rowDate);

    if (rowDateStr === dateStr) {
      var mId = attData[i][2];
      savedMap[mId] = {
        attendanceId: attData[i][0],
        status: attData[i][5] || 'Có mặt',
        demeanor: attData[i][6] || 'Đạt',
        note: attData[i][7] || ''
      };
    }
  }

  var isSaved = Object.keys(savedMap).length > 0;
  var resultList = [];

  for (var m = 0; m < members.length; m++) {
    var mb = members[m];
    var item = {
      memberId: mb.MemberID,
      memberName: mb.FullName,
      role: mb.Role,
      status: 'Có mặt',
      demeanor: 'Đạt',
      note: ''
    };

    if (savedMap[mb.MemberID]) {
      item.status = savedMap[mb.MemberID].status;
      item.demeanor = savedMap[mb.MemberID].demeanor;
      item.note = savedMap[mb.MemberID].note;
    }

    resultList.push(item);
  }

  return {
    success: true,
    date: dateStr,
    displayDate: formatDateVietnamese(dateStr),
    isSaved: isSaved,
    attendance: resultList
  };
}

/**
 * Lưu bảng điểm danh và tác phong cho một ngày
 * @param {string} dateStr (yyyy-MM-dd)
 * @param {Array} attendanceList Mảng [{ memberId, status, demeanor, note }]
 */
function saveDailyAttendance(dateStr, attendanceList) {
  checkQaOrAdmin(); // Team Lead hoặc QC đều có thể điểm danh
  if (!dateStr || !attendanceList || attendanceList.length === 0) {
    return { success: false, message: 'Dữ liệu điểm danh không hợp lệ!' };
  }

  var user = getCurrentUser();
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var sheet = getSheet(SHEETS.ATTENDANCE);
    var values = sheet.getDataRange().getValues();
    var nowStr = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

    // Tìm các dòng của ngày này đã tồn tại
    var existingRowMap = {}; // mId -> rowIndex
    for (var i = 1; i < values.length; i++) {
      var rowDate = values[i][1];
      var rowDateStr = (rowDate instanceof Date) ? Utilities.formatDate(rowDate, TIMEZONE, 'yyyy-MM-dd') : String(rowDate);
      if (rowDateStr === dateStr) {
        var mId = values[i][2];
        existingRowMap[mId] = i + 1;
      }
    }

    var members = getMembers(false);
    var memberInfoMap = {};
    for (var m = 0; m < members.length; m++) {
      memberInfoMap[members[m].MemberID] = members[m];
    }

    var newRows = [];

    for (var a = 0; a < attendanceList.length; a++) {
      var item = attendanceList[a];
      var mInfo = memberInfoMap[item.memberId] || { FullName: item.memberName || item.memberId, Role: 'Annotator' };
      var rIndex = existingRowMap[item.memberId];

      var rowData = [
        rIndex ? values[rIndex - 1][0] : ('ATT' + Utilities.formatDate(new Date(), TIMEZONE, 'yyMMddHHmmss') + '_' + (a + 1)),
        dateStr,
        item.memberId,
        mInfo.FullName,
        mInfo.Role,
        item.status || 'Có mặt',
        item.demeanor || 'Đạt',
        item.note || '',
        user.name,
        nowStr
      ];

      if (rIndex) {
        sheet.getRange(rIndex, 1, 1, rowData.length).setValues([rowData]);
      } else {
        newRows.push(rowData);
      }
    }

    if (newRows.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
    }

    return {
      success: true,
      message: 'Đã lưu bảng điểm danh ngày ' + formatDateVietnamese(dateStr) + ' thành công!'
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Đọc lịch sử điểm danh theo khoảng ngày
 * @param {string} fromDate (yyyy-MM-dd)
 * @param {string} toDate (yyyy-MM-dd)
 */
function getAttendanceHistory(fromDate, toDate) {
  var rows = getSheetDataAsObjects(SHEETS.ATTENDANCE);
  var filtered = rows.filter(function(r) {
    if (fromDate && r.Date < fromDate) return false;
    if (toDate && r.Date > toDate) return false;
    return true;
  });

  return {
    success: true,
    history: filtered
  };
}

// ============================================================================
// 11. ĐÁNH GIÁ NĂNG LỰC THÀNH VIÊN THEO TUẦN (4 TIÊU CHÍ: NS 30%, CL 40%, SL 15%, YT 15%)
// ============================================================================

/**
 * Trích xuất 2 chữ cái viết tắt từ họ tên (VD: "Đặng Trường Huy" -> "TH", "Lê Việt Anh" -> "VA")
 */
function getMemberInitials(name) {
  if (!name) return 'TV';
  var parts = name.trim().split(/\s+/);
  if (parts.length === 1) return parts[0].substring(0, 2).toUpperCase();
  var p1 = parts[parts.length - 2];
  var p2 = parts[parts.length - 1];
  return (p1.charAt(0) + p2.charAt(0)).toUpperCase();
}

/**
 * Phân loại điểm số theo 5 mức chuẩn tham chiếu VinFast (Thang 1-100)
 * Xếp loại chung: L3 >= 90, L2 từ 70 đến 89, L1 dưới 70
 * - 90 - 100: Xuất sắc (L3)
 * - 80 - 89: Tốt (L2 cao)
 * - 70 - 79: Đạt (L2 thấp)
 * - 60 - 69: Cần cải thiện (L1)
 * - Dưới 60: Chưa đạt (< L1)
 */
function classifyEvaluationScore(score) {
  var s = Math.round(Number(score) || 0);
  if (s >= 90) {
    return {
      level: 'L3',
      subLevel: 'Xuất sắc',
      bracket: '90 - 100',
      badgeClass: 'badge-l3',
      fillClass: 'fill-l3',
      borderClass: 'card-border-l3',
      color: '#10b981',
      label: 'L3 (Xuất sắc)'
    };
  } else if (s >= 80) {
    return {
      level: 'L2',
      subLevel: 'Tốt (L2 cao)',
      bracket: '80 - 89',
      badgeClass: 'badge-l2',
      fillClass: 'fill-l2',
      borderClass: 'card-border-l2',
      color: '#2563eb',
      label: 'L2 (Tốt)'
    };
  } else if (s >= 70) {
    return {
      level: 'L2',
      subLevel: 'Đạt (L2 thấp)',
      bracket: '70 - 79',
      badgeClass: 'badge-l2-low',
      fillClass: 'fill-l2-low',
      borderClass: 'card-border-l2-low',
      color: '#0284c7',
      label: 'L2 (Đạt)'
    };
  } else if (s >= 60) {
    return {
      level: 'L1',
      subLevel: 'Cần cải thiện',
      bracket: '60 - 69',
      badgeClass: 'badge-l1-mid',
      fillClass: 'fill-l1-mid',
      borderClass: 'card-border-l1-mid',
      color: '#f59e0b',
      label: 'L1 (Cần cải thiện)'
    };
  } else {
    return {
      level: 'L1',
      subLevel: 'Chưa đạt',
      bracket: 'Dưới 60',
      badgeClass: 'badge-below',
      fillClass: 'fill-below',
      borderClass: 'card-border-below',
      color: '#ef4444',
      label: 'L1 (Chưa đạt)'
    };
  }
}

/**
 * Cấu hình ngưỡng số liệu định lượng mặc định cho 5 mức điểm
 * Có thể điều chỉnh được bởi Team Lead qua cài đặt EVAL_THRESHOLDS
 */
function getDefaultEvaluationThresholds() {
  return {
    annotator: {
      // 1. Năng suất (30%) - Sản lượng chuẩn 1.200/ngày (TB các ngày có số liệu, bỏ qua Done job & nghỉ)
      output_standard: 1200,
      output_l3: 2000,       // >= 2.000: Xuất sắc (90-100)
      output_l2_high: 1200,  // >= 1.200: Tốt (80-89)
      output_l2_low: 900,    // 900 - 1.199: Đạt (70-79)
      output_l1: 600,        // 600 - 899: Cần cải thiện (60-69)
      // Dưới 600: Chưa đạt (<60)

      // 2. Chất lượng (40%) - Tỉ lệ đúng Accuracy (%)
      acc_l3: 98.0,          // >= 98%: 90-100
      acc_l2_high: 95.0,     // 95.0% - 97.9%: 80-89
      acc_l2_low: 90.0,      // 90.0% - 94.9%: 70-79
      acc_l1: 80.0,          // 80.0% - 89.9%: 60-69
      // Dưới 80%: <60

      // 3. Hiệu quả sửa lỗi (15%) - Tỉ lệ Rework (%)
      rework_l3: 2.0,        // <= 2.0%: 90-100
      rework_l2_high: 5.0,   // 2.1% - 5.0%: 80-89
      rework_l2_low: 10.0,   // 5.1% - 10.0%: 70-79
      rework_l1: 18.0        // 10.1% - 18.0%: 60-69
      // Trên 18%: <60
    },
    qc: {
      // 1. Năng suất QC (30%) - Khối lượng kiểm tra so với định mức (%)
      volume_l3: 120,        // >= 120%: 90-100
      volume_l2_high: 100,   // 100% - 119%: 80-89
      volume_l2_low: 85,     // 85% - 99%: 70-79
      volume_l1: 70,         // 70% - 84%: 60-69

      // 2. Chất lượng QC (40%) - Độ chính xác phân loại lỗi (%)
      acc_l3: 99.0,
      acc_l2_high: 96.0,
      acc_l2_low: 92.0,
      acc_l1: 85.0,

      // 3. Hiệu quả sửa lỗi QC (15%) - Tỉ lệ bỏ sót lỗi Miss rate (%)
      miss_l3: 1.0,          // <= 1.0%: 90-100
      miss_l2_high: 3.0,     // 1.1% - 3.0%: 80-89
      miss_l2_low: 6.0,      // 3.1% - 6.0%: 70-79
      miss_l1: 10.0          // 6.1% - 10.0%: 60-69
    }
  };
}

/**
 * Lấy Bảng Thang Điểm Tham Chiếu (Rubric 5 mức) chi tiết cho từng vai trò và chỉ số con
 */
function getDefaultEvaluationRubric() {
  return [
    // ---------------- ANNOTATOR ----------------
    {
      role: 'Annotator',
      criterion: 'Năng suất (30%)',
      subCriterion: 'Sản lượng đối tượng/ngày',
      detailNote: 'Chuẩn 1.200 đối tượng/ngày (tính TB các ngày có số liệu, bỏ qua ngày "Done job" và ngày nghỉ)',
      l3: 'TB ≥ 2.000/ngày, năng suất vượt bậc, duy trì ổn định cả tuần.',
      l2_high: 'TB 1.200 – 1.999/ngày (đạt & vượt chuẩn 1.200 đối tượng/ngày).',
      l2_low: 'TB 900 – 1.199/ngày hoặc sản lượng dao động thất thường giữa các ngày.',
      l1_mid: 'TB 600 – 899/ngày, thao tác còn chậm, chưa đạt chuẩn.',
      below_60: 'Dưới 600/ngày, năng suất rất thấp, chưa đáp ứng yêu cầu tối thiểu.'
    },
    {
      role: 'Annotator',
      criterion: 'Năng suất (30%)',
      subCriterion: 'Tiến độ hoàn thành job',
      detailNote: 'Đo lường việc nộp job đúng hoặc sớm hơn deadline được giao',
      l3: 'Hoàn thành sớm hơn deadline (Done job sớm), sẵn sàng nhận thêm task hỗ trợ team.',
      l2_high: 'Hoàn thành 100% job đúng hạn cam kết, không để tồn đọng.',
      l2_low: 'Đúng hạn 90%–95%, có task hoàn thành sát giờ deadline, cần nhắc nhở nhẹ.',
      l1_mid: 'Trễ hạn 1–2 lần trong tuần, ảnh hưởng nhẹ đến khâu QC kiểm tra.',
      below_60: 'Thường xuyên trễ deadline (> 2 lần/tuần), gây gián đoạn dây chuyền của nhóm.'
    },
    {
      role: 'Annotator',
      criterion: 'Chất lượng (40%)',
      subCriterion: 'Độ chính xác Annotation & Kiểm soát lỗi',
      detailNote: 'Tỉ lệ đúng khi QC kiểm tra (Accuracy %) & Theo dõi các lỗi: box bay, box chìm, missing box, sai kích thước (rộng/hở point), nhảy ID, nghiêng, sai hướng, sai attribute',
      l3: 'Accuracy ≥ 98%, 0 lỗi Critical; không mắc lỗi cơ bản (box bay, chìm, missing box, hở point, nhảy ID, sai attribute). Bounding box ôm sát mượt mà.',
      l2_high: 'Accuracy 95.0% – 97.9%, rất ít lỗi nhỏ (Minor), không lặp lỗi hệ thống; nắm vững guideline 3D LiDAR.',
      l2_low: 'Accuracy 90.0% – 94.9%, thỉnh thoảng còn lỗi bo khung hở point hoặc nhầm lẫn attribute phụ.',
      l1_mid: 'Accuracy 80.0% – 89.9%, còn nhiều lỗi missing box, nhảy ID hoặc góc xoay nghiêng chưa chuẩn.',
      below_60: 'Accuracy < 80.0% hoặc mắc lỗi Critical (box bay, box chìm diện rộng, mất track ID), chưa nắm vững guideline.'
    },
    {
      role: 'Annotator',
      criterion: 'Hiệu quả sửa lỗi (15%)',
      subCriterion: 'Tỉ lệ Rework & Khả năng tự khắc phục',
      detailNote: 'Tỉ lệ bị trả về (rework %), số lần sửa lại, khả năng tự khắc phục mà không cần chỉ đi chỉ lại',
      l3: 'Tỉ lệ rework ≤ 2.0%, sửa 1 lần duy nhất là đạt 100%, tự rà soát và khắc phục triệt để lỗi trước khi bàn giao.',
      l2_high: 'Tỉ lệ rework 2.1% – 5.0%, sửa lại tối đa 1 lần, tiếp thu nhanh và chính xác phản hồi của QC.',
      l2_low: 'Tỉ lệ rework 5.1% – 10.0%, thỉnh thoảng phải sửa lại lần thứ 2 mới đạt tiêu chuẩn.',
      l1_mid: 'Tỉ lệ rework 10.1% – 18.0%, phải chỉ đi chỉ lại nhiều lần cùng một lỗi, sửa còn sót.',
      below_60: 'Tỉ lệ rework > 18.0%, sửa đi sửa lại ≥ 3 lần, không tự khắc phục được lỗi nếu không có người kèm.'
    },
    {
      role: 'Annotator',
      criterion: 'Ý thức (15%)',
      subCriterion: 'Kỷ luật, Trách nhiệm, Hợp tác',
      detailNote: 'Đi làm đủ đúng giờ; chủ động xác định vấn đề, tự tìm lỗi; hỗ trợ thành viên, hỏi khi chưa chắc',
      l3: 'Đi làm đủ, 100% đúng giờ; chủ động xác định ca khó, tự tìm lỗi; nhiệt tình hỗ trợ đồng đội, tích cực chia sẻ tips.',
      l2_high: 'Đi làm đủ, đúng giờ (nghỉ có phép báo trước); tự giác kiểm tra trước khi nộp; chủ động hỏi khi chưa chắc chắn để không làm sai.',
      l2_low: 'Đi làm cơ bản đủ (đi muộn ≤ 1 lần); hoàn thành việc được giao, biết hỏi khi gặp vướng mắc, hợp tác tốt.',
      l1_mid: 'Đi muộn 2 lần hoặc nghỉ đột xuất không báo trước kịp; ít chủ động, thụ động chờ nhắc nhở.',
      below_60: 'Vắng mặt không phép hoặc đi muộn nhiều lần; tự ý làm sai guideline không hỏi, thiếu tinh thần hợp tác.'
    },

    // ---------------- QC (ANNOTATOR + QC) ----------------
    {
      role: 'QC',
      criterion: 'Năng suất (30%)',
      subCriterion: 'Khối lượng kiểm tra & Tiến độ QC',
      detailNote: 'Khối lượng kiểm tra theo chuẩn riêng cho QC; tốc độ QC không làm chậm tiến độ chung của team',
      l3: 'Khối lượng kiểm tra ≥ 120% định mức QC; tốc độ nhanh vượt bậc, trả hàng kiểm tra sớm, giải phóng task tức thì.',
      l2_high: 'Khối lượng kiểm tra đạt 100% – 119% định mức QC; giữ nhịp độ kiểm tra đều đặn, không làm nghẽn tiến độ chung.',
      l2_low: 'Đạt 85% – 99% định mức QC; vừa vặn hoàn thành nhiệm vụ kiểm tra được phân bổ.',
      l1_mid: 'Đạt 70% – 84% định mức; tốc độ kiểm tra chậm, còn để dồn ứ task kiểm tra.',
      below_60: 'Đạt < 70% định mức; kiểm tra chậm trễ nghiêm trọng, làm chậm tiến độ toàn team.'
    },
    {
      role: 'QC',
      criterion: 'Chất lượng (40%)',
      subCriterion: 'Độ chính xác phát hiện & Phân loại lỗi',
      detailNote: 'Phát hiện và phân loại lỗi chuẩn xác; kết luận đúng lỗi nào cần sửa, lỗi nào chấp nhận được trong dung sai',
      l3: 'Bắt lỗi chính xác 100%; phân loại chuẩn xác mức độ (Critical/Major/Minor); quyết định lỗi công tâm, đúng trọng tâm tiêu chuẩn.',
      l2_high: 'Bắt lỗi chuẩn xác, phân loại rõ ràng, kết luận chuẩn lỗi nào cần sửa, lỗi nào nằm trong ngưỡng dung sai chấp nhận được.',
      l2_low: 'Phát hiện lỗi tốt nhưng đôi khi phân loại mức độ chưa hoàn toàn nhất quán, cần Team Lead chuẩn hóa.',
      l1_mid: 'Bắt sót một số lỗi hoặc bắt lỗi sai tiêu chuẩn (lỗi không có trong guideline vẫn bắt sửa).',
      below_60: 'Bắt lỗi tùy tiện, hiểu sai quy chuẩn dự án, phân loại sai lệch nghiêm trọng.'
    },
    {
      role: 'QC',
      criterion: 'Hiệu quả sửa lỗi (15%)',
      subCriterion: 'Miss rate & Hiệu quả xác nhận sau fix',
      detailNote: 'Tỉ lệ bỏ sót lỗi (miss rate, càng thấp càng tốt) & Kiểm tra lại lỗi đã được annotator sửa đúng chưa',
      l3: 'Miss rate ≤ 1.0% (khách hàng hoặc Lead audit không thấy sót); nghiệm thu sau fix nhanh gọn, triệt để 100%.',
      l2_high: 'Miss rate 1.1% – 3.0%; kiểm tra lại sau fix chuẩn xác, không để lọt lại lỗi cũ đã chỉ định.',
      l2_low: 'Miss rate 3.1% – 6.0%; đôi khi còn sót lỗi minor khi kiểm tra lại sau fix.',
      l1_mid: 'Miss rate 6.1% – 10.0%; quy trình nghiệm thu sau fix còn sơ sài, còn để lọt lỗi sang khâu sau.',
      below_60: 'Miss rate > 10.0%; để lọt nhiều lỗi nghiêm trọng (Critical) ra khách hàng, kiểm tra sau fix qua loa.'
    },
    {
      role: 'QC',
      criterion: 'Ý thức (15%)',
      subCriterion: 'Khách quan, Tuân thủ quy trình, Phản hồi',
      detailNote: 'Chấm công bằng không thiên vị; tuân thủ quy trình; góp ý rõ ràng, kịp thời cho annotator',
      l3: 'Tuyệt đối khách quan, chấm công bằng không thiên vị; phản hồi cực kỳ chi tiết (kèm tọa độ, hình ảnh, cách fix); hướng dẫn nhiệt tình cho annotator tiến bộ.',
      l2_high: 'Khách quan, tuân thủ đúng quy trình QC; phản hồi rõ ràng, kịp thời, thái độ xây dựng, hỗ trợ annotator.',
      l2_low: 'Tuân thủ quy trình; phản hồi ngắn gọn nhưng đủ thông tin; thái độ hợp tác đúng mực.',
      l1_mid: 'Phản hồi chậm trễ làm annotator phải chờ đợi; giải thích lỗi chưa rõ ràng khiến annotator khó sửa.',
      below_60: 'Chấm cảm tính, thiên vị; phản hồi gay gắt hoặc thiếu hợp tác làm rạn nứt mối quan hệ nội bộ team.'
    }
  ];
}

/**
 * Lấy Danh Sách Kỹ Năng / Năng Lực Cần Đánh Giá (Competency Framework Matrix) cho từng vai trò
 */
function getDefaultCompetencyMatrix() {
  return {
    annotator: [
      {
        group: 'Kỹ năng chuyên môn',
        groupIcon: '🎯',
        skillName: 'Độ chính xác không gian 3D (3D Bounding Box Accuracy)',
        definition: 'Khả năng định vị, ước lượng kích thước chuẩn và bo sát điểm point cloud LiDAR, xác định góc xoay (heading/yaw) và kiểm soát cao độ (ground height).',
        goodBehavior: 'Box ôm khít đám mây điểm (không lọt điểm ra ngoài, không để viền thừa); gán đúng ground plane, không có box bay hay box chìm dưới lòng đường.',
        poorBehavior: 'Box quá rộng gây loãng điểm, hoặc bo quá sát làm hở point; góc hướng ngược 180 độ; đặt box cắm sâu vào mặt đường.',
        relatedMetric: 'Chất lượng (40%) · Accuracy & Không lỗi Critical'
      },
      {
        group: 'Kỹ năng chuyên môn',
        groupIcon: '🎯',
        skillName: 'Tracking Sequence & Gán Thuộc Tính (Tracking & Attributes)',
        definition: 'Năng lực duy trì nhất quán ID đối tượng xuyên suốt chuỗi frame và gán chính xác các thuộc tính phân loại (Moving, Parked, Occluded, Truncated...).',
        goodBehavior: 'Giữ ID liên tục mượt mà dù đối tượng bị che khuất tạm thời; gán đúng 100% thuộc tính theo ngữ cảnh giao thông thực tế.',
        poorBehavior: 'Nhảy ID liên tục khi vật thể đi qua bóng râm/vật cản; nhầm lẫn giữa xe đỗ và xe dừng đèn đỏ; bỏ sót attribute quan trọng.',
        relatedMetric: 'Chất lượng (40%) · Kiểm soát lỗi nhảy ID, sai attribute'
      },
      {
        group: 'Kỹ năng làm việc',
        groupIcon: '⚡',
        skillName: 'Quản lý thời gian & Duy trì nhịp độ (Workload & Speed Management)',
        definition: 'Khả năng phân bổ thời gian hợp lý cho từng task, sử dụng thành thạo phím tắt thao tác, duy trì nhịp độ gán nhãn ổn định để đạt chuẩn 1.200 đối tượng/ngày.',
        goodBehavior: 'Thao tác phím tắt nhanh, nhịp độ làm việc đều đặn cả ngày; hoàn thành đúng tiến độ hoặc Done job sớm mà vẫn bảo đảm độ chuẩn xác.',
        poorBehavior: 'Thao tác chậm chạp; mất tập trung; sản lượng trồi sụt thất thường giữa các ngày; hoàn thành trễ deadline.',
        relatedMetric: 'Năng suất (30%) · Sản lượng TB/ngày & Tiến độ hoàn thành job'
      },
      {
        group: 'Kỹ năng tự cải thiện',
        groupIcon: '🛠️',
        skillName: 'Tự kiểm soát chất lượng & Sửa lỗi dứt điểm (Self-Check & Error Resolution)',
        definition: 'Thói quen tự rà soát trước khi bàn giao task, khả năng tiếp thu phản hồi từ QC và khắc phục dứt điểm lỗi ngay trong lần sửa đầu tiên.',
        goodBehavior: 'Tự review 100% trước khi submit; sửa lỗi 1 lần là đạt ngay; ghi nhớ phản hồi của QC và không lặp lại cùng loại lỗi ở sequence tiếp theo.',
        poorBehavior: 'Nộp bài cẩu thả chờ QC bắt lỗi; sửa lỗi qua loa dẫn đến bị trả về nhiều lần (rework ≥ 2 lần); lặp lại cùng một lỗi đã được chỉ.',
        relatedMetric: 'Hiệu quả sửa lỗi (15%) · Tỉ lệ Rework & Số lần sửa lại'
      },
      {
        group: 'Thái độ và hợp tác',
        groupIcon: '🌟',
        skillName: 'Kỷ luật, Trách nhiệm & Tinh thần đồng đội (Discipline & Teamwork)',
        definition: 'Ý thức chấp hành thời gian biểu làm việc, tinh thần trách nhiệm với sản phẩm chung của nhóm và sự chủ động trao đổi, hỗ trợ đồng nghiệp.',
        goodBehavior: 'Đi làm đủ, đúng giờ; khi gặp trường hợp mập mờ, ca khó thì chủ động hỏi Mentor/Lead để làm đúng; sẵn sàng chia sẻ kinh nghiệm cho đồng đội.',
        poorBehavior: 'Đi muộn hoặc nghỉ không phép; tự ý đoán và gán nhãn ẩu khi chưa chắc chắn; thụ động, không tham gia tương tác nhóm.',
        relatedMetric: 'Ý thức (15%) · Chuyên cần, Trách nhiệm, Tinh thần hợp tác'
      }
    ],
    qc: [
      {
        group: 'Kỹ năng chuyên môn',
        groupIcon: '🎯',
        skillName: 'Thẩm định tiêu chuẩn & Phân loại lỗi (Error Detection & Classification)',
        definition: 'Năng lực soi chiếu đa góc nhìn (point cloud + camera), phát hiện các lỗi tinh vi và phân định đúng mức độ nghiêm trọng (Critical/Major/Minor).',
        goodBehavior: 'Phát hiện nhạy bén các vật thể thiếu (missing) ở khoảng cách xa; phân định chính xác giữa lỗi cần sửa và dung sai chấp nhận được theo guideline.',
        poorBehavior: 'Bỏ sót lỗi cơ bản; bắt lỗi sai tiêu chuẩn không có trong guideline; phân loại nhầm giữa lỗi nhỏ và lỗi nghiêm trọng.',
        relatedMetric: 'Chất lượng QC (40%) · Độ chính xác phát hiện & phân loại lỗi'
      },
      {
        group: 'Kỹ năng làm việc',
        groupIcon: '⚡',
        skillName: 'Điều phối luồng kiểm tra (QC Throughput & Pipeline Flow)',
        definition: 'Khả năng duy trì tốc độ kiểm tra nhanh, dứt khoát, giải phóng task kịp thời để không tạo điểm nghẽn (bottleneck) cho dây chuyền.',
        goodBehavior: 'Tốc độ kiểm tra nhanh, đạt hoặc vượt 120% định mức; trả task lỗi sớm cho annotator xử lý ngay trong ca làm việc.',
        poorBehavior: 'Ngâm task quá lâu trong hàng đợi; tốc độ QC chậm chạp khiến annotator phải chờ task để sửa hoặc thiếu việc.',
        relatedMetric: 'Năng suất QC (30%) · Khối lượng kiểm tra & Tiến độ QC'
      },
      {
        group: 'Kỹ năng tự cải thiện',
        groupIcon: '🛠️',
        skillName: 'Kiểm soát tỉ lệ lọt lỗi & Nghiệm thu sau fix (Miss Rate & Post-Fix Audit)',
        definition: 'Khả năng tự rà soát kết quả kiểm định của bản thân, giữ tỉ lệ bỏ sót lỗi (miss rate) ở mức tối thiểu và nghiệm thu nghiêm túc task sau khi sửa.',
        goodBehavior: 'Tỉ lệ lọt lỗi ra ngoài cực thấp (≤ 1%); kiểm tra lại kỹ lưỡng các điểm đã yêu cầu sửa, bảo đảm annotator đã khắc phục 100%.',
        poorBehavior: 'Nghiệm thu sau fix qua loa; bỏ qua lỗi cũ chưa được sửa triệt để; để lọt nhiều lỗi nghiêm trọng đến tay khách hàng/Lead.',
        relatedMetric: 'Hiệu quả sửa lỗi QC (15%) · Tỉ lệ bỏ sót lỗi (Miss rate) & Nghiệm thu sau fix'
      },
      {
        group: 'Thái độ và hợp tác',
        groupIcon: '🌟',
        skillName: 'Khách quan, Tuân thủ & Phản hồi mang tính xây dựng (Objectivity & Constructive Feedback)',
        definition: 'Đạo đức nghề nghiệp trong việc đánh giá công tâm, tuân thủ nghiêm ngặt quy trình và kỹ năng giao tiếp phản hồi mang tính hướng dẫn, tôn trọng đồng đội.',
        goodBehavior: 'Chấm điểm khách quan không thiên vị; phản hồi chi tiết kèm tọa độ, hình ảnh minh họa rõ ràng; giải thích hòa nhã giúp annotator nâng cao tay nghề.',
        poorBehavior: 'Chấm cảm tính; phản hồi cộc lốc hoặc dùng lời lẽ tiêu cực gây ức chế cho annotator; không chịu giải thích khi được thắc mắc.',
        relatedMetric: 'Ý thức QC (15%) · Khách quan, Tuân thủ quy trình, Phản hồi'
      }
    ]
  };
}

/**
 * Lưu cài đặt cấu hình ngưỡng đánh giá tùy chỉnh của Team Lead
 * @param {Object} thresholds Object chứa { annotator: {...}, qc: {...} }
 */
function saveEvaluationThresholds(thresholds) {
  checkQaOrAdmin();
  if (!thresholds) return { success: false, message: 'Dữ liệu ngưỡng không hợp lệ!' };

  var obj = {};
  obj['EVAL_THRESHOLDS'] = JSON.stringify(thresholds);
  saveSettings(obj);

  return {
    success: true,
    message: 'Đã lưu cấu hình ngưỡng đánh giá thành công!'
  };
}

/**
 * LẤY DỮ LIỆU ĐÁNH GIÁ NĂNG LỰC THÀNH VIÊN THEO TUẦN (MỚI: 4 TIÊU CHÍ)
 * 1) Năng suất – 30%
 * 2) Chất lượng – 40%
 * 3) Hiệu quả sửa lỗi – 15%
 * 4) Ý thức – 15%
 * Tổng = Math.round(NS*0.30 + CL*0.40 + SL*0.15 + YT*0.15)
 * @param {string} weekFromDate (yyyy-MM-dd)
 */
function getAttitudeEvaluation(weekFromDate) {
  var weekRange = weekFromDate ? getWeekRangeFromDate(parseDateIso(weekFromDate)) : getCurrentWeekRange();
  var fromStr = weekRange.fromStr;
  var toStr = weekRange.toStr;
  var periodKey = 'ATTITUDE_WEEK_' + fromStr;
  var comprehensivePeriodKey = 'EVALUATION_WEEK_' + fromStr;

  var members = getMembers(true);
  var attRows = getSheetDataAsObjects(SHEETS.ATTENDANCE);
  var dailyLogs = getSheetDataAsObjects(SHEETS.DAILY_LOGS);
  var errorRows = getSheetDataAsObjects(SHEETS.ERROR_LOGS);
  var settings = getSettings();

  // Tải cấu hình ngưỡng tùy chỉnh hoặc mặc định
  var activeThresholds = getDefaultEvaluationThresholds();
  if (settings['EVAL_THRESHOLDS']) {
    try {
      var customTh = JSON.parse(settings['EVAL_THRESHOLDS']);
      if (customTh && customTh.annotator && customTh.qc) {
        activeThresholds = customTh;
      }
    } catch(e) {}
  }

  // Lọc dữ liệu theo tuần
  var weekAtt = attRows.filter(function(r) {
    return r.Date >= fromStr && r.Date <= toStr;
  });
  var weekLogs = dailyLogs.filter(function(l) {
    return l.Date >= fromStr && l.Date <= toStr;
  });
  var weekErrors = errorRows.filter(function(e) {
    return e.Date >= fromStr && e.Date <= toStr;
  });

  // Kiểm tra cấu hình tùy chỉnh do Team Lead lưu
  var savedCustom = null;
  if (settings[comprehensivePeriodKey]) {
    try {
      savedCustom = JSON.parse(settings[comprehensivePeriodKey]);
    } catch (e) {
      savedCustom = null;
    }
  } else if (settings[periodKey]) {
    try {
      var oldCustom = JSON.parse(settings[periodKey]);
      if (oldCustom) {
        savedCustom = oldCustom;
      }
    } catch (e) {
      savedCustom = null;
    }
  }

  var nsList = []; // Năng suất (30%)
  var clList = []; // Chất lượng (40%)
  var slList = []; // Hiệu quả sửa lỗi (15%)
  var ytList = []; // Ý thức (15%)
  var overallList = []; // Tổng hợp (100%)

  var totalNsSum = 0;
  var totalClSum = 0;
  var totalSlSum = 0;
  var totalYtSum = 0;
  var totalOverallSum = 0;

  var nsGoodCount = 0;
  var clGoodCount = 0;
  var slGoodCount = 0;
  var ytGoodCount = 0;
  var overallGoodCount = 0;

  for (var m = 0; m < members.length; m++) {
    var mb = members[m];
    var mAtt = weekAtt.filter(function(r) { return r.MemberID === mb.MemberID; });
    var mLogs = weekLogs.filter(function(l) { return l.MemberID === mb.MemberID; });
    var mErrors = weekErrors.filter(function(e) { return e.MemberID === mb.MemberID; });

    var isQC = (mb.Role === 'Annotator + QC' || mb.Role === 'QC' || mb.Role === 'Team Lead');

    // -------------------------------------------------------------------------
    // 1. THỐNG KÊ ĐIỂM DANH (Phục vụ Ý Thức)
    // -------------------------------------------------------------------------
    var presentCount = 0;
    var lateCount = 0;
    var leaveCount = 0;
    var halfLeaveCount = 0;
    var absentCount = 0;
    var demeanorFailCount = 0;
    var attNotes = [];

    for (var a = 0; a < mAtt.length; a++) {
      var st = (mAtt[a].Status || '').trim();
      var dem = (mAtt[a].Demeanor || '').trim();
      if (st === 'Có mặt') presentCount++;
      else if (st === 'Đi muộn') lateCount++;
      else if (st === 'Nghỉ phép') leaveCount++;
      else if (st === 'Nghỉ nửa ngày') halfLeaveCount++;
      else if (st === 'Nghỉ không phép' || st === 'Vắng mặt') absentCount++;

      if (dem === 'Không đạt') demeanorFailCount++;
      if (mAtt[a].Note && mAtt[a].Note.trim() !== '') {
        attNotes.push(mAtt[a].Note.trim());
      }
    }
    if (lateCount > 0) attNotes.push('Đi muộn ' + lateCount + ' lần');

    // -------------------------------------------------------------------------
    // 2. THỐNG KÊ NHẬT KÝ SẢN LƯỢNG (Phục vụ Năng Suất, Chất Lượng, Sửa Lỗi)
    // -------------------------------------------------------------------------
    var validWorkDays = 0;
    var validOutputSum = 0;
    var totalOutput = 0;
    var totalTarget = 0;
    var totalHours = 0;
    var totalRework = 0;
    var doneDaysCount = 0;
    var accuracySum = 0;
    var accuracyCount = 0;

    for (var l = 0; l < mLogs.length; l++) {
      var logOut = parseFloat(mLogs[l].Output || 0);
      var logRwk = parseFloat(mLogs[l].ReworkCount || 0);
      var logHrs = parseFloat(mLogs[l].WorkHours || mLogs[l].Hours || 8);
      var logNote = (mLogs[l].Note || '').toLowerCase();
      var isDoneLog = mLogs[l].IsDoneJob === true || mLogs[l].IsDoneJob === 'Yes' || /done|hoàn thành/i.test(logNote);
      var logTgt = isDoneLog ? logOut : parseFloat(mLogs[l].TargetPerDay || mb.DailyTarget || 120);

      totalOutput += logOut;
      totalTarget += logTgt;
      totalHours += logHrs;
      totalRework += logRwk;

      if (isDoneLog) doneDaysCount++;

      // Chuẩn: Đo theo KPI từng ngày, tính trung bình các ngày có số liệu, bỏ qua ngày "Done job" (nếu out=0) và ngày nghỉ
      if (logOut > 0) {
        validWorkDays++;
        validOutputSum += logOut;
      }

      if (mLogs[l].Accuracy !== undefined && mLogs[l].Accuracy !== null && mLogs[l].Accuracy !== '') {
        accuracySum += parseFloat(mLogs[l].Accuracy);
        accuracyCount++;
      }
    }

    // Sản lượng trung bình/ngày (chỉ tính ngày có số liệu làm việc)
    var avgDailyOutput = validWorkDays > 0 ? Math.round(validOutputSum / validWorkDays) : 0;
    var avgAccuracy = accuracyCount > 0 ? (accuracySum / accuracyCount) : (totalOutput > 0 ? Math.max(0, (totalOutput - totalRework) / totalOutput * 100) : 100);
    var reworkRate = totalOutput > 0 ? parseFloat((totalRework / totalOutput * 100).toFixed(1)) : 0;
    var productivityRate = totalHours > 0 ? Math.round(totalOutput / totalHours) : 0;

    // -------------------------------------------------------------------------
    // 3. THỐNG KÊ LỖI QC
    // -------------------------------------------------------------------------
    var errorCount = mErrors.length;
    var criticalCount = 0;
    var errorTypesFound = [];
    for (var er = 0; er < mErrors.length; er++) {
      var desc = (mErrors[er].Description || '').toLowerCase();
      var sev = (mErrors[er].Severity || '').toLowerCase();
      if (sev.indexOf('critical') >= 0 || sev.indexOf('nghiêm trọng') >= 0) criticalCount++;

      if (desc.indexOf('bay') >= 0 && errorTypesFound.indexOf('Box bay') === -1) errorTypesFound.push('Box bay');
      if (desc.indexOf('chìm') >= 0 && errorTypesFound.indexOf('Box chìm') === -1) errorTypesFound.push('Box chìm');
      if (desc.indexOf('miss') >= 0 && errorTypesFound.indexOf('Missing box') === -1) errorTypesFound.push('Missing box');
      if ((desc.indexOf('kích thước') >= 0 || desc.indexOf('hở point') >= 0) && errorTypesFound.indexOf('Sai kích thước/hở point') === -1) errorTypesFound.push('Sai kích thước/hở point');
      if (desc.indexOf('nhảy id') >= 0 && errorTypesFound.indexOf('Nhảy ID') === -1) errorTypesFound.push('Nhảy ID');
      if ((desc.indexOf('hướng') >= 0 || desc.indexOf('nghiêng') >= 0) && errorTypesFound.indexOf('Sai hướng/nghiêng') === -1) errorTypesFound.push('Sai hướng/nghiêng');
      if (desc.indexOf('attribute') >= 0 && errorTypesFound.indexOf('Sai attribute') === -1) errorTypesFound.push('Sai attribute');
    }

    // =========================================================================
    // A. TIÊU CHÍ 1: NĂNG SUẤT (30%)
    // =========================================================================
    var autoNsScore = 80;
    var autoNsReason = '';
    var nsTh = activeThresholds.annotator;

    if (!isQC) {
      // Annotator: Đo theo sản lượng/ngày chuẩn 1.200 (TB các ngày có số liệu, bỏ qua Done job và nghỉ), và tiến độ job
      if (avgDailyOutput >= nsTh.output_l3) { // >= 2.000
        autoNsScore = Math.min(100, Math.round(92 + (avgDailyOutput - nsTh.output_l3) * 0.015));
        autoNsReason = 'Sản lượng vượt bậc (TB ' + avgDailyOutput.toLocaleString('vi-VN') + ' đối tượng/ngày), luôn hoàn thành sớm hoặc đúng hạn deadline.';
      } else if (avgDailyOutput >= nsTh.output_l2_high) { // >= 1.200
        autoNsScore = Math.round(80 + ((avgDailyOutput - nsTh.output_l2_high) / (nsTh.output_l3 - nsTh.output_l2_high)) * 10);
        autoNsReason = 'Đạt và vượt chuẩn quy định (TB ' + avgDailyOutput.toLocaleString('vi-VN') + ' đối tượng/ngày), tiến độ bàn giao ổn định.';
      } else if (avgDailyOutput >= nsTh.output_l2_low) { // 900 - 1.199
        autoNsScore = Math.round(70 + ((avgDailyOutput - nsTh.output_l2_low) / (nsTh.output_l2_high - nsTh.output_l2_low)) * 9);
        autoNsReason = 'Sản lượng đạt mức cơ bản (TB ' + avgDailyOutput.toLocaleString('vi-VN') + ' đối tượng/ngày, chuẩn 1.200), cần tăng tốc độ thao tác.';
      } else if (avgDailyOutput >= nsTh.output_l1) { // 600 - 899
        autoNsScore = Math.round(60 + ((avgDailyOutput - nsTh.output_l1) / (nsTh.output_l2_low - nsTh.output_l1)) * 9);
        autoNsReason = 'Sản lượng còn thấp (TB ' + avgDailyOutput.toLocaleString('vi-VN') + ' đối tượng/ngày), thao tác chậm, cần cải thiện tốc độ.';
      } else {
        autoNsScore = Math.max(30, Math.round((avgDailyOutput / (nsTh.output_l1 || 600)) * 58));
        autoNsReason = 'Sản lượng chưa đạt yêu cầu tối thiểu (TB ' + avgDailyOutput.toLocaleString('vi-VN') + ' đối tượng/ngày, chuẩn 1.200).';
      }

      if (doneDaysCount > 0 && autoNsScore >= 75) {
        autoNsReason += ' Có ' + doneDaysCount + ' ngày hoàn thành sớm (Done job).';
      }
    } else {
      // QC: Khối lượng kiểm tra và tiến độ QC không làm chậm team
      autoNsScore = mb.Role === 'Team Lead' ? 98 : 95;
      autoNsReason = 'Khối lượng kiểm tra đạt chuẩn QC, tốc độ kiểm duyệt nhanh và bảo đảm thông suốt cho team.';
    }

    autoNsScore = Math.max(30, Math.min(100, Math.round(autoNsScore)));

    var finalNsScore = autoNsScore;
    var finalNsReason = autoNsReason;
    var isNsCustom = false;
    if (savedCustom && (savedCustom.productivity || savedCustom.skill)) {
      var customNs = (savedCustom.productivity && savedCustom.productivity[mb.MemberID]) || (savedCustom.skill && savedCustom.skill[mb.MemberID]);
      if (customNs) {
        if (typeof customNs.score === 'number') finalNsScore = customNs.score;
        if (customNs.reason) finalNsReason = customNs.reason;
        isNsCustom = true;
      }
    }
    var finalNsClassObj = classifyEvaluationScore(finalNsScore);

    // =========================================================================
    // B. TIÊU CHÍ 2: CHẤT LƯỢNG (40%)
    // =========================================================================
    var autoClScore = 80;
    var autoClReason = '';

    if (!isQC) {
      // Annotator: Độ chính xác annotation (Accuracy %) và kiểm soát các lỗi: box bay, chìm, missing, hở point, nhảy ID, v.v.
      if (avgAccuracy >= nsTh.acc_l3 && criticalCount === 0 && errorCount <= 1) { // >= 98%
        autoClScore = Math.min(100, Math.round(92 + (avgAccuracy - nsTh.acc_l3) * 4));
        autoClReason = 'Chất lượng xuất sắc (Accuracy ' + avgAccuracy.toFixed(1) + '%, ' + (errorCount === 0 ? '0 lỗi' : errorCount + ' lỗi') + '), box ôm sát mượt mà, đúng chuẩn attribute.';
      } else if (avgAccuracy >= nsTh.acc_l2_high && criticalCount === 0) { // 95% - 97.9%
        autoClScore = Math.round(80 + ((avgAccuracy - nsTh.acc_l2_high) / (nsTh.acc_l3 - nsTh.acc_l2_high)) * 9);
        autoClReason = 'Chất lượng tốt (Accuracy ' + avgAccuracy.toFixed(1) + '%, ' + errorCount + ' lỗi minor), nắm vững guideline, không có lỗi lặp hệ thống.';
      } else if (avgAccuracy >= nsTh.acc_l2_low) { // 90% - 94.9%
        autoClScore = Math.round(70 + ((avgAccuracy - nsTh.acc_l2_low) / (nsTh.acc_l2_high - nsTh.acc_l2_low)) * 9);
        var errDetailStr = errorTypesFound.length > 0 ? ' (Còn gặp: ' + errorTypesFound.slice(0, 2).join(', ') + ')' : '';
        autoClReason = 'Đạt yêu cầu cơ bản (Accuracy ' + avgAccuracy.toFixed(1) + '%' + errDetailStr + '), cần kiểm tra kỹ kích thước và attribute.';
      } else if (avgAccuracy >= nsTh.acc_l1) { // 80% - 89.9%
        autoClScore = Math.round(60 + ((avgAccuracy - nsTh.acc_l1) / (nsTh.acc_l2_low - nsTh.acc_l1)) * 9);
        var errDetailStr2 = errorTypesFound.length > 0 ? ' (Lỗi: ' + errorTypesFound.join(', ') + ')' : '';
        autoClReason = 'Chất lượng cần cải thiện (Accuracy ' + avgAccuracy.toFixed(1) + '%' + errDetailStr2 + '), còn nhiều lỗi bo box chưa chuẩn.';
      } else {
        autoClScore = Math.max(30, Math.round((avgAccuracy / (nsTh.acc_l1 || 80)) * 58));
        autoClReason = 'Chưa đạt tiêu chuẩn chất lượng (Accuracy ' + avgAccuracy.toFixed(1) + '%' + (criticalCount > 0 ? ', có ' + criticalCount + ' lỗi nghiêm trọng' : '') + ').';
      }

      if (criticalCount > 0) {
        autoClScore = Math.max(30, autoClScore - (criticalCount * 8));
      }
    } else {
      // QC: Độ chính xác trong phát hiện và phân loại lỗi
      autoClScore = mb.Role === 'Team Lead' ? 98 : 95;
      autoClReason = 'Bắt lỗi chuẩn xác, phân loại rõ ràng Critical/Major/Minor, kết luận đúng lỗi cần sửa theo guideline.';
    }

    autoClScore = Math.max(30, Math.min(100, Math.round(autoClScore)));

    var finalClScore = autoClScore;
    var finalClReason = autoClReason;
    var isClCustom = false;
    if (savedCustom && (savedCustom.quality || savedCustom.output)) {
      var customCl = (savedCustom.quality && savedCustom.quality[mb.MemberID]) || (savedCustom.output && savedCustom.output[mb.MemberID]);
      if (customCl) {
        if (typeof customCl.score === 'number') finalClScore = customCl.score;
        if (customCl.reason) finalClReason = customCl.reason;
        isClCustom = true;
      }
    }
    var finalClClassObj = classifyEvaluationScore(finalClScore);

    // =========================================================================
    // C. TIÊU CHÍ 3: HIỆU QUẢ SỬA LỖI (15%)
    // =========================================================================
    var autoSlScore = 80;
    var autoSlReason = '';

    if (!isQC) {
      // Annotator: Tỉ lệ rework %, số lần sửa lại, khả năng tự khắc phục lỗi mà không cần chỉ đi chỉ lại
      if (reworkRate <= nsTh.rework_l3 && totalRework <= 1) { // <= 2%
        autoSlScore = 96;
        autoSlReason = 'Rework cực thấp (' + reworkRate + '%, ' + totalRework + ' lần), sửa 1 lần đạt ngay, tự khắc phục lỗi xuất sắc.';
      } else if (reworkRate <= nsTh.rework_l2_high && totalRework <= 3) { // 2.1% - 5%
        autoSlScore = 86;
        autoSlReason = 'Hiệu quả sửa lỗi tốt (Rework ' + reworkRate + '%, ' + totalRework + ' lần), tiếp thu phản hồi QC nhanh, không lặp lại lỗi cũ.';
      } else if (reworkRate <= nsTh.rework_l2_low && totalRework <= 6) { // 5.1% - 10%
        autoSlScore = 75;
        autoSlReason = 'Sửa lỗi đạt yêu cầu (Rework ' + reworkRate + '%, ' + totalRework + ' lần), đôi khi cần sửa lại lần thứ 2.';
      } else if (reworkRate <= nsTh.rework_l1) { // 10.1% - 18%
        autoSlScore = 65;
        autoSlReason = 'Tỉ lệ rework còn cao (' + reworkRate + '%, ' + totalRework + ' lần), phải nhắc lại lỗi nhiều lần.';
      } else {
        autoSlScore = 50;
        autoSlReason = 'Rework cao (' + reworkRate + '%, ' + totalRework + ' lần), sửa đi sửa lại nhiều lần, cần kèm cặp thêm.';
      }
    } else {
      // QC: Miss rate và hiệu quả nghiệm thu sau khi fix
      autoSlScore = mb.Role === 'Team Lead' ? 98 : 95;
      autoSlReason = 'Tỉ lệ bỏ sót lỗi (miss rate) cực thấp, nghiệm thu sau fix chuẩn xác, không để lọt lỗi sang khách hàng.';
    }

    autoSlScore = Math.max(30, Math.min(100, Math.round(autoSlScore)));

    var finalSlScore = autoSlScore;
    var finalSlReason = autoSlReason;
    var isSlCustom = false;
    if (savedCustom && savedCustom.rework) {
      var customSl = savedCustom.rework[mb.MemberID];
      if (customSl) {
        if (typeof customSl.score === 'number') finalSlScore = customSl.score;
        if (customSl.reason) finalSlReason = customSl.reason;
        isSlCustom = true;
      }
    }
    var finalSlClassObj = classifyEvaluationScore(finalSlScore);

    // =========================================================================
    // D. TIÊU CHÍ 4: Ý THỨC (15%)
    // =========================================================================
    var autoYtScore = 96;
    if (mb.Role === 'Team Lead') autoYtScore = 98;
    else if (mb.Role === 'Annotator + QC') autoYtScore = 96;

    if (absentCount > 0) autoYtScore -= (absentCount * 25);
    if (lateCount > 0) autoYtScore -= (lateCount * 5);
    if (demeanorFailCount > 0) autoYtScore -= (demeanorFailCount * 10);
    if (leaveCount > 0) autoYtScore -= (leaveCount * 3);
    if (halfLeaveCount > 0) autoYtScore -= (halfLeaveCount * 2);
    if (presentCount >= 5 && absentCount === 0 && lateCount === 0 && demeanorFailCount === 0) autoYtScore += 4;
    autoYtScore = Math.max(30, Math.min(100, Math.round(autoYtScore)));

    var autoYtReason = '';
    if (autoYtScore >= 90) {
      autoYtReason = 'Kỷ luật xuất sắc (100% đúng giờ), chủ động nhận việc, tự tìm lỗi, nhiệt tình hỗ trợ đồng đội.';
    } else if (autoYtScore >= 80) {
      autoYtReason = 'Đi làm đủ, đúng giờ, chủ động hỏi khi chưa chắc chắn để không làm sai, hợp tác nhóm tốt.';
    } else if (autoYtScore >= 70) {
      autoYtReason = 'Đảm bảo ngày công cơ bản, chấp hành quy trình' + (lateCount > 0 ? ' (Đi muộn ' + lateCount + ' lần)' : '') + '.';
    } else if (autoYtScore >= 60) {
      var rParts = [];
      if (lateCount > 0) rParts.push('muộn ' + lateCount + ' lần');
      if (leaveCount > 0) rParts.push('nghỉ phép ' + leaveCount + ' buổi');
      if (demeanorFailCount > 0) rParts.push('nhắc nhở tác phong ' + demeanorFailCount + ' lần');
      autoYtReason = 'Cần cải thiện ý thức kỷ luật' + (rParts.length > 0 ? ' (' + rParts.join(', ') + ')' : '') + ', cần chủ động hơn.';
    } else {
      autoYtReason = 'Ý thức chưa đạt' + (absentCount > 0 ? ' (Vắng mặt không phép ' + absentCount + ' ngày)' : '') + ', cần chấn chỉnh kỷ luật.';
    }

    if (isQC) {
      autoYtReason += ' Chấm điểm khách quan, phản hồi kịp thời cho annotator.';
    }

    var finalYtScore = autoYtScore;
    var finalYtReason = autoYtReason;
    var isYtCustom = false;
    if (savedCustom && savedCustom.attitude) {
      var customYt = savedCustom.attitude[mb.MemberID];
      if (customYt) {
        if (typeof customYt.score === 'number') finalYtScore = customYt.score;
        if (customYt.reason) finalYtReason = customYt.reason;
        isYtCustom = true;
      }
    }
    var finalYtClassObj = classifyEvaluationScore(finalYtScore);

    // =========================================================================
    // E. ĐIỂM TỔNG HỢP (OVERALL 100%)
    // Công thức: Tổng = NS×0.30 + CL×0.40 + SL×0.15 + YT×0.15 (làm tròn số nguyên)
    // =========================================================================
    var autoOverallScore = Math.round(finalNsScore * 0.30 + finalClScore * 0.40 + finalSlScore * 0.15 + finalYtScore * 0.15);
    var finalOverallScore = autoOverallScore;
    var isOverallCustom = false;
    var finalOverallReason = '';

    if (savedCustom && savedCustom.overall && savedCustom.overall[mb.MemberID]) {
      var customOv = savedCustom.overall[mb.MemberID];
      if (typeof customOv.score === 'number') finalOverallScore = customOv.score;
      if (customOv.reason) finalOverallReason = customOv.reason;
      isOverallCustom = true;
    }

    var overallClassObj = classifyEvaluationScore(finalOverallScore);
    if (!finalOverallReason) {
      finalOverallReason = 'NS: ' + finalNsScore + ' (' + finalNsClassObj.level + ') · CL: ' + finalClScore + ' (' + finalClClassObj.level + ') · SL: ' + finalSlScore + ' (' + finalSlClassObj.level + ') · YT: ' + finalYtScore + ' (' + finalYtClassObj.level + ').';
    }

    // Thống kê tổng
    totalNsSum += finalNsScore;
    totalClSum += finalClScore;
    totalSlSum += finalSlScore;
    totalYtSum += finalYtScore;
    totalOverallSum += finalOverallScore;

    if (finalNsScore >= 70) nsGoodCount++;
    if (finalClScore >= 70) clGoodCount++;
    if (finalSlScore >= 70) slGoodCount++;
    if (finalYtScore >= 70) ytGoodCount++;
    if (finalOverallScore >= 70) overallGoodCount++;

    var memberBase = {
      memberId: mb.MemberID,
      memberName: mb.FullName,
      role: mb.Role,
      isQC: isQC,
      initials: getMemberInitials(mb.FullName)
    };

    // 1. Năng suất
    nsList.push(Object.assign({}, memberBase, {
      score: finalNsScore,
      classification: finalNsClassObj.level,
      subLevel: finalNsClassObj.subLevel,
      bracket: finalNsClassObj.bracket,
      badgeClass: finalNsClassObj.badgeClass,
      fillClass: finalNsClassObj.fillClass,
      borderClass: finalNsClassObj.borderClass,
      color: finalNsClassObj.color,
      reason: finalNsReason,
      isCustom: isNsCustom,
      stats: {
        avgDailyOutput: avgDailyOutput,
        totalOutput: totalOutput,
        totalHours: totalHours,
        validWorkDays: validWorkDays,
        doneDaysCount: doneDaysCount,
        productivityRate: productivityRate
      }
    }));

    // 2. Chất lượng
    clList.push(Object.assign({}, memberBase, {
      score: finalClScore,
      classification: finalClClassObj.level,
      subLevel: finalClClassObj.subLevel,
      bracket: finalClClassObj.bracket,
      badgeClass: finalClClassObj.badgeClass,
      fillClass: finalClClassObj.fillClass,
      borderClass: finalClClassObj.borderClass,
      color: finalClClassObj.color,
      reason: finalClReason,
      isCustom: isClCustom,
      stats: {
        accuracy: avgAccuracy.toFixed(1),
        errorCount: errorCount,
        criticalCount: criticalCount,
        errorTypes: errorTypesFound
      }
    }));

    // 3. Hiệu quả sửa lỗi
    slList.push(Object.assign({}, memberBase, {
      score: finalSlScore,
      classification: finalSlClassObj.level,
      subLevel: finalSlClassObj.subLevel,
      bracket: finalSlClassObj.bracket,
      badgeClass: finalSlClassObj.badgeClass,
      fillClass: finalSlClassObj.fillClass,
      borderClass: finalSlClassObj.borderClass,
      color: finalSlClassObj.color,
      reason: finalSlReason,
      isCustom: isSlCustom,
      stats: {
        reworkRate: reworkRate,
        totalRework: totalRework
      }
    }));

    // 4. Ý thức
    ytList.push(Object.assign({}, memberBase, {
      score: finalYtScore,
      classification: finalYtClassObj.level,
      subLevel: finalYtClassObj.subLevel,
      bracket: finalYtClassObj.bracket,
      badgeClass: finalYtClassObj.badgeClass,
      fillClass: finalYtClassObj.fillClass,
      borderClass: finalYtClassObj.borderClass,
      color: finalYtClassObj.color,
      reason: finalYtReason,
      isCustom: isYtCustom,
      stats: {
        presentCount: presentCount,
        lateCount: lateCount,
        leaveCount: leaveCount,
        absentCount: absentCount,
        demeanorFailCount: demeanorFailCount
      }
    }));

    // 5. Tổng hợp
    overallList.push(Object.assign({}, memberBase, {
      score: finalOverallScore,
      classification: overallClassObj.level,
      subLevel: overallClassObj.subLevel,
      bracket: overallClassObj.bracket,
      badgeClass: overallClassObj.badgeClass,
      fillClass: overallClassObj.fillClass,
      borderClass: overallClassObj.borderClass,
      color: overallClassObj.color,
      reason: finalOverallReason,
      isCustom: isOverallCustom,
      nsScore: finalNsScore,
      nsClass: finalNsClassObj.level,
      clScore: finalClScore,
      clClass: finalClClassObj.level,
      slScore: finalSlScore,
      slClass: finalSlClassObj.level,
      ytScore: finalYtScore,
      ytClass: finalYtClassObj.level,
      stats: {
        avgDailyOutput: avgDailyOutput,
        accuracy: avgAccuracy.toFixed(1),
        reworkRate: reworkRate,
        presentDays: presentCount
      }
    }));
  }

  // Sắp xếp giảm dần và gán thứ hạng
  function sortAndRank(list) {
    list.sort(function(a, b) { return b.score - a.score; });
    for (var i = 0; i < list.length; i++) {
      list[i].rank = i + 1;
      list[i].rankStr = (i + 1 < 10 ? '0' : '') + (i + 1);
    }
  }

  sortAndRank(nsList);
  sortAndRank(clList);
  sortAndRank(slList);
  sortAndRank(ytList);
  sortAndRank(overallList);

  var totalCount = members.length || 1;
  var user = getCurrentUser();

  var avgNsStr = (totalNsSum / totalCount).toFixed(1).replace('.', ',');
  var avgClStr = (totalClSum / totalCount).toFixed(1).replace('.', ',');
  var avgSlStr = (totalSlSum / totalCount).toFixed(1).replace('.', ',');
  var avgYtStr = (totalYtSum / totalCount).toFixed(1).replace('.', ',');
  var avgOverallStr = (totalOverallSum / totalCount).toFixed(1).replace('.', ',');

  return {
    success: true,
    weekFrom: fromStr,
    weekTo: toStr,
    weekLabel: 'Tuần ' + formatDateVietnamese(fromStr) + ' - ' + formatDateVietnamese(toStr),
    displayRange: formatDateVietnamese(fromStr) + ' - ' + formatDateVietnamese(toStr),
    periodKey: comprehensivePeriodKey,
    legacyPeriodKey: periodKey,
    isSaved: !!savedCustom,
    teamLead: settings.TeamLeadName || user.name || 'Team Lead',
    mentor: settings.MentorName || 'Mentor',
    teamName: settings.TeamName || 'VINFAST · TEAM T1 3D LIDAR',

    // Cấu hình tham chiếu & Từ điển kỹ năng
    thresholds: activeThresholds,
    referenceRubric: getDefaultEvaluationRubric(),
    competencyMatrix: getDefaultCompetencyMatrix(),

    // 4 Tiêu chí đánh giá chuyên sâu (theo form mới)
    productivity: {
      key: 'productivity',
      title: 'Năng Suất (30%) · Sản lượng chuẩn 1.200/ngày & Tiến độ job',
      shortTitle: 'Năng Suất (30%)',
      weightText: '30%',
      weightNum: 0.30,
      avgTeamScore: avgNsStr,
      completedOnTimeRatio: nsGoodCount + '/' + totalCount,
      desc: 'Căn cứ: Sản lượng đo theo KPI từng ngày (chuẩn 1.200/ngày, tính TB các ngày có số liệu, bỏ qua ngày "Done job" và nghỉ), tiến độ hoàn thành job đúng hoặc sớm hơn deadline.',
      members: nsList
    },
    quality: {
      key: 'quality',
      title: 'Chất Lượng (40%) · Độ chính xác annotation/QC & Kiểm soát lỗi',
      shortTitle: 'Chất Lượng (40%)',
      weightText: '40%',
      weightNum: 0.40,
      avgTeamScore: avgClStr,
      completedOnTimeRatio: clGoodCount + '/' + totalCount,
      desc: 'Căn cứ: Độ chính xác annotation (Accuracy %), kiểm soát lỗi (box bay, box chìm, missing box, sai kích thước/hở point, nhảy ID, nghiêng, sai hướng, sai attribute); với QC là độ chính xác phát hiện và phân loại lỗi.',
      members: clList
    },
    rework: {
      key: 'rework',
      title: 'Hiệu Quả Sửa Lỗi (15%) · Tỉ lệ Rework, số lần sửa & Tự khắc phục',
      shortTitle: 'Sửa Lỗi (15%)',
      weightText: '15%',
      weightNum: 0.15,
      avgTeamScore: avgSlStr,
      completedOnTimeRatio: slGoodCount + '/' + totalCount,
      desc: 'Căn cứ: Tỉ lệ bị trả về (rework %), số lần sửa lại, khả năng tự khắc phục lỗi mà không cần chỉ đi chỉ lại; với QC là tỉ lệ bỏ sót lỗi (miss rate) và hiệu quả nghiệm thu sau khi fix.',
      members: slList
    },
    attitude: {
      key: 'attitude',
      title: 'Ý Thức (15%) · Kỷ luật, Trách nhiệm, Hợp tác & Khách quan',
      shortTitle: 'Ý Thức (15%)',
      weightText: '15%',
      weightNum: 0.15,
      avgTeamScore: avgYtStr,
      completedOnTimeRatio: ytGoodCount + '/' + totalCount,
      desc: 'Căn cứ: Kỷ luật đi làm đủ, đúng giờ (chuyên cần, không nghỉ vô phép, không đi muộn), Trách nhiệm (chủ động tìm lỗi), Hợp tác (hỗ trợ đồng đội, hỏi khi chưa chắc); với QC là tính khách quan, tuân thủ và phản hồi kịp thời.',
      members: ytList
    },
    overall: {
      key: 'overall',
      title: 'Tổng Hợp Đánh Giá Năng Lực Thành Viên (100%)',
      shortTitle: 'Tổng Hợp (100%)',
      weightText: '100%',
      avgTeamScore: avgOverallStr,
      completedOnTimeRatio: overallGoodCount + '/' + totalCount,
      desc: 'Công thức: Tổng = Năng suất×30% + Chất lượng×40% + Sửa lỗi×15% + Ý thức×15% (làm tròn số nguyên). Xếp loại: L3 (≥ 90), L2 (70 - 89: gồm L2 cao 80-89 & L2 thấp 70-79), L1 (< 70: gồm Cần cải thiện 60-69 & Chưa đạt < 60).',
      members: overallList
    },

    // Tương thích ngược với các trường cũ
    skill: {
      key: 'skill',
      title: 'Năng Suất & Kỹ Năng (30%)',
      shortTitle: 'Năng Suất (30%)',
      avgTeamScore: avgNsStr,
      completedOnTimeRatio: nsGoodCount + '/' + totalCount,
      members: nsList
    },
    output: {
      key: 'output',
      title: 'Chất Lượng Kết Quả (40%)',
      shortTitle: 'Chất Lượng (40%)',
      avgTeamScore: avgClStr,
      completedOnTimeRatio: clGoodCount + '/' + totalCount,
      members: clList
    },
    avgTeamScore: avgOverallStr,
    completedOnTimeRatio: overallGoodCount + '/' + totalCount,
    members: overallList
  };
}

/**
 * Lưu đánh giá Năng lực (4 Tiêu chí: productivity, quality, rework, attitude, overall)
 * @param {string} periodKey (ví dụ 'EVALUATION_WEEK_2026-10-19')
 * @param {Object} evalPayload Object chứa { productivity: {...}, quality: {...}, rework: {...}, attitude: {...}, overall: {...} }
 */
function saveAttitudeEvaluation(periodKey, evalPayload) {
  checkQaOrAdmin();
  if (!periodKey) return { success: false, message: 'Thiếu mã tuần để lưu!' };

  var val = JSON.stringify(evalPayload || {});
  var obj = {};
  obj[periodKey] = val;

  // Đồng bộ cả 2 khóa để tương thích ngược 100%
  if (periodKey.indexOf('EVALUATION_WEEK_') === 0) {
    var legacyKey = periodKey.replace('EVALUATION_WEEK_', 'ATTITUDE_WEEK_');
    obj[legacyKey] = val;
  } else if (periodKey.indexOf('ATTITUDE_WEEK_') === 0) {
    var newKey = periodKey.replace('ATTITUDE_WEEK_', 'EVALUATION_WEEK_');
    obj[newKey] = val;
  }

  saveSettings(obj);

  return {
    success: true,
    message: 'Đã lưu đánh giá Năng Lực 4 tiêu chí (NS 30% · CL 40% · SL 15% · YT 15%) thành công!'
  };
}

/**
 * Khôi phục lại đánh giá tự động từ Điểm Danh & KPI & Nhật ký lỗi
 * @param {string} periodKey
 */
function resetAttitudeEvaluation(periodKey) {
  checkQaOrAdmin();
  if (!periodKey) return { success: false, message: 'Thiếu mã tuần để khôi phục!' };

  var obj = {};
  obj[periodKey] = '';
  if (periodKey.indexOf('EVALUATION_WEEK_') === 0) {
    obj[periodKey.replace('EVALUATION_WEEK_', 'ATTITUDE_WEEK_')] = '';
  } else if (periodKey.indexOf('ATTITUDE_WEEK_') === 0) {
    obj[periodKey.replace('ATTITUDE_WEEK_', 'EVALUATION_WEEK_')] = '';
  }

  saveSettings(obj);

  return {
    success: true,
    message: 'Đã khôi phục đánh giá tự động từ Điểm Danh & KPI & Lỗi!'
  };
}

// ============================================================================
// 12. BÁO CÁO ĐÁNH GIÁ TTS THEO 3 ĐẦU ĐIỂM (ATTITUDE 20% · SKILL 50% · OUTPUT 30%)
// Chuẩn theo bảng THANG ĐÁNH GIÁ THAM CHIẾU VinFast (thang 1-100)
// ============================================================================

/**
 * Phân loại điểm số TTS theo 5 mức chuẩn trên bảng VinFast (1-100)
 * - 90 - 100: L3
 * - 80 - 89: L2
 * - 70 - 79: L2
 * - 50 - 69: L1
 * - Dưới 50: < L1
 */
function classifyTtsScore(score) {
  var s = Math.round(Number(score) || 0);
  if (s >= 90) {
    return { level: 'L3', bracket: '90 - 100', badgeClass: 'badge-l3', fillClass: 'fill-l3', borderClass: 'card-border-l3', color: '#10b981' };
  } else if (s >= 80) {
    return { level: 'L2', bracket: '80 - 89', badgeClass: 'badge-l2', fillClass: 'fill-l2', borderClass: 'card-border-l2', color: '#2563eb' };
  } else if (s >= 70) {
    return { level: 'L2', bracket: '70 - 79', badgeClass: 'badge-l2-low', fillClass: 'fill-l2-low', borderClass: 'card-border-l2-low', color: '#0284c7' };
  } else if (s >= 50) {
    return { level: 'L1', bracket: '50 - 69', badgeClass: 'badge-l1', fillClass: 'fill-l1', borderClass: 'card-border-l1', color: '#ea580c' };
  } else {
    return { level: '< L1', bracket: 'Dưới 50', badgeClass: 'badge-below', fillClass: 'fill-below', borderClass: 'card-border-below', color: '#dc2626' };
  }
}

/**
 * Lấy dữ liệu Báo cáo Đánh giá TTS theo 3 đầu điểm:
 * - Attitude (20%): Thái độ, tinh thần chủ động, khả năng thích ứng
 * - Skill (50%): Năng lực chuyên môn và thực hiện công việc
 * - Output (30%): Chất lượng kết quả công việc và độ tin cậy
 * Lưu riêng theo key TTS_EVAL_WEEK_<fromStr> để không ảnh hưởng tab 4 tiêu chí.
 */
function getTtsEvaluationReport(weekFromDate) {
  var weekRange = weekFromDate ? getWeekRangeFromDate(parseDateIso(weekFromDate)) : getCurrentWeekRange();
  var fromStr = weekRange.fromStr;
  var toStr = weekRange.toStr;
  var periodKey = 'TTS_EVAL_WEEK_' + fromStr;

  var members = getMembers(true);
  var attRows = getSheetDataAsObjects(SHEETS.ATTENDANCE);
  var dailyLogs = getSheetDataAsObjects(SHEETS.DAILY_LOGS);
  var errorRows = getSheetDataAsObjects(SHEETS.ERROR_LOGS);
  var settings = getSettings();

  var weekAtt = attRows.filter(function(r) { return r.Date >= fromStr && r.Date <= toStr; });
  var weekLogs = dailyLogs.filter(function(l) { return l.Date >= fromStr && l.Date <= toStr; });
  var weekErrors = errorRows.filter(function(e) { return e.Date >= fromStr && e.Date <= toStr; });

  var savedCustom = null;
  if (settings[periodKey]) {
    try {
      savedCustom = JSON.parse(settings[periodKey]);
    } catch (e) {
      savedCustom = null;
    }
  }

  var attList = [];
  var skillList = [];
  var outputList = [];
  var overallList = [];

  var totalAttSum = 0, totalSkillSum = 0, totalOutputSum = 0, totalOverallSum = 0;
  var attGoodCount = 0, skillGoodCount = 0, outputGoodCount = 0, overallGoodCount = 0;

  for (var m = 0; m < members.length; m++) {
    var mb = members[m];
    var mAtt = weekAtt.filter(function(r) { return r.MemberID === mb.MemberID; });
    var mLogs = weekLogs.filter(function(l) { return l.MemberID === mb.MemberID; });
    var mErrors = weekErrors.filter(function(e) { return e.MemberID === mb.MemberID; });

    // 1. Chuyên cần & tác phong -> Attitude (20%)
    var presentCount = 0, lateCount = 0, leaveCount = 0, halfLeaveCount = 0, absentCount = 0, demeanorFailCount = 0;
    for (var a = 0; a < mAtt.length; a++) {
      var st = (mAtt[a].Status || '').trim();
      var dem = (mAtt[a].Demeanor || '').trim();
      if (st === 'Có mặt') presentCount++;
      else if (st === 'Đi muộn') lateCount++;
      else if (st === 'Nghỉ phép') leaveCount++;
      else if (st === 'Nghỉ nửa ngày') halfLeaveCount++;
      else if (st === 'Nghỉ không phép' || st === 'Vắng mặt') absentCount++;
      if (dem === 'Không đạt') demeanorFailCount++;
    }

    // 2. Nhật ký sản lượng (bỏ qua phạt target cho ngày Done job) -> Skill (50%)
    var totalOutput = 0, totalTarget = 0, totalHours = 0, accuracySum = 0, accuracyCount = 0;
    for (var l = 0; l < mLogs.length; l++) {
      var logOut = parseFloat(mLogs[l].Output || 0);
      var logNote = (mLogs[l].Note || '').toLowerCase();
      var isDoneLog = mLogs[l].IsDoneJob === true || mLogs[l].IsDoneJob === 'Yes' || /done|hoàn thành/i.test(logNote);
      var logTgt = isDoneLog ? logOut : parseFloat(mLogs[l].TargetPerDay || mb.DailyTarget || 120);

      totalOutput += logOut;
      totalTarget += logTgt;
      totalHours += parseFloat(mLogs[l].WorkHours || mLogs[l].Hours || 8);
      if (mLogs[l].Accuracy !== undefined && mLogs[l].Accuracy !== null && mLogs[l].Accuracy !== '') {
        accuracySum += parseFloat(mLogs[l].Accuracy);
        accuracyCount++;
      }
    }
    var targetRatio = totalTarget > 0 ? (totalOutput / totalTarget * 100) : 100;
    var productivity = totalHours > 0 ? Math.round(totalOutput / totalHours) : 0;
    var avgAccuracy = accuracyCount > 0 ? (accuracySum / accuracyCount) : 100;

    // 3. Nhật ký lỗi -> Output (30%)
    var errorCount = mErrors.length;
    var criticalCount = 0;
    for (var er = 0; er < mErrors.length; er++) {
      var sev = (mErrors[er].Severity || '').toLowerCase();
      if (sev.indexOf('critical') >= 0 || sev.indexOf('nghiêm trọng') >= 0) criticalCount++;
    }

    // --- A. Attitude (20%) ---
    var autoAttScore = 92;
    if (mb.Role === 'Team Lead') autoAttScore = 96;
    else if (mb.Role === 'Annotator + QC') autoAttScore = 94;
    if (absentCount > 0) autoAttScore -= (absentCount * 20);
    if (lateCount > 0) autoAttScore -= (lateCount * 5);
    if (demeanorFailCount > 0) autoAttScore -= (demeanorFailCount * 12);
    if (leaveCount > 0) autoAttScore -= (leaveCount * 3);
    if (halfLeaveCount > 0) autoAttScore -= (halfLeaveCount * 2);
    if (presentCount >= 5 && absentCount === 0 && lateCount === 0 && demeanorFailCount === 0) autoAttScore += 4;
    autoAttScore = Math.max(30, Math.min(100, Math.round(autoAttScore)));

    var autoAttReason = '';
    if (autoAttScore >= 90) autoAttReason = 'Chủ động tự xác định vấn đề, đề xuất giải pháp và hỗ trợ, dẫn dắt người khác.';
    else if (autoAttScore >= 80) autoAttReason = 'Chủ động cao, tự học nhanh, đề xuất cải tiến trong phạm vi công việc.';
    else if (autoAttScore >= 70) autoAttReason = 'Chủ động nhận việc, tự tìm hiểu, thích ứng tốt với quy trình.';
    else if (autoAttScore >= 50) autoAttReason = 'Thực hiện khi được yêu cầu, đặt câu hỏi cơ bản, cần được nhắc nhở' + (lateCount > 0 ? ' (đi muộn ' + lateCount + ' lần)' : '') + '.';
    else autoAttReason = 'Thụ động, chờ giao việc, không thích ứng với quy trình' + (absentCount > 0 ? ' (vắng không phép ' + absentCount + ' ngày)' : '') + '.';

    var finalAttScore = autoAttScore, finalAttReason = autoAttReason, isAttCustom = false;
    if (savedCustom && savedCustom.attitude && savedCustom.attitude[mb.MemberID]) {
      var ca = savedCustom.attitude[mb.MemberID];
      if (typeof ca.score === 'number') finalAttScore = ca.score;
      if (ca.reason) finalAttReason = ca.reason;
      isAttCustom = true;
    }
    var attCls = classifyTtsScore(finalAttScore);

    // --- B. Skill (50%) ---
    var autoSkillScore = 80;
    if (targetRatio >= 115) autoSkillScore = Math.min(100, Math.round(90 + (targetRatio - 115) * 0.4));
    else if (targetRatio >= 100) autoSkillScore = Math.round(80 + (targetRatio - 100) * 0.6);
    else if (targetRatio >= 85) autoSkillScore = Math.round(70 + (targetRatio - 85) * 0.6);
    else if (targetRatio >= 65) autoSkillScore = Math.round(50 + (targetRatio - 65) * 0.95);
    else autoSkillScore = Math.max(30, Math.round(targetRatio * 0.7));
    autoSkillScore = Math.max(30, Math.min(100, Math.round(autoSkillScore)));

    var autoSkillReason = '';
    if (autoSkillScore >= 90) autoSkillReason = 'Output vượt kỳ vọng, tối ưu và đáng tin cậy, có thể mentor người khác (' + Math.round(targetRatio) + '% target).';
    else if (autoSkillScore >= 80) autoSkillReason = 'Output chất lượng cao, chủ động xử lý vấn đề phát sinh, ít phụ thuộc hỗ trợ (' + Math.round(targetRatio) + '% target).';
    else if (autoSkillScore >= 70) autoSkillReason = 'Output đạt yêu cầu, ít cần sửa, biết tự khắc phục đa số lỗi (' + Math.round(targetRatio) + '% target).';
    else if (autoSkillScore >= 50) autoSkillReason = 'Output đạt cơ bản nhưng cần review nhiều lần (' + Math.round(targetRatio) + '% target).';
    else autoSkillReason = 'Output không đạt, cần hướng dẫn chi tiết từng bước (' + Math.round(targetRatio) + '% target).';

    var finalSkillScore = autoSkillScore, finalSkillReason = autoSkillReason, isSkillCustom = false;
    if (savedCustom && savedCustom.skill && savedCustom.skill[mb.MemberID]) {
      var cs = savedCustom.skill[mb.MemberID];
      if (typeof cs.score === 'number') finalSkillScore = cs.score;
      if (cs.reason) finalSkillReason = cs.reason;
      isSkillCustom = true;
    }
    var skillCls = classifyTtsScore(finalSkillScore);

    // --- C. Output (30%) ---
    var autoOutputScore = 80;
    if (avgAccuracy >= 98 && errorCount <= 1 && criticalCount === 0) autoOutputScore = Math.min(100, Math.round(92 + (avgAccuracy - 98) * 4));
    else if (avgAccuracy >= 95 && errorCount <= 3 && criticalCount === 0) autoOutputScore = Math.round(80 + (avgAccuracy - 95) * 3);
    else if (avgAccuracy >= 90 && errorCount <= 6) autoOutputScore = Math.round(70 + (avgAccuracy - 90) * 1.8);
    else if (avgAccuracy >= 75) autoOutputScore = Math.round(50 + (avgAccuracy - 75) * 1.25);
    else autoOutputScore = Math.max(30, Math.round(avgAccuracy * 0.55));
    if (criticalCount > 0) autoOutputScore = Math.min(65, autoOutputScore - (criticalCount * 15));
    autoOutputScore = Math.max(30, Math.min(100, Math.round(autoOutputScore)));

    var autoOutputReason = '';
    if (autoOutputScore >= 90) autoOutputReason = 'Chuẩn chuyên nghiệp, có thể bàn giao dùng ngay, rất đáng tin cậy (Accuracy ' + avgAccuracy.toFixed(1) + '%, ' + errorCount + ' lỗi).';
    else if (autoOutputScore >= 80) autoOutputReason = 'Chất lượng ổn định cao, chủ động kiểm thử, ít lỗi khi bàn giao (Accuracy ' + avgAccuracy.toFixed(1) + '%, ' + errorCount + ' lỗi).';
    else if (autoOutputScore >= 70) autoOutputReason = 'Ổn định, đúng hạn, tự review trước khi bàn giao (Accuracy ' + avgAccuracy.toFixed(1) + '%).';
    else if (autoOutputScore >= 50) autoOutputReason = 'Đạt cơ bản nhưng thiếu chi tiết, cần nhắc nhở về tiến độ (Accuracy ' + avgAccuracy.toFixed(1) + '%, ' + errorCount + ' lỗi).';
    else autoOutputReason = 'Lỗi nhiều, không tự review, trễ deadline (Accuracy ' + avgAccuracy.toFixed(1) + '%' + (criticalCount > 0 ? ', có lỗi nghiêm trọng' : '') + ').';

    var finalOutputScore = autoOutputScore, finalOutputReason = autoOutputReason, isOutputCustom = false;
    if (savedCustom && savedCustom.output && savedCustom.output[mb.MemberID]) {
      var co = savedCustom.output[mb.MemberID];
      if (typeof co.score === 'number') finalOutputScore = co.score;
      if (co.reason) finalOutputReason = co.reason;
      isOutputCustom = true;
    }
    var outputCls = classifyTtsScore(finalOutputScore);

    // --- D. Overall (100%) = Attitude*20% + Skill*50% + Output*30% ---
    var overallScore = Math.round(finalAttScore * 0.20 + finalSkillScore * 0.50 + finalOutputScore * 0.30);
    var ovReason = 'Attitude: ' + finalAttScore + ' (' + attCls.level + ') · Skill: ' + finalSkillScore + ' (' + skillCls.level + ') · Output: ' + finalOutputScore + ' (' + outputCls.level + ').';
    var ovCustom = false;
    if (savedCustom && savedCustom.overall && savedCustom.overall[mb.MemberID]) {
      var cov = savedCustom.overall[mb.MemberID];
      if (cov.reason) ovReason = cov.reason;
      ovCustom = true;
    }
    var ovCls = classifyTtsScore(overallScore);

    totalAttSum += finalAttScore;
    totalSkillSum += finalSkillScore;
    totalOutputSum += finalOutputScore;
    totalOverallSum += overallScore;
    if (finalAttScore >= 70) attGoodCount++;
    if (finalSkillScore >= 70) skillGoodCount++;
    if (finalOutputScore >= 70) outputGoodCount++;
    if (overallScore >= 70) overallGoodCount++;

    var base = { memberId: mb.MemberID, memberName: mb.FullName, role: mb.Role, initials: getMemberInitials(mb.FullName) };

    attList.push(Object.assign({}, base, {
      score: finalAttScore, classification: attCls.level, bracket: attCls.bracket,
      badgeClass: attCls.badgeClass, fillClass: attCls.fillClass, borderClass: attCls.borderClass, color: attCls.color,
      reason: finalAttReason, isCustom: isAttCustom,
      stats: { presentCount: presentCount, lateCount: lateCount, leaveCount: leaveCount, absentCount: absentCount, demeanorFailCount: demeanorFailCount }
    }));

    skillList.push(Object.assign({}, base, {
      score: finalSkillScore, classification: skillCls.level, bracket: skillCls.bracket,
      badgeClass: skillCls.badgeClass, fillClass: skillCls.fillClass, borderClass: skillCls.borderClass, color: skillCls.color,
      reason: finalSkillReason, isCustom: isSkillCustom,
      stats: { output: totalOutput, target: totalTarget, targetRatio: Math.round(targetRatio), productivity: productivity }
    }));

    outputList.push(Object.assign({}, base, {
      score: finalOutputScore, classification: outputCls.level, bracket: outputCls.bracket,
      badgeClass: outputCls.badgeClass, fillClass: outputCls.fillClass, borderClass: outputCls.borderClass, color: outputCls.color,
      reason: finalOutputReason, isCustom: isOutputCustom,
      stats: { accuracy: avgAccuracy.toFixed(1), errorCount: errorCount, criticalCount: criticalCount }
    }));

    overallList.push(Object.assign({}, base, {
      score: overallScore, classification: ovCls.level, bracket: ovCls.bracket,
      badgeClass: ovCls.badgeClass, fillClass: ovCls.fillClass, borderClass: ovCls.borderClass, color: ovCls.color,
      reason: ovReason, isCustom: ovCustom,
      attScore: finalAttScore, attClass: attCls.level,
      skillScore: finalSkillScore, skillClass: skillCls.level,
      outputScore: finalOutputScore, outputClass: outputCls.level
    }));
  }

  function rankList(list) {
    list.sort(function(a, b) { return b.score - a.score; });
    for (var i = 0; i < list.length; i++) {
      list[i].rank = i + 1;
      list[i].rankStr = (i + 1 < 10 ? '0' : '') + (i + 1);
    }
  }
  rankList(attList);
  rankList(skillList);
  rankList(outputList);
  rankList(overallList);

  var totalCount = members.length || 1;
  var user = getCurrentUser();

  return {
    success: true,
    weekFrom: fromStr,
    weekTo: toStr,
    displayRange: formatDateVietnamese(fromStr) + ' - ' + formatDateVietnamese(toStr),
    periodKey: periodKey,
    isSaved: !!savedCustom,
    teamLead: settings.TeamLeadName || user.name || 'Team Lead',
    mentor: settings.MentorName || 'Mentor',
    teamName: settings.TeamName || 'VINFAST · TEAM T1 3D LIDAR',
    attitude: {
      key: 'attitude',
      title: 'Attitude - Thái độ, tinh thần chủ động, khả năng thích ứng (20%)',
      avgTeamScore: (totalAttSum / totalCount).toFixed(1).replace('.', ','),
      goodRatio: attGoodCount + '/' + totalCount,
      desc: 'Căn cứ: Thái độ làm việc, tinh thần chủ động, khả năng thích ứng với quy trình và chuyên cần.',
      members: attList
    },
    skill: {
      key: 'skill',
      title: 'Skill - Năng lực chuyên môn và thực hiện công việc (50%)',
      avgTeamScore: (totalSkillSum / totalCount).toFixed(1).replace('.', ','),
      goodRatio: skillGoodCount + '/' + totalCount,
      desc: 'Căn cứ: Năng lực chuyên môn, % hoàn thành Target tuần và khả năng tự xử lý vấn đề phát sinh.',
      members: skillList
    },
    output: {
      key: 'output',
      title: 'Output - Chất lượng kết quả công việc và độ tin cậy (30%)',
      avgTeamScore: (totalOutputSum / totalCount).toFixed(1).replace('.', ','),
      goodRatio: outputGoodCount + '/' + totalCount,
      desc: 'Căn cứ: Chất lượng bàn giao, độ chính xác Accuracy (%), tự review và đúng hạn deadline.',
      members: outputList
    },
    overall: {
      key: 'overall',
      title: 'Tổng Hợp Báo Cáo Đánh Giá TTS (Attitude 20% · Skill 50% · Output 30%)',
      avgTeamScore: (totalOverallSum / totalCount).toFixed(1).replace('.', ','),
      goodRatio: overallGoodCount + '/' + totalCount,
      desc: 'Công thức: Điểm Tổng = (Attitude × 20%) + (Skill × 50%) + (Output × 30%).',
      members: overallList
    }
  };
}

/**
 * Lưu đánh giá TTS 3 đầu điểm (tách riêng key TTS_EVAL_WEEK_)
 */
function saveTtsEvaluationReport(periodKey, evalPayload) {
  checkQaOrAdmin();
  if (!periodKey) return { success: false, message: 'Thiếu mã tuần để lưu!' };
  var obj = {};
  obj[periodKey] = JSON.stringify(evalPayload || {});
  saveSettings(obj);
  return { success: true, message: 'Đã lưu báo cáo đánh giá TTS (Attitude · Skill · Output) thành công!' };
}

/**
 * Khôi phục đánh giá TTS 3 đầu điểm về tính tự động
 */
function resetTtsEvaluationReport(periodKey) {
  checkQaOrAdmin();
  if (!periodKey) return { success: false, message: 'Thiếu mã tuần để khôi phục!' };
  var obj = {};
  obj[periodKey] = '';
  saveSettings(obj);
  return { success: true, message: 'Đã khôi phục báo cáo đánh giá TTS tự động!' };
}
