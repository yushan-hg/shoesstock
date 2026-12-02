// =====================================================================
// API cho web app trên GitHub Pages.
// Giao diện (index.html) nằm trên GitHub, file này chỉ làm backend:
// nhận request JSON từ fetch() và đọc/ghi Google Sheet.
//
// PIN Admin được kiểm tra ở server. Đổi PIN tại:
// Project Settings > Script Properties > thêm ADMIN_PIN
// =====================================================================

var SHEET_NAME = '工作表1';

// GET: trả về toàn bộ dữ liệu (dùng để test nhanh trên trình duyệt)
function doGet(e) {
  return jsonOut(loadAllWarehouseData());
}

// POST: body là JSON dạng { action: "...", ... }
function doPost(e) {
  var req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonOut({ success: false, message: "Request không hợp lệ!" });
  }

  switch (req.action) {
    case 'load':
      return jsonOut(loadAllWarehouseData());

    case 'updateLocation':
      return jsonOut(withLock(function() {
        return updateLocations([{ boxId: req.boxId, bin: req.bin, operator: req.operator,
                                  forceOverwrite: req.forceOverwrite, expectBin: req.expectBin }])[0];
      }));

    case 'updateBatch':
      return jsonOut(withLock(function() {
        return { success: true, results: updateLocations(req.items) };
      }));

    case 'bins':
      return jsonOut(getBinsSnapshot());

    case 'checkBox':
      return jsonOut(checkBox(req.boxId));

    case 'verifyPin':
      return jsonOut({ success: isValidPin(req.pin) });

    case 'import':
      if (!isValidPin(req.pin)) return jsonOut({ success: false, message: "Sai mã PIN Admin!" });
      return jsonOut(withLock(function() {
        return importDataWithStyles(req.payload);
      }));

    case 'exportUrl':
      if (!isValidPin(req.pin)) return jsonOut({ success: false, message: "Sai mã PIN Admin!" });
      return jsonOut({ success: true, url: getExportDownloadUrl() });

    case 'exportFile':
      if (!isValidPin(req.pin)) return jsonOut({ success: false, message: "Sai mã PIN Admin!" });
      return jsonOut(exportFile());

    default:
      return jsonOut({ success: false, message: "Action không hợp lệ: " + req.action });
  }
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function isValidPin(pin) {
  var adminPin = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN') || '1234';
  return String(pin || '') === adminPin;
}

// Tránh 2 người lưu cùng lúc ghi đè dữ liệu của nhau
function withLock(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { success: false, message: "Hệ thống đang bận, vui lòng thử lại!" };
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// 1. Tải toàn bộ dữ liệu vào RAM máy khách (Mọi hàng đều cho phép lên kệ)
function loadAllWarehouseData() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) return { success: false, message: "Chưa có dữ liệu!" };

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { success: true, items: [] };
    }

    var data = sheet.getRange(1, 1, lastRow, 7).getValues();

    var items = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i] || !data[i][1]) continue;

      items.push({
        inboundNo: String(data[i][0] || "").trim(),
        boxId: String(data[i][1] || "").trim().toUpperCase(),
        sku: String(data[i][2] || "").trim(),
        qty: Number(data[i][3]) || 0,
        bin: String(data[i][4] || "").trim(),
        operator: String(data[i][5] || "").trim(),
        updatedTime: formatShortTime_(data[i][6]),
        isError: false // Cho phép lên kệ bình thường
      });
    }

    return { success: true, items: items, fileName: getImportFileName_() };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

function formatShortTime_(value) {
  if (!value) return "";
  try {
    return Utilities.formatDate(new Date(value), "Asia/Taipei", "HH:mm dd/MM");
  } catch (e) {
    return String(value);
  }
}

// Vị trí kệ hiện tại của mọi thùng (nhẹ hơn 'load'): máy gọi định kỳ để thấy người khác vừa lưu gì
// Trả về [mã thùng, kệ, người, giờ] cho mỗi thùng
function getBinsSnapshot() {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) return { success: false, message: "Chưa có dữ liệu!" };
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, rows: 0, boxes: [] };

    var data = sheet.getRange(2, 2, lastRow - 1, 6).getValues(); // cột B..G
    var seen = {};
    var boxes = [];
    for (var i = 0; i < data.length; i++) {
      var id = String(data[i][0] || "").trim().toUpperCase();
      if (!id) continue;
      var bin = String(data[i][3] || "").trim();
      if (seen[id] === undefined) {
        seen[id] = boxes.length;
        boxes.push([id, bin, String(data[i][4] || "").trim(), formatShortTime_(data[i][5])]);
      } else if (!boxes[seen[id]][1] && bin) {
        boxes[seen[id]] = [id, bin, String(data[i][4] || "").trim(), formatShortTime_(data[i][5])];
      }
    }
    return { success: true, rows: data.length, boxes: boxes, fileName: getImportFileName_() };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

// Vị trí kệ mới nhất của một thùng: máy gọi ngay khi mở thùng
function checkBox(boxId) {
  try {
    var cleanBoxId = String(boxId || "").trim().toUpperCase();
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet || !cleanBoxId) return { success: false, message: "Thiếu dữ liệu!" };
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, found: false };

    var rows = indexBoxRows_(sheet, lastRow)[cleanBoxId];
    if (!rows) return { success: true, found: false };
    var cur = readCurrentBin_(sheet, toRuns_(rows), true);
    return { success: true, found: true, bin: cur.bin, operator: cur.operator, updatedTime: cur.updatedTime };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

// Mã thùng -> danh sách số dòng (đọc riêng cột B)
function indexBoxRows_(sheet, lastRow) {
  var ids = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  var index = {};
  for (var i = 0; i < ids.length; i++) {
    var id = String(ids[i][0]).trim().toUpperCase();
    if (!id) continue;
    if (!index[id]) index[id] = [];
    index[id].push(i + 2);
  }
  return index;
}

// Kệ / người / giờ hiện tại của một thùng: lấy dòng đầu tiên đã có kệ
function readCurrentBin_(sheet, runs, withTime) {
  for (var r = 0; r < runs.length; r++) {
    var cur = sheet.getRange(runs[r][0], 5, runs[r][1], withTime ? 3 : 2).getValues();
    for (var k = 0; k < cur.length; k++) {
      if (cur[k][0]) {
        return {
          bin: String(cur[k][0]).trim(),
          operator: String(cur[k][1] || "").trim(),
          updatedTime: withTime ? formatShortTime_(cur[k][2]) : ""
        };
      }
    }
  }
  return { bin: "", operator: "", updatedTime: "" };
}

// 2. Ghi nhận vị trí kệ: chỉ đọc cột mã thùng, chỉ ghi đúng các dòng của thùng đó
function updateLocation(boxId, binLocation, operatorName, forceOverwrite) {
  return updateLocations([{ boxId: boxId, bin: binLocation, operator: operatorName, forceOverwrite: forceOverwrite }])[0];
}

// Lưu nhiều thùng trong một lần gọi (máy gửi dồn khi mạng chậm)
function updateLocations(list) {
  list = list || [];
  var failAll = function(message) {
    return list.map(function() { return { success: false, message: message }; });
  };
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) return failAll("Không tìm thấy sheet " + SHEET_NAME + "!");

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return failAll("Bảng tính không có dữ liệu!");

    // Đọc cột B (mã thùng) một lần cho cả lô
    var index = indexBoxRows_(sheet, lastRow);

    var now = new Date();
    var nowStr = Utilities.formatDate(now, "Asia/Taipei", "yyyy-MM-dd HH:mm:ss");
    var nowShort = Utilities.formatDate(now, "Asia/Taipei", "HH:mm dd/MM");
    return list.map(function(item) {
      try {
        return applyLocation_(sheet, index, item || {}, nowStr, nowShort);
      } catch (err) {
        return { success: false, message: err.toString() };
      }
    });
  } catch (err) {
    return failAll(err.toString());
  }
}

function applyLocation_(sheet, index, item, nowStr, nowShort) {
  var cleanBoxId = String(item.boxId || "").trim().toUpperCase();
  var cleanBin = String(item.bin || "").trim().toUpperCase();
  var cleanOperator = String(item.operator || "").trim();

  if (!cleanBoxId || !cleanBin) {
    return { success: false, message: "Mã thùng hoặc vị trí kệ không hợp lệ!" };
  }

  var rows = index[cleanBoxId];
  if (!rows || !rows.length) {
    return { success: false, message: "Không tìm thấy mã thùng để cập nhật!" };
  }
  var runs = toRuns_(rows);

  // Chống ghi đè: máy gửi kèm expectBin = vị trí kệ nó đang thấy ("" = chưa lên kệ).
  // Chỉ ghi khi trong Sheet vẫn đúng vị trí đó; người khác đã đổi trước thì báo trùng.
  // Máy bản cũ không gửi expectBin: forceOverwrite thì ghi luôn, không thì chỉ ghi khi chưa có kệ.
  var hasExpect = item.expectBin !== undefined && item.expectBin !== null;
  if (hasExpect || !item.forceOverwrite) {
    var cur = readCurrentBin_(sheet, runs, false);
    var expected = hasExpect ? String(item.expectBin).trim().toUpperCase() : "";
    if (cur.bin.toUpperCase() !== expected) {
      return {
        success: false,
        isAlreadySaved: true,
        existingBin: cur.bin,
        existingUser: cur.operator,
        message: cur.bin ? "Thùng này đã được lên kệ trước đó!" : "Vị trí kệ của thùng vừa bị xoá!"
      };
    }
  }

  // Chỉ ghi 3 cột 儲位 / 人員 / 時間 của các dòng thuộc thùng này
  for (var w = 0; w < runs.length; w++) {
    var vals = [];
    for (var n = 0; n < runs[w][1]; n++) vals.push([cleanBin, cleanOperator, nowStr]);
    sheet.getRange(runs[w][0], 5, runs[w][1], 3).setValues(vals);
  }

  return { success: true, count: rows.length, nowStr: nowShort };
}

// Gom các số dòng liền nhau thành đoạn [dòng đầu, số dòng] để ghi một lần
function toRuns_(rows) {
  var runs = [];
  for (var i = 0; i < rows.length; i++) {
    var last = runs[runs.length - 1];
    if (last && last[0] + last[1] === rows[i]) last[1]++;
    else runs.push([rows[i], 1]);
  }
  return runs;
}

// 3. Nạp dữ liệu Excel giữ nguyên định dạng và màu sắc
function importDataWithStyles(payload) {
  try {
    payload = payload || {};
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
    sheet.clear();

    var rows = payload.values || [];
    var bgColors = payload.bgColors || [];
    var fontColors = payload.fontColors || [];

    sheet.appendRow(['進倉單號', '貨主單號', '料號', '數量', '儲位', '人員', '時間']);
    sheet.getRange(1, 1, 1, 7).setFontWeight('bold');

    if (rows.length > 0) {
      var numRows = rows.length;
      var range = sheet.getRange(2, 1, numRows, 5);
      range.setValues(rows);

      if (bgColors.length === numRows) range.setBackgrounds(bgColors);
      if (fontColors.length === numRows) range.setFontColors(fontColors);
    }
    // Giữ tên file đã nạp: app hiện tên này, và xuất file ra cũng mang tên này
    PropertiesService.getScriptProperties().setProperty('IMPORT_FILE_NAME', String(payload.fileName || "").trim());
    return { success: true, count: rows.length };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

function getImportFileName_() {
  return PropertiesService.getScriptProperties().getProperty('IMPORT_FILE_NAME') || "";
}

// Tên file khi xuất: đúng tên file đã nạp (đuôi đổi thành .xlsx); chưa có thì lấy tên Google Sheet
function exportFileName_() {
  var name = getImportFileName_() || SpreadsheetApp.getActiveSpreadsheet().getName();
  return name.replace(/\.(xlsx|xlsm|xls|csv)$/i, "") + ".xlsx";
}

// 4. Lấy link xuất file trực tiếp từ Google Sheets
function getExportDownloadUrl() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return "https://docs.google.com/spreadsheets/d/" + ss.getId() + "/export?format=xlsx";
}

// 5. Tạo file .xlsx (giữ màu) ngay trên server để máy tải về đúng tên file đã nạp.
// Cần quyền đọc Drive để tải bản xuất của chính Sheet này:
// DriveApp.getFiles() — dòng chú thích này để Apps Script xin quyền Drive khi deploy.
function exportFile() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var resp = UrlFetchApp.fetch(getExportDownloadUrl(), {
      headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) {
      // Chưa cấp quyền / lỗi tạm thời: trả link cũ để máy vẫn tải được (tên theo Google)
      return { success: true, url: getExportDownloadUrl(), fileName: exportFileName_(), message: "HTTP " + resp.getResponseCode() };
    }
    return { success: true, fileName: exportFileName_(), base64: Utilities.base64Encode(resp.getBlob().getBytes()) };
  } catch (err) {
    return { success: true, url: getExportDownloadUrl(), fileName: exportFileName_(), message: err.toString() };
  }
}
