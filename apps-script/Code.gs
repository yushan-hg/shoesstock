// =====================================================================
// API cho web app trên GitHub Pages.
// Giao diện (index.html) nằm trên GitHub, file này chỉ làm backend:
// nhận request JSON từ fetch() và đọc/ghi Google Sheet.
//
// PIN Admin được kiểm tra ở server. Đổi PIN tại:
// Project Settings > Script Properties > thêm ADMIN_PIN
// =====================================================================

var SHEET_NAME = '工作表1';
var LOG_SHEET_NAME = 'Nhật ký';   // mỗi lần lên kệ / chuyển kệ là một dòng, nạp file mới không xoá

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
                                  forceOverwrite: req.forceOverwrite, expectBin: req.expectBin, ageMs: req.ageMs }])[0];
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

    case 'setEmployees':
      if (!isValidPin(req.pin)) return jsonOut({ success: false, message: "Sai mã PIN Admin!" });
      return jsonOut(withLock(function() {
        return setEmployees(req.names);
      }));

    case 'stats':
      if (!isValidPin(req.pin)) return jsonOut({ success: false, message: "Sai mã PIN Admin!" });
      return jsonOut(getStaffLog(req));

    case 'boxHistory':
      if (!isValidPin(req.pin)) return jsonOut({ success: false, message: "Sai mã PIN Admin!" });
      return jsonOut(getBoxHistory(req.boxId));

    case 'adminEdit':
      if (!isValidPin(req.pin)) return jsonOut({ success: false, message: "Sai mã PIN Admin!" });
      return jsonOut(withLock(function() {
        return adminEdit(req);
      }));

    case 'adminBulk':
      if (!isValidPin(req.pin)) return jsonOut({ success: false, message: "Sai mã PIN Admin!" });
      return jsonOut(withLock(function() {
        return adminBulk(req);
      }));

    case 'recentEdits':
      if (!isValidPin(req.pin)) return jsonOut({ success: false, message: "Sai mã PIN Admin!" });
      return jsonOut(getRecentEdits());

    case 'adminUndo':
      if (!isValidPin(req.pin)) return jsonOut({ success: false, message: "Sai mã PIN Admin!" });
      return jsonOut(withLock(function() {
        return adminUndo(req.id, req.boxId);
      }));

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
      return { success: true, items: [], employees: getEmployees_() };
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

    return { success: true, items: items, fileName: getImportFileName_(), employees: getEmployees_() };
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
    return { success: true, rows: data.length, boxes: boxes, fileName: getImportFileName_(), employees: getEmployees_() };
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

    // Đọc cột A..D (đơn nhập, mã thùng, mã hàng, số lượng) một lần cho cả lô
    var index = indexBoxInfo_(sheet, lastRow);
    var logRows = [];

    var now = new Date();
    var nowStr = Utilities.formatDate(now, "Asia/Taipei", "yyyy-MM-dd HH:mm:ss");
    var nowShort = Utilities.formatDate(now, "Asia/Taipei", "HH:mm dd/MM");
    var results = list.map(function(item) {
      try {
        return applyLocation_(sheet, index, item || {}, now, nowStr, nowShort, logRows);
      } catch (err) {
        return { success: false, message: err.toString() };
      }
    });
    // Ghi nhật ký lỗi thì vẫn coi là đã lên kệ: vị trí kệ quan trọng hơn
    try {
      appendLog_(logRows);
    } catch (err) {
      console.error("Không ghi được nhật ký: " + err);
    }
    return results;
  } catch (err) {
    return failAll(err.toString());
  }
}

function applyLocation_(sheet, index, item, now, nowStr, nowShort, logRows) {
  var cleanBoxId = String(item.boxId || "").trim().toUpperCase();
  var cleanBin = String(item.bin || "").trim().toUpperCase();
  var cleanOperator = cleanName_(item.operator);

  if (!cleanBoxId || !cleanBin) {
    return { success: false, message: "Mã thùng hoặc vị trí kệ không hợp lệ!" };
  }

  var info = index[cleanBoxId];
  if (!info) {
    return { success: false, message: "Không tìm thấy mã thùng để cập nhật!" };
  }
  var rows = info.rows;
  var runs = toRuns_(rows);
  var cur = readCurrentBin_(sheet, runs, false);

  // Chống ghi đè: máy gửi kèm expectBin = vị trí kệ nó đang thấy ("" = chưa lên kệ).
  // Chỉ ghi khi trong Sheet vẫn đúng vị trí đó; người khác đã đổi trước thì báo trùng.
  // Máy bản cũ không gửi expectBin: forceOverwrite thì ghi luôn, không thì chỉ ghi khi chưa có kệ.
  var hasExpect = item.expectBin !== undefined && item.expectBin !== null;
  if (hasExpect || !item.forceOverwrite) {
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

  // Lưu lại đúng kệ cũ thì không phải một lần lên kệ, không ghi nhật ký
  if (cur.bin.toUpperCase() !== cleanBin) {
    logRows.push([pressedAt_(now, item.ageMs), cleanOperator, cleanBoxId, info.inboundNo, info.qty,
                  cur.bin, cleanBin, cleanBin.slice(0, 3), getImportFileName_(), now]);
  }

  return { success: true, count: rows.length, nowStr: nowShort };
}

// Mã thùng -> { rows, inboundNo, qty (tổng số hộp của thùng) }
function indexBoxInfo_(sheet, lastRow) {
  var data = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  var index = {};
  for (var i = 0; i < data.length; i++) {
    var id = String(data[i][1]).trim().toUpperCase();
    if (!id) continue;
    if (!index[id]) index[id] = { rows: [], inboundNo: String(data[i][0] || "").trim(), qty: 0 };
    index[id].rows.push(i + 2);
    index[id].qty += Number(data[i][3]) || 0;
  }
  return index;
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
    // Mốc bắt đầu đợt hàng, để thống kê nhân viên theo đợt
    PropertiesService.getScriptProperties().setProperty('IMPORT_AT', String(new Date().getTime()));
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

// 4. Lấy link xuất file trực tiếp từ Google Sheets (gid: chỉ sheet dữ liệu, không kèm Nhật ký)
function getExportDownloadUrl() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  return "https://docs.google.com/spreadsheets/d/" + ss.getId() + "/export?format=xlsx" + (sheet ? "&gid=" + sheet.getSheetId() : "");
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

// 6. THEO DÕI NHÂN VIÊN

// Tên nhân viên viết thống nhất: in hoa, gộp khoảng trắng, dấu tiếng Việt dạng dựng sẵn.
// Bỏ ký tự đầu = + - @ để Sheet không hiểu nhầm thành công thức.
function cleanName_(name) {
  return String(name || "").normalize("NFC").replace(/\s+/g, " ").replace(/^[=+\-@\s]+/, "").trim().toUpperCase();
}

function getEmployees_() {
  try {
    var list = JSON.parse(PropertiesService.getScriptProperties().getProperty('EMPLOYEES') || "[]");
    return Array.isArray(list) ? list : [];
  } catch (err) {
    return [];
  }
}

// Lưu danh sách nhân viên (danh sách trống = cho tự gõ tên như cũ)
function setEmployees(names) {
  try {
    var seen = {};
    var list = [];
    (names || []).forEach(function(name) {
      var clean = cleanName_(name).slice(0, 40);
      if (!clean || seen[clean]) return;
      seen[clean] = true;
      list.push(clean);
    });
    list.sort(function(a, b) { return a.localeCompare(b, "vi"); });
    PropertiesService.getScriptProperties().setProperty('EMPLOYEES', JSON.stringify(list));
    return { success: true, employees: list };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

// Lúc nhân viên bấm Lưu. Máy gửi "đã bấm cách đây bao lâu" thay vì giờ của máy,
// nên máy mất mạng hay sai đồng hồ thì giờ trong nhật ký vẫn đúng.
function pressedAt_(now, ageMs) {
  var age = Number(ageMs);
  var max = 7 * 24 * 3600 * 1000;
  if (!(age > 0)) age = 0;
  return new Date(now.getTime() - Math.min(age, max));
}

// Từ 'Quản lý sửa' trở đi chỉ có ở dòng quản lý sửa, dòng của nhân viên để trống. 3 cột cuối dùng để hoàn tác.
var LOG_HEADERS = ['Thời gian', 'Nhân viên', 'Mã thùng', 'Đơn nhập', 'Số hộp', 'Kệ cũ', 'Kệ mới', 'Khu vực', 'File', 'Ghi lên Sheet lúc',
                   'Quản lý sửa', 'Lý do', 'Tính lỗi cho', 'Đổi sang nhân viên',
                   'Mã lần sửa', 'Nhân viên trước', 'Giờ lên kệ trước'];

function getLogSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var log = ss.getSheetByName(LOG_SHEET_NAME);
  if (log) return log;
  log = ss.insertSheet(LOG_SHEET_NAME, ss.getNumSheets());   // để cuối, sheet dữ liệu vẫn đứng đầu
  log.appendRow(LOG_HEADERS);
  log.getRange(1, 1, 1, LOG_HEADERS.length).setFontWeight('bold');
  log.setFrozenRows(1);
  var rows = log.getMaxRows() - 1;
  log.getRange(2, 1, rows, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  log.getRange(2, 10, rows, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  log.getRange(2, 2, rows, 3).setNumberFormat('@');          // tên, mã thùng, đơn nhập: giữ nguyên chữ
  return log;
}

// Sheet Nhật ký tạo từ bản cũ: thêm tiêu đề các cột còn thiếu
function addEditHeaders_(log) {
  var first = 11;
  var n = LOG_HEADERS.length - first + 1;
  var missing = LOG_HEADERS.length - log.getMaxColumns();
  if (missing > 0) log.insertColumnsAfter(log.getMaxColumns(), missing);
  var range = log.getRange(1, first, 1, n);
  var last = range.getValues()[0][n - 1];
  if (last) return;
  range.setValues([LOG_HEADERS.slice(first - 1)]);
  range.setFontWeight('bold');
}

function appendLog_(logRows) {
  if (!logRows.length) return;
  var log = getLogSheet_();
  var start = log.getLastRow() + 1;
  var missing = start + logRows.length - 1 - log.getMaxRows();
  if (missing > 0) log.insertRowsAfter(log.getMaxRows(), missing + 500);   // dòng mới theo định dạng dòng trên
  log.getRange(start, 1, logRows.length, logRows[0].length).setValues(logRows);
}

// Một dòng nhật ký gửi về máy:
// [giờ bấm (ms), người, thùng, số hộp, kệ cũ, kệ mới, quản lý sửa gì, tính lỗi cho, đổi sang nhân viên, lý do, số dòng, mã lần sửa]
// Số dòng = thứ tự Sheet nhận được, dùng để biết lần nào trước lần nào sau
function logRow_(d, rowNo) {
  return [new Date(d[0]).getTime(), String(d[1]), String(d[2]), Number(d[4]) || 0, String(d[5]), String(d[6]),
          String(d[10] || ""), String(d[12] || ""), String(d[13] || ""), String(d[11] || ""), rowNo, String(d[14] || "")];
}

// Nhật ký cho màn Nhân viên. req.range = 'batch': từ lần nạp file gần nhất; không thì req.from .. req.to (ms).
// Trả về rows (xem logRow_) và later: những lần chuyển kệ, quản lý sửa sau khoảng đang xem của các thùng trong rows.
var LOG_CHUNK = 5000;
var LOG_MAX_READ = 50000;

function getStaffLog(req) {
  try {
    var now = new Date().getTime();
    var importAt = importAt_();
    var from = req.range === 'batch' ? importAt : (Number(req.from) || 0);
    var to = Number(req.to) || Infinity;
    var out = { success: true, now: now, from: from, fileName: getImportFileName_(), logStart: 0, rows: [], later: [], truncated: false };

    var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG_SHEET_NAME);
    var lastRow = log ? log.getLastRow() : 0;
    if (lastRow <= 1) return out;
    out.logStart = new Date(log.getRange(2, 10, 1, 1).getValues()[0][0]).getTime() || 0;

    // Đọc từ dưới lên. Cột "Ghi lên Sheet lúc" luôn tăng dần và không sớm hơn giờ bấm,
    // nên gặp dòng ghi trước 'from' là dừng được, nhật ký dài cũng không chậm.
    var cols = Math.min(LOG_HEADERS.length, log.getMaxColumns());
    var later = [];
    var end = lastRow;
    var read = 0;
    while (end > 1) {
      if (read >= LOG_MAX_READ) { out.truncated = true; break; }
      var start = Math.max(2, end - LOG_CHUNK + 1);
      var data = log.getRange(start, 1, end - start + 1, cols).getValues();
      read += data.length;
      var done = false;
      for (var i = data.length - 1; i >= 0; i--) {
        var written = new Date(data[i][9]).getTime();
        if (written < from) { done = true; break; }
        var at = new Date(data[i][0]).getTime();
        if (!at || at < from) continue;
        (at >= to ? later : out.rows).push(logRow_(data[i], start + i));
      }
      if (done) break;
      end = start - 1;
    }
    out.rows.sort(function(a, b) { return a[0] - b[0] || a[10] - b[10]; });
    var shown = {};
    out.rows.forEach(function(r) { shown[r[2]] = true; });
    out.later = later.filter(function(r) { return shown[r[2]]; });
    return out;
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

// 7. QUẢN LÝ SỬA KHI NHÂN VIÊN LÊN SAI
// Không sửa, không xoá dòng nhật ký cũ: mỗi lần sửa thêm dòng mới ghi rõ sửa gì, lý do, tính lỗi cho ai.

var MANAGER_NAME = 'QUẢN LÝ';
var EDIT_TYPES = { bin: 'Sửa kệ', clear: 'Bỏ lên kệ', swap: 'Đổi chỗ', operator: 'Đổi người' };

var UNDO_TYPE = 'Hoàn tác';

// Đọc một lần cho mọi thùng: cột A..D để biết thùng nằm ở dòng nào, cột E..G là kệ, người, giờ
function openBoxes_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  var lastRow = sheet ? sheet.getLastRow() : 0;
  if (lastRow <= 1) return { sheet: sheet, index: {}, cells: [] };
  return { sheet: sheet, index: indexBoxInfo_(sheet, lastRow), cells: sheet.getRange(2, 5, lastRow - 1, 3).getValues() };
}

// Tình trạng hiện tại của một thùng trên Sheet dữ liệu; null nếu không có thùng
function readBox_(db, boxId) {
  var id = String(boxId || "").trim().toUpperCase();
  var info = db.index[id];
  if (!info) return null;
  var box = { id: id, info: info, bin: "", operator: "", updatedTime: "", rawTime: "", mixed: false };
  var bins = {};
  info.rows.forEach(function(rowNo) {
    var v = db.cells[rowNo - 2];
    var bin = String(v[0] || "").trim();
    bins[bin.toUpperCase()] = true;
    if (bin && !box.bin) {
      box.bin = bin;
      box.operator = String(v[1] || "").trim();
      box.rawTime = v[2] || "";
      box.updatedTime = formatShortTime_(v[2]);
    }
  });
  box.mixed = Object.keys(bins).length > 1;
  return box;
}

function boxState_(box) {
  return { boxId: box.id, bin: box.bin, operator: box.operator, updatedTime: box.updatedTime, mixed: box.mixed };
}

// list: [{ box, values }]. Các dòng liền nhau ghi một lần, sửa cả loạt thùng không bị chậm
function writeBoxes_(sheet, col, list) {
  var byRow = {};
  list.forEach(function(w) {
    w.box.info.rows.forEach(function(rowNo) { byRow[rowNo] = w.values; });
  });
  var rows = Object.keys(byRow).map(Number).sort(function(a, b) { return a - b; });
  toRuns_(rows).forEach(function(run) {
    var vals = [];
    for (var i = 0; i < run[1]; i++) vals.push(byRow[run[0] + i]);
    sheet.getRange(run[0], col, run[1], vals[0].length).setValues(vals);
  });
}

function importAt_() {
  return Number(PropertiesService.getScriptProperties().getProperty('IMPORT_AT')) || 0;
}

// Mã chung cho mọi dòng nhật ký của cùng một lần sửa
function newEditId_(now) {
  return "sua-" + now.getTime().toString(36) + "-" + Math.random().toString(36).slice(2, 6);
}

function cleanReason_(reason) {
  return String(reason || "").replace(/\s+/g, " ").replace(/^[=+\-@\s]+/, "").trim().slice(0, 200);
}

// Một dòng nhật ký của quản lý. box: tình trạng trước khi sửa (giữ lại người và giờ để hoàn tác được)
function editRow_(now, fileName, box, newBin, label, reason, blame, newOperator, editId) {
  return [now, MANAGER_NAME, box.id, box.info.inboundNo, box.info.qty, box.bin, newBin, (newBin || box.bin).slice(0, 3), fileName, now,
          label, reason, blame, newOperator, editId, box.operator, box.rawTime];
}

// Trả về false nếu không ghi được: đã sửa trên Sheet nên chỉ báo để quản lý biết
function logEdits_(logRows) {
  try {
    addEditHeaders_(getLogSheet_());
    appendLog_(logRows);
    return true;
  } catch (err) {
    console.error("Không ghi được nhật ký: " + err);
    return false;
  }
}

// Tình trạng hiện tại và toàn bộ nhật ký của một thùng, cũ trước mới sau
function getBoxHistory(boxId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var box = readBox_(openBoxes_(), boxId);
    if (!box) return { success: true, found: false };

    var out = { success: true, found: true, now: new Date().getTime(), importAt: importAt_(), box: boxState_(box), log: [] };
    var log = ss.getSheetByName(LOG_SHEET_NAME);
    var lastLog = log ? log.getLastRow() : 0;
    if (lastLog <= 1) return out;
    // Đọc riêng cột mã thùng để tìm dòng, rồi mới đọc đủ cột của các dòng đó
    var ids = log.getRange(2, 3, lastLog - 1, 1).getValues();
    var found = [];
    for (var i = 0; i < ids.length; i++) if (String(ids[i][0]).trim().toUpperCase() === box.id) found.push(i + 2);
    var cols = Math.min(LOG_HEADERS.length, log.getMaxColumns());
    toRuns_(found).forEach(function(run) {
      log.getRange(run[0], 1, run[1], cols).getValues().forEach(function(d, k) { out.log.push(logRow_(d, run[0] + k)); });
    });
    return out;
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

// req: type (bin | clear | swap | operator), boxId, expectBin, expectOperator, reason, blame (tên người bị tính lỗi, trống = không tính)
//   bin: thêm bin. swap: thêm otherId, otherExpectBin. operator: thêm operator.
function adminEdit(req) {
  try {
    var label = EDIT_TYPES[req.type];
    var reason = cleanReason_(req.reason);
    if (!label) return { success: false, message: "Không rõ kiểu sửa!" };
    if (!reason) return { success: false, message: "Cần ghi lý do sửa!" };

    var db = openBoxes_();
    var sheet = db.sheet;
    var box = readBox_(db, req.boxId);
    if (!box) return { success: false, message: "Không tìm thấy thùng này trên Sheet!" };

    // Chỉ sửa khi thùng vẫn đúng như quản lý đang thấy trên màn hình
    var changed = function(b, expectBin) {
      return { success: false, conflict: true, box: boxState_(b),
               message: "Thùng " + b.id + " vừa có thay đổi, đang ở kệ " + (b.bin || "(trống)") + ". Xem lại rồi sửa." };
    };
    if (box.bin.toUpperCase() !== String(req.expectBin || "").trim().toUpperCase()) return changed(box);
    if (req.type === 'operator' && cleanName_(box.operator) !== cleanName_(req.expectOperator)) return changed(box);
    if (!box.bin) return { success: false, message: "Thùng này chưa lên kệ!" };

    var now = new Date();
    var blame = cleanName_(req.blame);
    var fileName = getImportFileName_();
    var other = null;
    if (req.type === 'swap') other = readBox_(db, req.otherId);
    // Các dòng đang lệch nhau thì sửa xong không dựng lại chỗ lệch được: không cấp mã, tức là không cho hoàn tác
    var editId = box.mixed || (other && other.mixed) ? "" : newEditId_(now);
    var row = function(b, newBin, blameWho, newOperator) {
      return editRow_(now, fileName, b, newBin, label, reason, blameWho, newOperator, editId);
    };
    var logRows = [];

    if (req.type === 'bin') {
      var bin = String(req.bin || "").trim().toUpperCase();
      if (!/^[A-Z]\d{8}$/.test(bin)) return { success: false, message: "Vị trí kệ không hợp lệ!" };
      if (bin === box.bin.toUpperCase() && !box.mixed) return { success: false, message: "Thùng đang ở đúng kệ này rồi!" };
      logRows.push(row(box, bin, blame, ""));
      writeBoxes_(sheet, 5, [{ box: box, values: [bin, box.operator] }]);
      box.bin = bin;
    } else if (req.type === 'clear') {
      logRows.push(row(box, "", blame, ""));
      writeBoxes_(sheet, 5, [{ box: box, values: ["", "", ""] }]);
      box.bin = box.operator = box.updatedTime = "";
    } else if (req.type === 'swap') {
      if (!other || other.id === box.id) return { success: false, message: "Chưa chọn đúng thùng để đổi chỗ!" };
      if (other.bin.toUpperCase() !== String(req.otherExpectBin || "").trim().toUpperCase()) return changed(other);
      if (!other.bin) return { success: false, message: "Thùng " + other.id + " chưa lên kệ, không đổi chỗ được!" };
      // Lẫn 2 thùng là một lỗi, nên chỉ ghi lỗi ở một dòng: dòng của thùng do người đó lên kệ
      var onOther = blame !== cleanName_(box.operator) && blame === cleanName_(other.operator);
      logRows.push(row(box, other.bin, onOther ? "" : blame, ""), row(other, box.bin, onOther ? blame : "", ""));
      writeBoxes_(sheet, 5, [{ box: box, values: [other.bin, box.operator] }, { box: other, values: [box.bin, other.operator] }]);
      var keep = box.bin;
      box.bin = other.bin;
      other.bin = keep;
      other.mixed = false;
    } else {
      var name = cleanName_(req.operator);
      var employees = getEmployees_();
      if (!name || (employees.length && employees.indexOf(name) === -1)) return { success: false, message: "Nhân viên không có trong danh sách!" };
      if (name === cleanName_(box.operator)) return { success: false, message: "Thùng đang ghi đúng tên này rồi!" };
      logRows.push(row(box, box.bin, blame, name));
      writeBoxes_(sheet, 6, [{ box: box, values: [name] }]);
      box.operator = name;
    }
    if (req.type !== 'operator') box.mixed = false;

    var logged = logEdits_(logRows);
    return { success: true, box: boxState_(box), other: other ? boxState_(other) : null, logged: logged, id: logged ? editId : "" };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

// 8. SỬA HÀNG LOẠT, HOÀN TÁC

var BULK_MAX = 500;

// Nhân viên quên đổi khu: cả loạt thùng đổi tiền tố, giữ nguyên 6 số.
// req: prefix (khu đúng), items [{ boxId, expectBin }], reason, blame (true: tính lỗi cho người lên kệ của từng thùng)
// Thùng nào vừa bị đổi thì bỏ qua thùng đó, các thùng còn lại vẫn sửa.
function adminBulk(req) {
  try {
    var prefix = String(req.prefix || "").trim().toUpperCase();
    var reason = cleanReason_(req.reason);
    var items = req.items || [];
    if (!/^[A-Z]\d{2}$/.test(prefix)) return { success: false, message: "Khu không hợp lệ!" };
    if (!reason) return { success: false, message: "Cần ghi lý do sửa!" };
    if (!items.length) return { success: false, message: "Chưa chọn thùng nào!" };
    if (items.length > BULK_MAX) return { success: false, message: "Mỗi lần chỉ sửa được " + BULK_MAX + " thùng!" };

    var db = openBoxes_();
    var now = new Date();
    var editId = newEditId_(now);
    var fileName = getImportFileName_();
    var seen = {};
    var writes = [], logRows = [], boxes = [], skipped = [];
    items.forEach(function(item) {
      var box = readBox_(db, item && item.boxId);
      if (!box) { skipped.push({ boxId: String((item && item.boxId) || ""), message: "không còn trên Sheet" }); return; }
      if (seen[box.id]) return;
      seen[box.id] = true;
      var skip = function(message) {
        skipped.push({ boxId: box.id, message: message });
        boxes.push(boxState_(box));
      };
      if (box.bin.toUpperCase() !== String(item.expectBin || "").trim().toUpperCase()) return skip("vừa có thay đổi, đang ở kệ " + (box.bin || "(trống)"));
      if (box.mixed) return skip("các dòng có vị trí kệ khác nhau, cần sửa riêng");
      if (!/^[A-Z]\d{8}$/i.test(box.bin)) return skip("vị trí kệ sai định dạng, cần sửa riêng");
      var bin = prefix + box.bin.slice(3);
      if (bin === box.bin.toUpperCase()) return skip("đã ở đúng khu " + prefix);
      logRows.push(editRow_(now, fileName, box, bin, EDIT_TYPES.bin, reason, req.blame ? cleanName_(box.operator) : "", "", editId));
      writes.push({ box: box, values: [bin] });
      box.bin = bin;
      boxes.push(boxState_(box));
    });
    if (!writes.length) return { success: false, message: "Không sửa được thùng nào.", boxes: boxes, skipped: skipped };

    writeBoxes_(db.sheet, 5, writes);
    var logged = logEdits_(logRows);
    return { success: true, count: writes.length, boxes: boxes, skipped: skipped, logged: logged, id: logged ? editId : "" };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

// Lần thay đổi đang có hiệu lực của mỗi thùng: mã thùng -> vị trí dòng trong rows (cũ trước, mới sau).
// Lần sửa đã hoàn tác thì coi như không có. Chỉ hoàn tác được lần đang có hiệu lực,
// nếu không sẽ xoá mất lần lên kệ hoặc lần sửa đến sau nó.
function currentChanges_(rows) {
  var top = {};
  var undone = {};
  for (var i = rows.length - 1; i >= 0; i--) {
    var box = String(rows[i][2]);
    var key = String(rows[i][14] || "") + "|" + box;
    if (rows[i][10] === UNDO_TYPE) undone[key] = true;
    else if (rows[i][10] && undone[key]) continue;
    else if (top[box] === undefined) top[box] = i;
  }
  return { top: top, undone: undone };
}

// Các lần quản lý sửa gần đây của đợt hàng này, mới nhất trước
// edits: [{ id, at, type, reason, count, undone, can (số thùng còn hoàn tác được), boxes [[thùng, kệ cũ, kệ mới, người cũ, người mới]] }]
var RECENT_ROWS = 3000;
var RECENT_EDITS = 20;
var RECENT_BOXES = 5;       // chỉ gửi vài thùng đầu làm ví dụ, lần sửa hàng loạt có thể rất dài

function getRecentEdits() {
  try {
    var out = { success: true, now: new Date().getTime(), edits: [] };
    var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG_SHEET_NAME);
    var lastRow = log ? log.getLastRow() : 0;
    if (lastRow <= 1) return out;
    var start = Math.max(2, lastRow - RECENT_ROWS + 1);
    var importAt = importAt_();
    var rows = log.getRange(start, 1, lastRow - start + 1, Math.min(LOG_HEADERS.length, log.getMaxColumns())).getValues()
      .filter(function(d) { return new Date(d[9]).getTime() >= importAt; });
    var now = currentChanges_(rows);
    var groups = {};
    for (var i = rows.length - 1; i >= 0; i--) {
      var d = rows[i];
      if (!d[10] || d[10] === UNDO_TYPE) continue;
      var id = String(d[14] || "");
      var at = new Date(d[9]).getTime();
      var key = id || "luc-" + at;
      var g = groups[key];
      if (!g) {
        if (out.edits.length >= RECENT_EDITS) break;
        g = groups[key] = { id: id, at: at, type: String(d[10]), reason: String(d[11] || ""), count: 0, undone: 0, can: 0, boxes: [] };
        out.edits.push(g);
      }
      g.count++;
      if (id && now.undone[id + "|" + d[2]]) g.undone++;
      else if (id && now.top[d[2]] === i) g.can++;
      g.boxes.unshift([String(d[2]), String(d[5]), String(d[6]), String(d[15] || ""), String(d[13] || "")]);
    }
    out.edits.forEach(function(g) { g.boxes = g.boxes.slice(0, RECENT_BOXES); });
    return out;
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

// Hoàn tác một lần sửa (cả loạt nếu là sửa hàng loạt): trả lại kệ, người, giờ như trước.
// Có onlyBox thì chỉ trả lại thùng đó (riêng đổi chỗ luôn trả cả hai).
// Dòng nhật ký cũ vẫn giữ, thêm dòng 'Hoàn tác'. Thùng đã có thay đổi sau lần sửa đó thì bỏ qua.
function adminUndo(id, onlyBox) {
  try {
    id = String(id || "");
    onlyBox = String(onlyBox || "").trim().toUpperCase();
    var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG_SHEET_NAME);
    var lastRow = log ? log.getLastRow() : 0;
    if (!id || lastRow <= 1 || log.getMaxColumns() < LOG_HEADERS.length) return { success: false, message: "Không tìm thấy lần sửa này!" };
    var ids = log.getRange(2, 15, lastRow - 1, 1).getValues();
    var first = -1;
    for (var i = 0; i < ids.length && first < 0; i++) if (String(ids[i][0]) === id) first = i + 2;
    if (first < 0) return { success: false, message: "Không tìm thấy lần sửa này!" };

    var rows = log.getRange(first, 1, lastRow - first + 1, LOG_HEADERS.length).getValues();
    if (new Date(rows[0][9]).getTime() < importAt_()) return { success: false, message: "Đã nạp file mới sau lần sửa này, không hoàn tác được nữa!" };

    var changes = currentChanges_(rows);
    var db = openBoxes_();
    var now = new Date();
    var fileName = getImportFileName_();
    var writes = [], logRows = [], boxes = [], skipped = [];
    var label = "";
    rows.forEach(function(d, k) {
      if (String(d[14]) !== id || d[10] === UNDO_TYPE) return;
      if (onlyBox && String(d[2]) !== onlyBox && d[10] !== EDIT_TYPES.swap) return;
      label = String(d[10]);
      var boxId = String(d[2]);
      var box = readBox_(db, boxId);
      var skip = function(message) {
        skipped.push({ boxId: boxId, message: message });
        if (box) boxes.push(boxState_(box));
      };
      if (!box) return skip("không còn trên Sheet");
      if (changes.undone[id + "|" + boxId]) return skip("đã hoàn tác rồi");
      var bin = String(d[6] || "").trim().toUpperCase();
      var operator = !bin ? "" : d[10] === EDIT_TYPES.operator ? d[13] : d[15];
      if (changes.top[boxId] !== k || box.mixed || box.bin.toUpperCase() !== bin || cleanName_(box.operator) !== cleanName_(operator)) {
        return skip("đã có thay đổi sau lần sửa này, đang ở kệ " + (box.bin || "(trống)"));
      }
      var oldBin = String(d[5] || "").trim();
      logRows.push(editRow_(now, fileName, box, oldBin, UNDO_TYPE, label, "", "", id));
      writes.push({ box: box, values: [oldBin, String(d[15] || ""), d[16] || ""] });
      box.bin = oldBin;
      box.operator = String(d[15] || "");
      box.updatedTime = formatShortTime_(d[16]);
      boxes.push(boxState_(box));
    });
    // Đổi chỗ phải trả lại cả hai thùng, trả một thùng thì hai thùng thành chung một kệ
    var half = label === EDIT_TYPES.swap && skipped.length > 0;
    if (!writes.length || half) {
      return { success: false, message: "Không hoàn tác được: " + skipped.slice(0, 3).map(function(x) { return "thùng " + x.boxId + " " + x.message; }).join("; ") + ".",
               boxes: half ? [] : boxes, skipped: skipped };
    }

    writeBoxes_(db.sheet, 5, writes);
    return { success: true, count: writes.length, boxes: boxes, skipped: skipped, logged: logEdits_(logRows) };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}
