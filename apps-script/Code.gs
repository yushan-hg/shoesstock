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

// 4 cột cuối chỉ có ở dòng quản lý sửa, dòng của nhân viên để trống
var LOG_HEADERS = ['Thời gian', 'Nhân viên', 'Mã thùng', 'Đơn nhập', 'Số hộp', 'Kệ cũ', 'Kệ mới', 'Khu vực', 'File', 'Ghi lên Sheet lúc',
                   'Quản lý sửa', 'Lý do', 'Tính lỗi cho', 'Đổi sang nhân viên'];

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

// Sheet Nhật ký tạo từ trước khi có phần quản lý sửa: thêm tiêu đề 4 cột cuối
function addEditHeaders_(log) {
  var first = 11;
  var n = LOG_HEADERS.length - first + 1;
  var missing = LOG_HEADERS.length - log.getMaxColumns();
  if (missing > 0) log.insertColumnsAfter(log.getMaxColumns(), missing);
  var range = log.getRange(1, first, 1, n);
  if (range.getValues()[0][0]) return;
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
// [giờ bấm (ms), người, thùng, số hộp, kệ cũ, kệ mới, quản lý sửa gì, tính lỗi cho, đổi sang nhân viên, lý do, số dòng]
// Số dòng = thứ tự Sheet nhận được, dùng để biết lần nào trước lần nào sau
function logRow_(d, rowNo) {
  return [new Date(d[0]).getTime(), String(d[1]), String(d[2]), Number(d[4]) || 0, String(d[5]), String(d[6]),
          String(d[10] || ""), String(d[12] || ""), String(d[13] || ""), String(d[11] || ""), rowNo];
}

// Nhật ký cho màn Nhân viên. req.range = 'batch': từ lần nạp file gần nhất; không thì req.from .. req.to (ms).
// Trả về rows (xem logRow_) và later: những lần chuyển kệ, quản lý sửa sau khoảng đang xem của các thùng trong rows.
var LOG_CHUNK = 5000;
var LOG_MAX_READ = 50000;

function getStaffLog(req) {
  try {
    var now = new Date().getTime();
    var importAt = Number(PropertiesService.getScriptProperties().getProperty('IMPORT_AT')) || 0;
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

// Tình trạng hiện tại của một thùng trên Sheet dữ liệu; null nếu không có thùng
function readBox_(sheet, index, boxId) {
  var id = String(boxId || "").trim().toUpperCase();
  var info = index[id];
  if (!info) return null;
  var runs = toRuns_(info.rows);
  var box = { id: id, info: info, runs: runs, bin: "", operator: "", updatedTime: "", mixed: false };
  var bins = {};
  runs.forEach(function(run) {
    sheet.getRange(run[0], 5, run[1], 3).getValues().forEach(function(v) {
      var bin = String(v[0] || "").trim();
      bins[bin.toUpperCase()] = true;
      if (bin && !box.bin) {
        box.bin = bin;
        box.operator = String(v[1] || "").trim();
        box.updatedTime = formatShortTime_(v[2]);
      }
    });
  });
  box.mixed = Object.keys(bins).length > 1;
  return box;
}

function boxState_(box) {
  return { boxId: box.id, bin: box.bin, operator: box.operator, updatedTime: box.updatedTime, mixed: box.mixed };
}

function writeBox_(sheet, box, col, values) {
  box.runs.forEach(function(run) {
    var rows = [];
    for (var i = 0; i < run[1]; i++) rows.push(values);
    sheet.getRange(run[0], col, run[1], values.length).setValues(rows);
  });
}

// Tình trạng hiện tại và toàn bộ nhật ký của một thùng, cũ trước mới sau
function getBoxHistory(boxId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME);
    var lastRow = sheet ? sheet.getLastRow() : 0;
    var box = lastRow > 1 ? readBox_(sheet, indexBoxInfo_(sheet, lastRow), boxId) : null;
    if (!box) return { success: true, found: false };

    var out = { success: true, found: true, now: new Date().getTime(), box: boxState_(box), log: [] };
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
    var reason = String(req.reason || "").replace(/\s+/g, " ").replace(/^[=+\-@\s]+/, "").trim().slice(0, 200);
    if (!label) return { success: false, message: "Không rõ kiểu sửa!" };
    if (!reason) return { success: false, message: "Cần ghi lý do sửa!" };

    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    var lastRow = sheet ? sheet.getLastRow() : 0;
    var index = lastRow > 1 ? indexBoxInfo_(sheet, lastRow) : {};
    var box = readBox_(sheet, index, req.boxId);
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
    var row = function(b, newBin, blameWho, newOperator) {
      return [now, MANAGER_NAME, b.id, b.info.inboundNo, b.info.qty, b.bin, newBin, (newBin || b.bin).slice(0, 3), fileName, now,
              label, reason, blameWho, newOperator];
    };
    var logRows = [];
    var other = null;

    if (req.type === 'bin') {
      var bin = String(req.bin || "").trim().toUpperCase();
      if (!/^[A-Z]\d{8}$/.test(bin)) return { success: false, message: "Vị trí kệ không hợp lệ!" };
      if (bin === box.bin.toUpperCase() && !box.mixed) return { success: false, message: "Thùng đang ở đúng kệ này rồi!" };
      logRows.push(row(box, bin, blame, ""));
      writeBox_(sheet, box, 5, [bin, box.operator]);
      box.bin = bin;
    } else if (req.type === 'clear') {
      logRows.push(row(box, "", blame, ""));
      writeBox_(sheet, box, 5, ["", "", ""]);
      box.bin = box.operator = box.updatedTime = "";
    } else if (req.type === 'swap') {
      other = readBox_(sheet, index, req.otherId);
      if (!other || other.id === box.id) return { success: false, message: "Chưa chọn đúng thùng để đổi chỗ!" };
      if (other.bin.toUpperCase() !== String(req.otherExpectBin || "").trim().toUpperCase()) return changed(other);
      if (!other.bin) return { success: false, message: "Thùng " + other.id + " chưa lên kệ, không đổi chỗ được!" };
      // Lẫn 2 thùng là một lỗi, nên chỉ ghi lỗi ở một dòng: dòng của thùng do người đó lên kệ
      var onOther = blame !== cleanName_(box.operator) && blame === cleanName_(other.operator);
      logRows.push(row(box, other.bin, onOther ? "" : blame, ""), row(other, box.bin, onOther ? blame : "", ""));
      writeBox_(sheet, box, 5, [other.bin, box.operator]);
      writeBox_(sheet, other, 5, [box.bin, other.operator]);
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
      writeBox_(sheet, box, 6, [name]);
      box.operator = name;
    }
    if (req.type !== 'operator') box.mixed = false;

    var out = { success: true, box: boxState_(box), other: other ? boxState_(other) : null, logged: true };
    try {
      addEditHeaders_(getLogSheet_());
      appendLog_(logRows);
    } catch (err) {
      out.logged = false;       // đã sửa trên Sheet nhưng chưa ghi được nhật ký: báo để quản lý biết
    }
    return out;
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}
