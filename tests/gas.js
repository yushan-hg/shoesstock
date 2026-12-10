// Chạy apps-script/Code.gs với Google Sheet giả, dùng chung cho server.test.js và edit.test.js
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const code = fs.readFileSync(path.join(__dirname, '..', 'apps-script', 'Code.gs'), 'utf8');

let nextGid = 100;
function makeSheet(rows, gid = 0) {
  const data = rows.map(r => r.slice());
  const stats = { reads: 0, writes: 0, cellsWritten: 0 };
  const sheet = {
    stats, data, maxRows: 1000, frozen: 0, maxCols: 26, colors: [],
    getMaxColumns() { return this.maxCols; },
    deleteRows(row, n) {
      if (n >= sheet.maxRows - 1) throw new Error('không xoá được hết dòng');
      data.splice(row - 1, n); sheet.colors.splice(row - 1, n); sheet.maxRows -= n;
    },
    insertColumnsAfter(after, n) { this.maxCols += n; },
    getSheetId: () => gid,
    getMaxRows() { return this.maxRows; },
    insertRowsAfter(after, n) { this.maxRows += n; },
    setFrozenRows(n) { this.frozen = n; },
    getLastRow: () => data.length,
    clear: () => { data.length = 0; sheet.colors = []; },
    appendRow: (r) => { data.push(r.slice()); },
    getRange: (row, col, nr = 1, nc = 1) => ({
      getValues() {
        stats.reads++;
        // Ô trống trả về "" như Sheet thật
        return data.slice(row - 1, row - 1 + nr).map(r => Array.from({ length: nc }, (_, j) => (r[col - 1 + j] === undefined ? '' : r[col - 1 + j])));
      },
      setValues(v) {
        stats.writes++; stats.cellsWritten += nr * nc;
        if (v.length !== nr || v.some(x => x.length !== nc)) throw new Error('kích thước sai');
        if (row - 1 + nr > sheet.maxRows || col - 1 + nc > sheet.maxCols) throw new Error('ngoài phạm vi sheet');
        v.forEach((r, i) => {
          if (!data[row - 1 + i]) data[row - 1 + i] = ['', '', '', '', '', '', ''];
          r.forEach((c, j) => { data[row - 1 + i][col - 1 + j] = c; });
        });
      },
      setFontWeight() {}, setNumberFormat() {}, setFontColors() {},
      setBackgrounds(v) {
        if (v.length !== nr || v.some(x => x.length !== nc)) throw new Error('kích thước màu sai');
        v.forEach((r, i) => { sheet.colors[row - 1 + i] = r; });
      }
    })
  };
  return sheet;
}

// options.formatDate: thay giờ cố định bằng giờ thật; options.exportStatus(): mã HTTP khi xuất file
function makeGas(sheets, options = {}) {
  const props = {};
  const fetches = [];
  const nameOf = (sheet) => Object.keys(sheets).find(n => sheets[n] === sheet);
  // Sheet biết tên mình để đổi tên, sao chép như Sheet thật
  const attach = (sheet) => Object.assign(sheet, {
    setName(n) {
      if (sheets[n]) throw new Error('trùng tên sheet ' + n);
      const old = nameOf(sheet); delete sheets[old]; sheets[n] = sheet; return sheet;
    },
    copyTo() {
      const copy = attach(makeSheet(sheet.data, nextGid++));
      copy.colors = sheet.colors.slice(); copy.maxRows = sheet.maxRows; copy.maxCols = sheet.maxCols;
      sheets['Bản sao của ' + nameOf(sheet)] = copy;
      return copy;
    }
  });
  Object.values(sheets).forEach(attach);
  const spreadsheet = {
    getSheetByName: (n) => sheets[n] || null,
    insertSheet: (n, i) => { sheets[n] = attach(makeSheet([], nextGid++)); sheets[n].insertedAt = i; return sheets[n]; },
    deleteSheet: (sheet) => { delete sheets[nameOf(sheet)]; },
    setActiveSheet: (sheet) => { spreadsheet.active = sheet; },
    moveActiveSheet: (pos) => {
      const name = nameOf(spreadsheet.active);
      const rest = Object.entries(sheets).filter(([n]) => n !== name);
      rest.splice(pos - 1, 0, [name, spreadsheet.active]);
      Object.keys(sheets).forEach(n => delete sheets[n]);
      rest.forEach(([n, x]) => { sheets[n] = x; });
    },
    getNumSheets: () => Object.keys(sheets).length,
    getId: () => 'SHEETID', getName: () => 'Kho Google Sheet'
  };
  const ctx = {
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet, flush() {} },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    ContentService: { MimeType: { JSON: 'json' }, createTextOutput: (t) => ({ text: t, setMimeType() { return this; } }) },
    Utilities: {
      formatDate: options.formatDate || ((d, tz, f) => f.length > 12 ? '2026-10-29 10:00:00' : '10:00 29/10'),
      base64Encode: (bytes) => Buffer.from(bytes).toString('base64')
    },
    PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => (k in props ? props[k] : null), getProperties: () => ({ ...props }), setProperty: (k, v) => { props[k] = v; } }) },
    ScriptApp: { getOAuthToken: () => 'TOKEN' },
    UrlFetchApp: {
      fetch: (url, opt) => {
        fetches.push({ url, opt });
        return { getResponseCode: () => (options.exportStatus ? options.exportStatus() : 200), getBlob: () => ({ getBytes: () => [80, 75, 3, 4] }) };
      }
    },
    console
  };
  vm.createContext(ctx);
  vm.runInContext(code, ctx);
  return { ctx, props, fetches };
}

module.exports = { makeSheet, makeGas };
