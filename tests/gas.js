// Chạy apps-script/Code.gs với Google Sheet giả, dùng chung cho server.test.js và edit.test.js
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const code = fs.readFileSync(path.join(__dirname, '..', 'apps-script', 'Code.gs'), 'utf8');

function makeSheet(rows, gid = 0) {
  const data = rows.map(r => r.slice());
  const stats = { reads: 0, writes: 0, cellsWritten: 0 };
  return {
    stats, data, maxRows: 1000, frozen: 0, maxCols: 26,
    getMaxColumns() { return this.maxCols; },
    insertColumnsAfter(after, n) { this.maxCols += n; },
    getSheetId: () => gid,
    getMaxRows() { return this.maxRows; },
    insertRowsAfter(after, n) { this.maxRows += n; },
    setFrozenRows(n) { this.frozen = n; },
    getLastRow: () => data.length,
    clear: () => { data.length = 0; },
    appendRow: (r) => { data.push(r.slice()); },
    getRange: (row, col, nr = 1, nc = 1) => ({
      getValues() { stats.reads++; return data.slice(row - 1, row - 1 + nr).map(r => r.slice(col - 1, col - 1 + nc)); },
      setValues(v) {
        stats.writes++; stats.cellsWritten += nr * nc;
        if (v.length !== nr || v.some(x => x.length !== nc)) throw new Error('kích thước sai');
        v.forEach((r, i) => {
          if (!data[row - 1 + i]) data[row - 1 + i] = ['', '', '', '', '', '', ''];
          r.forEach((c, j) => { data[row - 1 + i][col - 1 + j] = c; });
        });
      },
      setFontWeight() {}, setBackgrounds() {}, setFontColors() {}, setNumberFormat() {}
    })
  };
}

// options.formatDate: thay giờ cố định bằng giờ thật; options.exportStatus(): mã HTTP khi xuất file
function makeGas(sheets, options = {}) {
  const props = {};
  const fetches = [];
  const spreadsheet = {
    getSheetByName: (n) => sheets[n] || null,
    insertSheet: (n, i) => { sheets[n] = makeSheet([], 777); sheets[n].insertedAt = i; return sheets[n]; },
    getNumSheets: () => Object.keys(sheets).length,
    getId: () => 'SHEETID', getName: () => 'Kho Google Sheet'
  };
  const ctx = {
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    ContentService: { MimeType: { JSON: 'json' }, createTextOutput: (t) => ({ text: t, setMimeType() { return this; } }) },
    Utilities: {
      formatDate: options.formatDate || ((d, tz, f) => f.length > 12 ? '2026-10-29 10:00:00' : '10:00 29/10'),
      base64Encode: (bytes) => Buffer.from(bytes).toString('base64')
    },
    PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => (k in props ? props[k] : null), setProperty: (k, v) => { props[k] = v; } }) },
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
