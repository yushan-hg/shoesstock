// Chạy thử apps-script/Code.gs với Google Sheet giả (không đụng Sheet thật)
// Chạy: node tests/server.test.js
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const code = fs.readFileSync(path.join(__dirname, '..', 'apps-script', 'Code.gs'), 'utf8');

function makeSheet(rows, gid = 0) {
  const data = rows.map(r => r.slice());
  const stats = { reads: 0, writes: 0, cellsWritten: 0 };
  return {
    stats, data, maxRows: 1000, frozen: 0,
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

const header = ['進倉單號', '貨主單號', '料號', '數量', '儲位', '人員', '時間'];
const sheet = makeSheet([header,
  ['IN1', 'BOX1', 'S1', 5, '', '', ''],
  ['IN1', 'BOX1', 'S2', 2, '', '', ''],
  ['IN2', 'BOX2', 'S3', 1, 'S10111111', 'OLD', '2026-10-01 01:00:00'],
  ['IN3', 'BOX3', 'S4', 1, '', '', ''],
  ['IN1', 'BOX1', 'S5', 1, '', '', ''],   // BOX1 không liền nhau
  ['IN4', 'BOX4', 'S6', 1, 'S15000001', 'A', '2026-10-01 02:00:00'],
]);
const sheets = { '工作表1': sheet };
const spreadsheet = {
  getSheetByName: (n) => sheets[n] || null,
  insertSheet: (n, i) => { sheets[n] = makeSheet([], 777); sheets[n].insertedAt = i; return sheets[n]; },
  getNumSheets: () => Object.keys(sheets).length,
  getId: () => 'SHEETID', getName: () => 'Kho Google Sheet'
};
const props = {};
const fetches = [];
let exportStatus = 200;
const ctx = {
  SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet },
  LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
  ContentService: { MimeType: { JSON: 'json' }, createTextOutput: (t) => ({ text: t, setMimeType() { return this; } }) },
  Utilities: {
    formatDate: (d, tz, f) => f.length > 12 ? '2026-10-29 10:00:00' : '10:00 29/10',
    base64Encode: (bytes) => Buffer.from(bytes).toString('base64')
  },
  PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => (k in props ? props[k] : null), setProperty: (k, v) => { props[k] = v; } }) },
  ScriptApp: { getOAuthToken: () => 'TOKEN' },
  UrlFetchApp: {
    fetch: (url, opt) => {
      fetches.push({ url, opt });
      return { getResponseCode: () => exportStatus, getBlob: () => ({ getBytes: () => [80, 75, 3, 4] }) };
    }
  },
  console
};
vm.createContext(ctx);
vm.runInContext(code, ctx);

let fails = 0;
const check = (n, ok, x = '') => { console.log((ok ? 'PASS ' : 'FAIL ') + n + (x !== '' ? '  ' + x : '')); if (!ok) fails++; };
const j = JSON.stringify;
const save = (it) => ctx.updateLocations([it])[0];

// ---- Lưu cơ bản ----
let r = ctx.updateLocation('box1', 's15222222', 'SON', false);
check('lưu 1 thùng (không liền dòng)', r.success && r.count === 3, j(r));
check('ghi đúng 3 dòng của BOX1', [1, 2, 5].every(i => sheet.data[i][4] === 'S15222222' && sheet.data[i][5] === 'SON'));
check('không đụng dòng khác', sheet.data[3][4] === 'S10111111' && sheet.data[4][4] === '');
check('chỉ ghi 3 cột x 3 dòng', sheet.stats.cellsWritten === 9, sheet.stats.cellsWritten);

r = ctx.updateLocation('BOX2', 'S15333333', 'SON', false);
check('máy cũ, không force: báo trùng', !r.success && r.isAlreadySaved && r.existingBin === 'S10111111' && r.existingUser === 'OLD', j(r));
r = ctx.updateLocation('BOX2', 'S15333333', 'SON', true);
check('máy cũ, force: ghi đè (giữ tương thích)', r.success && sheet.data[3][4] === 'S15333333');
r = ctx.updateLocation('NOPE', 'S15333333', 'SON', false);
check('không có mã thùng', !r.success && /Không tìm thấy/.test(r.message));

// ---- Chống ghi đè bằng expectBin ----
r = save({ boxId: 'BOX3', bin: 'S15444444', operator: 'A', expectBin: '' });
check('expectBin rỗng + thùng trống: lưu', r.success && sheet.data[4][4] === 'S15444444');
r = save({ boxId: 'BOX3', bin: 'S15555555', operator: 'B', expectBin: '' });
check('expectBin rỗng nhưng đã có người lưu: báo trùng', r.isAlreadySaved && r.existingBin === 'S15444444' && r.existingUser === 'A', j(r));
r = save({ boxId: 'BOX4', bin: 'S15000002', operator: 'B', forceOverwrite: true, expectBin: 'S15000001' });
check('chuyển kệ, vị trí cũ khớp: ghi', r.success && sheet.data[6][4] === 'S15000002');
r = save({ boxId: 'BOX4', bin: 'S15000003', operator: 'C', forceOverwrite: true, expectBin: 'S15000001' });
check('chuyển kệ, người khác đã đổi trước: KHÔNG ghi đè', r.isAlreadySaved && r.existingBin === 'S15000002' && sheet.data[6][4] === 'S15000002', j(r));
sheet.data[6][4] = ''; sheet.data[6][5] = '';
r = save({ boxId: 'BOX4', bin: 'S15000004', operator: 'C', forceOverwrite: true, expectBin: 'S15000002' });
check('chuyển kệ, kệ cũ vừa bị xoá tay: báo', r.isAlreadySaved && r.existingBin === '' && /xoá/.test(r.message), j(r));

// ---- Lô ----
const res = ctx.updateLocations([
  { boxId: 'BOX4', bin: 'S15666666', operator: 'A', expectBin: '' },
  { boxId: 'BOX4', bin: 'S15777777', operator: 'B', expectBin: '' },
  { boxId: 'BOX4', bin: 'S15888888', operator: 'C', expectBin: 'S15666666' },
  { boxId: '', bin: 'S15', operator: 'C' }
]);
check('lô: thùng đầu lưu được', res[0].success);
check('lô: cùng thùng lần 2 thấy trùng', res[1].isAlreadySaved && res[1].existingBin === 'S15666666', j(res[1]));
check('lô: lần 3 khớp vị trí cũ thì ghi', res[2].success && sheet.data[6][4] === 'S15888888' && sheet.data[6][5] === 'C');
check('lô: dữ liệu rỗng báo lỗi', !res[3].success);

// ---- Đọc nhanh vị trí kệ ----
const snap = ctx.getBinsSnapshot();
const box = (id) => snap.boxes.find(b => b[0] === id);
check('bins: mỗi thùng 1 dòng', snap.success && snap.rows === 6 && snap.boxes.length === 4, j(snap));
check('bins: đúng kệ/người/giờ', j(box('BOX1')) === j(['BOX1', 'S15222222', 'SON', '10:00 29/10']) && box('BOX4')[1] === 'S15888888');
let c = ctx.checkBox('box3');
check('checkBox: thùng đã lên kệ', c.success && c.found && c.bin === 'S15444444' && c.operator === 'A' && c.updatedTime === '10:00 29/10', j(c));
c = ctx.checkBox('NOPE');
check('checkBox: không có thùng', c.success && c.found === false);

// ---- Tên file: chưa nạp lần nào thì xuất theo tên Google Sheet ----
let ex = ctx.exportFile();
check('xuất file: chưa nạp thì lấy tên Google Sheet', ex.success && ex.fileName === 'Kho Google Sheet.xlsx', JSON.stringify(ex));
check('xuất file: tải bản xlsx của chính Sheet, kèm quyền', fetches[0].url.includes('/d/SHEETID/export?format=xlsx') && fetches[0].opt.headers.Authorization === 'Bearer TOKEN');
check('xuất file: trả nội dung file (base64)', ex.base64 === Buffer.from([80, 75, 3, 4]).toString('base64'));

// ---- Nạp file: giữ tên ----
r = ctx.importDataWithStyles({ values: [['IN9', 'BOXZ', 'S9', 3, '']], bgColors: [], fontColors: [], fileName: ' Lên kệ 02-12.xls ' });
check('nạp file: thành công', r.success && r.count === 1);
check('nạp file: lưu tên file', props.IMPORT_FILE_NAME === 'Lên kệ 02-12.xls');
const loaded = ctx.loadAllWarehouseData();
check('tải dữ liệu: trả tên file', loaded.fileName === 'Lên kệ 02-12.xls' && loaded.items.length === 1 && loaded.items[0].boxId === 'BOXZ');
check('bins: trả tên file', ctx.getBinsSnapshot().fileName === 'Lên kệ 02-12.xls');
ex = ctx.exportFile();
check('xuất file: đúng tên đã nạp, đuôi .xlsx', ex.fileName === 'Lên kệ 02-12.xlsx', ex.fileName);
ctx.importDataWithStyles({ values: [['IN9', 'BOXZ', 'S9', 3, '']], fileName: 'Kho T12.xlsx' });
check('xuất file: tên .xlsx giữ nguyên', ctx.exportFile().fileName === 'Kho T12.xlsx');

// ---- Google chưa cho tải (chưa cấp quyền): vẫn trả link cũ ----
exportStatus = 401;
ex = ctx.exportFile();
check('xuất file lỗi quyền: trả link Google để vẫn tải được', ex.success && !ex.base64 && /export\?format=xlsx/.test(ex.url), JSON.stringify(ex));

check('xuất file: chỉ lấy sheet dữ liệu (gid), không kèm Nhật ký', /&gid=0$/.test(ex.url), ex.url);

// ================= Theo dõi nhân viên =================
const post = (body) => JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify(body) } }).text);
const MIN = 60000;

// ---- Danh sách nhân viên ----
r = post({ action: 'setEmployees', pin: 'sai', names: ['A'] });
check('nhân viên: sai PIN thì không sửa được', !r.success && !props.EMPLOYEES);
r = post({ action: 'setEmployees', pin: '1234', names: [' sơn ', 'HUY', 'So\u031b\u006e', 'huy', '', '=an', 'Lê   Na'] });
check('nhân viên: in hoa, bỏ trùng (cả dấu gõ kiểu khác), bỏ dòng trống', j(r.employees) === j(['AN', 'HUY', 'LÊ NA', 'SƠN']), j(r.employees));
check('nhân viên: máy nhận danh sách khi tải dữ liệu', j(post({ action: 'load' }).employees) === j(r.employees));

// ---- Nhật ký ----
delete sheets['Nhật ký'];
r = post({ action: 'import', pin: '1234', payload: { fileName: 'Đợt 1.xlsx', values: [
  ['IN1', 'A1', 'S1', 5, ''], ['IN1', 'A1', 'S2', 7, ''], ['IN1', 'A2', 'S3', 4, ''], ['IN2', 'A3', 'S4', 9, '']] } });
const t0 = Date.now();
r = post({ action: 'updateBatch', items: [
  { boxId: 'A1', bin: 'S10000001', operator: 'huy', expectBin: '', ageMs: 10 * MIN },
  { boxId: 'A2', bin: 'S15000002', operator: 'SƠN', expectBin: '', ageMs: 5 * MIN },
  { boxId: 'A3', bin: 'S15000003', operator: 'SƠN', expectBin: 'S99' }] });
const log = sheets['Nhật ký'];
check('nhật ký: tự tạo sheet ở cuối, có tiêu đề', log && log.insertedAt === 1 && log.frozen === 1 && log.data[0][1] === 'Nhân viên');
check('nhật ký: chỉ ghi lần lưu thành công', r.results[0].success && r.results[1].success && !r.results[2].success && log.data.length === 3, log.data.length);
const L = log.data[1];
check('nhật ký: đủ người, thùng, đơn, tổng hộp, kệ, khu, file', j(L.slice(1, 9)) === j(['HUY', 'A1', 'IN1', 12, '', 'S10000001', 'S10', 'Đợt 1.xlsx']), j(L));
check('nhật ký: giờ là lúc bấm Lưu, không phải lúc lên Sheet', Math.abs(t0 - 10 * MIN - new Date(L[0]).getTime()) < 2000 && new Date(L[9]).getTime() >= t0 - 5);
post({ action: 'updateBatch', items: [{ boxId: 'A1', bin: 'S10000009', operator: 'SƠN', expectBin: 'S10000001' }] });
check('nhật ký: chuyển kệ ghi dòng mới, dòng của người đầu vẫn còn', log.data.length === 4 && log.data[3][5] === 'S10000001' && log.data[1][1] === 'HUY');
post({ action: 'updateBatch', items: [{ boxId: 'A1', bin: 'S10000009', operator: 'SƠN', expectBin: 'S10000009' }] });
check('nhật ký: lưu lại đúng kệ cũ thì không ghi', log.data.length === 4);
r = post({ action: 'updateBatch', items: [{ boxId: 'A1', bin: 'S10000009', operator: 'SƠN', expectBin: 'S10000001' }] });
check('nhật ký: gửi lại sau mất mạng không bị ghi 2 lần', r.results[0].isAlreadySaved && log.data.length === 4);
post({ action: 'updateLocation', boxId: 'A3', bin: 'L10000003', operator: 'HUY', expectBin: '', ageMs: -5 });
check('nhật ký: lưu lẻ cũng ghi, tuổi âm coi như vừa bấm', log.data.length === 5 && log.data[4][7] === 'L10' && Math.abs(new Date(log.data[4][0]).getTime() - Date.now()) < 2000);

// ---- Thống kê ----
check('thống kê: cần PIN', !post({ action: 'stats', pin: '', range: 'batch' }).success);
r = post({ action: 'stats', pin: '1234', from: t0 - 60 * MIN });
check('thống kê: theo giờ, sắp theo lúc bấm', r.success && r.rows.length === 4 && r.rows.every((x, i) => !i || x[0] >= r.rows[i - 1][0]), j(r.rows));
check('thống kê: dòng gọn [giờ, người, thùng, hộp, kệ cũ, kệ mới]', j(r.rows[0].slice(1)) === j(['HUY', 'A1', 12, '', 'S10000001']));
r = post({ action: 'stats', pin: '1234', from: t0 - 60 * MIN, to: t0 - 2 * MIN });
check('thống kê ngày cũ: báo thùng bị chuyển kệ sau đó', r.rows.length === 2 && r.laterMoves.A1 && r.laterMoves.A1[1] === 'SƠN' && r.laterMoves.A1[2] === 'S10000009' && !r.laterMoves.A2, j(r.laterMoves));

// Nạp đợt mới: nhật ký còn nguyên, thống kê đợt bắt đầu lại
props.IMPORT_AT = String(Date.now() + 1);
check('đợt mới: thống kê đợt bắt đầu từ 0, nhật ký cũ còn nguyên', post({ action: 'stats', pin: '1234', range: 'batch' }).rows.length === 0 && log.data.length === 5);
post({ action: 'import', pin: '1234', payload: { fileName: 'Đợt 2.xlsx', values: [['IN9', 'B1', 'S1', 1, '']] } });
check('nạp file: không xoá nhật ký, ghi mốc đợt hàng', sheets['Nhật ký'].data.length === 5 && Math.abs(Number(props.IMPORT_AT) - Date.now()) < 2000);

// Nhật ký dài: đọc theo khúc từ dưới lên, dừng sớm
const base = Date.now() - 100 * 24 * 60 * MIN;
const big = [log.data[0]];
for (let i = 0; i < 12000; i++) { const d = new Date(base + i * 10 * MIN); big.push([d, 'HUY', 'X' + i, 'IN', 1, '', 'S10000001', 'S10', '', d]); }
log.data.length = 0; big.forEach(x => log.data.push(x));
log.stats.reads = 0;
r = post({ action: 'stats', pin: '1234', from: base + 11990 * 10 * MIN });
check('nhật ký dài: lấy đúng phần cuối, chỉ đọc 1 khúc', r.rows.length === 10 && log.stats.reads === 2, `${r.rows.length} dòng, ${log.stats.reads} lần đọc`);
r = post({ action: 'stats', pin: '1234', from: base });
check('nhật ký dài: đọc đủ qua nhiều khúc', r.rows.length === 12000 && !r.truncated, r.rows.length);
log.maxRows = log.data.length;
post({ action: 'updateBatch', items: [{ boxId: 'B1', bin: 'S10000001', operator: 'AN', expectBin: '' }] });
check('nhật ký đầy: tự thêm dòng', log.maxRows > 12001 && log.data[log.data.length - 1][1] === 'AN', log.maxRows);

// Ghi nhật ký hỏng thì vẫn lên kệ được
const keepErr = console.error; console.error = () => {};
log.getLastRow = () => { throw new Error('hỏng'); };
r = post({ action: 'updateBatch', items: [{ boxId: 'B1', bin: 'S10000002', operator: 'AN', expectBin: 'S10000001' }] });
console.error = keepErr;
check('ghi nhật ký lỗi: vẫn lên kệ được', r.results[0].success && sheet.data[1][4] === 'S10000002');

console.log(fails ? `${fails} FAIL` : 'ALL PASS');
process.exit(fails ? 1 : 0);
