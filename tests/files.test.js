// Hai loại hàng 進貨 và 退貨: mỗi loại một sheet, nạp và xuất riêng, nhân viên lên kệ chung.
// admin/index.html chạy với apps-script/Code.gs thật trên Google Sheet giả, đọc và ghi file Excel thật.
// Chạy: cd tests && npm install && node files.test.js
const ExcelJS = require('exceljs');
const { makeSheet, makeGas } = require('./gas');
const { makeDom, helpers, check, tick, finish } = require('./helpers');

const IN = '進貨', OUT = '退貨', OLD = '工作表1';
const HEADER = ['進倉單號', '貨主單號', '料號', '數量', '儲位', '人員', '時間'];
const YELLOW = '#FFFF00';
const solid = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
const j = JSON.stringify;

// File Excel của đối tác. Dòng có mark = true thì tô vàng.
async function excel(name, qtyTitle, rows) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet đối tác');
  ws.addRow(['進倉單號', '貨主單號', '料號', qtyTitle, '儲位']);
  rows.forEach(([inbound, box, sku, qty, mark]) => {
    const row = ws.addRow([inbound, box, sku, qty, null]);
    if (mark) for (let c = 1; c <= 5; c++) row.getCell(c).fill = solid;
  });
  const bytes = Buffer.from(await wb.xlsx.writeBuffer());
  return { name, arrayBuffer: async () => bytes };
}

function makeBackend(sheets = {}) {
  const gas = makeGas(sheets);
  const b = { sheets, props: gas.props, ctx: gas.ctx };
  b.rows = (name) => (sheets[name] ? sheets[name].data.slice(1) : []);
  b.post = (req) => JSON.parse(gas.ctx.doPost({ postData: { contents: JSON.stringify(req) } }).text);
  b.admin = (req) => b.post({ pin: '1234', ...req });
  b.fetch = async (url, opts) => {
    const req = JSON.parse(opts.body);
    const body = b.post(req);
    if (req.action === 'exportSheet' && body.base64) {
      // Google xuất sheet có gid trong link. Cố tình để các sheet khác đứng trước để chắc là app tự bỏ đi.
      const gid = Number(gas.fetches[gas.fetches.length - 1].url.split('gid=')[1]);
      const wb = new ExcelJS.Workbook();
      Object.entries(sheets).sort(([, x], [, y]) => (x.getSheetId() === gid) - (y.getSheetId() === gid)).forEach(([name, sheet]) => {
        const ws = wb.addWorksheet(name);
        sheet.data.forEach((r, i) => {
          const row = ws.addRow(r);
          (sheet.colors[i] || []).forEach((color, c) => { if (color.toUpperCase() === YELLOW) row.getCell(c + 1).fill = solid; });
        });
      });
      body.base64 = Buffer.from(await wb.xlsx.writeBuffer()).toString('base64');
    }
    return { ok: true, status: 200, json: async () => body };
  };
  b.lift = (boxId, bin, operator, expectBin = '') => b.post({ action: 'updateBatch', items: [{ boxId, bin, operator, expectBin }] }).results[0].success;
  return b;
}

const IN_FILE = '1209進貨.xlsx', OUT_FILE = '1210退貨.xlsx';
const inRows = [['A1', 'IDAF1', 'S-1', 10, true], ['A1', 'IDAF1', 'S-2', 5], ['A2', 'IDAF2', 'S-3', 1]];
const outRows = [['A9', ' H261', 'R-1', 1], ['A9', 'H261', 'R-2', 2, true], [null, 'H262', 'R-3', 3], [null, 'H263', 'R-4', 4]];

async function openPage(s) {
  const dm = makeDom({ page: 'admin/index.html', seed: false, server: s, pin: '1234', hash: '#file' });
  const h = helpers(dm);
  h.w.ExcelJS = ExcelJS;
  let name = null, blob = null;
  h.w.URL.createObjectURL = (x) => { blob = x; return 'blob:x'; };
  h.w.URL.revokeObjectURL = () => {};
  h.w.HTMLAnchorElement.prototype.click = function() { name = this.download; };
  h.w.HTMLInputElement.prototype.click = function() {};
  await tick(100);
  h.until = async (fn) => { for (let i = 0; i < 80 && !fn(); i++) await tick(25); };
  h.card = (kind) => h.$('pgFile').querySelector(`[data-kind="${kind}"]`);
  h.btn = (kind, act) => h.card(kind).querySelector(`[data-act="${act}"]`);
  h.text = (kind) => h.card(kind).textContent.replace(/\s+/g, ' ');
  h.choose = (kind, file) => { h.btn(kind, 'import').click(); h.g('handleExcelUpload')({ target: { files: [file], value: 'x' } }); };
  // Bấm nút trong hộp thoại, chờ hộp kết quả rồi đóng lại
  h.ok = async (label) => {
    h.dlgBtn(label).click();
    await h.until(h.modalOpen);
    await tick(80);
    const t = h.$('dlgTitle').textContent + ' | ' + h.$('dlgBody').textContent;
    h.dlgBtn('Đã hiểu').click();
    return t;
  };
  h.download = async (kind) => {
    name = blob = null;
    h.btn(kind, 'export').click();
    await h.until(() => blob || h.modalOpen());
    await tick(30);
    if (!blob) return { name: null, rows: [] };
    const bytes = await new Promise((res) => { const fr = new h.w.FileReader(); fr.onload = () => res(Buffer.from(fr.result)); fr.readAsArrayBuffer(blob); });
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(bytes);
    const ws = wb.worksheets[0];
    const rows = [];
    ws.eachRow((r) => rows.push([1, 2, 3, 4, 5, 6, 7].map(c => r.getCell(c).value)));
    return { name, rows, ws, sheets: wb.worksheets.length };
  };
  return { dm, h };
}

async function twoSheets() {
  const fileIn = await excel(IN_FILE, '數量', inRows);
  const fileOut = await excel(OUT_FILE, '刷取數量', outRows);
  const s = makeBackend();
  const { dm, h } = await openPage(s);
  const reload = async () => { h.g('loadData()'); await tick(80); };
  check('chưa nạp gì: mỗi loại hàng có nút nạp riêng, chưa có nút xuất', [IN, OUT].every(k =>
    h.btn(k, 'import').textContent.includes('Nạp file ' + k) && !h.btn(k, 'import').disabled && !h.btn(k, 'export') && !h.btn(k, 'clear')));

  h.choose(IN, fileIn);
  check('hỏi lại đúng loại hàng và tên file', h.$('dlgTitle').textContent === 'Nạp file 進貨?' && h.$('dlgBody').textContent.includes(IN_FILE) && !h.$('dlgBody').textContent.includes('⚠️'));
  let msg = await h.ok('Nạp file');
  check('nạp 進貨: vào đúng sheet 進貨', msg.includes('3 dòng vào sheet 進貨') && s.sheets[IN].data[0].join() === HEADER.join()
    && s.rows(IN).map(r => r[1]).join() === 'IDAF1,IDAF1,IDAF2' && s.rows(OUT).length === 0, msg);
  check('lên kệ 進貨 khi chưa có 退貨', s.lift('IDAF1', 'S10000001', 'HUY'));

  h.choose(OUT, fileOut); await h.ok('Nạp file');
  check('nạp 退貨 giữa chừng: vào sheet riêng, 進貨 còn nguyên kệ đã lưu', s.rows(OUT).map(r => r[1]).join() === 'H261,H261,H262,H263'
    && s.rows(IN)[0].slice(4, 6).join() === 'S10000001,HUY' && s.rows(IN).length === 3);

  const snap = s.post({ action: 'bins' });
  check('máy nhân viên: thấy chung cả hai loại và tên hai file', snap.boxes.map(b => b[0]).join() === 'IDAF1,IDAF2,H261,H262,H263' && snap.rows === 7 && snap.fileName === `${IN_FILE} + ${OUT_FILE}`, j(snap));
  const batch = s.post({ action: 'updateBatch', items: [{ boxId: 'H261', bin: 'S15000001', operator: 'AN', expectBin: '' }, { boxId: 'IDAF2', bin: 'S10000002', operator: 'HUY', expectBin: '' }] });
  check('lưu một lượt hai thùng khác loại: mỗi thùng ghi vào đúng sheet của nó', batch.results.every(r => r.success)
    && s.rows(OUT).map(r => r[4]).join() === 'S15000001,S15000001,,' && s.rows(IN).map(r => r[4]).join() === 'S10000001,S10000001,S10000002');
  const at = (id) => s.post({ action: 'checkBox', boxId: id });
  check('mở thùng: hỏi được vị trí ở cả hai sheet', at('h261').bin === 'S15000001' && at('IDAF2').bin === 'S10000002' && !at('X').found);
  check('nhật ký: ghi đúng file của từng loại', s.sheets['Nhật ký'].data.slice(1).map(r => r[2] + r[8]).join() === `IDAF1${IN_FILE},H261${OUT_FILE},IDAF2${IN_FILE}`);

  await reload();
  check('thẻ: tiến độ riêng từng loại', h.text(IN).includes('2 / 2 thùng ✅') && h.text(OUT).includes('1 / 3 thùng · còn 2'), h.text(IN) + h.text(OUT));

  check('thẻ: tổng số hộp giày riêng từng loại', h.text(IN).includes('Tổng 16 hộp giày · đã lên kệ 16') && h.text(OUT).includes('Tổng 10 hộp giày · đã lên kệ 3'), h.text(OUT));

  let f = await h.download(IN);
  check('xuất 進貨: đúng tên, chỉ có dòng 進貨, đủ vị trí kệ', f.name === IN_FILE && f.sheets === 1 && j(f.rows) === j([
    ['進倉單號', '貨主單號', '料號', '數量', '儲位', null, null],
    ['A1', 'IDAF1', 'S-1', 10, 'S10000001', null, null],
    ['A1', 'IDAF1', 'S-2', 5, 'S10000001', null, null],
    ['A2', 'IDAF2', 'S-3', 1, 'S10000002', null, null]]), f.name + j(f.rows));
  f = await h.download(OUT);
  check('xuất 退貨: đúng tên, chỉ có dòng 退貨, thùng chưa lên thì ô kệ trống', f.name === OUT_FILE && f.sheets === 1
    && j(f.rows.slice(1).map(r => [r[1], r[2], r[3], r[4] || ''])) === j([['H261', 'R-1', 1, 'S15000001'], ['H261', 'R-2', 2, 'S15000001'], ['H262', 'R-3', 3, ''], ['H263', 'R-4', 4, '']]), j(f.rows));
  check('xuất 退貨: giữ màu, kẻ viền, căn giữa, dòng cao 25', ['A2', 'A3', 'A4'].map(c => ((f.ws.getCell(c).fill || {}).fgColor || {}).argb === 'FFFFFF00').join() === 'false,true,false'
    && [1, 2, 3, 4, 5].every(r => f.ws.getRow(r).height === 25 && f.ws.getRow(r).getCell(5).border.top && f.ws.getRow(r).getCell(5).alignment.horizontal === 'center'));

  // Nạp nhầm
  h.choose(IN, fileOut);
  check('chọn file 退貨 ở nút 進貨: cảnh báo ngay', h.$('dlgBody').textContent.includes('Tên file ghi 退貨, nhưng bạn đang nạp vào 進貨') && h.$('dlgBody').textContent.includes('2/2 thùng'));
  msg = await h.ok('Nạp file');
  check('cố nạp nhầm: server từ chối, dữ liệu còn nguyên', msg.includes('3 thùng trong file này đang nằm ở sheet 退貨') && s.rows(IN).length === 3 && s.rows(IN)[2][4] === 'S10000002', msg);
  h.choose(IN, await excel('trong.xlsx', '數量', [])); msg = await h.ok('Nạp file');
  check('file trống: không xoá dữ liệu đang có', msg.includes('không có dữ liệu') && s.rows(IN).length === 3, msg);
  h.choose(OUT, { name: 'hong.xlsx', arrayBuffer: async () => Buffer.from('không phải excel') }); msg = await h.ok('Nạp file');
  check('file hỏng: báo lỗi, mở lại nút', msg.includes('Lỗi nạp file') && s.rows(OUT).length === 4 && !h.btn(OUT, 'import').disabled, msg);

  // Quản lý sửa trên hai sheet
  const swap = s.admin({ action: 'adminEdit', type: 'swap', boxId: 'IDAF2', expectBin: 'S10000002', otherId: 'H261', otherExpectBin: 'S15000001', reason: 'Lẫn', blame: '' });
  check('đổi chỗ hai thùng khác loại', swap.success && s.rows(IN)[2][4] === 'S15000001' && s.rows(OUT)[0][4] === 'S10000002' && s.rows(OUT)[1][4] === 'S10000002', j(swap));
  const undo = s.admin({ action: 'adminUndo', id: swap.id });
  check('hoàn tác: trả lại đúng ở cả hai sheet', undo.success && s.rows(IN)[2][4] === 'S10000002' && s.rows(OUT)[1][4] === 'S15000001', j(undo));
  const editOut = s.admin({ action: 'adminEdit', type: 'clear', boxId: 'H261', expectBin: 'S15000001', reason: 'Sai', blame: 'AN' }).id;
  const editIn = s.admin({ action: 'adminEdit', type: 'bin', boxId: 'IDAF2', bin: 'S10000022', expectBin: 'S10000002', reason: 'Sai', blame: 'HUY' }).id;
  await reload();

  // Nạp lại 退貨: chỉ đợt 退貨 bắt đầu lại
  h.choose(OUT, fileOut);
  check('nạp lại: nói rõ chỉ thay loại này', h.$('dlgBody').textContent.includes('Dữ liệu 退貨 cũ sẽ bị thay thế. 進貨 không bị đụng tới.'));
  await h.ok('Nạp file');
  const stat = s.admin({ action: 'stats', range: 'batch' });
  check('thống kê đợt hàng: 退貨 nạp lại thì tính lại, 進貨 vẫn giữ', stat.rows.length > 0 && stat.rows.every(r => r[2].startsWith('IDAF')) && stat.rows.some(r => r[1] === 'HUY'), j(stat.rows.map(r => r[1] + r[2])));
  const edits = s.admin({ action: 'recentEdits' }).edits.map(e => e.id);
  check('các lần sửa gần đây: chỉ còn của đợt đang có', edits.includes(editIn) && !edits.includes(editOut));
  check('hoàn tác: 退貨 đã nạp lại thì không, 進貨 vẫn được', !s.admin({ action: 'adminUndo', id: editOut }).success && s.rows(OUT).every(r => !r[4])
    && s.admin({ action: 'adminUndo', id: editIn }).success && s.rows(IN)[2][4] === 'S10000002');

  // Dọn trống
  h.btn(OUT, 'clear').click();
  check('dọn trống: cảnh báo còn thùng chưa lên kệ', h.$('dlgBody').textContent.includes('Còn 3 thùng chưa lên kệ') && h.$('dlgBody').textContent.includes('xuất file trước'));
  h.dlgBtn('Huỷ').click(); await tick(30);
  check('dọn trống: bấm Huỷ thì không xoá', s.rows(OUT).length === 4);
  h.btn(OUT, 'clear').click(); h.dlgBtn('Dọn trống').click(); await tick(150);
  check('dọn trống: chỉ xoá loại đó, sheet và tiêu đề vẫn còn', s.sheets[OUT].data.length === 1 && s.rows(IN).length === 3 && h.text(OUT).includes('Chưa có dữ liệu')
    && !h.btn(OUT, 'export') && s.post({ action: 'bins' }).fileName === IN_FILE, h.text(OUT));
  dm.window.close();
}

// Đợt đang làm dở trên sheet gộp 工作表1: tự tách, không mất kệ
function splitOld() {
  const line = (r, bin) => [r[0] || '', r[1].trim(), r[2], r[3], bin, bin ? 'HUY' : '', bin ? '2026-12-11 09:00:00' : ''];
  const mixed = () => {
    const x = makeSheet([HEADER, ...inRows.map(r => line(r, 'S10000001')), ...outRows.map(r => line(r, '')), line(['A5', 'IDAF9', 'S-9', 1], '')], 5);
    x.colors[1] = Array(5).fill(YELLOW); x.colors[5] = Array(5).fill(YELLOW);
    x.maxRows = x.data.length;   // Sheet vừa khít dữ liệu
    return x;
  };
  const names = (s) => Object.keys(s.sheets).join();

  const s = makeBackend({ [OLD]: mixed(), 'Nhật ký': makeSheet([['x']], 6) });
  s.props.IMPORT_FILE_NAME = IN_FILE; s.props.IMPORT_AT = '5';
  const load = s.post({ action: 'load' });
  check('tự tách sheet gộp: 進貨, 退貨 đứng đầu, bản gộp giữ lại', names(s).startsWith(`${IN},${OUT},`) && Object.keys(s.sheets).sort().join() === [IN, OUT, 'Bản gộp cũ', 'Nhật ký'].sort().join(), names(s));
  check('tách: đúng dòng, đúng thứ tự, kể cả dòng nằm xen', s.rows(IN).map(r => r[1]).join() === 'IDAF1,IDAF1,IDAF2,IDAF9' && s.rows(OUT).map(r => r[1]).join() === 'H261,H261,H262,H263');
  check('tách: giữ kệ, người, giờ', s.rows(IN)[0].slice(4).join() === 'S10000001,HUY,2026-12-11 09:00:00' && s.rows(IN)[3][4] === '');
  check('tách: giữ màu', s.sheets[IN].colors[1] && s.sheets[IN].colors[1][0] === YELLOW && s.sheets[OUT].colors[2][0] === YELLOW && !s.sheets[OUT].colors[1]);
  check('tách: tên file và mốc đợt hàng', load.kinds.map(k => k.name + k.fileName + k.importAt).join() === '進貨1209進貨.xlsx5,退貨1209退貨.xlsx5' && load.items.length === 8, j(load.kinds));
  s.lift('H262', 'S15000002', 'AN');
  s.post({ action: 'load' });
  check('chỉ tách một lần, sau đó lưu vào sheet mới, bản gộp không đổi', Object.keys(s.sheets).length === 4 && s.rows(OUT)[2][4] === 'S15000002'
    && s.rows('Bản gộp cũ').length === 8 && s.rows('Bản gộp cũ')[5][4] === '');

  // Lỗi giữa chừng: vẫn chạy trên sheet gộp, lần sau tách tiếp
  const s2 = makeBackend({ [OLD]: mixed() });
  s2.props.IMPORT_FILE_NAME = IN_FILE;
  const real = s2.ctx.keepKind_;
  s2.ctx.keepKind_ = (x, ret) => { if (ret) throw new Error('Google chậm'); return real(x, ret); };
  const err = console.error; console.error = () => {};
  check('tách bị lỗi: nhân viên vẫn lưu được như cũ', s2.lift('H261', 'S15000009', 'AN') && s2.rows(OLD)[3][4] === 'S15000009' && s2.post({ action: 'load' }).items.length === 8);
  console.error = err; s2.ctx.keepKind_ = real;
  s2.post({ action: 'bins' });
  check('lần gọi sau: tách xong, có cả kệ vừa lưu, không còn bản dở', Object.keys(s2.sheets).sort().join() === [IN, OUT, 'Bản gộp cũ', 'Nhật ký'].sort().join() && s2.rows(OUT)[0][4] === 'S15000009', names(s2));

  // Đã có sẵn sheet trùng tên: không xoá mất
  const s3 = makeBackend({ [IN]: makeSheet([['của tôi']], 9), [OLD]: mixed() });
  s3.post({ action: 'load' });
  check('đã có sheet tên 進貨: đổi tên sheet đó, không ghi đè', s3.sheets['進貨 (cũ)'].data[0][0] === 'của tôi' && s3.rows(IN).length === 4);

  const s4 = makeBackend({ [OLD]: makeSheet([HEADER, ...inRows.map(r => line(r, ''))], 5) });
  s4.props.IMPORT_FILE_NAME = IN_FILE;
  check('sheet gộp chỉ có 進貨: 退貨 trống', s4.post({ action: 'load' }).fileName === IN_FILE && s4.rows(OUT).length === 0 && s4.sheets[OUT].data[0].join() === HEADER.join());
}

function serverRules() {
  const s = makeBackend();
  const imp = (kind, values, pin = '1234') => s.post({ action: 'importSheet', pin, kind, payload: { fileName: 'x.xlsx', values } });
  const one = [['A', 'B', 'C', 1, '']];
  check('không có PIN: không nạp, dọn, xuất được', !imp(IN, one, 'x').success && ['clearSheet', 'exportSheet'].every(a => s.post({ action: a, kind: IN, pin: 'x' }).message.includes('PIN')));
  check('không rõ loại hàng: từ chối', !imp('Nhật ký', one).success && !s.admin({ action: 'clearSheet', kind: 'Nhật ký' }).success && !s.sheets['Nhật ký']);
  const big = []; for (let i = 0; i < 2092; i++) big.push(['A', 'H26' + i, 'S', 1, '']);
  check('file dài hơn số dòng sẵn có của Sheet: vẫn nạp đủ', imp(OUT, big).count === 2092 && s.rows(OUT).length === 2092);
  imp(OUT, [['A', 'H1', 'S', 1, '']]);
  check('nạp file ngắn hơn: không còn dòng cũ sót lại', s.rows(OUT).length === 1);
  check('trang quản trị bản cũ: không xoá được dữ liệu, được nhắc tải lại', ['import', 'exportFile', 'exportUrl'].every(a => /Tải lại trang/.test(s.admin({ action: a, payload: { values: [] } }).message)) && s.rows(OUT).length === 1);
}

(async () => {
  await twoSheets();
  splitOld();
  serverRules();
  finish();
})().catch(e => { console.error(e); process.exit(1); });
