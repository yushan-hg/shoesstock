// Server giả và trình duyệt giả (jsdom) dùng chung cho ui.test.js và admin.test.js
const path = require('path');
const fs = require('fs');
const { JSDOM } = require('jsdom');

const ROOT = path.join(__dirname, '..');
const read = (f) => fs.readFileSync(path.join(ROOT, f), 'utf8');
// jsdom không tải file ngoài: nhét common.js vào thẳng trang
const loadPage = (file) => read(file).replace(/<script src="(\.\.\/)?common\.js\?v=\w+"><\/script>/, () => '<script>' + read('common.js') + '</script>');

const ITEMS = () => [
  { inboundNo: 'IN1', boxId: 'IDAF261015A4', sku: 'S1', qty: 5, bin: 'S10111111', operator: 'OLD', updatedTime: '01:00 01/10' },
  { inboundNo: 'IN1', boxId: 'IDAF261015A4', sku: 'S1b', qty: 2, bin: 'S10111111', operator: 'OLD', updatedTime: '01:00 01/10' },
  { inboundNo: 'IN2', boxId: 'IDAF261015A40', sku: 'S2', qty: 3, bin: '', operator: '', updatedTime: '' },
  { inboundNo: 'IN3', boxId: 'IDAF261015B7', sku: 'S3', qty: 1, bin: '', operator: '', updatedTime: '' },
  { inboundNo: 'IN4', boxId: 'IDAF261015C9', sku: 'S4', qty: 1, bin: '', operator: '', updatedTime: '' }
];

// Server giả có trạng thái, xử lý chống ghi đè giống apps-script/Code.gs.
// down = mất mạng; legacy = Apps Script bản cũ (chưa có updateBatch/bins/checkBox/expectBin);
// noRealtime = có updateBatch nhưng chưa có bins/checkBox; hold(action) = giữ phản hồi lại để thử tình huống chạy đua
function makeServer() {
  const st = { calls: [], down: false, legacy: false, noRealtime: false, fail: null, held: {}, items: ITEMS(), fileName: '', employees: [], log: [], later: [], importAt: 0, pin: '9999' };
  st.current = (id) => {
    const rows = st.items.filter(i => i.boxId === id);
    const r = rows.find(x => x.bin) || rows[0];
    return r ? { bin: r.bin, operator: r.operator, updatedTime: r.updatedTime } : null;
  };
  st.set = (id, bin, op) => st.items.filter(i => i.boxId === id).forEach(i => { i.bin = bin; i.operator = op; i.updatedTime = '10:00 29/10'; });
  st.one = (it) => {
    if (st.fail) return st.fail(it);
    const cur = st.current(it.boxId);
    if (!cur) return { success: false, message: 'Không tìm thấy mã thùng để cập nhật!' };
    const hasExpect = !st.legacy && it.expectBin !== undefined && it.expectBin !== null;
    if (hasExpect || !it.forceOverwrite) {
      if (cur.bin !== (hasExpect ? it.expectBin : '')) return { success: false, isAlreadySaved: true, existingBin: cur.bin, existingUser: cur.operator };
    }
    if (cur.bin !== it.bin) {
      const qty = st.items.filter(i => i.boxId === it.boxId).reduce((a, i) => a + i.qty, 0);
      st.log.push([Date.now() - (it.ageMs || 0), it.operator, it.boxId, qty, cur.bin, it.bin]);
    }
    st.set(it.boxId, it.bin, it.operator);
    return { success: true, count: 1, nowStr: '10:00 29/10' };
  };
  st.answer = (req) => {
    const nope = { success: false, message: 'Action không hợp lệ: ' + req.action };
    switch (req.action) {
      case 'load': return st.legacy ? { success: true, items: st.items.map(x => ({ ...x })) } : { success: true, items: st.items.map(x => ({ k: 0, ...x })), fileName: st.fileName, employees: st.employees, kinds: [{ name: '進貨', fileName: st.fileName, importAt: st.importAt }, { name: '退貨', fileName: '', importAt: 0 }] };
      case 'importSheet': {
        if (st.legacy) return nope;
        st.fileName = req.payload.fileName;
        st.items = req.payload.values.map(v => ({ inboundNo: v[0], boxId: v[1], sku: v[2], qty: v[3], bin: v[4], operator: '', updatedTime: '' }));
        return { success: true, count: st.items.length };
      }
      case 'exportSheet':
        return st.legacy ? nope : { sheetName: '工作表1', success: true, fileName: st.fileName.replace(/\.(xlsx|xls)$/i, '') + '.xlsx', base64: st.exportB64 || 'UEsDBA==' };
      case 'setEmployees':
        if (st.legacy) return nope;
        st.employees = req.names.slice().sort();
        return { success: true, employees: st.employees };
      case 'stats': {
        if (st.legacy) return nope;
        if (req.pin !== st.pin) return { success: false, message: 'Sai mã PIN Admin!' };
        const from = req.range === 'batch' ? st.importAt : req.from;
        const to = req.to || Infinity;
        return { success: true, now: Date.now(), from, fileName: st.fileName, logStart: st.logStart === undefined ? (st.log[0] || [0])[0] : st.logStart,
          rows: st.log.filter(r => r[0] >= from && r[0] < to).sort((a, b) => a[0] - b[0]), later: st.later, truncated: false };
      }
      case 'boxHistory': {
        if (st.legacy) return nope;
        if (req.pin !== st.pin) return { success: false, message: 'Sai mã PIN Admin!' };
        const c = st.current(req.boxId);
        if (!c) return { success: true, found: false };
        return { success: true, found: true, now: Date.now(), box: { boxId: req.boxId, mixed: false, ...c }, log: st.log.filter(r => r[2] === req.boxId) };
      }
      case 'adminEdit': {
        if (st.legacy) return nope;
        if (req.pin !== st.pin) return { success: false, message: 'Sai mã PIN Admin!' };
        const state = (id) => ({ boxId: id, mixed: false, ...st.current(id) });
        const stale = [[req.boxId, req.expectBin], [req.otherId, req.otherExpectBin]].find(([id, bin]) => id && st.current(id).bin !== bin);
        if (stale) return { success: false, conflict: true, box: state(stale[0]), message: 'Thùng ' + stale[0] + ' vừa có thay đổi.' };
        const put = (id, bin, op, label, blame, newName) => {
          const c = st.current(id);
          st.log.push([Date.now(), 'QUẢN LÝ', id, 1, c.bin, bin, label, blame, newName, req.reason, st.log.length + 2]);
          st.items.filter(i => i.boxId === id).forEach(i => { i.bin = bin; i.operator = op; if (!bin) i.updatedTime = ''; });
        };
        const cur = st.current(req.boxId);
        if (req.type === 'bin') put(req.boxId, req.bin, cur.operator, 'Sửa kệ', req.blame, '');
        if (req.type === 'clear') put(req.boxId, '', '', 'Bỏ lên kệ', req.blame, '');
        if (req.type === 'operator') put(req.boxId, cur.bin, req.operator, 'Đổi người', req.blame, req.operator);
        if (req.type === 'swap') {
          const o = st.current(req.otherId);
          put(req.boxId, o.bin, cur.operator, 'Đổi chỗ', req.blame, '');
          put(req.otherId, cur.bin, o.operator, 'Đổi chỗ', '', '');
        }
        return { success: true, logged: !st.logBroken, box: state(req.boxId), other: req.otherId ? state(req.otherId) : null };
      }
      case 'verifyPin': return { success: req.pin === st.pin };
      case 'updateBatch': return st.legacy ? nope : { success: true, results: req.items.map(st.one) };
      case 'updateLocation': return st.one(req);
      case 'checkBox': {
        if (st.legacy || st.noRealtime) return nope;
        const c = st.current(req.boxId);
        return c ? { success: true, found: true, ...c } : { success: true, found: false };
      }
      case 'bins': {
        if (st.legacy || st.noRealtime) return nope;
        const ids = [...new Set(st.items.map(i => i.boxId))];
        return { success: true, rows: st.items.length, fileName: st.fileName, employees: st.employees, boxes: ids.map(id => { const c = st.current(id); return [id, c.bin, c.operator, c.updatedTime]; }) };
      }
    }
  };
  st.fetch = async (url, opts) => {
    const req = JSON.parse(opts.body);
    st.calls.push(req);
    if (st.down) throw new Error('Failed to fetch');
    if (st.held[req.action]) {
      // Server đọc dữ liệu ngay lúc nhận, nhưng phản hồi về máy chậm
      const body = st.answer(req);
      await new Promise(r => { st.held[req.action] = r; });
      return { ok: true, status: 200, json: async () => body };
    }
    const body = st.answer(req);
    return { ok: true, status: 200, json: async () => body };
  };
  st.hold = (action) => { st.held[action] = true; };
  st.release = (action) => { const r = st.held[action]; delete st.held[action]; if (typeof r === 'function') r(); };
  return st;
}

// page: 'index.html' hoặc 'admin/index.html'; pin: PIN còn giữ trong tab (trang quản trị)
function makeDom({ page = 'index.html', hash = '', pin = '', seed = true, floor = '2', outbox = null, server, media = null }) {
  return new JSDOM(loadPage(page), {
    url: 'https://example.test/' + page.replace('index.html', '') + hash,
    runScripts: 'dangerously',
    pretendToBeVisual: true,
    beforeParse(win) {
      if (seed) {
        win.localStorage.setItem('WAREHOUSE_OPERATOR', 'TEST');
        win.localStorage.setItem('WAREHOUSE_FLOOR', floor);
      }
      if (pin) win.sessionStorage.setItem('WAREHOUSE_ADMIN_PIN', pin);
      if (outbox) win.localStorage.setItem('WAREHOUSE_OUTBOX', JSON.stringify(outbox));
      win.scrollTo = () => {};
      win.HTMLElement.prototype.scrollIntoView = function() {};
      win.fetch = server.fetch;
      if (media) win.matchMedia = () => media;   // jsdom không có matchMedia: không truyền vào = điện thoại
    }
  });
}

let fails = 0;
const check = (name, ok, extra = '') => { console.log((ok ? 'PASS ' : 'FAIL ') + name + (extra !== '' ? '  ' + extra : '')); if (!ok) fails++; };
const finish = () => { console.log(fails ? `${fails} FAIL` : 'ALL PASS'); process.exit(fails ? 1 : 0); };
const tick = (ms = 30) => new Promise(r => setTimeout(r, ms));

function helpers(dom) {
  const w = dom.window, d = w.document;
  const $ = (id) => d.getElementById(id);
  return {
    w, d, $,
    g: (e) => w.eval(e),
    modalOpen: () => !$('dlg').hidden,
    dlgBtn: (label) => [...$('dlgActions').querySelectorAll('button')].find(b => b.textContent === label),
    key: (k) => d.body.dispatchEvent(new w.KeyboardEvent('keydown', { key: k, bubbles: true })),
    typeBox: (v) => { $('boxInput').value = v; $('boxInput').dispatchEvent(new w.Event('input')); },
    enterBox: () => $('boxInput').dispatchEvent(new w.KeyboardEvent('keydown', { key: 'Enter', bubbles: true })),
    typeBin: (s) => { $('binInput').value = s; $('binInput').dispatchEvent(new w.Event('input')); },
    binEnter: () => $('binInput').dispatchEvent(new w.KeyboardEvent('keydown', { key: 'Enter', bubbles: true })),
    stored: () => JSON.parse(w.localStorage.getItem('WAREHOUSE_OUTBOX') || '[]'),
    recentStatus: (id) => { const r = w.eval('recent').find(x => x.boxId === id); return r && r.status; }
  };
}

module.exports = { ROOT, makeServer, makeDom, helpers, check, tick, finish };
