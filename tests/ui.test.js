// Chạy thử index.html trong jsdom với server giả (không gọi Apps Script thật)
// Chạy: cd tests && npm install && node ui.test.js
const path = require('path');
const fs = require('fs');
const { JSDOM } = require('jsdom');
const ExcelJS = require('exceljs');

const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');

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
  const st = { calls: [], down: false, legacy: false, noRealtime: false, fail: null, held: {}, items: ITEMS(), fileName: '', employees: [], log: [], laterMoves: {}, importAt: 0 };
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
      case 'load': return st.legacy ? { success: true, items: st.items.map(x => ({ ...x })) } : { success: true, items: st.items.map(x => ({ ...x })), fileName: st.fileName, employees: st.employees };
      case 'import':
        st.fileName = req.payload.fileName || '';
        st.items = req.payload.values.map(v => ({ inboundNo: v[0], boxId: v[1], sku: v[2], qty: v[3], bin: v[4], operator: '', updatedTime: '' }));
        return { success: true, count: req.payload.values.length };
      case 'exportFile':
        return st.legacy ? nope : { success: true, fileName: st.fileName.replace(/\.(xlsx|xls)$/i, '') + '.xlsx', base64: st.exportB64 || 'UEsDBA==' };
      case 'setEmployees':
        if (st.legacy) return nope;
        st.employees = req.names.slice().sort();
        return { success: true, employees: st.employees };
      case 'stats': {
        if (st.legacy) return nope;
        if (req.pin !== '9999') return { success: false, message: 'Sai mã PIN Admin!' };
        const from = req.range === 'batch' ? st.importAt : req.from;
        const to = req.to || Infinity;
        return { success: true, now: Date.now(), from, fileName: st.fileName, logStart: st.logStart === undefined ? (st.log[0] || [0])[0] : st.logStart,
          rows: st.log.filter(r => r[0] >= from && r[0] < to).sort((a, b) => a[0] - b[0]), laterMoves: st.laterMoves, truncated: false };
      }
      case 'exportUrl': return { success: true, url: 'https://docs.google.com/spreadsheets/d/X/export?format=xlsx' };
      case 'verifyPin': return { success: req.pin === '9999' };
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

function makeDom({ seed = true, floor = '2', outbox = null, server, media = null }) {
  return new JSDOM(html, {
    url: 'https://example.test/',
    runScripts: 'dangerously',
    pretendToBeVisual: true,
    beforeParse(win) {
      if (seed) {
        win.localStorage.setItem('WAREHOUSE_OPERATOR', 'TEST');
        win.localStorage.setItem('WAREHOUSE_FLOOR', floor);
      }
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

(async () => {
  // ================= Lần đầu mở =================
  {
    const server = makeServer();
    const dom = makeDom({ seed: false, server }); const { d, g, $ } = helpers(dom);
    await tick(50);
    check('lần đầu: hiện màn thiết lập', !$('setup').hidden && $('setupGo').disabled);
    $('setupName').value = 'hoang'; $('setupName').dispatchEvent(new dom.window.Event('input'));
    g('pickFloor(2)'); g('saveSetup()');
    check('lưu thiết lập + đổi màu tầng', $('setup').hidden && $('hdrOp').textContent === 'HOANG' && d.body.dataset.floor === '2'
      && $('themeColor').getAttribute('content') === '#7c3aed');
    dom.window.close();
  }

  // ================= Luồng chính =================
  const server = makeServer();
  const dom = makeDom({ server });
  const { d, g, $, modalOpen, dlgBtn, key, typeBox, enterBox, typeBin, binEnter, stored, recentStatus } = helpers(dom);
  await tick(60);
  check('tải dữ liệu: 4 thùng, tiến độ 1/4', Object.keys(g('BOX_MAP')).length === 4 && /1<\/b> \/ 4/.test($('progText').innerHTML));

  // ---- Tìm thùng ----
  typeBox('zz');
  check('gõ sai: báo dưới ô, không bật hộp thoại', !$('scanHint').hidden && !modalOpen());
  typeBox('A4');
  const rows = [...$('results').querySelectorAll('.row')];
  check('gõ A4: A4 (khớp đuôi) lên đầu + nhãn Enter', rows.length === 2 && rows[0].dataset.id === 'IDAF261015A4' && rows[0].classList.contains('row-best'));
  enterBox();
  check('gõ đuôi "A4" + Enter: chọn luôn A4', !$('viewBox').hidden && $('bxId').textContent === 'IDAF261015A4');
  check('mã hàng hiện sẵn', $('bxSkus').querySelectorAll('.sku').length === 2 && $('bxSkuCount').textContent === '2');
  g('backToScan()');
  typeBox('IDAF2610'); enterBox();
  check('Enter khi nhiều kết quả không rõ: chưa chọn', $('viewBox').hidden);

  // ---- Lưu thùng chưa lên kệ: xong ngay, không chờ server ----
  server.hold('updateBatch');
  typeBox('B7'); enterBox();
  check('chọn thùng: con trỏ vào ô kệ (bàn phím tự bật)', d.activeElement === $('binInput'));
  typeBin('12a3-456');
  check('lọc ký tự lạ, đủ 6 số: nút Lưu sáng', g('digits') === '123456' && !$('btnSave').disabled);
  $('btnSave').click();
  check('lưu: về bước 1 ngay, không chờ server', !$('viewScan').hidden && d.activeElement === $('boxInput'));
  check('lưu: bộ nhớ + tiến độ cập nhật ngay', g(`BOX_MAP['IDAF261015B7'].bin`) === 'S15123456' && /2<\/b> \/ 4/.test($('progText').innerHTML));
  check('lưu: hàng chờ lưu trong máy, vị trí cũ = trống', stored().length === 1 && stored()[0].prevBin === '');
  check('lưu: thanh trạng thái "đang lưu"', /Đang lưu 1 thùng/.test($('syncText').textContent));
  await tick(20);
  const sentB7 = server.calls.filter(c => c.action === 'updateBatch').pop();
  check('lưu: gửi expectBin = "" (chỉ ghi khi Sheet còn trống)', sentB7 && sentB7.items[0].expectBin === '');
  server.release('updateBatch'); await tick(60);
  check('server xong: hàng chờ rỗng, ✓', stored().length === 0 && recentStatus('IDAF261015B7') === 'saved');
  check('server xong: Sheet có vị trí mới', server.current('IDAF261015B7').bin === 'S15123456');

  // ---- Mở thùng: hỏi Sheet vị trí mới nhất ----
  server.set('IDAF261015C9', 'S15999999', 'KHAC');   // người khác vừa lưu, máy này chưa biết
  check('trước khi mở: máy chưa biết', g(`BOX_MAP['IDAF261015C9'].bin`) === '');
  typeBox('C9'); enterBox();
  check('mở thùng: gọi checkBox', server.calls.some(c => c.action === 'checkBox' && c.boxId === 'IDAF261015C9'));
  await tick(40);
  check('mở thùng: thẻ tự đổi sang "Đã lên kệ" + cảnh báo', $('bxState').textContent.includes('S15999999') && $('bxState').textContent.includes('Vừa có người khác'));
  check('mở thùng: ẩn ô nhập kệ, phải bấm chuyển', $('binPanel').hidden && !$('btnMove').hidden);
  g('backToScan()');

  // ---- Tự cập nhật định kỳ ----
  server.set('IDAF261015A40', 'S15777000', 'KHAC');
  typeBox('A4');   // đang xem danh sách
  g('pollBins()'); await tick(40);
  check('cập nhật định kỳ: thấy người khác vừa lưu', g(`BOX_MAP['IDAF261015A40'].bin`) === 'S15777000');
  check('cập nhật định kỳ: tiến độ + danh sách tự đổi', /4<\/b> \/ 4/.test($('progText').innerHTML) && $('results').textContent.includes('S15777000'));
  check('cập nhật định kỳ: giờ cập nhật trên thanh trạng thái', /cập nhật/.test($('syncText').textContent));
  g('backToScan()');

  // ---- Dữ liệu cũ về muộn không đè lên vị trí vừa lưu ----
  server.hold('bins');
  g('pollBins()'); await tick(20);        // server đọc ngay: B7 = S15123456
  typeBox('B7'); enterBox(); $('btnMove').click(); typeBin('654321'); binEnter(); await tick(60);
  check('lưu lại B7 xong trước khi dữ liệu định kỳ về', server.current('IDAF261015B7').bin === 'S15654321' && stored().length === 0);
  server.release('bins'); await tick(40);
  check('dữ liệu định kỳ cũ hơn bị bỏ qua', g(`BOX_MAP['IDAF261015B7'].bin`) === 'S15654321');

  // ---- Chuyển kệ: người khác đổi trước thì không ghi đè ----
  typeBox('A4'); enterBox(); await tick(40);
  check('đã lên kệ: ẩn ô nhập kệ, hiện vị trí cũ', $('binPanel').hidden && $('bxState').textContent.includes('S10111111'));
  key('1');
  check('chưa bấm chuyển: phím bị bỏ qua', g('digits') === '');
  $('btnMove').click();
  check('bấm chuyển kệ: con trỏ vào ô kệ', d.activeElement === $('binInput'));
  server.set('IDAF261015A4', 'S10999999', 'KHAC');   // người khác đổi trong lúc mình đang gõ
  typeBin('222222'); binEnter(); await tick(60);
  const moveCall = server.calls.filter(c => c.action === 'updateBatch').pop();
  check('chuyển kệ: gửi expectBin = vị trí cũ mình thấy', moveCall.items[0].expectBin === 'S10111111');
  check('chuyển kệ: KHÔNG ghi đè người khác', server.current('IDAF261015A4').bin === 'S10999999');
  check('chuyển kệ: máy lấy lại vị trí server + hỏi đổi', g(`BOX_MAP['IDAF261015A4'].bin`) === 'S10999999' && modalOpen() && $('dlgBody').textContent.includes('S10999999'));
  check('chuyển kệ: vừa lưu đánh dấu !', recentStatus('IDAF261015A4') === 'conflict');
  dlgBtn('Đổi kệ').click(); await tick(60);
  const resaveCall = server.calls.filter(c => c.action === 'updateBatch').pop();
  check('Đổi kệ: gửi lại với vị trí mới nhất', resaveCall.items[0].expectBin === 'S10999999' && server.current('IDAF261015A4').bin === 'S15222222');

  // ---- Mất mạng, lưu lại cùng thùng 2 lần khi chưa gửi được ----
  server.down = true;
  typeBox('C9'); enterBox(); await tick(30);
  $('btnMove').click(); typeBin('111111'); binEnter(); await tick(40);
  check('mất mạng: không bật hộp thoại, hàng chờ giữ trong máy', !modalOpen() && stored().length === 1);
  check('mất mạng: báo trên thanh trạng thái', $('sync').dataset.s === 'err' && /1 thùng chờ lưu/.test($('syncText').textContent));
  typeBox('C9'); enterBox(); await tick(30);
  $('btnMove').click(); typeBin('333333'); binEnter(); await tick(40);
  check('lưu lại khi chưa gửi: giữ vị trí cũ thật trên Sheet', stored().length === 1 && stored()[0].bin === 'S15333333' && stored()[0].prevBin === 'S15999999', JSON.stringify(stored()[0]));
  server.down = false;
  dom.window.dispatchEvent(new dom.window.Event('online')); await tick(80);
  check('có mạng lại: tự gửi, Sheet đúng vị trí mới nhất', stored().length === 0 && server.current('IDAF261015C9').bin === 'S15333333');

  // ---- Lỗi server thật (không phải mất mạng): hoàn lại vị trí cũ ----
  server.fail = () => ({ success: false, message: 'Không tìm thấy mã thùng để cập nhật!' });
  typeBox('C9'); enterBox(); await tick(30);
  $('btnMove').click(); typeBin('888888'); binEnter(); await tick(60);
  check('lỗi server: hoàn lại vị trí cũ + báo lỗi', g(`BOX_MAP['IDAF261015C9'].bin`) === 'S15333333' && modalOpen() && recentStatus('IDAF261015C9') === 'failed');
  dlgBtn('Đã hiểu').click();
  server.fail = null;

  // ---- Súng quét mã kệ ----
  typeBox('A40'); enterBox(); await tick(30); $('btnMove').click(); $('binInput').blur();
  for (const c of 'S10123456') key(c);
  check('quét mã kệ sai tầng: cảnh báo', modalOpen() && $('dlgTitle').textContent === 'Sai khu vực');
  dlgBtn('Đã hiểu').click();
  $('binInput').blur();
  for (const c of 'S15123456') key(c);
  check('quét mã kệ đúng tầng: lấy 6 số', g('digits') === '123456');
  g('backToScan()');

  // ---- Nạp file mới trên Sheet: tự tải lại ----
  server.items.push({ inboundNo: 'IN9', boxId: 'IDAF261015Z1', sku: 'S9', qty: 1, bin: '', operator: '', updatedTime: '' });
  g('pollBins()'); await tick(80);
  check('có thùng mới trên Sheet: tự tải lại toàn bộ', !!g(`BOX_MAP['IDAF261015Z1']`) && server.calls.filter(c => c.action === 'load').length === 2);

  // ---- Menu + PIN ----
  g('openMenu()');
  [...$('menuBody').querySelectorAll('.menu-item')].find(b => b.textContent.includes('Mở quản trị')).click();
  $('dlgInput').value = '1111'; dlgBtn('Mở khoá').click(); await tick();
  check('PIN sai: báo lỗi', modalOpen() && $('dlgTitle').textContent === 'Sai mã PIN');
  dlgBtn('Đã hiểu').click();
  g('askPin()'); $('dlgInput').value = '9999'; dlgBtn('Mở khoá').click(); await tick();
  check('PIN đúng: hiện nạp/xuất file', $('menuBody').textContent.includes('Nạp file') && $('menuBody').textContent.includes('Xuất file'));
  g('closeMenu()');

  // ---- Chống chèn HTML ----
  g(`buildCache([{inboundNo:'<img src=x onerror=alert(1)>', boxId:'XSS1', sku:'<b>x</b>', qty:1, bin:'', operator:'', updatedTime:''}])`);
  typeBox('XSS');
  check('dữ liệu có thẻ HTML hiển thị dạng chữ', !$('results').querySelector('img') && $('results').innerHTML.includes('&lt;img'));
  dom.window.close();

  // ================= Mở lại app khi hàng chờ còn sót =================
  {
    const server2 = makeServer(); server2.down = true;
    const left = [{ boxId: 'IDAF261015A40', bin: 'S15444444', operator: 'TEST', force: false, prevBin: '', prevOperator: '', prevTime: '', at: Date.now() }];
    const dom2 = makeDom({ outbox: left, server: server2 });
    const h = helpers(dom2);
    await tick(60);
    check('mở lại: hiện thùng chờ lưu trong vừa lưu', h.recentStatus('IDAF261015A40') === 'pending' && !h.$('recentWrap').hidden);
    server2.down = false;
    h.g('syncTap()'); await tick(100);
    check('mở lại: dữ liệu tải về vẫn giữ vị trí chờ lưu', h.g(`BOX_MAP['IDAF261015A40'].bin`) === 'S15444444');
    check('mở lại: gửi xong hàng chờ', h.stored().length === 0 && server2.current('IDAF261015A40').bin === 'S15444444');
    dom2.window.close();
  }

  // ================= Thùng chưa lên kệ + cần kiểm tra =================
  {
    const s = makeServer();
    s.items.push(
      { inboundNo: 'IN5', boxId: 'IDAF261015D1', sku: 'S5', qty: 1, bin: 'S15000001', operator: 'A', updatedTime: '' },
      { inboundNo: 'IN5', boxId: 'IDAF261015D1', sku: 'S5b', qty: 1, bin: '', operator: '', updatedTime: '' },   // dòng lệch
      { inboundNo: 'IN6', boxId: 'IDAF261015E2', sku: 'S6', qty: 1, bin: 'S1500', operator: 'A', updatedTime: '' }  // sai định dạng
    );
    const dm = makeDom({ server: s }); const h = helpers(dm);
    await tick(60);
    check('tiến độ có nút "Còn N ›"', /Còn 3/.test(h.$('progPct').textContent));
    const loadsBefore = s.calls.filter(c => c.action === 'load').length;
    h.d.querySelector('.prog').click(); await tick(60);
    check('chạm tiến độ: mở danh sách + tải lại dữ liệu', !h.$('viewMissing').hidden && h.$('viewScan').hidden
      && s.calls.filter(c => c.action === 'load').length === loadsBefore + 1);
    check('đếm đúng: còn 3 / 6', /Còn 3 \/ 6/.test(h.$('missSub').textContent), h.$('missSub').textContent);
    const ids = () => [...h.$('missList').querySelectorAll('.row')].map(r => r.dataset.id);
    check('liệt kê đúng thùng chưa lên kệ', JSON.stringify(ids()) === JSON.stringify(['IDAF261015A40', 'IDAF261015B7', 'IDAF261015C9']), ids().join(','));
    const heads = [...h.$('missList').querySelectorAll('.grp-head')].map(g => [...g.children].map(c => c.textContent).join(' ')).join('|');
    check('nhóm theo đơn nhập', heads === 'IN2 1 thùng|IN3 1 thùng|IN4 1 thùng', heads);
    const checkText = h.$('missCheck').textContent;
    check('cần kiểm tra: kệ sai định dạng', checkText.includes('IDAF261015E2') && checkText.includes('sai định dạng'));
    check('cần kiểm tra: các dòng lệch nhau', checkText.includes('IDAF261015D1') && checkText.includes('khác nhau'));
    check('cần kiểm tra: thùng bình thường không bị liệt kê', !checkText.includes('IDAF261015A4 '));

    // Chạm thùng -> lên kệ -> lưu xong quay lại danh sách
    h.$('missList').querySelector('.row[data-id="IDAF261015B7"]').click();
    check('chạm thùng: mở màn lên kệ, nút quay lại về danh sách', !h.$('viewBox').hidden && h.$('btnBack').textContent.includes('Danh sách chưa lên kệ')
      && h.d.activeElement === h.$('binInput'));
    h.$('btnBack').click();
    check('nút quay lại: về danh sách', !h.$('viewMissing').hidden && h.$('viewBox').hidden);
    h.$('missList').querySelector('.row[data-id="IDAF261015B7"]').click();
    h.typeBin('505050'); h.binEnter(); await tick(60);
    check('lưu xong: quay lại danh sách, thùng biến mất', !h.$('viewMissing').hidden && !ids().includes('IDAF261015B7') && /Còn 2 \/ 6/.test(h.$('missSub').textContent));
    check('lưu xong: Sheet có vị trí', s.current('IDAF261015B7').bin === 'S15505050');

    // Lưu lỗi -> hiện trong cần kiểm tra
    s.fail = () => ({ success: false, message: 'Lỗi giả' });
    h.$('missList').querySelector('.row[data-id="IDAF261015C9"]').click();
    h.typeBin('606060'); h.binEnter(); await tick(60);
    h.dlgBtn('Đã hiểu').click();
    check('lưu lỗi: thùng quay lại danh sách + vào cần kiểm tra', ids().includes('IDAF261015C9') && h.$('missCheck').textContent.includes('chưa được trên máy này'),
      ids().join(',') + ' / ' + h.$('missCheck').textContent.replace(/\s+/g, ' ') + ' / missing hidden:' + h.$('viewMissing').hidden + ' box hidden:' + h.$('viewBox').hidden);
    s.fail = null;

    // Gửi danh sách (điện thoại có bảng chia sẻ)
    let shared = null;
    Object.defineProperty(h.w.navigator, 'share', { configurable: true, value: async (d) => { shared = d.text; } });
    h.$('btnShare').click(); await tick(20);
    check('gửi danh sách: nội dung đủ', shared && /Thùng chưa lên kệ: 2\/6/.test(shared) && shared.includes('IN2 (1): IDAF261015A40')
      && shared.includes('Cần kiểm tra: 3') && shared.includes('IDAF261015E2: Vị trí kệ "S1500" sai định dạng'), shared);
    check('gửi danh sách: nút báo đã gửi', h.$('btnShare').textContent.includes('Đã gửi'));

    // Menu cũng mở được danh sách
    h.$('viewMissing').querySelector('.back').click();
    check('quay lại quét thùng', !h.$('viewScan').hidden && h.$('viewMissing').hidden);
    h.g('openMenu()');
    const mi = [...h.$('menuBody').querySelectorAll('.menu-item')].find(b => b.textContent.includes('Thùng chưa lên kệ'));
    check('menu có mục Thùng chưa lên kệ', !!mi && /Còn 2 thùng/.test(mi.textContent));
    mi.click(); await tick(60);
    check('menu: mở danh sách', !h.$('viewMissing').hidden && h.$('menu').hidden);

    // Làm xong hết
    ['IDAF261015A40', 'IDAF261015C9', 'IDAF261015D1', 'IDAF261015E2'].forEach((id, i) => s.set(id, 'S1570000' + i, 'X'));
    h.g('loadData(true)'); await tick(60);
    check('hết thùng + hết lỗi: báo hoàn tất', h.$('missList').textContent.includes('Tất cả thùng đã lên kệ'));
    check('lỗi đã sửa thì biến khỏi cần kiểm tra', !h.$('missCheck').textContent.includes('IDAF261015E2') && !h.$('missCheck').textContent.includes('IDAF261015D1'));
    dm.window.close();
  }

  // ================= Tên file đã nạp =================
  {
    const s = makeServer(); s.fileName = 'Lên kệ 02-12.xlsx';
    const df = makeDom({ server: s }); const h = helpers(df);
    let downloaded = null;
    let downloadedBlob = null;
    h.w.URL.createObjectURL = (b) => { downloadedBlob = b; return 'blob:x'; };
    h.w.URL.revokeObjectURL = () => {};
    h.w.HTMLAnchorElement.prototype.click = function() { downloaded = this.download; };
    h.w.ExcelJS = ExcelJS;   // trên web thật thì tải từ CDN
    await tick(60);
    check('tên file: hiện trên màn chính', !h.$('fileName').hidden && h.$('fileName').textContent === '📄 Lên kệ 02-12.xlsx');
    check('tên file: có trong danh sách gửi Zalo', h.g('missingText()').startsWith('File: Lên kệ 02-12.xlsx\n'));
    h.g('askPin()'); h.$('dlgInput').value = '9999'; h.dlgBtn('Mở khoá').click(); await tick();
    check('menu xuất file: ghi rõ tên sẽ tải', h.$('menuBody').textContent.includes('Tải về: Lên kệ 02-12.xlsx'));
    h.g('closeMenu()');
    h.g('exportCompletedFile()'); await tick(150);
    check('xuất file: file hỏng không chỉnh được thì vẫn tải file gốc, đúng tên', downloaded === 'Lên kệ 02-12.xlsx', String(downloaded));

    // File Excel thật từ Google: dòng cao 25, cột vừa dữ liệu, giữ màu
    const src = new ExcelJS.Workbook();
    const ws = src.addWorksheet('工作表1');
    ws.addRow(['進倉單號', '貨主單號', '料號', '數量', '儲位', '人員', '時間']);
    ws.addRow(['A2026112400324', 'IDAF261123A22', '78-20-BK-39', 15, 'S10091002', 'HUY', new Date(2026, 11, 2, 23, 30)]);
    ws.addRow(['A2026112400324', 'H2610120016', 'MỘT-MÃ-HÀNG-RẤT-DÀI-ĐỂ-THỬ-ĐỘ-RỘNG', { formula: 'D2+1', result: 16 }, null, null, null]);   // chưa lên kệ: ô kệ trống
    ws.getCell('A2').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
    ws.getCell('B2').alignment = { horizontal: 'left', wrapText: true };
    ws.getRow(2).height = 14;
    src.addWorksheet('Nhật ký').addRow(['10:00', 'HUY', 'IDAF261123A22']);   // không được lọt vào file xuất
    s.exportB64 = Buffer.from(await src.xlsx.writeBuffer()).toString('base64');
    downloaded = null; downloadedBlob = null;
    h.g('exportCompletedFile()');
    for (let i = 0; i < 60 && !downloaded; i++) await tick(50);
    const out = new ExcelJS.Workbook();
    const blobBytes = await new Promise((res, rej) => {
      const fr = new h.w.FileReader();
      fr.onload = () => res(Buffer.from(fr.result));
      fr.onerror = rej;
      fr.readAsArrayBuffer(downloadedBlob);
    });
    await out.xlsx.load(blobBytes);
    const o = out.worksheets[0];
    check('xuất file: chỉ có sheet dữ liệu, không kèm Nhật ký', out.worksheets.length === 1 && o.name === '工作表1', out.worksheets.map(x => x.name).join(','));
    const heights = [1, 2, 3].map(r => o.getRow(r).height);
    check('xuất file: mọi dòng cao 25', heights.every(x => x === 25), heights.join(','));
    const header = [1, 2, 3, 4, 5, 6, 7].map(c => o.getRow(1).getCell(c).value);
    check('xuất file: bỏ cột 人員 + 時間, còn 5 cột', JSON.stringify(header) === JSON.stringify(['進倉單號', '貨主單號', '料號', '數量', '儲位', null, null]), JSON.stringify(header));
    check('xuất file: dữ liệu các cột còn lại không bị lệch', o.getCell('E2').value === 'S10091002' && o.getCell('F2').value === null && o.getCell('G2').value === null);
    const widths = [1, 2, 3, 4, 5].map(c => o.getColumn(c).width);
    check('xuất file: cột rộng vừa dữ liệu', widths.join(',') === '16,15,36,6,11', widths.join(','));
    check('xuất file: giữ màu ô', o.getCell('A2').fill && o.getCell('A2').fill.fgColor.argb === 'FFFFFF00');
    const cells = [];
    [1, 2, 3].forEach(r => [1, 2, 3, 4, 5].forEach(c => cells.push(o.getRow(r).getCell(c))));
    check('xuất file: mọi ô căn giữa ngang + dọc', cells.every(c => c.alignment && c.alignment.horizontal === 'center' && c.alignment.vertical === 'middle'));
    const thin = (b) => b && b.style === 'thin';
    check('xuất file: kẻ viền 4 cạnh mọi ô (15 ô, kể cả ô trống)', cells.length === 15 && cells.every(c => c.border && thin(c.border.top) && thin(c.border.bottom) && thin(c.border.left) && thin(c.border.right)));
    check('xuất file: ô kệ trống vẫn có viền', o.getCell('E3').value === null && thin(o.getCell('E3').border.top));
    check('xuất file: không kẻ viền ra ngoài vùng dữ liệu', !o.getCell('F2').border || !o.getCell('F2').border.top);
    check('xuất file: căn giữa đè lên căn trái cũ, giữ xuống dòng', o.getCell('B2').alignment.horizontal === 'center' && o.getCell('B2').alignment.wrapText === true);
    check('xuất file: giữ dữ liệu (công thức)', o.getCell('D3').value.formula === 'D2+1' && o.getCell('C3').value === 'MỘT-MÃ-HÀNG-RẤT-DÀI-ĐỂ-THỬ-ĐỘ-RỘNG');
    check('xuất file: vẫn đúng tên', downloaded === 'Lên kệ 02-12.xlsx');

    // Nạp file mới: gửi kèm tên file, xong thì hiện tên mới
    h.w.ExcelJS = {
      Workbook: function() {
        const rows = { 2: ['IN7', 'IDAF999A1', 'SKU-1', 4, ''], 3: ['IN7', 'IDAF999A2', 'SKU-2', 2, ''] };
        this.worksheets = [{
          rowCount: 3,
          getRow: (r) => ({ getCell: (c) => { const v = (rows[r] || [])[c - 1]; return { value: v === undefined ? null : v, text: v === undefined ? '' : String(v) }; } })
        }];
        this.xlsx = { load: async () => {} };
      }
    };
    const file = { name: 'Kho T12 - đợt 2.xlsx', arrayBuffer: async () => new ArrayBuffer(8) };
    h.g('handleExcelUpload')({ target: { files: [file], value: 'x' } });
    check('nạp file: hỏi xác nhận kèm tên file', h.modalOpen() && h.$('dlgBody').textContent.includes('Kho T12 - đợt 2.xlsx'));
    h.dlgBtn('Nạp file').click(); await tick(100);
    const imp = s.calls.find(c => c.action === 'import');
    check('nạp file: gửi tên file lên server', imp && imp.payload.fileName === 'Kho T12 - đợt 2.xlsx' && imp.payload.values.length === 2);
    check('nạp file xong: hiện tên file mới + dữ liệu mới', h.$('fileName').textContent === '📄 Kho T12 - đợt 2.xlsx' && !!h.g(`BOX_MAP['IDAF999A1']`));
    h.dlgBtn('Đã hiểu') && h.dlgBtn('Đã hiểu').click();

    // Máy khác nạp file khác (cùng thùng, khác tên): tự cập nhật tên
    s.fileName = 'Kho T12 - đợt 3.xlsx';
    h.g('pollBins()'); await tick(100);
    check('máy khác nạp file: tự đổi sang tên mới', h.$('fileName').textContent === '📄 Kho T12 - đợt 3.xlsx');
    df.window.close();

    // Apps Script cũ: không có tên file -> ẩn dòng tên; xuất file dùng link cũ
    const s2 = makeServer(); s2.legacy = true;
    const dl = makeDom({ server: s2 }); const h2 = helpers(dl);
    await tick(60);
    check('bản cũ: ẩn dòng tên file', h2.$('fileName').hidden);
    h2.g('adminPin = "9999"'); h2.g('exportCompletedFile()'); await tick(60);
    check('bản cũ: xuất file chuyển sang link Google', s2.calls.some(c => c.action === 'exportUrl'));
    dl.window.close();
  }

  // ================= Danh sách nhân viên: chọn tên, không gõ =================
  {
    const s = makeServer(); s.employees = ['HUY', 'LÊ NA', 'SƠN']; s.hold('load');
    const dm = makeDom({ seed: false, server: s }); const h = helpers(dm);
    await tick(40);
    check('chờ danh sách: chưa cho gõ tên', !h.$('setup').hidden && !h.$('empWait').hidden && h.$('setupName').hidden && h.$('setupGo').disabled);
    s.release('load'); await tick(40);
    const names = () => [...h.$('empGrid').querySelectorAll('.emp-btn')].map(b => b.textContent);
    check('có danh sách: hiện nút chọn tên, ẩn ô gõ', !h.$('empGrid').hidden && h.$('setupName').hidden && h.$('empWait').hidden && names().join() === 'HUY,LÊ NA,SƠN');
    h.g('pickFloor(1)');
    check('chưa chọn tên: chưa bắt đầu được', h.$('setupGo').disabled);
    h.$('empGrid').querySelector('[data-n="LÊ NA"]').click();
    check('chọn tên: nút sáng lên', !h.$('setupGo').disabled && h.$('empGrid').querySelector('.on').textContent === 'LÊ NA');
    h.$('setupGo').click();
    check('bắt đầu: đúng tên đã chọn', h.$('setup').hidden && h.$('hdrOp').textContent === 'LÊ NA');

    // Quản lý xoá tên trong lúc nhân viên đang làm dở một thùng
    h.typeBox('B7'); h.enterBox(); h.typeBin('123456');
    s.employees = ['HUY', 'SƠN'];
    h.g('pollBins()'); await tick(40);
    check('đang làm dở: không cắt ngang', h.$('setup').hidden && !h.$('viewBox').hidden && h.g('digits') === '123456');
    h.binEnter(); await tick(40);
    check('bấm Lưu với tên không có trong danh sách: hỏi lại tên, chưa lưu', !h.$('setup').hidden && s.current('IDAF261015B7').bin === '' && h.$('setupCancel').hidden);
    h.$('empGrid').querySelector('[data-n="SƠN"]').click(); h.$('setupGo').click();
    check('chọn lại tên: giữ nguyên số kệ đang gõ', !h.$('viewBox').hidden && h.$('binInput').value === '123456');
    h.binEnter(); await tick(60);
    check('lưu với tên đúng', s.current('IDAF261015B7').operator === 'SƠN');
    dm.window.close();

    // Máy đang dùng tên gõ tay cũ (không dấu): bắt chọn lại khi đang ở màn quét
    const s2 = makeServer(); s2.employees = ['HUY', 'SƠN'];
    const d2 = makeDom({ server: s2 }); const h2 = helpers(d2);
    await tick(60);
    check('tên cũ không có trong danh sách: tự hỏi lại', !h2.$('setup').hidden && h2.$('setupGo').disabled && h2.$('setupCancel').hidden);
    d2.window.close();

    // Mất mạng khi mở lần đầu: vẫn gõ được tên
    const s3 = makeServer(); s3.down = true;
    const d3 = makeDom({ seed: false, server: s3 }); const h3 = helpers(d3);
    await tick(60);
    check('không tải được danh sách: cho tự gõ tên', !h3.$('setupName').hidden && h3.$('empWait').hidden);
    d3.window.close();
  }

  // ================= Giờ bấm Lưu khi mất mạng =================
  {
    const s = makeServer();
    const left = [{ boxId: 'IDAF261015A40', bin: 'S15444444', operator: 'TEST', force: false, prevBin: '', prevOperator: '', prevTime: '', at: Date.now() - 3600000 }];
    const dm = makeDom({ outbox: left, server: s });
    await tick(80);
    const sent = s.calls.find(c => c.action === 'updateBatch').items[0];
    check('gửi trễ 1 giờ: báo server đã bấm từ 1 giờ trước', Math.abs(sent.ageMs - 3600000) < 3000, sent.ageMs);
    dm.window.close();
  }

  // ================= Theo dõi nhân viên =================
  {
    const MIN = 60000;
    const s = makeServer(); s.fileName = 'Kho T12.xlsx';
    // Mốc cố định: 10:00 giờ Đài Loan hôm nay hoặc hôm qua, để bài thử không phụ thuộc giờ chạy
    const dm = makeDom({ server: s }); const h = helpers(dm);
    await tick(60);
    const day0 = h.g('dayStart(dayOf(Date.now()))');
    const at = (hour, min) => day0 - 86400000 + hour * 60 * MIN + min * MIN;    // hôm qua
    // HUY: 5 thùng cách nhau 5 phút, ngưng 2 tiếng, rồi 1 thùng + 1 lần chuyển kệ
    for (let i = 0; i < 5; i++) s.log.push([at(8, i * 5), 'HUY', 'H' + i, 10, '', 'S1000000' + i]);
    s.log.push([at(10, 20), 'HUY', 'H5', 10, '', 'S10000005'], [at(10, 25), 'HUY', 'X1', 40, 'S10000099', 'S10000098']);
    // SƠN: 2 thùng nhiều hộp, và chuyển kệ một thùng của HUY
    s.log.push([at(9, 0), 'SƠN', 'S0', 100, '', 'S15000000'], [at(9, 4), 'SƠN', 'S1', 120, '', 'S15000001'], [at(9, 6), 'SƠN', 'H1', 10, 'S10000001', 'S15000002']);
    s.laterMoves = { S0: [day0 + 1000, 'HUY', 'S10000777'] };
    s.logStart = at(8, 0);

    h.g('openMenu()');
    check('menu: chưa nhập PIN thì không thấy mục theo dõi', !h.$('menuBody').textContent.includes('Theo dõi nhân viên'));
    h.g('closeMenu()'); h.g('adminPin = "9999"'); h.g('openMenu()');
    const item = (t) => [...h.$('menuBody').querySelectorAll('.menu-item')].find(b => b.textContent.includes(t));
    item('Theo dõi nhân viên').click(); await tick(40);
    const req1 = s.calls.filter(c => c.action === 'stats').pop();
    check('mở màn theo dõi: mặc định hôm nay', !h.$('viewStaff').hidden && h.$('viewScan').hidden && req1.from === day0 && !req1.to && h.$('tabToday').classList.contains('on'));
    check('hôm nay chưa ai làm: báo rõ', h.$('staffList').textContent.includes('Chưa có ai lên kệ'));

    const yesterday = h.g('dayOf(dayStart(dayOf(Date.now())) - 1000)');
    h.$('tabDay').value = yesterday; h.$('tabDay').dispatchEvent(new h.w.Event('change')); await tick(40);
    const req2 = s.calls.filter(c => c.action === 'stats').pop();
    check('chọn ngày: hỏi đúng 24 giờ của ngày đó', req2.from === day0 - 86400000 && req2.to === day0);
    check('chọn ngày: nút hiện ngày đang xem', h.$('tabDayBox').classList.contains('on') && /^Ngày \d+\/\d+$/.test(h.$('tabDayText').textContent));
    const cards = () => [...h.$('staffList').querySelectorAll('.staff-card')].map(c => [c.dataset.n, ...[...c.querySelectorAll('b')].map(b => b.textContent)].join('|'));
    // HUY: 6 lần thao tác nằm trong các quãng liên tục (4 quãng 5 phút + 1 quãng 5 phút = 25 phút, 5 lần) -> 12/giờ
    check('thống kê: thùng, hộp, tốc độ bỏ quãng ngưng, chuyển kệ', cards()[0] === 'HUY|6|60|12|1', cards().join('  '));
    check('thống kê: làm dưới 10 phút thì chưa tính tốc độ', cards()[1] === 'SƠN|2|220|—|1', cards()[1]);
    check('thống kê: tổng không đếm thùng chuyển kệ', h.$('staffSub').textContent.includes('8 thùng · 280 hộp'), h.$('staffSub').textContent);
    check('ngày cũ: hiện giờ bắt đầu – kết thúc', h.$('staffList').textContent.includes('08:00 – 10:25'));

    // Gửi báo cáo
    let shared = null;
    Object.defineProperty(h.w.navigator, 'share', { configurable: true, value: async (x) => { shared = x.text; } });
    h.$('btnReport').click(); await tick(20);
    check('báo cáo: đủ tổng và từng người', shared && shared.includes('Tổng: 8 thùng, 280 hộp') && shared.includes('HUY: 6 thùng, 60 hộp, 12 thùng/giờ, chuyển kệ 1 (08:00 – 10:25)')
      && shared.includes('SƠN: 2 thùng, 220 hộp, chuyển kệ 1 (09:00 – 09:06)'), shared);

    // Chi tiết một người
    h.$('staffList').querySelector('[data-n="HUY"]').click();
    const logText = h.$('staffList').textContent.replace(/\s+/g, ' ');
    check('chi tiết: đủ 7 dòng, mới nhất trước', h.$('staffList').querySelectorAll('.log-row').length === 7 && h.$('staffList').querySelector('.log-main').textContent.includes('X1'));
    check('chi tiết: ghi rõ chuyển từ kệ nào', logText.includes('chuyển từ S10000099'));
    check('chi tiết: thùng bị người khác chuyển sau đó', logText.includes('Sau đó SƠN chuyển sang S15000002 lúc 09:06'));
    check('chi tiết: quãng ngưng thao tác', logText.includes('ngưng thao tác 120 phút'), logText.match(/ngưng[^H]*/) && logText.match(/ngưng[^H]*/)[0]);
    h.$('staffBack').click();
    check('quay lại: về danh sách mọi người', cards().length === 2 && !h.$('viewStaff').hidden);
    h.$('staffList').querySelector('[data-n="SƠN"]').click();
    check('chi tiết: thùng bị chuyển vào ngày sau cũng thấy', h.$('staffList').textContent.includes('HUY chuyển sang S10000777'));
    h.$('staffBack').click();

    // Đợt hàng
    s.importAt = at(9, 1); s.logStart = at(9, 30);
    h.$('tabBatch').click(); await tick(40);
    check('đợt hàng: tính từ lần nạp file, báo nhật ký bắt đầu muộn hơn', s.calls.filter(c => c.action === 'stats').pop().range === 'batch'
      && cards().length === 2 && h.$('staffNote').textContent.includes('Nhật ký bắt đầu ghi từ 09:30'), h.$('staffNote').textContent);

    // Chọn khoảng khác khi khoảng trước chưa về: không bị số liệu cũ đè lên
    s.hold('stats'); h.$('tabDay').value = yesterday; h.$('tabDay').dispatchEvent(new h.w.Event('change')); await tick(20);
    const releaseOld = s.held.stats; delete s.held.stats;
    h.$('tabToday').click(); await tick(40);
    releaseOld(); await tick(40);
    check('đổi khoảng liên tục: luôn hiện khoảng chọn sau cùng', h.$('tabToday').classList.contains('on') && h.$('staffList').textContent.includes('Chưa có ai lên kệ'));

    // Lên kệ thật rồi xem lại
    h.$('staffBack').click();
    check('quay lại quét thùng', !h.$('viewScan').hidden && h.$('viewStaff').hidden);
    h.typeBox('C9'); h.enterBox(); h.typeBin('111111'); h.binEnter(); await tick(60);
    h.g('openStaff()'); await tick(40);
    check('vừa lên kệ: hiện ngay trong hôm nay', cards().join() === 'TEST|1|1|—|0' && h.$('staffList').textContent.includes('vừa xong'), cards().join());

    // Mất mạng khi đang xem: giữ số liệu cũ + báo
    s.down = true; h.g('loadStaff()'); await tick(40);
    check('mất mạng: giữ số liệu cũ, báo lỗi', cards().length === 1 && h.$('staffNote').textContent.includes('Mất kết nối'));
    s.down = false;

    // Khoá quản trị thì không xem tiếp được
    h.g('openMenu()'); item('Khoá quản trị').click();
    check('khoá quản trị: đóng màn theo dõi', h.$('viewStaff').hidden && !h.$('viewScan').hidden);
    h.g('closeMenu()');

    // ---- Quản lý sửa danh sách nhân viên ----
    h.g('adminPin = "9999"'); h.g('openMenu()');
    check('menu: báo chưa có danh sách', item('Danh sách nhân viên').textContent.includes('tự gõ tên'));
    item('Danh sách nhân viên').click();
    const sug = () => [...h.$('empSuggest').querySelectorAll('.emp-btn')].map(b => b.dataset.n).join();
    check('danh sách: gợi ý tên đang có trên Sheet', sug() === 'OLD,TEST', sug());
    h.$('empSuggest').querySelector('[data-n="TEST"]').click();
    h.$('empText').value += '\nhuy\n sơn ,nv01';
    h.$('btnEmpSave').click(); await tick(40);
    check('danh sách: lưu đủ tên, viết hoa', s.employees.join() === 'HUY,NV01,SƠN,TEST', s.employees.join());
    h.dlgBtn('Đã hiểu').click();
    check('danh sách: lưu xong về màn quét, tên mình có trong danh sách nên không hỏi lại', !h.$('viewScan').hidden && h.$('setup').hidden);

    // Tên nhân viên chứa HTML không được chạy
    s.log.push([Date.now(), '<img src=x onerror=alert(1)>', 'Z1', 1, '', 'S10000001']);
    h.g('openStaff()'); await tick(40);
    check('tên có HTML: hiện dạng chữ', !h.$('staffList').querySelector('img'));
    dm.window.close();

    // Apps Script bản cũ
    const s4 = makeServer(); s4.legacy = true;
    const d4 = makeDom({ server: s4 }); const h4 = helpers(d4);
    await tick(60);
    h4.g('adminPin = "9999"'); h4.g('openStaff()'); await tick(40);
    check('bản cũ: màn theo dõi nhắc deploy lại', h4.$('staffNote').textContent.includes('Dán lại Code.gs'));
    d4.window.close();
  }

  // ================= Màn rộng: menu cố định bên trái =================
  {
    const s = makeServer();
    const media = { matches: true, addEventListener(_, fn) { this.fire = fn; } };
    const dm = makeDom({ server: s, media }); const h = helpers(dm);
    await tick(60);
    const side = () => [...h.$('side').querySelectorAll('.menu-item')];
    const item = (t) => side().find(b => b.querySelector('b').textContent === t);
    const current = () => side().filter(b => b.getAttribute('aria-current')).map(b => b.querySelector('b').textContent).join();
    check('màn rộng: menu nằm sẵn bên trái, đang ở Quét thùng', side().length >= 5 && current() === 'Quét thùng');
    h.g('openMenu()');
    check('màn rộng: không bật menu che màn hình', h.$('menu').hidden);
    item('Thùng chưa lên kệ').click(); await tick(40);
    check('màn rộng: bấm menu đổi màn, sáng đúng mục', !h.$('viewMissing').hidden && current() === 'Thùng chưa lên kệ');
    h.$('missList').querySelector('.row').click();
    check('màn rộng: mở thùng từ danh sách vẫn sáng mục đó', !h.$('viewBox').hidden && current() === 'Thùng chưa lên kệ');

    const esc = (el) => (el || h.d.body).dispatchEvent(new h.w.KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    esc(h.$('binInput'));
    check('Esc trong ô kệ: lùi về danh sách', !h.$('viewMissing').hidden);
    esc();
    check('Esc ở danh sách: về quét thùng', !h.$('viewScan').hidden && current() === 'Quét thùng');

    item('Mở quản trị').click();
    esc(h.$('dlgInput'));
    check('Esc: đóng hộp nhập PIN, không mở khoá', h.$('dlg').hidden && !h.g('adminPin'));
    item('Mở quản trị').click(); h.$('dlgInput').value = '9999'; h.dlgBtn('Mở khoá').click(); await tick();
    check('màn rộng: mở khoá xong hiện mục quản trị bên trái', !!item('Theo dõi nhân viên') && h.$('menu').hidden);
    item('Theo dõi nhân viên').click(); await tick(40);
    check('màn rộng: màn theo dõi sáng đúng mục', current() === 'Theo dõi nhân viên');
    item('Danh sách nhân viên').click(); h.$('empText').value = 'HUY';
    esc(h.$('empText'));
    check('Esc khi đang gõ danh sách: không mất chữ', !h.$('viewEmp').hidden && h.$('empText').value === 'HUY');
    item('Khoá quản trị').click();
    check('màn rộng: khoá quản trị thì mục quản trị biến mất', !item('Theo dõi nhân viên') && !h.$('viewScan').hidden);

    h.typeBox('B7'); h.enterBox(); h.typeBin('123456'); h.binEnter(); await tick(60);
    check('màn rộng: lên kệ như thường, số thùng còn lại bên trái tự giảm', s.current('IDAF261015B7').bin === 'S15123456'
      && item('Thùng chưa lên kệ').textContent.includes('Còn 2 thùng'), item('Thùng chưa lên kệ').textContent);

    media.matches = false; media.fire();
    check('thu nhỏ cửa sổ: bỏ menu trái, nút ☰ dùng lại được', side().length === 0);
    h.g('openMenu()');
    check('thu nhỏ cửa sổ: menu bật lên', !h.$('menu').hidden);
    media.matches = true; media.fire();
    check('kéo rộng lại: tự đóng menu đang bật, hiện menu trái', h.$('menu').hidden && side().length > 0);
    dm.window.close();
  }

  // ================= Khu L10 =================
  {
    const server4 = makeServer();
    const dom4 = makeDom({ seed: false, server: server4 }); const h = helpers(dom4);
    await tick(60);
    check('L10: có lựa chọn trong màn thiết lập', !!h.$('setup').querySelector('.floor-card[data-f="3"]'));
    h.$('setupName').value = 'an'; h.$('setupName').dispatchEvent(new dom4.window.Event('input'));
    h.g('pickFloor(3)'); h.g('saveSetup()');
    check('L10: lưu khu + đổi màu', h.d.body.dataset.floor === '3' && h.$('themeColor').getAttribute('content') === '#0f766e'
      && h.w.localStorage.getItem('WAREHOUSE_FLOOR') === '3');
    check('L10: header hiện tên + tiền tố', h.$('floorNum').textContent === 'Khu L10' && h.$('floorPre').textContent === 'L10');
    h.typeBox('B7'); h.enterBox(); await tick(30);
    check('L10: ô kệ có tiền tố L10', h.$('slotPre').textContent === 'L10');
    h.$('binInput').blur();
    for (const c of 'S15123456') h.key(c);
    check('L10: quét mã kệ S15 bị chặn', h.modalOpen() && h.$('dlgTitle').textContent === 'Sai khu vực' && h.$('dlgBody').textContent.includes('Khu L10'));
    h.dlgBtn('Đã hiểu').click();
    h.typeBin('l10123456');
    check('L10: quét/dán mã kệ L10 đầy đủ: lấy 6 số', h.g('digits') === '123456' && h.$('binHelp').textContent.includes('L10123456'));
    h.binEnter(); await tick(60);
    check('L10: lưu lên Sheet với tiền tố L10', server4.current('IDAF261015B7').bin === 'L10123456');
    h.typeBox('A4'); h.enterBox(); await tick(30);
    check('L10: thùng ở kệ S10 báo khác khu', h.$('bxState').textContent.includes('không thuộc khu bạn đang chọn (Khu L10 · L10)'));
    dom4.window.close();
    // máy đã chọn L10 từ trước: mở lại vẫn nhớ
    const dom5 = makeDom({ floor: '3', server: makeServer() }); const h5 = helpers(dom5);
    await tick(40);
    check('L10: mở lại app vẫn nhớ khu L10', h5.$('setup').hidden && h5.g('prefix()') === 'L10');
    dom5.window.close();
  }

  // ================= Apps Script bản cũ =================
  {
    const server3 = makeServer(); server3.legacy = true;
    const dom3 = makeDom({ server: server3 }); const h = helpers(dom3);
    await tick(60);
    h.typeBox('B7'); h.enterBox(); await tick(30);
    h.typeBin('121212'); h.binEnter(); await tick(80);
    check('bản cũ: tự chuyển sang lưu từng thùng', server3.calls.some(c => c.action === 'updateLocation' && c.bin === 'S15121212') && h.stored().length === 0);
    h.g('pollBins()'); await tick(40); h.g('pollBins()'); await tick(40);
    check('bản cũ: chưa có cập nhật định kỳ thì ngừng gọi, không báo lỗi', server3.calls.filter(c => c.action === 'bins').length === 1 && !h.modalOpen());
    dom3.window.close();
  }

  console.log(fails ? `${fails} FAIL` : 'ALL PASS');
  process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
