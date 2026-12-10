// Đổi khu cả loạt và hoàn tác: admin/index.html chạy với apps-script/Code.gs thật trên Google Sheet giả
// Chạy: cd tests && npm install && node edit.test.js
const { makeSheet, makeGas } = require('./gas');
const { makeDom, helpers, check, tick, finish } = require('./helpers');

const TZ = 8 * 3600000;
const pad = (n) => String(n).padStart(2, '0');
// Giờ Đài Loan như Apps Script thật
const formatDate = (d, tz, f) => {
  const t = new Date(d.getTime() + TZ);
  const time = `${pad(t.getUTCHours())}:${pad(t.getUTCMinutes())}`, md = [pad(t.getUTCMonth() + 1), pad(t.getUTCDate())];
  return f === 'HH:mm dd/MM' ? `${time} ${md[1]}/${md[0]}` : `${t.getUTCFullYear()}-${md.join('-')} ${time}:${pad(t.getUTCSeconds())}`;
};

function makeBackend(rows) {
  const sheets = { '進貨': makeSheet([]) };
  const gas = makeGas(sheets, { formatDate });
  const b = { sheets, calls: [], down: false, gate: null, props: gas.props };
  b.post = (req) => JSON.parse(gas.ctx.doPost({ postData: { contents: JSON.stringify(req) } }).text);
  // Trang chạy trong jsdom có JSON riêng nên truyền qua chuỗi như mạng thật
  b.fetch = async (url, opts) => {
    const req = JSON.parse(opts.body);
    b.calls.push(req);
    if (b.down === 'before') throw new Error('Failed to fetch');
    const body = b.post(req);
    if (b.gate && b.gate.action === req.action) await b.gate.wait;
    if (b.down === 'after') throw new Error('Failed to fetch');    // server đã làm nhưng phản hồi bị mất
    return { ok: true, status: 200, json: async () => body };
  };
  b.post({ action: 'importSheet', kind: '進貨', pin: '1234', payload: { fileName: 'Kho.xlsx', values: rows.map((r) => [r[0], r[1], r[2], r[3], '']) } });
  b.lift = (boxId, bin, operator, expectBin = '') => b.post({ action: 'updateBatch', items: [{ boxId, bin, operator, expectBin }] }).results[0].success;
  b.box = (id) => [...new Set(sheets['進貨'].data.filter(r => r[1] === id).map(r => r.slice(4, 6).join('/')))].join(' ');
  b.setTime = (id, t) => sheets['進貨'].data.filter(r => r[1] === id).forEach(r => { r[6] = t; });
  return b;
}

(async () => {
  const rows = [];
  for (let i = 1; i <= 8; i++) rows.push(['IN1', 'M' + i, 'S1', i], ['IN1', 'M' + i, 'S2', 1]);
  const s = makeBackend(rows);
  const day = formatDate(new Date(), '', 'yyyy-MM-dd HH:mm:ss').slice(0, 10);
  // HUY lên M1..M4 ở S10, AN lên M5; M6 đã ở S15; M7 kệ sai định dạng; M8 chưa lên
  [['M1', 'S10000001', 'HUY'], ['M2', 'S10000002', 'HUY'], ['M3', 'S10000003', 'HUY'], ['M4', 'S10000004', 'HUY'], ['M5', 'S10000005', 'AN'], ['M6', 'S15000006', 'AN'], ['M7', 'S1007', 'HUY']]
    .forEach(([id, bin, who]) => s.lift(id, bin, who));
  ['M1', 'M2', 'M3', 'M4', 'M5', 'M6', 'M7'].forEach((id, i) => s.setTime(id, `${day}T0${i + 1}:00:00+08:00`));   // 01:00, 02:00, …

  const dm = makeDom({ page: 'admin/index.html', seed: false, server: s, pin: '1234', hash: '#thung' });
  const h = helpers(dm);
  await tick(100);
  const go = async (hash) => { h.w.location.hash = hash; await tick(80); };
  const chip = (box, v) => h.$(box).querySelector(`[data-v="${v}"]`).click();
  const picks = () => [...h.$('bkList').querySelectorAll('.pick')].map(x => x.dataset.id).join();
  const ticked = () => [...h.$('bkList').querySelectorAll('[aria-checked="true"]')].map(x => x.dataset.id).join();
  const pick = (id) => h.$('bkList').querySelector(`[data-id="${id}"]`).click();
  const time = (id, v) => { h.$(id).value = v; h.$(id).dispatchEvent(new h.w.Event('input')); };
  const save = async () => { h.$('bkForm').dispatchEvent(new h.w.Event('submit', { bubbles: true, cancelable: true })); await tick(120); };
  const note = () => h.$('editNote').hidden ? '' : h.$('editNote').textContent;
  const recentRows = () => [...h.$('recentList').querySelectorAll('.log-row')].map(x => x.textContent.replace(/\s+/g, ' ').trim());
  const errorsOf = (name) => { const p = h.g(`staffSummary(window.__d)`).list.find(x => x.name === name); return p ? `${p.boxes}/${p.errors}` : '-'; };
  const stats = () => { h.w.__d = s.post({ action: 'stats', pin: '1234', range: 'batch' }); };

  check('mục Sửa thùng: có nút đổi khu cả loạt và danh sách lần sửa (đang trống)', !h.$('findStart').hidden && h.$('recentList').textContent.includes('chưa có lần sửa nào'));
  h.d.querySelector('.bk-open').click(); await tick(80);
  check('đổi khu: menu vẫn 5 mục, đang ở Sửa thùng', !h.$('pgBulk').hidden && h.$('nav').querySelectorAll('[data-id]').length === 5 && h.$('nav').querySelector('[aria-current]').dataset.id === 'thung');
  check('đổi khu: chọn khu trước rồi mới hiện thùng, có đếm số thùng', picks() === '' && h.$('bkFilters').hidden && h.$('bkFrom').textContent.includes('Tầng 1 (5)') && h.$('bkFrom').textContent.includes('Tầng 2 (1)'), h.$('bkFrom').textContent);
  chip('bkFrom', 'S10');
  check('lọc khu: đúng thùng, xếp theo giờ lên kệ; kệ sai định dạng không có', picks() === 'M1,M2,M3,M4,M5' && h.$('bkDayBox').hidden, picks());
  chip('bkWho', 'HUY');
  check('lọc người', picks() === 'M1,M2,M3,M4', picks());
  time('bkFromTime', '02:00');
  check('lọc từ giờ: tính cả đúng giờ đó', picks() === 'M2,M3,M4', picks());
  time('bkToTime', '03:30');
  check('lọc đến giờ', picks() === 'M2,M3', picks());
  time('bkToTime', '');
  check('chưa tích chọn: chưa có nút đổi khu', h.$('bkBar').hidden);
  h.$('bkAll').click();
  check('chọn tất cả: chỉ các thùng đang lọc', ticked() === 'M2,M3,M4' && h.$('bkNext').textContent.includes('3 thùng') && h.$('bkAll').textContent.includes('Bỏ chọn'));
  time('bkToTime', '03:30');
  check('lọc hẹp lại: thùng không còn nhìn thấy thì bỏ chọn', ticked() === 'M2,M3' && h.$('bkNext').textContent.includes('2 thùng'));
  time('bkToTime', ''); pick('M4');
  h.$('bkNext').click();
  check('bước 2: chọn khu đúng, không có khu đang ghi sai', !h.$('bkForm').hidden && h.$('bkPick').hidden && [...h.$('bkTo').children].map(x => x.dataset.v).join() === 'S15,L10' && h.$('bkSave').disabled);
  chip('bkTo', 'S15');
  check('bước 2: xem trước từng thùng, giữ 6 số', h.$('bkPreview').textContent.includes('S10000002 → S15000002') && h.$('bkPreview').children.length === 3 && !h.$('bkSave').disabled && h.$('bkSave').textContent === 'Đổi 3 thùng sang S15');
  chip('bkReasons', 'Dồn kệ');
  check('lý do dồn kệ: tự bỏ tính lỗi', h.$('bkBlame').querySelector('.on').dataset.v === '' && h.$('bkBlameNote').hidden);
  chip('bkReasons', 'Chọn nhầm khu');
  h.key('Escape'); await tick(20);
  check('Esc ở bước 2: về bước chọn, vẫn giữ thùng đã chọn', !h.$('bkPick').hidden && ticked() === 'M2,M3,M4');
  h.$('bkNext').click(); chip('bkTo', 'S15');

  // Trong lúc đang xem, nhân viên chuyển M3; dữ liệu tự tải lại
  s.lift('M3', 'S10000033', 'AN', 'S10000003');
  h.g('loadData()'); await tick(80);
  check('nhân viên vừa đổi một thùng: bỏ chọn thùng đó và báo, giữ phiếu', !h.$('bkNote').hidden && h.$('bkNote').textContent.includes('M3') && h.$('bkTitle').textContent.includes('2 thùng') && !h.$('bkSave').disabled);
  // M4 bị đổi ngay trước khi bấm Lưu: máy chưa biết
  s.lift('M4', 'S10000044', 'AN', 'S10000004');
  await save();
  check('lưu: thùng chưa ai đụng được đổi, thùng vừa bị đổi thì không đè lên', s.box('M2') === 'S15000002/HUY' && s.box('M4') === 'S10000044/AN' && s.box('M1') === 'S10000001/HUY', s.box('M2') + ' ' + s.box('M4'));
  check('lưu xong: về mục Sửa thùng, báo số thùng và thùng bị bỏ qua', h.w.location.hash === '#thung' && note().includes('Đã đổi 1 thùng sang S15') && note().includes('M4') && note().includes('S10000044'), note());
  check('lưu xong: máy cập nhật kệ mới của cả hai', h.g(`BOX_MAP.M2.bin`) === 'S15000002' && h.g(`BOX_MAP.M4.bin`) === 'S10000044');
  check('lần sửa gần đây: có lần vừa sửa kèm nút hoàn tác', recentRows().length === 1 && recentRows()[0].includes('M2: S10000002 → S15000002') && !!h.$('recentList').querySelector('.undo-btn'), recentRows().join('|'));

  // Hoàn tác ngay từ thông báo
  h.$('editNote').querySelector('.undo-btn').click();
  check('hoàn tác: hỏi lại trước', h.modalOpen() && h.$('dlgBody').textContent.includes('1 thùng'));
  h.dlgBtn('Huỷ').click(); await tick(60);
  check('hoàn tác: bấm Huỷ thì không làm gì', s.box('M2') === 'S15000002/HUY');
  h.$('recentList').querySelector('.undo-btn').click(); h.dlgBtn('Hoàn tác').click(); await tick(120);
  check('hoàn tác: kệ trở lại như cũ, danh sách ghi đã hoàn tác, hết nút', s.box('M2') === 'S10000002/HUY' && note().includes('Đã hoàn tác 1 thùng') && recentRows()[0].includes('Đã hoàn tác') && !h.$('recentList').querySelector('.undo-btn') && h.g(`BOX_MAP.M2.bin`) === 'S10000002', note());
  stats();
  check('thống kê: lần sửa đã hoàn tác không bị tính lỗi', errorsOf('HUY') === '5/0', errorsOf('HUY'));

  // Cả loạt của 2 người
  await go('doi-khu'); chip('bkFrom', 'S10'); h.$('bkAll').click(); h.$('bkNext').click(); chip('bkTo', 'L10'); await save();
  check('cả loạt nhiều người: đổi đủ', ['M1', 'M2', 'M3', 'M4', 'M5'].every(id => s.box(id).startsWith('L10')) && s.box('M5') === 'L10000005/AN' && s.box('M6') === 'S15000006/AN', note());
  stats();
  check('thống kê: mỗi người chỉ tính 1 lần sai cho cả loạt', errorsOf('HUY') === '5/1' && errorsOf('AN') === '2/1', errorsOf('HUY') + ' ' + errorsOf('AN'));
  check('lần sửa gần đây: ghi gọn 2 thùng đầu và số còn lại', recentRows()[0].includes('Sửa kệ 5 thùng') && recentRows()[0].includes('và 3 thùng khác'), recentRows()[0]);

  // Hoàn tác riêng một thùng trong loạt, từ lịch sử của thùng
  await go('thung/M1');
  check('lịch sử thùng: nút hoàn tác ở lần sửa đang có hiệu lực', h.$('bxLog').querySelectorAll('.undo-btn').length === 1);
  h.$('bxLog').querySelector('.undo-btn').click();
  check('hoàn tác từ một thùng: nói rõ chỉ thùng đó', h.$('dlgBody').textContent.includes('thùng M1'));
  h.dlgBtn('Hoàn tác').click(); await tick(150);
  check('hoàn tác từ một thùng: các thùng khác trong loạt giữ nguyên', s.box('M1') === 'S10000001/HUY' && s.box('M2') === 'L10000002/HUY');
  check('lịch sử thùng: giữ cả hai dòng, ghi đã hoàn tác, hết nút', h.$('bxLog').textContent.includes('Đã hoàn tác') && h.$('bxLog').textContent.includes('hoàn tác lần “Sửa kệ”') && !h.$('bxLog').querySelector('.undo-btn') && h.$('bxState').textContent.includes('S10000001'));
  h.$('boxActs').querySelector('[data-t="bin"]').click();
  check('sau hoàn tác: sửa lại thì mặc định tính lỗi cho nhân viên như chưa từng sửa', h.$('efBlame').querySelector('.on').dataset.v === 'HUY');
  h.g('closeEdit()');
  await go('thung');
  check('danh sách: phần còn lại của loạt vẫn hoàn tác được', !!h.$('recentList').querySelector('.undo-btn'));
  h.$('recentList').querySelector('.undo-btn').click();
  check('hoàn tác phần còn lại: nói rõ mấy thùng giữ nguyên', h.$('dlgBody').textContent.includes('4 thùng') && h.$('dlgBody').textContent.includes('1 thùng còn lại'));
  h.dlgBtn('Hoàn tác').click(); await tick(150);
  check('hoàn tác phần còn lại: đủ', s.box('M5') === 'S10000005/AN' && s.box('M2') === 'S10000002/HUY');

  // Sửa từng thùng cũng hoàn tác được
  await go('thung/M6'); h.$('boxActs').querySelector('[data-t="clear"]').click();
  h.$('efReasons').querySelector('[data-v="Lên nhầm thùng"]').click();
  h.$('editForm').dispatchEvent(new h.w.Event('submit', { bubbles: true, cancelable: true })); await tick(120);
  check('bỏ lên kệ: thông báo có nút hoàn tác', s.box('M6') === '/' && !!h.$('editNote').querySelector('.undo-btn'));
  h.$('editNote').querySelector('.undo-btn').click(); h.dlgBtn('Hoàn tác').click(); await tick(150);
  check('hoàn tác bỏ lên kệ: trả lại kệ, người, giờ', s.box('M6') === 'S15000006/AN' && h.$('bxState').textContent.includes('06:00') && h.$('bxState').textContent.includes('AN'), h.$('bxState').textContent);

  // Mất mạng, chậm, bấm hai lần
  await go('doi-khu'); chip('bkFrom', 'S10'); pick('M1'); h.$('bkNext').click(); chip('bkTo', 'S15');
  let open; s.gate = { action: 'adminBulk', wait: new Promise(r => { open = r; }) };
  const sent = () => s.calls.filter(c => c.action === 'adminBulk').length; const n = sent();
  save(); save(); await tick(40);
  check('bấm Lưu hai lần: chỉ gửi một', sent() === n + 1 && h.$('bkSave').textContent === 'Đang lưu…');
  await go('file'); open(); s.gate = null; await tick(80);
  check('sang mục khác khi đang lưu: không bị kéo về', !h.$('pgFile').hidden && s.box('M1') === 'S15000001/HUY');
  await go('thung');
  check('quay lại: vẫn thấy thông báo kết quả', note().includes('Đã đổi 1 thùng sang S15'));
  await go('doi-khu'); chip('bkFrom', 'S10'); pick('M2'); h.$('bkNext').click(); chip('bkTo', 'S15');
  s.down = 'after'; await save(); s.down = false; h.g('loadData()'); await tick(120);
  check('mất phản hồi: nói chưa rõ kết quả, danh sách lần sửa cho thấy đã đổi', note().includes('Mất kết nối') && s.box('M2') === 'S15000002/HUY' && recentRows()[0].includes('M2'), note());

  // PIN bị đổi
  await go('doi-khu'); chip('bkFrom', 'S10'); pick('M5'); h.$('bkNext').click(); chip('bkTo', 'S15');
  s.props.ADMIN_PIN = 'moi'; await save();
  check('PIN bị đổi: khoá lại, không ghi', !h.$('login').hidden && s.box('M5') === 'S10000005/AN');
  dm.window.close();
  finish();
})().catch(e => { console.error(e); process.exit(1); });
