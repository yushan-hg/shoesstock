// Chạy thử admin/index.html trong jsdom với server giả (không gọi Apps Script thật)
// Chạy: cd tests && npm install && node admin.test.js
const ExcelJS = require('exceljs');
const { makeServer, makeDom, helpers, check, tick, finish } = require('./helpers');
const { stale } = require('./stamp');

const open = (opt) => makeDom({ page: 'admin/index.html', seed: false, ...opt });
const submitPin = (h, v) => { h.$('pinInput').value = v; h.$('loginForm').dispatchEvent(new h.w.Event('submit', { bubbles: true, cancelable: true })); };
const go = async (h, hash) => { h.w.location.hash = hash; await tick(60); };
const navItem = (h, id) => h.$('nav').querySelector(`[data-id="${id}"]`);
const visible = (h) => ['pgProgress', 'pgBox', 'viewStaff', 'viewEmp', 'pgFile'].filter(v => !h.$(v).hidden).join();

(async () => {
  check('app.css, common.js: số phiên bản trong 2 trang là mới nhất (nếu sai: node tests/stamp.js)', stale().length === 0, stale().join(','));

  // ================= Đăng nhập =================
  {
    const s = makeServer();
    const dm = open({ server: s }); const h = helpers(dm);
    await tick(40);
    check('mở trang: chỉ thấy ô nhập PIN', !h.$('login').hidden && h.$('app').hidden);
    check('chưa có PIN: không gọi server lấy dữ liệu', s.calls.length === 0);
    submitPin(h, ''); await tick();
    check('PIN trống: nhắc nhập, không gọi server', !h.$('loginErr').hidden && s.calls.length === 0);
    submitPin(h, '1111'); await tick(40);
    check('PIN sai: báo lỗi, không mở', !h.$('loginErr').hidden && h.$('loginErr').textContent.includes('không đúng') && h.$('app').hidden && !h.w.sessionStorage.getItem('WAREHOUSE_ADMIN_PIN'));
    s.down = true; submitPin(h, '9999'); await tick(40);
    check('mất mạng khi đăng nhập: báo rõ, không nói là sai PIN', h.$('loginErr').textContent.includes('Mất kết nối') && h.$('app').hidden);
    s.down = false; submitPin(h, '9999'); await tick(60);
    check('PIN đúng: vào mục Tiến độ', h.$('login').hidden && !h.$('app').hidden && visible(h) === 'pgProgress' && navItem(h, 'tien-do').getAttribute('aria-current') === 'page');
    check('PIN riêng: không hiện cảnh báo PIN mặc định', h.$('pinWarn').hidden);

    // ---- Tiến độ ----
    check('tiến độ: tổng số hộp giày', h.$('pairs').textContent === 'Tổng 12 hộp giày · đã lên kệ 7 · còn 5', h.$('pairs').textContent);
    check('tiến độ: 1 / 4 đã lên kệ, còn 3', /1 \/ 4/.test(h.$('tiles').textContent) && h.$('tiles').querySelectorAll('b')[1].textContent === '3', h.$('tiles').textContent.replace(/\s+/g, ' '));
    const rows = [...h.$('missList').querySelectorAll('.row')];
    check('tiến độ: liệt kê thùng chưa lên kệ, chạm vào là mở thùng', rows.length === 3 && rows.every(r => r.tagName === 'BUTTON'));
    let shared = null;
    Object.defineProperty(h.w.navigator, 'share', { configurable: true, value: async (x) => { shared = x.text; } });
    h.$('btnShare').click(); await tick(20);
    check('tiến độ: gửi được danh sách', shared && shared.includes('Thùng chưa lên kệ: 3/4'));

    // ---- Chuyển mục, khoá ----
    navItem(h, 'file').click(); await tick(60);
    check('chuyển mục: địa chỉ đổi theo', h.w.location.hash === '#file' && visible(h) === 'pgFile');
    h.w.eval('lock()');
    check('khoá: quay về ô nhập PIN, quên PIN', h.$('app').hidden && !h.$('login').hidden && !h.w.sessionStorage.getItem('WAREHOUSE_ADMIN_PIN') && h.g('pin') === '');
    submitPin(h, '9999'); await tick(60);
    check('mở lại: vào đúng mục đang xem dở', visible(h) === 'pgFile');
    dm.window.close();
  }

  // ---- Tải lại trang trong cùng tab ----
  {
    const s = makeServer();
    const dm = open({ server: s, pin: '9999', hash: '#nhan-vien' }); const h = helpers(dm);
    await tick(80);
    check('tải lại trang: không phải nhập lại PIN, đúng mục', h.$('login').hidden && visible(h) === 'viewEmp');
    dm.window.close();

    const d2 = open({ server: makeServer(), pin: 'cu', hash: '#theo-doi' }); const h2 = helpers(d2);
    await tick(60);
    check('PIN đã lưu không còn đúng: hỏi lại', !h2.$('login').hidden && h2.$('app').hidden);
    d2.window.close();

    const s3 = makeServer(); s3.pin = '1234';
    const d3 = open({ server: s3, pin: '1234' }); const h3 = helpers(d3);
    await tick(60);
    check('PIN mặc định 1234: cảnh báo đổi PIN', !h3.$('pinWarn').hidden);
    d3.window.close();
  }

  // ================= Theo dõi nhân viên =================
  {
    const MIN = 60000;
    const s = makeServer(); s.fileName = 'Kho T12.xlsx';
    const dm = open({ server: s, pin: '9999' }); const h = helpers(dm);
    await tick(80);
    const day0 = h.g('dayStart(dayOf(Date.now()))');
    const at = (hour, min) => day0 - 86400000 + hour * 60 * MIN + min * MIN;    // hôm qua, giờ Đài Loan
    // HUY: 5 thùng cách nhau 5 phút, ngưng 2 tiếng, rồi 1 thùng + 1 lần chuyển kệ
    for (let i = 0; i < 5; i++) s.log.push([at(8, i * 5), 'HUY', 'H' + i, 10, '', 'S1000000' + i]);
    s.log.push([at(10, 20), 'HUY', 'H5', 10, '', 'S10000005'], [at(10, 25), 'HUY', 'X1', 40, 'S10000099', 'S10000098']);
    // SƠN: 2 thùng nhiều hộp, và chuyển kệ một thùng của HUY
    s.log.push([at(9, 0), 'SƠN', 'S0', 100, '', 'S15000000'], [at(9, 4), 'SƠN', 'S1', 120, '', 'S15000001'], [at(9, 6), 'SƠN', 'H1', 10, 'S10000001', 'S15000002']);
    s.later = [[day0 + 1000, 'HUY', 'S0', 100, 'S15000000', 'S10000777']];
    s.logStart = at(8, 0);

    const lastStats = () => s.calls.filter(c => c.action === 'stats').pop();
    const cards = () => [...h.$('staffList').querySelectorAll('.staff-card')].map(c => [c.dataset.n, ...[...c.querySelectorAll('b')].map(b => b.textContent)].join('|'));
    const pickDay = async (d) => { h.$('tabDay').value = d; h.$('tabDay').dispatchEvent(new h.w.Event('change')); await tick(40); };

    navItem(h, 'theo-doi').click(); await tick(60);
    check('theo dõi: mặc định hôm nay', visible(h) === 'viewStaff' && lastStats().from === day0 && !lastStats().to && h.$('tabToday').classList.contains('on'));
    check('hôm nay chưa ai làm: báo rõ', h.$('staffList').textContent.includes('Chưa có ai lên kệ'));

    const yesterday = h.g('dayOf(dayStart(dayOf(Date.now())) - 1000)');
    await pickDay(yesterday);
    check('chọn ngày: hỏi đúng 24 giờ của ngày đó', lastStats().from === day0 - 86400000 && lastStats().to === day0);
    check('chọn ngày: nút hiện ngày đang xem', h.$('tabDayBox').classList.contains('on') && /^Ngày \d+\/\d+$/.test(h.$('tabDayText').textContent));
    // HUY: 4 quãng 5 phút + 1 quãng 5 phút = 25 phút liên tục cho 5 lần -> 12/giờ
    check('thống kê: thùng, hộp, tốc độ bỏ quãng ngưng, chuyển kệ', cards()[0] === 'HUY|6|60|12|1|0', cards().join('  '));
    check('thống kê: làm dưới 10 phút thì chưa tính tốc độ', cards()[1] === 'SƠN|2|220|—|1|0', cards()[1]);
    check('thống kê: tổng không đếm thùng chuyển kệ', h.$('staffSub').textContent.includes('8 thùng · 280 hộp'), h.$('staffSub').textContent);
    check('ngày cũ: hiện giờ bắt đầu – kết thúc', h.$('staffList').textContent.includes('08:00 – 10:25'));

    let shared = null;
    Object.defineProperty(h.w.navigator, 'share', { configurable: true, value: async (x) => { shared = x.text; } });
    h.$('btnReport').click(); await tick(20);
    check('báo cáo: đủ tổng và từng người', shared && shared.includes('Tổng: 8 thùng, 280 hộp') && shared.includes('HUY: 6 thùng, 60 hộp, 12 thùng/giờ, chuyển kệ 1 (08:00 – 10:25)')
      && shared.includes('SƠN: 2 thùng, 220 hộp, chuyển kệ 1 (09:00 – 09:06)'));

    h.$('staffList').querySelector('[data-n="SƠN"]').click(); await tick(60);
    check('chi tiết: có địa chỉ riêng, tên có dấu vẫn đúng', decodeURIComponent(h.w.location.hash) === '#theo-doi/SƠN' && h.$('staffTitle').textContent === 'SƠN');
    check('chi tiết: thùng bị chuyển vào ngày sau cũng thấy', h.$('staffList').textContent.includes('HUY chuyển sang S10000777'));
    h.$('staffBack').click(); await tick(60);
    check('quay lại: về danh sách mọi người, giữ ngày đang xem', cards().length === 2 && h.$('staffBack').hidden && h.$('tabDayBox').classList.contains('on'));
    h.$('staffList').querySelector('[data-n="HUY"]').click(); await tick(60);
    const logText = h.$('staffList').textContent.replace(/\s+/g, ' ');
    check('chi tiết: đủ 7 dòng, mới nhất trước', h.$('staffList').querySelectorAll('.log-row').length === 7 && h.$('staffList').querySelector('.log-main').textContent.includes('X1'));
    check('chi tiết: ghi rõ chuyển từ kệ nào', logText.includes('chuyển từ S10000099'));
    check('chi tiết: thùng bị người khác chuyển sau đó', logText.includes('Sau đó SƠN chuyển sang S15000002 lúc 09:06'));
    check('chi tiết: quãng ngưng thao tác', logText.includes('ngưng thao tác 120 phút'));
    h.d.body.dispatchEvent(new h.w.KeyboardEvent('keydown', { key: 'Escape', bubbles: true })); await tick(60);
    check('Esc trong chi tiết: về danh sách', cards().length === 2);

    s.importAt = at(9, 1); s.logStart = at(9, 30);
    h.$('tabBatch').click(); await tick(40);
    check('đợt hàng: tính từ lần nạp file, báo nhật ký bắt đầu muộn hơn', lastStats().range === 'batch' && cards().length === 2
      && h.$('staffNote').textContent.includes('Nhật ký bắt đầu ghi từ 09:30'));

    // Chọn khoảng khác khi khoảng trước chưa về
    s.hold('stats'); await pickDay(yesterday);
    const releaseOld = s.held.stats; delete s.held.stats;
    h.$('tabToday').click(); await tick(40);
    releaseOld(); await tick(40);
    check('đổi khoảng liên tục: luôn hiện khoảng chọn sau cùng', h.$('tabToday').classList.contains('on') && h.$('staffList').textContent.includes('Chưa có ai lên kệ'));

    // Vừa có người lên kệ
    s.log.push([Date.now(), '<img src=x onerror=alert(1)>', 'Z1', 1, '', 'S10000001']);
    h.g('refreshAll()'); await tick(60);
    check('vừa lên kệ: hiện trong hôm nay; tên có HTML hiện dạng chữ', cards().length === 1 && h.$('staffList').textContent.includes('vừa xong') && !h.$('staffList').querySelector('img'));
    s.down = true; h.g('loadStaff()'); await tick(40);
    check('mất mạng: giữ số liệu cũ, báo lỗi', cards().length === 1 && h.$('staffNote').textContent.includes('Mất kết nối'));
    s.down = false;

    // Khoá trong lúc số liệu chưa về
    s.hold('stats'); h.g('loadStaff()'); await tick(20);
    h.g('lock()'); s.release('stats'); await tick(40);
    check('khoá khi đang tải: số liệu về sau không hiện ra', h.$('staffList').textContent === '' && h.$('app').hidden);

    // PIN bị đổi trong lúc đang mở
    submitPin(h, '9999'); await tick(80);
    s.pin = 'moi-123'; h.g('loadStaff()'); await tick(60);
    check('PIN bị đổi ở nơi khác: khoá lại, nói rõ lý do', !h.$('login').hidden && h.$('loginErr').textContent.includes('PIN đã được đổi'));
    dm.window.close();

    const s4 = makeServer(); s4.legacy = true;
    const d4 = open({ server: s4, pin: '9999', hash: '#theo-doi' }); const h4 = helpers(d4);
    await tick(80);
    check('Apps Script bản cũ: nhắc deploy lại', h4.$('staffNote').textContent.includes('Dán lại Code.gs'));
    d4.window.close();
  }

  // ================= Thống kê sau khi quản lý sửa =================
  {
    const s = makeServer();
    const dm = open({ server: s, pin: '9999' }); const h = helpers(dm);
    await tick(80);
    const t0 = Date.now() - 3600000;
    const N = (i, who, box, oldBin, bin, ...rest) => [t0 + i * 1000, who, box, 10, oldBin, bin, ...(rest.length ? rest : ['', '', '', '']), i + 2];
    const sum = (rows, later) => { h.w.__d = { rows, later: later || [] }; return JSON.parse(h.w.eval('JSON.stringify(staffSummary(window.__d))')); };
    const line = (r) => r.list.map(p => `${p.name}:${p.boxes}/${p.moves}/${p.errors}`).join(' ') + ' =' + r.boxes;
    let r = sum([N(0, 'HUY', 'A', '', 'S1'), N(1, 'QUẢN LÝ', 'A', 'S1', 'S2', 'Sửa kệ', 'HUY', '', 'x')]);
    check('sửa kệ: vẫn tính công, thêm 1 lần sai; quản lý không thành nhân viên', line(r) === 'HUY:1/0/1 =1', line(r));
    r = sum([N(0, 'HUY', 'A', '', 'S1'), N(1, 'QUẢN LÝ', 'A', 'S1', 'S2', 'Sửa kệ', '', '', 'Dồn kệ')]);
    check('sửa kệ không tính lỗi: số lần sai không tăng', line(r) === 'HUY:1/0/0 =1', line(r));
    r = sum([N(0, 'HUY', 'A', '', 'S1'), N(1, 'QUẢN LÝ', 'A', 'S1', '', 'Bỏ lên kệ', 'HUY', '', 'x')]);
    check('bỏ lên kệ: mất công thùng đó', line(r) === 'HUY:0/0/1 =0', line(r));
    r = sum([N(0, 'HUY', 'A', '', 'S1'), N(1, 'QUẢN LÝ', 'A', 'S1', '', 'Bỏ lên kệ', 'HUY', '', 'x'), N(2, 'SƠN', 'A', '', 'S3')]);
    check('bỏ lên kệ rồi người khác lên lại: công tính cho người sau', line(r) === 'SƠN:1/0/0 HUY:0/0/1 =1', line(r));
    r = sum([N(0, 'HUY', 'A', '', 'S1'), N(1, 'QUẢN LÝ', 'A', 'S1', 'S1', 'Đổi người', '', 'SƠN', 'x')]);
    check('đổi người: công chuyển hẳn sang người đúng', line(r) === 'SƠN:1/0/0 =1', line(r));
    r = sum([N(0, 'HUY', 'A', '', 'S1'), N(1, 'SƠN', 'A', 'S1', 'S2'), N(2, 'QUẢN LÝ', 'A', 'S2', 'S2', 'Đổi người', '', 'AN', 'x')]);
    check('đổi người sau khi đã chuyển kệ: chỉ đổi lần chuyển kệ, công lên kệ giữ nguyên', line(r) === 'HUY:1/0/0 AN:0/1/0 =1', line(r));
    r = sum([N(0, 'HUY', 'A', '', 'S1')], [N(9, 'QUẢN LÝ', 'A', 'S1', 'S2', 'Sửa kệ', 'HUY', '', 'x')]);
    check('hôm sau mới sửa: lỗi vẫn tính vào ngày làm', line(r) === 'HUY:1/0/1 =1', line(r));
    r = sum([N(5, 'QUẢN LÝ', 'A', 'S1', 'S2', 'Sửa kệ', 'HUY', '', 'x')]);
    check('hôm nay chỉ có quản lý sửa thùng hôm trước: hôm nay không ai bị tính lỗi', line(r) === ' =0', line(r));
    // Mất mạng: lần lên kệ bấm trước nhưng gửi lên sau lần sửa -> theo thứ tự Sheet nhận, không theo giờ bấm
    r = sum([N(0, 'HUY', 'A', '', 'S1'), [t0 - 5000, 'SƠN', 'A', 10, '', 'S3', '', '', '', '', 9], N(1, 'QUẢN LÝ', 'A', 'S1', '', 'Bỏ lên kệ', 'HUY', '', 'x')]);
    check('gửi bù sau khi mất mạng: xếp theo thứ tự Sheet nhận', line(r) === 'SƠN:1/0/0 HUY:0/0/1 =1', line(r));
    dm.window.close();
  }

  // ================= Tìm & sửa thùng =================
  {
    const A4 = 'IDAF261015A4', A40 = 'IDAF261015A40', B7 = 'IDAF261015B7';
    const s = makeServer(); s.employees = ['AN', 'HUY', 'SƠN'];
    s.set(B7, 'S15000007', 'SƠN');
    s.log.push([Date.now() - 900000, 'OLD', A4, 7, '', 'S10111111', '', '', '', '', 2]);
    const dm = open({ server: s, pin: '9999', hash: '#thung' }); const h = helpers(dm);
    await tick(80);
    const set = (id, v) => { h.$(id).value = v; h.$(id).dispatchEvent(new h.w.Event('input')); };
    const found = () => [...h.$('findList').querySelectorAll('.row')].map(x => x.dataset.id).join();
    const act = (t) => h.$('boxActs').querySelector(`[data-t="${t}"]`).click();
    const chip = (box, v) => h.$(box).querySelector(`[data-v="${v}"]`).click();
    const on = (box) => [...h.$(box).querySelectorAll('.on')].map(x => x.dataset.v).join();
    const save = async () => { h.$('editForm').dispatchEvent(new h.w.Event('submit', { bubbles: true, cancelable: true })); await tick(60); };
    const edits = () => s.calls.filter(c => c.action === 'adminEdit');
    const openIt = async (id) => { await go(h, 'thung'); await go(h, 'thung/' + id); };

    set('findInput', 'a4');
    check('tìm: theo mã thùng, thùng khớp đuôi đứng đầu', found() === `${A4},${A40}`, found());
    set('findInput', 's1500');
    check('tìm: theo vị trí kệ', found() === B7, found());
    set('findInput', '<b>');
    check('tìm: không thấy thì báo, chữ gõ vào hiện dạng chữ', h.$('findList').textContent.includes('<B>') && !h.$('findList').querySelector('b'));
    set('findInput', 'a4'); h.$('findList').querySelector('.row').click(); await tick(60);
    check('mở thùng: có địa chỉ riêng, hiện kệ, mã hàng, lịch sử', h.w.location.hash === '#thung/' + A4 && !h.$('boxDetail').hidden && h.$('bxState').textContent.includes('S10111111')
      && h.$('bxSkus').children.length === 2 && h.$('bxLog').querySelectorAll('.log-row').length === 1 && h.$('bxLog').textContent.includes('OLD'));

    // ---- Sửa kệ ----
    act('bin');
    check('phiếu sửa kệ: chọn sẵn khu đang ở, tính lỗi cho người lên kệ', !h.$('editForm').hidden && h.$('boxActs').hidden && on('efAreas') === 'S10' && on('efBlame') === 'OLD');
    set('efDigits', '1234'); chip('efReasons', 'Gõ nhầm số kệ');
    check('phiếu sửa kệ: thiếu số thì chưa cho lưu', h.$('efSave').disabled && h.$('efPreview').textContent.includes('4/6'));
    set('efDigits', '111111');
    check('phiếu sửa kệ: trùng kệ đang ở thì không cho lưu', h.$('efSave').disabled && h.$('efPreview').textContent.includes('kệ khác'));
    set('efDigits', 's15222333');
    check('quét cả mã kệ: tự chọn khu, giữ 6 số', on('efAreas') === 'S15' && h.$('efDigits').value === '222333' && !h.$('efSave').disabled && h.$('efPreview').textContent.includes('S10111111 → S15222333'));
    set('efReason', 'lý do riêng');
    check('ghi lý do khác: bỏ chọn lý do có sẵn', on('efReasons') === '');
    set('efReason', '');
    await save();
    const sent = edits()[0];
    check('lưu: gửi kèm kệ đang thấy, lý do, người tính lỗi, PIN', sent && sent.expectBin === 'S10111111' && sent.bin === 'S15222333' && sent.reason === 'Gõ nhầm số kệ' && sent.blame === 'OLD' && sent.pin === '9999');
    check('lưu xong: hiện kệ mới, lịch sử có dòng quản lý sửa kèm lý do', h.$('editForm').hidden && h.$('bxState').textContent.includes('S15222333') && h.$('bxLog').querySelectorAll('.log-row').length === 2
      && h.$('bxLog').querySelector('.log-edit').textContent.includes('Gõ nhầm số kệ') && h.$('editNote').textContent.includes('Đã sửa'));
    act('bin');
    check('sửa lại lần nữa: mặc định không tính lỗi cho nhân viên', on('efBlame') === '');
    chip('efBlame', 'OLD'); chip('efReasons', 'Dồn kệ');
    check('lý do dồn kệ: tự bỏ tính lỗi', on('efBlame') === '');
    h.key('Escape'); await tick(40);
    check('Esc: đóng phiếu sửa trước, vẫn ở thùng đó', h.$('editForm').hidden && !h.$('boxDetail').hidden);
    h.key('Escape'); await tick(40);
    check('Esc lần nữa: về danh sách tìm', h.w.location.hash === '#thung' && !h.$('boxFind').hidden);

    // ---- Đổi người, đổi chỗ, bỏ lên kệ ----
    await openIt(A4); act('operator');
    check('đổi người: chọn trong danh sách nhân viên, có sẵn lý do', [...h.$('efNames').children].map(x => x.dataset.v).join() === 'AN,HUY,SƠN' && h.$('efName').hidden && on('efReasons') === 'Chọn nhầm tên' && h.$('efSave').disabled);
    chip('efNames', 'HUY'); await save();
    check('đổi người: lưu đúng', s.current(A4).operator === 'HUY' && s.current(A4).bin === 'S15222333' && edits().pop().blame === '');

    s.log = s.log.filter(r => r[6] !== 'Sửa kệ'); await openIt(A4); act('bin');
    check('lần trước chỉ đổi người: kệ vẫn do nhân viên đặt, mặc định tính lỗi cho người đó', on('efBlame') === 'HUY');
    h.g('closeEdit()');

    act('swap'); set('efOther', 'a40');
    check('đổi chỗ: không cho chọn thùng chưa lên kệ', h.$('efOthers').querySelectorAll('.emp-btn').length === 0);
    set('efOther', 'b7'); chip('efOthers', B7); chip('efReasons', 'Lẫn 2 thùng'); chip('efBlame', 'SƠN');
    check('đổi chỗ: xem trước cả 2 thùng', h.$('efPreview').textContent.includes('S15222333 → S15000007') && h.$('efPreview').textContent.includes('S15000007 → S15222333'));
    await save();
    check('đổi chỗ: 2 thùng đổi kệ, máy cập nhật cả hai', s.current(A4).bin === 'S15000007' && s.current(B7).bin === 'S15222333' && h.g(`BOX_MAP['${B7}'].bin`) === 'S15222333' && edits().pop().blame === 'SƠN');

    act('clear'); chip('efReasons', 'Chưa để lên kệ'); await save();
    check('bỏ lên kệ: thành chưa lên kệ, hết nút sửa, tiến độ cập nhật', s.current(A4).bin === '' && h.$('bxState').textContent.includes('Chưa lên kệ') && h.$('boxActs').hidden);

    // ---- Chạy đua với nhân viên ----
    await openIt(B7); act('bin'); set('efDigits', '555555'); chip('efReasons', 'Gõ nhầm số kệ');
    s.set(B7, 'S15888888', 'AN');
    let n = edits().length; await save();
    check('nhân viên vừa chuyển kệ: không đè lên, báo và hiện kệ mới nhất', s.current(B7).bin === 'S15888888' && edits().length === n + 1 && h.$('editNote').textContent.includes('vừa có thay đổi') && h.$('bxState').textContent.includes('S15888888'));
    act('bin'); set('efDigits', '555555'); chip('efReasons', 'Gõ nhầm số kệ');
    s.set(B7, 'S15999999', 'AN'); h.g('refreshAll()'); await tick(80);
    check('đang mở phiếu mà dữ liệu tự tải lại thấy đổi: đóng phiếu, báo', h.$('editForm').hidden && h.$('editNote').textContent.includes('S15999999') && s.current(B7).bin === 'S15999999');
    act('bin'); set('efDigits', '66'); h.g('refreshAll()'); await tick(80);
    check('dữ liệu tự tải lại không đổi gì: giữ phiếu đang nhập dở', !h.$('editForm').hidden && h.$('efDigits').value === '66');

    // ---- Bấm hai lần, mạng chậm, mất mạng ----
    set('efDigits', '666666'); chip('efReasons', 'Gõ nhầm số kệ');
    n = edits().length; s.hold('adminEdit'); await save(); await save();
    check('bấm Lưu hai lần: chỉ gửi một', edits().length === n + 1 && h.$('efSave').textContent === 'Đang lưu…' && h.$('efSave').disabled);
    s.set(A40, 'S10000040', 'HUY'); h.g('refreshAll()'); await go(h, 'thung/' + A40); act('bin');
    s.release('adminEdit'); await tick(60);
    check('mở thùng khác khi đang lưu: phiếu của thùng mới không bị đóng, nút không kẹt', !h.$('editForm').hidden && h.$('efSave').textContent === 'Lưu thay đổi' && h.$('bxId').textContent === A40);
    set('efDigits', '777777'); chip('efReasons', 'Gõ nhầm số kệ');
    s.down = true; await save();
    check('mất mạng khi lưu: nói rõ là chưa biết đã sửa hay chưa', h.$('editNote').textContent.includes('Mất kết nối') && h.$('boxActs').hidden && h.$('bxLog').textContent.includes('chưa tải được'));
    s.down = false; s.logBroken = true;
    await openIt(A40); act('bin'); set('efDigits', '777777'); chip('efReasons', 'Gõ nhầm số kệ'); await save();
    check('sửa được nhưng chưa ghi nhật ký: cảnh báo', h.$('editNote').textContent.includes('chưa ghi được nhật ký'));

    await go(h, 'thung/KHONGCO');
    check('địa chỉ thùng không có: báo rõ, không có nút sửa', h.$('bxMeta').textContent.includes('không có trong đợt hàng') && h.$('boxActs').hidden);
    await go(h, 'theo-doi/HUY');
    h.$('staffList').querySelectorAll('.log-row').length;
    s.log.push([Date.now(), 'HUY', A40, 3, '', 'S10000040', '', '', '', '', 99]); h.g('loadStaff()'); await tick(60);
    h.$('staffList').querySelector('.log-row').click(); await tick(60);
    check('từ chi tiết nhân viên chạm vào thùng: mở ra sửa được', visible(h) === 'pgBox' && h.$('bxId').textContent === A40 && !h.$('boxActs').hidden);

    s.pin = 'moi'; act('clear'); chip('efReasons', 'Chưa để lên kệ'); await save();
    check('PIN bị đổi khi đang sửa: khoá lại, không ghi', !h.$('login').hidden && s.current(A40).bin !== '');
    dm.window.close();

    const s5 = makeServer(); s5.legacy = true;
    const d5 = open({ server: s5, pin: '9999', hash: '#thung/' + A4 }); const h5 = helpers(d5);
    await tick(80);
    check('Apps Script bản cũ: nhắc deploy, không cho sửa', h5.$('bxLog').textContent.includes('Code.gs') && h5.$('boxActs').hidden);
    d5.window.close();
  }

  // ================= Danh sách nhân viên =================
  {
    const s = makeServer();
    const dm = open({ server: s, pin: '9999', hash: '#nhan-vien' }); const h = helpers(dm);
    await tick(80);
    const sug = () => [...h.$('empSuggest').querySelectorAll('.emp-btn')].map(b => b.dataset.n).join();
    check('danh sách: gợi ý tên đang có trên Sheet', sug() === 'OLD', sug());
    h.$('empSuggest').querySelector('[data-n="OLD"]').click();
    const type = (v) => { h.$('empText').value = v; h.$('empText').dispatchEvent(new h.w.Event('input')); };
    type('OLD\nhuy\n sơn ,nv01');
    h.g('loadData()'); await tick(60);
    check('đang sửa dở: dữ liệu tự tải lại không xoá chữ', h.$('empText').value.includes('nv01'));
    await go(h, 'file'); await go(h, 'nhan-vien');
    check('đang sửa dở: sang mục khác quay lại vẫn còn', h.$('empText').value.includes('nv01'));
    h.$('btnEmpSave').click(); await tick(60);
    check('lưu: đủ tên, viết hoa', s.employees.join() === 'HUY,NV01,OLD,SƠN' && h.$('dlgBody').textContent.includes('4 nhân viên'), s.employees.join());
    h.dlgBtn('Đã hiểu').click();
    check('lưu xong: ô nhập hiện danh sách đã chuẩn hoá, menu ghi 4 người', h.$('empText').value === 'HUY\nNV01\nOLD\nSƠN' && navItem(h, 'nhan-vien').textContent.includes('4 người') && !h.g('empDirty'));
    s.employees = ['AN']; h.g('loadData()'); await tick(60);
    check('không sửa dở: nhận danh sách mới từ máy khác', h.$('empText').value === 'AN');
    dm.window.close();
  }

  // ================= File Excel =================
  const card = (h, kind) => h.$('pgFile').querySelector(`[data-kind="${kind}"]`);
  const btn = (h, kind, act) => card(h, kind).querySelector(`[data-act="${act}"]`);
  {
    const s = makeServer(); s.fileName = 'Lên kệ 02-12.xlsx';
    const dm = open({ server: s, pin: '9999', hash: '#file' }); const h = helpers(dm);
    let downloaded = null, blob = null;
    h.w.URL.createObjectURL = (b) => { blob = b; return 'blob:x'; };
    h.w.URL.revokeObjectURL = () => {};
    h.w.HTMLAnchorElement.prototype.click = function() { downloaded = this.download; };
    h.w.ExcelJS = ExcelJS;   // trên web thật thì tải từ CDN
    await tick(80);
    check('mục File: mỗi loại hàng một thẻ, hiện file đang có và tiến độ', card(h, '進貨').textContent.includes('Lên kệ 02-12.xlsx') && card(h, '進貨').textContent.includes('1 / 4') && card(h, '退貨').textContent.includes('Chưa có dữ liệu'));

    s.hold('exportSheet'); btn(h, '進貨', 'export').click(); await tick(20);
    check('đang xuất: khoá nút để không bấm hai lần', btn(h, '進貨', 'export').disabled && btn(h, '進貨', 'import').disabled);
    s.release('exportSheet'); await tick(150);
    check('xuất file: file hỏng không chỉnh được thì vẫn tải file gốc, đúng tên', downloaded === 'Lên kệ 02-12.xlsx' && !btn(h, '進貨', 'export').disabled, String(downloaded));

    // File Excel thật: bỏ 2 cột, kẻ viền, dòng cao 25, cột vừa dữ liệu, giữ màu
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
    downloaded = null; blob = null;
    btn(h, '進貨', 'export').click();
    for (let i = 0; i < 60 && !downloaded; i++) await tick(50);
    const out = new ExcelJS.Workbook();
    await out.xlsx.load(await new Promise((res, rej) => {
      const fr = new h.w.FileReader();
      fr.onload = () => res(Buffer.from(fr.result)); fr.onerror = rej;
      fr.readAsArrayBuffer(blob);
    }));
    const o = out.worksheets[0];
    check('xuất file: chỉ có sheet dữ liệu, không kèm Nhật ký', out.worksheets.length === 1 && o.name === '工作表1', out.worksheets.map(x => x.name).join(','));
    const header = [1, 2, 3, 4, 5, 6, 7].map(c => o.getRow(1).getCell(c).value);
    check('xuất file: bỏ cột 人員 + 時間, còn 5 cột', JSON.stringify(header) === JSON.stringify(['進倉單號', '貨主單號', '料號', '數量', '儲位', null, null]), JSON.stringify(header));
    check('xuất file: dữ liệu các cột còn lại không bị lệch', o.getCell('E2').value === 'S10091002' && o.getCell('F2').value === null && o.getCell('G2').value === null);
    check('xuất file: mọi dòng cao 25', [1, 2, 3].every(r => o.getRow(r).height === 25));
    check('xuất file: cột rộng vừa dữ liệu', [1, 2, 3, 4, 5].map(c => o.getColumn(c).width).join() === '16,15,36,6,11');
    check('xuất file: giữ màu ô', o.getCell('A2').fill && o.getCell('A2').fill.fgColor.argb === 'FFFFFF00');
    const cells = [];
    [1, 2, 3].forEach(r => [1, 2, 3, 4, 5].forEach(c => cells.push(o.getRow(r).getCell(c))));
    const thin = (b) => b && b.style === 'thin';
    check('xuất file: mọi ô căn giữa ngang + dọc', cells.every(c => c.alignment && c.alignment.horizontal === 'center' && c.alignment.vertical === 'middle'));
    check('xuất file: kẻ viền 4 cạnh mọi ô, kể cả ô trống', cells.length === 15 && cells.every(c => c.border && thin(c.border.top) && thin(c.border.bottom) && thin(c.border.left) && thin(c.border.right)));
    check('xuất file: không kẻ viền ra ngoài vùng dữ liệu', !o.getCell('F2').border || !o.getCell('F2').border.top);
    check('xuất file: căn giữa đè lên căn trái cũ, giữ xuống dòng', o.getCell('B2').alignment.horizontal === 'center' && o.getCell('B2').alignment.wrapText === true);
    check('xuất file: giữ dữ liệu (công thức)', o.getCell('D3').value.formula === 'D2+1' && o.getCell('C3').value === 'MỘT-MÃ-HÀNG-RẤT-DÀI-ĐỂ-THỬ-ĐỘ-RỘNG');
    check('xuất file: vẫn đúng tên', downloaded === 'Lên kệ 02-12.xlsx');

    // ---- Nạp file ----
    const rows = { 2: ['IN7', 'IDAF999A1', 'SKU-1', { formula: 'A1*2', result: 24 }, ''], 3: ['IN7', 'IDAF999A2', 'SKU-2', 2, ''] };
    h.w.ExcelJS = { Workbook: function() {
      this.worksheets = [{ rowCount: 3, getRow: (r) => ({ getCell: (c) => { const v = (rows[r] || [])[c - 1]; return { value: v === undefined ? null : v, text: v === undefined ? '' : String(v) }; } }) }];
      this.xlsx = { load: async () => {} };
    } };
    const upload = () => h.g(`importKind = '進貨'`) && h.g('handleExcelUpload')({ target: { files: [{ name: 'Kho T12 - đợt 2.xlsx', arrayBuffer: async () => new ArrayBuffer(8) }], value: 'x' } });
    upload();
    check('nạp file: hỏi xác nhận kèm tên file', h.modalOpen() && h.$('dlgBody').textContent.includes('Kho T12 - đợt 2.xlsx'));
    check('nạp file: cảnh báo sẽ mất vị trí kệ đã lưu', h.$('dlgBody').textContent.includes('1/4 thùng') && h.$('dlgBody').textContent.includes('xuất file trước'));
    h.dlgBtn('Huỷ').click(); await tick(40);
    check('nạp file: bấm Huỷ thì không gửi gì', !s.calls.some(c => c.action === 'importSheet'));
    upload();
    s.hold('importSheet'); h.dlgBtn('Nạp file').click(); await tick(40);
    const loads = () => s.calls.filter(c => c.action === 'load').length;
    const before = loads(); h.g('loadData()'); await tick(20);
    check('đang nạp: không tải lại dữ liệu khi Sheet đang ghi dở, khoá nút', loads() === before && btn(h, '進貨', 'import').disabled);
    s.release('importSheet'); await tick(100);
    const imp = s.calls.find(c => c.action === 'importSheet');
    check('nạp file: gửi đúng tên file và PIN', imp && imp.payload.fileName === 'Kho T12 - đợt 2.xlsx' && imp.pin === '9999' && imp.kind === '進貨' && imp.payload.values.length === 2);
    check('nạp file: số lượng là công thức thì lấy kết quả', imp.payload.values[0][3] === 24, imp.payload.values[0][3]);
    h.dlgBtn('Đã hiểu').click();
    check('nạp xong: hiện file mới + dữ liệu mới, mở lại nút', card(h, '進貨').textContent.includes('Kho T12 - đợt 2.xlsx') && !!h.g(`BOX_MAP['IDAF999A1']`) && !btn(h, '進貨', 'import').disabled);

    // Nạp lỗi giữa chừng
    s.down = true; upload(); h.dlgBtn('Nạp file').click(); await tick(60);
    check('nạp lỗi: báo lỗi, mở lại nút', h.$('dlgTitle').textContent === 'Lỗi nạp file' && !btn(h, '進貨', 'import').disabled && h.$('sync').dataset.s === 'err');
    h.dlgBtn('Đã hiểu').click(); s.down = false;
    dm.window.close();

    const s2 = makeServer(); s2.legacy = true;
    const d2 = open({ server: s2, pin: '9999', hash: '#file' }); const h2 = helpers(d2);
    await tick(60);
    check('Apps Script bản cũ: nhắc deploy, khoá các nút', !h2.$('fileOld').hidden && h2.$('fileOld').textContent.includes('Code.gs') && btn(h2, '進貨', 'import').disabled && !btn(h2, '進貨', 'export'));
    d2.window.close();
  }

  finish();
})().catch(e => { console.error(e); process.exit(1); });
