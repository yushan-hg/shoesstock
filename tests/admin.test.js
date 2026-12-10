// Chạy thử admin/index.html trong jsdom với server giả (không gọi Apps Script thật)
// Chạy: cd tests && npm install && node admin.test.js
const ExcelJS = require('exceljs');
const { makeServer, makeDom, helpers, check, tick, finish } = require('./helpers');
const { stale } = require('./stamp');

const open = (opt) => makeDom({ page: 'admin/index.html', seed: false, ...opt });
const submitPin = (h, v) => { h.$('pinInput').value = v; h.$('loginForm').dispatchEvent(new h.w.Event('submit', { bubbles: true, cancelable: true })); };
const go = async (h, hash) => { h.w.location.hash = hash; await tick(60); };
const navItem = (h, id) => h.$('nav').querySelector(`[data-id="${id}"]`);
const visible = (h) => ['pgProgress', 'viewStaff', 'viewEmp', 'pgFile'].filter(v => !h.$(v).hidden).join();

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
    check('tiến độ: 1 / 4 đã lên kệ, còn 3', /1 \/ 4/.test(h.$('tiles').textContent) && h.$('tiles').querySelectorAll('b')[1].textContent === '3', h.$('tiles').textContent.replace(/\s+/g, ' '));
    const rows = [...h.$('missList').querySelectorAll('.row')];
    check('tiến độ: liệt kê thùng chưa lên kệ, chỉ để xem', rows.length === 3 && rows.every(r => r.tagName === 'DIV'));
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
    s.laterMoves = { S0: [day0 + 1000, 'HUY', 'S10000777'] };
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
    check('thống kê: thùng, hộp, tốc độ bỏ quãng ngưng, chuyển kệ', cards()[0] === 'HUY|6|60|12|1', cards().join('  '));
    check('thống kê: làm dưới 10 phút thì chưa tính tốc độ', cards()[1] === 'SƠN|2|220|—|1', cards()[1]);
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
  {
    const s = makeServer(); s.fileName = 'Lên kệ 02-12.xlsx';
    const dm = open({ server: s, pin: '9999', hash: '#file' }); const h = helpers(dm);
    let downloaded = null, blob = null;
    h.w.URL.createObjectURL = (b) => { blob = b; return 'blob:x'; };
    h.w.URL.revokeObjectURL = () => {};
    h.w.HTMLAnchorElement.prototype.click = function() { downloaded = this.download; };
    h.w.ExcelJS = ExcelJS;   // trên web thật thì tải từ CDN
    await tick(80);
    check('mục File: hiện file đang có và tên file sẽ tải', h.$('fileNow').textContent.includes('Lên kệ 02-12.xlsx') && h.$('exportInfo').textContent.includes('Lên kệ 02-12.xlsx'));

    s.hold('exportFile'); h.$('btnExport').click(); await tick(20);
    check('đang xuất: khoá nút để không bấm hai lần', h.$('btnExport').disabled && h.$('btnImport').disabled);
    s.release('exportFile'); await tick(150);
    check('xuất file: file hỏng không chỉnh được thì vẫn tải file gốc, đúng tên', downloaded === 'Lên kệ 02-12.xlsx' && !h.$('btnExport').disabled, String(downloaded));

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
    h.$('btnExport').click();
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
    const upload = () => h.g('handleExcelUpload')({ target: { files: [{ name: 'Kho T12 - đợt 2.xlsx', arrayBuffer: async () => new ArrayBuffer(8) }], value: 'x' } });
    upload();
    check('nạp file: hỏi xác nhận kèm tên file', h.modalOpen() && h.$('dlgBody').textContent.includes('Kho T12 - đợt 2.xlsx'));
    check('nạp file: cảnh báo sẽ mất vị trí kệ đã lưu', h.$('dlgBody').textContent.includes('1/4 thùng') && h.$('dlgBody').textContent.includes('xuất file trước'));
    h.dlgBtn('Huỷ').click(); await tick(40);
    check('nạp file: bấm Huỷ thì không gửi gì', !s.calls.some(c => c.action === 'import'));
    upload();
    s.hold('import'); h.dlgBtn('Nạp file').click(); await tick(40);
    const loads = () => s.calls.filter(c => c.action === 'load').length;
    const before = loads(); h.g('loadData()'); await tick(20);
    check('đang nạp: không tải lại dữ liệu khi Sheet đang ghi dở, khoá nút', loads() === before && h.$('btnImport').disabled);
    s.release('import'); await tick(100);
    const imp = s.calls.find(c => c.action === 'import');
    check('nạp file: gửi đúng tên file và PIN', imp && imp.payload.fileName === 'Kho T12 - đợt 2.xlsx' && imp.pin === '9999' && imp.payload.values.length === 2);
    check('nạp file: số lượng là công thức thì lấy kết quả', imp.payload.values[0][3] === 24, imp.payload.values[0][3]);
    h.dlgBtn('Đã hiểu').click();
    check('nạp xong: hiện file mới + dữ liệu mới, mở lại nút', h.$('fileNow').textContent.includes('Kho T12 - đợt 2.xlsx') && !!h.g(`BOX_MAP['IDAF999A1']`) && !h.$('btnImport').disabled);

    // Nạp lỗi giữa chừng
    s.down = true; upload(); h.dlgBtn('Nạp file').click(); await tick(60);
    check('nạp lỗi: báo lỗi, mở lại nút', h.$('dlgTitle').textContent === 'Lỗi nạp file' && !h.$('btnImport').disabled && h.$('sync').dataset.s === 'err');
    h.dlgBtn('Đã hiểu').click(); s.down = false;
    dm.window.close();

    const s2 = makeServer(); s2.legacy = true;
    const d2 = open({ server: s2, pin: '9999', hash: '#file' }); const h2 = helpers(d2);
    await tick(60);
    h2.$('btnExport').click(); await tick(60);
    check('Apps Script bản cũ: xuất file chuyển sang link Google', s2.calls.some(c => c.action === 'exportUrl'));
    d2.window.close();
  }

  finish();
})().catch(e => { console.error(e); process.exit(1); });
