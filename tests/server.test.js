// Chạy thử apps-script/Code.gs với Google Sheet giả (không đụng Sheet thật)
// Chạy: node tests/server.test.js
const { makeSheet, makeGas } = require('./gas');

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
let exportStatus = 200;
const { ctx, props, fetches } = makeGas(sheets, { exportStatus: () => exportStatus });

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
check('thống kê: dòng gọn [giờ, người, thùng, hộp, kệ cũ, kệ mới, …, số dòng]', j(r.rows[0].slice(1)) === j(['HUY', 'A1', 12, '', 'S10000001', '', '', '', '', 2, '']), j(r.rows[0]));
r = post({ action: 'stats', pin: '1234', from: t0 - 60 * MIN, to: t0 - 2 * MIN });
check('thống kê ngày cũ: báo thùng bị chuyển kệ sau đó', r.rows.length === 2 && r.later.length === 1 && r.later[0][1] === 'SƠN' && r.later[0][2] === 'A1' && r.later[0][5] === 'S10000009', j(r.later));

// Nạp đợt mới: nhật ký còn nguyên, thống kê đợt bắt đầu lại
props.IMPORT_AT = String(Date.now() + 1);
check('đợt mới: thống kê đợt bắt đầu từ 0, nhật ký cũ còn nguyên', post({ action: 'stats', pin: '1234', range: 'batch' }).rows.length === 0 && log.data.length === 5);
post({ action: 'import', pin: '1234', payload: { fileName: 'Đợt 2.xlsx', values: [['IN9', 'B1', 'S1', 1, '']] } });
check('nạp file: không xoá nhật ký, ghi mốc đợt hàng', sheets['Nhật ký'].data.length === 5 && Math.abs(Number(props.IMPORT_AT) - Date.now()) < 2000);

// ================= Quản lý sửa =================
post({ action: 'setEmployees', pin: '1234', names: ['HUY', 'SƠN', 'AN'] });
post({ action: 'import', pin: '1234', payload: { fileName: 'Đợt 3.xlsx', values: [
  ['IN1', 'C1', 'S1', 5, ''], ['IN1', 'C2', 'S3', 4, ''], ['IN1', 'C1', 'S2', 7, ''], ['IN2', 'C3', 'S4', 9, ''], ['IN2', 'C4', 'S5', 1, '']] } });
post({ action: 'updateBatch', items: [
  { boxId: 'C1', bin: 'S10000001', operator: 'HUY', expectBin: '' }, { boxId: 'C2', bin: 'S10000002', operator: 'SƠN', expectBin: '' }, { boxId: 'C3', bin: 'S10000003', operator: 'HUY', expectBin: '' }] });
const edit = (b) => post({ action: 'adminEdit', pin: '1234', reason: 'Gõ nhầm số kệ', ...b });
const row = (id) => sheet.data.filter(x => x[1] === id).map(x => x.slice(4, 6).join('/')).join(' ');
const lastLog = (n = 1) => log.data.slice(-n);
let size = log.data.length;

check('sửa: cần PIN', !post({ action: 'adminEdit', type: 'clear', boxId: 'C1', expectBin: 'S10000001', reason: 'x' }).success && !post({ action: 'boxHistory', boxId: 'C1' }).success && row('C1') === 'S10000001/HUY S10000001/HUY');
check('sửa: phải có lý do', !edit({ type: 'clear', boxId: 'C1', expectBin: 'S10000001', reason: '  ' }).success);
check('sửa kệ: sai định dạng bị từ chối', !edit({ type: 'bin', boxId: 'C1', expectBin: 'S10000001', bin: 'S1009' }).success);
check('sửa kệ: trùng kệ cũ bị từ chối', !edit({ type: 'bin', boxId: 'C1', expectBin: 'S10000001', bin: 's10000001' }).success);
r = edit({ type: 'bin', boxId: 'C1', expectBin: 'S10999999', bin: 'S10000011' });
check('sửa: thùng vừa bị người khác đổi thì không ghi, trả tình trạng mới nhất', !r.success && r.conflict && r.box.bin === 'S10000001');
check('sửa: thùng chưa lên kệ, thùng không có đều bị từ chối', !edit({ type: 'clear', boxId: 'C4', expectBin: '' }).success && !edit({ type: 'clear', boxId: 'ZZ', expectBin: '' }).success);
check('các lần bị từ chối: Sheet và nhật ký không đổi', log.data.length === size && row('C1') === 'S10000001/HUY S10000001/HUY');

const timeBefore = sheet.data.find(x => x[1] === 'C1')[6];
r = edit({ type: 'bin', boxId: 'c1', expectBin: 'S10000001', bin: 's15000011', blame: 'huy' });
check('sửa kệ: ghi đủ các dòng của thùng, giữ tên và giờ của nhân viên', r.success && r.logged && row('C1') === 'S15000011/HUY S15000011/HUY' && sheet.data.find(x => x[1] === 'C1')[6] === timeBefore && row('C2') === 'S10000002/SƠN', row('C1'));
check('sửa kệ: nhật ký thêm dòng mới ghi rõ ai sửa, sửa gì, lý do, tính lỗi cho ai', j(lastLog()[0].slice(1, 9)) === j(['QUẢN LÝ', 'C1', 'IN1', 12, 'S10000001', 'S15000011', 'S15', 'Đợt 3.xlsx']) && j(lastLog()[0].slice(10, 14)) === j(['Sửa kệ', 'Gõ nhầm số kệ', 'HUY', '']) && lastLog()[0][14] === r.id && lastLog()[0][15] === 'HUY' && !!lastLog()[0][16], j(lastLog()[0]));
check('sổ nhật ký cũ: tự thêm tiêu đề các cột mới', j(log.data[0].slice(10)) === j(['Quản lý sửa', 'Lý do', 'Tính lỗi cho', 'Đổi sang nhân viên', 'Mã lần sửa', 'Nhân viên trước', 'Giờ lên kệ trước']));

r = edit({ type: 'operator', boxId: 'C1', expectBin: 'S15000011', expectOperator: 'HUY', operator: 'LẠ', reason: 'Chọn nhầm tên' });
check('đổi người: tên ngoài danh sách bị từ chối', !r.success && row('C1') === 'S15000011/HUY S15000011/HUY');
r = edit({ type: 'operator', boxId: 'C1', expectBin: 'S15000011', expectOperator: 'SƠN', operator: 'AN', reason: 'Chọn nhầm tên' });
check('đổi người: tên trên Sheet khác tên đang thấy thì không ghi', r.conflict && r.box.operator === 'HUY');
r = edit({ type: 'operator', boxId: 'C1', expectBin: 'S15000011', expectOperator: 'HUY', operator: 'an', reason: '=Chọn nhầm tên' });
check('đổi người: đổi tên, giữ kệ; lý do không thành công thức', r.success && row('C1') === 'S15000011/AN S15000011/AN' && lastLog()[0][13] === 'AN' && lastLog()[0][11] === 'Chọn nhầm tên');

size = log.data.length;
r = edit({ type: 'swap', boxId: 'C1', expectBin: 'S15000011', otherId: 'C4', otherExpectBin: '', reason: 'Lẫn 2 thùng' });
check('đổi chỗ: thùng kia chưa lên kệ thì từ chối, không ghi nửa chừng', !r.success && log.data.length === size && row('C1') === 'S15000011/AN S15000011/AN');
r = edit({ type: 'swap', boxId: 'C1', expectBin: 'S15000011', otherId: 'C2', otherExpectBin: 'S10000002', reason: 'Lẫn 2 thùng', blame: 'SƠN' });
check('đổi chỗ: 2 thùng đổi kệ, tên người giữ nguyên', r.success && row('C1') === 'S10000002/AN S10000002/AN' && row('C2') === 'S15000011/SƠN' && r.box.bin === 'S10000002' && r.other.bin === 'S15000011', row('C1') + ' ' + row('C2'));
check('đổi chỗ: ghi 2 dòng, chỉ tính 1 lỗi, ghi ở thùng của người làm sai', log.data.length === size + 2 && lastLog(2).map(x => x[2] + ':' + x[12]).join('|') === 'C1:|C2:SƠN');

r = edit({ type: 'clear', boxId: 'C3', expectBin: 'S10000003', reason: 'Lên nhầm thùng', blame: 'HUY' });
check('bỏ lên kệ: thùng thành chưa lên kệ', r.success && r.box.bin === '' && row('C3') === '/' && sheet.data.find(x => x[1] === 'C3')[6] === '');
check('bỏ lên kệ: nhân viên lên kệ lại được như thùng mới', post({ action: 'updateBatch', items: [{ boxId: 'C3', bin: 'S10000033', operator: 'SƠN', expectBin: '' }] }).results[0].success);

// Thùng có các dòng lệch nhau (sửa tay trên Sheet): sửa về đúng kệ cũ vẫn được
sheet.data.filter(x => x[1] === 'C1')[1][4] = 'S10777777';
r = post({ action: 'boxHistory', pin: '1234', boxId: 'C1' });
check('lịch sử: báo thùng có các dòng lệch nhau', r.box.mixed === true);
r = edit({ type: 'bin', boxId: 'C1', expectBin: 'S10000002', bin: 'S10000002', reason: 'Dòng lệch nhau' });
check('dòng lệch: gom về một kệ', r.success && !r.box.mixed && row('C1') === 'S10000002/AN S10000002/AN');

r = post({ action: 'boxHistory', pin: '1234', boxId: 'c1' });
check('lịch sử: đủ và đúng thứ tự', r.found && r.log.map(x => x[1] + ':' + (x[6] || 'lên kệ')).join(' > ') === 'HUY:lên kệ > QUẢN LÝ:Sửa kệ > QUẢN LÝ:Đổi người > QUẢN LÝ:Đổi chỗ > QUẢN LÝ:Sửa kệ', r.log.map(x => x[1] + ':' + x[6]).join(' > '));
check('lịch sử: không lẫn thùng khác, có lý do và người bị tính lỗi', r.log.every(x => x[2] === 'C1') && r.log[1][7] === 'HUY' && r.log[1][9] === 'Gõ nhầm số kệ');
check('lịch sử: không có thùng', post({ action: 'boxHistory', pin: '1234', boxId: 'ZZ' }).found === false);
r = post({ action: 'stats', pin: '1234', range: 'batch' }); r.rows = r.rows.filter(x => x[2][0] === 'C');
check('thống kê: có cả các lần quản lý sửa, theo thứ tự Sheet nhận', r.rows.filter(x => x[6]).length === 6 && r.rows.filter(x => !x[6]).length === 4 && r.rows.every((x, i) => !i || x[10] > r.rows[i - 1][10] || x[0] > r.rows[i - 1][0]));

const keepLast = log.getLastRow;
log.getLastRow = () => { throw new Error('hỏng'); };
r = edit({ type: 'bin', boxId: 'C2', expectBin: 'S15000011', bin: 'S15000012' });
log.getLastRow = keepLast;
check('ghi nhật ký lỗi: vẫn sửa được kệ và báo là chưa ghi nhật ký', r.success && r.logged === false && row('C2') === 'S15000012/SƠN');

// ================= Sửa hàng loạt, hoàn tác =================
post({ action: 'import', pin: '1234', payload: { fileName: 'Đợt 4.xlsx', values: [
  ['IN1', 'D1', 'S1', 5, ''], ['IN1', 'D1', 'S2', 1, ''], ['IN1', 'D2', 'S1', 2, ''], ['IN1', 'D3', 'S1', 3, ''], ['IN1', 'D4', 'S1', 4, ''], ['IN1', 'D1', 'S3', 1, ''], ['IN1', 'D5', 'S1', 4, '']] } });
const lift = (boxId, bin, operator, expectBin = '') => post({ action: 'updateBatch', items: [{ boxId, bin, operator, expectBin }] }).results[0].success;
lift('D1', 'S10000001', 'HUY'); lift('D2', 'S10000002', 'SƠN'); lift('D3', 'S10000003', 'HUY'); lift('D4', 'S15000004', 'HUY');
const bulk = (ids, b) => post({ action: 'adminBulk', pin: '1234', prefix: 'S15', reason: 'Chọn nhầm khu', blame: true, items: ids.map(x => Array.isArray(x) ? { boxId: x[0], expectBin: x[1] } : { boxId: x, expectBin: 'S1000000' + x[1] }), ...b });
const undo = (id, pin = '1234') => post({ action: 'adminUndo', pin, id });
const recentE = () => post({ action: 'recentEdits', pin: '1234' }).edits;
const whole = () => j(sheet.data);

size = log.data.length; let was = whole();
check('hàng loạt: cần PIN', [['adminBulk', { prefix: 'S15', reason: 'x', items: [{ boxId: 'D1', expectBin: 'S10000001' }] }], ['recentEdits', {}], ['adminUndo', { id: 'x' }]].every(([a, b]) => /Sai mã PIN/.test(post({ action: a, ...b }).message)));
check('hàng loạt: thiếu lý do, sai khu, chưa chọn thùng đều bị từ chối', !bulk(['D1'], { reason: ' ' }).success && !bulk(['D1'], { prefix: 'S1' }).success && !bulk([]).success && whole() === was && log.data.length === size);
sheet.stats.writes = 0;
r = bulk(['D1', 'D2', 'd1', ['D3', 'S10999999'], ['D4', 'S15000004'], ['D5', ''], ['ZZ', '']]);
check('hàng loạt: đổi khu, giữ 6 số, giữ người và giờ, ghi đủ dòng của thùng', r.success && r.count === 2 && row('D1') === 'S15000001/HUY S15000001/HUY S15000001/HUY' && row('D2') === 'S15000002/SƠN' && sheet.data[1][6] !== '', row('D1'));
check('hàng loạt: thùng vừa bị đổi, đã đúng khu, chưa lên kệ, không có đều bỏ qua và nói lý do', r.skipped.map(x => x.boxId).join() === 'D3,D4,D5,ZZ' && row('D3') === 'S10000003/HUY' && row('D4') === 'S15000004/HUY' && row('D5') === '/' && r.skipped[0].message.includes('S10000003'), j(r.skipped));
check('hàng loạt: các dòng liền nhau ghi một lần', sheet.stats.writes === 2, sheet.stats.writes);
check('hàng loạt: mỗi thùng một dòng nhật ký, chung một mã, lỗi tính cho người lên thùng đó', log.data.length === size + 2 && lastLog(2).every(x => x[14] === r.id && x[10] === 'Sửa kệ') && lastLog(2).map(x => x[12]).join() === 'HUY,SƠN');
const b1 = r.id;

let e = recentE();
check('lần sửa gần đây: gộp cả loạt thành một, chỉ trong đợt hàng này', e.length === 1 && e[0].id === b1 && e[0].count === 2 && e[0].can === 2 && e[0].undone === 0 && j(e[0].boxes[0]) === j(['D1', 'S10000001', 'S15000001', 'HUY', '']), j(e));

// Một thùng trong loạt bị nhân viên chuyển tiếp
check('(chuẩn bị) nhân viên chuyển D2', lift('D2', 'S15000022', 'AN', 'S15000002'));
check('lần sửa gần đây: báo còn hoàn tác được mấy thùng', recentE()[0].can === 1);
r = undo(b1);
check('hoàn tác cả loạt: trả lại thùng chưa ai đụng, bỏ qua thùng đã chuyển tiếp', r.success && r.count === 1 && row('D1') === 'S10000001/HUY S10000001/HUY S10000001/HUY' && row('D2') === 'S15000022/AN' && r.skipped[0].boxId === 'D2');
check('hoàn tác: thêm dòng nhật ký, không xoá dòng cũ', lastLog()[0][10] === 'Hoàn tác' && lastLog()[0][14] === b1 && log.data.filter(x => x[14] === b1).length === 3);
size = log.data.length;
check('hoàn tác lần nữa: từ chối, không ghi gì', !undo(b1).success && log.data.length === size && recentE()[0].undone === 1 && recentE()[0].can === 0);

// Bỏ lên kệ -> hoàn tác trả lại đủ kệ, người, giờ
was = whole();
r = edit({ type: 'clear', boxId: 'D1', expectBin: 'S10000001', reason: 'Lên nhầm thùng' });
check('hoàn tác bỏ lên kệ: trả lại kệ, người, giờ', row('D1') === '/ / /' && undo(r.id).success && whole() === was);
r = edit({ type: 'operator', boxId: 'D1', expectBin: 'S10000001', expectOperator: 'HUY', operator: 'AN', reason: 'Chọn nhầm tên' });
check('hoàn tác đổi người: trả lại tên cũ', row('D1').includes('/AN') && undo(r.id).success && whole() === was);

// Sửa chồng: phải hoàn tác lần sau trước
const e1 = edit({ type: 'bin', boxId: 'D1', expectBin: 'S10000001', bin: 'S10000011' }).id;
const e2 = edit({ type: 'bin', boxId: 'D1', expectBin: 'S10000011', bin: 'S10000012' }).id;
check('sửa chồng: lần trước chưa hoàn tác được', !undo(e1).success && row('D1').startsWith('S10000012'));
check('sửa chồng: hoàn tác lần sau rồi đến lần trước', undo(e2).success && row('D1').startsWith('S10000011') && undo(e1).success && whole() === was);

// Đổi chỗ: trả cả hai hoặc không trả
r = edit({ type: 'swap', boxId: 'D1', expectBin: 'S10000001', otherId: 'D3', otherExpectBin: 'S10000003', reason: 'Lẫn 2 thùng' });
const sw = r.id;
lift('D3', 'S10000033', 'SƠN', 'S10000001');
let mid = whole(); size = log.data.length;
r = undo(sw);
check('hoàn tác đổi chỗ: một thùng đã chuyển tiếp thì không trả thùng nào', !r.success && whole() === mid && log.data.length === size && r.message.includes('D3'));

// Sửa tay trên Sheet sau lần sửa
r = edit({ type: 'bin', boxId: 'D4', expectBin: 'S15000004', bin: 'S15000044' });
sheet.data.find(x => x[1] === 'D4')[4] = 'S15000045';
check('sửa tay trên Sheet sau đó: không hoàn tác đè lên', !undo(r.id).success && row('D4') === 'S15000045/HUY');

// Nạp file mới có cùng mã thùng
r = edit({ type: 'clear', boxId: 'D4', expectBin: 'S15000045', reason: 'x' });
const old = r.id; props.IMPORT_AT = String(Date.now() + 5);
check('đã nạp file mới: không hoàn tác sang đợt cũ, danh sách trống', !undo(old).success && row('D4') === '/' && recentE().length === 0);
check('hoàn tác: mã lạ bị từ chối', !undo('khong-co').success && !undo('').success);
post({ action: 'import', pin: '1234', payload: { fileName: 'Đợt 2.xlsx', values: [['IN9', 'B1', 'S1', 1, '']] } });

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
