// Chạy thử index.html trong jsdom với server giả (không gọi Apps Script thật)
// Chạy: cd tests && npm install && node ui.test.js
const { makeServer, makeDom, helpers, check, tick, finish } = require('./helpers');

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
  check('tiến độ: tổng số hộp giày', $('progText').textContent.includes('7 / 12 hộp giày'), $('progText').textContent);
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
  check('tiến độ: số hộp giày cộng theo, cập nhật ngay khi lưu', $('progText').textContent.includes('8 / 12 hộp giày'), $('progText').textContent);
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

  // ---- Menu ----
  g('openMenu()');
  check('menu: chỉ có đường dẫn sang trang quản trị, không có nạp/xuất file', $('menuBody').textContent.includes('Trang quản trị') && !/Nạp|Xuất|Theo dõi/.test($('menuBody').textContent));
  g('closeMenu()');

  // ---- Chống chèn HTML ----
  g(`BOX_MAP = groupBoxes([{inboundNo:'<img src=x onerror=alert(1)>', boxId:'XSS1', sku:'<b>x</b>', qty:1, bin:'', operator:'', updatedTime:''}]); BOX_LIST = Object.values(BOX_MAP)`);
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
    await tick(60);
    check('tên file: hiện trên màn chính', !h.$('fileName').hidden && h.$('fileName').textContent === '📄 Lên kệ 02-12.xlsx');
    check('tên file: có trong danh sách gửi Zalo', h.g('missingText()').startsWith('File: Lên kệ 02-12.xlsx\n'));
    s.fileName = 'Kho T12 - đợt 3.xlsx';
    h.g('pollBins()'); await tick(100);
    check('quản lý nạp file khác: máy nhân viên tự đổi sang tên mới', h.$('fileName').textContent === '📄 Kho T12 - đợt 3.xlsx');
    df.window.close();

    const s2 = makeServer(); s2.legacy = true;
    const dl = makeDom({ server: s2 }); const h2 = helpers(dl);
    await tick(60);
    check('bản cũ: ẩn dòng tên file', h2.$('fileName').hidden);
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

    h.g('confirmDlg("Thử", "", "", "Đồng ý", () => { window.agreed = true; })');
    esc(h.$('dlgInput'));
    check('Esc: đóng hộp thoại, coi như bấm Huỷ', h.$('dlg').hidden && !h.w.agreed);
    check('màn rộng: menu có đường dẫn sang trang quản trị', !!item('Trang quản trị'));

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

  finish();
})().catch(e => { console.error(e); process.exit(1); });
