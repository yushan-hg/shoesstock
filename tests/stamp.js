// Ghi số phiên bản của app.css và common.js vào 2 trang, để máy đang mở tải đúng bản mới
// Chạy sau khi sửa app.css hoặc common.js: node tests/stamp.js
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const ROOT = path.join(__dirname, '..');
const PAGES = ['index.html', 'admin/index.html'];
const read = (f) => fs.readFileSync(path.join(ROOT, f), 'utf8');
const version = (f) => crypto.createHash('sha1').update(read(f).replace(/\r\n/g, '\n')).digest('hex').slice(0, 8);
const stamped = (html) => html.replace(/(app\.css|common\.js)\?v=\w+/g, (_, f) => `${f}?v=${version(f)}`);

// Trang nào còn ghi số phiên bản cũ
const stale = () => PAGES.filter(p => stamped(read(p)) !== read(p));
module.exports = { stale };

if (require.main === module) {
  const old = stale();
  old.forEach(p => fs.writeFileSync(path.join(ROOT, p), stamped(read(p))));
  console.log(old.length ? 'Đã cập nhật: ' + old.join(', ') : 'Không có gì thay đổi');
}
