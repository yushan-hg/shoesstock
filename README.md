# Hệ Thống Lên Kệ Kho

Giao diện chạy trên **GitHub Pages**, dữ liệu vẫn lưu ở **Google Sheets** qua Apps Script (làm API).

```
index.html            → trang lên kệ của nhân viên
admin/index.html      → trang quản trị, địa chỉ …/admin (cần PIN Admin)
common.js, app.css    → phần dùng chung của 2 trang
apps-script/Code.gs   → dán vào Apps Script của Google Sheet (backend)
tests/                → bài thử
```

## 1. Cập nhật Apps Script (backend)

1. Mở Google Sheet → **Tiện ích mở rộng → Apps Script**.
2. Xoá nội dung `Code.gs` cũ, dán toàn bộ `apps-script/Code.gs` vào. Có thể xoá file `index.html` trong Apps Script (không còn dùng).
3. (Nên làm) Đổi PIN Admin: **Project Settings → Script Properties → Add property**
   `ADMIN_PIN` = mã PIN mới. Nếu không đặt, PIN mặc định là `1234`.
4. **Deploy → New deployment** → loại **Web app**:
   - Execute as: **Me**
   - Who has access: **Anyone**
5. Copy URL Web App (dạng `https://script.google.com/macros/s/.../exec`).

> Mỗi lần sửa `Code.gs`, vào **Deploy → Manage deployments → Edit → Version: New version** để giữ nguyên URL.
>
> Nút **Xuất file** tạo file Excel ngay trên Apps Script để tải về **đúng tên file đã nạp**, nên script cần quyền đọc Drive.
> Lần deploy đầu tiên có tính năng này, Google sẽ hỏi cấp quyền: chọn tài khoản → **Advanced → Go to … (unsafe) → Allow**.
> Chưa cấp quyền thì nút Xuất file vẫn chạy nhưng tên file theo Google.

## 2. Gắn URL vào giao diện

Mở `common.js`, tìm dòng:

```js
const API_URL = "https://script.google.com/macros/s/DAN_DEPLOYMENT_ID_VAO_DAY/exec";
```

thay bằng URL vừa copy, rồi chạy `node tests/stamp.js`.

> Mỗi lần sửa `common.js` hoặc `app.css` đều phải chạy `node tests/stamp.js`. Lệnh này đổi số phiên bản trong 2 trang, để máy đang mở không ghép trang mới với file cũ trong bộ nhớ đệm. Quên chạy thì `npm test` sẽ báo lỗi.

## 3. Đưa lên GitHub Pages

1. Tạo repo mới trên github.com (để **Public** — GitHub Pages miễn phí chỉ cho repo public).
2. Push code lên (xem lệnh bên dưới).
3. Repo → **Settings → Pages** → Source: **Deploy from a branch** → Branch: `main` / `(root)` → Save.
4. Sau ~1 phút, web chạy tại `https://<tên-tài-khoản>.github.io/<tên-repo>/`.

```bash
git remote add origin https://github.com/<tên-tài-khoản>/<tên-repo>.git
git push -u origin main
```

## Nhiều người cùng làm

- Bấm lưu là xong ngay trên máy; việc ghi lên Sheet chạy ngầm, mất mạng thì giữ trong máy và tự gửi lại.
- Mở một thùng thì app hỏi Sheet vị trí mới nhất của thùng đó; mỗi 20 giây app tự lấy vị trí kệ mới nhất của mọi thùng.
- Khi lưu, app gửi kèm vị trí kệ mà nó đang thấy. Sheet đã bị người khác đổi trước thì server không ghi đè mà báo lại để người dùng chọn.

## Hai loại hàng: 進貨 và 退貨

Mỗi loại hàng nằm ở một sheet riêng, tên sheet là **進貨** và **退貨**. Nhân viên quét chung cả hai loại trên cùng một màn, vị trí kệ tự ghi vào đúng sheet.

Trang quản trị → **File Excel**, mỗi loại hàng một thẻ:

- **Nạp file**: chỉ thay dữ liệu của loại hàng đó, loại kia không bị đụng tới. Nạp lúc nào cũng được, kể cả khi loại kia đang làm dở.
- **Xuất file**: tải về đúng tên file đã nạp.
- **Dọn trống**: đợt sau không có loại hàng đó thì xoá đi, để máy nhân viên không còn hiện thùng cũ.

Không đổi tên hai sheet này và không đổi thứ tự cột.

Bản cũ để cả hai loại chung trong sheet `工作表1`. Sau khi deploy bản mới, script tự tách sheet đó thành hai sheet (mã thùng bắt đầu bằng `H` và số là 退貨, còn lại là 進貨), giữ nguyên kệ, người, giờ và màu. Sheet gộp được đổi tên thành **Bản gộp cũ** để dự phòng, kiểm tra xong thì xoá được.

## Theo dõi nhân viên

Ở trang quản trị `…/admin` (nhập PIN một lần, đóng tab là khoá):

- **Danh sách nhân viên**: nhập mỗi dòng một tên. Có danh sách thì nhân viên chọn tên, không tự gõ. Danh sách trống thì tự gõ như cũ. Danh sách lưu ở Script Properties (`EMPLOYEES`).
- **Theo dõi nhân viên**: số thùng, số hộp, thùng/giờ, số lần chuyển kệ, theo hôm nay / đợt hàng / ngày bất kỳ. Chạm vào tên để xem từng thùng.

Số liệu lấy từ sheet **Nhật ký**, Apps Script tự tạo ở lần lên kệ đầu tiên:

- Mỗi lần lên kệ hoặc chuyển kệ là một dòng. Nạp file mới không xoá nhật ký.
- "Thời gian" là lúc bấm Lưu, kể cả khi máy mất mạng và gửi trễ. "Ghi lên Sheet lúc" là lúc Sheet nhận được.
- Không đổi thứ tự cột, không sắp xếp lại và không xoá dòng tiêu đề: thống kê đọc theo vị trí cột và từ dưới lên.
- File xuất chỉ có sheet dữ liệu, không kèm Nhật ký.

### Sửa khi nhân viên lên sai

Trang quản trị → **Sửa thùng**: tìm theo mã thùng hoặc vị trí kệ, xem lịch sử, rồi sửa vị trí kệ, bỏ lên kệ, đổi chỗ 2 thùng hoặc đổi người lên kệ.

- Dòng cũ trong Nhật ký không bị sửa hay xoá. Mỗi lần sửa thêm dòng mới tên **QUẢN LÝ**, kèm lý do và tính lỗi cho ai (các cột từ **Quản lý sửa**).
- Thống kê tự tính lại: bỏ lên kệ thì người đó không được tính thùng ấy; đổi người thì công chuyển sang người đúng.
- **Lần sai** tính vào ngày nhân viên làm, không phải ngày quản lý sửa.
- Nếu nhân viên vừa đổi thùng đó thì lần sửa bị từ chối, không ghi đè.
- **Đổi khu cả loạt**: lọc theo khu, người, ngày, giờ rồi tích chọn. Chỉ đổi 3 ký tự đầu. Thùng vừa bị đổi thì bỏ qua, các thùng còn lại vẫn sửa. Cả loạt tính 1 lần sai cho mỗi người.
- **Hoàn tác**: trả lại kệ, người, giờ như trước khi sửa. Chỉ hoàn tác được khi thùng chưa có thay đổi nào sau lần sửa đó và chưa nạp file mới. Hoàn tác rồi thì thống kê coi như chưa từng sửa.

## Chạy bài thử

Không gọi Google thật: server dùng Sheet giả, giao diện chạy trong trình duyệt giả (jsdom).

```bash
cd tests
npm install
npm test
```

## Lưu ý bảo mật

- Repo public nên ai cũng xem được code và URL API. PIN Admin **không** nằm trong code nữa — được kiểm tra ở server (Script Properties).
- Ai có URL đều đọc được dữ liệu kho và lưu vị trí kệ (giống như web app cũ).
- Nút "Xuất File" mở link tải của Google Sheet — người bấm phải đăng nhập Google và có quyền xem Sheet.
