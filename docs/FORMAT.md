# Định dạng dữ liệu

Hai loại file JSON (UTF-8) đi giữa Excel và điện thoại. Gửi bằng Zalo / email / USB, không cần mạng nội bộ.

## Sheet "Cài đặt" trong file dự án

Add-in chỉ đọc sheet này để biết bảng nào, cột nào được xuất/nhập. Ô A1 trở xuống có hai khối, tìm theo chữ ở cột A:

```
Tên dự án | <giá trị hoặc công thức>

BẢNG
Mã bảng | Tên hiển thị | Sheet | Dòng tiêu đề | Dòng dữ liệu đầu | Kiểu bảng | Cột ID | Cột tên | Cột lọc | Cột phụ
panels  | Tủ          | Installation | 9   | 12               | Cố định   | ID     | PANEL NAME NEW | GROUP, FLOOR, LOCATION | PANEL TYPE, DESCRIPTION

CỘT
Mã bảng | Tên cột         | Cột Excel | Nhóm         | Kiểu | Quyền   | Lựa chọn | Bắt buộc
panels  | Put in position |           | INSTALLATION | Ngày | Nhập    |          |
panels  | Delivery status |           | Ban đầu      | Dấu  | Nhập    | o        |
```

- **Tên cột** so với ô ở *Dòng tiêu đề*, không phân biệt hoa thường, coi xuống dòng / nhiều dấu cách là một dấu cách.
  Hai cột trùng tên thì ghi chữ cột ở **Cột Excel** (vd. `AB`).
- **Kiểu bảng**: `Cố định` (chỉ sửa dòng có sẵn) hoặc `Thêm dòng` (điện thoại được thêm dòng mới, vd. Pending).
- **Cột ID**: tiêu đề cột chứa mã dòng ổn định. Chưa có thì add-in tạo ở cột trống đầu tiên bên phải và ẩn đi;
  dòng nào trống ID thì được điền (`<tiền tố><số>`, tiền tố = 1 chữ hoa đầu của mã bảng). Không sửa tay cột này.
- **Cột tên**: tên hiển thị của dòng trên điện thoại (đổi tên thoải mái, app khớp theo ID).
- **Cột lọc / Cột phụ**: chỉ xem; lọc = có bộ lọc trên điện thoại, phụ = hiện thêm dưới tên.
- **Kiểu cột**: `Ngày`, `Dấu` (giá trị khi xong ghi ở *Lựa chọn*, mặc định `o`), `Chữ`, `Số`,
  `Chọn` (*Lựa chọn* = các giá trị cách nhau bởi dấu `;`), `Dòng:<mã bảng>` (chọn một dòng của bảng khác, ghi tên của dòng đó).
- **Quyền**: `Nhập` hoặc `Chỉ xem` (xuất giá trị đang hiển thị, kể cả kết quả công thức; không bao giờ ghi vào).
- **Bắt buộc**: `x` = không được để trống khi thêm dòng mới.

Dòng dữ liệu kết thúc ở dòng cuối cùng có chữ trong *Cột tên* (bảng Cố định) hoặc trong *Cột ID* / một cột Nhập
(bảng Thêm dòng).

## Excel → điện thoại: `<dự án>_<yyyymmdd-hhmm>.json`

```json
{
  "format": "site-update/1",
  "exportId": "E20261206-143000-1234",
  "exportedAt": "2026-12-06T14:30:00",
  "project": "…",
  "tables": [{
    "id": "panels", "title": "Tủ", "kind": "fixed",
    "nameField": "PANEL NAME NEW", "filters": ["GROUP"], "extras": ["PANEL TYPE"],
    "fields": [{ "name": "Put in position", "group": "INSTALLATION", "type": "date", "access": "input",
                 "options": [], "mark": "", "required": false, "link": "" }],
    "rows": [{ "id": "T0001", "v": { "PANEL NAME NEW": "MV-A01", "Put in position": "2026-11-09" } }]
  }]
}
```

`type`: `date | mark | text | number | choice | link`. Ngày luôn là `yyyy-mm-dd`. Ô trống thì không có khóa trong `v`.

## Điện thoại → Excel: `capnhat_<người>_<yyyymmdd-hhmm>.json`

```json
{
  "format": "site-update-changes/1",
  "batchId": "B-<thiết bị>-<thời điểm>",
  "device": "d7k2", "user": "Huy", "createdAt": "2026-12-06T16:05:00", "basedOn": "E20261206-143000-1234",
  "changes": [{ "table": "panels", "row": "T0001", "field": "Leveling and fixing",
                "old": "", "new": "2026-12-06", "at": "2026-12-06T15:40:00" }],
  "newRows": [{ "table": "pending", "id": "N-d7k2-0003", "at": "…", "v": { "Description": "…" } }]
}
```

- `old` = giá trị điện thoại thấy lúc nhận file xuất. Mỗi ô chỉ có một thay đổi (giá trị cuối cùng).
- Khi nhập: ô Excel đang = `old` → ghi `new`; đang = `new` → bỏ qua (đã giống); khác cả hai → **xung đột**, không ghi,
  đưa vào sheet *Cần xem lại*. Ô có công thức không bao giờ bị ghi.
- `batchId` đã nhập rồi (có trong sheet *Nhật ký*) → bỏ qua cả file. Nhiều file nhập theo thứ tự `createdAt`.
- Dòng mới (`newRows`) thêm vào cuối bảng, chép định dạng + công thức của dòng trên; `id` giữ nguyên làm ID.
