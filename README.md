# Site Update: nhập liệu công trường bằng điện thoại, Excel giữ công thức

File Excel dự án (tủ, hạng mục, pending) vẫn là bản gốc trên máy tính. Điện thoại chỉ nhập liệu, không cần mạng:

```
Excel ── [Xuất cho điện thoại] ──> file .json ──(Zalo/email/USB)──> app điện thoại
app  ── phiếu cập nhật .json ──(Zalo/email/USB)──> Excel [Nhập cập nhật]
```

- Bảng / cột nào được nhập khai báo trong sheet **Cài đặt** của file Excel: đổi file, thêm cột không cần sửa code.
- Add-in chỉ ghi vào cột khai báo "Nhập", **không ghi ô có công thức**, ô bị sửa ở hai nơi thì đưa vào sheet
  **Cần xem lại**; mọi thay đổi ghi ở sheet **Nhật ký**. Nhiều người cùng gửi phiếu được.
- Chi tiết định dạng: [docs/FORMAT.md](docs/FORMAT.md).

| Thư mục | Nội dung |
|---|---|
| `addin/src/*.bas` | Mã VBA của add-in (viết có dấu; `build.mjs` chuyển sang dạng VBA đọc được) |
| `addin/build.ps1` | Đóng gói → `dist/SiteUpdate.xlam` (thêm tab **Công trường** trên thanh menu Excel) |
| `dist/SiteUpdate.xlam` | Add-in để cài |
| `samples/mau_du_an.xlsx` | File mẫu dữ liệu giả + sheet Cài đặt mẫu (tạo bằng `tools/make-sample.ps1`) |
| `tools/test-addin.ps1` | Chạy thử toàn bộ: kiểm tra Cài đặt → xuất → 3 phiếu giả (có xung đột, ô công thức) → nhập |
| `app/` | App điện thoại (PWA, không cần mạng): `store.js` = logic (test: `node --test tests/`), `app.js` = giao diện. Sửa thì tăng `VERSION` trong `app/sw.js` |

## Cài add-in

1. Chép `SiteUpdate.xlam` vào một thư mục cố định (vd. `Documents\Excel Add-ins`).
2. Chuột phải file → Properties → tích **Unblock** (nếu có) → OK. File nhận qua email / Zalo bị Windows chặn macro.
3. Excel → File → Options → Add-ins → Manage: Excel Add-ins → Go… → Browse… → chọn file → OK.
4. Trên thanh menu xuất hiện tab **Công trường**. Cập nhật bản mới: đóng Excel, chép đè file.

## Build / test (cần Excel, Node)

Excel phải bật tạm *Trust access to the VBA project object model* (File → Options → Trust Center → Trust Center
Settings → Macro Settings) khi build/test; xong thì tắt lại.

```powershell
powershell -ExecutionPolicy Bypass -File addin\build.ps1
powershell -ExecutionPolicy Bypass -File tools\test-addin.ps1 $env:TEMP\su-test
```
