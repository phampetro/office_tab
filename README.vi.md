<div align="center">
  <img src="assets/icon_preview.png" alt="OfficeTab RS Logo" width="110" />
  <h1>OfficeTab RS</h1>
  <p><strong>Trình gom tab siêu nhẹ cho Microsoft Word, Excel &amp; PowerPoint trên Windows — viết bằng Rust + Win32 API thuần.</strong></p>

  <p>
    <a href="README.md">English</a> &nbsp;|&nbsp; <strong>Tiếng Việt</strong>
  </p>

  <p>
    <img src="https://img.shields.io/badge/Language-Rust-orange?style=flat-square&logo=rust" alt="Rust" />
    <img src="https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-0078D6?style=flat-square&logo=windows" alt="Windows" />
    <img src="https://img.shields.io/badge/Binary-~445%20KB-2EA043?style=flat-square" alt="Size" />
    <img src="https://img.shields.io/badge/RAM-~2--4%20MB-1F6FEB?style=flat-square" alt="RAM" />
    <img src="https://img.shields.io/badge/DPI-Per--Monitor%20V2-8957E5?style=flat-square" alt="DPI" />
    <img src="https://img.shields.io/badge/i18n-EN%20%2F%20VI-0969DA?style=flat-square" alt="Song ngữ" />
  </p>
</div>

---

## Tại sao lại là OfficeTab RS?

Các add-in gom tab truyền thống cho Microsoft Office thường móc trực tiếp vào luồng UI (COM Add-in), dễ gây **giật, lag hoặc vỡ giao diện** khi kéo cửa sổ qua lại trên hệ thống **2 màn hình** (đặc biệt khi khác độ phân giải hoặc % scale DPI).

**OfficeTab RS** chạy như một tiến trình Win32 độc lập siêu nhẹ (~445 KB, ~2–4 MB RAM, 0% CPU khi đứng yên):
- **Không dùng `SetParent`:** Không bao giờ làm hỏng Ribbon, menu chuột phải hay kéo thả của Office.
- **Không che giao diện Office:** Khi phóng to (Maximize), tự đẩy cửa sổ Office xuống đúng chiều cao thanh tab (`30px`) để giữ nguyên 100% thanh `AutoSave / Save / Undo / Search`.
- **Mượt trên đa màn hình:** Hỗ trợ `Per-Monitor DPI Awareness V2`, di chuyển cửa sổ + thanh tab đồng bộ trong 1 khung hình nguyên tử (`DeferWindowPos`), 0 cấp phát bộ nhớ trên đường nóng (hot path).

---

## Tính năng nổi bật

| Nhóm chức năng | Chi tiết |
| :--- | :--- |
| **Gom tab riêng theo từng app** | Tự động gom các cửa sổ **Word** (`OpusApp`), **Excel** (`XLMAIN`), **PowerPoint** (`PPTFrameClass`) với màu nhấn đặc trưng (Xanh dương / Xanh lá / Cam đỏ). |
| **Kéo thả như trình duyệt web** | • **Kéo ngang trên tab:** đổi thứ tự tab có vạch chỉ báo vị trí thả.<br>• **Kéo dọc tab ra ngoài:** tách thành cửa sổ độc lập (kéo thẳng sang màn hình 2).<br>• **Kéo tab thả vào thanh tab cùng loại:** gộp vào đúng khe chèn.<br>• **Kéo khoảng trống dải tab:** di chuyển toàn bộ cửa sổ mượt mà. |
| **Đổi tên trực tiếp & Mở thư mục** | Trên tab đang mở có sẵn 2 nút vector sắc nét:<br>• **Thư mục (`📁`):** Mở Windows Explorer và tô chọn đúng file.<br>• **Bút chì (`✎`):** Sửa tên file **trực tiếp ngay trên tab** (`Enter` để lưu, `Esc` để hủy).<br>• Hỗ trợ cả file lưu cục bộ lẫn file đồng bộ **OneDrive / SharePoint** (giải mã URL tiếng Việt có dấu). |
| **Tạo tab mới & Đóng tab thông minh** | • Nút **`+`** sau tab cuối: mở nhanh file trắng mới (`Ctrl+N`).<br>• Nút **`▾`** cạnh nút thu nhỏ: **Đóng tab hiện tại** / **Đóng tất cả tab khác**.<br>• Nút **`×`** góc phải cửa sổ: tự hỏi xác nhận đóng **1 tab hiện tại** hay **tất cả tab** khi có từ 2 tab trở lên. |
| **Hiển thị tinh tế** | • Tên file dài tự rút gọn `...` **ở giữa** để đọc được cả phần đầu lẫn hậu tố phiên bản.<br>• Rê chuột hiện **Tooltip** xem đầy đủ tên file.<br>• Tự động theo **Dark / Light Mode** của Windows. |
| **Khay hệ thống & Song ngữ** | Gọn gàng với 3 mục: bật/tắt **Khởi động cùng Windows**, chuyển nhanh ngôn ngữ **Tiếng Việt ↔ English** (tự lưu trong Registry), và **Thoát** (luôn tự động khôi phục toàn bộ cửa sổ Office khi thoát hoặc gặp sự cố). |

---

## Hướng dẫn sử dụng nhanh

1. Chạy file `office_tab.exe` (ứng dụng chạy ngầm ở khay hệ thống **System Tray**, không hiện cửa sổ dòng lệnh).
2. Mở các file **Word / Excel / PowerPoint** như bình thường — thanh tab sẽ tự gắn sát phía trên cửa sổ.
3. Các thao tác nhanh:
   - **Click tab:** chuyển nhanh giữa các file.
   - **Click chuột giữa / dấu `×` trên tab:** đóng riêng file đó (vẫn hiện hỏi Save nếu chưa lưu).
   - **Double-click khoảng trống dải tab:** phóng to / khôi phục kích thước cửa sổ.
   - **Click chuột phải icon ở System Tray:** bật **Khởi động cùng Windows**, đổi ngôn ngữ **EN / VI**, hoặc **Thoát**.

---

## Kiến trúc mã nguồn

```text
office_tab/
├── Cargo.toml           # Cấu hình crate `windows` 0.58 & tối ưu kích thước (LTO, strip, opt-level = "s")
├── build.rs             # Biên dịch & nhúng icon đa độ phân giải bằng `windres`
├── assets/
│   ├── app.ico          # Icon 16×16 → 256×256 cho .exe & System Tray
│   ├── app.rc           # Windows resource script
│   └── icon_preview.png # Ảnh xem trước logo
└── src/
    ├── main.rs          # Điểm vào, Per-Monitor DPI v2, Single-Instance Mutex, WinEvent hooks
    ├── office.rs        # Nhận diện cửa sổ Office, DWM bounds, Z-order, SendInput (Ctrl+N)
    ├── manager.rs       # Quản lý đa nhóm tab, tách/gộp, giữ khung cửa sổ & DeferWindowPos
    ├── tab_bar.rs       # Vẽ thanh tab GDI double-buffered, middle-ellipsis, tooltip, ghost drag
    ├── file_ops.rs      # Truy vấn Windows ROT (Local & OneDrive), mở Explorer, sửa tên inline
    ├── i18n.rs          # Song ngữ Tiếng Việt / English (lưu Registry HKCU)
    └── tray.rs          # Icon System Tray, khởi động cùng Windows & chuyển ngôn ngữ EN/VI
```

---

## Build từ mã nguồn

**Yêu cầu:**
- [Rust toolchain](https://rustup.rs/) (`x86_64-pc-windows-gnu`)
- `windres` (đi kèm MinGW / WinLibs) để nhúng icon ứng dụng

```powershell
git clone https://github.com/phampetro/office_tab.git
cd office_tab
cargo build --release
```

File thực thi sau khi build nằm tại: `target\release\office_tab.exe`.
