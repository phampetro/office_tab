# OfficeTab RS

Công cụ gom tab siêu nhẹ cho **Microsoft Word, Excel, PowerPoint** trên Windows, viết bằng **Rust + Win32 API thuần** (~305 KB, hỗ trợ Per-Monitor DPI v2 cho màn hình kép).

## Tính năng chính
- **Gom tab riêng theo từng ứng dụng:** Word (`OpusApp`), Excel (`XLMAIN`), PowerPoint (`PPTFrameClass`).
- **Mượt trên đa màn hình (Dual Monitor):** Hỗ trợ `Per-Monitor DPI Awareness V2`, di chuyển cửa sổ không vẽ lại CPU, không che thanh công cụ/Quick Access Toolbar khi phóng to (Maximize).
- **Kéo thả như trình duyệt web:**
  - Kéo ngang để đổi thứ tự tab.
  - Kéo dọc một tab ra khỏi thanh tab để tách thành cửa sổ độc lập (kéo thẳng sang màn hình 2).
  - Kéo thanh tab thả chồng lên thanh tab cùng loại để gộp lại.
- **Cụm nút điều khiển (`—`, `☐`/`❐`, `×`):** Thu nhỏ, phóng to/khôi phục, và cảnh báo chọn đóng **1 tab hiện tại** hoặc **tất cả tab** khi bấm đóng nhóm nhiều tab.
- **Giao diện hiện đại & an toàn:** Tự theo Dark/Light mode của Windows, màu nhấn riêng cho Word/Excel/PPT, tự động khôi phục lại toàn bộ cửa sổ Office khi thoát app.

## Build từ mã nguồn
Yêu cầu: Rust toolchain (`x86_64-pc-windows-gnu`) và `windres` (để nhúng icon).

```powershell
cargo build --release
```

File thực thi nằm tại: `target\release\office_tab.exe`.
