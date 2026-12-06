# SCP War Room

GitHub Pages cho SCP (Sun Construction Platform).

- `dtxd-flow/` : Sơ đồ toàn trình dự án ĐTXD (nam-flow). Nguồn build: `E:/Coding/.agent/projects/scp` (`tools/build_page.py` từ `nam-flow-dtxd-db-v1.xlsx`). Mỗi lần đổi Excel DB: build lại `nam-flow-dtxd.html`, chép đè `dtxd-flow/index.html`, commit và push.
- `dashboard/` : Dashboard War room. Đọc file Google **"SCP War Room – Public"** thống nhất (`P_TongQuan`, `P_Gantt_Database`, `P_Weekly_Meetings`, `P_XacNhan`, `P_TieuBan`) qua `?sheet=<ID>`; không có ID (hoặc `?src=local`) thì hiện dữ liệu mẫu trong `dashboard/data/`. Có nút chuyển nhanh sang `../gantt/` giữ nguyên `?sheet=<ID>`.
- `gantt/` : Kế hoạch triển khai & Biểu đồ Gantt SCP (MVPs & 30 ngày) — chạy chung trên **1 bộ dữ liệu chủ duy nhất** với Dashboard:
  - **Chế độ Google Sheet trực tiếp** (`?sheet=<PUBLIC_SHEET_ID>`): đọc trực tiếp 5 tab Public (`P_TongQuan`, `P_Gantt_Database`, `P_Weekly_Meetings`, `P_Prioritized_Blocks_Ref`, `P_Config_Metadata`), tự làm mới mỗi 10 phút và chỉ hiển thị 1 trạng thái duy nhất (`● Google Sheet · <giờ cập nhật>`).
  - **Chế độ Offline & Xuất gói kép (`.zip`)**: xuất 1 file `.zip` chứa **cả 2 tệp đồng bộ**: (1) file HTML chạy độc lập qua `file://` đã nhúng sẵn font `SVN-Gilroy` (base64), logo và dữ liệu hiện tại (không cần mạng, không CDN ngoài, vẫn chỉnh sửa & nạp/xuất lại được) và (2) file Excel `.xlsx` 5 sheet (`Gantt_Database`, `Weekly_Meetings`, `Prioritized_Blocks_Ref`, `Config_Metadata`, `Summary_Dashboard`) kèm công thức động (`WORKDAY.INTL`, `NETWORKDAYS.INTL`, `MIN`/`MAX`, `COUNTIF`) và các cột vận hành War Room.
- `apps-script/` : Mã Google Apps Script gắn vào Google Sheet **"SCP War Room"** (1 bộ dữ liệu chủ duy nhất gồm 5 tab Gantt mở rộng cột War Room, không trùng lặp `DauViec`/`Hop`/`LichTuan`/`NgayNghi`; 3 Google Form; trang xác nhận QR/link; SLA + mặc nhiên đồng ý; soạn email; bản tin; điểm đóng góp; và sidebar `GanttImport.html` để nạp ngược file `.xlsx` đã sửa offline vào Google Sheet theo khóa `WBS`/`MaHop` và tự cập nhật Public). Xem `docs/HUONG-DAN-CAI-DAT.md`.
- `docs/` : Hướng dẫn cài đặt và văn bản "Cách thức làm việc của dự án SCP".
- `tests/` & `tools/` : `npm test` (`node --test tests/*.test.js` — 46 test gồm lõi Apps Script, bản tin, luồng đầu-cuối GAS mô phỏng trên 1 bộ dữ liệu chủ, lịch Gantt, đọc/ghi `.xlsx` 5 sheet & Public CSV, đóng gói Offline HTML+Excel `.zip`). `node tools/make-mock.js` sinh lại dữ liệu mẫu trong `dashboard/data/`; `node tools/sync-gantt-seed.js <file.xlsx>` kiểm tra đối chiếu mẫu v4.

Lưu ý: repo công khai, ai có link cũng xem được. File Public và file `.xlsx` xuất offline tuyệt đối không chứa email, token, họ tên cá nhân hay `PhuTrach_MaTV`/`ThanhPhan_MaTV`.
