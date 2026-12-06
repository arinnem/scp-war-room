# SCP War Room

GitHub Pages cho SCP (Sun Construction Platform).

- dtxd-flow/ : Sơ đồ toàn trình dự án ĐTXD (nam-flow). Nguồn build: E:/Coding/.agent/projects/scp (tools/build_page.py từ nam-flow-dtxd-db-v1.xlsx). Mỗi lần đổi Excel DB: build lại nam-flow-dtxd.html, chép đè dtxd-flow/index.html, commit và push.
- dashboard/ : Dashboard War room. Đọc file Google "SCP War Room – Public" qua `?sheet=<ID>`; không có ID (hoặc `?src=local`) thì hiện dữ liệu mẫu trong dashboard/data.
- gantt/ : Kế hoạch triển khai & Biểu đồ Gantt SCP (MVPs & 30 ngày). Hỗ trợ nạp/kéo-thả và xuất file Excel `.xlsx` 5 sheet (`Gantt_Database`, `Weekly_Meetings`, `Prioritized_Blocks_Ref`, `Config_Metadata`, `Summary_Dashboard`) kèm công thức trực tiếp trên trình duyệt, không phụ thuộc CDN ngoài (dùng font `SVN-Gilroy` và logo nội bộ từ `dashboard/`).
- apps-script/ : Mã Google Apps Script gắn vào Google Sheet "SCP War Room" (Form, trang xác nhận QR/link, SLA + mặc nhiên đồng ý, soạn email cho Tổ Thư ký, bản tin, điểm đóng góp). Hướng dẫn: docs/HUONG-DAN-CAI-DAT.md.
- docs/ : Hướng dẫn cài đặt và văn bản "Cách thức làm việc của dự án SCP".
- tests/ : `npm test` (`node --test tests/*.test.js` — 42 test gồm lõi Apps Script, bản tin, luồng đầu-cuối GAS mô phỏng, lịch Gantt ngày làm việc/ngày lễ và đọc/ghi Excel `.xlsx` 5 sheet). `node tools/make-mock.js` sinh lại dữ liệu mẫu.

Lưu ý: repo công khai, ai có link cũng xem được. Chỉ đưa dữ liệu đã được phê duyệt công khai hoặc dữ liệu mẫu vào repo; dữ liệu vận hành chi tiết nằm trong Google Sheet hoặc nạp trực tiếp từ file Excel trên trình duyệt.
