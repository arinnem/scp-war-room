# SCP War Room

GitHub Pages cho SCP (Sun Construction Platform).

- dtxd-flow/ : Sơ đồ toàn trình dự án ĐTXD (nam-flow). Nguồn build: E:/Coding/.agent/projects/scp (tools/build_page.py từ nam-flow-dtxd-db-v1.xlsx). Mỗi lần đổi Excel DB: build lại nam-flow-dtxd.html, chép đè dtxd-flow/index.html, commit và push.
- dashboard/ : Dashboard War room. Đọc file Google "SCP War Room – Public" qua `?sheet=<ID>`; không có ID (hoặc `?src=local`) thì hiện dữ liệu mẫu trong dashboard/data.
- apps-script/ : Mã Google Apps Script gắn vào Google Sheet "SCP War Room" (Form, trang xác nhận QR/link, SLA + mặc nhiên đồng ý, soạn email cho Tổ Thư ký, bản tin, điểm đóng góp). Hướng dẫn: docs/HUONG-DAN-CAI-DAT.md.
- docs/ : Hướng dẫn cài đặt và văn bản "Cách thức làm việc của dự án SCP".
- tests/ : `node --test tests/*.test.js` (lõi logic, bản tin, luồng đầu-cuối trên môi trường Apps Script mô phỏng). `node tools/make-mock.js` sinh lại dữ liệu mẫu.

Lưu ý: repo công khai, ai có link cũng xem được. Chỉ đưa dữ liệu mẫu vào repo; dữ liệu thật nằm trong Google Sheet.
