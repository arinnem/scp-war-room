# Quản lý tiến độ SCP – Hướng dẫn cài đặt và vận hành (Tổ Thư ký dự án SCP)

## 1. Thành phần (1 bộ dữ liệu chủ duy nhất)

| Thành phần | Vai trò | Ai xem/sửa |
|---|---|---|
| Google Sheet **"Quản lý tiến độ SCP"** (file chính) | Kho dữ liệu chủ duy nhất: 5 tab Gantt chuẩn v4 (`Gantt_Database`, `Weekly_Meetings`, `Prioritized_Blocks_Ref`, `Config_Metadata`, `Summary_Dashboard`) mở rộng cột vận hành + các tab quản trị (`CauHinh`, `LoaiXN`, `DM_TieuBan`, `DM_ThanhVien`, `DiemDanh`, `KetLuan`, `XacNhan`, `CapNhatNgay`) | Tổ Thư ký (sửa) |
| 3 Google Form | Cập nhật tuần – hạn 14:00 thứ Sáu (`Gantt_Database`), đăng ký lịch tuần (`Weekly_Meetings`), biên bản họp (`DiemDanh` + `KetLuan` + `XacNhan`) | Thành viên / thư ký tiểu ban (không cần đăng nhập) |
| Trang xác nhận (ứng dụng web Apps Script) | Người nhận email quét QR / bấm link để Xác nhận hoặc Không đồng ý | Người có link riêng |
| File **"Quản lý tiến độ SCP – Public"** | Snapshot công khai thống nhất 7 tab (`P_TongQuan`, `P_Gantt_Database`, `P_Weekly_Meetings`, `P_Prioritized_Blocks_Ref`, `P_Config_Metadata`, `P_XacNhan`, `P_TieuBan`) — không token, không email, không tên cá nhân, không `PhuTrach_MaTV`/`ThanhPhan_MaTV` | Ai có link (chỉ xem) |
| File **"Quản lý tiến độ SCP – Đóng góp thành viên"** | Điểm đóng góp tuần, ghi nhận chủ động | Chỉ Ban Triển khai + Tiểu ban Thanh tra & KSRR |
| Cổng Quản lý tiến độ SCP / Dashboard / Gantt | `https://arinnem.github.io/scp-war-room/?sheet=ID_FILE_PUBLIC` (tự chuyển thẳng tới trang Tổng quan `dashboard/?sheet=...`; từ đó bấm `Biểu đồ Gantt ›` và quay lại bằng nút `← Tổng quan`) | Thành viên dự án |

## 2. Cài đặt (khoảng 15 phút, làm một lần)

1. Tạo Google Sheet trống, đặt tên `"Quản lý tiến độ SCP"`. (Bản cũ tên "SCP War Room": đổi tên file không ảnh hưởng liên kết; hệ thống nhận file theo ID.)
2. Mở **Tiện ích mở rộng → Apps Script**. Tạo các file và dán nội dung tương ứng trong thư mục `apps-script/`:
   - Script (`.gs`): `Core.gs`, `Reports.gs`, `Qr.gs`, `Phieu.gs`, `Outlook.gs`, `LichHop.gs`, `Code.gs`, `Setup.gs` (lấy từ file `.js` cùng tên).
   - Giao diện (`.html`): `Confirm.html`, `Composer.html`, `Report.html`, `GanttImport.html`, `PhieuPage.html`, `PhieuKetQua.html`, `PhieuLinks.html`, `NguoiBaoCao.html`, `TbPage.html`, `TbMa.html`, `HopThuEml.html`, `BaoCaoTB.html`.
   - Bật **"Hiển thị tệp kê khai appsscript.json"** trong Cài đặt dự án rồi dán nội dung `appsscript.json`.
3. Chọn hàm `setup` → **Chạy** → cấp quyền (Sheets, Forms, Drive, gửi email). Khi xong:
   - Hệ thống tự khởi tạo đủ 5 tab Gantt từ bộ mẫu chuẩn `SCP_Gantt_MVPs_Resilient_Database-v4.xlsx` kèm công thức Google Sheets động (`WORKDAY.INTL`, `NETWORKDAYS.INTL`, `MIN`/`MAX`, `COUNTIF`, và công thức gộp tiến độ `TrangThai`/`Pct_HoanThanh` 3 cấp WBS) và **khóa Data Validation dạng danh sách chọn (Dropdown)** cho mọi cột chuẩn (`Row_Type`, `CauPhan`, `Priority`, `Show_Gate_Line`, `MaTB`, `PhuTrach_MaTV`, `TrangThai`, `Pct_HoanThanh` 0–100, `NghiemThu`...).
   - **Quy tắc gán Cấu phần (`CauPhan`):** Mỗi đầu việc (`Row_Type = task`) **bắt buộc** thuộc 1 trong 3 cấu phần `Quy trình`, `Dữ liệu`, `Số hóa` (`Chung` chỉ dùng cho dòng nhóm/giai đoạn `Row_Type = phase`). Nếu nhập thiếu hoặc `Chung` trên dòng đầu việc, hệ thống tự gợi ý theo `MaTB`/`DM_TieuBan` hoặc gắn cờ `Validation_Warning`.
   - Nếu nâng cấp từ file Google Sheet cũ, `setup()` tự xóa các tab cũ (`DauViec`, `Hop`, `LichTuan`, `NgayNghi` và `P_DauViec`, `P_Lich` ở file Public), giữ nguyên `CauHinh`, và cài thêm trigger `onSheetEditHandler` để đồng bộ tức thì lên trang Quản lý tiến độ SCP mỗi khi sửa trực tiếp trên Sheet.
   - Nhật ký và tab `CauHinh` hiển thị link 3 Form, `DASHBOARD_URL` và `GANTT_URL` đã gắn sẵn `?sheet=<PUBLIC_SHEET_ID>`.
   - **Áp dụng / khôi phục ô chọn (Dropdown):** Chọn menu **Quản lý tiến độ SCP → "Áp dụng / khôi phục ô chọn (Dropdown)"** (hoặc hàm `menuApplyValidations`) bất cứ lúc nào nếu cần gắn lại toàn bộ Data Validation cho Sheet. Mọi thao tác `importGanttPayload` hay `clearGanttData` đều tự động bảo toàn các ô chọn này.
   - **Xóa sạch dữ liệu Gantt/họp để nạp file Excel mới (`clearGanttData`):** Chọn menu **Quản lý tiến độ SCP → "Xóa sạch dữ liệu Gantt (về trạng thái trống)"** (hoặc chạy hàm `clearGanttData`). Hàm này xóa toàn bộ dữ liệu trên 5 tab Gantt, `DiemDanh`, `KetLuan` và làm trống các tab Public tương ứng, **giữ nguyên** `DM_ThanhVien`, `DM_TieuBan`, `CauHinh` (gồm `GANTT_SYNC_KEY`, Form IDs, `WEB_APP_URL`), `LoaiXN`, toàn bộ quy tắc Dropdown và `P_TongQuan.webAppUrl`.
   - **Thay thế sạch toàn bộ việc cũ bằng dữ liệu v4:** Nếu muốn nạp lại bộ mẫu chuẩn v4, chọn hàm `replaceWithV4Template` → **Chạy** (hoặc dùng menu **Quản lý tiến độ SCP → "Xóa việc cũ & nạp mẫu chuẩn v4"**).
4. **Triển khai → Triển khai mới → Ứng dụng web**: Thực thi với tư cách **"Tôi"**; Ai có quyền truy cập **"Bất kỳ ai"**. Bấm Triển khai.
   Mỗi lần sửa mã: **Quản lý các lần triển khai → Chỉnh sửa → Phiên bản mới** (giữ nguyên địa chỉ web).
5. Tải lại Google Sheet → xuất hiện menu **"Quản lý tiến độ SCP"**.
6. Thay dữ liệu MẪU bằng dữ liệu thật trong `DM_TieuBan`, `DM_ThanhVien` (email công ty, vai trò "Trưởng tiểu ban", cột Ban Triển khai), dùng ô chọn dropdown để gán `CauPhan` (`Quy trình` / `Dữ liệu` / `Số hóa`), `MaTB`, `PhuTrach_MaTV` trên `Gantt_Database` và `MaTB`, `ThanhPhan_MaTV` trên `Weekly_Meetings`.
   Sau đó chọn menu **Quản lý tiến độ SCP → "Làm mới danh sách chọn trong Form"** và **"Cập nhật dashboard & Gantt ngay"**.
7. Gửi thử: tạo một mã XN cho chính email của mình, dán vào Outlook (bản cài và bản web), kiểm tra ảnh QR hiển thị, quét bằng điện thoại.

## 3. Làm việc Offline & Nạp ngược file Excel vào Google Sheet

1. **Xuất gói Offline (từ trang `/gantt/`):**
   - Bấm **"Xuất Offline (HTML + .xlsx)"** để tải về 1 file `SCP_Gantt_Offline_YYYY-MM-DD.zip` chứa đồng thời:
     - `SCP_Gantt_Offline_YYYY-MM-DD.html`: mở trực tiếp trên trình duyệt không cần mạng (`file://`), giữ nguyên giao diện Sun Group Warm Amber, font `SVN-Gilroy` và logo (đã nhúng base64), vẫn xem/lọc theo Cấu phần/Trạng thái, chỉnh sửa nhanh tiến độ `%` và nạp/xuất lại `.xlsx` hoặc `.zip`.
     - `SCP_Gantt_MVPs_Resilient_Database-v4.xlsx`: sổ làm việc Excel 5 sheet đầy đủ công thức (`Gantt_Database`, `Weekly_Meetings`, `Prioritized_Blocks_Ref`, `Config_Metadata`, `Summary_Dashboard`), định dạng ngày `yyyy-mm-dd`, hỗ trợ công thức WBS 3 cấp và gắn sẵn **Data Validation dropdown** ngay trong file Excel.
2. **Nạp ngược file `.xlsx` hoặc sửa trực tiếp trên `/gantt/` lên Google Sheet:**
   - **Cách A — Trực tiếp ngay trên trang `/gantt/` (khuyên dùng):**
     - Mở `/gantt/?sheet=<PUBLIC_SHEET_ID>` → bấm **"Nạp .xlsx"** (hoặc kéo-thả file `.xlsx` mới vào trang; hoặc bấm vào một đầu việc → **Chỉnh sửa nhanh** `CauPhan`, `MaTB`, `TrangThai`, `Pct_HoanThanh` rồi bấm **"↑ Lưu lên Google Sheet"**).
     - Hộp thoại **Đồng bộ dữ liệu lên Google Sheet Quản lý tiến độ SCP** mở tự động → nhập mã bí mật `GANTT_SYNC_KEY` → bấm **"Đồng bộ lên Google Sheet"**.
     - **Tự đồng bộ không cần nhập lại mã (Link Bookmark quản trị riêng):** Bấm **"Chép link Bookmark tự đồng bộ"** trong hộp thoại đồng bộ (hoặc lưu dấu trang riêng dạng `https://arinnem.github.io/scp-war-room/?sheet=<PUBLIC_SHEET_ID>#key=<GANTT_SYNC_KEY>`). Khi mở từ Bookmark này, trình duyệt tự nạp mã vào `sessionStorage`, **xóa ngay `#key=...` khỏi thanh địa chỉ** để tránh lộ khi chia sẻ màn hình, và mỗi lần kéo-thả/chọn file `.xlsx` trên `/gantt/` sẽ tự đồng bộ thẳng lên Google Sheet không hỏi lại mã.
     - Yêu cầu điều kiện một lần duy nhất: đã cập nhật `Code.gs`/`Setup.gs` và **Triển khai Ứng dụng web** (Thực thi: Tôi; Ai có quyền truy cập: Bất kỳ ai), sau đó chạy **"Cập nhật dashboard & Gantt ngay"** để `P_TongQuan` có `webAppUrl`.
   - **Cách B — Từ sidebar ngay trong Google Sheet:**
     - Mở Google Sheet **"Quản lý tiến độ SCP"** → menu **Quản lý tiến độ SCP → "Nạp file .xlsx Gantt offline"** (mở sidebar bên phải).
     - Chọn hoặc kéo-thả file `.xlsx` đã chỉnh sửa → kiểm tra bản xem trước số hạng mục/lịch họp/block → bấm **"Nạp vào Google Sheet & Cập nhật Public"**.
   - **Chuẩn hóa ngày, tiến độ % & WBS 3 cấp khi nạp Excel:** Bộ nạp tự phân tích toàn bộ ô ngày (`yyyy-mm-dd`, `dd/mm/yyyy`, `mm/dd/yyyy`, OOXML `t="d"`), chuẩn hóa giá trị `%` trong Excel (`0.5` định dạng `%` → `50`), tự gán/chuẩn hóa `CauPhan` (không để đầu việc bị `Chung`), hỗ trợ đầu việc con 3 cấp (`2` → `2.3` → `2.3.1`), tự giữ/khôi phục dropdown và ghi thống nhất chuẩn `yyyy-mm-dd`.
   - Cả 2 cách đều dùng chung hàm `importGanttPayload`: ghi lại 5 tab Gantt kèm công thức động, **tự giữ nguyên** các cột vận hành hiện có (`TrangThai`, `Pct_HoanThanh`, `Link_SanPham`, `PhuTrach_MaTV`, `Ngay_HoanThanh`, `NghiemThu`, `MaXN`) theo đúng khóa `WBS` / `MaHop` (trừ khi tích chọn ghi đè trạng thái — khi sửa tiến độ trên `/gantt/` hệ thống tự gợi ý tích sẵn ô này), làm mới danh sách Form và tự cập nhật file `"Quản lý tiến độ SCP – Public"` ngay lập tức.

## 4. Nhịp vận hành

| Khi nào | Ai | Làm gì |
|---|---|---|
| Hằng tuần, **trước 14:00 thứ Sáu** | Người phụ trách đầu việc; với đầu việc giao cả tiểu ban (`Loai_PhuTrach = Tiểu ban`) là **Đầu mối cập nhật** của tiểu ban | Gửi Form "Cập nhật công việc hằng tuần" cho MỖI đầu việc đang làm (trạng thái, %, bước tiếp theo, ngày dự kiến xong, mức rủi ro Xanh/Vàng/Đỏ). Nộp đúng hạn được tính vào điểm "đúng deadline". Thư ký/PM vẫn có thể sửa trực tiếp `TrangThai` / `Pct_HoanThanh` trên Google Sheet (trigger `onEdit` tự đồng bộ % ↔ Trạng thái, gộp WBS 3 cấp và đẩy ra Dashboard/Gantt ngay) hoặc sửa trên `/gantt/` |
| 08:00 thứ Hai | Tổ Thư ký | Menu → **Tải bản nháp Outlook (.eml)**: gửi báo cáo công việc kiêm nhắc cập nhật cho người phụ trách từng tiểu ban (cùng các email cá nhân) |
| Sau 14:00 thứ Sáu | Tổ Thư ký | Menu → **Tải bản nháp Outlook (.eml)**: gửi báo cáo tuần của từng tiểu ban |
| Trong 24 giờ sau họp | Thư ký tiểu ban | Gửi Form "Biên bản: điểm danh và kết luận cuộc họp" (cập nhật `Weekly_Meetings`, `DiemDanh`, `KetLuan`, `XacNhan`) |
| Hằng ngày, trước 17:00 | Tổ Thư ký | Menu → Soạn email xác nhận: gửi email mới và email nhắc từ Outlook, bấm "Đã gửi từ Outlook" |
| 17:30 hằng ngày | Tổ Thư ký | Menu → Soạn Tin nhanh hôm nay → gửi toàn ban |
| Trước 12:00 thứ Sáu | Thư ký các tiểu ban | Gửi Form "Đăng ký lịch tuần tới" (ghi vào `Weekly_Meetings`) |
| 15:00 thứ Sáu | Hệ thống | Tự tính điểm đóng góp tuần vào file Đóng góp (trạng thái Chờ duyệt) |
| Trước 17:00 thứ Sáu | Tổ Thư ký | Gửi Lịch tuần tới (toàn ban), Bản tin tuần (toàn ban), Báo cáo tuần (chỉ Ban Triển khai) |
| Thứ Sáu – thứ Hai | Tiểu ban Thanh tra & KSRR | Duyệt "Đóng góp thêm", ghi nhận xét, đổi Trạng thái duyệt thành "Đã duyệt" |
| Tức thì khi sửa Sheet & mỗi giờ | Hệ thống | `onSheetEditHandler` đồng bộ ngay thay đổi tiến độ/cấu phần ra Public; lịch hằng giờ quét quá hạn SLA và làm mới toàn bộ file Public |

### Cập nhật tuần: cột và danh mục mới (chạy lại `setup` một lần sau khi dán mã mới)

- `setup()` tự thêm tiêu đề các cột mới vào CUỐI tab cũ, không dời cột và không đụng dữ liệu:
  - `Gantt_Database`: `Loai_PhuTrach` (Cá nhân / Tiểu ban / Chính + hỗ trợ), `HoTro_MaTV` (mã TV hỗ trợ, phân tách dấu phẩy), `BuocTiepTheo`, `NgayDuKienXong`, `MucRuiRo` (Xanh / Vàng / Đỏ), `CapNhatLuc` (tự ghi khi nộp Form).
  - `DM_TieuBan`: `Đầu mối cập nhật (Mã TV)` (người chịu trách nhiệm cập nhật đúng hạn cho tiểu ban) và `Tên khác (PIC)` (các cách gọi trong cột PIC, phân tách `;`, ví dụ `G4; Đấu thầu và mua sắm`).
  - `CapNhatNgay`: `Bước tiếp theo`, `Ngày dự kiến xong`, `Mức rủi ro`.
- `setup()` KHÔNG thêm/xóa/đổi tên tiểu ban; chỉ điền `Tên khác (PIC)` còn trống cho tiểu ban đã có: mã cổng trong tên hoặc dạng "Cổng G4" trong Ghi chú (→ `G4`), và cách gọi quen thuộc của tiểu ban chung (Thư ký, Số hóa, Quy trình, Thanh tra & KSRR, Thiết kế). Sau đó Tổ Thư ký chọn người báo cáo cho từng tiểu ban qua menu **Quản lý tiến độ SCP → Chọn người báo cáo cho từng tiểu ban** (một hoặc nhiều người, kể cả người ngoài tiểu ban; ghi vào cột `Đầu mối cập nhật (Mã TV)`, các mã cách nhau dấu phẩy). Người báo cáo cập nhật được mọi đầu việc của tiểu ban, kể cả đầu việc đã ghi người phụ trách riêng (người phụ trách vẫn tự cập nhật được; hạn 14:00 thứ Sáu chỉ tính cho người báo cáo). Để trống thì như mặc định: đầu việc chung do Trưởng tiểu ban, đầu việc riêng do người phụ trách. Nghiệm thu và xác nhận vẫn gửi Trưởng tiểu ban.
- Khi nạp `.xlsx`, đầu việc chưa có `MaTB` được tự gán theo `PIC` (khớp tên hoặc tên khác, ví dụ "Tiểu Ban G4" → tiểu ban có tên khác `G4`).
- Form "Cập nhật công việc hằng ngày" đã tạo trước đây được đổi tên thành "hằng tuần" và thêm 3 câu hỏi mới; câu trả lời cũ giữ nguyên.
- Hạn nộp sửa ở `CauHinh.GIO_HAN_CAP_NHAT_TUAN` (mặc định `14:00`, thứ Sáu). Lịch hằng giờ tự làm mới danh sách chọn trong Form (đầu việc/thành viên mới thêm trên Sheet xuất hiện trong vòng 1 giờ).

### Ai phải cập nhật

- Chỉ thành viên **từ Ban Triển khai xuống các tiểu ban** phải cập nhật tiến độ. Ban Chỉ đạo (`Vai trò` có chữ "Ban Chỉ đạo" trong `DM_ThanhVien`) không có trong ô "Họ tên" của Form cập nhật tuần, không có link phiếu Excel và không bị tính hạn 14:00 thứ Sáu. Ban Chỉ đạo vẫn có trong danh sách điểm danh họp.

### Cập nhật bằng phiếu Excel (song song với Form)

- **Cổng nhập mã ở đầu trang** (`dashboard/cong.js`): mở trang chính, Gantt hoặc Báo cáo BCĐ với `?sheet=` đều phải nhập Mã cập nhật tiểu ban trước, hoặc vào bằng link cá nhân trong email. Nhập một lần, máy đó ghi nhớ cho tới khi bấm **Thoát**; bên trong dùng như cũ, không hỏi lại mã. Mỗi lần mở trang chính, mã đã nhớ được kiểm tra lại ở nền; mã đã đổi thì phải nhập mã mới. Người không thuộc tiểu ban nào (ví dụ Ban Chỉ đạo) cần được cấp một mã: dùng mã của tiểu ban phù hợp hoặc thêm một dòng riêng trong `DM_TieuBan`. Cổng này chặn ở giao diện: ai có link trực tiếp tới file Google Public vẫn đọc được số liệu trong đó.
- **Chế độ demo (không cần mã):** menu **Quản lý tiến độ SCP → Bật / tắt chế độ demo (không cần mã)**, hoặc chọn `Bật` / `Tắt` ở dòng `CHE_DO_DEMO` của tab `CauHinh`. Khi bật: không có cổng nhập mã; bảng Cập nhật tiến độ, Excel, Lịch họp và trang `?tb=1` cho chọn tiểu ban thay cho nhập mã; đồng bộ Gantt không cần `GANTT_SYNC_KEY`. **Dữ liệu vẫn ghi vào Google Sheet thật và ai có link cũng sửa được**, kể cả đồng bộ thay toàn bộ kế hoạch Gantt, nên tắt ngay khi demo xong. Vì không cần mã, họ tên thành viên được thay bằng vai trò. Khôi phục dữ liệu bị sửa nhầm: **Tệp → Lịch sử phiên bản** của Google Sheet. Tắt thì máy chủ từ chối ngay mọi thao tác không có mã; trang đang mở khóa lại ở lần tải kế tiếp (tối đa 10 phút).
- **Đổi mã trong Google Sheet:** sửa cột `Mã cập nhật tiểu ban` của `DM_TieuBan`, có hiệu lực ngay, không cần triển khai lại. Mã từ 6 đến 64 ký tự, không phân biệt hoa thường, không trùng tiểu ban khác. Nên đặt mã khó đoán. Xóa trắng ô thì hệ thống tự sinh mã 32 ký tự khi mở menu **Mã cập nhật tiểu ban**. Nhớ gửi mã mới cho tiểu ban, vì mã cũ hết hiệu lực ngay.
- **Bảng Cập nhật tiến độ trong trang Quản lý tiến độ SCP** (`dashboard/cap-nhat.js`): nút **Cập nhật tiến độ ›** trên trang Tổng quan, hoặc link trong email. Hai cách: **Nhập trực tiếp** (sửa đủ 8 ô của từng đầu việc rồi **Lưu cập nhật**, hợp khi ít đầu việc) và **Dùng Excel** (tải phiếu, điền, nộp lại, hợp khi nhiều đầu việc). **Cả hai cách đều phải có mã trước:** Mã cập nhật tiểu ban, hoặc mã cá nhân nằm sẵn trong link cá nhân. Không có mã thì không mở được danh sách, không tải và không nộp được Excel. **Đổi tiểu ban** quay về màn hình nhập mã, kèm danh sách các tiểu ban đã mở trên máy này để chuyển nhanh. Trình duyệt ghi nhớ mã (`localStorage`) sau khi đóng tab hoặc tắt máy, cho tới khi bấm **Thoát** (chỉ tiểu ban đang mở) hoặc **Thoát tất cả** (ở màn hình nhập mã); người dùng máy chung nên bấm Thoát khi xong. **Đóng** chỉ ẩn bảng: mở lại sẽ vào thẳng tiểu ban mở gần nhất, kể cả khi vừa bấm **Đổi tiểu ban** hoặc **Hủy**. Mất mạng thì bảng hiện **Thử lại**, không hỏi lại mã. Nội dung đã nhập mà chưa lưu được giữ làm bản nháp trên máy đó, Thoát sẽ xóa; bản nháp không ghi đè cập nhật mới hơn của người khác. Ô để trống được giữ nguyên. Dòng đã có người cập nhật sau lúc mở danh sách không bị ghi đè. Danh sách mặc định rút gọn: bấm **Cập nhật** ở từng đầu việc để mở ô nhập, hoặc dùng **Mở tất cả** / **Rút gọn tất cả**. Bảng gọi web app bằng POST (`cnMo`, `cnLichSu`, `cnLuu`, `cnTai`, `cnNop`), nên sau khi đổi mã phải triển khai phiên bản mới của Web app.
- **Lịch sử cập nhật** (mục thứ ba của bảng, hoặc nút **Xem lịch sử** trong từng đầu việc): các lần cập nhật ở `CapNhatNgay` (Form, Excel, nhập trực tiếp) theo từng đầu việc, kể cả đã Hoàn thành: thời điểm, người cập nhật, % trước → sau, việc đã làm, bước tiếp theo, vướng mắc, link. Cần mã như khi cập nhật, vì trang công khai. Lịch sử tra theo mã WBS và không gồm % sửa trực tiếp trên Sheet hay đồng bộ từ Gantt; khi hai số khác nhau, bảng có ghi chú. Không hiện cột "Đóng góp thêm".
- Mỗi người phải cập nhật có **1 link cá nhân**: `dashboard/?sheet=…#phieu=<mã phiếu>` (mã được xóa khỏi thanh địa chỉ ngay khi mở). Link cũ dạng Web app `?u=<mã phiếu>` vẫn dùng được. Mở link → **Dùng Excel** → **Tải phiếu Excel** (file `.xlsx` đã điền sẵn các đầu việc của mình kèm trạng thái, %, bước tiếp theo, ngày dự kiến xong, mức rủi ro hiện tại) → sửa các cột nền trắng trên Excel → lưu → **Nộp phiếu** tại chính link đó.
- Phiếu gồm các đầu việc lá chưa Hoàn thành mà người đó phụ trách (`PhuTrach_MaTV`). Đầu việc giao cả tiểu ban (`Loai_PhuTrach = Tiểu ban`, hoặc chỉ có `MaTB` mà chưa có người phụ trách) vào phiếu của (các) người báo cáo đã chọn cho tiểu ban; chưa chọn thì vào phiếu Trưởng tiểu ban; tiểu ban không có trưởng (ví dụ Tổ Thư ký) thì vào phiếu từng thành viên. Quy tắc này cũng dùng để tính hạn 14:00 thứ Sáu.
- **Phiếu Excel cả tiểu ban (từ trang Quản lý tiến độ SCP):** nút **Cập nhật tiến độ ›** trên trang Tổng quan (trang web app `?tb=1` giữ làm đường dự phòng). Nhập **Mã cập nhật tiểu ban** trước, sau đó mới tải được phiếu, nộp lại (chọn tên người nộp) hoặc nhập trực tiếp. Mã chỉ dành cho người báo cáo đã chọn và Trưởng tiểu ban: menu **Quản lý tiến độ SCP → Mã cập nhật tiểu ban** → **Tải email (.eml)** để gửi mã, **Cấp mã mới** khi đổi người hoặc nghi lộ mã. Dòng đã có người cập nhật sau lúc tải phiếu sẽ không bị ghi đè (báo lại để tải phiếu mới). Mã lưu ở cột `Mã cập nhật tiểu ban` của `DM_TieuBan`, không xuất ra file Public.
- Hạn trên phiếu là 14:00 thứ Sáu tuần này; sau giờ đó (và thứ Bảy, Chủ nhật) phiếu hiện hạn thứ Sáu tuần sau.
- Khi nộp, dòng nào thay đổi được ghi y hệt Form cập nhật tuần (dòng mới ở `CapNhatNgay`, cập nhật `Gantt_Database`, "Hoàn thành – gửi nghiệm thu" tự tạo yêu cầu nghiệm thu); dòng không đổi được bỏ qua. Hệ thống từ chối phiếu của người khác, đầu việc không thuộc phần mình và file không phải `.xlsx`, rồi báo rõ dòng nào bị bỏ qua.
- Tổ Thư ký: menu **Quản lý tiến độ SCP → "Link phiếu Excel cập nhật tuần (từng người)"** liệt kê từng người kèm nút chép người nhận, tiêu đề, nội dung email (đã có link) để dán vào Outlook. Link được lưu ở cột `Mã phiếu cập nhật` (cuối `DM_ThanhVien`, không xuất ra Public). Cấp lại link cho ai: xóa ô đó rồi mở lại menu.
- **Bản nháp Outlook (.eml):** mọi email cần gửi được ghi vào tab `HopThuOutlook` (cột `Ma, Loai, To, Cc, Subject, BodyHtml, TrangThai, TaoLuc, NhapLuc, GhiChu`, trạng thái `Chờ tạo nháp`). `hourlyJob` tự thêm email xác nhận mới/nhắc đến hạn và, từ 08:00 thứ Hai đến trước hạn thứ Sáu, email cập nhật tuần cho người có đầu việc. Menu **"Tải bản nháp Outlook (.eml) cho mọi email cần gửi"** thêm ngay rồi mở màn hình tải: bấm **Tải bản nháp** từng dòng hoặc **Tải tất cả (.zip)** → mở file `.eml` → Outlook bản cài (classic) mở sẵn email mới (người nhận, CC, tiêu đề, nội dung HTML có link; file có dòng `X-Unsent: 1`) → kiểm tra → Gửi. Dòng đã tải chuyển `Đã tạo nháp` (có nút "Tải lại" / "Đưa về chờ"). Màn hình bản tin/báo cáo có nút **"Tải bản nháp Outlook (.eml)"**. Mỗi email có `Ma` duy nhất nên không lặp. Ảnh QR nhúng được bỏ (link xác nhận vẫn còn). Dòng `Đã tạo nháp` quá 14 ngày được dọn khi không còn dòng chờ. Tab này có email và link cá nhân: chỉ ở file chính, không xuất ra Public. Hệ thống không tự gửi.
  - Không dùng Power Automate: connector Office 365 Outlook chỉ tạo nháp được trong hộp thư Exchange Online, còn hộp thư chung đang đặt trên Exchange nội bộ ("REST API is not yet supported for this mailbox"). Outlook web và "New Outlook" chưa mở được file nháp `.eml`: dùng Outlook bản cài.
- **Email tổng hợp "Việc cần làm":** menu **"Soạn email Việc cần làm (tổng hợp mọi người)"** (và tự vào hộp thư `HopThuOutlook` từ 08:00 thứ Hai, mã `VIEC-<hạn thứ Sáu>`) soạn một email gửi mọi người phải nhập liệu, CC hộp thư chung: bảng theo thành viên (đầu việc đang phụ trách, quá hạn, đến hạn trong 7 ngày, chưa cập nhật tuần này, chờ xác nhận) + chi tiết đầu việc quá hạn, đến hạn và yêu cầu xác nhận đang chờ. "Chưa cập nhật tuần này" = đầu việc chưa có bản cập nhật (Form hoặc phiếu) từ 00:00 thứ Hai. Email cập nhật tuần riêng từng người cũng liệt kê đầu việc quá hạn / đến hạn trong 7 ngày của người đó (tối đa 15 dòng mỗi nhóm). Tổ Thư ký xem bảng tổng hợp rồi chọn gửi các email cần thiết.
- **Báo cáo từng tiểu ban** (thêm vào các email cá nhân, không thay thế): mỗi tiểu ban có một email **báo cáo công việc** kiêm nhắc cập nhật cho cả tiểu ban, và một email **báo cáo tuần**. Người nhận là người phụ trách tiểu ban, CC hộp thư chung.
  - `hourlyJob` tự đưa vào `HopThuOutlook`: báo cáo công việc (mã `TBVIEC-<hạn thứ Sáu>-<mã tiểu ban>`) từ 08:00 thứ Hai đến hạn thứ Sáu; báo cáo tuần (mã `TBTUAN-…`) từ sau hạn thứ Sáu đến hết Chủ nhật. Hệ thống không tự gửi.
  - Xem trước hoặc tải bất cứ lúc nào: menu **Quản lý tiến độ SCP → "Báo cáo từng tiểu ban (tuần / công việc)"**.
  - Chọn người nhận ở `CauHinh.NHAN_BAO_CAO_TIEU_BAN`: `Cả hai` (mặc định: Trưởng tiểu ban và người báo cáo đã chọn), `Người báo cáo` hoặc `Trưởng tiểu ban`. Tiểu ban không có người nhận thì màn hình báo "Chưa có người phụ trách" và không tạo email.
- Email soạn sẵn trong Outlook: mỗi dòng của danh sách link phiếu có nút **Mở email trong Outlook** (link `mailto:`) mở sẵn email mới với người nhận, CC `HOP_THU_CHUNG`, tiêu đề và nội dung (link phiếu cá nhân + link trang Quản lý tiến độ SCP); Thư ký kiểm tra rồi bấm Gửi. Cần đặt Outlook làm ứng dụng email mặc định (Windows: Default apps → MAILTO). Nội dung quá ~1900 ký tự tự rút gọn, vẫn giữ link.
- Quản lý tiến độ SCP cho mọi thành viên: trang phiếu cá nhân (thẻ **Xem trang Quản lý tiến độ SCP**), nội dung email link phiếu và mô tả Form cập nhật tuần đều kèm link Tổng quan/Gantt lấy từ `DASHBOARD_URL`/`GANTT_URL` (tab `CauHinh`, chỉ nhận link `https`). Trang này đọc file Public nên không có email, token hay họ tên. Sau khi cập nhật mã, chạy lại `setup()` để mô tả Form có link.

### Thêm, sửa, xóa cuộc họp trên trang Quản lý tiến độ SCP

- Trang Tổng quan → tab **Lịch** → **+ Thêm cuộc họp** hoặc **Sửa, xóa lịch họp** (`dashboard/lich-hop.js`). Đăng nhập bằng Mã cập nhật tiểu ban hoặc link cá nhân, giống bảng Cập nhật tiến độ.
- Quyền: Mã cập nhật tiểu ban sửa được lịch của tiểu ban đó. Link cá nhân sửa được lịch của tiểu ban mà người đó là Trưởng, thư ký hoặc người báo cáo. Tổ Thư ký sửa được mọi cuộc họp.
- Xóa là chuyển `TrangThai_Hop` sang `Hủy`: cuộc họp ẩn khỏi mọi trang và khôi phục được trong cùng màn hình. Cuộc họp đã có biên bản hoặc điểm danh thì không xóa được.
- Nếu người khác vừa sửa cùng cuộc họp, hệ thống không ghi đè mà yêu cầu mở lại bản mới.
- Nội dung, địa điểm và mục tiêu hiện công khai: không ghi thông tin mật.
- **Lưu ý khi đồng bộ Gantt:** file Excel hoặc trang Gantt mở từ trước khi sửa lịch vẫn mang lịch cũ và có thể ghi đè thay đổi. Tải lại trang Gantt hoặc xuất file mới trước khi đồng bộ.
- Khi nâng cấp: thêm các file mới, chạy lại `setup`, rồi triển khai **Phiên bản mới** của Ứng dụng web. Chưa triển khai thì màn hình lịch họp báo web app là bản cũ.

## 5. Cơ chế xác nhận

- Mỗi yêu cầu có mã `XN-năm-số`; mỗi người cần xác nhận có một link/QR riêng (token 32 ký tự).
- Email luôn CC `scp.hub@sungroup.com.vn` – đây là bằng chứng đã gửi. Giữ email trong Sent Items.
- SLA (tab `LoaiXN`, tính theo ngày làm việc, trừ T7, CN và ngày lễ trong `Config_Metadata` cột `Holiday_Date` / dòng `Holidays`): Kết luận họp 2 ngày, Yêu cầu nghiệp vụ 3 ngày, Nghiệm thu sản phẩm 3 ngày. Hạn là 17:00 ngày làm việc cuối, tính từ lúc bấm "Đã gửi".
- Quá hạn không phản hồi: hệ thống ghi "Đồng ý (mặc nhiên)", kênh "Hệ thống – quá hạn SLA". Loại có cột "Cho phép mặc nhiên đồng ý" = Không thì ghi "Quá hạn – chuyển Ban GĐ dự án".
- Còn 1 ngày làm việc: màn hình soạn email hiện thẻ "Email nhắc".
- Sửa nội dung sau khi gửi: chọn dòng trong `XacNhan` (đã sửa cột Nội dung) → menu "Hủy và tạo phiên bản mới" → link cũ hết hiệu lực → gửi email mới.
- Người nhận trả lời email thay vì bấm link: chọn dòng → menu "Ghi nhận xác nhận qua email (Cách 3)" → dán tiêu đề + thời điểm email làm bằng chứng.
- Nghiệm thu: thành viên chọn "Hoàn thành – gửi nghiệm thu" trong Form → đầu việc trong `Gantt_Database` chuyển "Chờ nghiệm thu" và hệ thống tạo mã XN loại `NTSP` cho Trưởng tiểu ban. Đồng ý → Hoàn thành; Không đồng ý → Làm lại.
- Quy tắc: đầu việc chưa có mã XN ở trạng thái Đồng ý / Đồng ý (mặc nhiên) thì Ban CNTT chưa triển khai.

## 6. Đánh giá đóng góp (chỉ Ban Triển khai)

Tổng điểm = tham gia họp 30 + đúng deadline 30 + đúng sản phẩm 30 + chủ động 10 (sửa trọng số ở tab `CauHinh`).
- Tham gia họp: Có mặt 100%, Đến muộn 70%, Vắng có phép 50%, Vắng không phép 0%.
- Đúng deadline: tỷ lệ đầu việc (trên `Gantt_Database`) và yêu cầu xác nhận đến hạn trong tuần được hoàn thành/trả lời đúng hạn (mặc nhiên = không đúng hạn).
- Đúng sản phẩm: tỷ lệ đầu việc được nghiệm thu "Đạt lần đầu".
- Chủ động: mỗi ghi nhận "Đóng góp thêm" được TT&KSRR duyệt = 25 điểm, tối đa 100.
- Chỉ số không có dữ liệu trong tuần được bỏ qua, trọng số chia lại cho các chỉ số còn lại.

## 7. Lưu ý

- Dashboard, trang Gantt và file Public: ai có link đều xem được. Không đưa thông tin mật vào tiêu đề đầu việc/kết luận.
- Email do Google gửi (dự phòng) có thể bị gắn nhãn bên ngoài hoặc vào Junk; tài khoản Google thường gửi tối đa khoảng 100 người nhận/ngày.
- Trang xác nhận của Google Apps Script hiện dòng thông báo "ứng dụng do người dùng Google Apps Script tạo" – đây là bình thường.
