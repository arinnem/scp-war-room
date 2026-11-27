# SCP War Room – Hướng dẫn cài đặt và vận hành (Tổ Thư ký dự án SCP)

## 1. Thành phần

| Thành phần | Vai trò | Ai xem/sửa |
|---|---|---|
| Google Sheet "SCP War Room" (file chính) | Kho dữ liệu: danh mục, đầu việc, họp, điểm danh, kết luận, xác nhận, lịch | Tổ Thư ký (sửa) |
| 3 Google Form | Nhập liệu hằng ngày, đăng ký lịch tuần, biên bản họp | Thành viên / thư ký tiểu ban (không cần đăng nhập) |
| Trang xác nhận (ứng dụng web Apps Script) | Người nhận email quét QR / bấm link để Xác nhận hoặc Không đồng ý | Người có link riêng |
| File "SCP War Room – Public" | Dữ liệu đã lọc cho dashboard (không token, không email, không tên cá nhân) | Ai có link (chỉ xem) |
| File "SCP War Room – Đóng góp thành viên" | Điểm đóng góp tuần, ghi nhận chủ động | Chỉ Ban Triển khai + Tiểu ban Thanh tra & KSRR |
| Dashboard | https://arinnem.github.io/scp-war-room/dashboard/?sheet=ID_FILE_PUBLIC | Thành viên dự án |

## 2. Cài đặt (khoảng 15 phút, làm một lần)

1. Tạo Google Sheet trống, đặt tên "SCP War Room".
2. Mở Tiện ích mở rộng → Apps Script. Tạo các file và dán nội dung tương ứng trong thư mục `apps-script/`:
   `Core.gs`, `Reports.gs`, `Qr.gs`, `Code.gs`, `Setup.gs` (file .js → dán vào file .gs cùng tên) và `Confirm.html`, `Composer.html`, `Report.html`.
   Bật "Hiển thị tệp kê khai appsscript.json" trong Cài đặt dự án rồi dán nội dung `appsscript.json`.
3. Chọn hàm `setup` → Chạy → cấp quyền (Sheets, Forms, Drive, gửi email). Khi xong, nhật ký hiện link 3 Form và link dashboard.
4. Triển khai → Triển khai mới → loại "Ứng dụng web": Thực thi với tư cách "Tôi"; Ai có quyền truy cập "Bất kỳ ai". Bấm Triển khai.
   Mỗi lần sửa mã: Quản lý các lần triển khai → Chỉnh sửa → Phiên bản mới (giữ nguyên địa chỉ web).
5. Tải lại Google Sheet → xuất hiện menu "SCP War Room".
6. Thay dữ liệu MẪU bằng dữ liệu thật: DM_TieuBan, DM_ThanhVien (email công ty, vai trò "Trưởng tiểu ban", cột Ban Triển khai), DauViec, Hop. Xóa các dòng mẫu.
   Sau đó chọn menu SCP War Room → "Làm mới danh sách chọn trong Form".
7. Gửi thử: tạo một mã XN cho chính email của mình, dán vào Outlook (bản cài và bản web), kiểm tra ảnh QR hiển thị, quét bằng điện thoại.

## 3. Nhịp vận hành

| Khi nào | Ai | Làm gì |
|---|---|---|
| Trước 16:30 hằng ngày | Từng thành viên | Gửi Form "Cập nhật công việc hằng ngày" cho mỗi đầu việc đang làm |
| Trong 24 giờ sau họp | Thư ký tiểu ban | Gửi Form "Biên bản: điểm danh và kết luận cuộc họp", chọn người cần xác nhận |
| Hằng ngày, trước 17:00 | Tổ Thư ký | Menu → Soạn email xác nhận: gửi email mới và email nhắc từ Outlook, bấm "Đã gửi từ Outlook" |
| 17:30 hằng ngày | Tổ Thư ký | Menu → Soạn Tin nhanh hôm nay → gửi toàn ban |
| Trước 12:00 thứ Sáu | Thư ký các tiểu ban | Gửi Form "Đăng ký lịch tuần tới" |
| 15:00 thứ Sáu | Hệ thống | Tự tính điểm đóng góp tuần vào file Đóng góp (trạng thái Chờ duyệt) |
| Trước 17:00 thứ Sáu | Tổ Thư ký | Gửi Lịch tuần tới (toàn ban), Bản tin tuần (toàn ban), Báo cáo tuần (chỉ Ban Triển khai) |
| Thứ Sáu – thứ Hai | Tiểu ban Thanh tra & KSRR | Duyệt "Đóng góp thêm", ghi nhận xét, đổi Trạng thái duyệt thành "Đã duyệt" |
| Mỗi giờ | Hệ thống | Quét quá hạn SLA, cập nhật dữ liệu dashboard |

## 4. Cơ chế xác nhận

- Mỗi yêu cầu có mã XN-năm-số; mỗi người cần xác nhận có một link/QR riêng (token 32 ký tự).
- Email luôn CC scp.hub@sungroup.com.vn – đây là bằng chứng đã gửi. Giữ email trong Sent Items.
- SLA (tab LoaiXN, tính theo ngày làm việc, trừ T7, CN và ngày trong tab NgayNghi): Kết luận họp 2 ngày, Yêu cầu nghiệp vụ 3 ngày, Nghiệm thu sản phẩm 3 ngày. Hạn là 17:00 ngày làm việc cuối, tính từ lúc bấm "Đã gửi".
- Quá hạn không phản hồi: hệ thống ghi "Đồng ý (mặc nhiên)", kênh "Hệ thống – quá hạn SLA". Loại có cột "Cho phép mặc nhiên đồng ý" = Không thì ghi "Quá hạn – chuyển Ban GĐ dự án".
- Còn 1 ngày làm việc: màn hình soạn email hiện thẻ "Email nhắc".
- Sửa nội dung sau khi gửi: chọn dòng trong XacNhan (đã sửa cột Nội dung) → menu "Hủy và tạo phiên bản mới" → link cũ hết hiệu lực → gửi email mới.
- Người nhận trả lời email thay vì bấm link: chọn dòng → menu "Ghi nhận xác nhận qua email (Cách 3)" → dán tiêu đề + thời điểm email làm bằng chứng.
- Nghiệm thu: thành viên chọn "Hoàn thành – gửi nghiệm thu" trong Form → đầu việc chuyển "Chờ nghiệm thu" và hệ thống tạo mã XN loại NTSP cho Trưởng tiểu ban. Đồng ý → Hoàn thành; Không đồng ý → Làm lại.
- Quy tắc: đầu việc chưa có mã XN ở trạng thái Đồng ý / Đồng ý (mặc nhiên) thì Ban CNTT chưa triển khai.

## 5. Đánh giá đóng góp (chỉ Ban Triển khai)

Tổng điểm = tham gia họp 30 + đúng deadline 30 + đúng sản phẩm 30 + chủ động 10 (sửa trọng số ở tab CauHinh).
- Tham gia họp: Có mặt 100%, Đến muộn 70%, Vắng có phép 50%, Vắng không phép 0%.
- Đúng deadline: tỷ lệ đầu việc và yêu cầu xác nhận đến hạn trong tuần được hoàn thành/trả lời đúng hạn (mặc nhiên = không đúng hạn).
- Đúng sản phẩm: tỷ lệ đầu việc được nghiệm thu "Đạt lần đầu".
- Chủ động: mỗi ghi nhận "Đóng góp thêm" được TT&KSRR duyệt = 25 điểm, tối đa 100.
- Chỉ số không có dữ liệu trong tuần được bỏ qua, trọng số chia lại cho các chỉ số còn lại.

## 6. Lưu ý

- Dashboard và file Public: ai có link đều xem được. Không đưa thông tin mật vào tiêu đề đầu việc/kết luận.
- Email do Google gửi (dự phòng) có thể bị gắn nhãn bên ngoài hoặc vào Junk; tài khoản Google thường gửi tối đa khoảng 100 người nhận/ngày.
- Trang xác nhận của Google Apps Script hiện dòng thông báo "ứng dụng do người dùng Google Apps Script tạo" – đây là bình thường.
