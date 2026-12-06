const fs = require('fs');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, AlignmentType, LevelFormat, HeadingLevel, BorderStyle, Footer, PageNumber } = require('docx');
const F = 'Arial';
const p = (t, o = {}) => new Paragraph({ spacing: { after: 100, line: 300 }, alignment: o.center ? AlignmentType.CENTER : AlignmentType.JUSTIFIED, children: [].concat(t).map((x) => typeof x === 'string' ? new TextRun({ text: x, font: F, size: 22, italics: !!o.i, color: o.color }) : x) });
const b = (t) => new TextRun({ text: t, font: F, size: 22, bold: true });
const li = (t, lvl = 0) => new Paragraph({ numbering: { reference: 'bul', level: lvl }, spacing: { after: 60, line: 288 }, children: [].concat(t).map((x) => typeof x === 'string' ? new TextRun({ text: x, font: F, size: 22 }) : x) });
const num = (t) => new Paragraph({ numbering: { reference: 'num', level: 0 }, spacing: { after: 60, line: 288 }, children: [new TextRun({ text: t, font: F, size: 22 })] });
const h1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const h2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const W = 9026;
const border = { style: BorderStyle.SINGLE, size: 4, color: 'D9D2BF' };
function tbl(head, rows, widths) {
  const sum = widths.reduce((a, x) => a + x, 0); widths = widths.map((x) => Math.round(x * W / sum)); widths[widths.length - 1] += W - widths.reduce((a, x) => a + x, 0);
  const cell = (t, i, hd) => new TableCell({ width: { size: widths[i], type: WidthType.DXA }, borders: { top: border, bottom: border, left: border, right: border },
    shading: hd ? { type: ShadingType.CLEAR, fill: 'F5EFE0', color: 'auto' } : undefined, margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: String(t).split('\n').map((line) => new Paragraph({ spacing: { after: 20 }, children: [new TextRun({ text: line, font: F, size: 19, bold: hd })] })) });
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: widths,
    rows: [new TableRow({ tableHeader: true, children: head.map((h, i) => cell(h, i, true)) })].concat(rows.map((r) => new TableRow({ children: r.map((c, i) => cell(c, i, false)) }))) });
}
const gap = () => new Paragraph({ spacing: { after: 60 }, children: [] });

const body = [
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 }, children: [new TextRun({ text: 'DỰ ÁN SUN CONSTRUCTION PLATFORM (SCP)', font: F, size: 20, color: '7A5A00' })] }),
  new Paragraph({ heading: HeadingLevel.TITLE, alignment: AlignmentType.CENTER, children: [new TextRun('CÁCH THỨC LÀM VIỆC CỦA DỰ ÁN SCP')] }),
  p('Báo cáo định kỳ · Lịch làm việc tuần · Xác nhận và lưu vết · Đánh giá đóng góp thành viên', { center: true, i: true, color: '52606D' }),
  p('Đơn vị ban hành: Tổ Thư ký dự án SCP · Kính gửi: Ban Triển khai dự án và toàn thể thành viên các tiểu ban', { center: true, color: '52606D' }),
  gap(),
  h1('1. Mục đích'),
  li('Thống nhất nhịp báo cáo định kỳ tới Ban Triển khai dự án và tới toàn thể thành viên các tiểu ban.'),
  li('Gửi trước lịch làm việc, lịch họp dự kiến của tuần tiếp theo để các anh/chị chủ động sắp xếp công việc.'),
  li('Mọi kết luận cuộc họp, yêu cầu nghiệp vụ và nghiệm thu sản phẩm đều có xác nhận của Trưởng tiểu ban và được lưu lại, để không phát sinh câu hỏi "ai xác nhận mà làm".'),
  li('Có cơ chế báo cáo đóng góp của từng thành viên (tham gia họp, đúng deadline, đúng sản phẩm yêu cầu) do Tiểu ban Thanh tra & KSRR thực hiện, theo trách nhiệm đã giao tại quyết định thành lập các tiểu ban.'),
  h1('2. Công cụ dùng chung'),
  tbl(['Công cụ', 'Dùng để', 'Người dùng'], [
    ['Form "Cập nhật công việc hằng ngày"', 'Cập nhật trạng thái, % hoàn thành, link sản phẩm, vướng mắc, đóng góp thêm', 'Từng thành viên'],
    ['Form "Đăng ký lịch tuần tới"', 'Đăng ký lịch họp, lịch làm việc, hạn nộp sản phẩm của tuần sau', 'Thư ký các tiểu ban'],
    ['Form "Biên bản: điểm danh và kết luận cuộc họp"', 'Điểm danh, ghi kết luận, chỉ định người xác nhận', 'Thư ký tiểu ban chủ trì họp'],
    ['Dashboard War room SCP', 'Theo dõi tiến độ 3 cấu phần Quy trình – Dữ liệu – Số hóa, việc quá hạn, xác nhận đang chờ, lịch 14 ngày', 'Toàn thể thành viên'],
    ['Email Outlook, luôn CC scp.hub@sungroup.com.vn', 'Gửi đề nghị xác nhận, nhắc hạn, bản tin, báo cáo', 'Tổ Thư ký dự án SCP'],
  ], [30, 45, 25]),
  p('Đường link các Form và dashboard được Tổ Thư ký gửi kèm văn bản này. Dashboard chỉ hiển thị số liệu theo tiểu ban và đầu việc; đánh giá đóng góp cá nhân chỉ gửi Ban Triển khai.', { i: true, color: '52606D' }),
  h1('3. Báo cáo định kỳ'),
  tbl(['Báo cáo', 'Thời điểm', 'Người nhận', 'Nội dung chính'], [
    ['Tin nhanh hằng ngày', '17:30 các ngày làm việc', 'Toàn thể thành viên (CC scp.hub)', 'Đầu việc quá hạn theo tiểu ban; kết quả xác nhận trong ngày; yêu cầu xác nhận đang chờ; lịch ngày làm việc kế tiếp'],
    ['Bản tin tuần', 'Trước 17:00 thứ Sáu', 'Toàn thể thành viên (CC scp.hub)', 'Tiến độ 3 cấu phần; số liệu theo tiểu ban; việc hoàn thành trong tuần; việc quá hạn'],
    ['Báo cáo tuần Ban Triển khai', 'Trước 17:00 thứ Sáu', 'Ban Triển khai dự án (CC scp.hub)', 'Nội dung bản tin tuần; xác nhận đang chờ; đánh giá đóng góp thành viên đã/chờ Tiểu ban Thanh tra & KSRR duyệt'],
  ], [20, 18, 22, 40]),
  p('Tin nhanh hằng ngày đồng thời là biên nhận kết quả xác nhận: nếu anh/chị thấy mình ở mục đã xác nhận mà chưa thao tác, đề nghị báo ngay Tổ Thư ký.'),
  h1('4. Lịch làm việc và lịch họp tuần tiếp theo'),
  num('Trước 12:00 thứ Sáu: thư ký các tiểu ban đăng ký lịch họp, lịch làm việc, hạn nộp sản phẩm của tuần sau qua Form "Đăng ký lịch tuần tới" (mỗi mục một lần gửi).'),
  num('Trước 17:00 thứ Sáu: Tổ Thư ký tổng hợp, gửi "Lịch làm việc và lịch họp dự kiến" tuần tiếp theo cho Ban Triển khai và toàn thể các tiểu ban.'),
  num('Thay đổi lịch phát sinh trong tuần: tiểu ban báo Tổ Thư ký; Tổ Thư ký thông báo điều chỉnh và cập nhật dashboard.'),
  p('Với cuộc họp đăng ký qua Form, thành phần mời mặc định là các thành viên của tiểu ban chủ trì; thư ký tiểu ban bổ sung thành phần khác (nếu có) cho Tổ Thư ký.'),
  h1('5. Họp và kết luận cuộc họp'),
  li('Trong vòng 24 giờ sau cuộc họp, thư ký tiểu ban chủ trì gửi Form biên bản: điểm danh (Có mặt / Đến muộn / Vắng có phép), các kết luận (mỗi dòng một kết luận) và người cần xác nhận (Trưởng tiểu ban liên quan).'),
  li('Thành viên có trong thành phần mời mà không được ghi nhận ở ba mục điểm danh sẽ được ghi "Vắng không phép".'),
  li('Kết luận chỉ có hiệu lực thực hiện khi đã được xác nhận theo mục 6.'),
  h1('6. Cơ chế xác nhận và lưu vết'),
  h2('6.1. Mã xác nhận và cách gửi'),
  li('Mỗi kết luận cuộc họp, yêu cầu nghiệp vụ hoặc đề nghị nghiệm thu sản phẩm có một mã xác nhận dạng XN-năm-số (ví dụ XN-2026-012).'),
  li('Hệ thống soạn sẵn email cho từng người cần xác nhận, gồm: người nhận, CC scp.hub@sungroup.com.vn, tiêu đề, nội dung, hạn xác nhận, hướng dẫn thao tác và một mã QR + đường link riêng cho người đó. Tổ Thư ký gửi email này từ Outlook. Trường hợp không gửi được từ Outlook, hệ thống gửi tự động từ Google làm phương án dự phòng.'),
  li('Người nhận xác nhận bằng một trong ba cách: (1) quét mã QR bằng điện thoại; (2) bấm đường link trên máy tính; (3) trả lời email với dòng "XÁC NHẬN XN-…" hoặc "KHÔNG ĐỒNG Ý XN-… – lý do". Trang xác nhận không cần đăng nhập; chọn "Xác nhận" hoặc "Không đồng ý / Góp ý" (bắt buộc ghi lý do).'),
  li('Link và mã QR là riêng cho từng người, không chuyển tiếp. Hệ thống ghi lại mã XN, người xác nhận, thời điểm, phiên bản nội dung, kết quả và kênh xác nhận.'),
  h2('6.2. Thời hạn xác nhận (SLA) và mặc nhiên đồng ý'),
  tbl(['Loại xác nhận', 'Thời hạn', 'Quá hạn không phản hồi'], [
    ['Kết luận cuộc họp', '2 ngày làm việc', 'Hệ thống ghi nhận ĐỒNG Ý (mặc nhiên)'],
    ['Yêu cầu nghiệp vụ', '3 ngày làm việc', 'Hệ thống ghi nhận ĐỒNG Ý (mặc nhiên)'],
    ['Nghiệm thu sản phẩm', '3 ngày làm việc', 'Hệ thống ghi nhận ĐỒNG Ý (mặc nhiên); đầu việc chuyển Hoàn thành'],
  ], [34, 22, 44]),
  li('Thời hạn tính từ lúc Tổ Thư ký gửi email, theo ngày làm việc (không tính thứ Bảy, Chủ nhật, ngày nghỉ lễ), kết thúc lúc 17:00 ngày làm việc cuối. Hạn được ghi rõ trong email.'),
  li('Mã QR và đường link hết hiệu lực khi hết hạn. Nếu đến hạn mà người nhận không xác nhận và không có ý kiến khác, hệ thống tự động ghi nhận người nhận ĐỒNG Ý với nội dung đã gửi. Kết quả này được ghi riêng là "Đồng ý (mặc nhiên)" để phân biệt với xác nhận trực tiếp.'),
  li('Khi còn 1 ngày làm việc, Tổ Thư ký gửi email nhắc.'),
  li('Sau hạn, người nhận vẫn có thể gửi "Ý kiến sau hạn" trên trang xác nhận; ý kiến này không tự thay đổi kết quả mà được Tổ Thư ký chuyển Ban Triển khai xem xét.'),
  li('Nếu nội dung cần sửa sau khi đã gửi, Tổ Thư ký tạo phiên bản mới; link cũ hết hiệu lực và email mới được gửi lại với thời hạn mới.'),
  h2('6.3. Nguyên tắc triển khai'),
  p([b('Đầu việc chưa có mã XN ở trạng thái "Đồng ý" hoặc "Đồng ý (mặc nhiên)" thì Ban CNTT chưa triển khai.'), new TextRun({ text: ' Mọi thay đổi phạm vi sau khi BRD/SRS đã được ký xác nhận được chuyển Ban Giám đốc dự án xem xét.', font: F, size: 22 })]),
  h1('7. Đánh giá đóng góp thành viên'),
  p('Tiểu ban Thanh tra & KSRR báo cáo đóng góp của các thành viên hằng tuần theo trách nhiệm tại quyết định thành lập các tiểu ban. Số liệu được hệ thống tính tự động từ dữ liệu điểm danh, đầu việc, nghiệm thu và xác nhận; Tiểu ban Thanh tra & KSRR rà soát, ghi nhận xét và duyệt.'),
  tbl(['Chỉ số', 'Trọng số', 'Cách tính'], [
    ['Tham gia họp', '30', 'Có mặt 100% · Đến muộn 70% · Vắng có phép 50% · Vắng không phép 0%'],
    ['Đúng deadline', '30', 'Tỷ lệ đầu việc hoàn thành đúng hạn và yêu cầu xác nhận được trả lời trong hạn (đồng ý mặc nhiên tính là không trả lời đúng hạn)'],
    ['Đúng sản phẩm yêu cầu', '30', 'Tỷ lệ sản phẩm được Trưởng tiểu ban nghiệm thu đạt ngay lần đầu'],
    ['Chủ động / đóng góp thêm', '10', 'Mỗi đóng góp ngoài việc được giao được Tiểu ban Thanh tra & KSRR ghi nhận: 25 điểm, tối đa 100'],
  ], [26, 12, 62]),
  li('Chỉ số không phát sinh dữ liệu trong tuần được bỏ qua; trọng số chia lại cho các chỉ số còn lại.'),
  li('15:00 thứ Sáu hệ thống tính số liệu tạm; Tiểu ban Thanh tra & KSRR duyệt và có thể ghi nhận xét; báo cáo gửi Ban Triển khai ghi rõ trạng thái "đã duyệt" hoặc "chờ duyệt".'),
  li('Kết quả đánh giá cá nhân chỉ gửi Ban Triển khai dự án và Tiểu ban Thanh tra & KSRR; không công bố trên dashboard hay bản tin toàn ban.'),
  h1('8. Trách nhiệm'),
  tbl(['Đơn vị', 'Trách nhiệm'], [
    ['Tổ Thư ký dự án SCP', 'Vận hành công cụ; gửi email xác nhận, nhắc hạn; gửi Tin nhanh, Lịch tuần, Bản tin tuần, Báo cáo tuần Ban Triển khai; lưu bằng chứng (CC scp.hub, Sent Items)'],
    ['Trưởng các tiểu ban', 'Xác nhận kết luận, yêu cầu nghiệp vụ, nghiệm thu sản phẩm trong thời hạn SLA'],
    ['Thư ký các tiểu ban', 'Đăng ký lịch tuần trước 12:00 thứ Sáu; gửi biên bản, điểm danh trong 24 giờ sau họp'],
    ['Thành viên các tiểu ban', 'Cập nhật công việc trước 16:30 hằng ngày; gửi nghiệm thu khi hoàn thành sản phẩm'],
    ['Tiểu ban Thanh tra & KSRR', 'Duyệt ghi nhận đóng góp thêm; rà soát, duyệt đánh giá đóng góp tuần'],
    ['Ban CNTT', 'Chỉ triển khai đầu việc đã có xác nhận theo mục 6.3'],
    ['Ban Triển khai dự án', 'Xem xét báo cáo tuần, ý kiến sau hạn và các nội dung chuyển lên'],
  ], [30, 70]),
  h1('9. Hiệu lực'),
  p('Cách thức làm việc này áp dụng từ ngày 30/11/2026. Các thông số (thời hạn SLA, giờ gửi, trọng số đánh giá) có thể được Ban Triển khai điều chỉnh; Tổ Thư ký sẽ thông báo khi có thay đổi.'),
  gap(),
  p('Tổ Thư ký dự án SCP', { color: '52606D' }),
];

const doc = new Document({
  styles: {
    default: { document: { run: { font: F, size: 22 } } },
    paragraphStyles: [
      { id: 'Title', name: 'Title', basedOn: 'Normal', run: { font: F, size: 32, bold: true, color: '1F2933' }, paragraph: { spacing: { before: 60, after: 80 }, keepNext: true } },
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: F, size: 25, bold: true, color: '7A5A00' }, paragraph: { spacing: { before: 260, after: 100 }, keepNext: true, outlineLevel: 0 } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: F, size: 22, bold: true, color: '1F2933' }, paragraph: { spacing: { before: 160, after: 80 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [
    { reference: 'bul', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 260 } } } }] },
    { reference: 'num', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 300 } } } }] },
  ] },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1300, bottom: 1300, left: 1440, right: 1440 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: 'Cách thức làm việc dự án SCP · trang ', font: F, size: 16, color: '7B8794' }), new TextRun({ children: [PageNumber.CURRENT], font: F, size: 16, color: '7B8794' })] })] }) },
    children: body,
  }],
});
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(process.argv[2], buf); console.log('ok'); });
