/**
 * Hộp thư Outlook: mọi email cần gửi được ghi vào tab HopThuOutlook (trạng thái "Chờ tạo nháp").
 * Một luồng Power Automate trên tài khoản Microsoft 365 của Tổ Thư ký đọc tab này mỗi 15 phút,
 * tạo bản nháp trong thư mục Drafts của Outlook ("Draft an email message"), rồi ghi lại "Đã tạo nháp".
 * Tổ Thư ký chỉ cần mở Drafts, kiểm tra và bấm Gửi. Hệ thống không tự gửi email.
 *
 * Tự động (hourlyJob): email xác nhận mới + email nhắc đến hạn; từ 08:00 thứ Hai: email cập nhật tuần
 * cho người có đầu việc. Bản tin/báo cáo: nút "Tạo nháp trong Outlook" trên màn hình soạn báo cáo.
 * Tab này có email và link cá nhân: chỉ nằm ở file chính, không xuất ra file Public.
 */
var HOP_THU_CHO = 'Chờ tạo nháp';
var HOP_THU_XONG = 'Đã tạo nháp';
var HOP_THU_MAX_BODY = 45000; // một ô Google Sheet chứa tối đa 50.000 ký tự

/** Chuyển nội dung chữ thường thành HTML đơn giản (giữ xuống dòng, link bấm được). */
function textToHtml_(t) {
  var esc = String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  esc = esc.replace(/https:\/\/[^\s<]+/g, function (u) { return '<a href="' + u + '">' + u + '</a>'; });
  return '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.5">' + esc.replace(/\r?\n/g, '<br>') + '</div>';
}
/** Bỏ ảnh nhúng dạng data:/cid: (Outlook không giữ được trong bản nháp tạo tự động); link trong email vẫn còn. */
function boAnhNhung_(html) {
  return String(html || '').replace(/<img\b[^>]*src="(?:data:|cid:)[^"]*"[^>]*>/gi, '');
}
/**
 * Ghi email vào hộp thư. Mỗi email có một Mã duy nhất: đã có thì giữ nguyên (không tạo nháp lặp),
 * trừ khi đang "Chờ tạo nháp" thì cập nhật nội dung mới nhất. Trả về số email mới thêm.
 */
function hopThuGhi_(items) {
  var cu = {};
  read_(SH.HOP_THU).forEach(function (r) { if (r['Ma']) cu[String(r['Ma'])] = r; });
  var moi = [], now = new Date();
  items.forEach(function (it) {
    if (!it.ma || !it.to) return;
    var body = String(it.html || '');
    var ghiChu = '';
    if (body.length > HOP_THU_MAX_BODY) { body = body.slice(0, HOP_THU_MAX_BODY); ghiChu = 'Nội dung quá dài, đã cắt bớt: mở lại menu để chép bản đầy đủ.'; }
    var row = { 'Ma': it.ma, 'Loai': it.loai || '', 'To': it.to, 'Cc': it.cc || '', 'Subject': it.subject || '', 'BodyHtml': body,
      'TrangThai': HOP_THU_CHO, 'TaoLuc': now, 'NhapLuc': '', 'GhiChu': ghiChu };
    var c = cu[String(it.ma)];
    if (!c) { moi.push(row); cu[String(it.ma)] = row; return; }
    if (c._row && c['TrangThai'] === HOP_THU_CHO) {
      set_(SH.HOP_THU, c._row, { 'To': row.To, 'Cc': row.Cc, 'Subject': row.Subject, 'BodyHtml': row.BodyHtml, 'GhiChu': ghiChu });
    }
  });
  if (moi.length) append_(SH.HOP_THU, moi);
  return moi.length;
}
/** Email xác nhận mới + email nhắc đến hạn (cùng nội dung màn hình "Soạn email xác nhận", bỏ ảnh QR). */
function hopThuXacNhan_() {
  var d = getComposerData();
  if (d.error) return [];
  return d.items.map(function (it) {
    return { ma: 'XN-' + it.ma + '-' + it.kind + '-' + it.row, loai: it.kind === 'nhac' ? 'Nhắc xác nhận' : 'Yêu cầu xác nhận',
      to: it.to, cc: it.cc, subject: it.subject, html: boAnhNhung_(it.html) };
  });
}
/** Email cập nhật tuần (một email cho mỗi người có đầu việc), khóa theo hạn thứ Sáu của tuần. */
function hopThuPhieuTuan_() {
  var url = webUrl_();
  if (!url) return [];
  var r = emailPhieuTuan_(url);
  return r.list.filter(function (x) { return x.email && x.soViec > 0; }).map(function (x) {
    return { ma: 'PHIEU-' + r.han.ymd + '-' + x.ma, loai: 'Cập nhật tuần', to: x.email, cc: x.cc, subject: x.subject, html: textToHtml_(x.body) };
  });
}
/**
 * Dọn hộp thư: xóa dòng "Đã tạo nháp" quá 14 ngày, CHỈ khi không còn dòng nào "Chờ tạo nháp"
 * (để không làm lệch số dòng khi luồng Power Automate đang cập nhật trạng thái).
 */
function hopThuDon_() {
  var rows = read_(SH.HOP_THU);
  if (rows.some(function (r) { return r['TrangThai'] === HOP_THU_CHO; })) return 0;
  var han = Date.now() - 14 * 86400000, sh = sheet_(SH.HOP_THU), n = 0;
  rows.filter(function (r) { var t = asDate_(r['TaoLuc']); return r['TrangThai'] === HOP_THU_XONG && t && t.getTime() < han; })
    .reverse().forEach(function (r) { sh.deleteRow(r._row); n++; });
  return n;
}
/** Chạy mỗi giờ: xác nhận/nhắc luôn; email cập nhật tuần từ 08:00 thứ Hai đến trước hạn thứ Sáu. */
function hopThuTuDong_() {
  var items = hopThuXacNhan_();
  var now = new Date(), ymd = Core.ymdOf(now);
  var dow = new Date(ymd + 'T12:00:00Z').getUTCDay(); // 0 = Chủ nhật … 5 = thứ Sáu
  var gio = Number(Utilities.formatDate(now, TZ, 'HH'));
  var han = phieuHan_();
  var hanTuanNay = han.ymd === Reports.ymdAdd(Reports.mondayOf(ymd), 4); // sau hạn thứ Sáu thì chờ sang thứ Hai tuần sau
  if (hanTuanNay && dow >= 1 && dow <= 5 && !(dow === 1 && gio < 8)) items = items.concat(hopThuPhieuTuan_());
  hopThuDon_();
  return hopThuGhi_(items);
}
/** Menu: đưa ngay mọi email đang cần gửi (xác nhận, nhắc, cập nhật tuần) vào hộp thư Outlook. */
function menuHopThuOutlook() {
  var n = hopThuGhi_(hopThuXacNhan_().concat(hopThuPhieuTuan_()));
  var cho = read_(SH.HOP_THU).filter(function (r) { return r['TrangThai'] === HOP_THU_CHO; }).length;
  SpreadsheetApp.getUi().alert('Đã thêm ' + n + ' email mới vào tab ' + SH.HOP_THU.name + '. Đang chờ tạo nháp: ' + cho +
    '.\n\nLuồng Power Automate sẽ tạo bản nháp trong thư mục Drafts của Outlook trong vòng 15 phút. Mở Outlook → Drafts → kiểm tra → Gửi.');
}
/** Màn hình bản tin/báo cáo: bấm "Tạo nháp trong Outlook". */
function hopThuBaoCao(mail) {
  if (!mail || !mail.to || !mail.subject) throw new Error('Báo cáo chưa có người nhận hoặc tiêu đề.');
  var ma = 'BC-' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd') + '-' + String(mail.subject).replace(/\s+/g, ' ').slice(0, 80);
  var n = hopThuGhi_([{ ma: ma, loai: 'Bản tin / báo cáo', to: mail.to, cc: mail.cc, subject: mail.subject, html: boAnhNhung_(mail.html) }]);
  return { ok: true, moi: n };
}
