/**
 * Hộp thư Outlook: mọi email cần gửi được ghi vào tab HopThuOutlook (trạng thái "Chờ tạo nháp").
 * Tổ Thư ký mở menu "Tải bản nháp Outlook (.eml)" → tải từng email (hoặc cả gói .zip) → bấm đúp file .eml
 * → Outlook (bản cài trên máy) mở sẵn email nháp: người nhận, CC, tiêu đề, nội dung HTML có link → kiểm tra → Gửi.
 * Không cần Power Automate (hộp thư chung đặt trên Exchange nội bộ nên Power Automate không tạo nháp được).
 * Hệ thống không tự gửi email.
 *
 * Tự động (hourlyJob): email xác nhận mới + email nhắc đến hạn; từ 08:00 thứ Hai: email tổng hợp "Việc cần làm"
 * (bảng theo người) + email cập nhật tuần riêng cho người có đầu việc (kèm đầu việc quá hạn / sắp đến hạn) + báo cáo công việc
 * của từng tiểu ban gửi người phụ trách tiểu ban; sau hạn thứ Sáu: báo cáo tuần của từng tiểu ban. Bản tin/báo cáo: nút "Tải bản nháp Outlook (.eml)" trên màn hình soạn báo cáo.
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
/** Email tổng hợp "Việc cần làm" gửi mọi người (một email mỗi tuần, khóa theo hạn thứ Sáu). */
function hopThuViecCanLam_() {
  var d = viecCanLamData_();
  if (!d.nguoi.some(function (n) { return n.email; })) return [];
  var m = Reports.viecCanLam(d, new Date());
  return [{ ma: 'VIEC-' + d.hanYmd, loai: 'Tổng hợp việc cần làm', to: m.to, cc: m.cc, subject: m.subject, html: m.html }];
}
/** Báo cáo của từng tiểu ban gửi người phụ trách tiểu ban. loai: 'congviec' (kiêm nhắc cập nhật) | 'tuan'. Khóa theo thứ Sáu của tuần. */
function hopThuTieuBan_(loai) {
  var fri = loai === 'tuan' ? Reports.ymdAdd(Reports.mondayOf(Core.ymdOf(new Date())), 4) : phieuHan_().ymd;
  return baoCaoTB_(loai).filter(function (x) { return x.mail; }).map(function (x) {
    return { ma: (loai === 'tuan' ? 'TBTUAN-' : 'TBVIEC-') + fri + '-' + x.ma, loai: loai === 'tuan' ? 'Báo cáo tuần tiểu ban' : 'Báo cáo công việc tiểu ban',
      to: x.mail.to, cc: x.mail.cc, subject: x.mail.subject, html: x.mail.html };
  });
}
/**
 * Dọn hộp thư: xóa dòng "Đã tạo nháp" quá 14 ngày, CHỈ khi không còn dòng nào "Chờ tạo nháp"
 * (để không làm lệch số dòng khi màn hình tải bản nháp đang mở và đánh dấu theo số dòng).
 */
function hopThuDon_() {
  var rows = read_(SH.HOP_THU);
  if (rows.some(function (r) { return r['TrangThai'] === HOP_THU_CHO; })) return 0;
  var han = Date.now() - 14 * 86400000, sh = sheet_(SH.HOP_THU), n = 0;
  rows.filter(function (r) { var t = asDate_(r['TaoLuc']); return r['TrangThai'] === HOP_THU_XONG && t && t.getTime() < han; })
    .reverse().forEach(function (r) { sh.deleteRow(r._row); n++; });
  return n;
}
/** Chạy mỗi giờ: xác nhận/nhắc luôn; email cập nhật tuần + báo cáo công việc tiểu ban từ 08:00 thứ Hai đến trước hạn thứ Sáu; sau hạn: báo cáo tuần tiểu ban. */
function hopThuTuDong_() {
  var items = hopThuXacNhan_();
  var now = new Date(), ymd = Core.ymdOf(now);
  var dow = new Date(ymd + 'T12:00:00Z').getUTCDay(); // 0 = Chủ nhật … 5 = thứ Sáu
  var gio = Number(Utilities.formatDate(now, TZ, 'HH'));
  var han = phieuHan_();
  var hanTuanNay = han.ymd === Reports.ymdAdd(Reports.mondayOf(ymd), 4); // sau hạn thứ Sáu thì chờ sang thứ Hai tuần sau
  if (hanTuanNay && dow >= 1 && dow <= 5 && !(dow === 1 && gio < 8)) items = items.concat(hopThuViecCanLam_(), hopThuPhieuTuan_(), hopThuTieuBan_('congviec'));
  if (!hanTuanNay) items = items.concat(hopThuTieuBan_('tuan'));
  hopThuDon_();
  return hopThuGhi_(items);
}
/* ---------- Bản nháp Outlook dạng .eml ---------- */

/** Base64 (UTF-8) của một chuỗi, chia dòng 76 ký tự theo chuẩn MIME. */
function b64Dong_(str) {
  var b = Utilities.base64Encode(String(str), Utilities.Charset.UTF_8);
  return (b.match(/.{1,76}/g) || ['']).join('\r\n');
}
/** Tiêu đề có dấu tiếng Việt: mã hóa RFC 2047 (=?UTF-8?B?…?=), chia nhiều đoạn ngắn để mọi trình đọc thư hiểu đúng. */
function tieuDeMime_(t) {
  t = String(t || '').replace(/[\r\n]+/g, ' ');
  if (/^[\x20-\x7e]*$/.test(t)) return t;
  var chars = Array.from ? Array.from(t) : t.split(''), parts = [];
  for (var i = 0; i < chars.length; i += 20) {
    parts.push('=?UTF-8?B?' + Utilities.base64Encode(chars.slice(i, i + 20).join(''), Utilities.Charset.UTF_8) + '?=');
  }
  return parts.join('\r\n ');
}
/** Danh sách địa chỉ email: chấp nhận dấu phẩy, chấm phẩy, xuống dòng; chỉ giữ địa chỉ hợp lệ. */
function diaChiMime_(s) {
  return String(s || '').split(/[,;\s]+/).filter(function (x) { return /^[^@\s<>"]+@[^@\s<>"]+\.[^@\s<>"]+$/.test(x); }).join(', ');
}
/**
 * Một email nháp định dạng .eml. Dòng "X-Unsent: 1" làm Outlook (bản cài trên máy) mở file như email MỚI
 * chưa gửi: sửa được, có nút Gửi, gửi từ tài khoản đang mở trong Outlook.
 */
function emlTuEmail_(m) {
  var to = diaChiMime_(m.to);
  if (!to) throw new Error('Email chưa có người nhận hợp lệ: ' + (m.subject || ''));
  var cc = diaChiMime_(m.cc);
  var html = '<!DOCTYPE html><html><head><meta charset="utf-8"></head><body>' + String(m.html || '') + '</body></html>';
  var h = ['X-Unsent: 1', 'To: ' + to];
  if (cc) h.push('Cc: ' + cc);
  h.push('Subject: ' + tieuDeMime_(m.subject), 'MIME-Version: 1.0', 'Content-Type: text/html; charset="utf-8"', 'Content-Transfer-Encoding: base64');
  return h.join('\r\n') + '\r\n\r\n' + b64Dong_(html) + '\r\n';
}
/** Tên file an toàn trên Windows: bỏ dấu, ký tự lạ; tối đa 80 ký tự. */
function tenFileEml_(ma, subject) {
  var t = String(subject || ma || 'email').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D');
  t = t.replace(/[^A-Za-z0-9 _.-]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80) || 'email';
  return t + '.eml';
}
/** Dữ liệu cho màn hình tải: mọi email đang "Chờ tạo nháp" (mới nhất trước) + vài email đã tải gần đây. */
function hopThuDanhSach() {
  var rows = read_(SH.HOP_THU);
  var tenDung = {};
  function ten(r) {
    var t = tenFileEml_(r['Ma'], r['Subject']), k = t.toLowerCase(), n = 1;
    while (tenDung[k]) { n++; t = t.replace(/( \(\d+\))?\.eml$/, ' (' + n + ').eml'); k = t.toLowerCase(); }
    tenDung[k] = true;
    return t;
  }
  function item(r) {
    return { row: r._row, ma: String(r['Ma']), loai: r['Loai'] || '', to: String(r['To'] || ''), cc: String(r['Cc'] || ''),
      subject: String(r['Subject'] || ''), trangThai: r['TrangThai'], ghiChu: r['GhiChu'] || '', ten: ten(r),
      nhapLuc: r['NhapLuc'] ? Utilities.formatDate(asDate_(r['NhapLuc']), TZ, 'dd/MM HH:mm') : '' };
  }
  var cho = rows.filter(function (r) { return r['TrangThai'] === HOP_THU_CHO; }).reverse().map(item);
  var daTai = rows.filter(function (r) { return r['TrangThai'] === HOP_THU_XONG; }).slice(-20).reverse().map(item);
  return { cho: cho, daTai: daTai };
}
/** Lấy dòng hộp thư theo số dòng, kiểm tra đúng Mã (tránh lệch dòng nếu tab vừa bị sửa). */
function hopThuDong_(row, ma) {
  var r = read_(SH.HOP_THU).filter(function (x) { return x._row === Number(row); })[0];
  if (!r || String(r['Ma']) !== String(ma)) throw new Error('Tab ' + SH.HOP_THU.name + ' vừa thay đổi. Vui lòng đóng và mở lại màn hình này.');
  return r;
}
/** Đánh dấu đã tải bản nháp (đã tạo nháp). */
function hopThuXong_(r) {
  if (r['TrangThai'] !== HOP_THU_XONG) set_(SH.HOP_THU, r._row, { 'TrangThai': HOP_THU_XONG, 'NhapLuc': new Date() });
}
/** Tải một email: trả về file .eml (base64) và đánh dấu "Đã tạo nháp". */
function hopThuTaiEml(row, ma) {
  var r = hopThuDong_(row, ma);
  var eml = emlTuEmail_({ to: r['To'], cc: r['Cc'], subject: r['Subject'], html: r['BodyHtml'] });
  hopThuXong_(r);
  return { ten: tenFileEml_(r['Ma'], r['Subject']), b64: Utilities.base64Encode(eml, Utilities.Charset.UTF_8) };
}
/** Tải tất cả email đang chờ trong một file .zip (mỗi email một file .eml) và đánh dấu "Đã tạo nháp". */
function hopThuTaiZip() {
  var ds = hopThuDanhSach().cho;
  if (!ds.length) return { n: 0 };
  var rows = {};
  read_(SH.HOP_THU).forEach(function (r) { rows[r._row] = r; });
  var blobs = [];
  ds.forEach(function (it) {
    var r = rows[it.row];
    if (!r || String(r['Ma']) !== it.ma) return;
    var eml = emlTuEmail_({ to: r['To'], cc: r['Cc'], subject: r['Subject'], html: r['BodyHtml'] });
    blobs.push(Utilities.newBlob(eml, 'message/rfc822', it.ten));
    hopThuXong_(r);
  });
  var ngay = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HHmm');
  var zip = Utilities.zip(blobs, 'Ban nhap Outlook ' + ngay + '.zip');
  return { n: blobs.length, ten: zip.getName(), b64: Utilities.base64Encode(zip.getBytes()) };
}
/** Đưa email về lại "Chờ tạo nháp" (lỡ tải nhầm hoặc làm mất file). */
function hopThuTaiLai(row, ma) {
  var r = hopThuDong_(row, ma);
  set_(SH.HOP_THU, r._row, { 'TrangThai': HOP_THU_CHO, 'NhapLuc': '' });
  return true;
}
/** Menu: đưa ngay mọi email đang cần gửi (xác nhận, nhắc, cập nhật tuần) vào hộp thư rồi mở màn hình tải bản nháp. */
function menuHopThuOutlook() {
  hopThuGhi_(hopThuXacNhan_().concat(hopThuViecCanLam_(), hopThuPhieuTuan_(), hopThuTieuBan_('congviec')));
  var html = HtmlService.createHtmlOutputFromFile('HopThuEml').setWidth(1000).setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, 'Bản nháp Outlook (.eml) – mọi email cần gửi');
}
/** Màn hình bản tin/báo cáo: bấm "Tải bản nháp Outlook (.eml)". Lưu vào hộp thư (đã tạo nháp) và trả file. */
function hopThuBaoCao(mail) {
  if (!mail || !mail.to || !mail.subject) throw new Error('Báo cáo chưa có người nhận hoặc tiêu đề.');
  var html = boAnhNhung_(mail.html);
  var ma = 'BC-' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd') + '-' + String(mail.subject).replace(/\s+/g, ' ').slice(0, 80);
  var n = hopThuGhi_([{ ma: ma, loai: 'Bản tin / báo cáo', to: mail.to, cc: mail.cc, subject: mail.subject, html: html }]);
  var r = read_(SH.HOP_THU).filter(function (x) { return String(x['Ma']) === ma; })[0];
  if (r) hopThuXong_(r);
  var eml = emlTuEmail_({ to: mail.to, cc: mail.cc, subject: mail.subject, html: html });
  return { ok: true, moi: n, ten: tenFileEml_(ma, mail.subject), b64: Utilities.base64Encode(eml, Utilities.Charset.UTF_8) };
}
