/**
 * SCP War Room — Google Apps Script (gắn vào Google Sheet "SCP War Room").
 * Cài đặt: Tiện ích mở rộng → Apps Script → dán các file → chạy setup() một lần → Triển khai dạng Ứng dụng web.
 * Xem docs/HUONG-DAN-CAI-DAT.md.
 */

var SH = {
  CAU_HINH: { name: 'CauHinh', head: ['Khóa', 'Giá trị', 'Ghi chú'] },
  LOAI_XN: { name: 'LoaiXN', head: ['Mã loại', 'Tên loại', 'SLA (ngày làm việc)', 'Cho phép mặc nhiên đồng ý'] },
  NGAY_NGHI: { name: 'NgayNghi', head: ['Ngày (YYYY-MM-DD)', 'Lý do'] },
  TIEU_BAN: { name: 'DM_TieuBan', head: ['Mã TB', 'Tên tiểu ban', 'Cấu phần chính', 'Ghi chú'] },
  THANH_VIEN: { name: 'DM_ThanhVien', head: ['Mã TV', 'Họ tên', 'Email', 'Mã TB', 'Vai trò', 'Chức danh trong email', 'Ban Triển khai', 'Đang hoạt động'] },
  DAU_VIEC: { name: 'DauViec', head: ['Mã ĐV', 'Tên đầu việc', 'Cấu phần', 'Mã TB', 'Phụ trách (Mã TV)', 'Sản phẩm yêu cầu', 'Ngày giao', 'Hạn hoàn thành', 'Trạng thái', '% hoàn thành', 'Link sản phẩm', 'Ngày hoàn thành', 'Nghiệm thu', 'Mã XN', 'Ghi chú'] },
  HOP: { name: 'Hop', head: ['Mã họp', 'Tiêu đề', 'Mã TB chủ trì', 'Ngày', 'Giờ bắt đầu', 'Giờ kết thúc', 'Địa điểm / Link', 'Thành phần (Mã TV, cách nhau dấu phẩy)', 'Trạng thái', 'Mã XN kết luận'] },
  DIEM_DANH: { name: 'DiemDanh', head: ['Mã họp', 'Mã TV', 'Tình trạng'] },
  KET_LUAN: { name: 'KetLuan', head: ['Mã họp', 'STT', 'Nội dung kết luận', 'Mã TB thực hiện', 'Phụ trách (Mã TV)', 'Hạn', 'Mã ĐV phát sinh'] },
  XAC_NHAN: { name: 'XacNhan', head: ['Mã XN', 'Loại', 'Đối tượng', 'Tiêu đề', 'Nội dung', 'Phiên bản', 'Mã TV xác nhận', 'Email', 'Token', 'Tạo lúc', 'Hạn', 'Gửi lúc', 'Kênh gửi', 'Đã nhắc', 'Trạng thái', 'Kết quả lúc', 'Kênh', 'Ý kiến', 'Ý kiến sau hạn'] },
  LICH_TUAN: { name: 'LichTuan', head: ['Ngày', 'Giờ', 'Nội dung', 'Mã TB', 'Loại', 'Địa điểm', 'Nguồn'] },
  CAP_NHAT: { name: 'CapNhatNgay', head: ['Thời điểm', 'Mã TV', 'Mã ĐV', 'Trạng thái', '% hoàn thành', 'Link sản phẩm', 'Việc đã làm', 'Vướng mắc', 'Đóng góp thêm'] },
};
var TRANG_THAI_DV = ['Chưa bắt đầu', 'Đang làm', 'Chờ nghiệm thu', 'Hoàn thành', 'Tạm dừng'];
var TINH_TRANG_HOP = ['Có mặt', 'Đến muộn', 'Vắng có phép', 'Vắng không phép'];
var FORM_TAB = { CAP_NHAT: 'F_CapNhat', LICH: 'F_LichTuan', KET_LUAN: 'F_KetLuan' };
var TZ = 'Asia/Ho_Chi_Minh';

// ───────────────────────── tiện ích bảng ─────────────────────────
function ss_() { return SpreadsheetApp.getActive(); }
function sheet_(def) {
  var s = ss_().getSheetByName(def.name);
  if (!s) throw new Error('Thiếu tab ' + def.name + '. Hãy chạy setup().');
  return s;
}
/** Đọc tab thành mảng object theo tiêu đề cột; _row = số dòng thực (bắt đầu 2). */
function read_(def) {
  var s = sheet_(def), last = s.getLastRow();
  if (last < 2) return [];
  var vals = s.getRange(2, 1, last - 1, def.head.length).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    if (vals[i].join('') === '') continue;
    var o = { _row: i + 2 };
    for (var j = 0; j < def.head.length; j++) o[def.head[j]] = vals[i][j];
    out.push(o);
  }
  return out;
}
function append_(def, objs) {
  if (!objs.length) return;
  var s = sheet_(def);
  var rows = objs.map(function (o) { return def.head.map(function (h) { return o[h] === undefined ? '' : o[h]; }); });
  s.getRange(s.getLastRow() + 1, 1, rows.length, def.head.length).setValues(rows);
}
function set_(def, row, patch) {
  var s = sheet_(def);
  Object.keys(patch).forEach(function (k) {
    var c = def.head.indexOf(k);
    if (c < 0) throw new Error('Không có cột ' + k + ' trong ' + def.name);
    s.getRange(row, c + 1).setValue(patch[k]);
  });
}
function yes_(v) { return /^(có|co|x|yes|true|1)$/i.test(String(v).trim()); }
function asDate_(v) { if (!v) return null; if (v instanceof Date) return v; var d = new Date(v); return isNaN(d) ? null : d; }
function ymdCell_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  var s = String(v || '').trim(), m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
  return m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : s;
}
function hmCell_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'HH:mm') : String(v || '').trim().slice(0, 5); }

function cfg_() {
  var m = {};
  read_(SH.CAU_HINH).forEach(function (r) { m[r['Khóa']] = r['Giá trị']; });
  return m;
}
function setCfg_(key, val) {
  var r = read_(SH.CAU_HINH).filter(function (x) { return x['Khóa'] === key; })[0];
  if (r) set_(SH.CAU_HINH, r._row, { 'Giá trị': val });
  else append_(SH.CAU_HINH, [{ 'Khóa': key, 'Giá trị': val, 'Ghi chú': '' }]);
}
function holidays_() { return read_(SH.NGAY_NGHI).map(function (r) { return ymdCell_(r['Ngày (YYYY-MM-DD)']); }).filter(Boolean); }
function types_() {
  var t = {};
  read_(SH.LOAI_XN).forEach(function (r) { t[r['Mã loại']] = { ten: r['Tên loại'], sla: Number(r['SLA (ngày làm việc)']) || 2, auto: yes_(r['Cho phép mặc nhiên đồng ý']) }; });
  return t;
}
function members_() {
  return read_(SH.THANH_VIEN).map(function (r) {
    return { ma: r['Mã TV'], hoTen: r['Họ tên'], email: String(r['Email']).trim(), maTB: r['Mã TB'], vaiTro: r['Vai trò'],
      chucDanh: r['Chức danh trong email'], banTrienKhai: yes_(r['Ban Triển khai']), active: r['Đang hoạt động'] === '' || yes_(r['Đang hoạt động']) };
  });
}
function memberBy_(ma) { return members_().filter(function (m) { return m.ma === ma; })[0]; }
function truongTB_(maTB) { return members_().filter(function (m) { return m.active && m.maTB === maTB && /trưởng/i.test(m.vaiTro); }); }
function webUrl_() {
  var u = '';
  try { u = ScriptApp.getService().getUrl() || ''; } catch (e) { u = ''; }
  return u || String(cfg_()['WEB_APP_URL'] || '');
}
/** Token 32 ký tự hex, sinh bằng nguồn ngẫu nhiên của Google (UUID v4). */
function token_() { return Utilities.getUuid().replace(/-/g, '').toLowerCase(); }

// ───────────────────────── menu ─────────────────────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('SCP War Room')
    .addItem('Soạn email xác nhận (mới + nhắc)', 'showComposer')
    .addItem('Tạo yêu cầu xác nhận cho đầu việc đang chọn', 'menuTaoXacNhanDauViec')
    .addItem('Hủy và tạo phiên bản mới cho mã XN đang chọn', 'menuPhienBanMoi')
    .addItem('Ghi nhận xác nhận qua email (Cách 3) cho dòng đang chọn', 'menuGhiNhanEmail')
    .addSeparator()
    .addItem('Soạn Tin nhanh hôm nay', 'menuTinNhanh')
    .addItem('Soạn Lịch tuần tới', 'menuLichTuan')
    .addItem('Soạn Bản tin tuần (toàn ban)', 'menuBanTinTuan')
    .addItem('Soạn Báo cáo tuần Ban Triển khai', 'menuBaoCaoBTK')
    .addSeparator()
    .addItem('Cập nhật dashboard ngay', 'hourlyJob')
    .addItem('Tính điểm đóng góp tuần này', 'weeklyScore')
    .addItem('Làm mới danh sách chọn trong Form', 'refreshFormChoices')
    .addToUi();
}

// ───────────────────────── tạo yêu cầu xác nhận ─────────────────────────
/** Tạo các dòng XN (mỗi người 1 dòng, cùng mã). Trả về mã XN. */
function createXN_(o) {
  var types = types_();
  if (!types[o.loai]) throw new Error('Chưa khai báo loại xác nhận ' + o.loai + ' trong tab LoaiXN');
  var people = (o.nguoi || []).filter(function (m) { return m && m.email; });
  if (!people.length) throw new Error('Không có người cần xác nhận (kiểm tra Trưởng tiểu ban và email trong DM_ThanhVien)');
  var all = read_(SH.XAC_NHAN);
  var ma = o.ma || Core.nextXnCode(all.map(function (x) { return x['Mã XN']; }), Number(Utilities.formatDate(new Date(), TZ, 'yyyy')));
  var now = new Date();
  append_(SH.XAC_NHAN, people.map(function (m) {
    return { 'Mã XN': ma, 'Loại': o.loai, 'Đối tượng': o.doiTuong || '', 'Tiêu đề': o.tieuDe, 'Nội dung': o.noiDung, 'Phiên bản': o.phienBan || 1,
      'Mã TV xác nhận': m.ma, 'Email': m.email, 'Token': token_(), 'Tạo lúc': now, 'Trạng thái': Core.ST.CHUA_GUI, 'Đã nhắc': '' };
  }));
  return ma;
}

function menuTaoXacNhanDauViec() {
  var ui = SpreadsheetApp.getUi(), s = ss_().getActiveSheet();
  if (s.getName() !== SH.DAU_VIEC.name) return ui.alert('Hãy chọn một dòng trong tab DauViec.');
  var row = s.getActiveRange().getRow();
  var dv = read_(SH.DAU_VIEC).filter(function (r) { return r._row === row; })[0];
  if (!dv) return ui.alert('Dòng đang chọn không có đầu việc.');
  var resp = ui.prompt('Loại xác nhận', 'Nhập YCNV (Yêu cầu nghiệp vụ) hoặc NTSP (Nghiệm thu sản phẩm):', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var loai = resp.getResponseText().trim().toUpperCase();
  var ma = xnChoDauViec_(dv, loai);
  ui.alert('Đã tạo ' + ma + '. Mở menu SCP War Room → Soạn email xác nhận để gửi.');
}
function xnChoDauViec_(dv, loai) {
  var tt = truongTB_(dv['Mã TB']);
  var ten = loai === 'NTSP' ? 'Nghiệm thu: ' : 'Yêu cầu: ';
  var nd = 'Đầu việc ' + dv['Mã ĐV'] + ' – ' + dv['Tên đầu việc'] + '\nSản phẩm yêu cầu: ' + (dv['Sản phẩm yêu cầu'] || '—') +
    (dv['Link sản phẩm'] ? '\nLink sản phẩm: ' + dv['Link sản phẩm'] : '') + (dv['Hạn hoàn thành'] ? '\nHạn hoàn thành: ' + Utilities.formatDate(asDate_(dv['Hạn hoàn thành']), TZ, 'dd/MM/yyyy') : '');
  var ma = createXN_({ loai: loai, doiTuong: dv['Mã ĐV'], tieuDe: ten + dv['Tên đầu việc'], noiDung: nd, nguoi: tt });
  set_(SH.DAU_VIEC, dv._row, { 'Mã XN': ma });
  return ma;
}

function menuPhienBanMoi() {
  var ui = SpreadsheetApp.getUi(), s = ss_().getActiveSheet();
  if (s.getName() !== SH.XAC_NHAN.name) return ui.alert('Hãy chọn một dòng trong tab XacNhan (sửa nội dung ở cột Nội dung trước).');
  var row = s.getActiveRange().getRow();
  var x = read_(SH.XAC_NHAN).filter(function (r) { return r._row === row; })[0];
  if (!x) return;
  var ma = x['Mã XN'], ver = Number(x['Phiên bản']) || 1;
  var group = read_(SH.XAC_NHAN).filter(function (r) { return r['Mã XN'] === ma && r['Trạng thái'] !== Core.ST.HUY && Number(r['Phiên bản']) === ver; });
  var people = group.map(function (r) { return memberBy_(r['Mã TV xác nhận']); });
  group.forEach(function (r) { set_(SH.XAC_NHAN, r._row, { 'Trạng thái': Core.ST.HUY, 'Kênh': 'Thay bằng phiên bản ' + (ver + 1) }); });
  createXN_({ ma: ma, loai: x['Loại'], doiTuong: x['Đối tượng'], tieuDe: x['Tiêu đề'], noiDung: x['Nội dung'], phienBan: ver + 1, nguoi: people });
  ui.alert('Đã hủy phiên bản ' + ver + ' và tạo phiên bản ' + (ver + 1) + ' cho ' + ma + '. Link cũ hết hiệu lực; hãy gửi email mới.');
}

function menuGhiNhanEmail() {
  var ui = SpreadsheetApp.getUi(), s = ss_().getActiveSheet();
  if (s.getName() !== SH.XAC_NHAN.name) return ui.alert('Hãy chọn dòng của người đã trả lời email trong tab XacNhan.');
  var row = s.getActiveRange().getRow();
  var x = read_(SH.XAC_NHAN).filter(function (r) { return r._row === row; })[0];
  if (!x) return;
  var r1 = ui.prompt('Kết quả', 'Nhập DONG Y hoặc KHONG DONG Y (theo email trả lời của ' + x['Email'] + '):', ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  var r2 = ui.prompt('Bằng chứng', 'Dán tiêu đề + thời điểm email trả lời (hoặc link email trên Outlook web):', ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK || !r2.getResponseText().trim()) return ui.alert('Cần có bằng chứng email.');
  var dongY = /^dong ?y$/i.test(r1.getResponseText().trim().replace('Đ', 'D').replace('ồ', 'o'));
  applyResult_(x, dongY ? Core.ST.DONG_Y : Core.ST.KHONG, 'Email trả lời – ' + r2.getResponseText().trim(), '');
  ui.alert('Đã ghi nhận.');
}

// ───────────────────────── trang xác nhận (web app) ─────────────────────────
function doGet(e) {
  var t = e && e.parameter && e.parameter.t;
  var tpl = HtmlService.createTemplateFromFile('Confirm');
  t = /^[0-9a-f]{32}$/.test(String(t || '')) ? String(t) : (t ? 'x' : '');
  tpl.token = t;
  tpl.vm = JSON.stringify(t ? viewModel_(t) : { state: 'none' }).replace(/</g, '\\u003c');
  return tpl.evaluate().setTitle('SCP – Xác nhận').addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}
function findByToken_(t) {
  if (!/^[0-9a-f]{32}$/.test(t)) return null;
  return read_(SH.XAC_NHAN).filter(function (r) { return r['Token'] === t; })[0] || null;
}
function viewModel_(t) {
  sweepNow_();
  var x = findByToken_(t);
  if (!x) return { state: 'invalid' };
  var m = memberBy_(x['Mã TV xác nhận']) || {};
  var types = types_(), ty = types[x['Loại']] || {};
  var han = asDate_(x['Hạn']);
  var st = x['Trạng thái'];
  var state = st === Core.ST.HUY ? 'cancelled' : (st === Core.ST.CHO || st === Core.ST.CHUA_GUI) ? 'open'
    : (st === Core.ST.MAC_NHIEN || st === Core.ST.CHUYEN) ? 'expired' : 'done';
  return { state: state, ma: x['Mã XN'], loai: ty.ten || x['Loại'], tieuDe: x['Tiêu đề'], noiDung: String(x['Nội dung']), phienBan: x['Phiên bản'],
    hoTen: m.hoTen || '', han: han ? Core.formatVN(han) : '', trangThai: st, ketQuaLuc: x['Kết quả lúc'] ? Core.formatVN(asDate_(x['Kết quả lúc'])) : '',
    autoAllowed: !!ty.auto, ykSauHan: String(x['Ý kiến sau hạn'] || '') };
}
/** Gọi từ trang xác nhận. quyetDinh: 'dongy' | 'khong' | 'sauhan'. */
function respond(t, quyetDinh, yKien) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    t = String(t || ''); yKien = String(yKien || '').trim().slice(0, 2000);
    sweepNow_();
    var x = findByToken_(t);
    if (!x) return { state: 'invalid' };
    var st = x['Trạng thái'];
    if (quyetDinh === 'sauhan') {
      if (st !== Core.ST.MAC_NHIEN && st !== Core.ST.CHUYEN) throw new Error('Chỉ gửi ý kiến sau hạn khi mã đã hết hạn.');
      if (!yKien) throw new Error('Vui lòng nhập ý kiến.');
      set_(SH.XAC_NHAN, x._row, { 'Ý kiến sau hạn': '[' + Core.formatShort(new Date()) + '] ' + yKien });
      return viewModel_(t);
    }
    if (st !== Core.ST.CHO && st !== Core.ST.CHUA_GUI) return viewModel_(t);
    if (quyetDinh === 'khong' && !yKien) throw new Error('Vui lòng ghi rõ lý do không đồng ý / góp ý.');
    applyResult_(x, quyetDinh === 'dongy' ? Core.ST.DONG_Y : Core.ST.KHONG, 'Link/QR', yKien);
    return viewModel_(t);
  } finally { lock.releaseLock(); }
}
/** Ghi kết quả + hiệu ứng nghiệp vụ (nghiệm thu đầu việc). */
function applyResult_(x, trangThai, kenh, yKien) {
  var at = trangThai === Core.ST.MAC_NHIEN || trangThai === Core.ST.CHUYEN ? asDate_(x['Hạn']) : new Date();
  set_(SH.XAC_NHAN, x._row, { 'Trạng thái': trangThai, 'Kết quả lúc': at, 'Kênh': kenh, 'Ý kiến': yKien || '' });
  if (x['Loại'] !== 'NTSP') return;
  var dv = read_(SH.DAU_VIEC).filter(function (r) { return r['Mã ĐV'] === x['Đối tượng']; })[0];
  if (!dv) return;
  var group = read_(SH.XAC_NHAN).filter(function (r) { return r['Mã XN'] === x['Mã XN'] && r['Trạng thái'] !== Core.ST.HUY; });
  if (trangThai === Core.ST.KHONG) {
    set_(SH.DAU_VIEC, dv._row, { 'Nghiệm thu': 'Làm lại', 'Trạng thái': 'Đang làm', 'Ngày hoàn thành': '' });
  } else if (group.every(function (r) { return r['Trạng thái'] === Core.ST.DONG_Y || r['Trạng thái'] === Core.ST.MAC_NHIEN; })) {
    set_(SH.DAU_VIEC, dv._row, { 'Nghiệm thu': dv['Nghiệm thu'] === 'Làm lại' ? 'Làm lại' : 'Đạt lần đầu', 'Trạng thái': 'Hoàn thành', '% hoàn thành': 100,
      'Ngày hoàn thành': dv['Ngày hoàn thành'] || new Date() });
  }
}

// ───────────────────────── SLA: quét quá hạn ─────────────────────────
function sweepNow_() {
  var rows = read_(SH.XAC_NHAN);
  var list = rows.map(function (r) { return { loai: r['Loại'], trangThai: r['Trạng thái'], han: asDate_(r['Hạn']) }; });
  Core.sweep(list, new Date(), types_()).forEach(function (u) {
    var x = rows[u.index];
    applyResult_(x, u.trangThai, u.kenh, '');
  });
}
function hourlyJob() {
  sweepNow_();
  publishPublic();
}

// ───────────────────────── màn hình soạn email ─────────────────────────
function showComposer() {
  var html = HtmlService.createTemplateFromFile('Composer').evaluate().setWidth(1100).setHeight(760);
  SpreadsheetApp.getUi().showModalDialog(html, 'Soạn email xác nhận – Tổ Thư ký dự án SCP');
}
function qrDataUrl_(text) {
  var q = qrcode(0, 'M');
  q.addData(text);
  q.make();
  return q.createDataURL(6, 12);
}
function emailFor_(x, kind, qrSrc, han) {
  var types = types_(), ty = types[x['Loại']] || { sla: 2, auto: true, ten: x['Loại'] };
  var m = memberBy_(x['Mã TV xác nhận']) || { hoTen: '', email: x['Email'] };
  var cfg = cfg_();
  var link = webUrl_() + '?t=' + x['Token'];
  return { link: link, mail: Core.buildEmail({
    xn: { ma: x['Mã XN'], loai: x['Loại'], tenLoai: ty.ten, tieuDe: x['Tiêu đề'], noiDung: String(x['Nội dung']), phienBan: x['Phiên bản'], taoLuc: asDate_(x['Tạo lúc']), slaNgay: ty.sla },
    nguoi: { hoTen: m.hoTen, email: x['Email'] || m.email, chucDanh: m.chucDanh }, han: han, link: link, qrSrc: qrSrc,
    cfg: { hopThuChung: cfg['HOP_THU_CHUNG'], autoAllowed: ty.auto }, nhac: kind === 'nhac' }) };
}
function hanDuKien_(x) {
  var ty = types_()[x['Loại']] || { sla: 2 };
  return asDate_(x['Hạn']) || Core.computeDeadline(new Date(), ty.sla, holidays_(), String(cfg_()['GIO_HET_HAN'] || '17:00'));
}
/** Dữ liệu cho Composer: email mới (Chưa gửi) + email nhắc đến hạn. */
function getComposerData() {
  sweepNow_();
  if (!webUrl_()) return { error: 'Chưa có địa chỉ ứng dụng web. Hãy Triển khai → Triển khai mới → Ứng dụng web (xem hướng dẫn), rồi mở lại.' };
  var hol = holidays_(), nhacTruoc = Number(cfg_()['NHAC_TRUOC_NGAY']) || 1, now = new Date();
  var items = [];
  read_(SH.XAC_NHAN).forEach(function (x) {
    var kind = null;
    if (x['Trạng thái'] === Core.ST.CHUA_GUI) kind = 'moi';
    else if (Core.reminderDue({ trangThai: x['Trạng thái'], han: asDate_(x['Hạn']), daNhac: String(x['Đã nhắc'] || '').trim() !== '' }, now, hol, nhacTruoc)) kind = 'nhac';
    if (!kind) return;
    var han = hanDuKien_(x);
    var e = emailFor_(x, kind, qrDataUrl_(webUrl_() + '?t=' + x['Token']), han);
    items.push({ row: x._row, kind: kind, ma: x['Mã XN'], hoTen: (memberBy_(x['Mã TV xác nhận']) || {}).hoTen || x['Email'],
      han: Core.formatVN(han), hanIso: han.toISOString(), to: e.mail.to, cc: e.mail.cc, subject: e.mail.subject, html: e.mail.html });
  });
  return { items: items };
}
/** Tổ Thư ký bấm "Đã gửi". hanIso = hạn đã ghi trong email vừa gửi. */
function markSent(row, kind, kenhGui, hanIso) {
  var x = read_(SH.XAC_NHAN).filter(function (r) { return r._row === row; })[0];
  if (!x) throw new Error('Không tìm thấy dòng ' + row);
  if (kind === 'nhac') { set_(SH.XAC_NHAN, row, { 'Đã nhắc': 'Có – ' + Core.formatShort(new Date()) }); return { ok: true }; }
  if (x['Trạng thái'] !== Core.ST.CHUA_GUI) return { ok: true, note: 'Dòng này đã được đánh dấu gửi trước đó.' };
  var ty = types_()[x['Loại']] || { sla: 2 };
  var han = Core.computeDeadline(new Date(), ty.sla, holidays_(), String(cfg_()['GIO_HET_HAN'] || '17:00'));
  var warn = '';
  if (hanIso && new Date(hanIso).getTime() > han.getTime()) {
    // Email đã gửi ghi hạn muộn hơn → giữ hạn trong email để không bất lợi cho người nhận.
    han = new Date(hanIso);
  } else if (hanIso && new Date(hanIso).getTime() < han.getTime()) {
    warn = 'Email đã ghi hạn ' + Core.formatVN(new Date(hanIso)) + ', hệ thống giữ đúng hạn này.';
    han = new Date(hanIso);
  }
  set_(SH.XAC_NHAN, row, { 'Gửi lúc': new Date(), 'Kênh gửi': kenhGui || 'Outlook – Tổ Thư ký', 'Hạn': han, 'Trạng thái': Core.ST.CHO });
  return { ok: true, han: Core.formatVN(han), note: warn };
}
/** Dự phòng: Google tự gửi email (có QR nhúng) rồi đánh dấu đã gửi. */
function sendAuto(row, kind) {
  var x = read_(SH.XAC_NHAN).filter(function (r) { return r._row === row; })[0];
  if (!x) throw new Error('Không tìm thấy dòng ' + row);
  var han = hanDuKien_(x);
  var e = emailFor_(x, kind, 'cid:qr', han);
  var b64 = qrDataUrl_(e.link).split(',')[1];
  var blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/gif', 'QR-' + x['Mã XN'] + '.gif');
  MailApp.sendEmail({ to: e.mail.to, cc: e.mail.cc, subject: e.mail.subject, htmlBody: e.mail.html, body: e.mail.text,
    inlineImages: { qr: blob }, name: 'Tổ Thư ký dự án SCP', replyTo: e.mail.cc || undefined });
  return markSent(row, kind, 'Google tự gửi (dự phòng)', han.toISOString());
}

// ───────────────────────── bản tin định kỳ ─────────────────────────
function reportData_() {
  var cfg = cfg_();
  var tb = read_(SH.TIEU_BAN).map(function (r) { return { ma: r['Mã TB'], ten: r['Tên tiểu ban'], cauPhan: r['Cấu phần chính'] }; });
  var mem = members_(), byMa = {};
  mem.forEach(function (m) { byMa[m.ma] = m; });
  var dauViec = read_(SH.DAU_VIEC).map(function (r) {
    return { ma: r['Mã ĐV'], ten: r['Tên đầu việc'], cauPhan: r['Cấu phần'], maTB: r['Mã TB'], phuTrach: r['Phụ trách (Mã TV)'], han: asDate_(r['Hạn hoàn thành']),
      trangThai: r['Trạng thái'], pct: Number(r['% hoàn thành']) || 0, xongLuc: asDate_(r['Ngày hoàn thành']), maXN: r['Mã XN'], nghiemThu: r['Nghiệm thu'] };
  });
  var tbDT = {};
  read_(SH.HOP).forEach(function (h) { tbDT[h['Mã họp']] = h['Mã TB chủ trì']; });
  dauViec.forEach(function (v) { tbDT[v.ma] = v.maTB; });
  var xacNhan = read_(SH.XAC_NHAN).map(function (r) {
    var m = byMa[r['Mã TV xác nhận']] || {};
    return { ma: r['Mã XN'], loai: r['Loại'], tieuDe: r['Tiêu đề'], maTV: r['Mã TV xác nhận'], hoTen: m.hoTen || r['Email'], email: r['Email'], token: r['Token'],
      maTB: m.maTB || '', maTBDT: tbDT[r['Đối tượng']] || '', trangThai: r['Trạng thái'], han: asDate_(r['Hạn']), ketQuaLuc: asDate_(r['Kết quả lúc']), kenh: r['Kênh'] };
  });
  return { cfg: { hopThuChung: cfg['HOP_THU_CHUNG'], dashboardUrl: cfg['DASHBOARD_URL'] }, tieuBan: tb, thanhVien: mem, dauViec: dauViec, xacNhan: xacNhan, lich: lich_() };
}
function lich_() {
  var out = read_(SH.LICH_TUAN).map(function (r) { return { ngay: ymdCell_(r['Ngày']), gio: hmCell_(r['Giờ']), noiDung: r['Nội dung'], maTB: r['Mã TB'], loai: r['Loại'], diaDiem: r['Địa điểm'], nguon: r['Nguồn'] }; });
  var linked = {};
  out.forEach(function (l) { if (l.nguon) linked[l.nguon] = true; });
  read_(SH.HOP).forEach(function (h) {
    if (linked[h['Mã họp']] || h['Trạng thái'] === 'Hủy') return;
    out.push({ ngay: ymdCell_(h['Ngày']), gio: hmCell_(h['Giờ bắt đầu']), noiDung: h['Tiêu đề'], maTB: h['Mã TB chủ trì'], loai: 'Họp', diaDiem: h['Địa điểm / Link'], nguon: h['Mã họp'] });
  });
  return out;
}
function showReport_(title, mail) {
  var tpl = HtmlService.createTemplateFromFile('Report');
  tpl.data = JSON.stringify(mail).replace(/</g, '\\u003c');
  SpreadsheetApp.getUi().showModalDialog(tpl.evaluate().setWidth(1000).setHeight(760), title);
}
function menuTinNhanh() { sweepNow_(); showReport_('Tin nhanh hôm nay', Reports.tinNhanh(reportData_(), new Date(), holidays_())); }
function menuLichTuan() { showReport_('Lịch tuần tới', Reports.lichTuan(reportData_(), new Date(), holidays_())); }
function menuBanTinTuan() { showReport_('Bản tin tuần – toàn ban', Reports.banTinTuan(reportData_(), new Date())); }
function menuBaoCaoBTK() {
  var d = reportData_();
  d.diem = latestScores_();
  showReport_('Báo cáo tuần – Ban Triển khai', Reports.baoCaoBTK(d, new Date()));
}

// ───────────────────────── đóng góp thành viên ─────────────────────────
function dongGopSs_() {
  var id = cfg_()['DONGGOP_SHEET_ID'];
  if (!id) throw new Error('Chưa có file Đóng góp. Hãy chạy setup().');
  return SpreadsheetApp.openById(id);
}
function weeklyScore() {
  var now = new Date(), today = Core.ymdOf(now), mon = Reports.mondayOf(today);
  var start = Core.atLocal(mon, '00:00'), end = now;
  var inP = function (d) { return d && d.getTime() >= start.getTime() && d.getTime() <= end.getTime(); };
  var d = reportData_();
  var cfg = cfg_();
  var W = { hop: Number(cfg['TRONG_SO_HOP']) || 30, deadline: Number(cfg['TRONG_SO_DEADLINE']) || 30, sanpham: Number(cfg['TRONG_SO_SANPHAM']) || 30, chudong: Number(cfg['TRONG_SO_CHUDONG']) || 10 };
  var hopNgay = {};
  read_(SH.HOP).forEach(function (h) { hopNgay[h['Mã họp']] = ymdCell_(h['Ngày']); });
  var dd = read_(SH.DIEM_DANH);
  var gss = dongGopSs_();
  var cd = gss.getSheetByName('GhiNhanChuDong');
  // chép "Đóng góp thêm" mới từ CapNhatNgay sang để TT&KSRR duyệt (cột Duyệt: Có/Không)
  var readCd = function () { return cd.getLastRow() > 1 ? cd.getRange(2, 1, cd.getLastRow() - 1, 5).getValues() : []; };
  var key = function (t, ma) { return Utilities.formatDate(asDate_(t), TZ, 'yyyyMMddHHmmss') + '|' + ma; };
  var seen = {};
  readCd().forEach(function (v) { if (asDate_(v[0])) seen[key(v[0], v[1])] = true; });
  var add = [];
  read_(SH.CAP_NHAT).forEach(function (r) {
    var t = asDate_(r['Thời điểm']);
    if (!t || !String(r['Đóng góp thêm'] || '').trim() || seen[key(t, r['Mã TV'])]) return;
    add.push([t, r['Mã TV'], r['Đóng góp thêm'], '', '']);
  });
  if (add.length) cd.getRange(cd.getLastRow() + 1, 1, add.length, 5).setValues(add);
  var cdVals = readCd();

  var rows = d.thanhVien.filter(function (m) { return m.active; }).map(function (m) {
    var diemDanh = dd.filter(function (x) { return x['Mã TV'] === m.ma && hopNgay[x['Mã họp']] >= mon && hopNgay[x['Mã họp']] <= today; }).map(function (x) { return x['Tình trạng']; });
    var hanMuc = d.dauViec.filter(function (v) { return v.phuTrach === m.ma && inP(v.han); }).map(function (v) { return { hanLuc: v.han, xongLuc: v.xongLuc }; })
      .concat(d.xacNhan.filter(function (x) { return x.maTV === m.ma && inP(x.han) && x.trangThai !== Core.ST.HUY; })
        .map(function (x) { return { hanLuc: x.han, xongLuc: (x.kenh === Core.KENH_SLA) ? null : x.ketQuaLuc }; }));
    var nghiemThu = d.dauViec.filter(function (v) { return v.phuTrach === m.ma && inP(v.xongLuc) && v.nghiemThu; }).map(function (v) { return v.nghiemThu; });
    var chuDong = cdVals.filter(function (v) { return v[1] === m.ma && yes_(v[3]) && inP(asDate_(v[0])); }).length;
    var s = Core.scoreMember({ diemDanh: diemDanh, hanMuc: hanMuc, nghiemThu: nghiemThu, chuDong: chuDong }, W);
    var tb = d.tieuBan.filter(function (t) { return t.ma === m.maTB; })[0];
    return [m.ma, m.hoTen, tb ? tb.ten : m.maTB, f_(s.hop), f_(s.deadline), f_(s.sanpham), s.chudong, s.tong,
      diemDanh.length + ' buổi họp · ' + hanMuc.length + ' hạn · ' + nghiemThu.length + ' nghiệm thu · ' + chuDong + ' ghi nhận', '', 'Chờ duyệt'];
  });
  var name = 'Tuan ' + mon.split('-').reverse().join('-');
  var sh = gss.getSheetByName(name);
  var head = ['Mã TV', 'Họ tên', 'Tiểu ban', 'Tham gia họp', 'Đúng deadline', 'Đúng sản phẩm', 'Chủ động', 'Tổng', 'Dữ liệu tính', 'Nhận xét TT&KSRR', 'Trạng thái duyệt'];
  var keep = {};
  if (sh) {
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, head.length).getValues().forEach(function (v) { keep[v[0]] = [v[9], v[10]]; });
    sh.clear();
  } else sh = gss.insertSheet(name, 1);
  rows.forEach(function (r) { if (keep[r[0]]) { r[9] = keep[r[0]][0]; r[10] = keep[r[0]][1] || 'Chờ duyệt'; } });
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#f5efe0');
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.setFrozenRows(1);
  return name;
}
function f_(v) { return v == null ? '' : v; }
function latestScores_() {
  var gss = dongGopSs_();
  var tabs = gss.getSheets().map(function (s) { return s.getName(); }).filter(function (n) { return /^Tuan \d{2}-\d{2}-\d{4}$/.test(n); });
  if (!tabs.length) return { tuan: '(chưa tính)', daDuyet: false, rows: [] };
  tabs.sort(function (a, b) { var k = function (n) { return n.slice(11) + n.slice(8, 10) + n.slice(5, 7); }; return k(a) < k(b) ? 1 : -1; });
  var sh = gss.getSheetByName(tabs[0]);
  var vals = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues() : [];
  var mon = tabs[0].slice(5).split('-').reverse().join('-');
  var nul = function (x) { return x === '' ? null : x; };
  return { tuan: tabs[0].slice(5).replace(/-/g, '/') + ' – ' + Reports.ymdAdd(mon, 4).split('-').reverse().join('/'),
    daDuyet: vals.length > 0 && vals.every(function (v) { return v[10] === 'Đã duyệt'; }),
    rows: vals.map(function (v) { return { ma: v[0], hoTen: v[1], tieuBan: v[2], hop: nul(v[3]), deadline: nul(v[4]), sanpham: nul(v[5]), chudong: v[6], tong: v[7], nhanXet: v[9] }; }) };
}

// ───────────────────────── xuất dữ liệu cho dashboard ─────────────────────────
function publishPublic() {
  var id = cfg_()['PUBLIC_SHEET_ID'];
  if (!id) throw new Error('Chưa có file Public. Hãy chạy setup().');
  var d = reportData_();
  var hopTB = {};
  read_(SH.HOP).forEach(function (h) { hopTB[h['Mã họp']] = h['Mã TB chủ trì']; });
  d.diemDanhTB = read_(SH.DIEM_DANH).map(function (x) { return { maTB: hopTB[x['Mã họp']], tinhTrang: x['Tình trạng'] }; });
  var snap = Core.publicSnapshot(d, new Date());
  var pss = SpreadsheetApp.openById(id);
  var put = function (name, head, rows) {
    var s = pss.getSheetByName(name) || pss.insertSheet(name);
    s.clear();
    var all = [head].concat(rows);
    s.getRange(1, 1, all.length, head.length).setNumberFormat('@').setValues(all.map(function (r) { return r.map(function (c) { return c == null ? '' : String(c); }); }));
  };
  put('P_TongQuan', ['Khóa', 'Giá trị'], [['capNhatLuc', snap.tongQuan.capNhatLuc], ['duAn', 'Sun Construction Platform (SCP)']]);
  put('P_DauViec', ['ma', 'ten', 'cauPhan', 'maTB', 'tieuBan', 'han', 'trangThai', 'pct', 'quaHan', 'maXN'],
    snap.dauViec.map(function (v) { return [v.ma, v.ten, v.cauPhan, v.maTB, v.tieuBan, v.han, v.trangThai, v.pct, v.quaHan, v.maXN]; }));
  put('P_XacNhan', ['ma', 'loai', 'tieuDe', 'maTB', 'tieuBan', 'han', 'tinhTrang'],
    snap.xacNhan.map(function (x) { return [x.ma, x.loai, x.tieuDe, x.maTB, x.tieuBan, x.han, x.tinhTrang]; }));
  put('P_Lich', ['ngay', 'gio', 'noiDung', 'maTB', 'tieuBan', 'loai', 'diaDiem'],
    snap.lich.map(function (l) { return [l.ngay, l.gio, l.noiDung, l.maTB, l.tieuBan, l.loai, l.diaDiem]; }));
  put('P_TieuBan', ['ma', 'ten', 'cauPhan', 'soDV', 'hoanThanh', 'quaHan', 'pctTB', 'xnCho', 'tyLeDuHop'],
    snap.tieuBan.map(function (t) { return [t.ma, t.ten, t.cauPhan, t.soDV, t.hoanThanh, t.quaHan, t.pctTB, t.xnCho, t.tyLeDuHop]; }));
  return snap.tongQuan.capNhatLuc;
}

// ───────────────────────── Form ─────────────────────────
function onFormSubmitHandler(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = e.range.getSheet(), tab = sh.getName();
    var heads = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], vals = e.range.getValues()[0], o = {};
    heads.forEach(function (h, i) { o[String(h).trim()] = vals[i]; });
    var g = function (k) { var x = o[k]; return x instanceof Date ? x : String(x == null ? '' : x).trim(); };
    var code = function (s) { return String(s || '').split(' – ')[0].trim(); };
    if (tab === FORM_TAB.CAP_NHAT) formCapNhat_(g, code);
    else if (tab === FORM_TAB.LICH) formLich_(g, code);
    else if (tab === FORM_TAB.KET_LUAN) formKetLuan_(g, code);
    publishPublic();
  } finally { lock.releaseLock(); }
}
function formCapNhat_(g, code) {
  var maTV = code(g('Họ tên')), maDV = code(g('Đầu việc')), tt = g('Trạng thái'), pct = g('% hoàn thành');
  append_(SH.CAP_NHAT, [{ 'Thời điểm': new Date(), 'Mã TV': maTV, 'Mã ĐV': maDV, 'Trạng thái': tt, '% hoàn thành': pct, 'Link sản phẩm': g('Link sản phẩm'),
    'Việc đã làm': g('Việc đã làm hôm nay'), 'Vướng mắc': g('Vướng mắc / đề xuất'), 'Đóng góp thêm': g('Đóng góp thêm ngoài việc được giao') }]);
  var dv = read_(SH.DAU_VIEC).filter(function (r) { return r['Mã ĐV'] === maDV; })[0];
  if (!dv) return;
  var patch = {};
  if (tt) patch['Trạng thái'] = tt;
  if (pct !== '' && !isNaN(Number(pct))) patch['% hoàn thành'] = Math.max(0, Math.min(100, Number(pct)));
  if (g('Link sản phẩm')) patch['Link sản phẩm'] = g('Link sản phẩm');
  if (/^Hoàn thành/.test(tt)) {
    // Hoàn thành phải qua nghiệm thu của Trưởng tiểu ban
    patch['Trạng thái'] = 'Chờ nghiệm thu';
    tt = 'Chờ nghiệm thu';
  }
  if (tt === 'Chờ nghiệm thu' && !dv['Ngày hoàn thành']) patch['Ngày hoàn thành'] = new Date();
  set_(SH.DAU_VIEC, dv._row, patch);
  if (tt === 'Chờ nghiệm thu') {
    var open = read_(SH.XAC_NHAN).some(function (x) { return x['Loại'] === 'NTSP' && x['Đối tượng'] === maDV && (x['Trạng thái'] === Core.ST.CHUA_GUI || x['Trạng thái'] === Core.ST.CHO); });
    if (!open) {
      try { xnChoDauViec_(read_(SH.DAU_VIEC).filter(function (r) { return r['Mã ĐV'] === maDV; })[0], 'NTSP'); }
      catch (err) { set_(SH.DAU_VIEC, dv._row, { 'Ghi chú': 'Chưa tạo được yêu cầu nghiệm thu: ' + err.message }); }
    }
  }
}
function formLich_(g, code) {
  var maTB = code(g('Tiểu ban')), ngay = ymdCell_(g('Ngày')), gio = String(g('Giờ (HH:mm)')).slice(0, 5), loai = g('Loại') || 'Họp';
  var nguon = 'Form';
  if (loai === 'Họp') {
    var ma = 'H-' + ngay.replace(/-/g, '') + '-' + ('0' + (read_(SH.HOP).filter(function (h) { return ymdCell_(h['Ngày']) === ngay; }).length + 1)).slice(-2);
    var tp = members_().filter(function (m) { return m.active && m.maTB === maTB; }).map(function (m) { return m.ma; }).join(', ');
    append_(SH.HOP, [{ 'Mã họp': ma, 'Tiêu đề': g('Nội dung'), 'Mã TB chủ trì': maTB, 'Ngày': ngay, 'Giờ bắt đầu': gio, 'Địa điểm / Link': g('Địa điểm / Link'),
      'Thành phần (Mã TV, cách nhau dấu phẩy)': tp, 'Trạng thái': 'Dự kiến' }]);
    nguon = ma;
  }
  append_(SH.LICH_TUAN, [{ 'Ngày': ngay, 'Giờ': gio, 'Nội dung': g('Nội dung'), 'Mã TB': maTB, 'Loại': loai, 'Địa điểm': g('Địa điểm / Link'), 'Nguồn': nguon }]);
}
function formKetLuan_(g, code) {
  var list = function (k) { return g(k) ? String(g(k)).split(/,\s+/).map(code).filter(Boolean) : []; };
  var maHop = code(g('Cuộc họp'));
  var hop = read_(SH.HOP).filter(function (h) { return h['Mã họp'] === maHop; })[0];
  if (!hop) {
    var ngay = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    maHop = 'H-' + ngay.replace(/-/g, '') + '-PS' + ('0' + (read_(SH.HOP).length + 1)).slice(-2);
    append_(SH.HOP, [{ 'Mã họp': maHop, 'Tiêu đề': g('Tiêu đề họp phát sinh') || 'Họp phát sinh', 'Mã TB chủ trì': code(g('Tiểu ban chủ trì')), 'Ngày': ngay, 'Trạng thái': 'Đã họp' }]);
    hop = read_(SH.HOP).filter(function (h) { return h['Mã họp'] === maHop; })[0];
  }
  var coMat = list('Có mặt'), muon = list('Đến muộn'), phep = list('Vắng có phép');
  var tp = String(hop['Thành phần (Mã TV, cách nhau dấu phẩy)'] || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean);
  var all = {};
  tp.concat(coMat, muon, phep).forEach(function (m) { all[m] = true; });
  var dd = Object.keys(all).map(function (m) {
    var t = muon.indexOf(m) >= 0 ? 'Đến muộn' : coMat.indexOf(m) >= 0 ? 'Có mặt' : phep.indexOf(m) >= 0 ? 'Vắng có phép' : 'Vắng không phép';
    return { 'Mã họp': maHop, 'Mã TV': m, 'Tình trạng': t };
  });
  // ghi đè điểm danh cũ của cuộc họp (nếu nộp lại)
  var old = read_(SH.DIEM_DANH).filter(function (r) { return r['Mã họp'] === maHop; });
  old.reverse().forEach(function (r) { sheet_(SH.DIEM_DANH).deleteRow(r._row); });
  append_(SH.DIEM_DANH, dd);
  var kl = g('Kết luận (mỗi dòng một kết luận)').split(/\r?\n/).map(function (s) { return s.replace(/^\s*[-–•\d.)]+\s*/, '').trim(); }).filter(Boolean);
  append_(SH.KET_LUAN, kl.map(function (s, i) { return { 'Mã họp': maHop, 'STT': i + 1, 'Nội dung kết luận': s, 'Mã TB thực hiện': hop['Mã TB chủ trì'] }; }));
  var patch = { 'Trạng thái': 'Đã họp' };
  var nguoi = list('Người cần xác nhận kết luận').map(memberBy_).filter(Boolean);
  if (kl.length && nguoi.length) {
    var ngayHop = ymdCell_(hop['Ngày']).split('-').reverse().join('/');
    patch['Mã XN kết luận'] = createXN_({ loai: 'KLH', doiTuong: maHop, tieuDe: 'Kết luận họp: ' + hop['Tiêu đề'] + ' (' + ngayHop + ')',
      noiDung: kl.map(function (s, i) { return (i + 1) + '. ' + s; }).join('\n'), nguoi: nguoi });
  }
  set_(SH.HOP, hop._row, patch);
}

function refreshFormChoices() {
  var cfg = cfg_();
  var mem = members_().filter(function (m) { return m.active; });
  var memLabels = mem.map(function (m) { return m.ma + ' – ' + m.hoTen; });
  var tbLabels = read_(SH.TIEU_BAN).map(function (t) { return t['Mã TB'] + ' – ' + t['Tên tiểu ban']; });
  var dvLabels = read_(SH.DAU_VIEC).filter(function (r) { return r['Trạng thái'] !== 'Hoàn thành'; }).map(function (r) { return r['Mã ĐV'] + ' – ' + r['Tên đầu việc']; });
  var hopLabels = read_(SH.HOP).filter(function (h) { return h['Trạng thái'] !== 'Hủy'; })
    .map(function (h) { return h['Mã họp'] + ' – ' + h['Tiêu đề'] + ' – ' + ymdCell_(h['Ngày']).split('-').reverse().join('/'); });
  hopLabels.push('PS – Họp phát sinh (ghi tiêu đề ở câu dưới)');
  var truong = mem.filter(function (m) { return /trưởng/i.test(m.vaiTro); }).map(function (m) { return m.ma + ' – ' + m.hoTen; });
  var setList = function (form, title, choices) {
    var it = form.getItems().filter(function (i) { return i.getTitle() === title; })[0];
    if (!it || !choices.length) return;
    if (it.getType() === FormApp.ItemType.LIST) it.asListItem().setChoiceValues(choices);
    else if (it.getType() === FormApp.ItemType.CHECKBOX) it.asCheckboxItem().setChoiceValues(choices);
  };
  var f1 = FormApp.openById(cfg['FORM_CAP_NHAT_ID']), f2 = FormApp.openById(cfg['FORM_LICH_ID']), f3 = FormApp.openById(cfg['FORM_KET_LUAN_ID']);
  setList(f1, 'Họ tên', memLabels); setList(f1, 'Đầu việc', dvLabels.length ? dvLabels : ['(chưa có đầu việc)']);
  setList(f2, 'Tiểu ban', tbLabels);
  setList(f3, 'Cuộc họp', hopLabels); setList(f3, 'Tiểu ban chủ trì', tbLabels);
  ['Có mặt', 'Đến muộn', 'Vắng có phép'].forEach(function (t) { setList(f3, t, memLabels); });
  setList(f3, 'Người cần xác nhận kết luận', truong.length ? truong : memLabels);
}
