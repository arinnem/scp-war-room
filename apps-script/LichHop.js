/**
 * Quản lý lịch họp ngay trên War Room (dashboard/lich-hop.js gọi doPost bằng JSON: lhMo, lhLuu, lhXoa, lhKhoiPhuc).
 * Dữ liệu là tab Weekly_Meetings, dùng chung với Form "Đăng ký lịch tuần tới", biên bản họp, Dashboard và Gantt.
 *
 * Ai được sửa (dùng lại mã sẵn có của bảng Cập nhật tiến độ, không có mã mới):
 *  - Mã cập nhật tiểu ban → lịch do tiểu ban đó chủ trì.
 *  - Link cá nhân → các tiểu ban mà người đó là Trưởng, thư ký hoặc người báo cáo.
 *  - Mã / thành viên của Tổ Thư ký (tiểu ban có chữ "Thư ký" trong tên) → lịch của mọi tiểu ban.
 * Xóa = đổi TrangThai_Hop thành "Hủy": ẩn khỏi War Room, Gantt, email và Form, khôi phục lại được.
 */
var LOAI_LICH = ['Họp', 'Làm việc', 'Hạn nộp sản phẩm'];

/** Mã họp mới của một ngày: H-yyyymmdd-nn, nn lớn hơn mọi mã đã cấp cho ngày đó (kể cả cuộc họp đã hủy hoặc đã dời ngày). */
function maHopMoi_(ngay) {
  var dau = 'H-' + ngay.replace(/-/g, '') + '-', max = 0;
  read_(SH.WEEKLY_MEETINGS).forEach(function (h) {
    var ma = String(h['MaHop'] || '');
    if (ma.indexOf(dau) === 0 && /^\d+$/.test(ma.slice(dau.length))) max = Math.max(max, Number(ma.slice(dau.length)));
  });
  return dau + ('0' + (max + 1)).slice(max + 1 > 99 ? -3 : -2);
}
/** Người gọi được quản lý lịch của tiểu ban nào: { ma, ten, toanBo, tb: [{ ma, ten }] }. */
function lhQuyen_(b) {
  var ds = read_(SH.TIEU_BAN).filter(function (t) { return t['Mã TB']; }).map(function (t) { return { ma: t['Mã TB'], ten: t['Tên tiểu ban'] }; });
  var laThuKy = function (t) { return /thư ký/i.test(t.ten); };
  var q, cua;
  if (b.u) {
    var m = phieuMember_(b.u);
    if (!m) throw new Error('Link cá nhân không hợp lệ hoặc đã được cấp lại. Vui lòng mở link trong email mới nhất, hoặc liên hệ Tổ Thư ký.');
    var dauMoi = dauMoiTB_();
    cua = ds.filter(function (t) {
      return (t.ma === m.maTB && (/trưởng|thư ký/i.test(m.vaiTro) || laThuKy(t))) || (dauMoi[t.ma] || []).indexOf(m.ma) >= 0;
    });
    // Làm người báo cáo thay cho Tổ Thư ký không có nghĩa là người của Tổ Thư ký
    q = { ma: m.ma, ten: m.hoTen, toanBo: cua.some(function (t) { return laThuKy(t) && t.ma === m.maTB; }) };
    if (!cua.length) throw new Error('Link cá nhân này chưa có quyền sửa lịch họp. Trưởng tiểu ban, người báo cáo, thư ký tiểu ban và Tổ Thư ký được sửa; anh/chị có thể nhập Mã cập nhật tiểu ban.');
  } else {
    var x = tbTheoMa_(b.k);
    if (!x) throw new Error('Mã cập nhật tiểu ban không đúng hoặc đã được cấp lại. Vui lòng liên hệ Tổ Thư ký.');
    cua = ds.filter(function (t) { return t.ma === x['Mã TB']; });
    q = { ma: x['Mã TB'], ten: x['Tên tiểu ban'], toanBo: cua.some(laThuKy) };
  }
  q.tb = q.toanBo ? ds : cua;
  return q;
}
function lhDuoc_(q, maTB) { return q.toanBo || q.tb.some(function (t) { return t.ma === maTB; }); }
/** Dấu vân tay của một dòng lịch: đổi bất kỳ ô nào là khác, để không ghi đè thay đổi của người khác. */
function lhDau_(h) {
  var s = SH.WEEKLY_MEETINGS.head.map(function (k) {
    var v = h[k];
    return k === 'Ngay' ? ymdCell_(v) : /^Gio_/.test(k) ? hmCell_(v) : v instanceof Date ? v.getTime() : String(v == null ? '' : v);
  }).join('\u0001'), a = 5381, c = 52711;
  for (var i = 0; i < s.length; i++) { var n = s.charCodeAt(i); a = (a * 33 ^ n) >>> 0; c = (c * 31 + n) >>> 0; }
  return a.toString(16) + '-' + c.toString(16);
}
function lhMaTV_(v) { return String(v || '').split(/[\s,;\/]+/).filter(String); }
/** Mã họp đã có biên bản (điểm danh, kết luận hoặc mã xác nhận kết luận). */
function lhCoBienBan_() {
  var co = {};
  read_(SH.DIEM_DANH).concat(read_(SH.KET_LUAN)).forEach(function (r) { if (r['Mã họp']) co[r['Mã họp']] = true; });
  return function (h) { return !!(h['MaXN_KetLuan'] || (h['MaHop'] && co[h['MaHop']])); };
}
function lhMo_(b) {
  var q = lhQuyen_(b), bienBan = lhCoBienBan_(), demo = !b.u && laMaDemo_(b.k);
  return { ok: true, ma: q.ma, ten: q.ten, toanBo: q.toanBo, tb: q.tb, loai: LOAI_LICH,
    tv: members_().filter(function (m) { return m.active && m.ma; }).map(function (m) { return { ma: m.ma, hoTen: tenHien_(m, demo), maTB: m.maTB || '' }; }),
    hop: read_(SH.WEEKLY_MEETINGS).filter(function (h) { return lhDuoc_(q, h['MaTB']); }).map(function (h) {
      return { row: h._row, dau: lhDau_(h), maHop: h['MaHop'] || '', tieuDe: String(h['Session_Title'] || ''), maTB: h['MaTB'] || '', ngay: ymdCell_(h['Ngay']), gio: hmCell_(h['Gio_BatDau']),
        gioKT: hmCell_(h['Gio_KetThuc']), loai: h['Loai'] || 'Họp', diaDiem: String(h['DiaDiem'] || ''), mucTieu: String(h['Deliverable_Goal'] || ''),
        thanhPhan: lhMaTV_(h['ThanhPhan_MaTV']), trangThai: h['TrangThai_Hop'] || 'Dự kiến', bienBan: bienBan(h) };
    }) };
}
/** Dòng lịch đang sửa. Không còn khớp dấu vân tay = có người vừa đổi. Dòng bị dời chỗ (nạp lại Gantt) vẫn tìm được. */
function lhTim_(q, x) {
  var ds = read_(SH.WEEKLY_MEETINGS).filter(function (h) { return lhDau_(h) === String(x.dau || ''); });
  var h = ds.filter(function (r) { return r._row === Number(x.row); })[0] || ds[0];
  if (!h) throw new Error('Mục lịch này vừa được người khác thay đổi. Vui lòng tải lại lịch rồi sửa lại.');
  if (!lhDuoc_(q, h['MaTB'])) throw new Error('Mục lịch này do tiểu ban khác chủ trì, anh/chị không có quyền sửa.');
  return h;
}
/** Chạy trong khóa, rồi cập nhật Public và trả lại danh sách mới nhất. viec(q) → câu báo kết quả. */
function lhGhi_(b, viec) {
  var lock = LockService.getScriptLock(), bao;
  lock.waitLock(30000);
  try { bao = viec(lhQuyen_(b)); } finally { lock.releaseLock(); }
  try { publishPublic(); } catch (e) { Logger.log('publishPublic sau khi sửa lịch họp: ' + e.message); }
  return Object.assign(lhMo_(b), { bao: bao });
}
/** Thêm (không có hop.dau) hoặc sửa một mục lịch. */
function lhLuu_(b) {
  return lhGhi_(b, function (q) {
    var x = b.hop || {}, cu = x.dau ? lhTim_(q, x) : null;
    var tieuDe = chuAnToan_(x.tieuDe).slice(0, 300), ngay = ymdCell_(x.ngay), gio = String(x.gio || ''), gioKT = String(x.gioKT || ''), GIO = /^([01]\d|2[0-3]):[0-5]\d$/;
    var tb = q.tb.filter(function (t) { return t.ma === x.maTB; })[0];
    if (!tieuDe) throw new Error('Vui lòng nhập nội dung.');
    if (!tb) throw new Error('Vui lòng chọn tiểu ban chủ trì.');
    if (!ngay) throw new Error('Vui lòng chọn ngày.');
    if (!GIO.test(gio)) throw new Error('Vui lòng nhập giờ bắt đầu dạng 09:00.');
    if (gioKT && !(GIO.test(gioKT) && gioKT > gio)) throw new Error('Giờ kết thúc phải sau giờ bắt đầu.');
    if (LOAI_LICH.indexOf(x.loai) < 0) throw new Error('Vui lòng chọn loại lịch.');
    if (cu && cu['TrangThai_Hop'] === 'Hủy') throw new Error('Mục lịch này đã bị xóa. Vui lòng khôi phục trước khi sửa.');
    if (cu && x.loai !== 'Họp' && lhCoBienBan_()(cu)) throw new Error('Cuộc họp đã có biên bản nên không đổi loại được.');
    var trung = read_(SH.WEEKLY_MEETINGS).some(function (h) {
      return (!cu || h._row !== cu._row) && h['TrangThai_Hop'] !== 'Hủy' && h['MaTB'] === tb.ma && ymdCell_(h['Ngay']) === ngay && hmCell_(h['Gio_BatDau']) === gio && String(h['Session_Title']).trim() === tieuDe;
    });
    if (trung) throw new Error('Đã có mục lịch cùng nội dung, ngày và giờ của tiểu ban này.');

    var mem = members_().filter(function (m) { return m.active; }), cuTP = cu ? lhMaTV_(cu['ThanhPhan_MaTV']) : [];
    var hopLe = {}; mem.forEach(function (m) { hopLe[m.ma] = true; });
    var tp = Array.isArray(x.thanhPhan)
      ? x.thanhPhan.map(String).filter(function (m, i, a) { return hopLe[m] && a.indexOf(m) === i; }).concat(cuTP.filter(function (m) { return !hopLe[m]; }))
      : (cu ? cuTP : mem.filter(function (m) { return m.maTB === tb.ma; }).map(function (m) { return m.ma; }));
    var o = { Session_Title: tieuDe, MaTB: tb.ma, Ngay: ngay, Gio_BatDau: gio, Gio_KetThuc: gioKT, Loai: x.loai, DiaDiem: chuAnToan_(x.diaDiem).slice(0, 500),
      Deliverable_Goal: chuAnToan_(x.mucTieu).slice(0, 1000), ThanhPhan_MaTV: x.loai === 'Họp' ? tp.join(', ') : '' };
    if (!cu || ymdCell_(cu['Ngay']) !== ngay || hmCell_(cu['Gio_BatDau']) !== gio) o.Time_Label = formatShortTimeLabel_(ngay, gio);
    if (!cu || cu['MaTB'] !== tb.ma) o.PIC = tb.ten;
    if (x.loai === 'Họp' && !(cu && cu['MaHop'])) o.MaHop = maHopMoi_(ngay);
    if (cu) set_(SH.WEEKLY_MEETINGS, cu._row, o);
    else append_(SH.WEEKLY_MEETINGS, [Object.assign({ Accent: 'gold', TrangThai_Hop: 'Dự kiến' }, o)]);
    return (cu ? 'Đã lưu thay đổi: ' : 'Đã thêm: ') + String(x.tieuDe).trim() + ', ' + formatShortTimeLabel_(ngay, gio) + '.';
  });
}
/** Xóa (Hủy) hoặc khôi phục (Dự kiến) một mục lịch. */
function lhDoiTrangThai_(b, moi) {
  return lhGhi_(b, function (q) {
    var h = lhTim_(q, b.hop || {}), xoa = moi === 'Hủy';
    if (xoa && lhCoBienBan_()(h)) throw new Error('Cuộc họp đã có biên bản hoặc điểm danh nên không xóa được.');
    if (xoa !== (h['TrangThai_Hop'] === 'Hủy')) set_(SH.WEEKLY_MEETINGS, h._row, { TrangThai_Hop: moi });
    return (xoa ? 'Đã xóa: ' : 'Đã khôi phục: ') + h['Session_Title'] + '.';
  });
}
