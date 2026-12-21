/**
 * SCP War Room — soạn các bản tin định kỳ (thuần, không gọi dịch vụ Google).
 * Tin nhanh hằng ngày · Lịch tuần tới · Bản tin tuần toàn ban · Báo cáo tuần Ban Triển khai · Việc cần làm (tổng hợp theo người).
 */
var Reports = (function () {
  var C = (typeof Core !== 'undefined') ? Core : require('./Core.js');
  var esc = C.esc;
  var F = 'font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.5;color:#1f2933';
  var H = 'margin:18px 0 6px;font-size:14px;font-weight:600;color:#7a5a00';
  var TH = 'text-align:left;padding:6px 10px;background:#f5efe0;border-bottom:1px solid #e0d6bd;font-weight:600;font-size:13px';
  var TD = 'padding:6px 10px;border-bottom:1px solid #eceff1;font-size:13px;vertical-align:top';
  var THU = ['Chủ nhật', 'thứ Hai', 'thứ Ba', 'thứ Tư', 'thứ Năm', 'thứ Sáu', 'thứ Bảy'];

  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function msOf(ymd) { var p = ymd.split('-'); return Date.UTC(+p[0], +p[1] - 1, +p[2]); }
  function ymdAdd(ymd, days) { var d = new Date(msOf(ymd) + days * 86400000); return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate()); }
  function dmy(ymd) { var p = ymd.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
  function dow(ymd) { return new Date(msOf(ymd)).getUTCDay(); }
  function dayLabel(ymd) { return THU[dow(ymd)] + ' ' + dmy(ymd); }
  function tbName(d, ma) { var t = (d.tieuBan || []).filter(function (x) { return x.ma === ma; })[0]; return t ? t.ten : (ma || ''); }
  /** Bảng HTML; ô dạng { html: '…' } là HTML đã an toàn (link do hệ thống tạo), ô khác được escape. */
  function table(head, rows) {
    if (!rows.length) return '<p style="margin:4px 0;color:#52606d">Không có.</p>';
    return '<table style="border-collapse:collapse;' + F + '"><tr>' + head.map(function (h) { return '<th style="' + TH + '">' + esc(h) + '</th>'; }).join('') + '</tr>' +
      rows.map(function (r) { return '<tr>' + r.map(function (c) { return '<td style="' + TD + '">' + (c && typeof c === 'object' && c.html != null ? c.html : (c == null || c === '' ? '—' : esc(c))) + '</td>'; }).join('') + '</tr>'; }).join('') + '</table>';
  }
  function wrap(parts, d) {
    var link = d.cfg && d.cfg.dashboardUrl ? '<p style="margin-top:16px">Xem chi tiết trên dashboard War room: <a href="' + esc(d.cfg.dashboardUrl) + '">' + esc(d.cfg.dashboardUrl) + '</a></p>' : '';
    return '<div style="' + F + '">' + parts.join('') + link + '<p style="margin-top:18px">Trân trọng,<br>Tổ Thư ký dự án SCP</p></div>';
  }
  function recipients(d, onlyBTK) {
    var list = (d.thanhVien || []).filter(function (t) { return t.active && t.email && (!onlyBTK || t.banTrienKhai); }).map(function (t) { return t.email; });
    if (!list.length) throw new Error(onlyBTK ? 'Chưa có thành viên Ban Triển khai nào trong danh sách' : 'Chưa có thành viên đang hoạt động');
    return list.join('; ');
  }
  function leafTasks(d) {
    var raw = d.dauViec || [];
    var hasChild = {};
    raw.forEach(function (v) { if (v.parent) hasChild[String(v.parent)] = true; });
    return raw.filter(function (v) { return !v.isSummary && !hasChild[String(v.ma)]; });
  }
  function quaHan(d, now) {
    return leafTasks(d).filter(function (v) { return !daBaoXong(v.trangThai, v.pct) && v.han && now.getTime() > +new Date(v.han); });
  }
  /** Đã xong về phía người thực hiện: Hoàn thành hoặc đạt 100% ("Chờ nghiệm thu" là dữ liệu cũ) → không nhắc quá hạn / sắp đến hạn. */
  function daBaoXong(tt, pct) {
    return tt === 'Hoàn thành' || tt === 'Chờ nghiệm thu' || /^Hoàn thành/.test(String(tt || '')) || Number(pct) >= 100;
  }
  function choXN(d) { return (d.xacNhan || []).filter(function (x) { return x.trangThai === 'Chờ xác nhận' || x.trangThai === 'Chưa gửi'; }); }
  function mondayOf(ymd) { var w = dow(ymd); return ymdAdd(ymd, w === 0 ? -6 : 1 - w); }

  function tongHopTieuBan(d, now) {
    var qh = quaHan(d, now), cho = choXN(d), leaves = leafTasks(d);
    return (d.tieuBan || []).map(function (t) {
      var dv = leaves.filter(function (v) { return v.maTB === t.ma; });
      var pct = dv.length ? Math.round(dv.reduce(function (a, v) { return a + (Number(v.pct) || 0); }, 0) / dv.length) : 0;
      return [t.ten, dv.length, dv.filter(function (v) { return v.trangThai === 'Hoàn thành'; }).length,
        qh.filter(function (v) { return v.maTB === t.ma; }).length, pct + '%', cho.filter(function (x) { return x.maTB === t.ma; }).length];
    });
  }
  function tongHopCauPhan(d) {
    var leaves = leafTasks(d);
    return ['Quy trình', 'Dữ liệu', 'Số hóa'].map(function (cp) {
      var dv = leaves.filter(function (v) { return v.cauPhan === cp; });
      var pct = dv.length ? Math.round(dv.reduce(function (a, v) { return a + (Number(v.pct) || 0); }, 0) / dv.length) : 0;
      return [cp, dv.length, dv.filter(function (v) { return v.trangThai === 'Hoàn thành'; }).length, pct + '%'];
    });
  }

  function tinNhanh(d, now, holidays) {
    var today = C.ymdOf(now), next = C.addWorkingDays(today, 1, holidays || []);
    var qh = quaHan(d, now).map(function (v) { return [tbName(d, v.maTB), v.ma, v.ten, C.formatShort(new Date(v.han)).slice(6), (Number(v.pct) || 0) + '%']; })
      .sort(function (a, b) { return a[0] < b[0] ? -1 : 1; });
    var kq = (d.xacNhan || []).filter(function (x) { return x.ketQuaLuc && C.ymdOf(new Date(x.ketQuaLuc)) === today; })
      .map(function (x) { return [x.ma, x.tieuDe, x.hoTen, x.trangThai, C.formatShort(new Date(x.ketQuaLuc)).slice(0, 5)]; });
    var cho = choXN(d).map(function (x) { return [x.ma, x.tieuDe, tbName(d, x.maTB), x.han ? C.formatShort(new Date(x.han)) : 'Chưa gửi']; });
    var lich = (d.lich || []).filter(function (l) { return l.ngay === next; }).sort(function (a, b) { return a.gio < b.gio ? -1 : 1; })
      .map(function (l) { return [l.gio, l.noiDung, tbName(d, l.maTB), l.diaDiem]; });
    var html = wrap([
      '<p>Kính gửi các anh/chị thành viên dự án SCP,</p><p>Tổ Thư ký gửi tin nhanh cuối ngày ' + dmy(today) + '.</p>',
      '<p style="' + H + '">1. Đầu việc quá hạn (' + qh.length + ')</p>', table(['Tiểu ban', 'Mã', 'Đầu việc', 'Hạn', 'Tiến độ'], qh),
      '<p style="' + H + '">2. Kết quả xác nhận trong ngày (' + kq.length + ')</p>', table(['Mã XN', 'Nội dung', 'Người xác nhận', 'Kết quả', 'Lúc'], kq),
      '<p style="' + H + '">3. Yêu cầu xác nhận đang chờ (' + cho.length + ')</p>', table(['Mã XN', 'Nội dung', 'Tiểu ban', 'Hạn'], cho),
      '<p style="' + H + '">4. Lịch ' + dayLabel(next) + '</p>', table(['Giờ', 'Nội dung', 'Tiểu ban', 'Địa điểm'], lich),
    ], d);
    return { to: recipients(d, false), cc: d.cfg.hopThuChung, subject: '[SCP] Tin nhanh ' + dmy(today), html: html };
  }

  function lichTuan(d, now, holidays) {
    var mon = ymdAdd(mondayOf(C.ymdOf(now)), 7), fri = ymdAdd(mon, 4), sun = ymdAdd(mon, 6);
    var parts = ['<p>Kính gửi Ban Triển khai dự án và các anh/chị thành viên các tiểu ban,</p>',
      '<p>Tổ Thư ký dự án SCP gửi lịch làm việc và lịch họp dự kiến tuần ' + dmy(mon) + ' – ' + dmy(fri) + ' để các anh/chị chủ động sắp xếp công việc.</p>'];
    for (var i = 0; i < 7; i++) {
      var day = ymdAdd(mon, i);
      var items = (d.lich || []).filter(function (l) { return l.ngay === day; }).sort(function (a, b) { return a.gio < b.gio ? -1 : 1; });
      if (i >= 5 && !items.length) continue;
      var nghi = (holidays || []).indexOf(day) >= 0 ? ' (ngày nghỉ)' : '';
      parts.push('<p style="' + H + '">' + dayLabel(day) + nghi + '</p>');
      parts.push(table(['Giờ', 'Nội dung', 'Loại', 'Tiểu ban', 'Địa điểm'], items.map(function (l) { return [l.gio, l.noiDung, l.loai, tbName(d, l.maTB), l.diaDiem]; })));
    }
    parts.push('<p style="margin-top:12px;color:#52606d">Lịch có thể thay đổi; Tổ Thư ký sẽ thông báo khi có điều chỉnh. Đề nghị các tiểu ban đăng ký lịch tuần tiếp theo trước 12:00 thứ Sáu qua Form "Đăng ký lịch tuần tới".</p>');
    return { to: recipients(d, false), cc: d.cfg.hopThuChung, subject: '[SCP] Lịch làm việc và lịch họp dự kiến tuần ' + dmy(mon) + ' – ' + dmy(fri), html: wrap(parts, d) };
  }

  function phanChung(d, now) {
    var mon = mondayOf(C.ymdOf(now));
    var xong = (d.dauViec || []).filter(function (v) { return v.trangThai === 'Hoàn thành' && v.xongLuc && C.ymdOf(new Date(v.xongLuc)) >= mon; })
      .map(function (v) { return [v.ma, v.ten, v.cauPhan, tbName(d, v.maTB)]; });
    return [
      '<p style="' + H + '">Tiến độ theo 3 cấu phần</p>', table(['Cấu phần', 'Số đầu việc', 'Hoàn thành', 'Tiến độ TB'], tongHopCauPhan(d)),
      '<p style="' + H + '">Theo tiểu ban</p>', table(['Tiểu ban', 'Số đầu việc', 'Hoàn thành', 'Quá hạn', 'Tiến độ TB', 'Chờ xác nhận'], tongHopTieuBan(d, now)),
      '<p style="' + H + '">Hoàn thành trong tuần (' + xong.length + ')</p>', table(['Mã', 'Đầu việc', 'Cấu phần', 'Tiểu ban'], xong),
    ];
  }

  function banTinTuan(d, now) {
    var mon = mondayOf(C.ymdOf(now)), fri = ymdAdd(mon, 4);
    var parts = ['<p>Kính gửi các anh/chị thành viên dự án SCP,</p><p>Tổ Thư ký gửi bản tin tuần ' + dmy(mon) + ' – ' + dmy(fri) + '.</p>'].concat(phanChung(d, now));
    var qh = quaHan(d, now).map(function (v) { return [tbName(d, v.maTB), v.ma, v.ten, C.formatShort(new Date(v.han)).slice(6)]; });
    parts.push('<p style="' + H + '">Đầu việc quá hạn (' + qh.length + ')</p>', table(['Tiểu ban', 'Mã', 'Đầu việc', 'Hạn'], qh));
    return { to: recipients(d, false), cc: d.cfg.hopThuChung, subject: '[SCP] Bản tin tuần ' + dmy(mon) + ' – ' + dmy(fri), html: wrap(parts, d) };
  }

  function baoCaoBTK(d, now) {
    var to = recipients(d, true);
    var mon = mondayOf(C.ymdOf(now)), fri = ymdAdd(mon, 4);
    var parts = ['<p>Kính gửi Ban Triển khai dự án SCP,</p><p>Tổ Thư ký báo cáo tình hình tuần ' + dmy(mon) + ' – ' + dmy(fri) + '.</p>'].concat(phanChung(d, now));
    var qh = quaHan(d, now).map(function (v) { return [tbName(d, v.maTB), v.ma, v.ten, C.formatShort(new Date(v.han)).slice(6), (Number(v.pct) || 0) + '%']; });
    parts.push('<p style="' + H + '">Đầu việc quá hạn (' + qh.length + ')</p>', table(['Tiểu ban', 'Mã', 'Đầu việc', 'Hạn', 'Tiến độ'], qh));
    var cho = choXN(d).map(function (x) { return [x.ma, x.tieuDe, tbName(d, x.maTB), x.han ? C.formatShort(new Date(x.han)) : 'Chưa gửi']; });
    parts.push('<p style="' + H + '">Yêu cầu xác nhận đang chờ (' + cho.length + ')</p>', table(['Mã XN', 'Nội dung', 'Tiểu ban', 'Hạn'], cho));
    var dm = d.diem || { rows: [] };
    parts.push('<p style="' + H + '">Đánh giá đóng góp thành viên – tuần ' + esc(dm.tuan || '') + '</p>');
    parts.push('<p style="margin:4px 0;color:#52606d">' + (dm.daDuyet ? 'Đã được Tiểu ban Thanh tra & KSRR duyệt.' : 'Chờ Tiểu ban Thanh tra & KSRR duyệt – số liệu tạm tính.') +
      ' Trọng số: tham gia họp 30 · đúng deadline 30 · đúng sản phẩm 30 · chủ động 10. "—" là chưa có dữ liệu trong kỳ. Thông tin chỉ dành cho Ban Triển khai.</p>');
    parts.push(table(['Thành viên', 'Tiểu ban', 'Tham gia họp', 'Đúng deadline', 'Đúng sản phẩm', 'Chủ động', 'Tổng', 'Nhận xét TT&KSRR'],
      (dm.rows || []).map(function (r) { return [r.hoTen, r.tieuBan, r.hop, r.deadline, r.sanpham, r.chudong, r.tong, r.nhanXet]; })));
    return { to: to, cc: d.cfg.hopThuChung, subject: '[SCP][Ban Triển khai] Báo cáo tuần ' + dmy(mon) + ' – ' + dmy(fri), html: wrap(parts, d) };
  }

  /**
   * Chia đầu việc chưa xong của một người: quá hạn (qua 17:00 ngày hạn) và đến hạn trong `soNgay` ngày tới.
   * viec: [{ wbs, ten, han: 'yyyy-MM-dd', pct }].
   */
  function phanLoaiViec(viec, now, soNgay) {
    var toi = ymdAdd(C.ymdOf(now), soNgay == null ? 7 : soNgay), qh = [], sd = [];
    (viec || []).forEach(function (v) {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(String(v.han || ''))) return;
      if (daBaoXong(v.ttCu || v.tt, v.pct)) return;
      if (now.getTime() > C.atLocal(v.han, '17:00').getTime()) qh.push(v);
      else if (v.han <= toi) sd.push(v);
    });
    var byHan = function (a, b) { return a.han < b.han ? -1 : a.han > b.han ? 1 : 0; };
    return { quaHan: qh.sort(byHan), sapDen: sd.sort(byHan) };
  }

  /**
   * Email tổng hợp "Việc cần làm" gửi mọi người phải nhập liệu: một bảng theo người (quá hạn, đến hạn 7 ngày,
   * chưa cập nhật tuần này, chờ xác nhận) + chi tiết. Tổ Thư ký xem bảng rồi gửi thêm email riêng khi cần.
   * d.nguoi: [{ ma, hoTen, email, tb, link (phiếu cá nhân), viec: [{ wbs, ten, han, pct, daCapNhat }], choXN: [{ ma, tieuDe, han: Date }] }]; d.formUrl: Form cập nhật tuần.
   */
  function viecCanLam(d, now) {
    var mon = mondayOf(C.ymdOf(now)), fri = ymdAdd(mon, 4);
    var nguoi = (d.nguoi || []).map(function (n) {
      var p = phanLoaiViec(n.viec, now, 7);
      return { n: n, qh: p.quaHan, sd: p.sapDen, chua: (n.viec || []).filter(function (v) { return !v.daCapNhat; }), xn: n.choXN || [] };
    });
    var coViec = nguoi.filter(function (x) { return x.n.viec.length || x.xn.length; }).sort(function (a, b) {
      return (b.qh.length - a.qh.length) || (b.sd.length - a.sd.length) || (b.chua.length - a.chua.length) || String(a.n.hoTen).localeCompare(String(b.n.hoTen), 'vi');
    });
    var tong = function (k) { return coViec.reduce(function (s, x) { return s + x[k].length; }, 0); };
    var hanDV = function (v) { return dmy(v.han); };
    var chiTiet = function (k) {
      var rows = [];
      coViec.forEach(function (x) { x[k].forEach(function (v) { rows.push([x.n.hoTen, x.n.tb, v.wbs, v.ten, hanDV(v), (Number(v.pct) || 0) + '%']); }); });
      return table(['Thành viên', 'Tiểu ban', 'Mã', 'Đầu việc', 'Hạn', 'Tiến độ'], rows);
    };
    var xnRows = [];
    coViec.forEach(function (x) { x.xn.forEach(function (c) { xnRows.push([x.n.hoTen, c.ma, c.tieuDe, c.han ? C.formatShort(new Date(c.han)) : '']); }); });
    var parts = [
      '<p>Kính gửi các anh/chị thành viên dự án SCP,</p>',
      '<p>Tổ Thư ký tổng hợp việc cần làm tuần ' + dmy(mon) + ' – ' + dmy(fri) + '. Đề nghị các anh/chị cập nhật tiến độ đầu việc được giao trước <b>' + esc(d.hanTxt || '') +
        '</b>, ưu tiên các đầu việc quá hạn, sắp đến hạn.</p>',
      '<p style="margin:6px 0"><b>Cách cập nhật</b> (chọn một):</p><ul style="margin:4px 0 8px 18px;padding:0">' +
        '<li><b>Phiếu Excel:</b> bấm <b>Phiếu Excel</b> ở dòng của anh/chị trong bảng dưới → <b>Tải phiếu Excel</b> → điền các cột nền trắng → lưu → <b>Nộp phiếu</b> tại chính trang đó.</li>' +
        (d.formUrl ? '<li><b>Nhập trực tiếp:</b> <a href="' + esc(d.formUrl) + '">Form cập nhật tuần</a> (chọn tên, chọn đầu việc, điền tiến độ).</li>' : '') + '</ul>',
      '<p style="' + H + '">1. Tổng hợp theo thành viên (' + coViec.length + ' người)</p>',
      table(['Thành viên', 'Tiểu ban', 'Đầu việc đang phụ trách', 'Quá hạn', 'Đến hạn trong 7 ngày', 'Chưa cập nhật tuần này', 'Chờ xác nhận', 'Cập nhật'],
        coViec.map(function (x) {
          var cn = [];
          if (x.n.link) cn.push('<a href="' + esc(x.n.link) + '">Phiếu Excel</a>');
          if (d.formUrl) cn.push('<a href="' + esc(d.formUrl) + '">Form</a>');
          return [x.n.hoTen, x.n.tb, x.n.viec.length, x.qh.length, x.sd.length, x.chua.length, x.xn.length, cn.length ? { html: cn.join(' · ') } : ''];
        })),
      '<p style="' + H + '">2. Đầu việc quá hạn (' + tong('qh') + ')</p>', chiTiet('qh'),
      '<p style="' + H + '">3. Đầu việc đến hạn trong 7 ngày tới (' + tong('sd') + ')</p>', chiTiet('sd'),
      '<p style="' + H + '">4. Yêu cầu xác nhận đang chờ (' + xnRows.length + ')</p>', table(['Người xác nhận', 'Mã XN', 'Nội dung', 'Hạn'], xnRows),
    ];
    var to = (d.nguoi || []).filter(function (n) { return n.email; }).map(function (n) { return n.email; });
    if (!to.length) throw new Error('Chưa có thành viên nào phải nhập liệu có email');
    var uniq = to.filter(function (e, i) { return to.indexOf(e) === i; });
    return { to: uniq.join('; '), cc: d.cfg.hopThuChung, subject: '[SCP] Việc cần làm tuần ' + dmy(mon) + ' – ' + dmy(fri) + ' (hạn cập nhật ' + (d.hanTxt || '') + ')', html: wrap(parts, d) };
  }

  return { tinNhanh: tinNhanh, lichTuan: lichTuan, banTinTuan: banTinTuan, baoCaoBTK: baoCaoBTK, viecCanLam: viecCanLam, phanLoaiViec: phanLoaiViec, mondayOf: mondayOf, ymdAdd: ymdAdd, dmy: dmy };
})();
if (typeof module !== 'undefined') module.exports = Reports;
