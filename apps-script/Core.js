/**
 * SCP War Room — lõi logic thuần (không gọi dịch vụ Google), dùng chung cho Apps Script và test Node.
 * Mọi ngày giờ nghiệp vụ tính theo giờ Việt Nam (UTC+7).
 */
var Core = (function () {
  var TZ_MS = 7 * 3600 * 1000;
  var THU = ['Chủ nhật', 'thứ Hai', 'thứ Ba', 'thứ Tư', 'thứ Năm', 'thứ Sáu', 'thứ Bảy'];
  var ST = {
    CHUA_GUI: 'Chưa gửi', CHO: 'Chờ xác nhận', DONG_Y: 'Đồng ý', MAC_NHIEN: 'Đồng ý (mặc nhiên)',
    KHONG: 'Không đồng ý', CHUYEN: 'Quá hạn – chuyển Ban GĐ dự án', HUY: 'Đã hủy',
  };
  var KENH_SLA = 'Hệ thống – quá hạn SLA';

  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function vn(d) { return new Date(d.getTime() + TZ_MS); } // đọc bằng getUTC* = giờ VN
  function ymdOf(d) { var v = vn(d); return v.getUTCFullYear() + '-' + pad(v.getUTCMonth() + 1) + '-' + pad(v.getUTCDate()); }
  function parseYmd(s) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s));
    if (!m) throw new Error('Sai định dạng ngày (cần YYYY-MM-DD): ' + s);
    return Date.UTC(+m[1], +m[2] - 1, +m[3]);
  }
  function ymdFromUtcMs(ms) { var d = new Date(ms); return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate()); }
  function isWorkingDay(ymd, holidays) {
    var dow = new Date(parseYmd(ymd)).getUTCDay();
    return dow !== 0 && dow !== 6 && (holidays || []).indexOf(ymd) < 0;
  }
  function stepWorkingDays(ymd, n, holidays, dir) {
    if (typeof n !== 'number' || !isFinite(n) || n < 1 || Math.floor(n) !== n) throw new Error('Số ngày SLA không hợp lệ: ' + n);
    var ms = parseYmd(ymd), left = n;
    while (left > 0) {
      ms += dir * 86400000;
      if (isWorkingDay(ymdFromUtcMs(ms), holidays)) left--;
    }
    return ymdFromUtcMs(ms);
  }
  function addWorkingDays(ymd, n, holidays) { return stepWorkingDays(ymd, n, holidays, 1); }
  function subWorkingDays(ymd, n, holidays) { return stepWorkingDays(ymd, n, holidays, -1); }
  function atLocal(ymd, hhmm) {
    var m = /^(\d{1,2}):(\d{2})$/.exec(String(hhmm || '17:00'));
    if (!m) throw new Error('Sai giờ hết hạn: ' + hhmm);
    return new Date(parseYmd(ymd) + (+m[1]) * 3600000 + (+m[2]) * 60000 - TZ_MS);
  }
  function computeDeadline(sentAt, slaDays, holidays, cutoff) {
    return atLocal(addWorkingDays(ymdOf(sentAt), slaDays, holidays), cutoff || '17:00');
  }
  function formatVN(d) {
    if (!d) return '';
    var v = vn(d);
    return pad(v.getUTCHours()) + ':' + pad(v.getUTCMinutes()) + ' ' + THU[v.getUTCDay()] + ' ' +
      pad(v.getUTCDate()) + '/' + pad(v.getUTCMonth() + 1) + '/' + v.getUTCFullYear();
  }
  function formatShort(d) {
    if (!d) return '';
    var v = vn(d);
    return pad(v.getUTCHours()) + ':' + pad(v.getUTCMinutes()) + ' ' + pad(v.getUTCDate()) + '/' + pad(v.getUTCMonth() + 1) + '/' + v.getUTCFullYear();
  }

  /** Trả về danh sách cập nhật cho các dòng đã quá hạn mà vẫn đang chờ. */
  function sweep(rows, now, types) {
    var out = [];
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      if (r.trangThai !== ST.CHO || !r.han) continue;
      if (now.getTime() <= new Date(r.han).getTime()) continue;
      var t = types[r.loai];
      var auto = !!(t && t.auto);
      out.push({ index: i, trangThai: auto ? ST.MAC_NHIEN : ST.CHUYEN, kenh: KENH_SLA, ketQuaLuc: new Date(r.han) });
    }
    return out;
  }

  function reminderDue(row, now, holidays, nhacTruoc) {
    if (row.trangThai !== ST.CHO || row.daNhac || !row.han) return false;
    var han = new Date(row.han);
    if (now.getTime() > han.getTime()) return false;
    var from = subWorkingDays(ymdOf(han), nhacTruoc || 1, holidays);
    return ymdOf(now) >= from;
  }

  function esc(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function nl2br(s) { return esc(s).replace(/\r?\n/g, '<br>'); }

  /**
   * Soạn email đề nghị xác nhận (hoặc email nhắc).
   * p = {xn, nguoi, han, link, qrSrc, cfg:{hopThuChung, autoAllowed}, nhac}
   */
  function buildEmail(p) {
    var xn = p.xn, ng = p.nguoi, cfg = p.cfg || {};
    if (!ng || !ng.email) throw new Error('Thiếu email người cần xác nhận');
    var auto = cfg.autoAllowed !== false;
    var hanTxt = formatVN(p.han), hanShort = formatShort(p.han);
    var subject = (p.nhac ? '[NHẮC] ' : '') + '[SCP][' + xn.ma + '] Đề nghị xác nhận: ' + xn.tieuDe + ' – hạn ' + hanShort;
    var soNgay = xn.slaNgay ? ' (' + xn.slaNgay + ' ngày làm việc kể từ khi nhận email)' : '';
    var canhBao = auto
      ? 'Mã QR và đường link sẽ hết hiệu lực lúc ' + hanTxt + '. Nếu đến thời điểm này anh/chị không xác nhận và không có ý kiến khác, hệ thống sẽ tự động ghi nhận anh/chị ĐỒNG Ý với nội dung trên. Nếu chưa đồng ý hoặc cần thêm thời gian, vui lòng bấm "Không đồng ý / Góp ý" trước hạn.'
      : 'Mã QR và đường link sẽ hết hiệu lực lúc ' + hanTxt + '. Nội dung này không áp dụng mặc nhiên đồng ý: nếu quá hạn chưa có phản hồi, Tổ Thư ký sẽ chuyển Ban Giám đốc dự án xem xét quyết định.';
    var F = 'font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.55;color:#1f2933';
    var H = 'margin:18px 0 6px;font-size:14px;font-weight:600;color:#7a5a00;letter-spacing:.2px';
    var html = [];
    html.push('<div style="' + F + '">');
    if (p.nhac) html.push('<p style="margin:0 0 12px;padding:8px 12px;background:#fff4d6;border-left:3px solid #c98a00">Email nhắc: yêu cầu xác nhận dưới đây sắp đến hạn.</p>');
    html.push('<p>Kính gửi anh/chị ' + esc(ng.hoTen) + (ng.chucDanh ? ' – ' + esc(ng.chucDanh) : '') + ',</p>');
    html.push('<p>Tổ Thư ký dự án SCP đề nghị anh/chị xác nhận nội dung dưới đây.</p>');
    html.push('<p style="' + H + '">THÔNG TIN CẦN XÁC NHẬN</p>');
    html.push('<table style="border-collapse:collapse;' + F + '">');
    var rows = [
      ['Mã xác nhận', esc(xn.ma)], ['Loại', esc(xn.tenLoai || xn.loai)], ['Tiêu đề', esc(xn.tieuDe)],
      ['Nội dung', nl2br(xn.noiDung)], ['Phiên bản', 'v' + esc(xn.phienBan) + (xn.taoLuc ? ' – ' + formatShort(xn.taoLuc) : '')],
      ['Hạn xác nhận', esc(hanTxt) + esc(soNgay)],
    ];
    for (var i = 0; i < rows.length; i++)
      html.push('<tr><td style="padding:4px 14px 4px 0;vertical-align:top;color:#52606d;white-space:nowrap">' + rows[i][0] + '</td><td style="padding:4px 0">' + rows[i][1] + '</td></tr>');
    html.push('</table>');
    html.push('<p style="' + H + '">CÁCH XÁC NHẬN (khoảng 1 phút, không cần đăng nhập)</p>');
    html.push('<p style="margin:4px 0">Cách 1 – Trên điện thoại: mở Camera, quét mã QR bên dưới, chạm vào đường link hiện ra.</p>');
    html.push('<p style="margin:4px 0">Cách 2 – Trên máy tính: bấm vào đường link: <a href="' + esc(p.link) + '">' + esc(p.link) + '</a></p>');
    html.push('<p style="margin:4px 0 4px 18px">Khi trang xác nhận mở ra: (1) đọc lại nội dung và kiểm tra đúng mã ' + esc(xn.ma) + '; (2) bấm "Xác nhận", hoặc bấm "Không đồng ý / Góp ý" và ghi rõ lý do; (3) màn hình báo "Đã ghi nhận" là hoàn tất.</p>');
    html.push('<p style="margin:4px 0">Cách 3 – Nếu không mở được link: trả lời email này với dòng "XÁC NHẬN ' + esc(xn.ma) + '" hoặc "KHÔNG ĐỒNG Ý ' + esc(xn.ma) + ' – lý do".</p>');
    html.push('<p style="margin:14px 0"><img src="' + esc(p.qrSrc) + '" alt="Mã QR xác nhận ' + esc(xn.ma) + '" width="180" height="180" style="display:block;border:1px solid #e4e7eb"></p>');
    html.push('<p style="margin:12px 0;padding:10px 12px;background:#fdecea;border-left:3px solid #b42318">Lưu ý quan trọng: ' + esc(canhBao) + '</p>');
    html.push('<p style="' + H + '">LƯU Ý</p>');
    html.push('<ul style="margin:4px 0;padding-left:20px">');
    html.push('<li>Link và mã QR dành riêng cho anh/chị, vui lòng không chuyển tiếp email này.</li>');
    html.push('<li>Nếu nội dung được chỉnh sửa, link này sẽ hết hiệu lực và Tổ Thư ký sẽ gửi email mới.</li>');
    html.push('<li>Kết quả xác nhận được tổng hợp trong Tin nhanh hằng ngày của dự án. Nếu thấy mình ở mục đã xác nhận mà anh/chị chưa thao tác, vui lòng báo ngay Tổ Thư ký.</li>');
    html.push('<li>Theo cơ chế làm việc của dự án, đầu việc chưa có xác nhận sẽ chưa được Ban CNTT triển khai.</li>');
    html.push('</ul>');
    html.push('<p style="margin-top:18px">Trân trọng,<br>Tổ Thư ký dự án SCP</p>');
    html.push('</div>');

    var text = [
      'Kính gửi anh/chị ' + ng.hoTen + (ng.chucDanh ? ' – ' + ng.chucDanh : '') + ',', '',
      'Tổ Thư ký dự án SCP đề nghị anh/chị xác nhận nội dung dưới đây.', '',
      'Mã xác nhận: ' + xn.ma, 'Tiêu đề: ' + xn.tieuDe, 'Nội dung: ' + xn.noiDung, 'Hạn xác nhận: ' + hanTxt, '',
      'Xác nhận tại: ' + p.link, 'Hoặc trả lời email: XÁC NHẬN ' + xn.ma + ' / KHÔNG ĐỒNG Ý ' + xn.ma + ' – lý do', '',
      'Lưu ý quan trọng: ' + canhBao, '', 'Trân trọng,', 'Tổ Thư ký dự án SCP',
    ].join('\n');
    return { to: ng.email, cc: cfg.hopThuChung || '', subject: subject, html: html.join(''), text: text };
  }

  var DIEM_DANH = { 'Có mặt': 1, 'Đến muộn': 0.7, 'Vắng có phép': 0.5, 'Vắng không phép': 0 };
  function r1(x) { return Math.round(x * 10) / 10; }
  /**
   * inp = {diemDanh:[tình trạng], hanMuc:[{hanLuc, xongLuc}], nghiemThu:['Đạt lần đầu'|'Làm lại'], chuDong:number}
   * hanMuc gồm đầu việc + yêu cầu xác nhận đến hạn trong kỳ; xongLuc null = chưa xong = trễ.
   */
  function scoreMember(inp, w) {
    var s = { hop: null, deadline: null, sanpham: null, chudong: null, tong: 0 };
    var dd = (inp.diemDanh || []).filter(function (x) { return x in DIEM_DANH; });
    if (dd.length) s.hop = r1(100 * dd.reduce(function (a, x) { return a + DIEM_DANH[x]; }, 0) / dd.length);
    var hm = inp.hanMuc || [];
    if (hm.length) s.deadline = r1(100 * hm.filter(function (x) { return x.xongLuc != null && +new Date(x.xongLuc) <= +new Date(x.hanLuc); }).length / hm.length);
    var nt = (inp.nghiemThu || []).filter(function (x) { return x === 'Đạt lần đầu' || x === 'Làm lại'; });
    if (nt.length) s.sanpham = r1(100 * nt.filter(function (x) { return x === 'Đạt lần đầu'; }).length / nt.length);
    s.chudong = Math.min(100, (inp.chuDong || 0) * 25);
    var sum = 0, ws = 0;
    ['hop', 'deadline', 'sanpham', 'chudong'].forEach(function (k) { if (s[k] != null) { sum += s[k] * w[k]; ws += w[k]; } });
    s.tong = ws ? r1(sum / ws) : 0;
    return s;
  }

  function xnTinhTrang(list) {
    var act = list.filter(function (x) { return x.trangThai !== ST.HUY; });
    if (!act.length) return null;
    var cho = act.filter(function (x) { return x.trangThai === ST.CHO || x.trangThai === ST.CHUA_GUI; }).length;
    if (act.some(function (x) { return x.trangThai === ST.KHONG; })) return 'Có ý kiến không đồng ý';
    if (act.some(function (x) { return x.trangThai === ST.CHUYEN; })) return 'Chuyển Ban GĐ dự án';
    if (cho) return 'Chờ ' + cho + '/' + act.length;
    if (act.some(function (x) { return x.trangThai === ST.MAC_NHIEN; })) return 'Đủ (có mặc nhiên)';
    return 'Đã xác nhận đủ';
  }

  var CANONICAL_CAU_PHAN = ['Quy trình', 'Dữ liệu', 'Số hóa'];
  var BAO_CAO_CHUA = 'Chưa nhận được thông tin';
  /** Hoàn thành ⇒ 100% và 100% ⇒ Hoàn thành; "Chờ nghiệm thu" cũ đọc là Hoàn thành (nghiệm thu theo dõi riêng). */
  function pairStatusPct(trangThai, pct) {
    var st = String(trangThai || '').trim() || 'Chưa bắt đầu';
    var p = Number(pct);
    if (!isFinite(p)) p = 0;
    p = Math.max(0, Math.min(100, Math.round(p)));
    if (/^Chờ nghiệm thu/.test(st) || /^Hoàn thành/.test(st)) st = 'Hoàn thành';
    if (st === 'Hoàn thành') p = 100;
    else if (p >= 100) st = 'Hoàn thành';
    return { trangThai: st, pct: p };
  }

  function normalizeCauPhanToken(raw) {
    var s = String(raw == null ? '' : raw).trim().toLowerCase();
    if (!s) return '';
    if (s === 'quy trình' || s === 'quy trinh') return 'Quy trình';
    if (s === 'dữ liệu' || s === 'du lieu') return 'Dữ liệu';
    if (s === 'số hóa' || s === 'so hoa') return 'Số hóa';
    if (s === 'chung') return 'Chung';
    return '';
  }

  function inferTaskCauPhan(task, tbMap) {
    var t = task || {};
    var norm = normalizeCauPhanToken(t.cauPhan);
    if (String(t.type || '').toLowerCase() === 'phase') {
      return norm || 'Chung';
    }
    if (norm && norm !== 'Chung') return norm;
    var maTB = String(t.maTB || '').trim();
    if (maTB && tbMap && tbMap[maTB]) {
      var tbCp = normalizeCauPhanToken(tbMap[maTB]);
      if (tbCp && tbCp !== 'Chung') return tbCp;
    }
    var comp = String(t.compartment || '').trim().toLowerCase();
    var text = (comp + ' ' + String(t.name || '') + ' ' + String(t.deliverable || '') + ' ' + String(t.pic || '')).toLowerCase();
    if (comp === 'dữ liệu' || /data platform|master data|4 thư viện|lọc,\s*nạp|nhập liệu|form upload 4 thư viện|tra cứu thư viện/.test(text)) {
      return 'Dữ liệu';
    }
    if (/^quy trình\b/.test(comp) || /tiểu ban g1|tiểu ban g2|tiểu ban g4|ban thư ký|chốt kế hoạch mvps|chốt phạm vi|nghiệm thu gói đặc tả|thiết kế chi tiết (?:quy hoạch|giá)/.test(text)) {
      return 'Quy trình';
    }
    if (/công nghệ|số hóa|hạ tầng|kiểm thử|cổng thông tin|tích hợp|ecm|\bai\b|bpm|dashboard|anbm|dev,\s*test|demo số hóa/.test(text)) {
      return 'Số hóa';
    }
    if (/dữ liệu/.test(text)) return 'Dữ liệu';
    if (/quy trình|thư ký/.test(text)) return 'Quy trình';
    return 'Số hóa';
  }

  function rollupHierarchyProgress(items) {
    var list = items || [];
    var byWbs = {}, childrenByParent = {};
    list.forEach(function (it) { if (it && it.wbs) byWbs[it.wbs] = it; });
    list.forEach(function (it) {
      if (!it || !it.wbs) return;
      if (it.type !== 'phase' && it.parent && byWbs[it.parent] && it.parent !== it.wbs) {
        if (!childrenByParent[it.parent]) childrenByParent[it.parent] = [];
        childrenByParent[it.parent].push(it);
      }
    });
    function calcDepth(it) {
      if (it.type === 'phase') return 0;
      var d = 0, cur = it, seen = {};
      seen[it.wbs] = true;
      while (cur && cur.parent && byWbs[cur.parent] && !seen[cur.parent]) {
        seen[cur.parent] = true;
        d += 1;
        cur = byWbs[cur.parent];
      }
      return d;
    }
    list.forEach(function (it) {
      var kids = childrenByParent[it.wbs] || [];
      it._depth = calcDepth(it);
      it._hasChildren = kids.length > 0;
      if (it.type !== 'phase' && !it._hasChildren) {
        var paired = pairStatusPct(it.trangThai, it.pct);
        it.effPct = paired.pct;
        it.effTrangThai = paired.trangThai;
      }
    });
    var containers = list.filter(function (it) { return it.type === 'phase' || it._hasChildren; })
      .sort(function (a, b) { return b._depth - a._depth; });
    function collectLeafTasks(wbs, seen) {
      var kids = childrenByParent[wbs] || [], out = [];
      kids.forEach(function (c) {
        if (seen[c.wbs]) return;
        seen[c.wbs] = true;
        if (c._hasChildren) out = out.concat(collectLeafTasks(c.wbs, seen));
        else out.push(c);
      });
      return out;
    }
    containers.forEach(function (it) {
      var basis = it.type === 'phase' ? collectLeafTasks(it.wbs, {}) : (childrenByParent[it.wbs] || []);
      if (!basis.length) {
        var pairedC = pairStatusPct(it.trangThai, it.pct);
        it.effPct = pairedC.pct;
        it.effTrangThai = pairedC.trangThai;
        return;
      }
      var avg = Math.round(basis.reduce(function (a, c) { return a + (Number(c.effPct) || 0); }, 0) / basis.length);
      it.effPct = avg;
      if (basis.every(function (c) { return c.effTrangThai === 'Hoàn thành'; })) it.effTrangThai = 'Hoàn thành';
      else if (basis.every(function (c) { return c.effTrangThai === 'Tạm dừng'; })) it.effTrangThai = 'Tạm dừng';
      else if (avg > 0 || basis.some(function (c) { return c.effTrangThai === 'Đang làm' || c.effTrangThai === 'Hoàn thành'; })) it.effTrangThai = 'Đang làm';
      else it.effTrangThai = 'Chưa bắt đầu';
    });
    return list;
  }

  /** Dữ liệu cho dashboard công khai: chỉ theo tiểu ban / đầu việc, không token, email, tên người. */
  function publicSnapshot(d, now) {
    var today = ymdOf(now);
    var lim = ymdFromUtcMs(parseYmd(today) + 14 * 86400000);
    var tbName = {};
    (d.tieuBan || []).forEach(function (t) { tbName[t.ma] = t.ten; });
    var rawDv = d.dauViec || [];
    var hasChild = {};
    rawDv.forEach(function (v) { if (v.parent) hasChild[String(v.parent)] = true; });
    var dauViec = rawDv.map(function (v) {
      var isSum = Boolean(v.isSummary || hasChild[String(v.ma)]);
      var xong = v.trangThai === 'Hoàn thành';
      // Đã báo hoàn thành (chờ nghiệm thu) hoặc đạt 100% thì không tính quá hạn.
      var qh = !xong && v.trangThai !== 'Chờ nghiệm thu' && !(Number(v.pct) >= 100) && v.han && now.getTime() > new Date(v.han).getTime();
      return { ma: v.ma, ten: v.ten, cauPhan: v.cauPhan, maTB: v.maTB, tieuBan: tbName[v.maTB] || v.maTB,
        han: v.han ? formatShort(v.han).slice(6) : '', trangThai: v.trangThai, pct: Number(v.pct) || (xong ? 100 : 0),
        quaHan: qh ? 'Có' : 'Không', maXN: v.maXN || '', isSummary: isSum };
    });
    var leafDv = dauViec.filter(function (v) { return !v.isSummary; });
    var tongTienDo = leafDv.length ? Math.round(leafDv.reduce(function (a, v) { return a + (Number(v.pct) || 0); }, 0) / leafDv.length) : 0;
    var groups = {}, order = [];
    (d.xacNhan || []).forEach(function (x) { if (!groups[x.ma]) { groups[x.ma] = []; order.push(x.ma); } groups[x.ma].push(x); });
    var xacNhan = [];
    order.forEach(function (ma) {
      var g = groups[ma], tt = xnTinhTrang(g);
      if (!tt) return;
      var act = g.filter(function (x) { return x.trangThai !== ST.HUY; });
      var han = act.map(function (x) { return x.han; }).filter(Boolean).sort(function (a, b) { return +new Date(a) - +new Date(b); })[0];
      var tbDT = g[0].maTBDT || g[0].maTB;
      xacNhan.push({ ma: ma, loai: g[0].loai, tieuDe: g[0].tieuDe, maTB: tbDT, tieuBan: tbName[tbDT] || tbDT || '',
        han: han ? formatShort(new Date(han)) : '', tinhTrang: tt });
    });
    var lich = (d.lich || []).filter(function (l) { return l.ngay >= today && l.ngay <= lim; })
      .sort(function (a, b) { return (a.ngay + a.gio) < (b.ngay + b.gio) ? -1 : 1; })
      .map(function (l) { return { ngay: l.ngay, gio: l.gio, noiDung: l.noiDung, maTB: l.maTB, tieuBan: tbName[l.maTB] || l.maTB, loai: l.loai, diaDiem: l.diaDiem || '' }; });
    var tieuBan = (d.tieuBan || []).map(function (t) {
      var dv = leafDv.filter(function (v) { return v.maTB === t.ma; });
      var dd = (d.diemDanhTB || []).filter(function (x) { return x.maTB === t.ma && x.tinhTrang in DIEM_DANH; });
      return { ma: t.ma, ten: t.ten, cauPhan: t.cauPhan || '', soDV: dv.length,
        hoanThanh: dv.filter(function (v) { return v.trangThai === 'Hoàn thành'; }).length,
        quaHan: dv.filter(function (v) { return v.quaHan === 'Có'; }).length,
        pctTB: dv.length ? r1(dv.reduce(function (a, v) { return a + v.pct; }, 0) / dv.length) : 0,
        xnCho: (d.xacNhan || []).filter(function (x) { return x.maTB === t.ma && (x.trangThai === ST.CHO || x.trangThai === ST.CHUA_GUI); }).length,
        tyLeDuHop: dd.length ? r1(100 * dd.reduce(function (a, x) { return a + DIEM_DANH[x.tinhTrang]; }, 0) / dd.length) : '' };
    });
    return { tongQuan: { capNhatLuc: formatVN(now), tongTienDo: tongTienDo }, dauViec: dauViec, xacNhan: xacNhan, lich: lich, tieuBan: tieuBan };
  }

  function nextXnCode(codes, year) {
    var max = 0, re = new RegExp('^XN-' + year + '-(\\d{3,})$');
    (codes || []).forEach(function (c) { var m = re.exec(String(c)); if (m && +m[1] > max) max = +m[1]; });
    var n = String(max + 1); while (n.length < 3) n = '0' + n;
    return 'XN-' + year + '-' + n;
  }

  function newToken(randByte) {
    if (typeof randByte !== 'function') throw new Error('Cần nguồn ngẫu nhiên để sinh token');
    var s = '';
    for (var i = 0; i < 16; i++) { var b = randByte() & 255; s += (b < 16 ? '0' : '') + b.toString(16); }
    return s;
  }

  return { ST: ST, KENH_SLA: KENH_SLA, CANONICAL_CAU_PHAN: CANONICAL_CAU_PHAN, BAO_CAO_CHUA: BAO_CAO_CHUA, pairStatusPct: pairStatusPct, ymdOf: ymdOf, isWorkingDay: isWorkingDay, addWorkingDays: addWorkingDays,
    subWorkingDays: subWorkingDays, atLocal: atLocal, computeDeadline: computeDeadline, formatVN: formatVN, formatShort: formatShort,
    sweep: sweep, reminderDue: reminderDue, buildEmail: buildEmail, scoreMember: scoreMember, publicSnapshot: publicSnapshot,
    nextXnCode: nextXnCode, newToken: newToken, esc: esc, xnTinhTrang: xnTinhTrang,
    normalizeCauPhanToken: normalizeCauPhanToken, inferTaskCauPhan: inferTaskCauPhan, rollupHierarchyProgress: rollupHierarchyProgress };
})();
if (typeof module !== 'undefined') module.exports = Core;
