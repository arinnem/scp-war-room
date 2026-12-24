/**
 * SCP War Room — Google Apps Script (gắn vào Google Sheet "SCP War Room").
 * Bộ dữ liệu chủ duy nhất: 5 tab Gantt (Gantt_Database, Weekly_Meetings, Prioritized_Blocks_Ref,
 * Config_Metadata, Summary_Dashboard) mở rộng cột vận hành War Room + các tab quản trị xác nhận/điểm danh.
 * Xem docs/HUONG-DAN-CAI-DAT.md.
 */

var SH = {
  GANTT_DB: {
    name: 'Gantt_Database',
    head: [
      'Period', 'WBS', 'Parent', 'Row_Type', 'Task_Name', 'PIC', 'Support_Units',
      'Deliverable', 'Focus_Blocks', 'Compartment', 'Layers_Scope',
      'Start_Day', 'End_Day', 'Duration_Days', 'Start_Date', 'End_Date',
      'Mode', 'Priority', 'Deps', 'Milestone_Label', 'Show_Gate_Line',
      'Alignment_Notes', 'Validation_Warning',
      'CauPhan', 'MaTB', 'PhuTrach_MaTV', 'TrangThai', 'Pct_HoanThanh',
      'Link_SanPham', 'Ngay_HoanThanh', 'NghiemThu', 'MaXN',
      // Cột cập nhật tuần (thêm ở CUỐI để không lệch vị trí các cột/công thức cũ)
      'Loai_PhuTrach', 'HoTro_MaTV', 'BuocTiepTheo', 'NgayDuKienXong', 'MucRuiRo', 'CapNhatLuc',
      // Tình trạng nhận báo cáo tuần (thêm ở CUỐI): 'Đã nhận' | 'Chưa nhận được thông tin' | trống = chưa theo dõi
      'BaoCao_Tuan',
    ],
  },
  WEEKLY_MEETINGS: {
    name: 'Weekly_Meetings',
    head: [
      'Time_Label', 'WBS_Link', 'Session_Title', 'PIC', 'Support_Units',
      'Deliverable_Goal', 'Accent',
      'MaHop', 'MaTB', 'Ngay', 'Gio_BatDau', 'Gio_KetThuc',
      'Loai', 'DiaDiem', 'ThanhPhan_MaTV', 'TrangThai_Hop', 'MaXN_KetLuan',
    ],
  },
  BLOCKS_REF: {
    name: 'Prioritized_Blocks_Ref',
    head: ['Rank', 'Block', 'Group_Tone', 'Owner', 'Wave', 'Steps', 'Layers'],
  },
  CONFIG_META: {
    name: 'Config_Metadata',
    head: ['Key', 'Value', 'Description', '', 'Holiday_Date', 'Holiday_Name', 'Notes'],
  },
  SUMMARY_DASH: {
    name: 'Summary_Dashboard',
    head: ['TỔNG HỢP TIẾN ĐỘ & CẢNH BÁO ĐỒNG BỘ DỰ ÁN SCP'],
  },
  CAU_HINH: { name: 'CauHinh', head: ['Khóa', 'Giá trị', 'Ghi chú'] },
  LOAI_XN: { name: 'LoaiXN', head: ['Mã loại', 'Tên loại', 'SLA (ngày làm việc)', 'Cho phép mặc nhiên đồng ý'] },
  TIEU_BAN: { name: 'DM_TieuBan', head: ['Mã TB', 'Tên tiểu ban', 'Cấu phần chính', 'Ghi chú', 'Đầu mối cập nhật (Mã TV)', 'Tên khác (PIC)', 'Mã cập nhật tiểu ban'] },
  THANH_VIEN: { name: 'DM_ThanhVien', head: ['Mã TV', 'Họ tên', 'Email', 'Mã TB', 'Vai trò', 'Chức danh trong email', 'Ban Triển khai', 'Đang hoạt động', 'Mã phiếu cập nhật'] },
  DIEM_DANH: { name: 'DiemDanh', head: ['Mã họp', 'Mã TV', 'Tình trạng'] },
  KET_LUAN: { name: 'KetLuan', head: ['Mã họp', 'STT', 'Nội dung kết luận', 'Mã TB thực hiện', 'Phụ trách (Mã TV)', 'Hạn', 'Mã ĐV phát sinh'] },
  XAC_NHAN: { name: 'XacNhan', head: ['Mã XN', 'Loại', 'Đối tượng', 'Tiêu đề', 'Nội dung', 'Phiên bản', 'Mã TV xác nhận', 'Email', 'Token', 'Tạo lúc', 'Hạn', 'Gửi lúc', 'Kênh gửi', 'Đã nhắc', 'Trạng thái', 'Kết quả lúc', 'Kênh', 'Ý kiến', 'Ý kiến sau hạn'] },
  // Hộp thư chờ tạo nháp Outlook (menu tải bản nháp .eml đọc tab này). Có email + link cá nhân: KHÔNG xuất ra Public.
  HOP_THU: { name: 'HopThuOutlook', head: ['Ma', 'Loai', 'To', 'Cc', 'Subject', 'BodyHtml', 'TrangThai', 'TaoLuc', 'NhapLuc', 'GhiChu'] },
  CAP_NHAT: { name: 'CapNhatNgay', head: ['Thời điểm', 'Mã TV', 'Mã ĐV', 'Trạng thái', '% hoàn thành', 'Link sản phẩm', 'Việc đã làm', 'Vướng mắc', 'Đóng góp thêm', 'Bước tiếp theo', 'Ngày dự kiến xong', 'Mức rủi ro'] },
};
// Hoàn thành ⇔ 100%: không còn trạng thái "Chờ nghiệm thu" — nghiệm thu theo dõi riêng ở cột NghiemThu / phiếu NTSP.
var TRANG_THAI_DV = ['Chưa bắt đầu', 'Đang làm', 'Hoàn thành', 'Tạm dừng'];
// Báo cáo tuần của đầu việc: tách khỏi % hoàn thành để không làm sai phép tính tiến độ
var BAO_CAO_TUAN = ['Đã nhận', 'Chưa nhận được thông tin'];
var LOAI_PHU_TRACH = ['Cá nhân', 'Tiểu ban', 'Chính + hỗ trợ'];
var MUC_RUI_RO = ['Xanh', 'Vàng', 'Đỏ'];
var GIO_HAN_CAP_NHAT_TUAN = '14:00'; // hạn cập nhật tuần: 14:00 thứ Sáu (sửa ở CauHinh.GIO_HAN_CAP_NHAT_TUAN)
/** Giờ hạn cập nhật tuần (HH:mm). Google Sheets tự đổi "14:00" thành ô giờ (Date 30/12/1899) nên phải đọc qua hmCell_. */
function gioHanTuan_(cfg) { var g = hmCell_((cfg || cfg_())['GIO_HAN_CAP_NHAT_TUAN']); return /^\d{1,2}:\d{2}$/.test(g) ? g : GIO_HAN_CAP_NHAT_TUAN; }
var TINH_TRANG_HOP = ['Có mặt', 'Đến muộn', 'Vắng có phép', 'Vắng không phép'];
var FORM_TAB = { CAP_NHAT: 'F_CapNhat', LICH: 'F_LichTuan', KET_LUAN: 'F_KetLuan' };
var TZ = 'Asia/Ho_Chi_Minh';
var VN_DOW_SHORT = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];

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
    for (var j = 0; j < def.head.length; j++) {
      if (def.head[j]) o[def.head[j]] = vals[i][j];
    }
    out.push(o);
  }
  return out;
}
function append_(def, objs) {
  if (!objs.length) return;
  var s = sheet_(def);
  var rows = objs.map(function (o) {
    return def.head.map(function (h) { return (!h || o[h] === undefined) ? '' : o[h]; });
  });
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
function yes_(v) { return /^(có|co|x|yes|true|1)$/i.test(String(v == null ? '' : v).trim()); }
function asDate_(v) {
  if (!v) return null;
  if (v instanceof Date) return v;
  var s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return Core.atLocal(s, '17:00');
  var d = new Date(v);
  return isNaN(d) ? null : d;
}
function isValidYmd_(y, m, d) {
  if (y < 1970 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return false;
  var dt = new Date(Date.UTC(y, m - 1, d));
  return dt.getUTCFullYear() === y && (dt.getUTCMonth() + 1) === m && dt.getUTCDate() === d;
}
function fmtYmd_(y, m, d) {
  return isValidYmd_(y, m, d) ? y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2) : '';
}
function ymdCell_(v) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  var s = String(v).trim();
  var iso = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T\s].*)?$/.exec(s);
  if (iso) return fmtYmd_(+iso[1], +iso[2], +iso[3]);
  var dmy = /^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})(?:[T\s].*)?$/.exec(s);
  if (dmy) {
    var a = +dmy[1], b = +dmy[2], y = +dmy[3];
    if (a > 12) return fmtYmd_(y, b, a);
    if (b > 12) return fmtYmd_(y, a, b);
    return fmtYmd_(y, b, a);
  }
  return '';
}
function hmCell_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'HH:mm') : String(v || '').trim().slice(0, 5); }
function dueAtEndOfDay_(v) {
  var ymd = ymdCell_(v);
  if (/^\d{4}-\d{2}-\d{2}$/.test(ymd)) return Core.atLocal(ymd, '17:00');
  return asDate_(v);
}

function cfg_() {
  var m = {};
  read_(SH.CAU_HINH).forEach(function (r) { m[r['Khóa']] = r['Giá trị']; });
  return m;
}
/**
 * Công tắc demo: CauHinh → CHE_DO_DEMO = Bật. Khi bật, không nơi nào phải nhập mã: trang web cho chọn tiểu ban (mã dạng "demo:<Mã TB>"),
 * đồng bộ Gantt không cần GANTT_SYNC_KEY. Dữ liệu vẫn ghi vào Sheet thật. Vì ai có link cũng gọi được, họ tên được thay bằng vai trò.
 */
function demoBat_(cfg) { return /^(bật|bat|on)$/i.test(String((cfg || cfg_())['CHE_DO_DEMO'] || '').normalize('NFC').trim()); }
function laMaDemo_(k) { return /^demo:/i.test(String(k || '').trim()); }
/** Tên hiện cho người gọi: mở bằng mã demo thì chỉ hiện vai trò. */
function tenHien_(m, demo) { return demo ? String(m.vaiTro || 'Thành viên') : m.hoTen; }
/** Menu: bật / tắt chế độ demo rồi cập nhật trang web ngay. */
function menuCheDoDemo() {
  var ui = SpreadsheetApp.getUi(), bat = demoBat_();
  var hoi = bat ? 'Chế độ demo đang BẬT. Tắt để yêu cầu nhập mã trở lại?'
    : 'Chế độ demo đang TẮT. Bật thì ai có link trang web cũng xem và sửa được dữ liệu trong Google Sheet này mà không cần mã. Bật?';
  if (ui.alert('Chế độ demo', hoi, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  setCfg_('CHE_DO_DEMO', bat ? 'Tắt' : 'Bật');
  publishPublic();
  ui.alert('Đã ' + (bat ? 'tắt' : 'bật') + ' chế độ demo. Trang đang mở sẽ đổi theo sau khi tải lại.');
}
function setCfg_(key, val) {
  var r = read_(SH.CAU_HINH).filter(function (x) { return x['Khóa'] === key; })[0];
  if (r) set_(SH.CAU_HINH, r._row, { 'Giá trị': val });
  else append_(SH.CAU_HINH, [{ 'Khóa': key, 'Giá trị': val, 'Ghi chú': '' }]);
}
function holidays_() {
  var seen = {}, out = [];
  var add = function (raw) {
    var d = ymdCell_(raw);
    if (/^\d{4}-\d{2}-\d{2}$/.test(d) && !seen[d]) {
      seen[d] = true;
      out.push(d);
    }
  };
  read_(SH.CONFIG_META).forEach(function (r) {
    if (r['Holiday_Date']) add(r['Holiday_Date']);
    if (String(r['Key'] || '').trim() === 'Holidays' && r['Value']) {
      String(r['Value']).split(/[,;]/).forEach(function (part) { add(part); });
    }
  });
  return out;
}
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
/**
 * Ai phải nhập tiến độ (Form cập nhật tuần / phiếu Excel / hạn 14:00 thứ Sáu): thành viên đang hoạt động từ Ban Triển khai
 * xuống các tiểu ban. Ban Chỉ đạo (Vai trò có "Ban Chỉ đạo", không thuộc tiểu ban nào) không phải nhập.
 */
function phaiNhapLieu_(m) { return !!(m && m.active && !/ban\s*chỉ\s*đạo/i.test(String(m.vaiTro || ''))); }
function memberBy_(ma) { return members_().filter(function (m) { return m.ma === ma; })[0]; }
function truongTB_(maTB) { return members_().filter(function (m) { return m.active && m.maTB === maTB && /trưởng/i.test(m.vaiTro); }); }
function webUrl_() {
  var configured = String(cfg_()['WEB_APP_URL'] || '').trim();
  if (configured) return configured;
  var u = '';
  try { u = ScriptApp.getService().getUrl() || ''; } catch (e) { Logger.log('webUrl_ fallback unavailable: ' + e); u = ''; }
  return u;
}
/** Token 32 ký tự hex, sinh bằng nguồn ngẫu nhiên của Google (UUID v4). */
function token_() { return Utilities.getUuid().replace(/-/g, '').toLowerCase(); }
function normalizePct_(raw, numFmt) {
  if (raw === '' || raw === null || raw === undefined) return 0;
  var s = String(raw).trim();
  var hasPct = s.indexOf('%') >= 0 || (numFmt && String(numFmt).indexOf('%') >= 0);
  var num = Number(s.replace('%', '').replace(',', '.'));
  if (!isFinite(num)) return 0;
  if (hasPct && num > 0 && num <= 1) num = num * 100;
  return Math.max(0, Math.min(100, Math.round(num)));
}
function tbCauPhanMap_() {
  var map = {};
  try {
    read_(SH.TIEU_BAN).forEach(function (t) {
      var ma = String(t['Mã TB'] || '').trim();
      var cp = String(t['Cấu phần chính'] || '').trim();
      if (ma && cp) map[ma] = cp;
    });
  } catch (e) { /* tab DM_TieuBan chưa sẵn sàng */ }
  return map;
}

/** Danh sách tiểu ban kèm tên gọi khác (cột "Tên khác (PIC)") để suy MaTB từ cột PIC ghi tự do. */
function tbAliasList_() {
  try {
    return read_(SH.TIEU_BAN).map(function (t) {
      var names = [t['Tên tiểu ban']].concat(String(t['Tên khác (PIC)'] || '').split(/[;\n]/));
      return {
        ma: String(t['Mã TB'] || '').trim(),
        names: names.map(normTbName_).filter(Boolean),
      };
    }).filter(function (t) { return t.ma; });
  } catch (e) { return []; }
}
function normTbName_(s) {
  return String(s || '').toLowerCase().replace(/^\s*(tiểu ban|ban)\s+/, '').replace(/\s+/g, ' ').trim();
}
/**
 * Suy MaTB từ PIC ghi tự do (vd "Tiểu Ban G1, G2", "Tiểu ban Số hóa, Ban Thư ký"): lấy tiểu ban đầu tiên khớp.
 * Mã nhóm nghiệp vụ "G1", "G5.1"… khớp theo tên khác dạng "G1"; còn lại khớp theo tên/tên khác (bỏ chữ "Tiểu ban").
 */
function maTBFromPic_(pic, aliasList) {
  var parts = String(pic || '').split(/[,;\/]/).map(normTbName_).filter(Boolean);
  for (var i = 0; i < parts.length; i++) {
    var p = parts[i];
    var g = /(?:^|\s)(g\d(?:\.\d)?)$/.exec(p);
    for (var j = 0; j < aliasList.length; j++) {
      var names = aliasList[j].names;
      if (names.indexOf(p) >= 0 || (g && names.indexOf(g[1]) >= 0)) return aliasList[j].ma;
    }
  }
  return '';
}

// ───────────────────────── tiện ích lịch Gantt (6n / 5n) ─────────────────────────
function ganttIsWorkingDay_(ymd, wkCode, holMap) {
  var p = ymd.split('-');
  var dow = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2])).getUTCDay();
  if (dow === 0) return false;
  if (Number(wkCode) === 1 && dow === 6) return false;
  if (holMap[ymd]) return false;
  return true;
}
function ganttWorkingDate_(dayNum, startIso, wkCode, hols) {
  var holMap = {};
  (hols || []).forEach(function (h) {
    var d = typeof h === 'string' ? h : (h && h.date);
    if (d) holMap[ymdCell_(d)] = true;
  });
  var base = /^\d{4}-\d{2}-\d{2}$/.test(String(startIso || '')) ? String(startIso) : '2026-12-07';
  var p = base.split('-');
  var d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2]));
  var target = Math.max(1, Math.round(Number(dayNum) || 1));
  var count = 0;
  for (var guard = 0; guard < 2000; guard++) {
    var cur = d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
    if (ganttIsWorkingDay_(cur, wkCode, holMap)) {
      count += 1;
      if (count === target) return cur;
    }
    d.setUTCDate(d.getUTCDate() + 1);
  }
  return base;
}
function ganttCalToWorkDay_(dateIso, startIso, wkCode, hols) {
  var targetIso = ymdCell_(dateIso);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(targetIso)) return 1;
  var holMap = {};
  (hols || []).forEach(function (h) {
    var d = typeof h === 'string' ? h : (h && h.date);
    if (d) holMap[ymdCell_(d)] = true;
  });
  var base = /^\d{4}-\d{2}-\d{2}$/.test(String(startIso || '')) ? String(startIso) : '2026-12-07';
  if (targetIso < base) return 1;
  var p = base.split('-');
  var d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2]));
  var count = 0;
  for (var guard = 0; guard < 2000; guard++) {
    var cur = d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
    if (ganttIsWorkingDay_(cur, wkCode, holMap)) count += 1;
    if (cur >= targetIso) break;
    d.setUTCDate(d.getUTCDate() + 1);
  }
  return Math.max(1, count);
}
function ganttSheetDate_(ymd) {
  var norm = ymdCell_(ymd);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(norm)) return '';
  return Core.atLocal(norm, '00:00');
}
function formatShortTimeLabel_(ymd, gio) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(ymd || ''))) return '';
  var p = ymd.split('-');
  var dow = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2])).getUTCDay();
  return VN_DOW_SHORT[dow] + ' · ' + p[2] + '/' + p[1] + (gio ? ' (' + gio + ')' : '');
}

// ───────────────────────── ghi 5 tab Gantt kèm công thức động ─────────────────────────
function writeGanttSheets_(payload) {
  var cfg = payload.config || {};
  var startIso = ymdCell_(cfg.Default_Start_Date) || '2026-12-07';
  var wkCode = Number(cfg.Weekend_Code) === 1 ? 1 : 11;
  var hols = (payload.holidays || []).map(function (h) {
    return typeof h === 'string' ? { date: ymdCell_(h), name: 'Ngày nghỉ lễ' } : { date: ymdCell_(h.date), name: String(h.name || 'Ngày nghỉ lễ').trim() };
  }).filter(function (h) { return /^\d{4}-\d{2}-\d{2}$/.test(h.date); });
  var blocks = payload.blocksRef || [];
  var meetings = payload.meetings || [];
  var items = payload.items || [];

  // 1. Config_Metadata
  var shCfg = sheet_(SH.CONFIG_META);
  shCfg.clear();
  shCfg.getRange(1, 1, 1, SH.CONFIG_META.head.length).setValues([SH.CONFIG_META.head]).setFontWeight('bold').setBackground('#f5efe0').setWrap(true);
  var holCsv = hols.map(function (h) { return h.date; }).join(', ');
  var metaDefs = [
    ['Project_Title', cfg.Project_Title || 'Kế hoạch Triển khai Dự án Sun Construction Platform (SCP) — MVPs & 30 ngày', 'Tiêu đề chính hiển thị trên thanh đầu trang HTML'],
    ['Project_Subtitle', cfg.Project_Subtitle || '', 'Mô tả phụ ngay dưới tiêu đề chính'],
    ['Default_Start_Date', ganttSheetDate_(startIso), 'Ngày làm việc T+1 (YYYY-MM-DD). Đổi ô B4 sẽ dịch toàn bộ lịch ngày'],
    ['Weekend_Code', wkCode, '11 = Chỉ nghỉ Chủ nhật (6 ngày/tuần T2–T7) | 1 = Nghỉ Thứ 7 & Chủ nhật (5 ngày/tuần)'],
    ['Lead_Badge_Label', cfg.Lead_Badge_Label || 'Đầu mối MVPs', 'Nhãn thẻ KPI nổi bật bên phải tiêu đề'],
    ['Lead_Badge_Value', cfg.Lead_Badge_Value || 'Tiểu ban Số hóa', 'Giá trị thẻ KPI nổi bật bên phải tiêu đề'],
    ['Weekly_Heading', cfg.Weekly_Heading || 'Lịch họp tuần tới', 'Tiêu đề khu vực Accordion lịch họp trên HTML'],
    ['Weekly_Summary_Goal', cfg.Weekly_Summary_Goal || '', 'Dòng mục tiêu tổng kết tuần đặt cạnh tiêu đề Accordion'],
    ['Holidays', holCsv, 'Danh sách ngày lễ dạng YYYY-MM-DD hoặc bảng Holiday_Date bên phải (E2:E30)'],
  ];
  // Ghi riêng khối A:C (metadata) và khối E:G (chỉ đúng số dòng ngày lễ) để các ô trống E3:E30 không bị ghi chuỗi rỗng "" gây lỗi #VALUE! trong WORKDAY.INTL trên Google Sheets
  if (metaDefs.length) {
    shCfg.getRange(2, 1, metaDefs.length, 3).setValues(metaDefs);
    shCfg.getRange(4, 2).setNumberFormat('yyyy-MM-dd');
  }
  if (hols.length) {
    var holRows = hols.map(function (hl, ci) {
      return [
        ganttSheetDate_(hl.date),
        hl.name,
        ci === 0 ? 'Bỏ qua khi tính ngày làm việc (WORKDAY.INTL, SLA & HTML).' : '',
      ];
    });
    shCfg.getRange(2, 5, holRows.length, 3).setValues(holRows);
    shCfg.getRange(2, 5, holRows.length, 1).setNumberFormat('yyyy-MM-dd');
  }
  shCfg.setFrozenRows(1);

  // 2. Prioritized_Blocks_Ref
  var shBlk = sheet_(SH.BLOCKS_REF);
  shBlk.clear();
  shBlk.getRange(1, 1, 1, SH.BLOCKS_REF.head.length).setValues([SH.BLOCKS_REF.head]).setFontWeight('bold').setBackground('#f5efe0').setWrap(true);
  if (blocks.length) {
    var blkRows = blocks.map(function (b, idx) {
      var rawTone = String(b.Group_Tone || b.Tone || (idx >= 3 ? 'deep' : 'gold')).trim().toLowerCase();
      return [
        b.Rank || ('Trọng tâm 0' + (idx + 1)),
        b.Block || '',
        (rawTone === 'amber' || rawTone === 'deep') ? 'deep' : 'gold',
        b.Owner || '',
        b.Wave || '',
        b.Steps || '',
        b.Layers || '',
      ];
    });
    shBlk.getRange(2, 1, blkRows.length, SH.BLOCKS_REF.head.length).setValues(blkRows);
  }
  shBlk.setFrozenRows(1);

  // 3. Weekly_Meetings
  var shMeet = sheet_(SH.WEEKLY_MEETINGS);
  shMeet.clear();
  shMeet.getRange(1, 1, 1, SH.WEEKLY_MEETINGS.head.length).setValues([SH.WEEKLY_MEETINGS.head]).setFontWeight('bold').setBackground('#f5efe0').setWrap(true);
  if (meetings.length) {
    var mRows = meetings.map(function (m) {
      return [
        m.timeLabel || '',
        m.wbsLink || '',
        m.sessionTitle || '',
        m.pic || '',
        m.supportUnits || '',
        m.deliverableGoal || '',
        /^(deep|amber)$/i.test(String(m.accent || '')) ? 'amber' : 'gold',
        m.maHop || '',
        m.maTB || '',
        ymdCell_(m.ngay) || '',
        hmCell_(m.gioBatDau) || '',
        hmCell_(m.gioKetThuc) || '',
        m.loai || 'Họp',
        m.diaDiem || '',
        m.thanhPhan || '',
        m.trangThaiHop || 'Dự kiến',
        m.maXN || '',
      ];
    });
    shMeet.getRange(2, 1, mRows.length, SH.WEEKLY_MEETINGS.head.length).setValues(mRows);
  }
  shMeet.setFrozenRows(1);

  // 4. Gantt_Database (giá trị tính toán + công thức Google Sheets động)
  var shG = sheet_(SH.GANTT_DB);
  shG.clear();
  // clear() GIỮ ô chọn theo vị trí ô: dòng phase/task đổi chỗ sẽ vướng ô chọn Cấu phần cũ (vd. "Chung" rơi vào ô chỉ nhận
  // Quy trình/Dữ liệu/Số hóa) → gỡ hết ô chọn vùng dữ liệu trước khi ghi; formats_() bên dưới cài lại đúng theo từng dòng.
  if (shG.getMaxRows() > 1) shG.getRange(2, 1, shG.getMaxRows() - 1, shG.getMaxColumns()).clearDataValidations();
  shG.getRange(1, 1, 1, SH.GANTT_DB.head.length).setValues([SH.GANTT_DB.head]).setFontWeight('bold').setBackground('#f5efe0').setWrap(true);

  var tbMap = tbCauPhanMap_();
  items.forEach(function (it) {
    it.cauPhan = Core.inferTaskCauPhan(it, tbMap);
    it.pct = normalizePct_(it.pct);
    if (it.type !== 'phase') {
      // Cặp Hoàn thành ⇔ 100% (dữ liệu cũ "Chờ nghiệm thu" → Hoàn thành) để không vướng ô chọn Trạng thái
      var pp = Core.pairStatusPct(it.trangThai, it.pct);
      it.trangThai = pp.trangThai;
      it.pct = pp.pct;
    }
  });
  Core.rollupHierarchyProgress(items);

  // Tính hiệu lực ngày bắt đầu/kết thúc (hỗ trợ WBS 2 cấp & 3 cấp: việc con -> việc tổng hợp -> nhóm phase)
  var rowByWbs = {}, phaseRowByWbs = {}, itemByWbs = {}, childRowsByParent = {}, childRowsByPhase = {}, leafRowsByPhase = {}, effByIdx = [];
  for (var i = 0; i < items.length; i++) {
    var it = items[i], rn = i + 2;
    rowByWbs[it.wbs] = rn;
    itemByWbs[it.wbs] = it;
    if (it.type === 'phase') phaseRowByWbs[it.wbs] = rn;
    else if (it.parent) {
      if (!childRowsByParent[it.parent]) childRowsByParent[it.parent] = [];
      childRowsByParent[it.parent].push(rn);
    }
    var sDay = it.startDateOverride ? ganttCalToWorkDay_(it.startDateOverride, startIso, wkCode, hols) : (Number(it.start) || 1);
    var eDay = it.endDateOverride ? ganttCalToWorkDay_(it.endDateOverride, startIso, wkCode, hols) : (Number(it.end) || sDay);
    if (eDay < sDay) eDay = sDay;
    effByIdx.push({ s: sDay, e: eDay });
  }
  // Gom toàn bộ dòng con/cháu theo Phase gốc (không bỏ sót các mục con 3 cấp như 2.3.1, 2.4.1)
  for (var di = 0; di < items.length; di++) {
    var dit = items[di];
    if (dit.type === 'phase' || !dit.parent) continue;
    var cur = dit, seen = {};
    seen[dit.wbs] = true;
    while (cur && cur.parent && !seen[cur.parent]) {
      seen[cur.parent] = true;
      if (phaseRowByWbs[cur.parent]) {
        if (!childRowsByPhase[cur.parent]) childRowsByPhase[cur.parent] = [];
        childRowsByPhase[cur.parent].push(di + 2);
        if (!(childRowsByParent[dit.wbs] && childRowsByParent[dit.wbs].length)) {
          if (!leafRowsByPhase[cur.parent]) leafRowsByPhase[cur.parent] = [];
          leafRowsByPhase[cur.parent].push(di + 2);
        }
        break;
      }
      cur = itemByWbs[cur.parent];
    }
  }
  // Cuộn ngày từ dưới lên: việc tổng hợp (task có con) trước, rồi đến phase
  for (var si = 0; si < items.length; si++) {
    var sit = items[si];
    if (sit.type === 'phase' || !sit.autoRollup || sit.startDateOverride || sit.endDateOverride) continue;
    var sKids = childRowsByParent[sit.wbs] || [];
    if (!sKids.length) continue;
    var sMinS = 99999, sMaxE = 1;
    sKids.forEach(function (cr) {
      var ef = effByIdx[cr - 2];
      if (ef.s < sMinS) sMinS = ef.s;
      if (ef.e > sMaxE) sMaxE = ef.e;
    });
    effByIdx[si] = { s: sMinS, e: sMaxE };
  }
  for (var pi = 0; pi < items.length; pi++) {
    var pit = items[pi];
    if (pit.type !== 'phase' || !pit.autoRollup || pit.startDateOverride || pit.endDateOverride) continue;
    var cRows = childRowsByPhase[pit.wbs] || [];
    if (!cRows.length) continue;
    var minS = 99999, maxE = 1;
    cRows.forEach(function (cr) {
      var ef = effByIdx[cr - 2];
      if (ef.s < minS) minS = ef.s;
      if (ef.e > maxE) maxE = ef.e;
    });
    effByIdx[pi] = { s: minS, e: maxE };
  }

  var gRows = [], formulaOps = [];
  for (var gi = 0; gi < items.length; gi++) {
    var rowItem = items[gi];
    var r = gi + 2;
    var isPhase = rowItem.type === 'phase';
    var ef = effByIdx[gi];
    var sDayOut = (!isPhase && rowItem.startDateOverride && rowItem.start) ? Number(rowItem.start) : ef.s;
    var eDayOut = (!isPhase && rowItem.endDateOverride && rowItem.end) ? Number(rowItem.end) : ef.e;
    var sIso = rowItem.startDateOverride ? ymdCell_(rowItem.startDateOverride) : ganttWorkingDate_(ef.s, startIso, wkCode, hols);
    var eIso = rowItem.endDateOverride ? ymdCell_(rowItem.endDateOverride) : ganttWorkingDate_(ef.e, startIso, wkCode, hols);
    var dur = Math.max(1, ef.e - ef.s + 1);
    var cList = isPhase ? (childRowsByPhase[rowItem.wbs] || []) : [];
    var directKids = childRowsByParent[rowItem.wbs] || [];
    var progressRows = isPhase ? (leafRowsByPhase[rowItem.wbs] || cList) : directKids;

    var warnCached = isPhase ? '✓ Đồng bộ' : (rowItem.startDateOverride || rowItem.endDateOverride ? 'ℹ Gõ đè ngày dương lịch (ưu tiên ngày thực tế)' : '✓ Hợp lệ');
    gRows.push([
      rowItem.period || 'Kế hoạch chính',
      String(rowItem.wbs || ''),
      String(rowItem.parent || ''),
      isPhase ? 'phase' : 'task',
      rowItem.name || '',
      rowItem.pic || '',
      rowItem.support || '',
      rowItem.deliverable || '',
      Array.isArray(rowItem.blocks) ? rowItem.blocks.join(', ') : String(rowItem.blocks || ''),
      rowItem.compartment || '',
      rowItem.layers || '',
      sDayOut,
      eDayOut,
      dur,
      ganttSheetDate_(sIso),
      ganttSheetDate_(eIso),
      rowItem.mode || '',
      rowItem.priority || (isPhase ? 'Đợt' : 'Trung bình'),
      Array.isArray(rowItem.deps) ? rowItem.deps.join(', ') : String(rowItem.deps || ''),
      rowItem.milestone || '',
      rowItem.showGateLine ? 'Có' : 'Không',
      rowItem.notes || '',
      warnCached,
      rowItem.cauPhan || (isPhase ? 'Chung' : 'Số hóa'),
      rowItem.maTB || '',
      rowItem.phuTrach || '',
      rowItem.effTrangThai || rowItem.trangThai || 'Chưa bắt đầu',
      typeof rowItem.effPct === 'number' ? rowItem.effPct : normalizePct_(rowItem.pct),
      rowItem.linkSanPham || '',
      rowItem.ngayHoanThanh || '',
      rowItem.nghiemThu || '',
      rowItem.maXN || '',
      rowItem.loaiPhuTrach || '',
      rowItem.hoTro || '',
      rowItem.buocTiepTheo || '',
      rowItem.ngayDuKienXong || '',
      rowItem.mucRuiRo || '',
      rowItem.capNhatLuc || '',
      BAO_CAO_TUAN.indexOf(rowItem.baoCaoTuan) >= 0 ? rowItem.baoCaoTuan : '',
    ]);

    if (isPhase && rowItem.autoRollup && cList.length) {
      var rMin = Math.min.apply(null, cList);
      var rMax = Math.max.apply(null, cList);
      formulaOps.push([r, 12, '=MIN(L' + rMin + ':L' + rMax + ')']);
      formulaOps.push([r, 13, '=MAX(M' + rMin + ':M' + rMax + ')']);
    }
    formulaOps.push([r, 14, '=IF(AND(O' + r + '<>"",P' + r + '<>""),NETWORKDAYS.INTL(O' + r + ',P' + r + ',Config_Metadata!$B$5,Config_Metadata!$E$2:$E$30),IF(AND(L' + r + '<>"",M' + r + '<>""),M' + r + '-L' + r + '+1,""))']);

    if (isPhase && rowItem.autoRollup && cList.length && !rowItem.startDateOverride && !rowItem.endDateOverride) {
      var pMin = Math.min.apply(null, cList);
      var pMax = Math.max.apply(null, cList);
      formulaOps.push([r, 15, '=IF(COUNT(O' + pMin + ':O' + pMax + ')>0,MIN(O' + pMin + ':O' + pMax + '),"")']);
      formulaOps.push([r, 16, '=IF(COUNT(P' + pMin + ':P' + pMax + ')>0,MAX(P' + pMin + ':P' + pMax + '),"")']);
    } else {
      if (!rowItem.startDateOverride) {
        formulaOps.push([r, 15, '=IF(L' + r + '="","",WORKDAY.INTL(Config_Metadata!$B$4-1,L' + r + ',Config_Metadata!$B$5,Config_Metadata!$E$2:$E$30))']);
      }
      if (!rowItem.endDateOverride) {
        formulaOps.push([r, 16, '=IF(M' + r + '="","",WORKDAY.INTL(Config_Metadata!$B$4-1,M' + r + ',Config_Metadata!$B$5,Config_Metadata!$E$2:$E$30))']);
      }
    }

    if (progressRows.length) {
      var pctRefs = progressRows.map(function (cr) { return 'AB' + cr; }).join(',');
      formulaOps.push([r, 28, '=IFERROR(ROUND(AVERAGE(' + pctRefs + '),0),0)']);
      formulaOps.push([r, 27, '=IF(AB' + r + '>=100,"Hoàn thành",IF(AB' + r + '>0,"Đang làm","Chưa bắt đầu"))']);
    }

    if (isPhase && cList.length) {
      var wMin = Math.min.apply(null, cList);
      var wMax = Math.max.apply(null, cList);
      formulaOps.push([r, 23, '=IF(OR(AND(O' + r + '<>"",P' + r + '<>"",O' + r + '>P' + r + '),AND(L' + r + '<>"",M' + r + '<>"",L' + r + '>M' + r + ')),"⚠ Lỗi: Ngày kết thúc < Ngày bắt đầu",IF(OR(O' + r + '<>MIN(O' + wMin + ':O' + wMax + '),P' + r + '<>MAX(P' + wMin + ':P' + wMax + ')),"⚠ Lệch cha–con: Đã đổi ngày nhóm cha, cần cập nhật ngày việc con","✓ Đồng bộ"))']);
    } else {
      var parentRow = rowItem.parent ? rowByWbs[rowItem.parent] : null;
      if (parentRow) {
        formulaOps.push([r, 23, '=IF(OR(AND(O' + r + '<>"",P' + r + '<>"",O' + r + '>P' + r + '),AND(L' + r + '<>"",M' + r + '<>"",L' + r + '>M' + r + ')),"⚠ Lỗi: Ngày kết thúc < Ngày bắt đầu",IF(OR(O' + r + '<O$' + parentRow + ',P' + r + '>P$' + parentRow + '),"⚠ Vượt khung nhóm cha: Cần đối chiếu ngày cha/con",IF(AND(X' + r + '<>"Quy trình",X' + r + '<>"Dữ liệu",X' + r + '<>"Số hóa"),"⚠ Thiếu Cấu phần (Quy trình/Dữ liệu/Số hóa)",IF(AND(L' + r + '<>"",M' + r + '<>"",OR(O' + r + '<>WORKDAY.INTL(Config_Metadata!$B$4-1,L' + r + ',Config_Metadata!$B$5,Config_Metadata!$E$2:$E$30),P' + r + '<>WORKDAY.INTL(Config_Metadata!$B$4-1,M' + r + ',Config_Metadata!$B$5,Config_Metadata!$E$2:$E$30))),"ℹ Gõ đè ngày dương lịch (ưu tiên ngày thực tế)","✓ Hợp lệ"))))']);
      } else {
        formulaOps.push([r, 23, '=IF(OR(AND(O' + r + '<>"",P' + r + '<>"",O' + r + '>P' + r + '),AND(L' + r + '<>"",M' + r + '<>"",L' + r + '>M' + r + ')),"⚠ Lỗi: Ngày kết thúc < Ngày bắt đầu",IF(AND(X' + r + '<>"Quy trình",X' + r + '<>"Dữ liệu",X' + r + '<>"Số hóa"),"⚠ Thiếu Cấu phần (Quy trình/Dữ liệu/Số hóa)","✓ Hợp lệ"))']);
      }
    }
  }

  if (gRows.length) {
    // WBS/Parent là mã chữ: để dạng văn bản, nếu không Google Sheets đổi "4.10" thành số 4.1 (trùng với việc 4.1)
    shG.getRange(2, 2, gRows.length, 2).setNumberFormat('@');
    shG.getRange(2, 1, gRows.length, SH.GANTT_DB.head.length).setValues(gRows);
    formulaOps.forEach(function (op) { shG.getRange(op[0], op[1]).setFormula(op[2]); });
    shG.getRange(2, 15, gRows.length, 2).setNumberFormat('yyyy-MM-dd');
  }
  shG.setFrozenRows(1);

  // Bảo toàn toàn bộ DataValidation dropdown & định dạng sau khi ghi lại bảng
  formats_();

  // 5. Summary_Dashboard
  writeSummaryDashboard_(items, meetings, blocks, phaseRowByWbs, effByIdx, startIso, wkCode, hols);
}

function writeSummaryDashboard_(items, meetings, blocks, phaseRowByWbs, effByIdx, startIso, wkCode, hols) {
  var sh = sheet_(SH.SUMMARY_DASH);
  sh.clear();
  var lastGantt = Math.max(60, items.length + 1);
  var lastMeet = Math.max(50, meetings.length + 1);
  var lastBlock = Math.max(50, blocks.length + 1);
  var phases = items.filter(function (x) { return x.type === 'phase'; });
  var tasks = items.filter(function (x) { return x.type === 'task'; });
  var leafTasks = tasks.filter(function (x) { return !x._hasChildren; });
  var crit = items.filter(function (x) { return x.priority === 'Đường găng'; }).length;

  var minD = 99999, maxD = 1;
  effByIdx.forEach(function (ef) { if (ef.s < minD) minD = ef.s; if (ef.e > maxD) maxD = ef.e; });
  if (!effByIdx.length) { minD = 1; maxD = 1; }
  var rangeVal = items.length
    ? ganttWorkingDate_(minD, startIso, wkCode, hols) + ' → ' + ganttWorkingDate_(maxD, startIso, wkCode, hols)
    : 'Chưa có dữ liệu';

  var rows = [
    ['TỔNG HỢP TIẾN ĐỘ & CẢNH BÁO ĐỒNG BỘ DỰ ÁN SCP', '', '', '', '', '', ''],
    ['', '', '', '', '', '', ''],
    ['Chỉ số tổng hợp', 'Giá trị', 'Ghi chú động', '', '', '', ''],
    ['Tổng số Nhóm lớn (Phases)', phases.length, 'Tự động đếm từ sheet Gantt_Database', '', '', '', ''],
    ['Tổng số Hạng mục con (Tasks)', tasks.length, 'Chuẩn hóa Động từ + Đối tượng, đã tách PIC & Phối hợp', '', '', '', ''],
    ['Số đầu việc Đường găng (★)', crit, 'Hạng mục trọng yếu cần ưu tiên kiểm soát', '', '', '', ''],
    ['Số dòng cảnh báo lệch cha–con / ngày', 0, 'Bằng 0 là toàn bộ ngày cha–con đang đồng bộ 100%', '', '', '', ''],
    ['Số phiên họp trong Weekly_Meetings', meetings.length, 'Đã tách riêng 2 cột PIC và Support_Units', '', '', '', ''],
    ['Số Block trọng tâm đang theo dõi', blocks.length, 'Tự động sinh nút lọc trên thanh đầu trang HTML', '', '', '', ''],
    ['Lịch thực tế (Tránh CN & Ngày lễ)', rangeVal, 'Dựa trên Config_Metadata!B4, B5 & danh sách Holidays E2:E30', '', '', '', ''],
    ['', '', '', '', '', '', ''],
    ['WBS', 'Tên Nhóm triển khai', 'Bắt đầu (T+)', 'Kết thúc (T+)', 'Số ngày LV', 'Trạng thái đồng bộ', 'Offset'],
  ];
  var formulas = [
    [4, 2, '=COUNTIF(Gantt_Database!D2:D' + lastGantt + ',"phase")'],
    [5, 2, '=COUNTIF(Gantt_Database!D2:D' + lastGantt + ',"task")'],
    [6, 2, '=COUNTIF(Gantt_Database!R2:R' + lastGantt + ',"Đường găng")'],
    [7, 2, '=COUNTIF(Gantt_Database!W2:W' + lastGantt + ',"⚠*")'],
    [8, 2, '=COUNTA(Weekly_Meetings!C2:C' + lastMeet + ')'],
    [9, 2, '=COUNTA(Prioritized_Blocks_Ref!B2:B' + lastBlock + ')'],
    [10, 2, '=IF(COUNT(Gantt_Database!O2:O' + lastGantt + ')>0,TEXT(MIN(Gantt_Database!O2:O' + lastGantt + '),"yyyy-mm-dd")&" → "&TEXT(MAX(Gantt_Database!P2:P' + lastGantt + '),"yyyy-mm-dd"),"Chưa có dữ liệu")'],
  ];

  phases.forEach(function (p, idx) {
    var gRow = phaseRowByWbs[p.wbs];
    var sRow = 13 + idx;
    var ef = effByIdx[gRow - 2] || { s: 1, e: 1 };
    rows.push([p.wbs, p.name, ef.s, ef.e, Math.max(1, ef.e - ef.s + 1), '✓ Đồng bộ', ef.s - 1]);
    formulas.push([sRow, 1, '=Gantt_Database!B' + gRow]);
    formulas.push([sRow, 2, '=Gantt_Database!E' + gRow]);
    formulas.push([sRow, 3, '=Gantt_Database!L' + gRow]);
    formulas.push([sRow, 4, '=Gantt_Database!M' + gRow]);
    formulas.push([sRow, 5, '=Gantt_Database!N' + gRow]);
    formulas.push([sRow, 6, '=Gantt_Database!W' + gRow]);
    formulas.push([sRow, 7, '=C' + sRow + '-1']);
  });

  var cpHeaderRow = rows.length + 2;
  rows.push(['', '', '', '', '', '', '']);
  rows.push(['TIẾN ĐỘ THEO CẤU PHẦN', 'Số việc thực hiện', 'Hoàn thành', 'Tiến độ TB (%)', '', '', '']);
  Core.CANONICAL_CAU_PHAN.forEach(function (cp, ci) {
    var cpRow = cpHeaderRow + 1 + ci;
    var dv = leafTasks.filter(function (x) { return x.cauPhan === cp; });
    var done = dv.filter(function (x) { return x.effTrangThai === 'Hoàn thành'; }).length;
    var avg = dv.length ? Math.round(dv.reduce(function (a, x) { return a + (Number(x.effPct) || 0); }, 0) / dv.length) : 0;
    rows.push([cp, dv.length, done, avg, '', '', '']);
    formulas.push([cpRow, 2, '=COUNTIFS(Gantt_Database!D2:D' + lastGantt + ',"task",Gantt_Database!X2:X' + lastGantt + ',"' + cp + '")']);
    formulas.push([cpRow, 3, '=COUNTIFS(Gantt_Database!D2:D' + lastGantt + ',"task",Gantt_Database!X2:X' + lastGantt + ',"' + cp + '",Gantt_Database!AA2:AA' + lastGantt + ',"Hoàn thành")']);
    formulas.push([cpRow, 4, '=IFERROR(ROUND(AVERAGEIFS(Gantt_Database!AB2:AB' + lastGantt + ',Gantt_Database!D2:D' + lastGantt + ',"task",Gantt_Database!X2:X' + lastGantt + ',"' + cp + '"),0),0)']);
  });

  sh.getRange(1, 1, rows.length, 7).setValues(rows);
  sh.getRange(1, 1).setFontWeight('bold').setFontSize(13);
  sh.getRange(3, 1, 1, 3).setFontWeight('bold').setBackground('#f5efe0');
  sh.getRange(12, 1, 1, 7).setFontWeight('bold').setBackground('#f5efe0');
  sh.getRange(cpHeaderRow, 1, 1, 4).setFontWeight('bold').setBackground('#f5efe0');
  formulas.forEach(function (f) { sh.getRange(f[0], f[1]).setFormula(f[2]); });
}

// ───────────────────────── nạp file .xlsx Gantt offline vào Google Sheet ─────────────────────────
function showGanttImport() {
  var html = HtmlService.createHtmlOutputFromFile('GanttImport').setTitle('Nạp file Excel Gantt (.xlsx)');
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Nạp dữ liệu Gantt đã chỉnh sửa offline (.xlsx) vào 5 tab Gantt trên Google Sheet.
 * Ghép giữ nguyên các trường vận hành War Room (TrangThai, Pct_HoanThanh, Link_SanPham,
 * PhuTrach_MaTV, Ngay_HoanThanh, NghiemThu, MaXN) theo khóa định danh WBS / MaHop (tuyệt đối không nối theo vị trí dòng).
 */
function importGanttPayload(payload) {
  if (!payload || !Array.isArray(payload.items) || !payload.items.length) {
    throw new Error('Dữ liệu Gantt_Database trống hoặc không hợp lệ.');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var prevByWbs = {};
    read_(SH.GANTT_DB).forEach(function (r) {
      var key = String(r['WBS'] || '').trim();
      if (key) prevByWbs[key] = r;
    });

    var tbMap = tbCauPhanMap_();
    var tbAlias = tbAliasList_();
    var mergedItems = payload.items.map(function (it) {
      var wbs = String(it.wbs || '').trim();
      var prev = prevByWbs[wbs] || null;
      var hasPrevProgress = Boolean(prev && (
        (prev['TrangThai'] && prev['TrangThai'] !== 'Chưa bắt đầu') ||
        Number(prev['Pct_HoanThanh']) > 0 ||
        prev['Link_SanPham'] || prev['NghiemThu'] || prev['MaXN']
      ));
      var usePrevStatus = Boolean(prev && (
        !it.trangThai || (hasPrevProgress && !payload.overwriteStatus)
      ));
      var type = String(it.type || 'task').toLowerCase() === 'phase' ? 'phase' : 'task';
      var maTB = String(it.maTB || (prev && prev['MaTB']) || '').trim() || maTBFromPic_(it.pic, tbAlias);
      var rawCauPhan = String(it.cauPhan || (prev && prev['CauPhan']) || '').trim();
      var resolvedCauPhan = Core.inferTaskCauPhan({
        type: type,
        cauPhan: rawCauPhan,
        maTB: maTB,
        compartment: it.compartment,
        name: it.name,
        deliverable: it.deliverable,
        pic: it.pic,
      }, tbMap);
      return {
        period: it.period || (prev && prev['Period']) || 'Kế hoạch chính',
        wbs: wbs,
        parent: String(it.parent == null ? '' : it.parent).trim(),
        type: type,
        name: String(it.name || '').trim(),
        pic: String(it.pic || '').trim(),
        support: String(it.support || '').trim(),
        deliverable: String(it.deliverable || '').trim(),
        blocks: Array.isArray(it.blocks) ? it.blocks : String(it.blocks || '').split(/[,;]/).map(function (s) { return s.trim(); }).filter(Boolean),
        compartment: String(it.compartment || '').trim(),
        layers: String(it.layers || '').trim(),
        start: Number(it.start) || 1,
        end: Number(it.end) || Number(it.start) || 1,
        startDateOverride: ymdCell_(it.startDateOverride) || '',
        endDateOverride: ymdCell_(it.endDateOverride) || '',
        autoRollup: it.autoRollup !== undefined ? Boolean(it.autoRollup) : (type === 'phase'),
        mode: String(it.mode || '').trim(),
        priority: String(it.priority || 'Trung bình').trim(),
        deps: Array.isArray(it.deps) ? it.deps : String(it.deps || '').split(/[,;]/).map(function (s) { return s.trim(); }).filter(Boolean),
        milestone: String(it.milestone || '').trim(),
        showGateLine: Boolean(it.showGateLine),
        notes: String(it.notes || '').trim(),
        cauPhan: resolvedCauPhan,
        maTB: maTB,
        phuTrach: prev ? (prev['PhuTrach_MaTV'] || '') : String(it.phuTrach || ''),
        trangThai: usePrevStatus ? (prev['TrangThai'] || 'Chưa bắt đầu') : (it.trangThai || 'Chưa bắt đầu'),
        pct: usePrevStatus ? normalizePct_(prev['Pct_HoanThanh']) : normalizePct_(it.pct),
        linkSanPham: prev ? (prev['Link_SanPham'] || '') : '',
        ngayHoanThanh: prev ? (prev['Ngay_HoanThanh'] || '') : '',
        nghiemThu: prev ? (prev['NghiemThu'] || '') : '',
        maXN: usePrevStatus ? (prev['MaXN'] || '') : (it.maXN || (prev && prev['MaXN']) || ''),
        // Cột cập nhật tuần: do thành viên/thư ký nhập trên Sheet hoặc Form, Excel offline không mang theo → giữ theo khóa WBS
        loaiPhuTrach: prev ? (prev['Loai_PhuTrach'] || '') : String(it.loaiPhuTrach || ''),
        hoTro: prev ? (prev['HoTro_MaTV'] || '') : String(it.hoTro || ''),
        buocTiepTheo: prev ? (prev['BuocTiepTheo'] || '') : '',
        ngayDuKienXong: prev ? (prev['NgayDuKienXong'] || '') : '',
        mucRuiRo: prev ? (prev['MucRuiRo'] || '') : '',
        capNhatLuc: prev ? (prev['CapNhatLuc'] || '') : '',
        baoCaoTuan: String(it.baoCaoTuan || (prev && prev['BaoCao_Tuan']) || '').trim(),
      };
    }).filter(function (it) { return Boolean(it.wbs); });

    if (!mergedItems.length) {
      throw new Error('Dữ liệu Gantt_Database không có mã WBS hợp lệ.');
    }

    var prevMeetByMaHop = {}, prevMeetByNatural = {};
    read_(SH.WEEKLY_MEETINGS).forEach(function (m) {
      var id = String(m['MaHop'] || '').trim();
      if (id) prevMeetByMaHop[id] = m;
      var natKey = String(m['WBS_Link'] || '').trim() + '|' + String(m['Time_Label'] || '').trim();
      if (natKey !== '|') prevMeetByNatural[natKey] = m;
    });

    var mergedMeetings = (payload.meetings || []).map(function (m) {
      var id = String(m.maHop || '').trim();
      var natKey = String(m.wbsLink || '').trim() + '|' + String(m.timeLabel || '').trim();
      var prev = (id && prevMeetByMaHop[id]) || prevMeetByNatural[natKey] || null;
      return {
        timeLabel: String(m.timeLabel || '').trim(),
        wbsLink: String(m.wbsLink || '').trim(),
        sessionTitle: String(m.sessionTitle || '').trim(),
        pic: String(m.pic || '').trim(),
        supportUnits: String(m.supportUnits || '').trim(),
        deliverableGoal: String(m.deliverableGoal || '').trim(),
        accent: m.accent || 'gold',
        maHop: id || (prev && prev['MaHop']) || '',
        maTB: String(m.maTB || (prev && prev['MaTB']) || '').trim(),
        ngay: ymdCell_(m.ngay) || (prev && ymdCell_(prev['Ngay'])) || '',
        gioBatDau: hmCell_(m.gioBatDau) || (prev && hmCell_(prev['Gio_BatDau'])) || '',
        gioKetThuc: hmCell_(m.gioKetThuc) || (prev && hmCell_(prev['Gio_KetThuc'])) || '',
        loai: String(m.loai || (prev && prev['Loai']) || 'Họp').trim(),
        diaDiem: String(m.diaDiem || (prev && prev['DiaDiem']) || '').trim(),
        thanhPhan: prev ? (prev['ThanhPhan_MaTV'] || '') : String(m.thanhPhan || ''),
        trangThaiHop: prev ? (prev['TrangThai_Hop'] || 'Dự kiến') : (m.trangThaiHop || 'Dự kiến'),
        maXN: prev ? (prev['MaXN_KetLuan'] || '') : '',
      };
    });

    // Cuộc họp đã xóa (Hủy) không có trên War Room nên dữ liệu nạp lên cũng không có: giữ lại dòng để còn khôi phục được và không cấp trùng mã họp
    var coTrongFile = {};
    mergedMeetings.forEach(function (m) { if (m.maHop) coTrongFile[m.maHop] = true; });
    read_(SH.WEEKLY_MEETINGS).forEach(function (m) {
      if (m['TrangThai_Hop'] !== 'Hủy' || !m['MaHop'] || coTrongFile[m['MaHop']]) return;
      mergedMeetings.push({ timeLabel: m['Time_Label'], wbsLink: m['WBS_Link'], sessionTitle: m['Session_Title'], pic: m['PIC'], supportUnits: m['Support_Units'],
        deliverableGoal: m['Deliverable_Goal'], accent: m['Accent'] || 'gold', maHop: m['MaHop'], maTB: m['MaTB'], ngay: ymdCell_(m['Ngay']), gioBatDau: hmCell_(m['Gio_BatDau']),
        gioKetThuc: hmCell_(m['Gio_KetThuc']), loai: m['Loai'], diaDiem: m['DiaDiem'], thanhPhan: m['ThanhPhan_MaTV'], trangThaiHop: 'Hủy', maXN: m['MaXN_KetLuan'] });
    });

    writeGanttSheets_({
      config: payload.config || {},
      holidays: payload.holidays || [],
      blocksRef: payload.blocksRef || [],
      meetings: mergedMeetings,
      items: mergedItems,
    });

    var cfg = cfg_();
    if (cfg['FORM_CAP_NHAT_ID'] && cfg['FORM_LICH_ID'] && cfg['FORM_KET_LUAN_ID']) {
      refreshFormChoices();
    }
    var updatedAt = cfg['PUBLIC_SHEET_ID'] ? publishPublic() : Core.formatVN(new Date());
    return { items: mergedItems.length, meetings: mergedMeetings.length, updatedAt: updatedAt };
  } finally {
    lock.releaseLock();
  }
}

function clearTabToHeader_(def) {
  var sh = sheet_(def);
  sh.clear();
  if (def.head && def.head.length) {
    sh.getRange(1, 1, 1, def.head.length).setValues([def.head]).setFontWeight('bold').setBackground('#f5efe0').setWrap(true);
    sh.setFrozenRows(1);
  }
}

/**
 * Xóa sạch dữ liệu kế hoạch trên 5 tab Gantt + dữ liệu điểm danh/kết luận cũ (DiemDanh, KetLuan)
 * để chuẩn bị nạp file Excel mới; giữ nguyên DM_TieuBan, DM_ThanhVien, CauHinh, LoaiXN và webAppUrl trên Public.
 */
function clearGanttData() {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    clearTabToHeader_(SH.GANTT_DB);
    clearTabToHeader_(SH.WEEKLY_MEETINGS);
    clearTabToHeader_(SH.BLOCKS_REF);
    clearTabToHeader_(SH.CONFIG_META);
    clearTabToHeader_(SH.DIEM_DANH);
    clearTabToHeader_(SH.KET_LUAN);
    writeSummaryDashboard_([], [], [], {}, [], '', 11, []);
    formats_();

    var cfg = cfg_();
    if (cfg['FORM_CAP_NHAT_ID'] && cfg['FORM_LICH_ID'] && cfg['FORM_KET_LUAN_ID']) {
      refreshFormChoices();
    }
    var publicUpdated = false;
    var updatedAt = '';
    if (cfg['PUBLIC_SHEET_ID']) {
      updatedAt = publishPublic();
      publicUpdated = true;
    }
    var summary = { cleared: true, publicUpdated: publicUpdated, updatedAt: updatedAt };
    var msg = 'Đã xóa sạch dữ liệu 5 tab Gantt, DiemDanh và KetLuan (giữ nguyên DM_TieuBan, DM_ThanhVien, CauHinh, LoaiXN).' +
      (publicUpdated ? '\nĐã đồng bộ trạng thái trống lên file Public (giữ nguyên webAppUrl để nạp Excel mới).' : '');
    Logger.log(msg);
    try { SpreadsheetApp.getUi().alert(msg); } catch (e) { /* chạy không có UI */ }
    return summary;
  } finally {
    lock.releaseLock();
  }
}

function menuApplyValidations() {
  formats_();
  try { SpreadsheetApp.getUi().alert('Đã cài đặt lại đầy đủ ô chọn (Dropdown) và định dạng trên các tab.'); } catch (e) { /* no UI */ }
}

// ───────────────────────── menu ─────────────────────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Quản lý tiến độ SCP')
    .addItem('Soạn email xác nhận (mới + nhắc)', 'showComposer')
    .addItem('Tạo yêu cầu xác nhận cho đầu việc đang chọn', 'menuTaoXacNhanDauViec')
    .addItem('Hủy và tạo phiên bản mới cho mã XN đang chọn', 'menuPhienBanMoi')
    .addItem('Ghi nhận xác nhận qua email (Cách 3) cho dòng đang chọn', 'menuGhiNhanEmail')
    .addSeparator()
    .addItem('Nạp file .xlsx Gantt offline', 'showGanttImport')
    .addItem('Xóa dữ liệu Gantt để nạp Excel mới', 'clearGanttData')
    .addItem('Xóa việc cũ & nạp mẫu chuẩn v4', 'replaceWithV4Template')
    .addItem('Cài đặt lại ô chọn (Dropdown)', 'menuApplyValidations')
    .addSeparator()
    .addItem('Soạn Tin nhanh hôm nay', 'menuTinNhanh')
    .addItem('Soạn Lịch tuần tới', 'menuLichTuan')
    .addItem('Soạn Bản tin tuần (toàn ban)', 'menuBanTinTuan')
    .addItem('Soạn Báo cáo tuần Ban Triển khai', 'menuBaoCaoBTK')
    .addItem('Báo cáo từng tiểu ban (tuần / công việc)', 'menuBaoCaoTB')
    .addSeparator()
    .addItem('Cập nhật dashboard & Gantt ngay', 'hourlyJob')
    .addItem('Bật / tắt chế độ demo (không cần mã)', 'menuCheDoDemo')
    .addItem('Tính điểm đóng góp tuần này', 'weeklyScore')
    .addItem('Làm mới danh sách chọn trong Form', 'refreshFormChoices')
    .addSeparator()
    .addItem('Chọn người báo cáo cho từng tiểu ban', 'menuNguoiBaoCao')
    .addItem('Mã cập nhật tiểu ban (phiếu Excel cả tiểu ban)', 'menuMaTieuBan')
    .addItem('Link phiếu Excel cập nhật tuần (từng người)', 'menuLinkPhieu')
    .addItem('Soạn email Việc cần làm (tổng hợp mọi người)', 'menuViecCanLam')
    .addItem('Tải bản nháp Outlook (.eml) cho mọi email cần gửi', 'menuHopThuOutlook')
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
  if (s.getName() !== SH.GANTT_DB.name) return ui.alert('Hãy chọn một dòng đầu việc (Row_Type = task) trong tab Gantt_Database.');
  var row = s.getActiveRange().getRow();
  var dv = read_(SH.GANTT_DB).filter(function (r) { return r._row === row && r['Row_Type'] === 'task'; })[0];
  if (!dv) return ui.alert('Dòng đang chọn không phải đầu việc (Row_Type = task).');
  var resp = ui.prompt('Loại xác nhận', 'Nhập YCNV (Yêu cầu nghiệp vụ) hoặc NTSP (Nghiệm thu sản phẩm):', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var loai = resp.getResponseText().trim().toUpperCase();
  var ma = xnChoDauViec_(dv, loai);
  ui.alert('Đã tạo ' + ma + '. Mở menu Quản lý tiến độ SCP → Soạn email xác nhận để gửi.');
}
function xnChoDauViec_(dv, loai) {
  var tt = truongTB_(dv['MaTB']);
  var ten = loai === 'NTSP' ? 'Nghiệm thu: ' : 'Yêu cầu: ';
  var hanDate = dueAtEndOfDay_(dv['End_Date']);
  var nd = 'Đầu việc ' + dv['WBS'] + ' – ' + dv['Task_Name'] + '\nSản phẩm yêu cầu: ' + (dv['Deliverable'] || '—') +
    (dv['Link_SanPham'] ? '\nLink sản phẩm: ' + dv['Link_SanPham'] : '') + (hanDate ? '\nHạn hoàn thành: ' + Utilities.formatDate(hanDate, TZ, 'dd/MM/yyyy') : '');
  var ma = createXN_({ loai: loai, doiTuong: dv['WBS'], tieuDe: ten + dv['Task_Name'], noiDung: nd, nguoi: tt });
  set_(SH.GANTT_DB, dv._row, { MaXN: ma });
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
  var u = e && e.parameter && e.parameter.u;
  if (u && e.parameter.tai) return phieuKetQua_(String(u), 'tai');
  if (e && e.parameter && e.parameter.tb) return tbPage_();
  if (u) return phieuPage_(String(u));
  var t = e && e.parameter && e.parameter.t;
  var tpl = HtmlService.createTemplateFromFile('Confirm');
  t = /^[0-9a-f]{32}$/.test(String(t || '')) ? String(t) : (t ? 'x' : '');
  tpl.token = t;
  tpl.vm = JSON.stringify(t ? viewModel_(t) : { state: 'none' }).replace(/</g, '\\u003c');
  return tpl.evaluate().setTitle('SCP – Xác nhận').addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}
function safeEqual_(a, b) {
  var s1 = String(a || ''), s2 = String(b || '');
  var diff = s1.length ^ s2.length;
  var len = Math.max(s1.length, s2.length);
  for (var i = 0; i < len; i++) {
    diff |= (s1.charCodeAt(i) || 0) ^ (s2.charCodeAt(i) || 0);
  }
  return diff === 0 && s1.length > 0;
}
function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
/**
 * Nhận dữ liệu Gantt từ trang web War Room (/gantt/) qua HTTP POST (Content-Type: text/plain).
 * Xác thực bằng mã bí mật GANTT_SYNC_KEY lưu riêng trong tab CauHinh (tuyệt đối không xuất ra Public).
 */
function doPost(e) {
  var p = e && e.parameter;
  if (p && p.action === 'nopPhieu' && p.u) return phieuKetQua_(String(p.u), 'nop', String(p.b64 || ''));
  if (p && p.action === 'nopPhieuTB') return tbKetQua_(String(p.ma || ''), String(p.maTV || ''), String(p.b64 || ''));
  try {
    var raw = e && e.postData && e.postData.contents ? String(e.postData.contents) : '';
    if (!raw) return jsonOut_({ ok: false, error: 'Thiếu nội dung JSON gửi lên.' });
    var body;
    try {
      body = JSON.parse(raw);
    } catch (parseErr) {
      return jsonOut_({ ok: false, error: 'Dữ liệu gửi lên không phải JSON hợp lệ.' });
    }
    if (body && Object.prototype.hasOwnProperty.call(CAP_NHAT_API, body.action)) return jsonOut_(CAP_NHAT_API[body.action](body));
    if (!body || body.action !== 'syncGantt') {
      return jsonOut_({ ok: false, error: 'Hành động không được hỗ trợ.' });
    }
    var cfg = cfg_(), demo = demoBat_(cfg);
    var expectedKey = String(cfg['GANTT_SYNC_KEY'] || '').trim();
    if (!demo && !expectedKey) {
      return jsonOut_({ ok: false, error: 'Chưa thiết lập GANTT_SYNC_KEY trong tab CauHinh của Google Sheet.' });
    }
    var providedKey = String(body.syncKey || '').trim();
    if (!demo && !safeEqual_(providedKey, expectedKey)) {
      return jsonOut_({ ok: false, error: 'Mã đồng bộ (GANTT_SYNC_KEY) không chính xác.' });
    }
    if (!body.dataset || !Array.isArray(body.dataset.items) || !body.dataset.items.length) {
      return jsonOut_({ ok: false, error: 'Dữ liệu đồng bộ thiếu danh sách hạng mục Gantt_Database.' });
    }
    var res = importGanttPayload(body.dataset);
    return jsonOut_({ ok: true, items: res.items, meetings: res.meetings, updatedAt: res.updatedAt });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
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
/** Ghi kết quả + hiệu ứng nghiệp vụ (nghiệm thu đầu việc trên Gantt_Database). */
function applyResult_(x, trangThai, kenh, yKien) {
  var at = trangThai === Core.ST.MAC_NHIEN || trangThai === Core.ST.CHUYEN ? asDate_(x['Hạn']) : new Date();
  set_(SH.XAC_NHAN, x._row, { 'Trạng thái': trangThai, 'Kết quả lúc': at, 'Kênh': kenh, 'Ý kiến': yKien || '' });
  if (x['Loại'] !== 'NTSP') return;
  var dv = read_(SH.GANTT_DB).filter(function (r) { return r['Row_Type'] === 'task' && String(r['WBS']) === String(x['Đối tượng']); })[0];
  if (!dv) return;
  var group = read_(SH.XAC_NHAN).filter(function (r) { return r['Mã XN'] === x['Mã XN'] && r['Trạng thái'] !== Core.ST.HUY; });
  if (trangThai === Core.ST.KHONG) {
    // Không đạt nghiệm thu: quay lại Đang làm, tiến độ < 100% để giữ cặp Hoàn thành ⇔ 100%
    set_(SH.GANTT_DB, dv._row, { NghiemThu: 'Làm lại', TrangThai: 'Đang làm', Pct_HoanThanh: Math.min(99, normalizePct_(dv['Pct_HoanThanh']) || 99), Ngay_HoanThanh: '' });
  } else if (group.every(function (r) { return r['Trạng thái'] === Core.ST.DONG_Y || r['Trạng thái'] === Core.ST.MAC_NHIEN; })) {
    set_(SH.GANTT_DB, dv._row, {
      NghiemThu: dv['NghiemThu'] === 'Làm lại' ? 'Làm lại' : 'Đạt lần đầu',
      TrangThai: 'Hoàn thành',
      Pct_HoanThanh: 100,
      Ngay_HoanThanh: dv['Ngay_HoanThanh'] || new Date(),
    });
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
  // Đầu việc/thành viên mới thêm trực tiếp trên Sheet xuất hiện trong Form trong vòng 1 giờ (không cần bấm menu)
  try {
    var c = cfg_();
    if (c['FORM_CAP_NHAT_ID'] && c['FORM_LICH_ID'] && c['FORM_KET_LUAN_ID']) refreshFormChoices();
  } catch (err) { Logger.log('refreshFormChoices lỗi: ' + err.message); }
  try { hopThuTuDong_(); } catch (err) { Logger.log('Hộp thư Outlook lỗi: ' + err.message); }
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
  var shG = sheet_(SH.GANTT_DB);
  var gLast = shG.getLastRow();
  var pctFmts = gLast >= 2 ? shG.getRange(2, 28, gLast - 1, 1).getNumberFormats() : [];
  var rawGantt = read_(SH.GANTT_DB);
  var allForRollup = rawGantt.map(function (r, idx) {
    var fm = pctFmts[idx] ? pctFmts[idx][0] : '';
    return {
      wbs: String(r['WBS'] || '').trim(),
      parent: String(r['Parent'] || '').trim(),
      type: String(r['Row_Type'] || 'task').trim().toLowerCase() === 'phase' ? 'phase' : 'task',
      trangThai: r['TrangThai'] || 'Chưa bắt đầu',
      pct: normalizePct_(r['Pct_HoanThanh'], fm),
      _raw: r,
    };
  });
  Core.rollupHierarchyProgress(allForRollup);
  var rollupByWbs = {};
  allForRollup.forEach(function (x) { if (x.wbs) rollupByWbs[x.wbs] = x; });
  var dauViec = allForRollup.filter(function (x) { return x.type === 'task'; }).map(function (x) {
    var r = x._raw;
    return {
      ma: x.wbs,
      parent: x.parent,
      isSummary: Boolean(x._hasChildren),
      ten: r['Task_Name'],
      cauPhan: r['CauPhan'] || 'Chung',
      maTB: r['MaTB'] || '',
      phuTrach: r['PhuTrach_MaTV'] || '',
      han: dueAtEndOfDay_(r['End_Date']),
      trangThai: x.effTrangThai || r['TrangThai'] || 'Chưa bắt đầu',
      pct: x.effPct,
      xongLuc: asDate_(r['Ngay_HoanThanh']),
      maXN: r['MaXN'] || '',
      nghiemThu: r['NghiemThu'] || '',
    };
  });
  var tbDT = {};
  read_(SH.WEEKLY_MEETINGS).forEach(function (h) { if (h['MaHop']) tbDT[h['MaHop']] = h['MaTB']; });
  dauViec.forEach(function (v) { tbDT[v.ma] = v.maTB; });
  var xacNhan = read_(SH.XAC_NHAN).map(function (r) {
    var m = byMa[r['Mã TV xác nhận']] || {};
    return { ma: r['Mã XN'], loai: r['Loại'], tieuDe: r['Tiêu đề'], maTV: r['Mã TV xác nhận'], hoTen: m.hoTen || r['Email'], email: r['Email'], token: r['Token'],
      maTB: m.maTB || '', maTBDT: tbDT[r['Đối tượng']] || '', trangThai: r['Trạng thái'], han: asDate_(r['Hạn']), ketQuaLuc: asDate_(r['Kết quả lúc']), kenh: r['Kênh'] };
  });
  return { cfg: { hopThuChung: cfg['HOP_THU_CHUNG'], dashboardUrl: cfg['DASHBOARD_URL'], ganttUrl: cfg['GANTT_URL'] }, tieuBan: tb, thanhVien: mem, dauViec: dauViec, xacNhan: xacNhan, lich: lich_(), _rollupByWbs: rollupByWbs };
}
function lich_() {
  return read_(SH.WEEKLY_MEETINGS).filter(function (h) {
    return h['TrangThai_Hop'] !== 'Hủy' && ymdCell_(h['Ngay']);
  }).map(function (h) {
    return {
      ngay: ymdCell_(h['Ngay']),
      gio: hmCell_(h['Gio_BatDau']),
      noiDung: h['Session_Title'],
      maTB: h['MaTB'] || '',
      loai: h['Loai'] || 'Họp',
      diaDiem: h['DiaDiem'] || '',
      nguon: h['MaHop'] || '',
    };
  });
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
  read_(SH.WEEKLY_MEETINGS).forEach(function (h) { if (h['MaHop']) hopNgay[h['MaHop']] = ymdCell_(h['Ngay']); });
  var dd = read_(SH.DIEM_DANH);
  var gss = dongGopSs_();
  var cd = gss.getSheetByName('GhiNhanChuDong');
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

  // Hạn cập nhật tuần: 14:00 thứ Sáu. Ai đang phụ trách đầu việc chưa xong (trực tiếp, hoặc là đầu mối của tiểu ban
  // phụ trách theo kiểu "Tiểu ban") có 1 hạn mục; nộp Form "Cập nhật tuần" trước hạn = đúng hạn.
  var hanTuan = Core.atLocal(Reports.ymdAdd(mon, 4), gioHanTuan_(cfg));
  var nguoiCapNhat = nguoiCapNhatFn_(d.thanhVien);
  var loaiPT = {};
  read_(SH.GANTT_DB).forEach(function (r) { loaiPT[String(r['WBS'] || '').trim()] = r['Loai_PhuTrach']; });
  var phaiCapNhat = {};
  d.dauViec.forEach(function (v) {
    if (v.isSummary || v.trangThai === 'Hoàn thành') return;
    nguoiCapNhat({ owners: v.phuTrach, maTB: v.maTB, loai: loaiPT[v.ma] }, true).forEach(function (ma) { phaiCapNhat[ma] = true; });
  });
  var nopTuan = {};
  read_(SH.CAP_NHAT).forEach(function (r) {
    var t = asDate_(r['Thời điểm']);
    if (!t || t.getTime() < start.getTime() || t.getTime() > end.getTime()) return;
    if (!nopTuan[r['Mã TV']] || t.getTime() < nopTuan[r['Mã TV']].getTime()) nopTuan[r['Mã TV']] = t;
  });

  var rows = d.thanhVien.filter(function (m) { return m.active; }).map(function (m) {
    var diemDanh = dd.filter(function (x) { return x['Mã TV'] === m.ma && hopNgay[x['Mã họp']] >= mon && hopNgay[x['Mã họp']] <= today; }).map(function (x) { return x['Tình trạng']; });
    var hanMuc = d.dauViec.filter(function (v) { return !v.isSummary && v.phuTrach === m.ma && inP(v.han); }).map(function (v) { return { hanLuc: v.han, xongLuc: v.xongLuc }; })
      .concat(d.xacNhan.filter(function (x) { return x.maTV === m.ma && inP(x.han) && x.trangThai !== Core.ST.HUY; })
        .map(function (x) { return { hanLuc: x.han, xongLuc: (x.kenh === Core.KENH_SLA) ? null : x.ketQuaLuc }; }));
    if (phaiCapNhat[m.ma] && phaiNhapLieu_(m) && inP(hanTuan)) hanMuc.push({ hanLuc: hanTuan, xongLuc: nopTuan[m.ma] || null });
    var nghiemThu = d.dauViec.filter(function (v) { return !v.isSummary && v.phuTrach === m.ma && inP(v.xongLuc) && v.nghiemThu; }).map(function (v) { return v.nghiemThu; });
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

// ───────────────────────── xuất dữ liệu Public thống nhất (Dashboard + Gantt) ─────────────────────────
function publishPublic() {
  var id = cfg_()['PUBLIC_SHEET_ID'];
  if (!id) throw new Error('Chưa có file Public. Hãy chạy setup().');
  var d = reportData_();
  var hopTB = {};
  read_(SH.WEEKLY_MEETINGS).forEach(function (h) { if (h['MaHop']) hopTB[h['MaHop']] = h['MaTB']; });
  d.diemDanhTB = read_(SH.DIEM_DANH).map(function (x) { return { maTB: hopTB[x['Mã họp']], tinhTrang: x['Tình trạng'] }; });
  var snap = Core.publicSnapshot(d, new Date());

  var tbName = {};
  d.tieuBan.forEach(function (t) { tbName[t.ma] = t.ten; });
  var dvSnapByMa = {};
  snap.dauViec.forEach(function (v) { dvSnapByMa[v.ma] = v; });
  var rollupByWbs = d._rollupByWbs || {};

  var pss = SpreadsheetApp.openById(id);
  var put = function (name, head, rows) {
    var s = pss.getSheetByName(name) || pss.insertSheet(name);
    s.clear();
    var all = [head].concat(rows);
    s.getRange(1, 1, all.length, head.length).setNumberFormat('@').setValues(all.map(function (r) { return r.map(function (c) { return c == null ? '' : String(c); }); }));
  };

  // 1. P_TongQuan (chỉ xuất webAppUrl công khai để /gantt/ gọi đồng bộ; tuyệt đối KHÔNG xuất GANTT_SYNC_KEY)
  var tqRows = [
    ['capNhatLuc', snap.tongQuan.capNhatLuc],
    ['duAn', 'Sun Construction Platform (SCP)'],
    ['tongTienDo', String(snap.tongQuan.tongTienDo != null ? snap.tongQuan.tongTienDo : 0)],
  ];
  var wUrl = webUrl_();
  if (wUrl) tqRows.push(['webAppUrl', wUrl]);
  if (demoBat_()) tqRows.push(['cheDoDemo', '1']); // trang web bỏ màn hình nhập mã
  put('P_TongQuan', ['Khóa', 'Giá trị'], tqRows);

  // 2. P_Gantt_Database (đọc chung cho cả Dashboard và Gantt — tuyệt đối không chứa mã TV/email/tên cá nhân/link nội bộ)
  var shG = sheet_(SH.GANTT_DB);
  var gLast = shG.getLastRow();
  var gVals = gLast >= 2 ? shG.getRange(2, 1, gLast - 1, SH.GANTT_DB.head.length).getValues() : [];
  var gForms = gLast >= 2 ? shG.getRange(2, 1, gLast - 1, SH.GANTT_DB.head.length).getFormulas() : [];
  var gPctFmts = gLast >= 2 ? shG.getRange(2, 28, gLast - 1, 1).getNumberFormats() : [];
  var pGanttHead = [
    'Period', 'WBS', 'Parent', 'Row_Type', 'Task_Name', 'PIC', 'Support_Units',
    'Deliverable', 'Focus_Blocks', 'Compartment', 'Layers_Scope',
    'Start_Day', 'End_Day', 'Duration_Days', 'Start_Date', 'End_Date',
    'Mode', 'Priority', 'Deps', 'Milestone_Label', 'Show_Gate_Line',
    'Alignment_Notes', 'Validation_Warning',
    'Auto_Rollup', 'Start_Date_Override', 'End_Date_Override',
    'CauPhan', 'MaTB', 'TieuBan', 'TrangThai', 'Pct_HoanThanh', 'QuaHan', 'MaXN', 'Is_Summary', 'BaoCao_Tuan',
  ];
  var pGanttRows = [];
  for (var gi = 0; gi < gVals.length; gi++) {
    var row = gVals[gi];
    var fRow = gForms[gi] || [];
    var wbs = String(row[1] == null ? '' : row[1]).trim();
    if (!wbs) continue;
    var isPhase = String(row[3] || '').trim().toLowerCase() === 'phase';
    var startIso = ymdCell_(row[14]);
    var endIso = ymdCell_(row[15]);
    var hasStartFormula = Boolean(fRow[11] && String(fRow[11]).charAt(0) === '=');
    var hasSDateFormula = Boolean(fRow[14] && String(fRow[14]).charAt(0) === '=');
    var hasEDateFormula = Boolean(fRow[15] && String(fRow[15]).charAt(0) === '=');
    var autoRollup = isPhase && hasStartFormula ? 'Có' : 'Không';
    var sDateOv = (!hasSDateFormula && startIso) ? startIso : '';
    var eDateOv = (!hasEDateFormula && endIso) ? endIso : '';
    var maTB = String(row[24] || '').trim();
    var dvSnap = dvSnapByMa[wbs] || null;
    var rInfo = rollupByWbs[wbs] || null;
    var isSummary = Boolean(rInfo && rInfo._hasChildren);
    var outStatus = (rInfo && (isPhase || isSummary)) ? (rInfo.effTrangThai || 'Chưa bắt đầu') : (row[26] || 'Chưa bắt đầu');
    var outPct = (rInfo && (isPhase || isSummary)) ? rInfo.effPct : (dvSnap ? dvSnap.pct : normalizePct_(row[27], gPctFmts[gi] ? gPctFmts[gi][0] : ''));
    pGanttRows.push([
      row[0], wbs, row[2], row[3], row[4], row[5], row[6],
      row[7], row[8], row[9], row[10],
      row[11], row[12], row[13], startIso, endIso,
      row[16], row[17], row[18], row[19], row[20],
      row[21], row[22],
      autoRollup, sDateOv, eDateOv,
      row[23] || (isPhase ? 'Chung' : ''), maTB, tbName[maTB] || maTB,
      outStatus,
      outPct,
      dvSnap ? dvSnap.quaHan : 'Không',
      row[31] || '',
      isSummary ? 'Có' : 'Không',
      String(row[SH.GANTT_DB.head.indexOf('BaoCao_Tuan')] || ''),
    ]);
  }
  put('P_Gantt_Database', pGanttHead, pGanttRows);

  // 3. P_Weekly_Meetings (không chứa ThanhPhan_MaTV)
  var pMeetHead = [
    'Time_Label', 'WBS_Link', 'Session_Title', 'PIC', 'Support_Units',
    'Deliverable_Goal', 'Accent',
    'MaHop', 'Ngay', 'Gio_BatDau', 'MaTB', 'TieuBan', 'Loai', 'DiaDiem',
  ];
  var pMeetRows = read_(SH.WEEKLY_MEETINGS)
    .filter(function (m) { return m['TrangThai_Hop'] !== 'Hủy'; })
    .map(function (m) {
      var maTB = String(m['MaTB'] || '').trim();
      return [
        m['Time_Label'], m['WBS_Link'], m['Session_Title'], m['PIC'], m['Support_Units'],
        m['Deliverable_Goal'], m['Accent'],
        m['MaHop'], ymdCell_(m['Ngay']), hmCell_(m['Gio_BatDau']), maTB, tbName[maTB] || maTB,
        m['Loai'] || 'Họp', m['DiaDiem'] || '',
      ];
    });
  put('P_Weekly_Meetings', pMeetHead, pMeetRows);

  // 4. P_Prioritized_Blocks_Ref
  put('P_Prioritized_Blocks_Ref', SH.BLOCKS_REF.head, read_(SH.BLOCKS_REF).map(function (b) {
    return [b['Rank'], b['Block'], b['Group_Tone'], b['Owner'], b['Wave'], b['Steps'], b['Layers']];
  }));

  // 5. P_Config_Metadata
  put('P_Config_Metadata', ['Key', 'Value', 'Description', 'Holiday_Date', 'Holiday_Name', 'Notes'],
    read_(SH.CONFIG_META).map(function (r) {
      var k = String(r['Key'] || '').trim();
      var v = k === 'Default_Start_Date' ? ymdCell_(r['Value']) : r['Value'];
      return [k, v, r['Description'], ymdCell_(r['Holiday_Date']), r['Holiday_Name'], r['Notes']];
    }));

  // 6. P_XacNhan
  put('P_XacNhan', ['ma', 'loai', 'tieuDe', 'maTB', 'tieuBan', 'han', 'tinhTrang'],
    snap.xacNhan.map(function (x) { return [x.ma, x.loai, x.tieuDe, x.maTB, x.tieuBan, x.han, x.tinhTrang]; }));

  // 7. P_TieuBan
  put('P_TieuBan', ['ma', 'ten', 'cauPhan', 'soDV', 'hoanThanh', 'quaHan', 'pctTB', 'xnCho', 'tyLeDuHop'],
    snap.tieuBan.map(function (t) { return [t.ma, t.ten, t.cauPhan, t.soDV, t.hoanThanh, t.quaHan, t.pctTB, t.xnCho, t.tyLeDuHop]; }));

  // Xóa các tab Public cũ (P_DauViec, P_Lich) nếu còn sót từ phiên bản trước để giữ đúng 1 bộ Public thống nhất
  ['P_DauViec', 'P_Lich'].forEach(function (legacyName) {
    var oldSheet = pss.getSheetByName(legacyName);
    if (oldSheet && pss.getSheets().length > 1) pss.deleteSheet(oldSheet);
  });

  return snap.tongQuan.capNhatLuc;
}

/**
 * Trigger cài đặt (onEdit): tự đồng bộ Trạng thái <-> % hoàn thành, tự điền Cấu phần theo Tiểu ban,
 * và cập nhật tức thì file Public cho Dashboard & Gantt ngay khi PM sửa trên Google Sheet.
 */
function onSheetEditHandler(e) {
  if (!e || !e.range) return;
  var sh = e.range.getSheet();
  var tab = sh.getName();
  var watched = {};
  watched[SH.GANTT_DB.name] = 1;
  watched[SH.WEEKLY_MEETINGS.name] = 1;
  watched[SH.TIEU_BAN.name] = 1;
  watched[SH.CONFIG_META.name] = 1;
  if (tab === SH.CAU_HINH.name && String(sh.getRange(e.range.getRow(), 1, 1, 1).getValues()[0][0]).trim() === 'CHE_DO_DEMO') watched[tab] = 1;
  if (!watched[tab]) return;

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (tab === SH.GANTT_DB.name && e.range.getRow() >= 2) {
      var row = e.range.getRow();
      var col = e.range.getColumn();
      var rt = String(sh.getRange(row, 4, 1, 1).getValues()[0][0] || '').trim().toLowerCase();
      if (rt === 'task') {
        var colMaTB = SH.GANTT_DB.head.indexOf('MaTB') + 1;
        var colCauPhan = SH.GANTT_DB.head.indexOf('CauPhan') + 1;
        var colTrangThai = SH.GANTT_DB.head.indexOf('TrangThai') + 1;
        var colPct = SH.GANTT_DB.head.indexOf('Pct_HoanThanh') + 1;
        var colNgayHT = SH.GANTT_DB.head.indexOf('Ngay_HoanThanh') + 1;

        if (col === colTrangThai) {
          var st = String(sh.getRange(row, colTrangThai, 1, 1).getValues()[0][0] || '').trim();
          var curPct = normalizePct_(sh.getRange(row, colPct, 1, 1).getValues()[0][0], sh.getRange(row, colPct, 1, 1).getNumberFormat());
          if (st === 'Hoàn thành') {
            sh.getRange(row, colPct, 1, 1).setValue(100);
            if (!sh.getRange(row, colNgayHT, 1, 1).getValues()[0][0]) sh.getRange(row, colNgayHT, 1, 1).setValue(new Date());
          } else if (st === 'Chưa bắt đầu' && curPct !== 0) {
            sh.getRange(row, colPct, 1, 1).setValue(0);
          } else if (curPct >= 100) {
            // Rời trạng thái Hoàn thành thì tiến độ không còn 100% (giữ cặp Hoàn thành ⇔ 100%)
            sh.getRange(row, colPct, 1, 1).setValue(99);
          }
        } else if (col === colPct) {
          var pctCell = sh.getRange(row, colPct, 1, 1);
          var pctVal = normalizePct_(pctCell.getValues()[0][0], pctCell.getNumberFormat());
          pctCell.setValue(pctVal);
          var curSt = String(sh.getRange(row, colTrangThai, 1, 1).getValues()[0][0] || '').trim();
          if (pctVal >= 100 && curSt !== 'Hoàn thành') {
            sh.getRange(row, colTrangThai, 1, 1).setValue('Hoàn thành');
            if (!sh.getRange(row, colNgayHT, 1, 1).getValues()[0][0]) sh.getRange(row, colNgayHT, 1, 1).setValue(new Date());
          } else if (pctVal > 0 && pctVal < 100 && (!curSt || curSt === 'Chưa bắt đầu' || curSt === 'Hoàn thành')) {
            sh.getRange(row, colTrangThai, 1, 1).setValue('Đang làm');
          } else if (pctVal === 0 && curSt === 'Hoàn thành') {
            sh.getRange(row, colTrangThai, 1, 1).setValue('Chưa bắt đầu');
          }
        } else if (col === colMaTB) {
          var maTB = String(sh.getRange(row, colMaTB, 1, 1).getValues()[0][0] || '').trim();
          var curCp = String(sh.getRange(row, colCauPhan, 1, 1).getValues()[0][0] || '').trim();
          var tbCp = tbCauPhanMap_()[maTB];
          if (tbCp && Core.CANONICAL_CAU_PHAN.indexOf(tbCp) >= 0 && (!curCp || curCp === 'Chung')) {
            sh.getRange(row, colCauPhan, 1, 1).setValue(tbCp);
          }
        }
      }
    }
    if (cfg_()['PUBLIC_SHEET_ID']) {
      publishPublic();
    }
  } finally {
    lock.releaseLock();
  }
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
  ghiCapNhat_({ maTV: code(g('Họ tên')), maDV: code(g('Đầu việc')), tt: g('Trạng thái'), pct: g('% hoàn thành'), link: g('Link sản phẩm'),
    viec: g('Việc đã làm trong tuần') || g('Việc đã làm hôm nay'), vuong: g('Vướng mắc / đề xuất'), dongGop: g('Đóng góp thêm ngoài việc được giao'),
    buoc: g('Bước tiếp theo'), ngay: g('Ngày dự kiến xong'), rui: g('Mức rủi ro') });
}
/**
 * Ghi 1 bản cập nhật đầu việc (dùng chung cho Form và phiếu Excel): thêm dòng CapNhatNgay, cập nhật Gantt_Database,
 * "Hoàn thành" → Hoàn thành 100% ngay + tự tạo yêu cầu nghiệm thu NTSP (nghiệm thu theo dõi riêng).
 */
function ghiCapNhat_(u) {
  var maTV = u.maTV, maDV = u.maDV, tt = u.tt || '', pct = u.pct == null ? '' : u.pct;
  if (/^Hoàn thành/.test(tt)) pct = 100; // báo hoàn thành thì tiến độ là 100%
  var ngay = ymdCell_(u.ngay);
  append_(SH.CAP_NHAT, [{ 'Thời điểm': new Date(), 'Mã TV': maTV, 'Mã ĐV': maDV, 'Trạng thái': tt, '% hoàn thành': pct, 'Link sản phẩm': u.link || '',
    'Việc đã làm': u.viec || '', 'Vướng mắc': u.vuong || '', 'Đóng góp thêm': u.dongGop || '',
    'Bước tiếp theo': u.buoc || '', 'Ngày dự kiến xong': ngay, 'Mức rủi ro': u.rui || '' }]);
  var dv = read_(SH.GANTT_DB).filter(function (r) { return r['Row_Type'] === 'task' && String(r['WBS']) === String(maDV); })[0];
  if (!dv) return;
  var patch = {};
  if (tt) patch['TrangThai'] = tt;
  if (pct !== '' && !isNaN(Number(pct))) patch['Pct_HoanThanh'] = Math.max(0, Math.min(100, Number(pct)));
  if (u.link) patch['Link_SanPham'] = u.link;
  if (u.buoc) patch['BuocTiepTheo'] = u.buoc;
  if (ngay) patch['NgayDuKienXong'] = ngay;
  if (MUC_RUI_RO.indexOf(u.rui) >= 0) patch['MucRuiRo'] = u.rui;
  patch['CapNhatLuc'] = new Date();
  patch['BaoCao_Tuan'] = 'Đã nhận'; // có cập nhật của người phụ trách → đã nhận báo cáo tuần
  // Cặp Hoàn thành ⇔ 100%: báo Hoàn thành (hoặc gõ 100%) là Hoàn thành ngay; dưới 100% thì không để Hoàn thành
  var paired = Core.pairStatusPct(patch['TrangThai'] || dv['TrangThai'], patch['Pct_HoanThanh'] !== undefined ? patch['Pct_HoanThanh'] : dv['Pct_HoanThanh']);
  if (patch['TrangThai'] || patch['Pct_HoanThanh'] !== undefined || /^Chờ nghiệm thu/.test(String(dv['TrangThai'] || ''))) {
    patch['TrangThai'] = paired.trangThai;
    patch['Pct_HoanThanh'] = paired.pct;
  }
  tt = paired.trangThai;
  if (tt === 'Hoàn thành' && !dv['Ngay_HoanThanh']) patch['Ngay_HoanThanh'] = new Date();
  set_(SH.GANTT_DB, dv._row, patch);
  var baoXong = /^Hoàn thành/.test(String(u.tt || '')) || (pct !== '' && Number(pct) >= 100);
  if (tt === 'Hoàn thành' && baoXong) {
    var open = read_(SH.XAC_NHAN).some(function (x) { return x['Loại'] === 'NTSP' && String(x['Đối tượng']) === String(maDV) && (x['Trạng thái'] === Core.ST.CHUA_GUI || x['Trạng thái'] === Core.ST.CHO); });
    if (!open) {
      try {
        var latestDv = read_(SH.GANTT_DB).filter(function (r) { return r['Row_Type'] === 'task' && String(r['WBS']) === String(maDV); })[0];
        xnChoDauViec_(latestDv, 'NTSP');
      } catch (err) {
        set_(SH.GANTT_DB, dv._row, { Alignment_Notes: (dv['Alignment_Notes'] ? dv['Alignment_Notes'] + ' | ' : '') + 'Chưa tạo được yêu cầu nghiệm thu: ' + err.message });
      }
    }
  }
}
function formLich_(g, code) {
  var tbRaw = g('Tiểu ban');
  var maTB = code(tbRaw);
  var tbLabel = tbRaw.indexOf(' – ') >= 0 ? tbRaw.split(' – ').slice(1).join(' – ').trim() : maTB;
  var ngay = ymdCell_(g('Ngày')), gio = String(g('Giờ (HH:mm)')).slice(0, 5), loai = g('Loại') || 'Họp';
  var ma = loai === 'Họp' ? maHopMoi_(ngay) : '';
  var tp = loai === 'Họp'
    ? members_().filter(function (m) { return m.active && m.maTB === maTB; }).map(function (m) { return m.ma; }).join(', ')
    : '';
  append_(SH.WEEKLY_MEETINGS, [{
    Time_Label: formatShortTimeLabel_(ngay, gio),
    WBS_Link: '',
    Session_Title: g('Nội dung'),
    PIC: tbLabel,
    Support_Units: '',
    Deliverable_Goal: '',
    Accent: 'gold',
    MaHop: ma,
    MaTB: maTB,
    Ngay: ngay,
    Gio_BatDau: gio,
    Gio_KetThuc: '',
    Loai: loai,
    DiaDiem: g('Địa điểm / Link'),
    ThanhPhan_MaTV: tp,
    TrangThai_Hop: 'Dự kiến',
    MaXN_KetLuan: '',
  }]);
}
function formKetLuan_(g, code) {
  var list = function (k) { return g(k) ? String(g(k)).split(/,\s+/).map(code).filter(Boolean) : []; };
  var maHop = code(g('Cuộc họp'));
  var hop = read_(SH.WEEKLY_MEETINGS).filter(function (h) { return h['MaHop'] === maHop; })[0];
  if (!hop) {
    var ngay = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    var tbCode = code(g('Tiểu ban chủ trì'));
    maHop = 'H-' + ngay.replace(/-/g, '') + '-PS' + ('0' + (read_(SH.WEEKLY_MEETINGS).length + 1)).slice(-2);
    append_(SH.WEEKLY_MEETINGS, [{
      Time_Label: formatShortTimeLabel_(ngay, ''),
      WBS_Link: '',
      Session_Title: g('Tiêu đề họp phát sinh') || 'Họp phát sinh',
      PIC: tbCode,
      Support_Units: '',
      Deliverable_Goal: '',
      Accent: 'amber',
      MaHop: maHop,
      MaTB: tbCode,
      Ngay: ngay,
      Gio_BatDau: '',
      Gio_KetThuc: '',
      Loai: 'Họp',
      DiaDiem: '',
      ThanhPhan_MaTV: '',
      TrangThai_Hop: 'Đã họp',
      MaXN_KetLuan: '',
    }]);
    hop = read_(SH.WEEKLY_MEETINGS).filter(function (h) { return h['MaHop'] === maHop; })[0];
  }
  var coMat = list('Có mặt'), muon = list('Đến muộn'), phep = list('Vắng có phép');
  var tp = String(hop['ThanhPhan_MaTV'] || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean);
  var all = {};
  tp.concat(coMat, muon, phep).forEach(function (m) { all[m] = true; });
  var dd = Object.keys(all).map(function (m) {
    var t = muon.indexOf(m) >= 0 ? 'Đến muộn' : coMat.indexOf(m) >= 0 ? 'Có mặt' : phep.indexOf(m) >= 0 ? 'Vắng có phép' : 'Vắng không phép';
    return { 'Mã họp': maHop, 'Mã TV': m, 'Tình trạng': t };
  });
  var old = read_(SH.DIEM_DANH).filter(function (r) { return r['Mã họp'] === maHop; });
  old.reverse().forEach(function (r) { sheet_(SH.DIEM_DANH).deleteRow(r._row); });
  append_(SH.DIEM_DANH, dd);
  var kl = g('Kết luận (mỗi dòng một kết luận)').split(/\r?\n/).map(function (s) { return s.replace(/^\s*[-–•\d.)]+\s*/, '').trim(); }).filter(Boolean);
  append_(SH.KET_LUAN, kl.map(function (s, i) { return { 'Mã họp': maHop, 'STT': i + 1, 'Nội dung kết luận': s, 'Mã TB thực hiện': hop['MaTB'] }; }));
  var patch = { TrangThai_Hop: 'Đã họp' };
  var nguoi = list('Người cần xác nhận kết luận').map(memberBy_).filter(Boolean);
  if (kl.length && nguoi.length) {
    var ngayHop = ymdCell_(hop['Ngay']).split('-').reverse().join('/');
    patch['MaXN_KetLuan'] = createXN_({ loai: 'KLH', doiTuong: maHop, tieuDe: 'Kết luận họp: ' + hop['Session_Title'] + ' (' + ngayHop + ')',
      noiDung: kl.map(function (s, i) { return (i + 1) + '. ' + s; }).join('\n'), nguoi: nguoi });
  }
  set_(SH.WEEKLY_MEETINGS, hop._row, patch);
}

function refreshFormChoices() {
  var cfg = cfg_();
  var mem = members_().filter(function (m) { return m.active; });
  var memLabels = mem.map(function (m) { return m.ma + ' – ' + m.hoTen; });
  var tbLabels = read_(SH.TIEU_BAN).map(function (t) { return t['Mã TB'] + ' – ' + t['Tên tiểu ban']; });
  var dvLabels = read_(SH.GANTT_DB)
    .filter(function (r) { return r['Row_Type'] === 'task' && r['TrangThai'] !== 'Hoàn thành'; })
    .map(function (r) { return r['WBS'] + ' – ' + r['Task_Name']; });
  var hopLabels = read_(SH.WEEKLY_MEETINGS)
    .filter(function (h) { return h['MaHop'] && h['TrangThai_Hop'] !== 'Hủy'; })
    .map(function (h) {
      var ngay = ymdCell_(h['Ngay']);
      return h['MaHop'] + ' – ' + h['Session_Title'] + (ngay ? ' – ' + ngay.split('-').reverse().join('/') : '');
    });
  hopLabels.push('PS – Họp phát sinh (ghi tiêu đề ở câu dưới)');
  var truong = mem.filter(function (m) { return /trưởng/i.test(m.vaiTro); }).map(function (m) { return m.ma + ' – ' + m.hoTen; });
  var setList = function (form, title, choices) {
    var it = form.getItems().filter(function (i) { return i.getTitle() === title; })[0];
    if (!it || !choices.length) return;
    if (it.getType() === FormApp.ItemType.LIST) it.asListItem().setChoiceValues(choices);
    else if (it.getType() === FormApp.ItemType.CHECKBOX) it.asCheckboxItem().setChoiceValues(choices);
  };
  var f1 = FormApp.openById(cfg['FORM_CAP_NHAT_ID']), f2 = FormApp.openById(cfg['FORM_LICH_ID']), f3 = FormApp.openById(cfg['FORM_KET_LUAN_ID']);
  var nhapLabels = mem.filter(phaiNhapLieu_).map(function (m) { return m.ma + ' – ' + m.hoTen; });
  setList(f1, 'Họ tên', nhapLabels); setList(f1, 'Đầu việc', dvLabels.length ? dvLabels : ['(chưa có đầu việc)']);
  setList(f2, 'Tiểu ban', tbLabels);
  setList(f3, 'Cuộc họp', hopLabels); setList(f3, 'Tiểu ban chủ trì', tbLabels);
  ['Có mặt', 'Đến muộn', 'Vắng có phép'].forEach(function (t) { setList(f3, t, memLabels); });
  setList(f3, 'Người cần xác nhận kết luận', truong.length ? truong : memLabels);
}

// ───────────────────────── phiếu Excel cập nhật tuần ─────────────────────────
// Mỗi người phải nhập liệu có 1 link cá nhân (?u=<mã phiếu>): tải phiếu .xlsx đã điền sẵn đầu việc của mình,
// điền trên Excel rồi nộp lại tại chính link đó. Kết quả ghi giống hệt Form cập nhật tuần.
var PHIEU_COT_TOKEN = 'Mã phiếu cập nhật';
function phieuTokens_() {
  var rows = read_(SH.THANH_VIEN), byMa = {};
  rows.forEach(function (r) {
    var m = { ma: r['Mã TV'], vaiTro: r['Vai trò'], active: r['Đang hoạt động'] === '' || yes_(r['Đang hoạt động']) };
    if (!m.ma || !phaiNhapLieu_(m)) return;
    var t = String(r[PHIEU_COT_TOKEN] || '').trim();
    if (!/^[0-9a-f]{32}$/.test(t)) { t = token_(); set_(SH.THANH_VIEN, r._row, (function (o) { o[PHIEU_COT_TOKEN] = t; return o; })({})); }
    byMa[m.ma] = t;
  });
  return byMa;
}
function phieuMember_(t) {
  t = String(t || '');
  if (!/^[0-9a-f]{32}$/.test(t)) return null;
  var r = read_(SH.THANH_VIEN).filter(function (x) { return String(x[PHIEU_COT_TOKEN] || '').trim() === t; })[0];
  var m = r && memberBy_(r['Mã TV']);
  return m && phaiNhapLieu_(m) ? m : null;
}
/** Đầu việc lá, chưa Hoàn thành, mà người này phải cập nhật: phụ trách trực tiếp, hoặc là đầu mối của tiểu ban phụ trách kiểu "Tiểu ban" / chưa có người phụ trách. */
/** Mã TB → [mã TV người báo cáo] (cột "Đầu mối cập nhật (Mã TV)", nhiều mã cách nhau dấu phẩy / chấm phẩy / khoảng trắng). */
function dauMoiTB_() {
  var out = {};
  read_(SH.TIEU_BAN).forEach(function (t) {
    var ds = String(t['Đầu mối cập nhật (Mã TV)'] || '').split(/[\s,;\/]+/).filter(String);
    if (t['Mã TB'] && ds.length) out[t['Mã TB']] = ds;
  });
  return out;
}
/** Menu: chọn người báo cáo tiến độ cho từng tiểu ban (thay cho mặc định là Trưởng tiểu ban). */
function menuNguoiBaoCao() {
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('NguoiBaoCao').setWidth(980).setHeight(680),
    'Chọn người báo cáo cho từng tiểu ban');
}
/** Dữ liệu cho hộp thoại chọn người báo cáo. */
function nguoiBaoCaoData() {
  var mem = members_().filter(phaiNhapLieu_), dauMoi = dauMoiTB_(), byMa = {};
  mem.forEach(function (m) { byMa[m.ma] = m; });
  var leaves = {}, tong = {}, hasChild = {}, all = read_(SH.GANTT_DB);
  all.forEach(function (r) { if (r['Parent']) hasChild[String(r['Parent']).trim()] = true; });
  all.forEach(function (r) {
    var wbs = String(r['WBS'] || '').trim();
    if (!wbs || hasChild[wbs] || String(r['Row_Type'] || 'task').toLowerCase() !== 'task' || r['TrangThai'] === 'Hoàn thành') return;
    var owners = String(r['PhuTrach_MaTV'] || '').split(/[\s,;\/]+/).filter(function (x) { return x && byMa[x]; });
    if (r['Loai_PhuTrach'] === 'Tiểu ban' || !owners.length) leaves[r['MaTB']] = (leaves[r['MaTB']] || 0) + 1;
    tong[r['MaTB']] = (tong[r['MaTB']] || 0) + 1;
  });
  var nhan = function (m) { return m.ma + ' – ' + m.hoTen; };
  return {
    tv: mem.map(function (m) { return { ma: m.ma, hoTen: m.hoTen, maTB: m.maTB || '' }; }),
    tb: read_(SH.TIEU_BAN).filter(function (t) { return t['Mã TB']; }).map(function (t) {
      var trongTB = mem.filter(function (m) { return m.maTB === t['Mã TB']; });
      var truong = trongTB.filter(function (m) { return /trưởng/i.test(m.vaiTro); });
      return { ma: t['Mã TB'], ten: t['Tên tiểu ban'], soViec: leaves[t['Mã TB']] || 0, tongViec: tong[t['Mã TB']] || 0,
        chon: (dauMoi[t['Mã TB']] || []).filter(function (x) { return byMa[x]; }),
        loi: (dauMoi[t['Mã TB']] || []).filter(function (x) { return !byMa[x]; }),
        macDinh: truong.length ? 'Trưởng tiểu ban: ' + truong.map(nhan).join(', ')
          : (trongTB.length ? 'Mọi thành viên của tiểu ban (' + trongTB.length + ' người)' : 'Chưa có ai – đầu việc sẽ không có người báo cáo') };
    }),
  };
}
/** Lưu lựa chọn: { 'TB-QT': ['TV03','TV05'], ... }. Chỉ nhận người phải nhập liệu; để trống = dùng mặc định (Trưởng tiểu ban). */
function luuNguoiBaoCao(chon) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var hop = {};
    members_().filter(phaiNhapLieu_).forEach(function (m) { hop[m.ma] = true; });
    var doi = 0;
    read_(SH.TIEU_BAN).forEach(function (t) {
      if (!t['Mã TB'] || !chon || !Object.prototype.hasOwnProperty.call(chon, t['Mã TB'])) return;
      var ds = (chon[t['Mã TB']] || []).map(String).filter(function (x, i, a) { return hop[x] && a.indexOf(x) === i; });
      var moi = ds.join(', ');
      if (moi === String(t['Đầu mối cập nhật (Mã TV)'] || '').trim()) return;
      set_(SH.TIEU_BAN, t._row, { 'Đầu mối cập nhật (Mã TV)': moi });
      doi++;
    });
  } finally { lock.releaseLock(); }
  return { ok: true, doi: doi, data: nguoiBaoCaoData() };
}
/**
 * Ai phải cập nhật 1 đầu việc (dùng chung cho phiếu Excel và hạn 14:00 thứ Sáu):
 *  - Loai_PhuTrach = "Tiểu ban", hoặc chưa có PhuTrach_MaTV → người phụ trách của tiểu ban (MaTB):
 *    Người báo cáo đã chọn (cột "Đầu mối cập nhật (Mã TV)", có thể nhiều người); chưa chọn → Trưởng tiểu ban;
 *    chưa có trưởng → các thành viên của tiểu ban đó.
 *  - còn lại → các mã trong PhuTrach_MaTV; nếu tiểu ban (MaTB) đã chọn người báo cáo thì người báo cáo cũng cập nhật
 *    thay được (có trong phiếu, email nhắc).
 * nguoiCapNhat(t) = ai được/được nhắc cập nhật; nguoiCapNhat(t, true) = ai chịu hạn 14:00 thứ Sáu (đã chọn người báo cáo
 * thì chỉ người báo cáo chịu hạn, người phụ trách vẫn tự cập nhật được nhưng không bị tính trễ).
 * Chỉ tính người phải nhập liệu (không gồm Ban Chỉ đạo).
 */
function nguoiCapNhatFn_(mem) {
  mem = (mem || members_()).filter(phaiNhapLieu_);
  var dauMoi = dauMoiTB_();
  var nhap = {};
  mem.forEach(function (m) { nhap[m.ma] = true; });
  var theoTB = {};
  var tbNguoi = function (maTB) {
    if (!maTB) return [];
    if (theoTB[maTB]) return theoTB[maTB];
    var trongTB = mem.filter(function (m) { return m.maTB === maTB; });
    var truong = trongTB.filter(function (m) { return /trưởng/i.test(m.vaiTro); });
    var chon = (dauMoi[maTB] || []).filter(function (x) { return nhap[x]; });
    var list = chon.length ? chon : (truong.length ? truong : trongTB).map(function (m) { return m.ma; });
    return (theoTB[maTB] = list);
  };
  return function (t, chiuHan) {
    var owners = String(t.owners || '').split(/[\s,;\/]+/).filter(function (x) { return x && nhap[x]; });
    if (t.loai === 'Tiểu ban' || !owners.length) return tbNguoi(t.maTB);
    var chon = t.maTB ? (dauMoi[t.maTB] || []).filter(function (x) { return nhap[x]; }) : [];
    if (!chon.length) return owners;
    if (chiuHan) return chon;
    return owners.concat(chon.filter(function (x) { return owners.indexOf(x) < 0; }));
  };
}
/** Đầu việc lá, chưa Hoàn thành, mà người này phải cập nhật (xem nguoiCapNhatFn_). */
function phieuDauViec_(m, nguoiCapNhat) {
  nguoiCapNhat = nguoiCapNhat || nguoiCapNhatFn_();
  var shG = sheet_(SH.GANTT_DB), gLast = shG.getLastRow();
  var pctFmts = gLast >= 2 ? shG.getRange(2, SH.GANTT_DB.head.indexOf('Pct_HoanThanh') + 1, gLast - 1, 1).getNumberFormats() : [];
  var all = read_(SH.GANTT_DB).filter(function (r) { return r['WBS'] !== '' && r['WBS'] != null; }), hasChild = {};
  all.forEach(function (r) { if (r['Parent']) hasChild[String(r['Parent']).trim()] = true; });
  return all.filter(function (r) {
    var wbs = String(r['WBS']).trim();
    if (String(r['Row_Type'] || 'task').toLowerCase() !== 'task' || hasChild[wbs] || r['TrangThai'] === 'Hoàn thành') return false;
    return nguoiCapNhat({ owners: r['PhuTrach_MaTV'], maTB: r['MaTB'], loai: r['Loai_PhuTrach'] }).indexOf(m.ma) >= 0;
  }).map(function (r) {
    return { wbs: String(r['WBS']).trim(), ten: r['Task_Name'], tb: r['MaTB'] || '', han: ymdCell_(r['End_Date']), ttCu: r['TrangThai'] || 'Chưa bắt đầu',
      tt: Phieu.TRANG_THAI.indexOf(r['TrangThai']) >= 0 ? r['TrangThai'] : '', pct: normalizePct_(r['Pct_HoanThanh'], (pctFmts[r._row - 2] || [''])[0]),
      buoc: String(r['BuocTiepTheo'] || ''), ngay: ymdCell_(r['NgayDuKienXong']), rui: String(r['MucRuiRo'] || ''), link: String(r['Link_SanPham'] || '') };
  });
}
/** Hạn phiếu đang mở: 14:00 thứ Sáu tuần này; đã qua hạn (chiều thứ Sáu, thứ Bảy, Chủ nhật) → thứ Sáu tuần sau. */
function phieuHan_() {
  var now = new Date(), gio = gioHanTuan_();
  var fri = Reports.ymdAdd(Reports.mondayOf(Core.ymdOf(now)), 4);
  if (now.getTime() > Core.atLocal(fri, gio).getTime()) fri = Reports.ymdAdd(fri, 7);
  return { ymd: fri, gio: gio };
}
/** Link War Room (Tổng quan + Gantt, đọc file Public) cho mọi thành viên; chỉ nhận link https. */
function warRoomLinks_(cfg) {
  cfg = cfg || cfg_();
  var ok = function (u) { u = String(u || '').trim(); return /^https:\/\/\S+$/.test(u) ? u : ''; };
  return { dashboard: ok(cfg['DASHBOARD_URL']), gantt: ok(cfg['GANTT_URL']) };
}
/** Link cá nhân gửi trong email: mở bảng cập nhật ngay trong War Room (mã nằm sau dấu #, không gửi lên máy chủ web); chưa có War Room → trang phiếu cũ. */
function linkCaNhan_(web, token, wr) {
  var d = (wr || warRoomLinks_()).dashboard;
  if (d && /[?&]sheet=/.test(d)) return d.split('#')[0] + '#phieu=' + token;
  return web ? web + (web.indexOf('?') >= 0 ? '&' : '?') + 'u=' + token : '';
}
function phieuPage_(u) {
  var m = phieuMember_(u), han = phieuHan_(), wr = warRoomLinks_();
  var vm = m ? { state: 'ok', hoTen: m.hoTen, ma: m.ma, soViec: phieuDauViec_(m).length, han: han.gio + ' thứ Sáu ' + han.ymd.split('-').reverse().join('/'),
    dashboardUrl: wr.dashboard, ganttUrl: wr.gantt } : { state: 'invalid' };
  var web = webAppUrl_();
  if (m && wr.dashboard) { var lk = linkCaNhan_('', u, wr); if (lk) vm.nhapUrl = lk; }
  if (m && web) { vm.webUrl = web; vm.taiUrl = web + '?u=' + encodeURIComponent(u) + '&tai=1'; }
  var tpl = HtmlService.createTemplateFromFile('PhieuPage');
  tpl.token = m ? u : '';
  tpl.vm = JSON.stringify(vm).replace(/</g, '\\u003c');
  return tpl.evaluate().setTitle('SCP – Phiếu cập nhật tuần').addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}
/** Gọi từ trang phiếu: trả về file .xlsx (base64) đã điền sẵn đầu việc của người có link. */
function taiPhieu(u) {
  var m = phieuMember_(u);
  if (!m) throw new Error('Link phiếu không hợp lệ hoặc đã được cấp lại. Vui lòng liên hệ Tổ Thư ký.');
  var han = phieuHan_(), rows = phieuDauViec_(m), now = new Date();
  var bytes = Phieu.buildXlsx({
    maTV: m.ma, taoLuc: Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm'), rows: rows,
    tieuDe: 'Phiếu cập nhật tuần – ' + m.ma + ' – ' + m.hoTen + ' – hạn ' + han.gio + ' thứ Sáu ' + han.ymd.split('-').reverse().join('/'),
    huongDan: 'Chỉ sửa các cột nền trắng (cột xám là thông tin hiện tại trên hệ thống). Dòng không thay đổi sẽ được bỏ qua. ' +
      'Chọn "Hoàn thành – gửi nghiệm thu" khi sản phẩm đã xong (% hoàn thành tự thành 100, hệ thống tự gửi yêu cầu nghiệm thu). Lưu file (.xlsx) rồi nộp lại tại đúng link đã tải phiếu.',
  });
  return { name: 'PhieuCapNhat_' + m.ma + '_' + Utilities.formatDate(now, TZ, 'yyyyMMdd') + '.xlsx', b64: Phieu.toBase64(bytes), soViec: rows.length };
}
/** Link web app (https) hoặc '' nếu chưa triển khai. */
function webAppUrl_() {
  var url = '';
  try { url = String(ScriptApp.getService().getUrl() || ''); } catch (e) { url = ''; }
  return /^https:\/\//.test(url) ? url : '';
}
/**
 * Đường dự phòng không dùng google.script.run (trình duyệt đăng nhập nhiều tài khoản Google, trình duyệt
 * công ty chặn kết nối nền...): tải phiếu bằng link trực tiếp (?u=…&tai=1) và nộp phiếu bằng form POST.
 * Trả về trang kết quả (file tải về hoặc kết quả nộp) và link quay lại trang phiếu.
 */
function phieuKetQua_(u, cheDo, b64) {
  var vm = { cheDo: cheDo, quayLai: '' }, web = webAppUrl_();
  if (web && phieuMember_(u)) vm.quayLai = web + '?u=' + encodeURIComponent(u);
  try {
    if (cheDo === 'tai') { var r = taiPhieu(u); vm.ok = true; vm.name = r.name; vm.b64 = r.b64; vm.soViec = r.soViec; }
    else { vm.ok = true; vm.kq = nopPhieu(u, b64); }
  } catch (e) { vm.ok = false; vm.loi = String(e && e.message ? e.message : e); }
  var tpl = HtmlService.createTemplateFromFile('PhieuKetQua');
  tpl.vm = JSON.stringify(vm).replace(/</g, '\\u003c');
  return tpl.evaluate().setTitle('SCP – Phiếu cập nhật tuần').addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}
/** Gọi từ trang phiếu: đọc phiếu đã điền và ghi như Form cập nhật tuần. */
function nopPhieu(u, b64) {
  return ghiPhieuCaNhan_(u, function () { return docPhieuB64_(b64); });
}
/** Ghi cập nhật của một người. layPhieu() → { maTV, moc, rows, loi }; có moc thì không ghi đè dòng đã được cập nhật sau mốc đó. */
function ghiPhieuCaNhan_(u, layPhieu) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  var res;
  try {
    var m = phieuMember_(u);
    if (!m) throw new Error('Link phiếu không hợp lệ hoặc đã được cấp lại. Vui lòng liên hệ Tổ Thư ký.');
    var p = layPhieu(), coMoc = p.kieu === 'nhap';
    if (p.maTV && p.maTV !== m.ma) throw new Error('Phiếu này là của ' + p.maTV + ', không phải của bạn (' + m.ma + '). Vui lòng nộp tại đúng link của người được giao.');
    var allowed = {};
    var viec = phieuDauViec_(m);
    if (coMoc) themCapNhatLuc_(viec);
    viec.forEach(function (r) { allowed[r.wbs] = r; });
    res = apDungPhieu_(p, allowed, m.ma, coMoc ? p.moc : null);
    res.nguoiNop = m.hoTen;
  } finally { lock.releaseLock(); }
  if (res.capNhat.length) { try { publishPublic(); } catch (e) { Logger.log('publishPublic sau phiếu cá nhân: ' + e.message); } }
  return res;
}
// ───────────── phiếu Excel cả tiểu ban (mở từ War Room) ─────────────
// Phiếu gồm mọi đầu việc đang mở của một tiểu ban. Cả tải và nộp đều cần "Mã cập nhật tiểu ban", chỉ gửi cho người báo cáo đã chọn và Trưởng tiểu ban.
var TB_COT_MA = 'Mã cập nhật tiểu ban';
// Mã tự sinh là 32 ký tự; Tổ Thư ký có thể gõ mã khác vào cột này (từ 6 ký tự, không trùng nhau) và mã có hiệu lực ngay vì mỗi yêu cầu đều đọc lại Sheet.
/** Mã đã gõ → dạng so sánh (không phân biệt hoa thường); ngắn hơn 6 ký tự → ''. Giống chuanMa ở dashboard/cap-nhat.js. */
function tbChuanMa_(v) {
  var k = String(v == null ? '' : v).normalize('NFC').trim().toLowerCase();
  return k.length >= 6 && k.length <= 64 ? k : '';
}
/** Mã TB → mã cập nhật như trong Sheet (chỉ tạo mới khi ô trống, không ghi đè mã tự đặt). */
function tbTokens_() {
  var out = {};
  read_(SH.TIEU_BAN).forEach(function (t) {
    if (!t['Mã TB']) return;
    var k = String(t[TB_COT_MA] || '').trim();
    if (!k) { k = token_(); var o = {}; o[TB_COT_MA] = k; set_(SH.TIEU_BAN, t._row, o); }
    out[t['Mã TB']] = k;
  });
  return out;
}
/** Mã cập nhật → dòng tiểu ban. Không có, hoặc hai tiểu ban trùng mã (không rõ là ai) → null. Mã demo chỉ dùng được khi công tắc demo đang bật. */
function tbTheoMa_(k) {
  k = tbChuanMa_(k);
  if (!k) return null;
  if (laMaDemo_(k)) return demoBat_() && read_(SH.TIEU_BAN).filter(function (t) { return t['Mã TB'] && tbChuanMa_('demo:' + t['Mã TB']) === k; })[0] || null;
  var ds = read_(SH.TIEU_BAN).filter(function (t) { return t['Mã TB'] && tbChuanMa_(t[TB_COT_MA]) === k; });
  return ds.length === 1 ? ds[0] : null;
}
/** Người giữ mã cập nhật tiểu ban: người báo cáo đã chọn + Trưởng tiểu ban (đang hoạt động, phải nhập liệu). */
function tbNguoiGiuMa_(maTB) {
  var mem = members_().filter(phaiNhapLieu_), byMa = {};
  mem.forEach(function (m) { byMa[m.ma] = m; });
  var ds = (dauMoiTB_()[maTB] || []).filter(function (x) { return byMa[x]; }).map(function (x) { return byMa[x]; });
  mem.forEach(function (m) { if (m.maTB === maTB && /trưởng/i.test(m.vaiTro) && ds.indexOf(m) < 0) ds.push(m); });
  return ds;
}
/** Đầu việc lá đang mở (chưa Hoàn thành) của tiểu ban, dạng dòng phiếu + thời điểm cập nhật gần nhất. */
function tbDauViec_(maTB) {
  var shG = sheet_(SH.GANTT_DB), gLast = shG.getLastRow();
  var pctFmts = gLast >= 2 ? shG.getRange(2, SH.GANTT_DB.head.indexOf('Pct_HoanThanh') + 1, gLast - 1, 1).getNumberFormats() : [];
  var all = read_(SH.GANTT_DB).filter(function (r) { return r['WBS'] !== '' && r['WBS'] != null; }), hasChild = {};
  all.forEach(function (r) { if (r['Parent']) hasChild[String(r['Parent']).trim()] = true; });
  return all.filter(function (r) {
    var wbs = String(r['WBS']).trim();
    return String(r['Row_Type'] || 'task').toLowerCase() === 'task' && !hasChild[wbs] && r['TrangThai'] !== 'Hoàn thành' && r['MaTB'] === maTB;
  }).map(function (r) {
    var cn = asDate_(r['CapNhatLuc']);
    return { wbs: String(r['WBS']).trim(), ten: r['Task_Name'], tb: r['MaTB'] || '', han: ymdCell_(r['End_Date']), ttCu: r['TrangThai'] || 'Chưa bắt đầu',
      tt: Phieu.TRANG_THAI.indexOf(r['TrangThai']) >= 0 ? r['TrangThai'] : '', pct: normalizePct_(r['Pct_HoanThanh'], (pctFmts[r._row - 2] || [''])[0]),
      buoc: String(r['BuocTiepTheo'] || ''), ngay: ymdCell_(r['NgayDuKienXong']), rui: String(r['MucRuiRo'] || ''), link: String(r['Link_SanPham'] || ''),
      capNhatLuc: cn ? cn.getTime() : 0 };
  });
}
/** Mã TB → số đầu việc lá đang mở (một lần đọc). */
function tbSoViec_() {
  var all = read_(SH.GANTT_DB), hasChild = {}, out = {};
  all.forEach(function (r) { if (r['Parent']) hasChild[String(r['Parent']).trim()] = true; });
  all.forEach(function (r) {
    var wbs = String(r['WBS'] || '').trim();
    if (!wbs || hasChild[wbs] || String(r['Row_Type'] || 'task').toLowerCase() !== 'task' || r['TrangThai'] === 'Hoàn thành' || !r['MaTB']) return;
    out[r['MaTB']] = (out[r['MaTB']] || 0) + 1;
  });
  return out;
}
/** Trang web "Cập nhật tiểu ban": nhập mã cập nhật tiểu ban → tải phiếu, nộp phiếu. */
function tbPage_() {
  var web = webAppUrl_(), so = tbSoViec_();
  var vm = { webUrl: web, demo: demoBat_(), tb: read_(SH.TIEU_BAN).filter(function (t) { return t['Mã TB']; }).map(function (t) {
    return { ma: t['Mã TB'], ten: t['Tên tiểu ban'], soViec: so[t['Mã TB']] || 0 };
  }).filter(function (t) { return t.soViec > 0; }) };
  var wr = warRoomLinks_();
  if (wr.dashboard) vm.nhapUrl = wr.dashboard.split('#')[0] + '#capnhat';
  var tpl = HtmlService.createTemplateFromFile('TbPage');
  tpl.vm = JSON.stringify(vm).replace(/</g, '\\u003c');
  return tpl.evaluate().setTitle('SCP – Cập nhật tiểu ban').addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}
/** Tải phiếu cả tiểu ban, điền sẵn thông tin hiện tại. Bắt buộc có mã cập nhật đúng của tiểu ban đó. */
function tbTaiPhieu(maTB, k) {
  var t = tbTheoMa_(k);
  if (!t) throw new Error(k ? 'Mã cập nhật tiểu ban không đúng hoặc đã được cấp lại. Vui lòng liên hệ Tổ Thư ký.' : 'Cần nhập Mã cập nhật tiểu ban trước khi tải phiếu Excel.');
  if (maTB && t['Mã TB'] !== String(maTB)) throw new Error('Mã này là của tiểu ban ' + t['Mã TB'] + ', không phải ' + maTB + '.');
  var rows = tbDauViec_(t['Mã TB']), now = new Date();
  var bytes = Phieu.buildXlsx({
    maTV: 'TB:' + t['Mã TB'], moc: now.getTime(), taoLuc: Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm:ss'), rows: rows,
    tieuDe: 'Phiếu cập nhật tiểu ban – ' + t['Mã TB'] + ' – ' + t['Tên tiểu ban'] + ' – tải lúc ' + Utilities.formatDate(now, TZ, 'HH:mm dd/MM/yyyy'),
    huongDan: 'Chỉ sửa các cột nền trắng. Dòng không thay đổi được bỏ qua. Nộp tại trang Quản lý tiến độ SCP → "Cập nhật tiến độ" bằng Mã cập nhật tiểu ban. ' +
      'Đầu việc đã có người khác cập nhật sau lúc tải phiếu sẽ không bị ghi đè: tải phiếu mới để nhập lại.',
  });
  return { name: 'PhieuTieuBan_' + t['Mã TB'] + '_' + Utilities.formatDate(now, TZ, 'yyyyMMdd_HHmm') + '.xlsx', b64: Phieu.toBase64(bytes), soViec: rows.length };
}
/** Kiểm tra mã: trả tên tiểu ban và người giữ mã (để chọn "Người nộp"). Chỉ trả họ tên khi mã đúng. */
function tbKiemMa(k) {
  var t = tbTheoMa_(k);
  if (!t) throw new Error('Mã cập nhật tiểu ban không đúng hoặc đã được cấp lại. Vui lòng liên hệ Tổ Thư ký.');
  return { maTB: t['Mã TB'], ten: t['Tên tiểu ban'], nguoi: tbNguoiGiuMa_(t['Mã TB']).map(function (m) { return { ma: m.ma, hoTen: tenHien_(m, laMaDemo_(k)) }; }) };
}
/** Nộp phiếu tiểu ban: mã đúng, người nộp là người giữ mã, phiếu đúng tiểu ban; bỏ qua dòng đã có cập nhật sau lúc tải. */
function nopPhieuTB(k, maTV, b64) {
  return ghiPhieuTB_(k, maTV, function () { return docPhieuB64_(b64); });
}
/** Ghi cập nhật của tiểu ban. layPhieu(maTB) → { maTV: 'TB:<mã>', moc, rows, loi }. */
function ghiPhieuTB_(k, maTV, layPhieu) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  var res;
  try {
    var t = tbTheoMa_(k);
    if (!t) throw new Error('Mã cập nhật tiểu ban không đúng hoặc đã được cấp lại. Vui lòng liên hệ Tổ Thư ký.');
    var maTB = t['Mã TB'];
    var ai = tbNguoiGiuMa_(maTB).filter(function (m) { return m.ma === String(maTV || ''); })[0];
    if (!ai) throw new Error('Vui lòng chọn tên người nộp (người báo cáo hoặc Trưởng tiểu ban ' + maTB + ').');
    var p = layPhieu(maTB);
    if (p.maTV !== 'TB:' + maTB) {
      throw new Error(/^TB:/.test(p.maTV) ? 'Phiếu này là của tiểu ban ' + p.maTV.slice(3) + ', không phải ' + maTB + '.'
        : 'Đây không phải phiếu tiểu ban ' + maTB + '. Vui lòng tải phiếu tiểu ban tại trang Quản lý tiến độ SCP → Cập nhật tiến độ.');
    }
    if (p.moc == null) throw new Error('Phiếu thiếu thời điểm tải. Vui lòng tải phiếu mới.');
    var allowed = {};
    tbDauViec_(maTB).forEach(function (r) { allowed[r.wbs] = r; });
    res = apDungPhieu_(p, allowed, ai.ma, p.moc);
    res.tb = maTB;
    res.nguoiNop = tenHien_(ai, laMaDemo_(k));
  } finally { lock.releaseLock(); }
  if (res.capNhat.length) { try { publishPublic(); } catch (e) { Logger.log('publishPublic sau phiếu tiểu ban: ' + e.message); } }
  return res;
}
/** Đường dự phòng không qua google.script.run: nộp phiếu tiểu ban (POST). */
function tbKetQua_(k, maTV, b64) {
  var web = webAppUrl_(), vm = { cheDo: 'nop', quayLai: web ? web + '?tb=1' : '' };
  try { vm.kq = nopPhieuTB(k, maTV, b64); vm.ok = true; } catch (e) { vm.ok = false; vm.loi = String(e && e.message ? e.message : e); }
  var tpl = HtmlService.createTemplateFromFile('PhieuKetQua');
  tpl.vm = JSON.stringify(vm).replace(/</g, '\\u003c');
  return tpl.evaluate().setTitle('SCP – Cập nhật tiểu ban').addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}
/** Menu: mã cập nhật tiểu ban – xem người giữ mã, tải email (.eml) gửi mã, cấp mã mới. */
function menuMaTieuBan() {
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('TbMa').setWidth(980).setHeight(640), 'Mã cập nhật tiểu ban (phiếu Excel cả tiểu ban)');
}
function tbMaData() {
  var tok = tbTokens_(), so = tbSoViec_();
  return read_(SH.TIEU_BAN).filter(function (t) { return t['Mã TB']; }).map(function (t) {
    var ds = tbNguoiGiuMa_(t['Mã TB']);
    return { ma: t['Mã TB'], ten: t['Tên tiểu ban'], coMa: !!tok[t['Mã TB']], soViec: so[t['Mã TB']] || 0,
      nguoi: ds.map(function (m) { return m.ma + ' – ' + m.hoTen + (m.email ? '' : ' (chưa có email)'); }) };
  });
}
/** Email gửi mã cập nhật cho người báo cáo + Trưởng tiểu ban. */
function tbEmailMa_(maTB) {
  var tok = tbTokens_(), t = read_(SH.TIEU_BAN).filter(function (x) { return x['Mã TB'] === maTB; })[0];
  if (!t) throw new Error('Không tìm thấy tiểu ban ' + maTB + '.');
  if (!tbTheoMa_(tok[maTB])) throw new Error('Mã của ' + maTB + ' trong tab ' + SH.TIEU_BAN.name + ' chưa dùng được: cần từ 6 đến 64 ký tự và không trùng tiểu ban khác.');
  var ds = tbNguoiGiuMa_(maTB).filter(function (m) { return m.email; });
  if (!ds.length) throw new Error('Tiểu ban ' + maTB + ' chưa có người báo cáo hoặc Trưởng tiểu ban có email.');
  var web = webAppUrl_(), cfg = cfg_(), wr = warRoomLinks_(cfg);
  var link = wr.dashboard ? wr.dashboard.split('#')[0] + '#capnhat' : (web ? web + (web.indexOf('?') >= 0 ? '&' : '?') + 'tb=1' : '');
  var body = Reports.chaoTB(t['Tên tiểu ban']) + '\n\n' +
    'Anh/chị là Trưởng hoặc người báo cáo của ' + Reports.tenTB(t['Tên tiểu ban']) + ' (' + maTB + '). Ngoài link phiếu cá nhân hằng tuần, anh/chị có thể cập nhật tiến độ ' +
    'MỌI đầu việc của tiểu ban ngay trên trang Quản lý tiến độ SCP:\n\n' +
    '1. Mở trang Quản lý tiến độ SCP → "Cập nhật tiến độ", hoặc mở thẳng: ' + link + '\n' +
    '2. Nhập Mã cập nhật tiểu ban dưới đây, chọn tên người nộp.\n' +
    '3. Ít đầu việc: "Nhập trực tiếp" → sửa → "Lưu cập nhật". Nhiều đầu việc: "Dùng Excel" → tải phiếu → điền các cột nền trắng → "Nộp phiếu".\n\n' +
    'Mã cập nhật tiểu ban ' + maTB + ': ' + tok[maTB] + '\n\n' +
    'Mã này chỉ gửi cho người báo cáo và Trưởng tiểu ban, vui lòng không chuyển tiếp. Đầu việc đã có người khác cập nhật sau lúc anh/chị mở danh sách hoặc tải phiếu sẽ không bị ghi đè; khi đó vui lòng tải lại.\n\n' +
    'Trân trọng,\nTổ Thư ký dự án SCP';
  return { to: ds.map(function (m) { return m.email; }).join('; '), cc: String(cfg['HOP_THU_CHUNG'] || '').trim(),
    subject: '[SCP] Mã cập nhật tiểu ban ' + maTB + ' – cập nhật tiến độ trên trang Quản lý tiến độ SCP', body: body };
}
/** Tải email (.eml) gửi mã cho một tiểu ban. */
function tbMaEml(maTB) {
  var x = tbEmailMa_(maTB);
  var eml = emlTuEmail_({ to: x.to, cc: x.cc, subject: x.subject, html: textToHtml_(x.body) });
  return { ten: tenFileEml_(maTB, maTB + ' ' + x.subject), b64: Utilities.base64Encode(eml, Utilities.Charset.UTF_8), mime: 'message/rfc822' };
}
/** Cấp mã mới (mã cũ hết hiệu lực ngay). */
function tbCapMaMoi(maTB) {
  var t = read_(SH.TIEU_BAN).filter(function (x) { return x['Mã TB'] === maTB; })[0];
  if (!t) throw new Error('Không tìm thấy tiểu ban ' + maTB + '.');
  var o = {}; o[TB_COT_MA] = token_(); set_(SH.TIEU_BAN, t._row, o);
  return tbMaData();
}
// ───────────── bảng "Cập nhật tiến độ" trong War Room (dashboard/cap-nhat.js) ─────────────
// War Room gọi doPost bằng JSON (text/plain). Danh tính: u = mã phiếu cá nhân, hoặc k = mã cập nhật tiểu ban (+ maTV người nộp).
// Mọi thao tác (mở danh sách, lưu, tải phiếu, nộp phiếu) đều cần mã hợp lệ.
var CAP_NHAT_API = {
  /** Mở danh sách đầu việc để nhập trực tiếp. */
  cnMo: function (b) {
    var moc = new Date().getTime(), han = phieuHan_(), out = { ok: true, moc: moc, han: han.gio + ' thứ Sáu ' + han.ymd.split('-').reverse().join('/'),
      trangThai: Phieu.TRANG_THAI, ruiRo: Phieu.RUI_RO };
    var sach = function (r) { return { wbs: r.wbs, ten: r.ten, tb: r.tb, han: r.han, ttCu: r.ttCu, tt: r.tt, pct: r.pct, buoc: r.buoc, ngay: r.ngay, rui: r.rui, link: r.link }; };
    if (b.u) {
      var m = cnThanhVien_(b.u);
      return Object.assign(out, { loai: 'canhan', ma: m.ma, ten: m.hoTen, nguoi: [], rows: phieuDauViec_(m).map(sach) });
    }
    var t = tbKiemMa(b.k);
    return Object.assign(out, { loai: 'tieuban', ma: t.maTB, ten: t.ten, nguoi: t.nguoi, rows: tbDauViec_(t.maTB).map(sach) });
  },
  /** Lịch sử cập nhật của mọi đầu việc thuộc mã này, kể cả đã Hoàn thành. */
  cnLichSu: function (b) {
    if (b.u) {
      var m = cnThanhVien_(b.u), nguoiCapNhat = nguoiCapNhatFn_();
      return { ok: true, rows: lichSuDauViec_(function (r) {
        return nguoiCapNhat({ owners: r['PhuTrach_MaTV'], maTB: r['MaTB'], loai: r['Loai_PhuTrach'] }).indexOf(m.ma) >= 0;
      }) };
    }
    var maTB = tbKiemMa(b.k).maTB;
    return { ok: true, rows: lichSuDauViec_(function (r) { return r['MaTB'] === maTB; }, laMaDemo_(b.k)) };
  },
  /** Lưu các dòng nhập trực tiếp: rows = [{ wbs, tt?, pct?, viec?, buoc?, ngay?, rui?, vuong?, link? }]. */
  cnLuu: function (b) {
    if (b.u) return ghiPhieuCaNhan_(b.u, function () { return phieuTuNhap_(b.rows, b.moc, ''); });
    return ghiPhieuTB_(b.k, b.maTV, function (maTB) { return phieuTuNhap_(b.rows, b.moc, 'TB:' + maTB); });
  },
  cnTai: function (b) { return Object.assign({ ok: true }, b.u ? taiPhieu(b.u) : tbTaiPhieu(b.maTB, b.k)); },
  // Quản lý lịch họp (LichHop.js)
  lhMo: function (b) { return lhMo_(b); },
  lhLuu: function (b) { return lhLuu_(b); },
  lhXoa: function (b) { return lhDoiTrangThai_(b, 'Hủy'); },
  lhKhoiPhuc: function (b) { return lhDoiTrangThai_(b, 'Dự kiến'); },
  cnNop: function (b) { return b.u ? nopPhieu(b.u, b.b64) : nopPhieuTB(b.k, b.maTV, b.b64); },
};
/** Thành viên giữ link cá nhân; link sai → báo lỗi cho người dùng. */
function cnThanhVien_(u) {
  var m = phieuMember_(u);
  if (!m) throw new Error('Link cá nhân không hợp lệ hoặc đã được cấp lại. Vui lòng mở link trong email mới nhất, hoặc liên hệ Tổ Thư ký.');
  return m;
}
var LICH_SU_TOI_DA = 60; // số lần cập nhật gần nhất trả về cho mỗi đầu việc
/** Thời điểm ở CapNhatNgay: ô ngày giờ, hoặc chữ "dd/MM/yyyy HH:mm" (dòng chép tay). */
function thoiDiemCapNhat_(v) {
  var m = v instanceof Date ? null : /^(\d{1,2}[\/.\-]\d{1,2}[\/.\-]\d{4})(?:[T\s]+(\d{1,2}):(\d{2}))?/.exec(String(v || '').trim());
  if (!m) return asDate_(v);
  var ymd = ymdCell_(m[1]);
  return ymd ? Core.atLocal(ymd, m[2] ? ('0' + m[2]).slice(-2) + ':' + m[3] : '00:00') : null;
}
/**
 * Đầu việc lá thỏa loc(dòng Gantt_Database), kèm các lần cập nhật (CapNhatNgay), mới nhất trước.
 * pctTruoc = % gần nhất đã báo trước lần đó. Không trả cột "Đóng góp thêm" vì dùng để đánh giá cá nhân.
 */
function lichSuDauViec_(loc, demo) {
  var pctFmts = function (def, cot) {
    var sh = sheet_(def), last = sh.getLastRow();
    var f = last >= 2 ? sh.getRange(2, def.head.indexOf(cot) + 1, last - 1, 1).getNumberFormats() : [];
    return function (row) { return (f[row - 2] || [''])[0]; };
  };
  var fmtG = pctFmts(SH.GANTT_DB, 'Pct_HoanThanh'), fmtC = pctFmts(SH.CAP_NHAT, '% hoàn thành');
  var chu = function (v) { return String(v == null ? '' : v).trim(); };
  var ten = {}, theo = {}, hasChild = {};
  members_().forEach(function (m) { ten[m.ma] = demo ? m.ma + ' – ' + tenHien_(m, true) : m.hoTen; });
  var all = read_(SH.GANTT_DB);
  all.forEach(function (r) { if (r['Parent']) hasChild[chu(r['Parent'])] = true; });
  var rows = all.filter(function (r) {
    var wbs = chu(r['WBS']);
    return wbs && !hasChild[wbs] && String(r['Row_Type'] || 'task').toLowerCase() === 'task' && loc(r);
  }).map(function (r) {
    var x = { wbs: chu(r['WBS']), ten: chu(r['Task_Name']), han: ymdCell_(r['End_Date']), tt: r['TrangThai'] || 'Chưa bắt đầu',
      pct: normalizePct_(r['Pct_HoanThanh'], fmtG(r._row)), ls: [] };
    theo[x.wbs] = x;
    return x;
  });
  read_(SH.CAP_NHAT).forEach(function (r) {
    var x = theo[chu(r['Mã ĐV'])], t = x && thoiDiemCapNhat_(r['Thời điểm']);
    if (!t) return;
    var tt = chu(r['Trạng thái']), pct = chu(r['% hoàn thành']);
    pct = /^\d+([.,]\d+)?\s*%?$/.test(pct) ? normalizePct_(pct, fmtC(r._row)) : '';
    if (/^Hoàn thành/.test(tt)) pct = 100;
    x.ls.push({ t: t.getTime(), luc: Utilities.formatDate(t, TZ, 'HH:mm dd/MM/yyyy'), nguoi: chu(ten[r['Mã TV']] || r['Mã TV']), tt: tt, pct: pct, pctTruoc: '',
      viec: chu(r['Việc đã làm']), buoc: chu(r['Bước tiếp theo']), vuong: chu(r['Vướng mắc']), rui: chu(r['Mức rủi ro']),
      ngay: ymdCell_(r['Ngày dự kiến xong']), link: chu(r['Link sản phẩm']) });
  });
  rows.forEach(function (x) {
    var truoc = '';
    x.ls.sort(function (a, b) { return a.t - b.t; });
    x.ls.forEach(function (c) { c.pctTruoc = truoc; if (c.pct !== '') truoc = c.pct; });
    x.ls.reverse();
    if (x.ls.length > LICH_SU_TOI_DA) { x.ls = x.ls.slice(0, LICH_SU_TOI_DA); x.cat = true; }
  });
  return rows;
}
/** Chữ người dùng nhập, bỏ khoảng trắng thừa. Bắt đầu bằng = hoặc + sẽ bị Google Sheet hiểu là công thức: thêm dấu ' để giữ nguyên là chữ. */
function chuAnToan_(v) { var s = String(v == null ? '' : v).trim().slice(0, 2000); return /^[=+]/.test(s) ? "'" + s : s; }
/** Dòng nhập trực tiếp trên War Room → cùng dạng với Phieu.parse() (kiểm tra lại mọi ô ở máy chủ). */
function phieuTuNhap_(rows, moc, maTV) {
  if (!Array.isArray(rows) || !rows.length) throw new Error('Chưa có đầu việc nào được sửa.');
  if (rows.length > 500) throw new Error('Quá nhiều dòng trong một lần lưu. Vui lòng dùng phiếu Excel.');
  moc = Number(moc);
  if (!isFinite(moc) || moc <= 0) throw new Error('Thiếu thời điểm mở danh sách. Vui lòng tải lại danh sách.');
  var loi = [];
  var chu = chuAnToan_;
  return { kieu: 'nhap', maTV: maTV, moc: moc, loi: loi, rows: rows.map(function (r) {
    r = r || {};
    var wbs = String(r.wbs || '').trim(), x = { wbs: wbs, tt: String(r.tt || ''), pct: Phieu.toPct(r.pct), viec: chu(r.viec), buoc: chu(r.buoc),
      ngay: Phieu.toYmd(r.ngay), rui: String(r.rui || ''), vuong: chu(r.vuong), link: chu(r.link) };
    if (x.tt && Phieu.TRANG_THAI.indexOf(x.tt) < 0) { loi.push(wbs + ': Trạng thái không hợp lệ, bỏ qua ô này.'); x.tt = ''; }
    if (x.rui && Phieu.RUI_RO.indexOf(x.rui) < 0) { loi.push(wbs + ': Mức rủi ro không hợp lệ, bỏ qua ô này.'); x.rui = ''; }
    if (r.pct !== undefined && r.pct !== '' && x.pct == null) loi.push(wbs + ': % hoàn thành không phải số, bỏ qua ô này.');
    if (r.ngay && !x.ngay) loi.push(wbs + ': Ngày dự kiến xong không đọc được, bỏ qua ô này.');
    return x;
  }) };
}
/** Thêm thời điểm cập nhật gần nhất vào các dòng phiếu. */
function themCapNhatLuc_(viec) {
  var luc = {};
  read_(SH.GANTT_DB).forEach(function (r) { var d = asDate_(r['CapNhatLuc']); luc[String(r['WBS']).trim()] = d ? d.getTime() : 0; });
  viec.forEach(function (v) { v.capNhatLuc = luc[v.wbs] || 0; });
}
/** base64 .xlsx → Phieu.parse(). */
function docPhieuB64_(b64) {
  b64 = String(b64 || '');
  if (!b64 || b64.length > 8 * 1024 * 1024) throw new Error('File trống hoặc quá lớn (tối đa ~6 MB).');
  var entries;
  try { entries = Utilities.unzip(Utilities.newBlob(Utilities.base64Decode(b64), 'application/zip', 'phieu.zip')); }
  catch (e) { throw new Error('File không đọc được: cần file Excel .xlsx (không phải .xls, .csv hay file đang khóa).'); }
  var files = {};
  entries.forEach(function (b) { var n = String(b.getName()); if (/\.(xml|rels)$/i.test(n)) files[n] = b.getDataAsString('UTF-8'); });
  return Phieu.parse(files);
}
/**
 * Ghi các dòng đã đổi của phiếu. allowed: { wbs: dòng hiện tại }. moc (ms, thời điểm tải phiếu): dòng đã được
 * cập nhật SAU mốc này (cur.capNhatLuc) thì bỏ qua và báo lại, tránh ghi đè cập nhật mới hơn của người khác.
 */
function apDungPhieu_(p, allowed, maTV, moc) {
  var capNhat = [], khongDoi = 0, boQua = [];
  p.rows.forEach(function (r) {
    var cur = allowed[r.wbs];
    if (!cur) { boQua.push(r.wbs + ': không thuộc phần bạn cập nhật, hoặc đã Hoàn thành.'); return; }
    var doi = (r.tt && r.tt !== cur.tt) || (r.pct != null && r.pct !== cur.pct) || (r.buoc && r.buoc !== cur.buoc) || (r.ngay && r.ngay !== cur.ngay) ||
      (r.rui && r.rui !== cur.rui) || (r.link && r.link !== cur.link) || r.viec || r.vuong;
    if (!doi) { khongDoi++; return; }
    if (moc != null && cur.capNhatLuc && cur.capNhatLuc > moc) {
      boQua.push(r.wbs + ': đã có cập nhật lúc ' + Utilities.formatDate(new Date(cur.capNhatLuc), TZ, 'HH:mm dd/MM') +
        ', sau khi tải phiếu này. Chưa ghi dòng này: vui lòng tải phiếu mới rồi nhập lại.');
      return;
    }
    ghiCapNhat_({ maTV: maTV, maDV: r.wbs, tt: r.tt, pct: r.pct == null ? '' : r.pct, link: r.link && r.link !== cur.link ? r.link : '',
      viec: r.viec, vuong: r.vuong, dongGop: '', buoc: r.buoc, ngay: r.ngay, rui: r.rui });
    capNhat.push(r.wbs);
  });
  return { ok: true, capNhat: capNhat, khongDoi: khongDoi, boQua: boQua, loi: p.loi };
}
/**
 * Link mailto: mở sẵn email mới trong Outlook (người nhận, CC, tiêu đề, nội dung). Nội dung dạng chữ thường;
 * nếu link quá dài cho Windows (~2000 ký tự) thì dùng nội dung rút gọn (vẫn giữ link phiếu và link War Room).
 */
/** Danh sách đầu việc quá hạn / đến hạn trong 7 ngày tới (chữ thường, cho email riêng từng người). */
function nhacHan_(pl) {
  var dong = function (v) { return '- ' + v.wbs + ' ' + v.ten + ' – hạn ' + Reports.dmy(v.han) + ', đã xong ' + (Number(v.pct) || 0) + '%'; };
  var nhom = function (tieuDe, ds) {
    if (!ds.length) return '';
    var them = ds.length > 15 ? '\n- … và ' + (ds.length - 15) + ' đầu việc khác (xem trong phiếu)' : '';
    return '\n\n' + tieuDe + ' (' + ds.length + '):\n' + ds.slice(0, 15).map(dong).join('\n') + them;
  };
  return nhom('Đầu việc QUÁ HẠN, đề nghị ưu tiên xử lý', pl.quaHan) + nhom('Đầu việc ĐẾN HẠN trong 7 ngày tới', pl.sapDen);
}
/** Đầu việc đã có bản cập nhật (Form hoặc phiếu Excel) từ 00:00 thứ Hai tuần này. */
function daCapNhatTuan_() {
  var tu = Core.atLocal(Reports.mondayOf(Core.ymdOf(new Date())), '00:00').getTime(), m = {};
  read_(SH.CAP_NHAT).forEach(function (r) { var t = asDate_(r['Thời điểm']); if (t && t.getTime() >= tu) m[String(r['Mã ĐV']).trim()] = true; });
  return m;
}
/** Yêu cầu xác nhận đang chờ, theo Mã TV người xác nhận. */
function choXacNhanTheoTV_() {
  var m = {};
  read_(SH.XAC_NHAN).forEach(function (r) {
    if (r['Trạng thái'] !== Core.ST.CHO) return;
    var k = r['Mã TV xác nhận'];
    (m[k] = m[k] || []).push({ ma: r['Mã XN'], tieuDe: r['Tiêu đề'], han: asDate_(r['Hạn']) });
  });
  return m;
}
/** Dữ liệu email tổng hợp "Việc cần làm": mọi người phải nhập liệu, đầu việc chưa xong của từng người. */
function viecCanLamData_() {
  var han = phieuHan_(), cfg = cfg_(), tbTen = {};
  read_(SH.TIEU_BAN).forEach(function (t) { tbTen[t['Mã TB']] = t['Tên tiểu ban']; });
  var nguoiCapNhat = nguoiCapNhatFn_(), daCN = daCapNhatTuan_(), xn = choXacNhanTheoTV_();
  var url = webUrl_(), tok = url ? phieuTokens_() : {}, wr = warRoomLinks_(cfg);
  var nguoi = members_().filter(phaiNhapLieu_).map(function (m) {
    return { ma: m.ma, hoTen: m.hoTen, email: m.email, tb: tbTen[m.maTB] || m.maTB || '', choXN: xn[m.ma] || [],
      link: url && tok[m.ma] ? linkCaNhan_(url, tok[m.ma], wr) : '',
      viec: phieuDauViec_(m, nguoiCapNhat).map(function (v) { return { wbs: v.wbs, ten: v.ten, han: v.han, pct: v.pct, ttCu: v.ttCu, daCapNhat: !!daCN[v.wbs] }; }) };
  });
  var form = String(cfg['FORM_CAP_NHAT_URL'] || '').trim();
  return { cfg: { hopThuChung: cfg['HOP_THU_CHUNG'], dashboardUrl: warRoomLinks_(cfg).dashboard }, formUrl: /^https:\/\/\S+$/.test(form) ? form : '', hanTxt: han.gio + ' thứ Sáu ' + han.ymd.split('-').reverse().join('/'), hanYmd: han.ymd, nguoi: nguoi };
}
/** Menu: email tổng hợp việc cần làm của mọi người (bảng theo người), xem rồi tải bản nháp .eml. */
function menuViecCanLam() { showReport_('Việc cần làm – tổng hợp mọi người', Reports.viecCanLam(viecCanLamData_(), new Date())); }
// ───────────── báo cáo từng tiểu ban ─────────────
/**
 * Người phụ trách tiểu ban (nhận báo cáo và email nhắc của cả tiểu ban): Trưởng tiểu ban và người báo cáo đã chọn.
 * Đổi ở CauHinh.NHAN_BAO_CAO_TIEU_BAN: "Cả hai" (mặc định) | "Người báo cáo" (chưa chọn ai thì gửi Trưởng) | "Trưởng tiểu ban".
 */
function tbPhuTrach_(maTB, mem, dauMoi, cheDo) {
  var laTruong = function (m) { return m.maTB === maTB && /trưởng/i.test(m.vaiTro); }, chon = dauMoi[maTB] || [];
  var truong = mem.filter(laTruong), bao = mem.filter(function (m) { return chon.indexOf(m.ma) >= 0; });
  if (/^trưởng/i.test(cheDo)) return truong;
  if (/^người báo cáo/i.test(cheDo)) return bao.length ? bao : truong;
  return truong.concat(bao.filter(function (m) { return !laTruong(m); }));
}
/** Dữ liệu báo cáo của mọi tiểu ban có đầu việc (đọc Sheet một lần). Xem mô tả các trường ở Reports.js. */
function tbBaoCaoData_() {
  var d = reportData_(), cfg = cfg_(), wr = warRoomLinks_(cfg), han = phieuHan_();
  var nhap = d.thanhVien.filter(phaiNhapLieu_), dauMoi = dauMoiTB_(), ten = {};
  d.thanhVien.forEach(function (m) { ten[m.ma] = m.hoTen; });
  var them = {};
  read_(SH.GANTT_DB).forEach(function (r) { them[String(r['WBS']).trim()] = r; });
  var tu = Core.atLocal(Reports.mondayOf(Core.ymdOf(new Date())), '00:00').getTime(), cn = {};
  // Mỗi đầu việc lấy bản cập nhật mới nhất trong tuần; ô bản sau để trống thì giữ nội dung bản trước
  read_(SH.CAP_NHAT).forEach(function (r) {
    var t = asDate_(r['Thời điểm']), w = String(r['Mã ĐV']).trim();
    if (!t || t.getTime() < tu) return;
    var c = cn[w] = cn[w] || { wbs: w };
    var dat = function (k, v) { if (v !== '' && v != null) c[k] = v; };
    dat('nguoiNop', ten[r['Mã TV']] || r['Mã TV']); dat('viec', r['Việc đã làm']); dat('buoc', r['Bước tiếp theo']); dat('vuong', r['Vướng mắc']);
  });
  var la = d.dauViec.filter(function (v) { return v.maTB && !v.isSummary; }).map(function (v) {
    var r = them[v.ma] || {};
    return { wbs: v.ma, ten: v.ten, maTB: v.maTB, han: v.han ? Core.ymdOf(v.han) : '', pct: v.pct, ttCu: v.trangThai, luc: v.xongLuc,
      nguoi: r['Loai_PhuTrach'] === 'Tiểu ban' ? [] : String(v.phuTrach || '').split(/[\s,;\/]+/).filter(function (x) { return ten[x]; }).map(function (x) { return ten[x]; }),
      rui: String(r['MucRuiRo'] || ''), buoc: String(r['BuocTiepTheo'] || ''), daCapNhat: !!cn[v.ma] };
  });
  return d.tieuBan.filter(function (t) { return t.ma; }).map(function (t) {
    var cua = la.filter(function (v) { return v.maTB === t.ma; }), xong = cua.filter(function (v) { return v.ttCu === 'Hoàn thành'; });
    return {
      cfg: { hopThuChung: cfg['HOP_THU_CHUNG'], dashboardUrl: wr.dashboard }, tb: { ma: t.ma, ten: t.ten },
      nhan: tbPhuTrach_(t.ma, nhap, dauMoi, String(cfg['NHAN_BAO_CAO_TIEU_BAN'] || '').trim()), hanTxt: han.gio + ' thứ Sáu ' + han.ymd.split('-').reverse().join('/'),
      capNhatUrl: wr.dashboard ? wr.dashboard.split('#')[0] + '#capnhat' : '',
      tong: { soViec: cua.length, hoanThanh: xong.length, pct: cua.length ? Math.round(cua.reduce(function (a, v) { return a + (Number(v.pct) || 0); }, 0) / cua.length) : 0 },
      viec: cua.filter(function (v) { return v.ttCu !== 'Hoàn thành'; }),
      xong: xong.filter(function (v) { return v.luc && v.luc.getTime() >= tu; }),
      capNhat: cua.filter(function (v) { return cn[v.wbs]; }).map(function (v) { return Object.assign({ ten: v.ten, tt: v.ttCu, pct: v.pct }, cn[v.wbs]); }),
      choXN: d.xacNhan.filter(function (x) { return x.trangThai === Core.ST.CHO && x.maTB === t.ma; }),
      lich: d.lich.filter(function (l) { return l.maTB === t.ma; }),
    };
  });
}
/** Email báo cáo của từng tiểu ban: [{ ma, ten, soViec, nhan, mail | loi }]. loai: 'tuan' | 'congviec' (chỉ tiểu ban còn đầu việc chưa xong). */
function baoCaoTB_(loai) {
  var now = new Date();
  return tbBaoCaoData_().filter(function (d) { return loai === 'tuan' ? d.tong.soViec : d.viec.length; }).map(function (d) {
    var x = { ma: d.tb.ma, ten: d.tb.ten, soViec: d.viec.length, nhan: d.nhan.map(function (m) { return m.hoTen + (m.email ? '' : ' (chưa có email)'); }) };
    try { x.mail = loai === 'tuan' ? Reports.tuanTB(d, now) : Reports.congViecTB(d, now); } catch (e) { x.loi = e.message; }
    return x;
  });
}
/** Menu: xem và tải báo cáo tuần / báo cáo công việc của từng tiểu ban. */
function menuBaoCaoTB() {
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('BaoCaoTB').setWidth(1100).setHeight(760), 'Báo cáo từng tiểu ban');
}
/** Dữ liệu cho hộp thoại: mọi tiểu ban theo loại báo cáo đang chọn (kèm nội dung email để xem trước). */
function baoCaoTBData(loai) { return baoCaoTB_(loai === 'tuan' ? 'tuan' : 'congviec'); }
/** Tải báo cáo của mọi tiểu ban trong một file .zip (mỗi tiểu ban một file .eml). */
function baoCaoTBZip(loai) {
  var ds = baoCaoTBData(loai).filter(function (x) { return x.mail; });
  if (!ds.length) throw new Error('Không có báo cáo nào có người nhận.');
  var blobs = ds.map(function (x) { return Utilities.newBlob(emlTuEmail_(x.mail), 'message/rfc822', tenFileEml_(x.ma, x.ma + ' ' + x.mail.subject)); });
  var zip = Utilities.zip(blobs, 'Bao cao tieu ban ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HHmm') + '.zip');
  return { n: blobs.length, ten: zip.getName(), b64: Utilities.base64Encode(zip.getBytes()) };
}
function mailtoUrl_(to, cc, subject, body, bodyNgan) {
  var mk = function (b) {
    var q = [];
    if (cc) q.push('cc=' + encodeURIComponent(cc));
    q.push('subject=' + encodeURIComponent(subject));
    q.push('body=' + encodeURIComponent(String(b).replace(/\r?\n/g, '\r\n')));
    return 'mailto:' + encodeURIComponent(to).replace(/%40/g, '@') + '?' + q.join('&');
  };
  var u = mk(body);
  return u.length > 1900 && bodyNgan ? mk(bodyNgan) : u;
}
/** Menu Tổ Thư ký: danh sách link phiếu từng người + email soạn sẵn mở thẳng trong Outlook (hoặc chép để dán). */
function menuLinkPhieu() {
  var url = webUrl_();
  if (!url) return SpreadsheetApp.getUi().alert('Chưa có WEB_APP_URL. Vui lòng triển khai Web app rồi ghi link vào tab CauHinh.');
  var r = emailPhieuTuan_(url);
  var tpl = HtmlService.createTemplateFromFile('PhieuLinks');
  tpl.data = JSON.stringify(r.list).replace(/</g, '\\u003c');
  SpreadsheetApp.getUi().showModalDialog(tpl.evaluate().setWidth(1100).setHeight(720), 'Link phiếu Excel cập nhật tuần – hạn ' + r.hanTxt);
}
/** Hộp thoại Link phiếu: tải email cập nhật tuần dạng .eml (mở bằng Outlook → Gửi). ma rỗng = tất cả (zip). */
function phieuLinkEml(ma) {
  var url = webUrl_();
  if (!url) throw new Error('Chưa có WEB_APP_URL.');
  var ds = emailPhieuTuan_(url).list.filter(function (x) { return x.email && (!ma || x.ma === ma); });
  if (!ds.length) throw new Error(ma ? 'Không tìm thấy email của ' + ma + '.' : 'Không có email nào để tải.');
  var eml = function (x) { return emlTuEmail_({ to: x.email, cc: x.cc, subject: x.subject, html: textToHtml_(x.body) }); };
  if (ma) return { ten: tenFileEml_(ma, ma + ' ' + ds[0].subject), b64: Utilities.base64Encode(eml(ds[0]), Utilities.Charset.UTF_8), mime: 'message/rfc822' };
  var blobs = ds.map(function (x) { return Utilities.newBlob(eml(x), 'message/rfc822', tenFileEml_(x.ma, x.ma + ' ' + x.subject)); });
  var zip = Utilities.zip(blobs, 'Email cap nhat tuan ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HHmm') + '.zip');
  return { ten: zip.getName(), b64: Utilities.base64Encode(zip.getBytes()), mime: 'application/zip', n: blobs.length };
}
/** Email cập nhật tuần cho từng người phải nhập liệu (link phiếu cá nhân + link War Room). Dùng cho menu và hộp thư Outlook. */
function emailPhieuTuan_(url) {
  var tok = phieuTokens_(), han = phieuHan_(), hanTxt = han.gio + ' thứ Sáu ' + han.ymd.split('-').reverse().join('/');
  var tbTen = {};
  read_(SH.TIEU_BAN).forEach(function (t) { tbTen[t['Mã TB']] = t['Tên tiểu ban']; });
  var cfg = cfg_(), nguoiCapNhat = nguoiCapNhatFn_(), wr = warRoomLinks_(cfg), cc = String(cfg['HOP_THU_CHUNG'] || '').trim();
  var formUrl = String(cfg['FORM_CAP_NHAT_URL'] || '').trim();
  if (!/^https:\/\/\S+$/.test(formUrl)) formUrl = '';
  var xemWarRoom = wr.dashboard ? '\n\nTheo dõi tiến độ chung của dự án (Quản lý tiến độ SCP – Tổng quan, Gantt, tiểu ban): ' + wr.dashboard : '';
  var now = new Date();
  var list = members_().filter(phaiNhapLieu_).filter(function (m) { return tok[m.ma]; }).map(function (m) {
    var link = linkCaNhan_(url, tok[m.ma], wr);
    var viec = phieuDauViec_(m, nguoiCapNhat), pl = Reports.phanLoaiViec(viec, now, 7);
    var x = { ma: m.ma, hoTen: m.hoTen, email: m.email, cc: cc, tb: tbTen[m.maTB] || m.maTB || '', soViec: viec.length, link: link,
      soQuaHan: pl.quaHan.length, soSapDen: pl.sapDen.length,
      subject: '[SCP] Cập nhật tiến độ tuần – hạn ' + hanTxt,
      body: 'Kính gửi anh/chị ' + m.hoTen + ',\n\nĐề nghị anh/chị cập nhật tiến độ các đầu việc được giao trước ' + hanTxt + '.' + nhacHan_(pl) + '\n\n' +
        'Mở link cá nhân dưới đây (vui lòng không chuyển tiếp), rồi chọn một trong hai cách:\n' +
        '- Ít đầu việc: "Nhập trực tiếp" → sửa ngay trên trang → "Lưu cập nhật".\n' +
        '- Nhiều đầu việc: "Dùng Excel" → tải phiếu → điền các cột nền trắng → lưu → "Nộp phiếu".\n' + link +
        (formUrl ? '\n\nHoặc nhập trực tiếp trên Form cập nhật tuần: ' + formUrl : '\n\n(Có thể dùng Form cập nhật tuần như trước nếu tiện hơn.)') + xemWarRoom + '\n\nTrân trọng,\nTổ Thư ký dự án SCP' };
    var ngan = 'Kính gửi anh/chị ' + m.hoTen + ',\n\nĐề nghị cập nhật tiến độ trước ' + hanTxt + ' tại link cá nhân:\n' + link +
      (wr.dashboard ? '\n\nQuản lý tiến độ SCP: ' + wr.dashboard : '') + '\n\nTổ Thư ký dự án SCP';
    x.mailto = m.email ? mailtoUrl_(m.email, cc, x.subject, x.body, ngan) : '';
    return x;
  });
  return { list: list, han: han, hanTxt: hanTxt };
}
