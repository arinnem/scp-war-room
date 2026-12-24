/**
 * Chạy setup() MỘT LẦN từ trình soạn thảo Apps Script (chọn hàm setup → Chạy).
 * Khởi tạo 1 bộ dữ liệu chủ duy nhất (5 tab Gantt chuẩn v4 mở rộng cột War Room + các tab quản trị),
 * 2 file vệ tinh (Public thống nhất cho Dashboard & Gantt; Đóng góp hạn chế), 3 Google Form và 3 trigger.
 * Có thể chạy lại an toàn: chỉ tạo phần còn thiếu, không xóa hay nhân đôi dữ liệu.
 */
var LEGACY_MASTER_TABS = ['DauViec', 'Hop', 'LichTuan', 'NgayNghi'];

function setup() {
  var ss = ss_();
  ss.setSpreadsheetTimeZone(TZ);
  Object.keys(SH).forEach(function (k) { ensureSheet_(SH[k]); });
  formats_();
  seed_();
  dienTenKhacTieuBan_();
  cleanupLegacyMasterTabs_();
  var cfg = cfg_();
  if (!cfg['PUBLIC_SHEET_ID']) {
    var pub = SpreadsheetApp.create('Quản lý tiến độ SCP – Public (dữ liệu dashboard & Gantt)');
    pub.setSpreadsheetTimeZone(TZ);
    DriveApp.getFileById(pub.getId()).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    setCfg_('PUBLIC_SHEET_ID', pub.getId());
  }
  if (!cfg['DONGGOP_SHEET_ID']) {
    var dg = SpreadsheetApp.create('Quản lý tiến độ SCP – Đóng góp thành viên (HẠN CHẾ: Ban Triển khai + TT&KSRR)');
    dg.setSpreadsheetTimeZone(TZ);
    var hd = dg.getSheets()[0].setName('HuongDan');
    hd.getRange(1, 1, 6, 1).setValues([
      ['File này chỉ chia sẻ cho Ban Triển khai dự án và Tiểu ban Thanh tra & KSRR. Không chia sẻ công khai.'],
      ['Tab "Tuan dd-mm-yyyy": hệ thống tự tính chiều thứ Sáu; TT&KSRR ghi Nhận xét và đổi Trạng thái duyệt thành "Đã duyệt".'],
      ['Tab "GhiNhanChuDong": hệ thống chép mục "Đóng góp thêm" từ form cập nhật hằng ngày; TT&KSRR ghi Có/Không ở cột Duyệt.'],
      ['Trọng số: tham gia họp 30 · đúng deadline 30 · đúng sản phẩm 30 · chủ động 10 (sửa ở tab CauHinh của file chính).'],
      ['Đúng deadline gồm cả hạn đầu việc và hạn xác nhận; xác nhận "mặc nhiên" tính là không phản hồi đúng hạn.'],
      ['Chỉ số không có dữ liệu trong kỳ được bỏ qua và trọng số chia lại cho các chỉ số còn lại.'],
    ]);
    var cd = dg.insertSheet('GhiNhanChuDong');
    cd.getRange(1, 1, 1, 5).setValues([['Thời điểm', 'Mã TV', 'Nội dung đóng góp thêm', 'Duyệt (Có/Không)', 'Ghi chú TT&KSRR']]).setFontWeight('bold').setBackground('#f5efe0');
    cd.setFrozenRows(1);
    setCfg_('DONGGOP_SHEET_ID', dg.getId());
  }
  wirePublicSheetUrls_();
  createForms_();
  upgradeFormCapNhatTuan_();
  installTriggers_();
  refreshFormChoices();
  publishPublic();
  var c = cfg_();
  var msg = 'Đã cài đặt xong.\n\nForm cập nhật tuần (hạn 14:00 thứ Sáu): ' + c['FORM_CAP_NHAT_URL'] +
    '\nForm đăng ký lịch tuần: ' + c['FORM_LICH_URL'] +
    '\nForm kết luận họp: ' + c['FORM_KET_LUAN_URL'] +
    '\nDashboard: ' + c['DASHBOARD_URL'] +
    '\nBiểu đồ Gantt: ' + c['GANTT_URL'] +
    '\n\nBước tiếp theo: Triển khai → Triển khai mới → Ứng dụng web (Thực thi: Tôi; Ai có quyền truy cập: Bất kỳ ai).';
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { /* chạy từ trình soạn thảo không có UI */ }
  return msg;
}

/**
 * Xóa toàn bộ tab cũ (DauViec/Hop/LichTuan/NgayNghi) và ghi đè sạch 5 tab Gantt bằng dữ liệu chuẩn
 * từ file SCP_Gantt_MVPs_Resilient_Database-v4.xlsx; giữ nguyên DM_ThanhVien, DM_TieuBan, CauHinh, XacNhan.
 */
function replaceWithV4Template() {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = ss_();
    ss.setSpreadsheetTimeZone(TZ);
    Object.keys(SH).forEach(function (k) { ensureSheet_(SH[k]); });
    formats_();
    ensureDefaultConfig_();
    wirePublicSheetUrls_();
    var removedLegacyTabs = cleanupLegacyMasterTabs_();
    var seed = canonicalV4Seed_();
    writeGanttSheets_(seed);
    var cfg = cfg_();
    if (cfg['FORM_CAP_NHAT_ID'] && cfg['FORM_LICH_ID'] && cfg['FORM_KET_LUAN_ID']) {
      refreshFormChoices();
    }
    var publicUpdated = false;
    if (cfg['PUBLIC_SHEET_ID']) {
      publishPublic();
      publicUpdated = true;
    }
    var summary = {
      removedLegacyTabs: removedLegacyTabs,
      items: seed.items.length,
      meetings: seed.meetings.length,
      blocks: seed.blocksRef.length,
      publicUpdated: publicUpdated,
    };
    var msg = 'Đã xóa việc cũ và nạp bộ chuẩn v4 (' + summary.items + ' hạng mục WBS, ' + summary.meetings + ' lịch họp, ' + summary.blocks + ' Block trọng tâm).' +
      (removedLegacyTabs.length ? '\nĐã xóa tab cũ: ' + removedLegacyTabs.join(', ') + '.' : '') +
      (publicUpdated ? '\nĐã cập nhật file Public cho Dashboard & Gantt.' : '\nChưa có PUBLIC_SHEET_ID — hãy chạy setup() để tạo file Public và Google Form.');
    Logger.log(msg);
    try { SpreadsheetApp.getUi().alert(msg); } catch (e) { /* chạy từ trình soạn thảo không có UI */ }
    return summary;
  } finally {
    lock.releaseLock();
  }
}

function cleanupLegacyMasterTabs_() {
  var ss = ss_(), removed = [];
  LEGACY_MASTER_TABS.forEach(function (name) {
    var s = ss.getSheetByName(name);
    if (s && ss.getSheets().length > 1) {
      ss.deleteSheet(s);
      removed.push(name);
    }
  });
  return removed;
}

function wirePublicSheetUrls_() {
  var c0 = cfg_();
  if (!c0['PUBLIC_SHEET_ID']) return;
  ['DASHBOARD_URL', 'GANTT_URL'].forEach(function (k) {
    var raw = c0[k];
    if (!raw) return;
    var u = String(raw);
    if (u.indexOf('sheet=') < 0) {
      setCfg_(k, u + (u.indexOf('?') < 0 ? '?' : '&') + 'sheet=' + c0['PUBLIC_SHEET_ID']);
    }
  });
}

function ensureSheet_(def) {
  var ss = ss_(), s = ss.getSheetByName(def.name);
  if (!s) s = ss.insertSheet(def.name);
  if (s.getLastRow() === 0 && def.head && def.head.length) {
    s.getRange(1, 1, 1, def.head.length).setValues([def.head]).setFontWeight('bold').setBackground('#f5efe0').setWrap(true);
    s.setFrozenRows(1);
  } else if (def.head && def.head.length) {
    ensureTrailingHeaders_(s, def);
  }
  return s;
}
/**
 * Nâng cấp tab đã có dữ liệu: nếu dòng tiêu đề hiện tại khớp phần đầu của bộ cột mới thì chỉ ghi thêm
 * tên các cột mới ở cuối (không dời cột, không đụng dữ liệu). Tiêu đề khác chuẩn thì để nguyên và ghi log.
 */
function ensureTrailingHeaders_(s, def) {
  var cur = s.getRange(1, 1, 1, def.head.length).getValues()[0].map(function (h) { return String(h == null ? '' : h).trim(); });
  var n = 0;
  while (n < def.head.length && cur[n] !== '' && cur[n] === def.head[n]) n++;
  if (n === def.head.length || n === 0) return;
  for (var i = n; i < def.head.length; i++) {
    if (cur[i] !== '' && cur[i] !== def.head[i]) { Logger.log('Tab ' + def.name + ': cột ' + (i + 1) + ' là "' + cur[i] + '", khác chuẩn "' + def.head[i] + '" — không tự sửa.'); return; }
  }
  if (def.head.slice(n).every(function (h, k) { return cur[n + k] === h; })) return;
  s.getRange(1, n + 1, 1, def.head.length - n).setValues([def.head.slice(n)]).setFontWeight('bold').setBackground('#f5efe0').setWrap(true);
}
function isEmpty_(def) { return sheet_(def).getLastRow() < 2; }

/** Bộ dữ liệu chuẩn v4 từ file mẫu SCP_Gantt_MVPs_Resilient_Database-v4.xlsx + cột vận hành War Room. */
function canonicalV4Seed_() {
  var ALL_6 = ['Quy hoạch', 'Quản lý thiết kế', 'Tổng mức đầu tư', 'Giá', 'Đấu thầu', 'Mua sắm'];
  return {
    config: {
      Project_Title: 'Kế hoạch Triển khai Dự án Sun Construction Platform (SCP) — MVPs & 30 ngày',
      Project_Subtitle: 'Tuần 1: Hiện trạng, Đồng bộ 3 cấu phần, 4 Thư viện & Chốt MVPs  |  Tuần 2–5: Chi tiết 6 Block, Lọc/nạp dữ liệu & Dev/Test',
      Default_Start_Date: '2026-12-07',
      Weekend_Code: 11,
      Lead_Badge_Label: 'Đầu mối MVPs',
      Lead_Badge_Value: 'Tiểu ban Số hóa',
      Weekly_Heading: 'Lịch họp Tuần tới (07/12 – 11/12/2026)',
      Weekly_Summary_Goal: 'Mục tiêu cuối tuần: Chốt kế hoạch MVPs, yêu cầu Master data 4 thư viện & bàn giao Deliverables triển khai',
    },
    holidays: [
      { date: '2027-01-01', name: 'Tết Dương lịch 2027' },
    ],
    blocksRef: [
      { Rank: 'Trọng tâm 01', Block: 'Quy hoạch', Group_Tone: 'gold', Owner: 'BĐN / PTDA, Ban QLTK', Wave: 'WBS 3.1', Steps: '0.1, 1.1, 1.2, 1.6 (QHCT 1/500 & vòng lặp)', Layers: 'Nội bộ ↔ Pháp lý (K1, K2, K4, L2)' },
      { Rank: 'Trọng tâm 02', Block: 'Quản lý thiết kế', Group_Tone: 'gold', Owner: 'Ban QLTK', Wave: 'WBS 3.1', Steps: '0.2, 1.1, 3.1 (TKKT/TKBVTC), 5.3C', Layers: 'Nội bộ ↔ Pháp lý (K4, K6, L3) ↔ DVDC DT-01' },
      { Rank: 'Trọng tâm 03', Block: 'Tổng mức đầu tư', Group_Tone: 'gold', Owner: 'Khối XD, BTC', Wave: 'WBS 1.3 → 3.1 → 3.3 → 4.1', Steps: '0.4A/B, 1.3, 2.3, 5.3C · Thư viện TMĐT & Suất ĐT chạy trước', Layers: 'Nội bộ ↔ Pháp lý (K3, K5), cuốn chiếu G0→G5' },
      { Rank: 'Trọng tâm 04', Block: 'Giá', Group_Tone: 'deep', Owner: 'Khối XD, Ban Cung ứng, VPTĐ', Wave: 'WBS 1.3 → 3.2 → 3.3 → 4.1', Steps: '2.3, 3.3 (Dự toán), 4.2 · Thư viện đơn giá chuẩn', Layers: 'Nội bộ ↔ DVDC Đấu thầu & Thanh toán' },
      { Rank: 'Trọng tâm 05', Block: 'Đấu thầu', Group_Tone: 'deep', Owner: 'VPTĐ, Khối XD', Wave: 'WBS 3.2', Steps: '3.3, 4.1–4.3 & 4 luồng DVDC Đấu thầu', Layers: 'Nội bộ ↔ DVDC Đấu thầu xuyên G0–G7 ↔ K7' },
      { Rank: 'Trọng tâm 06', Block: 'Mua sắm', Group_Tone: 'deep', Owner: 'Ban Cung ứng, VPTĐ', Wave: 'WBS 3.2 → 3.3 → 4.1', Steps: '4.1–4.3, 5.2, 5.3A/C · Thư viện NCC & Vật tư', Layers: 'Nội bộ ↔ DVDC Đấu thầu & Thanh toán ↔ SAP/ECM' },
    ],
    meetings: [
      {
        timeLabel: 'Tối T2 · 07/12', wbsLink: '1.1', sessionTitle: 'Báo cáo hiện trạng & demo số hóa',
        pic: 'Tiểu ban Số hóa', supportUnits: 'Ban Dự án, Ban Thư ký, Các Tiểu ban',
        deliverableGoal: 'Thống nhất hiện trạng SCP và kết quả demo làm điểm xuất phát cho tuần triển khai.',
        accent: 'gold', maHop: 'H-20261207-01', maTB: 'TB-SH', ngay: '2026-12-07', gioBatDau: '19:00', gioKetThuc: '20:30',
        loai: 'Họp', diaDiem: 'Phòng họp / Teams', thanhPhan: 'TV06, TV07, TV10', trangThaiHop: 'Dự kiến', maXN: '',
      },
      {
        timeLabel: 'T3 · 08/12', wbsLink: '1.2', sessionTitle: 'Họp đồng bộ 3 cấu phần',
        pic: 'Tiểu ban Số hóa', supportUnits: 'Tiểu ban Quy trình, Đội Dữ liệu, Ban Thư ký',
        deliverableGoal: 'Quy trình – Dữ liệu – Công nghệ align 3 lớp trước khi lập kế hoạch MVPs (giờ họp do Tiểu ban Số hóa chủ trì).',
        accent: 'gold', maHop: 'H-20261208-01', maTB: 'TB-SH', ngay: '2026-12-08', gioBatDau: '14:00', gioKetThuc: '15:30',
        loai: 'Họp', diaDiem: 'Phòng họp / Teams', thanhPhan: 'TV06, TV07, TV10', trangThaiHop: 'Dự kiến', maXN: '',
      },
      {
        timeLabel: 'Tối T4 · 09/12', wbsLink: '1.3', sessionTitle: 'Chốt yêu cầu & Master data 4 thư viện',
        pic: 'Tiểu ban Quy trình', supportUnits: 'Khối XD, Ban Cung ứng, Ban QLTK, BTC, Tiểu ban Số hóa',
        deliverableGoal: 'Chốt yêu cầu cả 4 thư viện (ưu tiên chạy trước TMĐT & suất đầu tư lịch sử/điển hình).',
        accent: 'amber', maHop: 'H-20261209-01', maTB: 'TB-QT', ngay: '2026-12-09', gioBatDau: '19:00', gioKetThuc: '20:30',
        loai: 'Họp', diaDiem: 'Phòng họp / Teams', thanhPhan: 'TV02, TV03', trangThaiHop: 'Dự kiến', maXN: '',
      },
      {
        timeLabel: 'Tối T5 · 10/12', wbsLink: '2.2', sessionTitle: 'Họp chốt kế hoạch MVPs',
        pic: 'Ban QLDA, Ban Thư ký', supportUnits: 'Tiểu ban Số hóa, Ban Chỉ đạo, Các Tiểu ban',
        deliverableGoal: 'Phê duyệt kế hoạch MVPs chi tiết; Thứ Sáu khóa phạm vi và ban hành Deliverables triển khai.',
        accent: 'amber', maHop: 'H-20261210-01', maTB: 'TB-TK', ngay: '2026-12-10', gioBatDau: '19:00', gioKetThuc: '20:30',
        loai: 'Họp', diaDiem: 'Phòng họp / Teams', thanhPhan: 'TV01, TV06, TV09', trangThaiHop: 'Dự kiến', maXN: '',
      },
    ],
    items: [
      {
        wbs: '1', parent: '', type: 'phase', period: 'Tuần 1 · MVPs',
        name: 'Rà soát hiện trạng, đồng bộ 3 cấu phần & chốt yêu cầu 4 thư viện',
        compartment: '3 Cấu phần · Liên tiểu ban', layers: 'Nội bộ · Pháp lý · DVDC',
        start: 1, end: 3, autoRollup: true, mode: 'Nền tảng MVPs', priority: 'Đợt', showGateLine: false, deps: [],
        blocks: ALL_6, milestone: 'Mốc 1: Chốt hiện trạng, đồng bộ 3 cấu phần & yêu cầu 4 thư viện',
        pic: 'Tiểu ban Số hóa, Tiểu ban Quy trình', support: 'Ban Dự án',
        deliverable: 'Biên bản hiện trạng, đồng bộ 3 cấu phần & yêu cầu 4 thư viện',
        notes: 'Ghép Đồng bộ 3 cấu phần lên trước kế hoạch MVPs; chốt yêu cầu & Master data cả 4 thư viện.',
        cauPhan: 'Chung', maTB: 'TB-BTK', phuTrach: '', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '1.1', parent: '1', type: 'task', period: 'Tuần 1 · MVPs',
        name: 'Báo cáo hiện trạng & demo số hóa',
        compartment: 'Công nghệ & Hiện trạng', layers: 'Nội bộ · Pháp lý · DVDC',
        start: 1, end: 1, autoRollup: false, mode: 'Họp & Demo', priority: 'Đường găng', showGateLine: false, deps: [],
        blocks: ALL_6, milestone: '',
        pic: 'Tiểu ban Quy trình & dữ liệu, Tiểu ban Số hóa', support: '',
        deliverable: 'Biên bản hiện trạng hệ thống & kết quả Demo số hóa',
        notes: 'Tổ chức ngay tối Thứ Hai 07/12 để thống nhất hiện trạng trước khi đồng bộ 3 cấu phần.',
        cauPhan: 'Số hóa', maTB: 'TB-SH', phuTrach: 'TV07', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '1.2', parent: '1', type: 'task', period: 'Tuần 1 · MVPs',
        name: 'Họp đồng bộ 3 cấu phần',
        compartment: 'Quy trình · Dữ liệu · Công nghệ', layers: 'Nội bộ · Pháp lý · DVDC',
        start: 2, end: 2, autoRollup: false, mode: 'Họp đồng bộ', priority: 'Đường găng', showGateLine: false, deps: ['1.1'],
        blocks: ALL_6, milestone: '',
        pic: 'Tiểu ban Số hóa', support: 'Tiểu ban Quy trình & dữ liệu, Tiểu ban Thư ký',
        deliverable: 'Biên bản đồng bộ 3 cấu phần trên 3 lớp',
        notes: '3 cấu phần align trước khi lập kế hoạch MVPs; thời gian họp chi tiết ngày Thứ Ba do Tiểu ban Số hóa chủ trì.',
        cauPhan: 'Số hóa', maTB: 'TB-SH', phuTrach: 'TV07', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '1.3', parent: '1', type: 'task', period: 'Tuần 1 · MVPs',
        name: 'Chốt yêu cầu & Master data 4 thư viện',
        compartment: 'Quy trình & Dữ liệu', layers: 'Nội bộ · Pháp lý · DVDC',
        start: 1, end: 3, autoRollup: false, mode: 'Song song', priority: 'Đường găng', showGateLine: false, deps: ['1.1'],
        blocks: ['Tổng mức đầu tư', 'Giá', 'Mua sắm', 'Quản lý thiết kế'], milestone: '',
        pic: 'Tiểu ban Quy trình & dữ liệu', support: 'Khối XD, Ban Cung ứng, Ban QLTK, BTC, Tiểu ban Số hóa',
        deliverable: 'Bộ yêu cầu & Master data 4 thư viện (TMĐT/Suất ĐT chạy trước)',
        notes: 'Phủ toàn bộ 4 thư viện dùng chung; Tiểu ban Quy trình chạy trước TMĐT & suất đầu tư lịch sử/điển hình để chốt tối Thứ Tư.',
        cauPhan: 'Dữ liệu', maTB: 'TB-DL', phuTrach: 'TV05', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '2', parent: '', type: 'phase', period: 'Tuần 1 · MVPs',
        name: 'Xây dựng, chốt kế hoạch MVPs & khóa Deliverables',
        compartment: 'Tiểu ban Số hóa · Ban Thư ký', layers: 'Nội bộ · Pháp lý · DVDC',
        start: 2, end: 5, autoRollup: true, mode: 'Khóa MVPs', priority: 'Đợt', showGateLine: true, deps: ['1.2', '1.3'],
        blocks: ALL_6, milestone: 'Mốc 2: Chốt kế hoạch MVPs & ban hành Deliverables triển khai',
        pic: 'Tiểu ban Số hóa, Ban Thư ký', support: 'Toàn bộ các Tiểu ban',
        deliverable: 'Kế hoạch MVPs phê duyệt, phạm vi 6 Block & Bảng Deliverables',
        notes: 'Gối đầu ngay sau đồng bộ 3 cấu phần để lập MVPs kịp họp chốt tối Thứ Năm và khóa phạm vi triển khai.',
        cauPhan: 'Chung', maTB: 'TB-BTK', phuTrach: '', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '2.1', parent: '2', type: 'task', period: 'Tuần 1 · MVPs',
        name: 'Xây dựng kế hoạch MVPs chi tiết',
        compartment: 'Tiểu ban Số hóa (BA)', layers: 'Nội bộ · Pháp lý · DVDC',
        start: 2, end: 4, autoRollup: false, mode: 'Gối đầu', priority: 'Đường găng', showGateLine: false, deps: ['1.2'],
        blocks: ALL_6, milestone: '',
        pic: 'Tiểu ban Số hóa', support: 'Toàn bộ các Tiểu ban',
        deliverable: '- Nội dung thống nhất giữa 03 cấu phần: Quy trình, Dữ liệu, Số hóa.\n- Dự thảo Kế hoạch MVPs: phân kỳ 6 Block & điều kiện triển khai',
        notes: 'Đầu mối BA làm việc trực tiếp với các Tiểu ban sau buổi đồng bộ 3 cấu phần để hình thành kế hoạch MVPs sát thực tế.',
        cauPhan: 'Số hóa', maTB: 'TB-SH', phuTrach: 'TV10', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '2.2', parent: '2', type: 'task', period: 'Tuần 1 · MVPs',
        name: 'Họp chốt kế hoạch MVPs',
        compartment: 'Ban Dự án & Ban Thư ký', layers: 'Nội bộ · Pháp lý · DVDC',
        start: 4, end: 4, autoRollup: false, mode: 'Họp chốt', priority: 'Đường găng', showGateLine: false, deps: ['1.3', '2.1'],
        blocks: ALL_6, milestone: '',
        pic: 'Tiểu ban Thư ký', support: 'Toàn bộ các Tiểu ban',
        deliverable: 'Biên bản chốt Kế hoạch MVPs, ưu tiên 6 Block & 4 thư viện',
        notes: 'Phiên chốt trọng tâm Tuần 1 vào tối Thứ Năm: hợp nhất đồng bộ 3 cấu phần, yêu cầu 4 thư viện và kế hoạch MVPs.',
        cauPhan: 'Quy trình', maTB: 'TB-TK', phuTrach: 'TV09', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '2.3', parent: '2', type: 'task', period: 'Tuần 1 · MVPs',
        name: 'Chốt phạm vi, nhân sự tăng cường & Deliverables',
        compartment: 'Ban Thư ký & Nhân sự', layers: 'Nội bộ · Pháp lý · DVDC',
        start: 5, end: 5, autoRollup: false, mode: 'Tuần tự hội tụ', priority: 'Đường găng', showGateLine: false, deps: ['2.2'],
        blocks: ALL_6, milestone: '',
        pic: 'Tiểu Ban Thư ký', support: 'Toàn bộ các Tiểu ban',
        deliverable: 'Bảng Deliverables & danh sách nhân sự bổ sung',
        notes: 'Khóa cứng phạm vi 6 Block & 4 thư viện, mở khóa đồng thời Nhóm 3 và luồng 4.1 (Lọc, nạp dữ liệu).',
        cauPhan: 'Quy trình', maTB: 'TB-TK', phuTrach: 'TV09', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '3', parent: '', type: 'phase', period: 'Tuần 2–3 · Thiết kế',
        name: 'Thiết kế chi tiết 6 Block ưu tiên & Form 4 thư viện',
        compartment: 'Liên tiểu ban · 3 Cấu phần', layers: 'Nội bộ · Pháp lý · DVDC',
        start: 6, end: 15, autoRollup: true, mode: 'Thiết kế chi tiết', priority: 'Đợt', showGateLine: true, deps: ['2.3'],
        blocks: ALL_6, milestone: 'Mốc 3: Nghiệm thu trọn gói đặc tả 6 Block & Form 4 thư viện',
        pic: 'Các Tiểu ban, Ban Thư ký', support: 'Toàn bộ các Tiểu ban',
        deliverable: 'Trọn bộ BRD, Workflow 3 lớp (duyệt ≤3 cấp) & Form upload 4 thư viện',
        notes: 'Triển khai thiết kế sâu theo kế hoạch MVPs đã chốt; tách riêng 3.3 Form upload 4 thư viện để mở khóa sớm luồng 4.1.',
        cauPhan: 'Chung', maTB: 'TB-BTK', phuTrach: '', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '3.1', parent: '3', type: 'task', period: 'Tuần 2–3 · Thiết kế',
        name: 'Thiết kế chi tiết Quy hoạch, Quản lý thiết kế & TMĐT',
        compartment: 'Quy trình & Dữ liệu', layers: 'Nội bộ · Pháp lý',
        start: 6, end: 14, autoRollup: false, mode: 'Song song', priority: 'Đường găng', showGateLine: false, deps: ['2.3'],
        blocks: ['Quy hoạch', 'Quản lý thiết kế', 'Tổng mức đầu tư'], milestone: '',
        pic: 'Tiểu Ban G1, G2', support: 'Toàn bộ các Tiểu ban',
        deliverable: 'Đặc tả luồng và bước chi tiết',
        notes: 'Bàn giao gối đầu phần lõi sang 4.2 (Dev & Test từ T+11) và hoàn thiện toàn văn trước phiên nghiệm thu 3.4.',
        cauPhan: 'Quy trình', maTB: 'TB-QT', phuTrach: 'TV03', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '3.2', parent: '3', type: 'task', period: 'Tuần 2–3 · Thiết kế',
        name: 'Thiết kế chi tiết Giá, Đấu thầu & Mua sắm',
        compartment: 'Quy trình & Dữ liệu', layers: 'Nội bộ · DVDC',
        start: 6, end: 14, autoRollup: false, mode: 'Song song', priority: 'Cao', showGateLine: false, deps: ['2.3'],
        blocks: ['Giá', 'Đấu thầu', 'Mua sắm'], milestone: '',
        pic: 'Tiểu Ban G4', support: 'Toàn bộ các Tiểu ban',
        deliverable: 'Đặc tả bước 3.3, 4.1–4.3 & 2 DVDC Đấu thầu, Thanh toán',
        notes: 'Chốt ranh giới chủ trì bước 3.3 và các điểm gọi DVDC xuyên G0–G7.',
        cauPhan: 'Quy trình', maTB: 'TB-QT', phuTrach: 'TV02', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '3.3', parent: '3', type: 'task', period: 'Tuần 2–3 · Thiết kế',
        name: 'Xây dựng Form upload 4 thư viện',
        compartment: 'Dữ liệu & Công nghệ', layers: 'Nội bộ · DVDC',
        start: 6, end: 8, autoRollup: false, mode: 'Song song (Ưu tiên sớm)', priority: 'Đường găng', showGateLine: false, deps: ['1.3', '2.3'],
        blocks: ['Tổng mức đầu tư', 'Giá', 'Mua sắm', 'Quản lý thiết kế'], milestone: '',
        pic: 'Tiểu Ban tương ứng với loại form mẫu', support: 'Toàn bộ các Tiểu ban',
        deliverable: 'Form upload 4 thư viện (kèm bộ trường chuẩn trên Dev)',
        notes: 'Hoàn thiện sớm trong 3 ngày đầu (T+6–T+8) trên môi trường Dev để mở khóa ngay luồng nạp dữ liệu gốc (4.1).',
        cauPhan: 'Dữ liệu', maTB: 'TB-DL', phuTrach: 'TV05', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '3.4', parent: '3', type: 'task', period: 'Tuần 2–3 · Thiết kế',
        name: 'Rà soát chéo & nghiệm thu gói đặc tả 6 Block',
        compartment: 'Ban Thư ký & Ban Dự án', layers: 'Nội bộ · Pháp lý · DVDC',
        start: 15, end: 15, autoRollup: false, mode: 'Tuần tự hội tụ', priority: 'Đường găng', showGateLine: false, deps: ['3.1', '3.2', '3.3'],
        blocks: ALL_6, milestone: '',
        pic: 'Tiểu Ban Thư ký', support: 'Toàn bộ các Tiểu ban',
        deliverable: 'Biên bản thống nhất BRD, Master Data & Workflow',
        notes: 'Khóa toàn bộ đặc tả 6 Block & Form 4 thư viện làm chuẩn kiểm thử tổng thể cho Nhóm 4.',
        cauPhan: 'Quy trình', maTB: 'TB-TK', phuTrach: 'TV09', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '4', parent: '', type: 'phase', period: 'Nhóm 4 · Dự kiến (25n)',
        name: 'Lọc, nạp dữ liệu & Dev/Test MVPs (Dự kiến)',
        compartment: 'Dữ liệu · Công nghệ · Kiểm thử', layers: 'Nội bộ · Pháp lý · DVDC',
        start: 6, end: 30, autoRollup: true, mode: 'Gối đầu (Dự kiến)', priority: 'Dự kiến', showGateLine: false, deps: ['2.3', '3.1', '3.2', '3.3'],
        blocks: ALL_6, milestone: 'Mốc 4: Hoàn tất dữ liệu 4 thư viện & Dev/Test đầu cuối MVPs',
        pic: 'Tiểu ban Số hóa, Các Tiểu ban', support: 'Ban Thư ký, Ban QLDA, Đội nhập liệu',
        deliverable: 'Dữ liệu sạch 4 thư viện & Hệ thống Dev/Test vận hành MVPs',
        notes: 'Kéo sớm theo nhịp kế hoạch: 4.1 chạy ngay từ T+6 (gắn Form 3.3), 4.2 gối đầu từ T+11 đến T+30.',
        cauPhan: 'Chung', maTB: 'TB-BTK', phuTrach: '', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '4.1', parent: '4', type: 'task', period: 'Nhóm 4 · Dự kiến (25n)',
        name: 'Lọc, nạp dữ liệu cho 4 thư viện & danh mục dự án',
        compartment: 'Dữ liệu', layers: 'Nội bộ · Pháp lý',
        start: 6, end: 25, autoRollup: false, mode: 'Gối đầu (Dự kiến)', priority: 'Dự kiến', showGateLine: false, deps: ['1.3', '2.3', '3.3'],
        blocks: ['Tổng mức đầu tư', 'Giá', 'Mua sắm', 'Quản lý thiết kế'], milestone: '',
        pic: 'Tiểu ban Thư ký, Tiểu ban Số hóa', support: 'Đội nhập liệu, Đội Dữ liệu, Tiểu ban Quy trình & dữ liệu',
        deliverable: 'Dữ liệu sạch 4 thư viện (TMĐT/Suất ĐT trước) & DM ~200 dự án',
        notes: 'Chạy trước thư viện TMĐT & suất đầu tư; sử dụng Form upload từ 3.3 để nạp dữ liệu sạch phục vụ kiểm thử E2E.',
        cauPhan: 'Dữ liệu', maTB: 'TB-DL', phuTrach: 'TV04', trangThai: 'Chưa bắt đầu', pct: 0,
      },
      {
        wbs: '4.2', parent: '4', type: 'task', period: 'Nhóm 4 · Dự kiến (25n)',
        name: 'Dev, test & chạy thử nghiệm theo kế hoạch từng block',
        compartment: 'Công nghệ & Kiểm thử', layers: 'Nội bộ · Pháp lý · DVDC',
        start: 11, end: 30, autoRollup: false, mode: 'Gối đầu (Dự kiến)', priority: 'Dự kiến', showGateLine: false, deps: ['3.1', '3.2', '3.3', '4.1'],
        blocks: ALL_6, milestone: '',
        pic: 'Tiểu ban Số hóa', support: 'Toàn bộ các Tiểu ban',
        deliverable: 'Các bản dev được hoàn thiện và thử nghiệm',
        notes: 'Khởi chạy gối đầu từ T+11 theo kế hoạch MVPs; tích hợp dữ liệu thực từ 4.1 chạy thử nghiệm đầu cuối (dự án chuẩn & ngoại lệ).',
        cauPhan: 'Số hóa', maTB: 'TB-SH', phuTrach: 'TV06', trangThai: 'Chưa bắt đầu', pct: 0,
      },
    ],
  };
}

function ensureDefaultConfig_() {
  var existing = cfg_();
  var defaults = [
    ['HOP_THU_CHUNG', 'scp.hub@sungroup.com.vn', 'Luôn CC trong mọi email; là bằng chứng đã gửi'],
    ['GIO_HET_HAN', '17:00', 'Giờ hết hạn xác nhận trong ngày làm việc cuối'],
    ['NHAC_TRUOC_NGAY', 1, 'Soạn email nhắc khi còn số ngày làm việc này'],
    ['TRONG_SO_HOP', 30, 'Trọng số tham gia họp'], ['TRONG_SO_DEADLINE', 30, 'Trọng số đúng deadline'],
    ['TRONG_SO_SANPHAM', 30, 'Trọng số đúng sản phẩm'], ['TRONG_SO_CHUDONG', 10, 'Trọng số chủ động / đóng góp thêm'],
    ['DASHBOARD_URL', 'https://arinnem.github.io/scp-war-room/dashboard/', 'Sau setup: tự gắn ?sheet=<PUBLIC_SHEET_ID>'],
    ['GANTT_URL', 'https://arinnem.github.io/scp-war-room/gantt/', 'Sau setup: tự gắn ?sheet=<PUBLIC_SHEET_ID>'],
    ['WEB_APP_URL', '', 'Tự lấy sau khi Triển khai ứng dụng web; chỉ điền tay nếu cần'],
    ['GIO_HAN_CAP_NHAT_TUAN', GIO_HAN_CAP_NHAT_TUAN, 'Hạn nộp Form "Cập nhật tuần" vào thứ Sáu hằng tuần (HH:mm); dùng để tính "đúng deadline"'],
    ['NHAN_BAO_CAO_TIEU_BAN', 'Cả hai', 'Ai nhận báo cáo và email nhắc của cả tiểu ban: Cả hai (Trưởng + người báo cáo) | Người báo cáo | Trưởng tiểu ban'],
    ['GANTT_SYNC_KEY', token_(), 'Mã bí mật đồng bộ Gantt từ web trang Quản lý tiến độ SCP lên Google Sheet (CHỈ lưu nội bộ, KHÔNG công khai)'],
    ['CHE_DO_DEMO', 'Tắt', 'Bật = trang web không hỏi mã ở bất kỳ đâu: ai có link cũng xem và SỬA được dữ liệu thật. Tắt = cần mã như bình thường. Đổi xong có hiệu lực ngay'],
  ];
  var missing = defaults.filter(function (r) { return existing[r[0]] === undefined; });
  if (missing.length) {
    append_(SH.CAU_HINH, missing.map(function (r) { return { 'Khóa': r[0], 'Giá trị': r[1], 'Ghi chú': r[2] }; }));
  }
}

function seed_() {
  ensureDefaultConfig_();
  if (isEmpty_(SH.LOAI_XN)) append_(SH.LOAI_XN, [
    ['KLH', 'Kết luận cuộc họp', 2, 'Có'], ['YCNV', 'Yêu cầu nghiệp vụ', 3, 'Có'], ['NTSP', 'Nghiệm thu sản phẩm', 3, 'Có'],
  ].map(function (r) { return { 'Mã loại': r[0], 'Tên loại': r[1], 'SLA (ngày làm việc)': r[2], 'Cho phép mặc nhiên đồng ý': r[3] }; }));
  if (isEmpty_(SH.TIEU_BAN)) append_(SH.TIEU_BAN, [
    ['TB-BTK', 'Ban Triển khai dự án', 'Chung'], ['TB-QT', 'Tiểu ban Quy trình', 'Quy trình'], ['TB-DL', 'Tiểu ban Dữ liệu', 'Dữ liệu'],
    ['TB-SH', 'Tiểu ban Số hóa', 'Số hóa'], ['TB-TT', 'Tiểu ban Thanh tra & KSRR', 'Chung'], ['TB-TK', 'Tổ Thư ký dự án SCP', 'Chung'],
  ].map(function (r) { return { 'Mã TB': r[0], 'Tên tiểu ban': r[1], 'Cấu phần chính': r[2], 'Ghi chú': 'MẪU – sửa theo quyết định' }; }));
  if (isEmpty_(SH.THANH_VIEN)) {
    var tv = [
      ['TV01', 'TB-BTK', 'Trưởng ban', 'Trưởng Ban Triển khai', 'Có'], ['TV02', 'TB-QT', 'Trưởng tiểu ban', 'Trưởng Tiểu ban Quy trình', 'Có'],
      ['TV03', 'TB-QT', 'Thành viên', '', 'Không'], ['TV04', 'TB-DL', 'Trưởng tiểu ban', 'Trưởng Tiểu ban Dữ liệu', 'Có'],
      ['TV05', 'TB-DL', 'Thành viên', '', 'Không'], ['TV06', 'TB-SH', 'Trưởng tiểu ban', 'Trưởng Tiểu ban Số hóa', 'Có'],
      ['TV07', 'TB-SH', 'Thành viên', '', 'Không'], ['TV08', 'TB-TT', 'Trưởng tiểu ban', 'Trưởng Tiểu ban Thanh tra & KSRR', 'Có'],
      ['TV09', 'TB-TK', 'Thư ký', 'Tổ Thư ký dự án SCP', 'Không'], ['TV10', 'TB-SH', 'Thành viên', '', 'Không'],
    ];
    append_(SH.THANH_VIEN, tv.map(function (r, i) {
      return { 'Mã TV': r[0], 'Họ tên': 'Thành viên mẫu ' + (i + 1), 'Email': r[0].toLowerCase() + '@example.com', 'Mã TB': r[1], 'Vai trò': r[2],
        'Chức danh trong email': r[3], 'Ban Triển khai': r[4], 'Đang hoạt động': 'Có' };
    }));
  }
  if (isEmpty_(SH.GANTT_DB)) {
    writeGanttSheets_(canonicalV4Seed_());
  }
}

function formats_() {
  var listRule = function (list) { return SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(false).build(); };
  var rangeRule = function (rng) { return SpreadsheetApp.newDataValidation().requireValueInRange(rng, true).setAllowInvalid(false).build(); };
  var pctRule = SpreadsheetApp.newDataValidation().requireNumberBetween(0, 100).setAllowInvalid(false).build();
  var col = function (def, name) { return def.head.indexOf(name) + 1; };

  var demo = read_(SH.CAU_HINH).filter(function (r) { return r['Khóa'] === 'CHE_DO_DEMO'; })[0];
  if (demo) sheet_(SH.CAU_HINH).getRange(demo._row, col(SH.CAU_HINH, 'Giá trị'), 1, 1).setDataValidation(listRule(['Bật', 'Tắt']));

  var tbSheet = sheet_(SH.TIEU_BAN);
  var tvSheet = sheet_(SH.THANH_VIEN);
  var xnTypeSheet = sheet_(SH.LOAI_XN);
  var tbRange = tbSheet.getRange(2, 1, 49, 1);
  var tvRange = tvSheet.getRange(2, 1, 199, 1);
  var xnTypeRange = xnTypeSheet.getRange(2, 1, 20, 1);

  var gd = sheet_(SH.GANTT_DB);
  var gdMax = Math.max(500, gd.getLastRow() + 50);
  gd.getRange(2, col(SH.GANTT_DB, 'Row_Type'), gdMax, 1).setDataValidation(listRule(['phase', 'task']));
  gd.getRange(2, col(SH.GANTT_DB, 'Priority'), gdMax, 1).setDataValidation(listRule(['Đường găng', 'Cao', 'Trung bình', 'Dự kiến', 'Đợt']));
  gd.getRange(2, col(SH.GANTT_DB, 'Show_Gate_Line'), gdMax, 1).setDataValidation(listRule(['Có', 'Không']));
  var taskCpRule = listRule(['Quy trình', 'Dữ liệu', 'Số hóa']);
  var phaseCpRule = listRule(['Chung', 'Quy trình', 'Dữ liệu', 'Số hóa']);
  var cpCol = col(SH.GANTT_DB, 'CauPhan');
  gd.getRange(2, cpCol, gdMax, 1).setDataValidation(taskCpRule);
  if (gd.getLastRow() >= 2) {
    var rtCol = col(SH.GANTT_DB, 'Row_Type');
    var rtVals = gd.getRange(2, rtCol, gd.getLastRow() - 1, 1).getValues();
    for (var ri = 0; ri < rtVals.length; ri++) {
      if (String(rtVals[ri][0] || '').trim().toLowerCase() === 'phase') {
        gd.getRange(ri + 2, cpCol, 1, 1).setDataValidation(phaseCpRule);
      }
    }
  }
  gd.getRange(2, col(SH.GANTT_DB, 'MaTB'), gdMax, 1).setDataValidation(rangeRule(tbRange));
  gd.getRange(2, col(SH.GANTT_DB, 'PhuTrach_MaTV'), gdMax, 1).setDataValidation(rangeRule(tvRange));
  gd.getRange(2, col(SH.GANTT_DB, 'TrangThai'), gdMax, 1).setDataValidation(listRule(TRANG_THAI_DV));
  gd.getRange(2, col(SH.GANTT_DB, 'Pct_HoanThanh'), gdMax, 1).setDataValidation(pctRule).setNumberFormat('0');
  gd.getRange(2, col(SH.GANTT_DB, 'NghiemThu'), gdMax, 1).setDataValidation(listRule(['Đạt lần đầu', 'Làm lại']));
  gd.getRange(2, col(SH.GANTT_DB, 'Start_Date'), gdMax, 2).setNumberFormat('yyyy-MM-dd');
  gd.getRange(2, col(SH.GANTT_DB, 'Ngay_HoanThanh'), gdMax, 1).setNumberFormat('dd/MM/yyyy');
  gd.getRange(2, col(SH.GANTT_DB, 'Loai_PhuTrach'), gdMax, 1).setDataValidation(listRule(LOAI_PHU_TRACH));
  gd.getRange(2, col(SH.GANTT_DB, 'MucRuiRo'), gdMax, 1).setDataValidation(listRule(MUC_RUI_RO));
  gd.getRange(2, col(SH.GANTT_DB, 'NgayDuKienXong'), gdMax, 1).setNumberFormat('yyyy-MM-dd');
  gd.getRange(2, col(SH.GANTT_DB, 'CapNhatLuc'), gdMax, 1).setNumberFormat('HH:mm dd/MM/yyyy');
  gd.getRange(2, col(SH.GANTT_DB, 'BaoCao_Tuan'), gdMax, 1).setDataValidation(listRule(BAO_CAO_TUAN));

  var wm = sheet_(SH.WEEKLY_MEETINGS);
  var wmMax = Math.max(500, wm.getLastRow() + 50);
  wm.getRange(2, col(SH.WEEKLY_MEETINGS, 'Accent'), wmMax, 1).setDataValidation(listRule(['gold', 'amber']));
  wm.getRange(2, col(SH.WEEKLY_MEETINGS, 'MaTB'), wmMax, 1).setDataValidation(rangeRule(tbRange));
  wm.getRange(2, col(SH.WEEKLY_MEETINGS, 'Ngay'), wmMax, 3).setNumberFormat('@');
  wm.getRange(2, col(SH.WEEKLY_MEETINGS, 'Loai'), wmMax, 1).setDataValidation(listRule(['Họp', 'Làm việc', 'Hạn nộp sản phẩm']));
  wm.getRange(2, col(SH.WEEKLY_MEETINGS, 'TrangThai_Hop'), wmMax, 1).setDataValidation(listRule(['Dự kiến', 'Đã họp', 'Hủy']));

  tbSheet.getRange(2, col(SH.TIEU_BAN, 'Cấu phần chính'), 50, 1).setDataValidation(phaseCpRule);
  // Người báo cáo: có thể nhiều mã TV (cách nhau dấu phẩy), chọn qua menu "Chọn người báo cáo cho từng tiểu ban".
  tbSheet.getRange(2, col(SH.TIEU_BAN, 'Đầu mối cập nhật (Mã TV)'), 50, 1).clearDataValidations();
  // Mã tiểu ban tự đặt: giữ dạng chữ (mã như 12-2026 không bị đổi thành ngày), từ chối mã quá ngắn hoặc trùng. Công thức không dùng dấu ngăn cách để chạy ở mọi locale.
  var maCol = col(SH.TIEU_BAN, TB_COT_MA), mc = String.fromCharCode(64 + maCol);
  tbSheet.getRange(2, maCol, 50, 1).setNumberFormat('@').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireFormulaSatisfied('=(LEN(TRIM(' + mc + '2))>=6)*(LEN(TRIM(' + mc + '2))<=64)*(SUMPRODUCT(--(' + mc + '$2:' + mc + '$51=' + mc + '2))=1)>0')
    .setHelpText('Mã tiểu ban cần từ 6 đến 64 ký tự và không trùng tiểu ban khác. Đổi xong có hiệu lực ngay.').setAllowInvalid(false).build());
  tvSheet.getRange(2, col(SH.THANH_VIEN, 'Mã TB'), 200, 1).setDataValidation(rangeRule(tbRange));
  tvSheet.getRange(2, col(SH.THANH_VIEN, 'Ban Triển khai'), 200, 2).setDataValidation(listRule(['Có', 'Không']));

  sheet_(SH.DIEM_DANH).getRange(2, 3, 1000, 1).setDataValidation(listRule(TINH_TRANG_HOP));
  var xn = sheet_(SH.XAC_NHAN);
  xn.getRange(2, col(SH.XAC_NHAN, 'Loại'), 2000, 1).setDataValidation(rangeRule(xnTypeRange));
  xn.getRange(2, col(SH.XAC_NHAN, 'Trạng thái'), 2000, 1).setDataValidation(listRule([
    Core.ST.CHUA_GUI, Core.ST.CHO, Core.ST.DONG_Y, Core.ST.MAC_NHIEN, Core.ST.KHONG, Core.ST.CHUYEN, Core.ST.HUY,
  ]));
  ['Tạo lúc', 'Hạn', 'Gửi lúc', 'Kết quả lúc'].forEach(function (h) { xn.getRange(2, col(SH.XAC_NHAN, h), 2000, 1).setNumberFormat('HH:mm dd/MM/yyyy'); });
  xn.getRange(2, col(SH.XAC_NHAN, 'Token'), 2000, 1).setFontColor('#9aa5b1');
}

function createForms_() {
  var ss = ss_(), cfg = cfg_();
  var mk = function (key, title, desc, tab, build) {
    if (cfg[key + '_ID']) return;
    var before = ss.getSheets().map(function (s) { return s.getSheetId(); });
    var f = FormApp.create(title).setDescription(desc).setCollectEmail(false).setAllowResponseEdits(false).setLimitOneResponsePerUser(false)
      .setConfirmationMessage('Đã ghi nhận. Cảm ơn anh/chị!');
    build(f);
    f.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    SpreadsheetApp.flush();
    var added = ss.getSheets().filter(function (s) { return before.indexOf(s.getSheetId()) < 0; })[0];
    if (added) added.setName(tab);
    setCfg_(key + '_ID', f.getId());
    setCfg_(key + '_URL', f.getPublishedUrl());
  };
  var req = function (it) { return it.setRequired(true); };
  mk('FORM_CAP_NHAT', FORM_CAP_NHAT_TITLE, FORM_CAP_NHAT_DESC, FORM_TAB.CAP_NHAT, function (f) {
      req(f.addListItem().setTitle('Họ tên').setChoiceValues(['(đang cập nhật)']));
      req(f.addListItem().setTitle('Đầu việc').setChoiceValues(['(đang cập nhật)']));
      req(f.addListItem().setTitle('Trạng thái').setChoiceValues(['Chưa bắt đầu', 'Đang làm', 'Hoàn thành – gửi nghiệm thu', 'Tạm dừng']));
      f.addTextItem().setTitle('% hoàn thành').setHelpText('Số từ 0 đến 100')
        .setValidation(FormApp.createTextValidation().requireNumberBetween(0, 100).setHelpText('Nhập số từ 0 đến 100').build());
      f.addTextItem().setTitle('Link sản phẩm').setHelpText('Link SharePoint/OneDrive của sản phẩm (nếu có)');
      req(f.addParagraphTextItem().setTitle('Việc đã làm trong tuần'));
      f.addParagraphTextItem().setTitle('Vướng mắc / đề xuất');
      f.addParagraphTextItem().setTitle('Đóng góp thêm ngoài việc được giao').setHelpText('Ý kiến, rủi ro phát hiện, hỗ trợ tiểu ban khác… Tiểu ban Thanh tra & KSRR sẽ xem xét ghi nhận.');
      addCapNhatTuanItems_(f);
    });
  mk('FORM_LICH', 'SCP – Đăng ký lịch tuần tới',
    'Thư ký các tiểu ban đăng ký lịch họp, lịch làm việc, hạn nộp của tuần tiếp theo trước 12:00 thứ Sáu. Mỗi lần gửi một mục; bấm "Gửi câu trả lời khác" để đăng ký tiếp.',
    FORM_TAB.LICH, function (f) {
      req(f.addListItem().setTitle('Tiểu ban').setChoiceValues(['(đang cập nhật)']));
      req(f.addDateItem().setTitle('Ngày'));
      req(f.addTextItem().setTitle('Giờ (HH:mm)').setValidation(FormApp.createTextValidation().requireTextMatchesPattern('^([01]\\d|2[0-3]):[0-5]\\d$').setHelpText('Nhập dạng 09:00').build()));
      req(f.addTextItem().setTitle('Nội dung'));
      req(f.addListItem().setTitle('Loại').setChoiceValues(['Họp', 'Làm việc', 'Hạn nộp sản phẩm']));
      f.addTextItem().setTitle('Địa điểm / Link');
    });
  mk('FORM_KET_LUAN', 'SCP – Biên bản: điểm danh và kết luận cuộc họp',
    'Thư ký gửi trong vòng 24 giờ sau cuộc họp. Người không được chọn ở 3 mục điểm danh mà có trong thành phần mời sẽ ghi "Vắng không phép". Nếu chọn người cần xác nhận, hệ thống tự tạo mã XN để Tổ Thư ký gửi email xác nhận.',
    FORM_TAB.KET_LUAN, function (f) {
      req(f.addListItem().setTitle('Cuộc họp').setChoiceValues(['(đang cập nhật)']));
      f.addTextItem().setTitle('Tiêu đề họp phát sinh');
      f.addListItem().setTitle('Tiểu ban chủ trì').setChoiceValues(['(đang cập nhật)']);
      req(f.addCheckboxItem().setTitle('Có mặt').setChoiceValues(['(đang cập nhật)']));
      req(f.addCheckboxItem().setTitle('Đến muộn').setChoiceValues(['(đang cập nhật)']));
      req(f.addCheckboxItem().setTitle('Vắng có phép').setChoiceValues(['(đang cập nhật)']));
      req(f.addParagraphTextItem().setTitle('Kết luận (mỗi dòng một kết luận)'));
      f.addCheckboxItem().setTitle('Người cần xác nhận kết luận').setChoiceValues(['(đang cập nhật)']);
    });
}

var FORM_CAP_NHAT_TITLE = 'SCP – Cập nhật công việc hằng tuần';
var FORM_CAP_NHAT_DESC = 'Hạn: 14:00 thứ Sáu hằng tuần. Người phụ trách (hoặc đầu mối cập nhật của tiểu ban, với đầu việc giao cho cả tiểu ban) ' +
  'gửi một lần cho MỖI đầu việc đang làm; bấm "Gửi câu trả lời khác" để cập nhật đầu việc tiếp theo. ' +
  'Chọn "Hoàn thành – gửi nghiệm thu" khi sản phẩm đã xong: hệ thống tự tạo yêu cầu nghiệm thu gửi Trưởng tiểu ban.';
/** Mô tả Form cập nhật tuần, kèm link War Room (nếu đã có) để mọi người xem tiến độ chung. */
function formCapNhatDesc_() {
  var d = warRoomLinks_().dashboard;
  return FORM_CAP_NHAT_DESC + (d ? ' Xem tiến độ chung của dự án (Quản lý tiến độ SCP): ' + d : '');
}
/** 3 câu hỏi cập nhật tuần: bước tiếp theo, ngày dự kiến xong, mức rủi ro. */
function addCapNhatTuanItems_(f) {
  f.addParagraphTextItem().setTitle('Bước tiếp theo').setHelpText('Việc sẽ làm tuần tới để đầu việc tiến lên');
  f.addDateItem().setTitle('Ngày dự kiến xong').setHelpText('Ngày anh/chị dự kiến hoàn thành đầu việc này');
  f.addListItem().setTitle('Mức rủi ro').setHelpText('Xanh: đúng kế hoạch · Vàng: có nguy cơ trễ · Đỏ: sẽ trễ / cần hỗ trợ ngay')
    .setChoiceValues(MUC_RUI_RO);
}
/**
 * Nâng cấp Form "Cập nhật hằng ngày" đã tạo trước đây thành "Cập nhật tuần" (chạy lại an toàn):
 * đổi tiêu đề/mô tả và chỉ thêm các câu hỏi tuần còn thiếu; không xóa câu hỏi hay câu trả lời cũ.
 */
function upgradeFormCapNhatTuan_() {
  var id = cfg_()['FORM_CAP_NHAT_ID'];
  if (!id) return false;
  var f = FormApp.openById(id);
  if (!f) return false;
  f.setTitle(FORM_CAP_NHAT_TITLE).setDescription(formCapNhatDesc_());
  var titles = f.getItems().map(function (i) { return i.getTitle(); });
  if (titles.indexOf('Bước tiếp theo') < 0) addCapNhatTuanItems_(f);
  return true;
}

/**
 * Điền "Tên khác (PIC)" cho các tiểu ban ĐÃ CÓ trong DM_TieuBan (chạy lại an toàn, chỉ điền ô đang trống;
 * không thêm/xóa/đổi tên tiểu ban). Tên khác = mã cổng G0…G7 / G5.1 tìm thấy trong Tên tiểu ban hoặc Ghi chú
 * (vd "Cổng G4 (QĐ 18…)" → "G4") + cách gọi quen thuộc của các tiểu ban nghiệp vụ chung.
 */
var TEN_KHAC_THEO_TU_KHOA = [
  [/thư ký/i, ['Thư ký', 'Ban Thư ký', 'Tổ Thư ký']],
  [/số hóa/i, ['Số hóa', 'Công nghệ và số hóa']],
  [/quy trình/i, ['Quy trình', 'Quy trình & dữ liệu', 'Quy trình & Kiến trúc và dữ liệu chủ']],
  [/thanh tra|kiểm soát rủi ro/i, ['Thanh tra & KSRR', 'Kiểm soát rủi ro, tuân thủ']],
  [/thiết kế/i, ['Thiết kế & công nghệ xây dựng']],
];
function tenKhacGoiY_(t) {
  var out = [];
  var add = function (x) { if (out.indexOf(x) < 0) out.push(x); };
  // Mã cổng: mọi "Gx" trong tên; trong Ghi chú chỉ lấy dạng "Cổng Gx" (tránh "vòng đời G0–G7" ở tiểu ban chung)
  (String(t['Tên tiểu ban'] || '').match(/\bG\d(?:\.\d)?\b/g) || []).forEach(add);
  (String(t['Ghi chú'] || '').match(/cổng\s+G\d(?:\.\d)?\b/gi) || []).forEach(function (m) { add(m.replace(/^cổng\s+/i, '').toUpperCase()); });
  TEN_KHAC_THEO_TU_KHOA.forEach(function (r) { if (r[0].test(String(t['Tên tiểu ban'] || ''))) r[1].forEach(add); });
  return out.join('; ');
}
function dienTenKhacTieuBan_() {
  var n = 0;
  read_(SH.TIEU_BAN).forEach(function (t) {
    if (String(t['Tên khác (PIC)'] || '').trim()) return;
    var goiY = tenKhacGoiY_(t);
    if (goiY) { set_(SH.TIEU_BAN, t._row, { 'Tên khác (PIC)': goiY }); n++; }
  });
  return n;
}

function installTriggers_() {
  var keep = { onFormSubmitHandler: 1, onSheetEditHandler: 1, hourlyJob: 1, weeklyScore: 1 };
  ScriptApp.getProjectTriggers().forEach(function (t) { if (keep[t.getHandlerFunction()]) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onFormSubmitHandler').forSpreadsheet(ss_()).onFormSubmit().create();
  ScriptApp.newTrigger('onSheetEditHandler').forSpreadsheet(ss_()).onEdit().create();
  ScriptApp.newTrigger('hourlyJob').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('weeklyScore').timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(15).inTimezone(TZ).create();
}
