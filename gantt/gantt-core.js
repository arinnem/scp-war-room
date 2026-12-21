/**
 * SCP War Room — Gantt Core Engine (UMD: Browser window.GanttCore + Node CommonJS).
 * Pure schedule computation, working-day/holiday calendar, Excel date serials,
 * dual-date overrides, parent-child auto-rollup, filtering, and XSS escaping.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.GanttCore = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const MS_PER_DAY = 86400000;
  const EXCEL_EPOCH_UTC_MS = Date.UTC(1899, 11, 30);
  const MIN_EXCEL_SERIAL = 25000;
  const MAX_EXCEL_SERIAL = 80000;
  const MAX_WORKING_DAY_SCAN = 2000;
  const WEEKEND_SUN_ONLY = 11;
  const WEEKEND_SAT_SUN = 1;
  const PHASE_ROW_HEIGHT = 46;
  const TASK_ROW_HEIGHT = 52;
  const VN_DOW = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];
  const DEFAULT_SIX_BLOCKS = [
    'Quy hoạch',
    'Quản lý thiết kế',
    'Tổng mức đầu tư',
    'Giá',
    'Đấu thầu',
    'Mua sắm',
  ];

  const CANONICAL_CAU_PHAN = ['Quy trình', 'Dữ liệu', 'Số hóa'];
  // "Chờ nghiệm thu" không còn là trạng thái: báo Hoàn thành là 100% ngay, nghiệm thu theo dõi riêng (cột NghiemThu / phiếu NTSP).
  const TRANG_THAI_LIST = ['Chưa bắt đầu', 'Đang làm', 'Hoàn thành', 'Tạm dừng'];
  // Tình trạng nhận báo cáo tuần của đầu việc (cột BaoCao_Tuan). Để trống = chưa theo dõi.
  const BAO_CAO_TUAN_LIST = ['Đã nhận', 'Chưa nhận được thông tin'];
  const BAO_CAO_CHUA = 'Chưa nhận được thông tin';

  /**
   * Ghép đôi Trạng thái ⇔ % hoàn thành của 1 đầu việc lá:
   * Hoàn thành ⇒ 100% và 100% ⇒ Hoàn thành. Dữ liệu cũ "Chờ nghiệm thu" được đọc là Hoàn thành.
   */
  function pairStatusPct(trangThai, pct) {
    let st = String(trangThai || '').trim() || 'Chưa bắt đầu';
    let p = Number(pct);
    if (!isFinite(p)) p = 0;
    p = Math.max(0, Math.min(100, Math.round(p)));
    if (/^Chờ nghiệm thu/.test(st) || /^Hoàn thành/.test(st)) st = 'Hoàn thành';
    if (st === 'Hoàn thành') p = 100;
    else if (p >= 100) st = 'Hoàn thành';
    return { trangThai: st, pct: p };
  }

  const COMPACT_COLS = [
    { key: 'wbs', label: 'WBS', width: 52, align: 'center' },
    { key: 'name', label: 'Hạng mục', width: 225, align: 'left' },
    { key: 'progress', label: 'Tiến độ', width: 112, align: 'center' },
    { key: 'cauPhan', label: 'Cấu phần', width: 96, align: 'center' },
    { key: 'pic', label: 'PIC', width: 135, align: 'left' },
    { key: 'range', label: 'Thời gian', width: 92, align: 'center' },
  ];

  const FULL_COLS = [
    { key: 'wbs', label: 'WBS', width: 52, align: 'center' },
    { key: 'name', label: 'Hạng mục', width: 220, align: 'left' },
    { key: 'progress', label: 'Tiến độ', width: 116, align: 'center' },
    { key: 'cauPhan', label: 'Cấu phần', width: 96, align: 'center' },
    { key: 'maTB', label: 'Mã TB', width: 90, align: 'center' },
    { key: 'pic', label: 'PIC', width: 135, align: 'left' },
    { key: 'support', label: 'Phối hợp', width: 165, align: 'left' },
    { key: 'deliverable', label: 'Sản phẩm đầu ra', width: 220, align: 'left' },
    { key: 'priority', label: 'Ưu tiên', width: 98, align: 'center' },
    { key: 'range', label: 'Thời gian', width: 92, align: 'center' },
    { key: 'deps', label: 'Phụ thuộc', width: 80, align: 'center' },
  ];

  // Canonical v4 SCP MVPs & 30-day plan (approved by user for public GitHub Pages default)
  const DEFAULT_CONFIG = {
    Project_Title: 'Kế hoạch Triển khai Dự án Sun Construction Platform (SCP) — MVPs & 30 ngày',
    Project_Subtitle: 'Tuần 1: Hiện trạng, Đồng bộ 3 cấu phần, 4 Thư viện & Chốt MVPs  |  Tuần 2–5: Chi tiết 6 Block, Lọc/nạp dữ liệu & Dev/Test',
    Default_Start_Date: '2026-12-07',
    Weekend_Code: WEEKEND_SUN_ONLY,
    Lead_Badge_Label: 'Đầu mối MVPs',
    Lead_Badge_Value: 'Tiểu ban Số hóa',
    Weekly_Heading: 'Lịch họp Tuần tới (07/12 – 11/12/2026)',
    Weekly_Summary_Goal: 'Mục tiêu cuối tuần: Chốt kế hoạch MVPs, yêu cầu Master data 4 thư viện & bàn giao Deliverables triển khai',
  };

  const DEFAULT_HOLIDAYS = [
    { date: '2027-01-01', name: 'Tết Dương lịch 2027' },
  ];

  const DEFAULT_BLOCKS_REF = [
    { Rank: 'Trọng tâm 01', Block: 'Quy hoạch', Owner: 'BĐN / PTDA, Ban QLTK', Wave: 'WBS 3.1', Steps: '0.1, 1.1, 1.2, 1.6 (QHCT 1/500 & vòng lặp)', Layers: 'Nội bộ ↔ Pháp lý (K1, K2, K4, L2)', Tone: 'gold' },
    { Rank: 'Trọng tâm 02', Block: 'Quản lý thiết kế', Owner: 'Ban QLTK', Wave: 'WBS 3.1', Steps: '0.2, 1.1, 3.1 (TKKT/TKBVTC), 5.3C', Layers: 'Nội bộ ↔ Pháp lý (K4, K6, L3) ↔ DVDC DT-01', Tone: 'gold' },
    { Rank: 'Trọng tâm 03', Block: 'Tổng mức đầu tư', Owner: 'Khối XD, BTC', Wave: 'WBS 1.3 → 3.1 → 3.3 → 4.1', Steps: '0.4A/B, 1.3, 2.3, 5.3C · Thư viện TMĐT & Suất ĐT chạy trước', Layers: 'Nội bộ ↔ Pháp lý (K3, K5), cuốn chiếu G0→G5', Tone: 'gold' },
    { Rank: 'Trọng tâm 04', Block: 'Giá', Owner: 'Khối XD, Ban Cung ứng, VPTĐ', Wave: 'WBS 1.3 → 3.2 → 3.3 → 4.1', Steps: '2.3, 3.3 (Dự toán), 4.2 · Thư viện đơn giá chuẩn', Layers: 'Nội bộ ↔ DVDC Đấu thầu & Thanh toán', Tone: 'amber' },
    { Rank: 'Trọng tâm 05', Block: 'Đấu thầu', Owner: 'VPTĐ, Khối XD', Wave: 'WBS 3.2', Steps: '3.3, 4.1–4.3 & 4 luồng DVDC Đấu thầu', Layers: 'Nội bộ ↔ DVDC Đấu thầu xuyên G0–G7 ↔ K7', Tone: 'amber' },
    { Rank: 'Trọng tâm 06', Block: 'Mua sắm', Owner: 'Ban Cung ứng, VPTĐ', Wave: 'WBS 3.2 → 3.3 → 4.1', Steps: '4.1–4.3, 5.2, 5.3A/C · Thư viện NCC & Vật tư', Layers: 'Nội bộ ↔ DVDC Đấu thầu & Thanh toán ↔ SAP/ECM', Tone: 'amber' },
  ];

  const DEFAULT_MEETINGS = [
    {
      id: 'm1',
      timeLabel: 'Tối T2 · 07/12',
      wbsLink: '1.1',
      sessionTitle: 'Báo cáo hiện trạng & demo số hóa',
      pic: 'Tiểu ban Số hóa',
      supportUnits: 'Ban Dự án, Ban Thư ký, Các Tiểu ban',
      deliverableGoal: 'Thống nhất hiện trạng SCP và kết quả demo làm điểm xuất phát cho tuần triển khai.',
      accent: 'gold',
      maHop: 'H-20261207-01',
      ngay: '2026-12-07',
      gioBatDau: '19:00',
      maTB: 'TB-SH',
      loai: 'Họp',
      diaDiem: 'Phòng họp / Teams',
    },
    {
      id: 'm2',
      timeLabel: 'T3 · 08/12',
      wbsLink: '1.2',
      sessionTitle: 'Họp đồng bộ 3 cấu phần',
      pic: 'Tiểu ban Số hóa',
      supportUnits: 'Tiểu ban Quy trình, Đội Dữ liệu, Ban Thư ký',
      deliverableGoal: 'Quy trình – Dữ liệu – Công nghệ align 3 lớp trước khi lập kế hoạch MVPs (giờ họp do Tiểu ban Số hóa chủ trì).',
      accent: 'gold',
      maHop: 'H-20261208-01',
      ngay: '2026-12-08',
      gioBatDau: '14:00',
      maTB: 'TB-SH',
      loai: 'Họp',
      diaDiem: 'Phòng họp / Teams',
    },
    {
      id: 'm3',
      timeLabel: 'Tối T4 · 09/12',
      wbsLink: '1.3',
      sessionTitle: 'Chốt yêu cầu & Master data 4 thư viện',
      pic: 'Tiểu ban Quy trình',
      supportUnits: 'Khối XD, Ban Cung ứng, Ban QLTK, BTC, Tiểu ban Số hóa',
      deliverableGoal: 'Chốt yêu cầu cả 4 thư viện (ưu tiên chạy trước TMĐT & suất đầu tư lịch sử/điển hình).',
      accent: 'amber',
      maHop: 'H-20261209-01',
      ngay: '2026-12-09',
      gioBatDau: '19:00',
      maTB: 'TB-QT',
      loai: 'Họp',
      diaDiem: 'Phòng họp / Teams',
    },
    {
      id: 'm4',
      timeLabel: 'Tối T5 · 10/12',
      wbsLink: '2.2',
      sessionTitle: 'Họp chốt kế hoạch MVPs',
      pic: 'Ban QLDA, Ban Thư ký',
      supportUnits: 'Tiểu ban Số hóa, Ban Chỉ đạo, Các Tiểu ban',
      deliverableGoal: 'Phê duyệt kế hoạch MVPs chi tiết; Thứ Sáu khóa phạm vi và ban hành Deliverables triển khai.',
      accent: 'amber',
      maHop: 'H-20261210-01',
      ngay: '2026-12-10',
      gioBatDau: '19:00',
      maTB: 'TB-TK',
      loai: 'Họp',
      diaDiem: 'Phòng họp / Teams',
    },
  ];

  const DEFAULT_ITEMS = [
    // NHÓM 1
    {
      wbs: '1', parent: '', type: 'phase', period: 'Tuần 1 · MVPs',
      name: 'Rà soát hiện trạng, đồng bộ 3 cấu phần & chốt yêu cầu 4 thư viện',
      compartment: '3 Cấu phần · Liên tiểu ban', layers: 'Nội bộ · Pháp lý · DVDC',
      start: 1, end: 3, startDateOverride: '', endDateOverride: '', autoRollup: true,
      mode: 'Nền tảng MVPs', priority: 'Đợt', styleType: 'Chính thức', showGateLine: false, deps: [],
      blocks: DEFAULT_SIX_BLOCKS.slice(),
      milestone: 'Mốc 1: Chốt hiện trạng, đồng bộ 3 cấu phần & yêu cầu 4 thư viện',
      pic: 'Tiểu ban Số hóa, Tiểu ban Quy trình',
      support: 'Ban Dự án',
      deliverable: 'Biên bản hiện trạng, đồng bộ 3 cấu phần & yêu cầu 4 thư viện',
      notes: 'Ghép Đồng bộ 3 cấu phần lên trước kế hoạch MVPs; chốt yêu cầu & Master data cả 4 thư viện.',
      cauPhan: 'Chung', maTB: 'TB-BTK', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },
    {
      wbs: '1.1', parent: '1', type: 'task', period: 'Tuần 1 · MVPs',
      name: 'Báo cáo hiện trạng & demo số hóa',
      compartment: 'Công nghệ & Hiện trạng', layers: 'Nội bộ · Pháp lý · DVDC',
      start: 1, end: 1, startDateOverride: '', endDateOverride: '', autoRollup: false,
      mode: 'Họp & Demo', priority: 'Đường găng', styleType: 'Chính thức', showGateLine: false, deps: [],
      blocks: DEFAULT_SIX_BLOCKS.slice(),
      milestone: '',
      pic: 'Tiểu ban Quy trình & dữ liệu, Tiểu ban Số hóa',
      support: '',
      deliverable: 'Biên bản hiện trạng hệ thống & kết quả Demo số hóa',
      notes: 'Tổ chức ngay tối Thứ Hai 07/12 để thống nhất hiện trạng trước khi đồng bộ 3 cấu phần.',
      cauPhan: 'Số hóa', maTB: 'TB-SH', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },
    {
      wbs: '1.2', parent: '1', type: 'task', period: 'Tuần 1 · MVPs',
      name: 'Họp đồng bộ 3 cấu phần',
      compartment: 'Quy trình · Dữ liệu · Công nghệ', layers: 'Nội bộ · Pháp lý · DVDC',
      start: 2, end: 2, startDateOverride: '', endDateOverride: '', autoRollup: false,
      mode: 'Họp đồng bộ', priority: 'Đường găng', styleType: 'Chính thức', showGateLine: false, deps: ['1.1'],
      blocks: DEFAULT_SIX_BLOCKS.slice(),
      milestone: '',
      pic: 'Tiểu ban Số hóa',
      support: 'Tiểu ban Quy trình & dữ liệu, Tiểu ban Thư ký',
      deliverable: 'Biên bản đồng bộ 3 cấu phần trên 3 lớp',
      notes: '3 cấu phần align trước khi lập kế hoạch MVPs; thời gian họp chi tiết ngày Thứ Ba do Tiểu ban Số hóa chủ trì.',
      cauPhan: 'Số hóa', maTB: 'TB-SH', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },
    {
      wbs: '1.3', parent: '1', type: 'task', period: 'Tuần 1 · MVPs',
      name: 'Chốt yêu cầu & Master data 4 thư viện',
      compartment: 'Quy trình & Dữ liệu', layers: 'Nội bộ · Pháp lý · DVDC',
      start: 1, end: 3, startDateOverride: '', endDateOverride: '', autoRollup: false,
      mode: 'Song song', priority: 'Đường găng', styleType: 'Chính thức', showGateLine: false, deps: ['1.1'],
      blocks: ['Tổng mức đầu tư', 'Giá', 'Mua sắm', 'Quản lý thiết kế'],
      milestone: '',
      pic: 'Tiểu ban Quy trình & dữ liệu',
      support: 'Khối XD, Ban Cung ứng, Ban QLTK, BTC, Tiểu ban Số hóa',
      deliverable: 'Bộ yêu cầu & Master data 4 thư viện (TMĐT/Suất ĐT chạy trước)',
      notes: 'Phủ toàn bộ 4 thư viện dùng chung; Tiểu ban Quy trình chạy trước TMĐT & suất đầu tư lịch sử/điển hình để chốt tối Thứ Tư.',
      cauPhan: 'Dữ liệu', maTB: 'TB-DL', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },

    // NHÓM 2
    {
      wbs: '2', parent: '', type: 'phase', period: 'Tuần 1 · MVPs',
      name: 'Xây dựng, chốt kế hoạch MVPs & khóa Deliverables',
      compartment: 'Tiểu ban Số hóa · Ban Thư ký', layers: 'Nội bộ · Pháp lý · DVDC',
      start: 2, end: 5, startDateOverride: '', endDateOverride: '', autoRollup: true,
      mode: 'Khóa MVPs', priority: 'Đợt', styleType: 'Chính thức', showGateLine: true, deps: ['1.2', '1.3'],
      blocks: DEFAULT_SIX_BLOCKS.slice(),
      milestone: 'Mốc 2: Chốt kế hoạch MVPs & ban hành Deliverables triển khai',
      pic: 'Tiểu ban Số hóa, Ban Thư ký',
      support: 'Toàn bộ các Tiểu ban',
      deliverable: 'Kế hoạch MVPs phê duyệt, phạm vi 6 Block & Bảng Deliverables',
      notes: 'Gối đầu ngay sau đồng bộ 3 cấu phần để lập MVPs kịp họp chốt tối Thứ Năm và khóa phạm vi triển khai.',
      cauPhan: 'Chung', maTB: 'TB-BTK', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },
    {
      wbs: '2.1', parent: '2', type: 'task', period: 'Tuần 1 · MVPs',
      name: 'Xây dựng kế hoạch MVPs chi tiết',
      compartment: 'Tiểu ban Số hóa (BA)', layers: 'Nội bộ · Pháp lý · DVDC',
      start: 2, end: 4, startDateOverride: '', endDateOverride: '', autoRollup: false,
      mode: 'Gối đầu', priority: 'Đường găng', styleType: 'Chính thức', showGateLine: false, deps: ['1.2'],
      blocks: DEFAULT_SIX_BLOCKS.slice(),
      milestone: '',
      pic: 'Tiểu ban Số hóa',
      support: 'Toàn bộ các Tiểu ban',
      deliverable: '- Nội dung thống nhất giữa 03 cấu phần: Quy trình, Dữ liệu, Số hóa.\n- Dự thảo Kế hoạch MVPs: phân kỳ 6 Block & điều kiện triển khai',
      notes: 'Đầu mối BA làm việc trực tiếp với các Tiểu ban sau buổi đồng bộ 3 cấu phần để hình thành kế hoạch MVPs sát thực tế.',
      cauPhan: 'Số hóa', maTB: 'TB-SH', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },
    {
      wbs: '2.2', parent: '2', type: 'task', period: 'Tuần 1 · MVPs',
      name: 'Họp chốt kế hoạch MVPs',
      compartment: 'Ban Dự án & Ban Thư ký', layers: 'Nội bộ · Pháp lý · DVDC',
      start: 4, end: 4, startDateOverride: '', endDateOverride: '', autoRollup: false,
      mode: 'Họp chốt', priority: 'Đường găng', styleType: 'Chính thức', showGateLine: false, deps: ['1.3', '2.1'],
      blocks: DEFAULT_SIX_BLOCKS.slice(),
      milestone: '',
      pic: 'Tiểu ban Thư ký',
      support: 'Toàn bộ các Tiểu ban',
      deliverable: 'Biên bản chốt Kế hoạch MVPs, ưu tiên 6 Block & 4 thư viện',
      notes: 'Phiên chốt trọng tâm Tuần 1 vào tối Thứ Năm: hợp nhất đồng bộ 3 cấu phần, yêu cầu 4 thư viện và kế hoạch MVPs.',
      cauPhan: 'Quy trình', maTB: 'TB-TK', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },
    {
      wbs: '2.3', parent: '2', type: 'task', period: 'Tuần 1 · MVPs',
      name: 'Chốt phạm vi, nhân sự tăng cường & Deliverables',
      compartment: 'Ban Thư ký & Nhân sự', layers: 'Nội bộ · Pháp lý · DVDC',
      start: 5, end: 5, startDateOverride: '', endDateOverride: '', autoRollup: false,
      mode: 'Tuần tự hội tụ', priority: 'Đường găng', styleType: 'Chính thức', showGateLine: false, deps: ['2.2'],
      blocks: DEFAULT_SIX_BLOCKS.slice(),
      milestone: '',
      pic: 'Tiểu Ban Thư ký',
      support: 'Toàn bộ các Tiểu ban',
      deliverable: 'Bảng Deliverables & danh sách nhân sự bổ sung',
      notes: 'Khóa cứng phạm vi 6 Block & 4 thư viện, mở khóa đồng thời Nhóm 3 và luồng 4.1 (Lọc, nạp dữ liệu).',
      cauPhan: 'Quy trình', maTB: 'TB-TK', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },

    // NHÓM 3
    {
      wbs: '3', parent: '', type: 'phase', period: 'Tuần 2–3 · Thiết kế',
      name: 'Thiết kế chi tiết 6 Block ưu tiên & Form 4 thư viện',
      compartment: 'Liên tiểu ban · 3 Cấu phần', layers: 'Nội bộ · Pháp lý · DVDC',
      start: 6, end: 15, startDateOverride: '', endDateOverride: '', autoRollup: true,
      mode: 'Thiết kế chi tiết', priority: 'Đợt', styleType: 'Chính thức', showGateLine: true, deps: ['2.3'],
      blocks: DEFAULT_SIX_BLOCKS.slice(),
      milestone: 'Mốc 3: Nghiệm thu trọn gói đặc tả 6 Block & Form 4 thư viện',
      pic: 'Các Tiểu ban, Ban Thư ký',
      support: 'Toàn bộ các Tiểu ban',
      deliverable: 'Trọn bộ BRD, Workflow 3 lớp (duyệt ≤3 cấp) & Form upload 4 thư viện',
      notes: 'Triển khai thiết kế sâu theo kế hoạch MVPs đã chốt; tách riêng 3.3 Form upload 4 thư viện để mở khóa sớm luồng 4.1.',
      cauPhan: 'Chung', maTB: 'TB-BTK', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },
    {
      wbs: '3.1', parent: '3', type: 'task', period: 'Tuần 2–3 · Thiết kế',
      name: 'Thiết kế chi tiết Quy hoạch, Quản lý thiết kế & TMĐT',
      compartment: 'Quy trình & Dữ liệu', layers: 'Nội bộ · Pháp lý',
      start: 6, end: 14, startDateOverride: '', endDateOverride: '', autoRollup: false,
      mode: 'Song song', priority: 'Đường găng', styleType: 'Chính thức', showGateLine: false, deps: ['2.3'],
      blocks: ['Quy hoạch', 'Quản lý thiết kế', 'Tổng mức đầu tư'],
      milestone: '',
      pic: 'Tiểu Ban G1, G2',
      support: 'Toàn bộ các Tiểu ban',
      deliverable: 'Đặc tả luồng và bước chi tiết',
      notes: 'Bàn giao gối đầu phần lõi sang 4.2 (Dev & Test từ T+11) và hoàn thiện toàn văn trước phiên nghiệm thu 3.4.',
      cauPhan: 'Quy trình', maTB: 'TB-QT', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },
    {
      wbs: '3.2', parent: '3', type: 'task', period: 'Tuần 2–3 · Thiết kế',
      name: 'Thiết kế chi tiết Giá, Đấu thầu & Mua sắm',
      compartment: 'Quy trình & Dữ liệu', layers: 'Nội bộ · DVDC',
      start: 6, end: 14, startDateOverride: '', endDateOverride: '', autoRollup: false,
      mode: 'Song song', priority: 'Cao', styleType: 'Chính thức', showGateLine: false, deps: ['2.3'],
      blocks: ['Giá', 'Đấu thầu', 'Mua sắm'],
      milestone: '',
      pic: 'Tiểu Ban G4',
      support: 'Toàn bộ các Tiểu ban',
      deliverable: 'Đặc tả bước 3.3, 4.1–4.3 & 2 DVDC Đấu thầu, Thanh toán',
      notes: 'Chốt ranh giới chủ trì bước 3.3 và các điểm gọi DVDC xuyên G0–G7.',
      cauPhan: 'Quy trình', maTB: 'TB-QT', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },
    {
      wbs: '3.3', parent: '3', type: 'task', period: 'Tuần 2–3 · Thiết kế',
      name: 'Xây dựng Form upload 4 thư viện',
      compartment: 'Dữ liệu & Công nghệ', layers: 'Nội bộ · DVDC',
      start: 6, end: 8, startDateOverride: '', endDateOverride: '', autoRollup: false,
      mode: 'Song song (Ưu tiên sớm)', priority: 'Đường găng', styleType: 'Chính thức', showGateLine: false, deps: ['1.3', '2.3'],
      blocks: ['Tổng mức đầu tư', 'Giá', 'Mua sắm', 'Quản lý thiết kế'],
      milestone: '',
      pic: 'Tiểu Ban tương ứng với loại form mẫu',
      support: 'Toàn bộ các Tiểu ban',
      deliverable: 'Form upload 4 thư viện (kèm bộ trường chuẩn trên Dev)',
      notes: 'Hoàn thiện sớm trong 3 ngày đầu (T+6–T+8) trên môi trường Dev để mở khóa ngay luồng nạp dữ liệu gốc (4.1).',
      cauPhan: 'Dữ liệu', maTB: 'TB-DL', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },
    {
      wbs: '3.4', parent: '3', type: 'task', period: 'Tuần 2–3 · Thiết kế',
      name: 'Rà soát chéo & nghiệm thu gói đặc tả 6 Block',
      compartment: 'Ban Thư ký & Ban Dự án', layers: 'Nội bộ · Pháp lý · DVDC',
      start: 15, end: 15, startDateOverride: '', endDateOverride: '', autoRollup: false,
      mode: 'Tuần tự hội tụ', priority: 'Đường găng', styleType: 'Chính thức', showGateLine: false, deps: ['3.1', '3.2', '3.3'],
      blocks: DEFAULT_SIX_BLOCKS.slice(),
      milestone: '',
      pic: 'Tiểu Ban Thư ký',
      support: 'Toàn bộ các Tiểu ban',
      deliverable: 'Biên bản thống nhất BRD, Master Data & Workflow',
      notes: 'Khóa toàn bộ đặc tả 6 Block & Form 4 thư viện làm chuẩn kiểm thử tổng thể cho Nhóm 4.',
      cauPhan: 'Quy trình', maTB: 'TB-TK', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },

    // NHÓM 4 (DỰ KIẾN — 25 NGÀY GỐI ĐẦU)
    {
      wbs: '4', parent: '', type: 'phase', period: 'Nhóm 4 · Dự kiến (25n)',
      name: 'Lọc, nạp dữ liệu & Dev/Test MVPs (Dự kiến)',
      compartment: 'Dữ liệu · Công nghệ · Kiểm thử', layers: 'Nội bộ · Pháp lý · DVDC',
      start: 6, end: 30, startDateOverride: '', endDateOverride: '', autoRollup: true,
      mode: 'Gối đầu (Dự kiến)', priority: 'Dự kiến', styleType: 'Dự kiến', showGateLine: false, deps: ['2.3', '3.1', '3.2', '3.3'],
      blocks: DEFAULT_SIX_BLOCKS.slice(),
      milestone: 'Mốc 4: Hoàn tất dữ liệu 4 thư viện & Dev/Test đầu cuối MVPs',
      pic: 'Tiểu ban Số hóa, Các Tiểu ban',
      support: 'Ban Thư ký, Ban QLDA, Đội nhập liệu',
      deliverable: 'Dữ liệu sạch 4 thư viện & Hệ thống Dev/Test vận hành MVPs',
      notes: 'Kéo sớm theo nhịp kế hoạch: 4.1 chạy ngay từ T+6 (gắn Form 3.3), 4.2 gối đầu từ T+11 đến T+30.',
      cauPhan: 'Chung', maTB: 'TB-BTK', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },
    {
      wbs: '4.1', parent: '4', type: 'task', period: 'Nhóm 4 · Dự kiến (25n)',
      name: 'Lọc, nạp dữ liệu cho 4 thư viện & danh mục dự án',
      compartment: 'Dữ liệu', layers: 'Nội bộ · Pháp lý',
      start: 6, end: 25, startDateOverride: '', endDateOverride: '', autoRollup: false,
      mode: 'Gối đầu (Dự kiến)', priority: 'Dự kiến', styleType: 'Dự kiến', showGateLine: false, deps: ['1.3', '2.3', '3.3'],
      blocks: ['Tổng mức đầu tư', 'Giá', 'Mua sắm', 'Quản lý thiết kế'],
      milestone: '',
      pic: 'Tiểu ban Thư ký, Tiểu ban Số hóa',
      support: 'Đội nhập liệu, Đội Dữ liệu, Tiểu ban Quy trình & dữ liệu',
      deliverable: 'Dữ liệu sạch 4 thư viện (TMĐT/Suất ĐT trước) & DM ~200 dự án',
      notes: 'Chạy trước thư viện TMĐT & suất đầu tư; sử dụng Form upload từ 3.3 để nạp dữ liệu sạch phục vụ kiểm thử E2E.',
      cauPhan: 'Dữ liệu', maTB: 'TB-DL', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },
    {
      wbs: '4.2', parent: '4', type: 'task', period: 'Nhóm 4 · Dự kiến (25n)',
      name: 'Dev, test & chạy thử nghiệm theo kế hoạch từng block',
      compartment: 'Công nghệ & Kiểm thử', layers: 'Nội bộ · Pháp lý · DVDC',
      start: 11, end: 30, startDateOverride: '', endDateOverride: '', autoRollup: false,
      mode: 'Gối đầu (Dự kiến)', priority: 'Dự kiến', styleType: 'Dự kiến', showGateLine: false, deps: ['3.1', '3.2', '3.3', '4.1'],
      blocks: DEFAULT_SIX_BLOCKS.slice(),
      milestone: '',
      pic: 'Tiểu ban Số hóa',
      support: 'Toàn bộ các Tiểu ban',
      deliverable: 'Các bản dev được hoàn thiện và thử nghiệm',
      notes: 'Khởi chạy gối đầu từ T+11 theo kế hoạch MVPs; tích hợp dữ liệu thực từ 4.1 chạy thử nghiệm đầu cuối (dự án chuẩn & ngoại lệ).',
      cauPhan: 'Số hóa', maTB: 'TB-SH', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
    },
  ];

  const SWAP_OUTLIER_MIN_DAYS = 25;
  const SWAP_TARGET_MAX_DAYS = 31;
  const MIN_VALID_YEAR = 1970;
  const MAX_VALID_YEAR = 2100;

  function createEmptyData() {
    return {
      config: {
        Project_Title: 'Kế hoạch Triển khai Dự án Sun Construction Platform (SCP)',
        Project_Subtitle: '',
        Default_Start_Date: '',
        Weekend_Code: WEEKEND_SUN_ONLY,
        Lead_Badge_Label: 'Đầu mối MVPs',
        Lead_Badge_Value: '—',
        Weekly_Heading: 'Lịch họp tuần',
        Weekly_Summary_Goal: '',
      },
      holidays: [],
      blocksRef: [],
      meetings: [],
      items: [],
    };
  }

  function createDefaultData() {
    return {
      config: Object.assign({}, DEFAULT_CONFIG),
      holidays: DEFAULT_HOLIDAYS.map(function (h) { return Object.assign({}, h); }),
      blocksRef: DEFAULT_BLOCKS_REF.map(function (b) { return Object.assign({}, b); }),
      meetings: DEFAULT_MEETINGS.map(function (m) { return Object.assign({}, m); }),
      items: DEFAULT_ITEMS.map(function (it) {
        return Object.assign({}, it, {
          deps: it.deps.slice(),
          blocks: it.blocks.slice(),
        });
      }),
    };
  }

  function esc(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function splitUnits(str) {
    return String(str == null ? '' : str)
      .split(/[,;]/)
      .map(function (s) { return s.trim(); })
      .filter(Boolean);
  }

  function isValidCalendarYMD(y, mo, d) {
    if (!Number.isInteger(y) || !Number.isInteger(mo) || !Number.isInteger(d)) return false;
    if (y < MIN_VALID_YEAR || y > MAX_VALID_YEAR || mo < 1 || mo > 12 || d < 1 || d > 31) return false;
    const dt = new Date(Date.UTC(y, mo - 1, d));
    return dt.getUTCFullYear() === y && (dt.getUTCMonth() + 1) === mo && dt.getUTCDate() === d;
  }

  function formatYMD(y, mo, d) {
    if (!isValidCalendarYMD(y, mo, d)) return '';
    return `${y}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  }

  function swapMonthDayIso(isoStr) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(isoStr == null ? '' : isoStr));
    if (!m) return '';
    const y = Number(m[1]);
    const mo = Number(m[2]);
    const d = Number(m[3]);
    if (mo === d || d > 12) return '';
    return formatYMD(y, d, mo);
  }

  function parseISODate(str) {
    const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(str == null ? '' : str).trim());
    if (!m) {
      return new Date(Date.UTC(2026, 11, 7));
    }
    const y = Number(m[1]);
    const mo = Number(m[2]);
    const d = Number(m[3]);
    return new Date(Date.UTC(y, mo - 1, d));
  }

  function toISODate(d) {
    const y = d.getUTCFullYear();
    const m = String(d.getUTCMonth() + 1).padStart(2, '0');
    const day = String(d.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function isoToExcelSerial(isoStr) {
    const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(isoStr == null ? '' : isoStr).trim());
    if (!m) return null;
    const utcMs = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    return Math.round((utcMs - EXCEL_EPOCH_UTC_MS) / MS_PER_DAY);
  }

  function excelSerialToISO(serial) {
    if (typeof serial !== 'number' || !isFinite(serial)) return '';
    if (serial < MIN_EXCEL_SERIAL || serial > MAX_EXCEL_SERIAL) return '';
    const d = new Date(EXCEL_EPOCH_UTC_MS + Math.round(serial) * MS_PER_DAY);
    return toISODate(d);
  }

  function distDaysToRange(ms, minMs, maxMs) {
    if (ms < minMs) return Math.round((minMs - ms) / MS_PER_DAY);
    if (ms > maxMs) return Math.round((ms - maxMs) / MS_PER_DAY);
    return 0;
  }

  function computeSpanMetrics(isoList) {
    const msList = [];
    const months = new Set();
    for (let i = 0; i < isoList.length; i++) {
      const iso = isoList[i];
      if (!iso) continue;
      msList.push(parseISODate(iso).getTime());
      months.add(iso.slice(0, 7));
    }
    if (!msList.length) return { count: 0, spanDays: Infinity, distinctMonths: Infinity, minMs: 0, maxMs: 0 };
    const minMs = Math.min.apply(null, msList);
    const maxMs = Math.max.apply(null, msList);
    return {
      count: msList.length,
      spanDays: Math.round((maxMs - minMs) / MS_PER_DAY),
      distinctMonths: months.size,
      minMs,
      maxMs,
    };
  }

  function classifyDateToken(val) {
    if (val == null || val === '') return null;
    if (typeof val === 'number') {
      const iso = excelSerialToISO(val);
      if (!iso) return null;
      return { kind: 'serial', iso, y: Number(iso.slice(0, 4)), m: Number(iso.slice(5, 7)), d: Number(iso.slice(8, 10)) };
    }
    const s = String(val).trim();
    if (!s) return null;
    if (/^\d{5}(?:\.\d+)?$/.test(s)) {
      const iso = excelSerialToISO(Number(s));
      if (!iso) return null;
      return { kind: 'serial', iso, y: Number(iso.slice(0, 4)), m: Number(iso.slice(5, 7)), d: Number(iso.slice(8, 10)) };
    }
    const yf = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T\s].*)?$/.exec(s);
    if (yf) {
      return { kind: 'yearFirst', y: Number(yf[1]), a: Number(yf[2]), b: Number(yf[3]) };
    }
    const yl = /^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})(?:[T\s].*)?$/.exec(s);
    if (yl) {
      return { kind: 'yearLast', a: Number(yl[1]), b: Number(yl[2]), y: Number(yl[3]) };
    }
    return null;
  }

  function inferDateOrderFromSamples(samples) {
    const list = Array.isArray(samples) ? samples : [];
    const tokens = [];
    let ymdProof = 0;
    let ydmProof = 0;
    let dmyProof = 0;
    let mdyProof = 0;

    for (let i = 0; i < list.length; i++) {
      const tok = classifyDateToken(list[i]);
      if (!tok) continue;
      tokens.push(tok);
      if (tok.kind === 'yearFirst') {
        if (tok.b > 12 && isValidCalendarYMD(tok.y, tok.a, tok.b)) ymdProof += 1;
        else if (tok.a > 12 && isValidCalendarYMD(tok.y, tok.b, tok.a)) ydmProof += 1;
      } else if (tok.kind === 'yearLast') {
        if (tok.a > 12 && isValidCalendarYMD(tok.y, tok.b, tok.a)) dmyProof += 1;
        else if (tok.b > 12 && isValidCalendarYMD(tok.y, tok.a, tok.b)) mdyProof += 1;
      }
    }

    const dashYearFirstOrder = (ydmProof > ymdProof) ? 'YDM' : 'YMD';

    // Collect non-slash unambiguous anchors (day > 12) to help disambiguate slash dates too
    const preAnchors = [];
    for (let i = 0; i < tokens.length; i++) {
      const tok = tokens[i];
      if (tok.kind === 'serial' && tok.d > 12) {
        preAnchors.push(parseISODate(tok.iso).getTime());
      } else if (tok.kind === 'yearFirst') {
        const iso = dashYearFirstOrder === 'YDM' ? formatYMD(tok.y, tok.b, tok.a) : formatYMD(tok.y, tok.a, tok.b);
        if (iso && Number(iso.slice(8, 10)) > 12) {
          preAnchors.push(parseISODate(iso).getTime());
        }
      }
    }

    let slashOrder = 'DMY';
    if (dmyProof > mdyProof) {
      slashOrder = 'DMY';
    } else if (mdyProof > dmyProof) {
      slashOrder = 'MDY';
    } else {
      const ylTokens = tokens.filter(function (t) { return t.kind === 'yearLast'; });
      if (ylTokens.length) {
        const dmyDates = ylTokens.map(function (t) { return formatYMD(t.y, t.b, t.a); }).filter(Boolean);
        const mdyDates = ylTokens.map(function (t) { return formatYMD(t.y, t.a, t.b); }).filter(Boolean);
        if (preAnchors.length) {
          const pMin = Math.min.apply(null, preAnchors);
          const pMax = Math.max.apply(null, preAnchors);
          const dmyDist = dmyDates.reduce(function (acc, iso) { return acc + distDaysToRange(parseISODate(iso).getTime(), pMin, pMax); }, 0);
          const mdyDist = mdyDates.reduce(function (acc, iso) { return acc + distDaysToRange(parseISODate(iso).getTime(), pMin, pMax); }, 0);
          if (mdyDist < dmyDist) slashOrder = 'MDY';
          else slashOrder = 'DMY';
        } else {
          const dmyM = computeSpanMetrics(dmyDates);
          const mdyM = computeSpanMetrics(mdyDates);
          if (mdyM.count > dmyM.count) {
            slashOrder = 'MDY';
          } else if (dmyM.count === mdyM.count && mdyM.count >= 2) {
            if (mdyM.spanDays + 15 < dmyM.spanDays || (mdyM.spanDays < dmyM.spanDays && mdyM.distinctMonths < dmyM.distinctMonths)) {
              slashOrder = 'MDY';
            } else {
              slashOrder = 'DMY';
            }
          }
        }
      }
    }

    // Build full unambiguous anchor cluster (all dates whose day > 12 under inferred format)
    const anchors = preAnchors.slice();
    const ambigSwappable = [];
    for (let i = 0; i < tokens.length; i++) {
      const tok = tokens[i];
      if (tok.kind === 'yearLast') {
        const iso = (tok.a > 12)
          ? formatYMD(tok.y, tok.b, tok.a)
          : ((tok.b > 12) ? formatYMD(tok.y, tok.a, tok.b)
            : (slashOrder === 'MDY' ? formatYMD(tok.y, tok.a, tok.b) : formatYMD(tok.y, tok.b, tok.a)));
        if (iso && Number(iso.slice(8, 10)) > 12) {
          anchors.push(parseISODate(iso).getTime());
        }
      } else if (tok.kind === 'serial' || tok.kind === 'yearFirst') {
        const iso = tok.kind === 'serial'
          ? tok.iso
          : (dashYearFirstOrder === 'YDM' ? formatYMD(tok.y, tok.b, tok.a) : formatYMD(tok.y, tok.a, tok.b));
        if (iso) {
          const sw = swapMonthDayIso(iso);
          if (sw) ambigSwappable.push({ raw: iso, swapped: sw });
        }
      }
    }

    let anchorMinMs = 0;
    let anchorMaxMs = 0;
    let anchorCount = anchors.length;
    let preferSwapAmbiguous = false;

    if (anchorCount > 0) {
      anchorMinMs = Math.min.apply(null, anchors);
      anchorMaxMs = Math.max.apply(null, anchors);
    } else if (ambigSwappable.length >= 2) {
      const rawM = computeSpanMetrics(ambigSwappable.map(function (x) { return x.raw; }));
      const swapM = computeSpanMetrics(ambigSwappable.map(function (x) { return x.swapped; }));
      if (rawM.spanDays >= 60 && swapM.spanDays <= 21 && swapM.distinctMonths < rawM.distinctMonths) {
        preferSwapAmbiguous = true;
        anchorMinMs = swapM.minMs;
        anchorMaxMs = swapM.maxMs;
      }
    }

    return {
      slashOrder,
      dashYearFirstOrder,
      anchorMinMs,
      anchorMaxMs,
      anchorCount,
      preferSwapAmbiguous,
    };
  }

  function normalizeExcelDate(val, dateContext) {
    const tok = classifyDateToken(val);
    if (!tok) return '';
    const ctx = dateContext || {};
    if (tok.kind === 'serial') {
      return tok.iso;
    }
    if (tok.kind === 'yearFirst') {
      if (ctx.dashYearFirstOrder === 'YDM') {
        return formatYMD(tok.y, tok.b, tok.a) || (tok.b > 12 ? formatYMD(tok.y, tok.a, tok.b) : '');
      }
      return formatYMD(tok.y, tok.a, tok.b);
    }
    if (tok.kind === 'yearLast') {
      if (tok.a > 12) return formatYMD(tok.y, tok.b, tok.a);
      if (tok.b > 12) return formatYMD(tok.y, tok.a, tok.b);
      return ctx.slashOrder === 'MDY' ? formatYMD(tok.y, tok.a, tok.b) : formatYMD(tok.y, tok.b, tok.a);
    }
    return '';
  }

  function resolveDateWithContext(rawVal, expectedIso, dateContext) {
    const tok = classifyDateToken(rawVal);
    if (!tok) return { iso: '', swapped: false };
    const iso = normalizeExcelDate(rawVal, dateContext);
    if (!iso) return { iso: '', swapped: false };

    const swapped = swapMonthDayIso(iso);
    if (!swapped) return { iso, swapped: false };

    if (expectedIso) {
      if (iso === expectedIso) return { iso, swapped: false };
      if (swapped === expectedIso) return { iso: swapped, swapped: true };
    }

    // Repair US-locale month<->day swapped Excel serials / ISO cells using workbook anchor cluster
    const ctx = dateContext || {};
    if (tok.kind === 'serial' || tok.kind === 'yearFirst') {
      if (ctx.anchorCount > 0) {
        const rawDist = distDaysToRange(parseISODate(iso).getTime(), ctx.anchorMinMs, ctx.anchorMaxMs);
        const swapDist = distDaysToRange(parseISODate(swapped).getTime(), ctx.anchorMinMs, ctx.anchorMaxMs);
        if (rawDist >= SWAP_OUTLIER_MIN_DAYS && swapDist <= SWAP_TARGET_MAX_DAYS && rawDist >= swapDist * 3 + 15) {
          return { iso: swapped, swapped: true };
        }
      } else if (ctx.preferSwapAmbiguous) {
        return { iso: swapped, swapped: true };
      }
    }

    return { iso, swapped: false };
  }

  function getHolidaySet(holidays) {
    const list = Array.isArray(holidays) ? holidays : [];
    const set = new Set();
    for (let i = 0; i < list.length; i++) {
      const h = list[i];
      const d = typeof h === 'string' ? h : (h && h.date);
      if (d) set.add(String(d).trim());
    }
    return set;
  }

  function isWorkingDay(dateUtc, weekendCode, holidaySet) {
    const dow = dateUtc.getUTCDay();
    if (dow === 0) return false;
    if (Number(weekendCode) === WEEKEND_SAT_SUN && dow === 6) return false;
    if (holidaySet && holidaySet.has(toISODate(dateUtc))) return false;
    return true;
  }

  function getWorkingDate(dayNum, config, holidays) {
    const startStr = (config && config.Default_Start_Date) ? config.Default_Start_Date : DEFAULT_CONFIG.Default_Start_Date;
    const wkCode = (config && config.Weekend_Code != null) ? Number(config.Weekend_Code) : WEEKEND_SUN_ONLY;
    const hSet = getHolidaySet(holidays);
    const d = parseISODate(startStr);
    const target = Math.max(1, Math.round(Number(dayNum) || 1));
    let count = 0;
    let guard = 0;
    while (guard < MAX_WORKING_DAY_SCAN) {
      if (isWorkingDay(d, wkCode, hSet)) {
        count += 1;
        if (count === target) return new Date(d.getTime());
      }
      d.setUTCDate(d.getUTCDate() + 1);
      guard += 1;
    }
    return d;
  }

  function calendarDateToWorkingDay(dateStr, config, holidays) {
    const norm = normalizeExcelDate(dateStr);
    if (!norm) return 1;
    const target = parseISODate(norm);
    const startStr = (config && config.Default_Start_Date) ? config.Default_Start_Date : DEFAULT_CONFIG.Default_Start_Date;
    const wkCode = (config && config.Weekend_Code != null) ? Number(config.Weekend_Code) : WEEKEND_SUN_ONLY;
    const hSet = getHolidaySet(holidays);
    const d = parseISODate(startStr);
    if (target.getTime() < d.getTime()) return 1;
    let count = 0;
    let guard = 0;
    while (d.getTime() <= target.getTime() && guard < MAX_WORKING_DAY_SCAN) {
      if (isWorkingDay(d, wkCode, hSet)) count += 1;
      d.setUTCDate(d.getUTCDate() + 1);
      guard += 1;
    }
    return Math.max(1, count);
  }

  function fmtDDMM(d) {
    return `${String(d.getUTCDate()).padStart(2, '0')}/${String(d.getUTCMonth() + 1).padStart(2, '0')}`;
  }

  function fmtDDMMYYYY(d) {
    return `${fmtDDMM(d)}/${d.getUTCFullYear()}`;
  }

  function fmtDowDate(d) {
    return `${VN_DOW[d.getUTCDay()]} ${fmtDDMM(d)}`;
  }

  function fmtRange(s, e, timeScale, config, holidays) {
    if (timeScale === 'relative') {
      return s === e ? `T+${s}` : `T+${s}–T+${e}`;
    }
    const ds = getWorkingDate(s, config, holidays);
    const de = getWorkingDate(e, config, holidays);
    return s === e ? fmtDDMM(ds) : `${fmtDDMM(ds)}–${fmtDDMM(de)}`;
  }

  function fmtRangeLong(s, e, config, holidays) {
    const ds = getWorkingDate(s, config, holidays);
    const de = getWorkingDate(e, config, holidays);
    const cal = s === e ? fmtDowDate(ds) : `${fmtDowDate(ds)} → ${fmtDowDate(de)}`;
    const rel = s === e ? `T+${s}` : `T+${s}–T+${e}`;
    return `${cal} (${rel})`;
  }

  function buildHierarchyIndex(items) {
    const byWbs = new Map();
    const childrenByParent = new Map();
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      if (it && it.wbs) byWbs.set(it.wbs, it);
    }
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      if (!it || !it.wbs) continue;
      if (it.type !== 'phase' && it.parent && byWbs.has(it.parent) && it.parent !== it.wbs) {
        if (!childrenByParent.has(it.parent)) childrenByParent.set(it.parent, []);
        childrenByParent.get(it.parent).push(it);
      }
    }
    function calcDepth(it) {
      if (it.type === 'phase') return 0;
      let depth = 0;
      let cur = it;
      const seen = new Set([it.wbs]);
      while (cur && cur.parent && byWbs.has(cur.parent) && !seen.has(cur.parent)) {
        seen.add(cur.parent);
        depth += 1;
        cur = byWbs.get(cur.parent);
      }
      return depth;
    }
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      it.depth = calcDepth(it);
      const kids = childrenByParent.get(it.wbs) || [];
      it.hasChildren = kids.length > 0;
    }
    return { byWbs, childrenByParent };
  }

  function normalizeCauPhanToken(raw) {
    const s = String(raw == null ? '' : raw).trim().toLowerCase();
    if (!s) return '';
    if (s === 'quy trình' || s === 'quy trinh') return 'Quy trình';
    if (s === 'dữ liệu' || s === 'du lieu') return 'Dữ liệu';
    if (s === 'số hóa' || s === 'so hoa') return 'Số hóa';
    if (s === 'chung') return 'Chung';
    return '';
  }

  function inferTaskCauPhan(task) {
    const t = task || {};
    const norm = normalizeCauPhanToken(t.cauPhan);
    if (String(t.type || '').toLowerCase() === 'phase') {
      return norm || 'Chung';
    }
    if (norm && norm !== 'Chung') return norm;
    const comp = String(t.compartment || '').trim().toLowerCase();
    const text = `${comp} ${String(t.name || '')} ${String(t.deliverable || '')} ${String(t.pic || '')}`.toLowerCase();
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

  function collectLeafTasks(wbs, childrenByParent, visited) {
    const kids = childrenByParent.get(wbs) || [];
    let out = [];
    for (let i = 0; i < kids.length; i++) {
      const c = kids[i];
      if (visited.has(c.wbs)) continue;
      visited.add(c.wbs);
      if (c.hasChildren) {
        out = out.concat(collectLeafTasks(c.wbs, childrenByParent, visited));
      } else {
        out.push(c);
      }
    }
    return out;
  }

  function recomputeScheduleAndValidate(data, extraWarnings) {
    const items = data.items;
    const config = data.config;
    const holidays = data.holidays;
    const warnings = Array.isArray(extraWarnings) ? extraWarnings.slice() : [];
    const rowWarningsMap = new Map();

    function addWarn(wbs, type, msg) {
      warnings.push({ wbs, type, msg });
      if (wbs) {
        if (!rowWarningsMap.has(wbs)) rowWarningsMap.set(wbs, []);
        rowWarningsMap.get(wbs).push(msg);
      }
    }

    const { childrenByParent } = buildHierarchyIndex(items);
    const allWbsSet = new Set(items.map(function (x) { return x.wbs; }));

    // Pass 1: validate dependencies and resolve initial effective bounds & leaf progress for tasks
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      const rawDeps = Array.isArray(it.deps) ? it.deps : [];
      it.validDeps = rawDeps.filter(function (depWbs) {
        if (!allWbsSet.has(depWbs)) {
          addWarn(it.wbs, 'dep', `WBS ${it.wbs}: Phụ thuộc "${depWbs}" không tồn tại (đã bỏ qua).`);
          return false;
        }
        return true;
      });

      if (it.type === 'task') {
        let s = it.startDateOverride ? calendarDateToWorkingDay(it.startDateOverride, config, holidays) : Number(it.start);
        let e = it.endDateOverride ? calendarDateToWorkingDay(it.endDateOverride, config, holidays) : Number(it.end);
        if (!s || isNaN(s) || s < 1) s = 1;
        if (!e || isNaN(e) || e < 1) e = s;
        if (e < s) {
          addWarn(it.wbs, 'date', `WBS ${it.wbs}: Ngày kết thúc (${e}) nhỏ hơn ngày bắt đầu (${s}) — đã tự cân bằng.`);
          e = s;
        }
        it.effStart = s;
        it.effEnd = e;

        if (!it.hasChildren) {
          if (it.cauPhan !== undefined) {
            const normCp = normalizeCauPhanToken(it.cauPhan);
            if (!normCp || normCp === 'Chung') {
              addWarn(it.wbs, 'cauphan', `WBS ${it.wbs}: Đầu việc chưa được gán Cấu phần (Quy trình / Dữ liệu / Số hóa).`);
            }
          }
          const paired = pairStatusPct(it.trangThai, it.pct);
          it.effPct = paired.pct;
          it.effTrangThai = paired.trangThai;
        }
      }
    }

    // Pass 2: bottom-up schedule & progress rollup across summary tasks (depth >= 1) then phases (depth 0)
    const containers = items
      .filter(function (it) { return it.type === 'phase' || it.hasChildren; })
      .sort(function (a, b) { return (b.depth || 0) - (a.depth || 0); });

    for (let i = 0; i < containers.length; i++) {
      const it = containers[i];
      const children = childrenByParent.get(it.wbs) || [];
      const hasChildren = children.length > 0;
      const minChild = hasChildren ? Math.min.apply(null, children.map(function (c) { return c.effStart; })) : 1;
      const maxChild = hasChildren ? Math.max.apply(null, children.map(function (c) { return c.effEnd; })) : 1;
      it.rollupStart = minChild;
      it.rollupEnd = maxChild;

      if (it.autoRollup && hasChildren && !it.startDateOverride && !it.endDateOverride) {
        it.effStart = minChild;
        it.effEnd = maxChild;
        it.start = minChild;
        it.end = maxChild;
      } else if (it.type === 'phase') {
        let s = it.startDateOverride ? calendarDateToWorkingDay(it.startDateOverride, config, holidays) : Number(it.start);
        let e = it.endDateOverride ? calendarDateToWorkingDay(it.endDateOverride, config, holidays) : Number(it.end);
        if (!s || isNaN(s) || s < 1) s = minChild;
        if (!e || isNaN(e) || e < 1) e = maxChild;
        if (e < s) {
          addWarn(it.wbs, 'date', `Nhóm ${it.wbs}: Ngày kết thúc nhỏ hơn ngày bắt đầu — đã tự cân bằng.`);
          e = s;
        }
        it.effStart = s;
        it.effEnd = e;
        if (hasChildren && (s !== minChild || e !== maxChild)) {
          const parentLbl = fmtRange(s, e, 'calendar', config, holidays);
          const childLbl = fmtRange(minChild, maxChild, 'calendar', config, holidays);
          addWarn(
            it.wbs,
            'mismatch',
            `Nhóm ${it.wbs}: Ngày cha (${parentLbl}) đang lệch với phạm vi việc con (${childLbl}) — cần sửa ngày con hoặc cuộn lại.`
          );
        }
      }

      const progressBasis = it.type === 'phase'
        ? collectLeafTasks(it.wbs, childrenByParent, new Set([it.wbs]))
        : children;
      if (progressBasis.length) {
        const avg = Math.round(progressBasis.reduce(function (acc, c) { return acc + (Number(c.effPct) || 0); }, 0) / progressBasis.length);
        it.effPct = avg;
        if (progressBasis.every(function (c) { return c.effTrangThai === 'Hoàn thành'; })) it.effTrangThai = 'Hoàn thành';
        else if (progressBasis.every(function (c) { return c.effTrangThai === 'Tạm dừng'; })) it.effTrangThai = 'Tạm dừng';
        else if (avg > 0 || progressBasis.some(function (c) { return c.effTrangThai === 'Đang làm' || c.effTrangThai === 'Hoàn thành'; })) it.effTrangThai = 'Đang làm';
        else it.effTrangThai = 'Chưa bắt đầu';
      } else {
        const paired = pairStatusPct(it.trangThai, it.pct);
        it.effPct = paired.pct;
        it.effTrangThai = paired.trangThai;
      }
    }

    return { warnings, rowWarningsMap };
  }

  // ───────── Chế độ xem gom nhóm: 3 cấu phần / 5 bước (chỉ hiển thị, không đổi dữ liệu) ─────────
  const VIEW_GROUP_MODES = ['wbs', 'cauphan', 'buoc'];
  const BUOC_LABELS = { 1: 'B1 · Đầu bài', 2: 'B2 · Thiết kế / Prototype', 3: 'B3 · Phát triển', 4: 'B4 · Kiểm thử SIT/UAT', 5: 'B5 · Bàn giao / Golive' };

  // Bước của một đầu việc đọc từ cột Mode ("B1 · Đầu bài" … "B5 · Golive"); 0 = điều phối / khác
  function taskBuoc(t) {
    const m = /^\s*B\s*([1-5])\b/i.exec(String((t && t.mode) || ''));
    return m ? Number(m[1]) : 0;
  }

  function viewGroupKey(t, mode) {
    if (mode === 'buoc') {
      const b = taskBuoc(t);
      return { key: 'B' + b, order: b === 0 ? 9 : b, label: b === 0 ? 'Điều phối / khác' : BUOC_LABELS[b] };
    }
    const cp = normalizeCauPhanToken(t && t.cauPhan) || 'Chung';
    const order = CANONICAL_CAU_PHAN.indexOf(cp);
    return { key: cp, order: order < 0 ? 9 : order, label: cp === 'Chung' ? 'Chưa gán cấu phần' : cp };
  }

  /**
   * Chèn dòng nhóm ảo dưới mỗi hạng mục có việc con là lá, gom việc con theo cấu phần hoặc theo bước.
   * Không sửa items gốc: việc con được sao chép nông (tăng depth hiển thị). Dòng ảo có virtual=true,
   * wbs dạng "<cha>~<khóa>" để thu gọn/mở; không bao giờ được ghi về Sheet hay tính vào KPI.
   */
  function applyViewGrouping(rows, mode, collapsed) {
    if (mode !== 'cauphan' && mode !== 'buoc') return rows;
    const coll = collapsed || new Set();
    const out = [];
    let i = 0;
    while (i < rows.length) {
      const r = rows[i];
      out.push(r);
      i++;
      if (r.type === 'phase' || !r.hasChildren) continue;
      const kids = [];
      while (i < rows.length && rows[i].parent === r.wbs && !rows[i].hasChildren && rows[i].type !== 'phase') {
        kids.push(rows[i]);
        i++;
      }
      if (!kids.length) continue;
      const groups = new Map();
      kids.forEach(function (k) {
        const g = viewGroupKey(k, mode);
        if (!groups.has(g.key)) groups.set(g.key, { g: g, list: [] });
        groups.get(g.key).list.push(k);
      });
      Array.from(groups.values())
        .sort(function (a, b) { return a.g.order - b.g.order; })
        .forEach(function (grp) {
          const list = grp.list;
          const vw = r.wbs + '~' + grp.g.key;
          const avg = Math.round(list.reduce(function (s, k) { return s + (Number(k.effPct) || 0); }, 0) / list.length);
          let st = 'Chưa bắt đầu';
          if (list.every(function (k) { return k.effTrangThai === 'Hoàn thành'; })) st = 'Hoàn thành';
          else if (avg > 0 || list.some(function (k) { return ['Đang làm', 'Hoàn thành'].indexOf(k.effTrangThai) >= 0; })) st = 'Đang làm';
          out.push({
            virtual: true, viewGroup: mode, wbs: vw, parent: r.wbs, type: 'task', hasChildren: true,
            depth: (r.depth || 0) + 1, name: grp.g.label + ' (' + list.length + ')',
            cauPhan: mode === 'cauphan' ? grp.g.key : '', maTB: '', pic: '', support: '', deliverable: '', compartment: '',
            priority: 'Trung bình', styleType: 'Chính thức', validDeps: [], deps: [],
            effStart: Math.min.apply(null, list.map(function (k) { return k.effStart; })),
            effEnd: Math.max.apply(null, list.map(function (k) { return k.effEnd; })),
            effPct: avg, effTrangThai: st,
          });
          if (coll.has(vw)) return;
          list.forEach(function (k) { out.push(Object.assign({}, k, { depth: (k.depth || 0) + 1, viewGroupKey: vw })); });
        });
    }
    return out;
  }

  function getMaxDay(items) {
    let maxItem = 1;
    for (let i = 0; i < items.length; i++) {
      const x = items[i];
      const candidate = x.effEnd || x.end || 1;
      if (candidate > maxItem) maxItem = candidate;
    }
    return Math.max(5, maxItem);
  }

  function getPeriodRange(items, period) {
    const maxD = getMaxDay(items);
    if (!period || period === 'all') return { startDay: 1, endDay: maxD };
    const matched = items.filter(function (x) { return x.period === period; });
    if (!matched.length) return { startDay: 1, endDay: maxD };
    return {
      startDay: Math.min.apply(null, matched.map(function (x) { return x.effStart || 1; })),
      endDay: Math.max.apply(null, matched.map(function (x) { return x.effEnd || 1; })),
    };
  }

  function getVisibleRows(items, filters) {
    const q = String(filters.search == null ? '' : filters.search).trim().toLowerCase();
    const period = filters.period || 'all';
    const picFilter = filters.picFilter || 'all';
    const priority = filters.priority || 'all';
    const cauPhanFilter = filters.cauPhanFilter || 'all';
    const statusFilter = filters.statusFilter || 'all';
    const activeBlock = filters.activeBlock || '';
    const collapsed = filters.collapsed || new Set();

    const { byWbs, childrenByParent } = buildHierarchyIndex(items);

    function taskMatches(t) {
      if (priority !== 'all' && t.priority !== priority) return false;
      if (cauPhanFilter !== 'all' && (t.cauPhan || 'Chung') !== cauPhanFilter) return false;
      if (statusFilter !== 'all') {
        const effSt = t.effTrangThai || t.trangThai || 'Chưa bắt đầu';
        if (effSt !== statusFilter) return false;
      }
      if (activeBlock && (!Array.isArray(t.blocks) || t.blocks.indexOf(activeBlock) < 0)) return false;
      if (picFilter !== 'all') {
        const taskUnits = splitUnits(t.pic).concat(splitUnits(t.support));
        if (taskUnits.indexOf(picFilter) < 0) return false;
      }
      if (q) {
        const hay = [
          t.wbs, t.name, t.pic, t.support, t.compartment, t.cauPhan, t.maTB, t.layers,
          (t.blocks || []).join(' '), t.deliverable, t.notes,
        ].join(' ').toLowerCase();
        if (hay.indexOf(q) < 0) return false;
      }
      return true;
    }

    function collectSubtree(parentWbs, visited) {
      const kids = childrenByParent.get(parentWbs) || [];
      const out = [];
      for (let i = 0; i < kids.length; i++) {
        const child = kids[i];
        if (visited.has(child.wbs)) continue;
        visited.add(child.wbs);
        const childSub = collectSubtree(child.wbs, visited);
        const matched = child.hasChildren ? (childSub.length > 0 || taskMatches(child)) : taskMatches(child);
        if (matched) {
          // When a specific CauPhan or Status filter is active and a summary task only matched via its own fields while having NO matching children, only keep if its children matched or it has no children
          if (child.hasChildren && (cauPhanFilter !== 'all' || statusFilter !== 'all' || q || picFilter !== 'all' || activeBlock) && childSub.length === 0) {
            continue;
          }
          out.push(child);
          if (!collapsed.has(child.wbs)) {
            for (let j = 0; j < childSub.length; j++) out.push(childSub[j]);
          }
        }
      }
      return out;
    }

    const phases = items.filter(function (x) { return x.type === 'phase'; });
    const result = [];
    const emitted = new Set();
    const noTaskFilterActive = !q && priority === 'all' && picFilter === 'all' && cauPhanFilter === 'all' && statusFilter === 'all' && !activeBlock;

    for (let i = 0; i < phases.length; i++) {
      const p = phases[i];
      if (period !== 'all' && p.period !== period) continue;
      const visited = new Set([p.wbs]);
      const matchedDesc = collectSubtree(p.wbs, visited);
      if (matchedDesc.length > 0 || noTaskFilterActive) {
        result.push(p);
        emitted.add(p.wbs);
        if (!collapsed.has(p.wbs)) {
          for (let j = 0; j < matchedDesc.length; j++) {
            result.push(matchedDesc[j]);
            emitted.add(matchedDesc[j].wbs);
          }
        }
      }
    }

    // Preserve any top-level orphan tasks whose parent does not exist in items
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      if (it.type === 'phase' || emitted.has(it.wbs)) continue;
      if (it.parent && byWbs.has(it.parent)) continue;
      if (period !== 'all' && it.period !== period) continue;
      const visited = new Set([it.wbs]);
      const sub = collectSubtree(it.wbs, visited);
      if (taskMatches(it) || sub.length > 0) {
        result.push(it);
        emitted.add(it.wbs);
        if (!collapsed.has(it.wbs)) {
          for (let j = 0; j < sub.length; j++) {
            result.push(sub[j]);
            emitted.add(sub[j].wbs);
          }
        }
      }
    }
    return result;
  }

  function getConnectedSet(items, wbs) {
    const item = items.find(function (x) { return x.wbs === wbs; });
    const connected = new Set();
    if (!item) return connected;
    const deps = item.validDeps || item.deps || [];
    for (let i = 0; i < deps.length; i++) connected.add(deps[i]);
    for (let i = 0; i < items.length; i++) {
      const candidate = items[i];
      const cDeps = candidate.validDeps || candidate.deps || [];
      if (cDeps.indexOf(wbs) >= 0) connected.add(candidate.wbs);
    }
    return connected;
  }

  function extractUniquePeriods(items) {
    const periods = [];
    for (let i = 0; i < items.length; i++) {
      const p = items[i].period;
      if (p && periods.indexOf(p) < 0) periods.push(p);
    }
    return periods;
  }

  function extractUniqueUnits(items) {
    const unitSet = new Set();
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      splitUnits(it.pic).forEach(function (u) { unitSet.add(u); });
      splitUnits(it.support).forEach(function (u) { unitSet.add(u); });
    }
    return Array.from(unitSet).sort(function (a, b) { return a.localeCompare(b, 'vi'); });
  }

  return {
    MS_PER_DAY,
    EXCEL_EPOCH_UTC_MS,
    WEEKEND_SUN_ONLY,
    WEEKEND_SAT_SUN,
    PHASE_ROW_HEIGHT,
    TASK_ROW_HEIGHT,
    VN_DOW,
    CANONICAL_CAU_PHAN,
    TRANG_THAI_LIST,
    BAO_CAO_TUAN_LIST,
    BAO_CAO_CHUA,
    pairStatusPct,
    DEFAULT_SIX_BLOCKS,
    COMPACT_COLS,
    FULL_COLS,
    createEmptyData,
    createDefaultData,
    esc,
    splitUnits,
    normalizeCauPhanToken,
    inferTaskCauPhan,
    isValidCalendarYMD,
    parseISODate,
    toISODate,
    isoToExcelSerial,
    excelSerialToISO,
    inferDateOrderFromSamples,
    normalizeExcelDate,
    resolveDateWithContext,
    getHolidaySet,
    isWorkingDay,
    getWorkingDate,
    calendarDateToWorkingDay,
    VIEW_GROUP_MODES,
    BUOC_LABELS,
    taskBuoc,
    applyViewGrouping,
    fmtDDMM,
    fmtDDMMYYYY,
    fmtDowDate,
    fmtRange,
    fmtRangeLong,
    recomputeScheduleAndValidate,
    getMaxDay,
    getPeriodRange,
    getVisibleRows,
    getConnectedSet,
    extractUniquePeriods,
    extractUniqueUnits,
  };
});

