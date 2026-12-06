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

  const COMPACT_COLS = [
    { key: 'wbs', label: 'WBS', width: 52, align: 'center' },
    { key: 'name', label: 'Hạng mục', width: 245, align: 'left' },
    { key: 'pic', label: 'PIC', width: 145, align: 'left' },
    { key: 'support', label: 'Phối hợp', width: 185, align: 'left' },
    { key: 'range', label: 'Thời gian', width: 96, align: 'center' },
  ];

  const FULL_COLS = [
    { key: 'wbs', label: 'WBS', width: 52, align: 'center' },
    { key: 'name', label: 'Hạng mục', width: 235, align: 'left' },
    { key: 'pic', label: 'PIC', width: 140, align: 'left' },
    { key: 'support', label: 'Phối hợp', width: 175, align: 'left' },
    { key: 'deliverable', label: 'Sản phẩm đầu ra', width: 230, align: 'left' },
    { key: 'priority', label: 'Ưu tiên', width: 100, align: 'center' },
    { key: 'compartment', label: 'Cấu phần', width: 130, align: 'left' },
    { key: 'range', label: 'Thời gian', width: 96, align: 'center' },
    { key: 'deps', label: 'Phụ thuộc', width: 82, align: 'center' },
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
      cauPhan: 'Chung', maTB: 'TB-TK', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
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
      cauPhan: 'Chung', maTB: 'TB-TK', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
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
      cauPhan: 'Chung', maTB: 'TB-TK', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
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

  function normalizeExcelDate(val) {
    if (val == null || val === '') return '';
    if (typeof val === 'number') {
      return excelSerialToISO(val);
    }
    const s = String(val).trim();
    if (/^\d{5}(?:\.\d+)?$/.test(s)) {
      return excelSerialToISO(Number(s));
    }
    const iso = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
    if (iso) {
      return `${iso[1]}-${iso[2]}-${iso[3]}`;
    }
    const dmy = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
    if (dmy) {
      return `${dmy[3]}-${dmy[2].padStart(2, '0')}-${dmy[1].padStart(2, '0')}`;
    }
    return '';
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

    const allWbsSet = new Set(items.map(function (x) { return x.wbs; }));

    // Pass 1: validate dependencies and resolve effective bounds for tasks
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
      }
    }

    // Pass 2: resolve phases with auto-rollup and parent-child mismatch detection
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      if (it.type !== 'phase') continue;
      const children = items.filter(function (c) { return c.type === 'task' && c.parent === it.wbs; });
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
      } else {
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
    }

    return { warnings, rowWarningsMap };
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
    const activeBlock = filters.activeBlock || '';
    const collapsed = filters.collapsed || new Set();

    const phases = items.filter(function (x) { return x.type === 'phase'; });
    const result = [];

    for (let i = 0; i < phases.length; i++) {
      const p = phases[i];
      if (period !== 'all' && p.period !== period) continue;
      const children = items.filter(function (x) { return x.type === 'task' && x.parent === p.wbs; });
      const matchedChildren = children.filter(function (t) {
        if (priority !== 'all' && t.priority !== priority) return false;
        if (activeBlock && (!Array.isArray(t.blocks) || t.blocks.indexOf(activeBlock) < 0)) return false;
        if (picFilter !== 'all') {
          const taskUnits = splitUnits(t.pic).concat(splitUnits(t.support));
          if (taskUnits.indexOf(picFilter) < 0) return false;
        }
        if (q) {
          const hay = [
            t.wbs, t.name, t.pic, t.support, t.compartment, t.layers,
            (t.blocks || []).join(' '), t.deliverable, t.notes,
          ].join(' ').toLowerCase();
          if (hay.indexOf(q) < 0) return false;
        }
        return true;
      });

      const noTaskFilterActive = !q && priority === 'all' && picFilter === 'all' && !activeBlock;
      if (matchedChildren.length > 0 || noTaskFilterActive) {
        result.push(p);
        if (!collapsed.has(p.wbs)) {
          for (let j = 0; j < matchedChildren.length; j++) {
            result.push(matchedChildren[j]);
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
    DEFAULT_SIX_BLOCKS,
    COMPACT_COLS,
    FULL_COLS,
    createDefaultData,
    esc,
    splitUnits,
    parseISODate,
    toISODate,
    isoToExcelSerial,
    excelSerialToISO,
    normalizeExcelDate,
    getHolidaySet,
    isWorkingDay,
    getWorkingDate,
    calendarDateToWorkingDay,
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
