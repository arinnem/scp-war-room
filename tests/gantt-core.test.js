// Tests for SCP War Room Gantt schedule engine & canonical uploaded v4 template seed (TDD RED -> GREEN).
// Covers: GC-1 canonical uploaded v4 template seed + War Room fields + deep clone;
// GC-2 working days & holidays (5d/6d); GC-3 Excel serial/date normalization;
// GC-4 dual-date override, auto-rollup, mismatch & invalid-dep warnings; GC-5 filtering, connected graph & XSS escaping.
const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../gantt/gantt-core.js');

test('GC-1 createDefaultData: matches canonical uploaded v4 template with War Room metadata as isolated deep clones', () => {
  const d1 = Core.createDefaultData();
  const d2 = Core.createDefaultData();

  assert.equal(d1.config.Default_Start_Date, '2026-12-07');
  assert.equal(d1.config.Weekend_Code, 11);
  assert.equal(d1.holidays.length, 1);
  assert.equal(d1.holidays[0].date, '2027-01-01');
  assert.equal(d1.blocksRef.length, 6);
  assert.equal(d1.meetings.length, 4);
  assert.equal(d1.items.filter((x) => x.type === 'phase').length, 4);
  assert.equal(d1.items.filter((x) => x.type === 'task').length, 12);

  // Canonical PICs & names from uploaded SCP_Gantt_MVPs_Resilient_Database-v4.xlsx
  const byWbs = Object.fromEntries(d1.items.map((x) => [x.wbs, x]));
  assert.equal(byWbs['1.1'].pic, 'Tiểu ban Quy trình & dữ liệu, Tiểu ban Số hóa');
  assert.equal(byWbs['3.1'].pic, 'Tiểu Ban G1, G2');
  assert.equal(byWbs['3.2'].pic, 'Tiểu Ban G4');
  assert.equal(byWbs['3.3'].pic, 'Tiểu Ban tương ứng với loại form mẫu');
  assert.equal(byWbs['3.4'].pic, 'Tiểu Ban Thư ký');
  assert.equal(byWbs['4.1'].name, 'Lọc, nạp dữ liệu cho 4 thư viện & danh mục dự án');
  assert.equal(byWbs['4.2'].name, 'Dev, test & chạy thử nghiệm theo kế hoạch từng block');

  // Unified War Room operational fields present on task rows
  assert.ok(['Quy trình', 'Dữ liệu', 'Số hóa', 'Chung'].includes(byWbs['1.1'].cauPhan));
  assert.ok(byWbs['1.1'].maTB.startsWith('TB-'));
  assert.ok(d1.meetings[0].ngay === '2026-12-07');

  // Mutating d1 must not leak into d2
  d1.config.Project_Title = 'Đã chỉnh sửa';
  d1.items[0].name = 'Thay đổi';
  d1.items[0].blocks.push('Khác');
  assert.notEqual(d2.config.Project_Title, 'Đã chỉnh sửa');
  assert.notEqual(d2.items[0].name, 'Thay đổi');
  assert.equal(d2.items[0].blocks.length, 6);
});

test('GC-2 working-day engine: 6d/wk (Sun off) and 5d/wk (Sat+Sun off) with holiday skip', () => {
  const hols = [{ date: '2027-01-01', name: 'Tết Dương lịch 2027' }];
  const cfg6 = { Default_Start_Date: '2026-12-07', Weekend_Code: 11 };
  const cfg5 = { Default_Start_Date: '2026-12-07', Weekend_Code: 1 };

  const cases6 = [
    [1, '2026-12-07'],
    [5, '2026-12-11'],
    [6, '2026-12-12'],
    [7, '2026-12-14'],
    [15, '2026-12-23'],
    [22, '2026-12-31'],
    [23, '2027-01-02'],
    [30, '2027-01-11'],
  ];
  for (const [dayNum, want] of cases6) {
    const got = Core.toISODate(Core.getWorkingDate(dayNum, cfg6, hols));
    assert.equal(got, want, `6d T+${dayNum}`);
    assert.equal(Core.calendarDateToWorkingDay(want, cfg6, hols), dayNum, `6d inverse ${want}`);
  }

  const cases5 = [
    [1, '2026-12-07'],
    [5, '2026-12-11'],
    [6, '2026-12-14'],
    [19, '2026-12-31'],
    [20, '2027-01-04'],
  ];
  for (const [dayNum, want] of cases5) {
    const got = Core.toISODate(Core.getWorkingDate(dayNum, cfg5, hols));
    assert.equal(got, want, `5d T+${dayNum}`);
    assert.equal(Core.calendarDateToWorkingDay(want, cfg5, hols), dayNum, `5d inverse ${want}`);
  }

  assert.equal(Core.calendarDateToWorkingDay('2026-11-01', cfg6, hols), 1);
  assert.equal(Core.calendarDateToWorkingDay('not-a-date', cfg6, hols), 1);
});

test('GC-3 Excel serial date conversion and normalizeExcelDate across formats', () => {
  const pairs = [
    ['2026-12-07', 46363],
    ['2027-01-01', 46388],
    ['2027-01-11', 46398],
  ];
  for (const [iso, serial] of pairs) {
    assert.equal(Core.isoToExcelSerial(iso), serial, `isoToExcelSerial(${iso})`);
    assert.equal(Core.excelSerialToISO(serial), iso, `excelSerialToISO(${serial})`);
    assert.equal(Core.normalizeExcelDate(serial), iso, `normalizeExcelDate(${serial})`);
  }

  assert.equal(Core.normalizeExcelDate('2026-12-07'), '2026-12-07');
  assert.equal(Core.normalizeExcelDate('2026-12-07T09:30:00Z'), '2026-12-07');
  assert.equal(Core.normalizeExcelDate('7/12/2026'), '2026-12-07');
  assert.equal(Core.normalizeExcelDate('01/01/2027'), '2027-01-01');

  for (const bad of ['', null, undefined, 'invalid', 100, 999999]) {
    assert.equal(Core.normalizeExcelDate(bad), '', `bad date: ${String(bad)}`);
  }
});

test('GC-4 recomputeScheduleAndValidate: auto-rollup, dual-date override, and warning diagnostics', () => {
  const data = Core.createDefaultData();
  const res = Core.recomputeScheduleAndValidate(data);

  assert.equal(res.warnings.length, 0);
  const byWbs = Object.fromEntries(data.items.map((x) => [x.wbs, x]));
  assert.deepEqual([byWbs['1'].effStart, byWbs['1'].effEnd], [1, 3]);
  assert.deepEqual([byWbs['2'].effStart, byWbs['2'].effEnd], [2, 5]);
  assert.deepEqual([byWbs['3'].effStart, byWbs['3'].effEnd], [6, 15]);
  assert.deepEqual([byWbs['4'].effStart, byWbs['4'].effEnd], [6, 30]);

  byWbs['3.1'].end = 18;
  const res2 = Core.recomputeScheduleAndValidate(data);
  assert.equal(res2.warnings.length, 0);
  assert.equal(byWbs['3'].effEnd, 18);

  byWbs['1.1'].startDateOverride = '2026-12-14';
  byWbs['1.1'].endDateOverride = '2026-12-15';
  Core.recomputeScheduleAndValidate(data);
  assert.deepEqual([byWbs['1.1'].effStart, byWbs['1.1'].effEnd], [7, 8]);
  assert.equal(byWbs['1'].effEnd, 8);

  byWbs['3'].autoRollup = false;
  byWbs['3'].start = 6;
  byWbs['3'].end = 12;
  byWbs['2.1'].start = 9;
  byWbs['2.1'].end = 4;
  byWbs['2.1'].deps = ['1.2', '9.9'];

  const res3 = Core.recomputeScheduleAndValidate(data);
  const types = res3.warnings.map((w) => w.type);
  assert.ok(types.includes('mismatch'));
  assert.ok(types.includes('date'));
  assert.ok(types.includes('dep'));
  assert.equal(byWbs['2.1'].effEnd, 9);
  assert.deepEqual(byWbs['2.1'].validDeps, ['1.2']);
});

test('GC-5 filtering, connected graph, period ranges, and XSS escaping', () => {
  const data = Core.createDefaultData();
  Core.recomputeScheduleAndValidate(data);

  const bidRows = Core.getVisibleRows(data.items, {
    search: '', period: 'all', picFilter: 'all', priority: 'all', activeBlock: 'Đấu thầu', collapsed: new Set(),
  });
  const bidWbs = bidRows.filter((r) => r.type === 'task').map((r) => r.wbs);
  assert.ok(bidWbs.includes('3.2'));
  assert.ok(!bidWbs.includes('3.1'));
  assert.ok(!bidWbs.includes('1.3'));

  const picRows = Core.getVisibleRows(data.items, {
    search: '', period: 'all', picFilter: 'Tiểu Ban G4', priority: 'all', activeBlock: '', collapsed: new Set(),
  });
  const picWbs = picRows.filter((r) => r.type === 'task').map((r) => r.wbs);
  assert.deepEqual(picWbs, ['3.2']);

  const colRows = Core.getVisibleRows(data.items, {
    search: '', period: 'all', picFilter: 'all', priority: 'all', activeBlock: '', collapsed: new Set(['1']),
  });
  assert.ok(colRows.some((r) => r.wbs === '1'));
  assert.ok(!colRows.some((r) => r.wbs === '1.1'));
  assert.ok(colRows.some((r) => r.wbs === '2.1'));

  const emptyRows = Core.getVisibleRows(data.items, {
    search: 'không-tồn-tại-xyz', period: 'all', picFilter: 'all', priority: 'all', activeBlock: '', collapsed: new Set(),
  });
  assert.deepEqual(emptyRows, []);

  const conn = Core.getConnectedSet(data.items, '2.3');
  assert.ok(conn.has('2.2'));
  assert.ok(conn.has('3.1'));
  assert.ok(conn.has('3.3'));
  assert.ok(conn.has('4.1'));

  assert.deepEqual(Core.getPeriodRange(data.items, 'Tuần 1 · MVPs'), { startDay: 1, endDay: 5 });
  assert.deepEqual(Core.getPeriodRange(data.items, 'all'), { startDay: 1, endDay: 30 });
  assert.equal(Core.esc('<img src="x" onerror=alert(1)> & \'ok\''), '&lt;img src=&quot;x&quot; onerror=alert(1)&gt; &amp; &#39;ok&#39;');
});

test('GC-6 createEmptyData: returns honest empty state with zero fake items/meetings/blocks and computes safely', () => {
  const empty = Core.createEmptyData();
  assert.deepEqual(empty.items, []);
  assert.deepEqual(empty.meetings, []);
  assert.deepEqual(empty.blocksRef, []);
  assert.deepEqual(empty.holidays, []);
  assert.equal(empty.config.Weekend_Code, Core.WEEKEND_SUN_ONLY);

  const res = Core.recomputeScheduleAndValidate(empty);
  assert.deepEqual(res.warnings, []);
  assert.deepEqual(Core.getVisibleRows(empty.items, {
    search: '', period: 'all', picFilter: 'all', priority: 'all', activeBlock: '', collapsed: new Set(),
  }), []);
  assert.equal(Core.getMaxDay(empty.items), 5);
  assert.deepEqual(Core.getPeriodRange(empty.items, 'all'), { startDay: 1, endDay: 5 });
});

test('GC-7 inferDateOrderFromSamples & resolveDateWithContext: resiliently infers yyyy-mm-dd, dd/mm/yyyy, mm/dd/yyyy, and repairs US-swapped serials from workbook cells', () => {
  // 1. Slash dates with DMY proof (14/12/2026)
  const dmyCtx = Core.inferDateOrderFromSamples(['07/12/2026', '09/12/2026', '14/12/2026', '31/12/2026', '06/01/2027']);
  assert.equal(dmyCtx.slashOrder, 'DMY');
  assert.equal(Core.normalizeExcelDate('07/12/2026', dmyCtx), '2026-12-07');
  assert.equal(Core.normalizeExcelDate('06/01/2027', dmyCtx), '2027-01-06');

  // 2. Slash dates with MDY proof (12/14/2026)
  const mdyCtx = Core.inferDateOrderFromSamples(['12/07/2026', '12/09/2026', '12/14/2026', '12/31/2026', '01/06/2027']);
  assert.equal(mdyCtx.slashOrder, 'MDY');
  assert.equal(Core.normalizeExcelDate('12/07/2026', mdyCtx), '2026-12-07');
  assert.equal(Core.normalizeExcelDate('12/14/2026', mdyCtx), '2026-12-14');
  assert.equal(Core.normalizeExcelDate('01/06/2027', mdyCtx), '2027-01-06');

  // 3. Ambiguous-only slash dates in DMY vs MDY (no day > 12 -> cohesion selects December cluster)
  const ambigDmy = Core.inferDateOrderFromSamples(['07/12/2026', '08/12/2026', '09/12/2026', '10/12/2026', '11/12/2026']);
  assert.equal(ambigDmy.slashOrder, 'DMY');
  assert.equal(Core.normalizeExcelDate('07/12/2026', ambigDmy), '2026-12-07');

  const ambigMdy = Core.inferDateOrderFromSamples(['12/07/2026', '12/08/2026', '12/09/2026', '12/10/2026', '12/11/2026']);
  assert.equal(ambigMdy.slashOrder, 'MDY');
  assert.equal(Core.normalizeExcelDate('12/07/2026', ambigMdy), '2026-12-07');

  // 4. Year-first YYYY-DD-MM vs YYYY-MM-DD
  const ydmCtx = Core.inferDateOrderFromSamples(['2026-07-12', '2026-14-12', '2026-31-12', '2027-06-01']);
  assert.equal(ydmCtx.dashYearFirstOrder, 'YDM');
  assert.equal(Core.normalizeExcelDate('2026-07-12', ydmCtx), '2026-12-07');
  assert.equal(Core.normalizeExcelDate('2026-14-12', ydmCtx), '2026-12-14');
  assert.equal(Core.normalizeExcelDate('2027-06-01', ydmCtx), '2027-01-06');

  // 5. Excel US-locale swapped serials mixed with intact day>12 serials (exact live-sheet bug)
  const mixedSerialSamples = [
    46215, // 2026-07-12 (swapped Dec 7)
    46246, // 2026-08-12 (swapped Dec 8)
    46277, // 2026-09-12 (swapped Dec 9)
    46370, // 2026-12-14 (intact)
    46371, // 2026-12-15 (intact)
    46387, // 2026-12-31 (intact)
    46539, // 2027-06-01 (swapped Jan 6)
    46692, // 2027-11-01 (swapped Jan 11)
  ];
  const serialCtx = Core.inferDateOrderFromSamples(mixedSerialSamples);
  assert.deepEqual(Core.resolveDateWithContext(46215, '2026-12-07', serialCtx), { iso: '2026-12-07', swapped: true });
  assert.deepEqual(Core.resolveDateWithContext(46215, '', serialCtx), { iso: '2026-12-07', swapped: true });
  assert.deepEqual(Core.resolveDateWithContext(46539, '', serialCtx), { iso: '2027-01-06', swapped: true });
  assert.deepEqual(Core.resolveDateWithContext(46692, '', serialCtx), { iso: '2027-01-11', swapped: true });
  // Intentional close override (2026-12-10 on anchor cluster Dec 2026) must NOT be swapped
  assert.deepEqual(Core.resolveDateWithContext('2026-12-10', '2026-12-07', serialCtx), { iso: '2026-12-10', swapped: false });

  // 5b. Sparse single-anchor cluster (only one day>12 date 2026-12-18; swapped 2027-11-01 -> 2027-01-11 is 24d away vs 318d raw)
  const sparseCtx = Core.inferDateOrderFromSamples([46363, 46368, 46374, 46508, 46692]);
  assert.deepEqual(Core.resolveDateWithContext(46692, '', sparseCtx), { iso: '2027-01-11', swapped: true });

  // 6. Negative & non-regression: real multi-month project must NOT swap March 10; invalid calendar dates return ''
  const multiMonthCtx = Core.inferDateOrderFromSamples(['2026-12-14', '2027-01-20', '2027-02-18', '2027-03-10', '2027-03-25']);
  assert.deepEqual(Core.resolveDateWithContext('2027-03-10', '', multiMonthCtx), { iso: '2027-03-10', swapped: false });
  for (const invalid of ['2026-02-30', '2026-13-01', '32/12/2026', '2026-00-10']) {
    assert.equal(Core.normalizeExcelDate(invalid), '', `invalid date must return empty: ${invalid}`);
  }
});

test('GC-8 3-level WBS hierarchy: renders sub-tasks under parent tasks, supports collapsing summary tasks, and rolls up descendants', () => {
  const data = Core.createEmptyData();
  data.config.Default_Start_Date = '2026-12-07';
  data.items = [
    {
      wbs: '2', parent: '', type: 'phase', period: 'Nhóm 2', name: 'Nền tảng lõi',
      start: 1, end: 1, startDateOverride: '', endDateOverride: '', autoRollup: true,
      priority: 'Đợt', deps: [], blocks: ['Giá'], pic: 'Tiểu ban Số hóa', support: '', deliverable: '', notes: '',
    },
    {
      wbs: '2.3', parent: '2', type: 'task', period: 'Nhóm 2', name: 'Tích hợp hệ sinh thái CNTT',
      start: 8, end: 10, startDateOverride: '', endDateOverride: '', autoRollup: true,
      priority: 'Cao', deps: [], blocks: ['Giá'], pic: 'Tiểu ban Số hóa', support: '', deliverable: '', notes: '',
    },
    {
      wbs: '2.3.1', parent: '2.3', type: 'task', period: 'Nhóm 2', name: 'Tích hợp ECM',
      start: 8, end: 15, startDateOverride: '', endDateOverride: '', autoRollup: false,
      priority: 'Cao', deps: [], blocks: ['Mua sắm'], pic: 'Đội ECM', support: '', deliverable: '', notes: '',
    },
    {
      wbs: '2.3.2', parent: '2.3', type: 'task', period: 'Nhóm 2', name: 'Tích hợp Data Platform & SAP',
      start: 8, end: 26, startDateOverride: '', endDateOverride: '', autoRollup: false,
      priority: 'Đường găng', deps: ['2.3.1'], blocks: ['Giá'], pic: 'Đội Dữ liệu', support: '', deliverable: '', notes: '',
    },
    {
      wbs: '2.5', parent: '2', type: 'task', period: 'Nhóm 2', name: 'Cấu hình BPM',
      start: 9, end: 20, startDateOverride: '', endDateOverride: '', autoRollup: false,
      priority: 'Cao', deps: [], blocks: ['Giá'], pic: 'Tiểu ban Số hóa', support: '', deliverable: '', notes: '',
    },
  ];

  const res = Core.recomputeScheduleAndValidate(data);
  assert.equal(res.warnings.length, 0);
  const byWbs = Object.fromEntries(data.items.map((x) => [x.wbs, x]));
  // Summary task 2.3 and phase 2 must roll up to include sub-task 2.3.2 (end=26)
  assert.deepEqual([byWbs['2.3'].effStart, byWbs['2.3'].effEnd], [8, 26]);
  assert.deepEqual([byWbs['2'].effStart, byWbs['2'].effEnd], [8, 26]);
  assert.equal(byWbs['2.3'].hasChildren, true);
  assert.equal(byWbs['2.3.1'].depth, 2);
  assert.equal(byWbs['2.3.1'].hasChildren, false);

  // All 3 levels visible when expanded
  const allVis = Core.getVisibleRows(data.items, {
    search: '', period: 'all', picFilter: 'all', priority: 'all', activeBlock: '', collapsed: new Set(),
  });
  assert.deepEqual(allVis.map((x) => x.wbs), ['2', '2.3', '2.3.1', '2.3.2', '2.5']);

  // Collapsing summary task 2.3 hides 2.3.1 & 2.3.2 while keeping 2.3 and 2.5
  const colSub = Core.getVisibleRows(data.items, {
    search: '', period: 'all', picFilter: 'all', priority: 'all', activeBlock: '', collapsed: new Set(['2.3']),
  });
  assert.deepEqual(colSub.map((x) => x.wbs), ['2', '2.3', '2.5']);

  // Filtering for sub-task 2.3.1 retains ancestor chain 2 -> 2.3 -> 2.3.1
  const filtered = Core.getVisibleRows(data.items, {
    search: 'ECM', period: 'all', picFilter: 'all', priority: 'all', activeBlock: '', collapsed: new Set(),
  });
  assert.deepEqual(filtered.map((x) => x.wbs), ['2', '2.3', '2.3.1']);
});

test('GC-9 3-level progress rollup, CauPhan enforcement & filtering, and progress/CauPhan columns', () => {
  // 1. Canonical v4 tasks must never use 'Chung'
  const def = Core.createDefaultData();
  for (const it of def.items.filter((x) => x.type === 'task')) {
    assert.ok(['Quy trình', 'Dữ liệu', 'Số hóa'].includes(it.cauPhan), `Default task ${it.wbs} must belong to one of 3 CauPhan, got "${it.cauPhan}"`);
  }

  // 2. Columns in COMPACT_COLS and FULL_COLS must expose cauPhan and progress
  assert.ok(Core.COMPACT_COLS.some((c) => c.key === 'cauPhan'), 'COMPACT_COLS must include cauPhan');
  assert.ok(Core.COMPACT_COLS.some((c) => c.key === 'progress'), 'COMPACT_COLS must include progress');
  assert.ok(Core.FULL_COLS.some((c) => c.key === 'cauPhan'), 'FULL_COLS must include cauPhan');
  assert.ok(Core.FULL_COLS.some((c) => c.key === 'progress'), 'FULL_COLS must include progress');

  // 3. inferTaskCauPhan maps blank/'Chung' tasks accurately and never returns 'Chung' for tasks
  assert.equal(Core.inferTaskCauPhan({ type: 'task', name: 'Lọc, nạp dữ liệu 4 thư viện', compartment: 'Dữ liệu', cauPhan: '' }), 'Dữ liệu');
  assert.equal(Core.inferTaskCauPhan({ type: 'task', name: 'Thiết kế chi tiết Quy hoạch', compartment: 'Quy trình & Dữ liệu', pic: 'Tiểu Ban G1, G2', cauPhan: 'Chung' }), 'Quy trình');
  assert.equal(Core.inferTaskCauPhan({ type: 'task', name: 'Thiết lập ANBM', compartment: 'Công nghệ & Kiểm thử', pic: 'Tiểu ban Số hóa', cauPhan: '' }), 'Số hóa');

  // 4. Bottom-up progress rollup + missing CauPhan warning + filtering by cauPhanFilter & statusFilter
  const data = Core.createEmptyData();
  data.config.Default_Start_Date = '2026-12-07';
  data.items = [
    { wbs: '2', parent: '', type: 'phase', period: 'Nhóm 2', name: 'Nền tảng lõi', start: 1, end: 10, autoRollup: true, priority: 'Đợt', cauPhan: 'Chung', trangThai: 'Chưa bắt đầu', pct: 0 },
    { wbs: '2.3', parent: '2', type: 'task', period: 'Nhóm 2', name: 'Tích hợp hệ sinh thái', start: 1, end: 10, autoRollup: true, priority: 'Đợt', cauPhan: 'Số hóa', trangThai: 'Chưa bắt đầu', pct: 0 },
    { wbs: '2.3.1', parent: '2.3', type: 'task', period: 'Nhóm 2', name: 'Tích hợp ECM', start: 1, end: 5, autoRollup: false, priority: 'Cao', cauPhan: 'Số hóa', trangThai: 'Đang làm', pct: 40 },
    { wbs: '2.3.2', parent: '2.3', type: 'task', period: 'Nhóm 2', name: 'Tích hợp Data Platform', start: 1, end: 10, autoRollup: false, priority: 'Đường găng', cauPhan: 'Dữ liệu', trangThai: 'Hoàn thành', pct: 100 },
    { wbs: '2.5', parent: '2', type: 'task', period: 'Nhóm 2', name: 'Thiếu cấu phần', start: 2, end: 8, autoRollup: false, priority: 'Cao', cauPhan: '', trangThai: 'Chưa bắt đầu', pct: 0 },
  ];

  const res = Core.recomputeScheduleAndValidate(data);
  const byWbs = Object.fromEntries(data.items.map((x) => [x.wbs, x]));
  assert.equal(byWbs['2.3'].effPct, 70);
  assert.equal(byWbs['2.3'].effTrangThai, 'Đang làm');
  assert.equal(byWbs['2'].effPct, 47); // avg(40, 100, 0) = 46.67 -> 47
  assert.equal(byWbs['2'].effTrangThai, 'Đang làm');
  assert.ok(res.warnings.some((w) => w.wbs === '2.5' && w.type === 'cauphan'), 'Missing CauPhan on leaf task must emit cauphan warning');

  const dataOnly = Core.getVisibleRows(data.items, {
    search: '', period: 'all', picFilter: 'all', priority: 'all', cauPhanFilter: 'Dữ liệu', statusFilter: 'all', activeBlock: '', collapsed: new Set(),
  });
  assert.deepEqual(dataOnly.map((x) => x.wbs), ['2', '2.3', '2.3.2']);

  const doingOnly = Core.getVisibleRows(data.items, {
    search: '', period: 'all', picFilter: 'all', priority: 'all', cauPhanFilter: 'all', statusFilter: 'Đang làm', activeBlock: '', collapsed: new Set(),
  });
  assert.deepEqual(doingOnly.map((x) => x.wbs), ['2', '2.3', '2.3.1']);
});



test('GC-PAIR pairStatusPct: Hoàn thành ⇔ 100%, Chờ nghiệm thu cũ đọc là Hoàn thành', () => {
  assert.deepEqual(Core.pairStatusPct('Hoàn thành', 40), { trangThai: 'Hoàn thành', pct: 100 });
  assert.deepEqual(Core.pairStatusPct('Đang làm', 100), { trangThai: 'Hoàn thành', pct: 100 });
  assert.deepEqual(Core.pairStatusPct('Chờ nghiệm thu', 100), { trangThai: 'Hoàn thành', pct: 100 });
  assert.deepEqual(Core.pairStatusPct('Đang làm', 55), { trangThai: 'Đang làm', pct: 55 });
  assert.deepEqual(Core.pairStatusPct('', ''), { trangThai: 'Chưa bắt đầu', pct: 0 });
  assert.equal(Core.TRANG_THAI_LIST.indexOf('Chờ nghiệm thu'), -1);
});
