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
