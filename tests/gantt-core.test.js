// Tests for SCP War Room Gantt schedule engine & pure helpers (TDD RED -> GREEN).
// Covers: GC-1 default data cloning; GC-2 working days & holidays (5d/6d); GC-3 Excel serial/date normalization;
// GC-4 dual-date override, auto-rollup, mismatch & invalid-dep warnings; GC-5 filtering, connected graph & XSS escaping.
const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../gantt/gantt-core.js');

test('GC-1 createDefaultData: returns canonical v4 SCP plan as isolated deep clones', () => {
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
    [1, '2026-12-07'],  // Mon
    [5, '2026-12-11'],  // Fri
    [6, '2026-12-12'],  // Sat (working day in 6d/wk)
    [7, '2026-12-14'],  // Mon (skips Sun 13/12)
    [15, '2026-12-23'], // Wed
    [22, '2026-12-31'], // Thu
    [23, '2027-01-02'], // Sat (skips holiday Fri 01/01/2027)
    [30, '2027-01-11'], // Mon (matches v4 Summary_Dashboard 07/12/2026 -> 11/01/2027)
  ];
  for (const [dayNum, want] of cases6) {
    const got = Core.toISODate(Core.getWorkingDate(dayNum, cfg6, hols));
    assert.equal(got, want, `6d T+${dayNum}`);
    assert.equal(Core.calendarDateToWorkingDay(want, cfg6, hols), dayNum, `6d inverse ${want}`);
  }

  const cases5 = [
    [1, '2026-12-07'],  // Mon
    [5, '2026-12-11'],  // Fri
    [6, '2026-12-14'],  // Mon (skips Sat 12 + Sun 13)
    [19, '2026-12-31'], // Thu
    [20, '2027-01-04'], // Mon (skips Fri 01/01 holiday + Sat 02 + Sun 03)
  ];
  for (const [dayNum, want] of cases5) {
    const got = Core.toISODate(Core.getWorkingDate(dayNum, cfg5, hols));
    assert.equal(got, want, `5d T+${dayNum}`);
    assert.equal(Core.calendarDateToWorkingDay(want, cfg5, hols), dayNum, `5d inverse ${want}`);
  }

  // Negative / edge cases: date before start or invalid string clamps to T+1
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

  // Negative cases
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

  // Extending a child automatically expands autoRollup phase
  byWbs['3.1'].end = 18;
  const res2 = Core.recomputeScheduleAndValidate(data);
  assert.equal(res2.warnings.length, 0);
  assert.equal(byWbs['3'].effEnd, 18);

  // Dual-date calendar override on a task supersedes relative T+x
  byWbs['1.1'].startDateOverride = '2026-12-14'; // T+7 in 6d/wk
  byWbs['1.1'].endDateOverride = '2026-12-15';   // T+8 in 6d/wk
  Core.recomputeScheduleAndValidate(data);
  assert.deepEqual([byWbs['1.1'].effStart, byWbs['1.1'].effEnd], [7, 8]);
  assert.equal(byWbs['1'].effEnd, 8);

  // Manual phase override mismatch emits a 'mismatch' warning
  byWbs['3'].autoRollup = false;
  byWbs['3'].start = 6;
  byWbs['3'].end = 12;
  // Inverted task dates + broken dependency emit 'date' and 'dep' warnings
  byWbs['2.1'].start = 9;
  byWbs['2.1'].end = 4;
  byWbs['2.1'].deps = ['1.2', '9.9'];

  const res3 = Core.recomputeScheduleAndValidate(data);
  const types = res3.warnings.map((w) => w.type);
  assert.ok(types.includes('mismatch'), 'expected parent-child mismatch warning');
  assert.ok(types.includes('date'), 'expected inverted date warning');
  assert.ok(types.includes('dep'), 'expected missing dependency warning');
  assert.equal(byWbs['2.1'].effEnd, 9, 'inverted end date must clamp to start');
  assert.deepEqual(byWbs['2.1'].validDeps, ['1.2'], 'missing dep 9.9 must be excluded');
  assert.ok(res3.rowWarningsMap.get('3').length > 0);
  assert.ok(res3.rowWarningsMap.get('2.1').length >= 2);
});

test('GC-5 filtering, connected graph, period ranges, and XSS escaping', () => {
  const data = Core.createDefaultData();
  Core.recomputeScheduleAndValidate(data);

  // Filter by Focus Block 'Đấu thầu' should exclude tasks that don't include 'Đấu thầu' (like 1.3, 3.1, 3.3, 4.1)
  const bidRows = Core.getVisibleRows(data.items, {
    search: '', period: 'all', picFilter: 'all', priority: 'all', activeBlock: 'Đấu thầu', collapsed: new Set(),
  });
  const bidWbs = bidRows.filter((r) => r.type === 'task').map((r) => r.wbs);
  assert.ok(bidWbs.includes('3.2'));
  assert.ok(!bidWbs.includes('3.1'));
  assert.ok(!bidWbs.includes('1.3'));

  // Filter by PIC / Support unit matches tokenized entries
  const picRows = Core.getVisibleRows(data.items, {
    search: '', period: 'all', picFilter: 'Ban Pháp chế', priority: 'all', activeBlock: '', collapsed: new Set(),
  });
  const picWbs = picRows.filter((r) => r.type === 'task').map((r) => r.wbs);
  assert.ok(picWbs.includes('2.3'));
  assert.ok(picWbs.includes('3.2'));
  assert.ok(!picWbs.includes('1.1'));

  // Collapse hides children of collapsed phase only
  const colRows = Core.getVisibleRows(data.items, {
    search: '', period: 'all', picFilter: 'all', priority: 'all', activeBlock: '', collapsed: new Set(['1']),
  });
  assert.ok(colRows.some((r) => r.wbs === '1'));
  assert.ok(!colRows.some((r) => r.wbs === '1.1'));
  assert.ok(colRows.some((r) => r.wbs === '2.1'));

  // Negative case: unmatched Vietnamese search yields empty list
  const emptyRows = Core.getVisibleRows(data.items, {
    search: 'không-tồn-tại-xyz', period: 'all', picFilter: 'all', priority: 'all', activeBlock: '', collapsed: new Set(),
  });
  assert.deepEqual(emptyRows, []);

  // Connected set finds both upstream and downstream links
  const conn = Core.getConnectedSet(data.items, '2.3');
  assert.ok(conn.has('2.2'));
  assert.ok(conn.has('3.1'));
  assert.ok(conn.has('3.3'));
  assert.ok(conn.has('4.1'));

  // Period range scopes accurately
  assert.deepEqual(Core.getPeriodRange(data.items, 'Tuần 1 · MVPs'), { startDay: 1, endDay: 5 });
  assert.deepEqual(Core.getPeriodRange(data.items, 'all'), { startDay: 1, endDay: 30 });

  // XSS escaping neutralizes HTML metacharacters
  assert.equal(Core.esc('<img src="x" onerror=alert(1)> & \'ok\''), '&lt;img src=&quot;x&quot; onerror=alert(1)&gt; &amp; &#39;ok&#39;');
});
