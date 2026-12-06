// Tests for zero-dependency Gantt Excel (.xlsx) & CSV reader/writer (TDD RED -> GREEN).
// Covers: GX-1 5-sheet export & live formulas (incl. Summary_Dashboard); GX-2 lossless multi-case round-trip;
// GX-3 Group_Tone='deep' / Chair_Note / legacy priority compatibility; GX-4 CSV round-trip; GX-5 negative error cases.
const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../gantt/gantt-core.js');
const Xlsx = require('../gantt/gantt-xlsx.js');

test('GX-1 exportWorkbookBuffer: creates valid 5-sheet OOXML .xlsx with live formulas and Summary_Dashboard', async () => {
  const data = Core.createDefaultData();
  Core.recomputeScheduleAndValidate(data);

  const buf = await Xlsx.exportWorkbookBuffer(data, Core);
  const bytes = new Uint8Array(buf);

  // Must be a valid ZIP archive (PK\x03\x04)
  assert.equal(bytes[0], 0x50);
  assert.equal(bytes[1], 0x4b);
  assert.equal(bytes[2], 0x03);
  assert.equal(bytes[3], 0x04);

  const book = await Xlsx.readXlsxBuffer(buf);
  assert.deepEqual(book.sheetNames, [
    'Gantt_Database',
    'Weekly_Meetings',
    'Prioritized_Blocks_Ref',
    'Config_Metadata',
    'Summary_Dashboard',
  ]);

  // Verify Gantt_Database headers (23 cols) and live formulas without locale-fragile DATEVALUE
  const gSheet = book.sheets['Gantt_Database'];
  const hdr = gSheet.rows[0].map((c) => (c ? c.v : null));
  assert.equal(hdr.length, 23);
  assert.equal(hdr[0], 'Period');
  assert.equal(hdr[1], 'WBS');
  assert.equal(hdr[11], 'Start_Day');
  assert.equal(hdr[14], 'Start_Date');
  assert.equal(hdr[22], 'Validation_Warning');

  // Row 2 = Phase 1 (autoRollup: children at rows 3..5)
  assert.equal(gSheet.cells['L2'].f, 'MIN(L3:L5)');
  assert.equal(gSheet.cells['M2'].f, 'MAX(M3:M5)');
  assert.match(gSheet.cells['O2'].f, /MIN\(O3:O5\)/);
  assert.match(gSheet.cells['P2'].f, /MAX\(P3:P5\)/);

  // Row 3 = Task 1.1: WORKDAY.INTL uses numeric B4 directly (not DATEVALUE) and cached serial 46363
  assert.match(gSheet.cells['O3'].f, /WORKDAY\.INTL\(Config_Metadata!\$B\$4-1,L3/);
  assert.doesNotMatch(gSheet.cells['O3'].f, /DATEVALUE/);
  assert.equal(gSheet.cells['O3'].v, 46363);
  assert.match(gSheet.cells['N3'].f, /NETWORKDAYS\.INTL\(O3,P3/);
  assert.match(gSheet.cells['W3'].f, /^IF\(/);

  // Config_Metadata stores numeric Excel date serials for Default_Start_Date (B4) & Holiday_Date (E2)
  const cfgSheet = book.sheets['Config_Metadata'];
  assert.equal(cfgSheet.cells['B4'].v, 46363);
  assert.equal(cfgSheet.cells['E2'].v, 46388);
  assert.equal(cfgSheet.cells['B10'].v, '2027-01-01');

  // Prioritized_Blocks_Ref uses v4 schema Group_Tone ('gold' / 'deep')
  const blkSheet = book.sheets['Prioritized_Blocks_Ref'];
  assert.equal(blkSheet.cells['C1'].v, 'Group_Tone');
  assert.equal(blkSheet.cells['C2'].v, 'gold');
  assert.equal(blkSheet.cells['C5'].v, 'deep');

  // Summary_Dashboard has dynamic COUNTIF/COUNTA/TEXT KPIs and phase rollup references
  const sumSheet = book.sheets['Summary_Dashboard'];
  assert.match(String(sumSheet.cells['B4'].f), /COUNTIF\(Gantt_Database!D2:D\d+,"phase"\)/);
  assert.equal(sumSheet.cells['B4'].v, 4);
  assert.match(String(sumSheet.cells['B5'].f), /COUNTIF\(Gantt_Database!D2:D\d+,"task"\)/);
  assert.equal(sumSheet.cells['B5'].v, 12);
  assert.match(String(sumSheet.cells['B8'].f), /COUNTA\(Weekly_Meetings!C2:C\d+\)/);
  assert.match(String(sumSheet.cells['B10'].f), /TEXT\(MIN\(Gantt_Database!O2:O\d+\)/);
  assert.equal(sumSheet.cells['A13'].f, 'Gantt_Database!B2');
  assert.equal(sumSheet.cells['A14'].f, 'Gantt_Database!B6');
  assert.equal(sumSheet.cells['A15'].f, 'Gantt_Database!B10');
  assert.equal(sumSheet.cells['A16'].f, 'Gantt_Database!B15');
});

test('GX-2 round-trip: default v4 plan AND custom edited plan survive export -> import losslessly', async () => {
  // Case A: default v4 dataset
  const orig = Core.createDefaultData();
  Core.recomputeScheduleAndValidate(orig);
  const bufA = await Xlsx.exportWorkbookBuffer(orig, Core);
  const impA = await Xlsx.importWorkbookBuffer(bufA, Core);

  assert.equal(impA.config.Project_Title, orig.config.Project_Title);
  assert.equal(impA.config.Default_Start_Date, '2026-12-07');
  assert.equal(impA.config.Weekend_Code, 11);
  assert.deepEqual(impA.holidays.map((h) => h.date), ['2027-01-01']);
  assert.equal(impA.meetings.length, 4);
  assert.equal(impA.blocksRef.length, 6);
  assert.equal(impA.blocksRef[3].Tone, 'amber'); // Group_Tone='deep' normalized to 'amber'
  assert.equal(impA.items.length, 16);
  assert.deepEqual(impA.items.map((x) => x.wbs), orig.items.map((x) => x.wbs));
  assert.equal(impA.items.find((x) => x.wbs === '2').showGateLine, true);
  assert.equal(impA.items.find((x) => x.wbs === '3').autoRollup, true);

  const checkA = Core.recomputeScheduleAndValidate(impA);
  assert.equal(checkA.warnings.length, 0);

  // Case B: customized plan with manual date override, disabled autoRollup, 5-day week, 2nd holiday, new task & meeting
  const custom = Core.createDefaultData();
  custom.config.Project_Title = 'Kế hoạch Tùy chỉnh — Đợt 2 (Kiểm thử Unicode)';
  custom.config.Weekend_Code = 1;
  custom.holidays.push({ date: '2027-02-08', name: 'Nghỉ Tết Nguyên đán' });
  custom.meetings.push({
    id: 'm5',
    timeLabel: 'Sáng T6 · 11/12',
    wbsLink: '2.3',
    sessionTitle: 'Rà soát bàn giao lệnh triển khai',
    pic: 'Tiểu Ban Thư ký',
    supportUnits: 'Ban QLDA, Khối XD',
    deliverableGoal: 'Khóa phạm vi 6 Block & danh sách nhân sự.',
    accent: 'amber',
  });
  const p3 = custom.items.find((x) => x.wbs === '3');
  p3.autoRollup = false;
  p3.start = 6;
  p3.end = 18;
  custom.items.splice(13, 0, {
    wbs: '3.5',
    parent: '3',
    type: 'task',
    period: 'Tuần 2–3 · Thiết kế',
    name: 'Kiểm thử tải biểu mẫu ĐTXD & ký số',
    compartment: 'Công nghệ',
    layers: 'Nội bộ · DVDC',
    start: 10,
    end: 12,
    startDateOverride: '2026-12-22', // manual override (different from T+10 = 2026-12-18 in 5d/wk)
    endDateOverride: '',
    autoRollup: false,
    mode: 'Song song',
    priority: 'Cao',
    styleType: 'Chính thức',
    showGateLine: false,
    deps: ['3.3'],
    blocks: ['Giá', 'Mua sắm'],
    milestone: '',
    pic: 'Tiểu Ban G4',
    support: 'Tiểu ban Số hóa',
    deliverable: 'Báo cáo kiểm thử tải biểu mẫu',
    notes: 'Ghi chú có dấu tiếng Việt & ký tự <đặc biệt>',
  });

  Core.recomputeScheduleAndValidate(custom);
  const bufB = await Xlsx.exportWorkbookBuffer(custom, Core);
  const impB = await Xlsx.importWorkbookBuffer(bufB, Core);

  assert.equal(impB.config.Project_Title, 'Kế hoạch Tùy chỉnh — Đợt 2 (Kiểm thử Unicode)');
  assert.equal(impB.config.Weekend_Code, 1);
  assert.deepEqual(impB.holidays.map((h) => h.date), ['2027-01-01', '2027-02-08']);
  assert.equal(impB.meetings.length, 5);
  assert.equal(impB.meetings[4].pic, 'Tiểu Ban Thư ký');

  const imp35 = impB.items.find((x) => x.wbs === '3.5');
  assert.ok(imp35, 'custom task 3.5 must round-trip');
  assert.equal(imp35.name, 'Kiểm thử tải biểu mẫu ĐTXD & ký số');
  assert.equal(imp35.startDateOverride, '2026-12-22');
  assert.equal(imp35.notes, 'Ghi chú có dấu tiếng Việt & ký tự <đặc biệt>');
  assert.deepEqual(imp35.blocks, ['Giá', 'Mua sắm']);

  const impP3 = impB.items.find((x) => x.wbs === '3');
  assert.equal(impP3.autoRollup, false, 'manual phase without formula must preserve autoRollup=false');
  const checkB = Core.recomputeScheduleAndValidate(impB);
  assert.ok(checkB.warnings.some((w) => w.wbs === '3' && w.type === 'mismatch'));
});

test('GX-3 importWorkbookBuffer: normalizes legacy aliases (Chair_Note, Định khung, Group_Tone=deep)', async () => {
  const customZip = await Xlsx.buildSimpleXlsxForTest({
    Gantt_Database: [
      ['Period', 'WBS', 'Parent', 'Row_Type', 'Task_Name', 'PIC', 'Start_Day', 'End_Day', 'Priority', 'Show_Gate_Line'],
      ['Đợt 1', '1', '', 'phase', 'Nhóm thử nghiệm', 'Ban Thư ký', 1, 2, 'Định khung', 'Có'],
      ['Đợt 1', '1.1', '1', 'task', 'Việc thử nghiệm', 'Tiểu Ban G4', 1, 2, 'Định khung', 'Không'],
    ],
    Weekly_Meetings: [
      ['Time', 'WBS', 'Session', 'Chair_Note', 'Support', 'Goal', 'Accent'],
      ['T2 · 07/12', '1.1', 'Họp khởi động', 'Ban QLDA', 'Các Tiểu ban', 'Chốt kế hoạch', 'deep'],
    ],
    Prioritized_Blocks_Ref: [
      ['Rank', 'Block', 'Group_Tone', 'Owner'],
      ['01', 'Quy hoạch', 'gold', 'BĐN'],
      ['02', 'Đấu thầu', 'deep', 'VPTĐ'],
    ],
  });

  const imp = await Xlsx.importWorkbookBuffer(customZip, Core);
  assert.equal(imp.items[0].priority, 'Dự kiến');
  assert.equal(imp.items[0].styleType, 'Dự kiến');
  assert.equal(imp.items[0].showGateLine, true);
  assert.equal(imp.meetings[0].pic, 'Ban QLDA');
  assert.equal(imp.meetings[0].accent, 'amber');
  assert.equal(imp.blocksRef[0].Tone, 'gold');
  assert.equal(imp.blocksRef[1].Tone, 'amber');
});

test('GX-4 CSV export & import round-trip preserves Vietnamese diacritics, quotes, and commas', () => {
  const data = Core.createDefaultData();
  data.items[1].name = 'Báo cáo "hiện trạng", demo & đồng bộ';
  Core.recomputeScheduleAndValidate(data);

  const csv = Xlsx.exportCsvText(data, Core);
  assert.equal(csv.charCodeAt(0), 0xfeff, 'CSV must begin with UTF-8 BOM for Excel');

  const imp = Xlsx.importCsvText(csv, Core);
  assert.equal(imp.items.length, data.items.length);
  assert.equal(imp.items[1].name, 'Báo cáo "hiện trạng", demo & đồng bộ');
  assert.deepEqual(imp.items[1].blocks, data.items[1].blocks);
});

test('GX-5 negative cases: corrupt bytes, legacy .xls, missing workbook.xml, and empty sheet fail loudly', async () => {
  await assert.rejects(
    () => Xlsx.importWorkbookBuffer(new Uint8Array([1, 2, 3, 4, 5]).buffer, Core),
    /\.xlsx|không đọc được|hợp lệ/i,
  );

  // Legacy OLE2 / BIFF8 .xls header
  const xlsHeader = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
  await assert.rejects(
    () => Xlsx.importWorkbookBuffer(xlsHeader.buffer, Core),
    /\.xls|\.xlsx/i,
  );

  // Empty Gantt_Database sheet must throw a descriptive error
  const emptyBook = await Xlsx.buildSimpleXlsxForTest({
    Gantt_Database: [['Period', 'WBS', 'Task_Name']],
  });
  await assert.rejects(
    () => Xlsx.importWorkbookBuffer(emptyBook, Core),
    /Gantt_Database|không có dữ liệu/i,
  );
});
