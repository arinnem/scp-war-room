// Tests for zero-dependency Gantt Excel (.xlsx), Google Sheets Public CSVs, & CSV reader/writer (TDD RED -> GREEN).
// Covers: GX-1 5-sheet export & live formulas (incl. Summary_Dashboard); GX-2 lossless multi-case round-trip;
// GX-3 Group_Tone='deep' / Chair_Note / legacy priority compatibility; GX-4 CSV round-trip;
// GX-5 negative error cases; GX-6 unified War Room extended columns round-trip; GX-7 Google Sheets Public CSV import.
const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../gantt/gantt-core.js');
const Xlsx = require('../gantt/gantt-xlsx.js');

test('GX-1 exportWorkbookBuffer: creates valid 5-sheet OOXML .xlsx with live formulas and Summary_Dashboard', async () => {
  const data = Core.createDefaultData();
  Core.recomputeScheduleAndValidate(data);

  const buf = await Xlsx.exportWorkbookBuffer(data, Core);
  const bytes = new Uint8Array(buf);
  assert.deepEqual(Array.from(bytes.slice(0, 4)), [0x50, 0x4b, 0x03, 0x04]);

  const book = await Xlsx.readXlsxBuffer(buf);
  assert.deepEqual(book.sheetNames, [
    'Gantt_Database',
    'Weekly_Meetings',
    'Prioritized_Blocks_Ref',
    'Config_Metadata',
    'Summary_Dashboard',
  ]);

  // First 23 headers match v4 Excel template exactly, followed by War Room operational columns
  const gSheet = book.sheets['Gantt_Database'];
  const hdr = gSheet.rows[0].map((c) => (c ? c.v : null));
  assert.equal(hdr[0], 'Period');
  assert.equal(hdr[1], 'WBS');
  assert.equal(hdr[11], 'Start_Day');
  assert.equal(hdr[14], 'Start_Date');
  assert.equal(hdr[22], 'Validation_Warning');
  assert.equal(hdr[23], 'CauPhan');
  assert.equal(hdr[24], 'MaTB');
  assert.equal(hdr[25], 'TrangThai');

  // Formulas
  assert.equal(gSheet.cells['L2'].f, 'MIN(L3:L5)');
  assert.equal(gSheet.cells['M2'].f, 'MAX(M3:M5)');
  assert.match(gSheet.cells['O3'].f, /WORKDAY\.INTL\(Config_Metadata!\$B\$4-1,L3/);
  assert.doesNotMatch(gSheet.cells['O3'].f, /DATEVALUE/);
  assert.equal(gSheet.cells['O3'].v, 46363);
  assert.match(gSheet.cells['N3'].f, /NETWORKDAYS\.INTL\(O3,P3/);

  const cfgSheet = book.sheets['Config_Metadata'];
  assert.equal(cfgSheet.cells['B4'].v, 46363);
  assert.equal(cfgSheet.cells['E2'].v, 46388);

  const sumSheet = book.sheets['Summary_Dashboard'];
  assert.match(String(sumSheet.cells['B4'].f), /COUNTIF\(Gantt_Database!D2:D\d+,"phase"\)/);
  assert.equal(sumSheet.cells['B4'].v, 4);
  assert.equal(sumSheet.cells['A13'].f, 'Gantt_Database!B2');
});

test('GX-2 & GX-6 round-trip: default v4 plan AND custom plan with extended War Room columns survive export -> import losslessly', async () => {
  const custom = Core.createDefaultData();
  custom.config.Project_Title = 'Kế hoạch Tùy chỉnh — Hợp nhất War Room';
  custom.config.Weekend_Code = 1;
  custom.holidays.push({ date: '2027-02-08', name: 'Nghỉ Tết Nguyên đán' });

  const t11 = custom.items.find((x) => x.wbs === '1.1');
  t11.cauPhan = 'Số hóa';
  t11.maTB = 'TB-SH';
  t11.trangThai = 'Đang làm';
  t11.pct = 75;
  t11.maXN = 'XN-2026-009';

  const p3 = custom.items.find((x) => x.wbs === '3');
  p3.autoRollup = false;
  p3.start = 6;
  p3.end = 18;

  custom.items.splice(13, 0, {
    wbs: '3.5', parent: '3', type: 'task', period: 'Tuần 2–3 · Thiết kế',
    name: 'Kiểm thử tải biểu mẫu ĐTXD & ký số', compartment: 'Công nghệ', layers: 'Nội bộ · DVDC',
    start: 10, end: 12, startDateOverride: '2026-12-22', endDateOverride: '', autoRollup: false,
    mode: 'Song song', priority: 'Cao', styleType: 'Chính thức', showGateLine: false,
    deps: ['3.3'], blocks: ['Giá', 'Mua sắm'], milestone: '',
    pic: 'Tiểu Ban G4', support: 'Tiểu ban Số hóa', deliverable: 'Báo cáo kiểm thử',
    notes: 'Ghi chú tiếng Việt & <ký tự>',
    cauPhan: 'Quy trình', maTB: 'TB-QT', trangThai: 'Chưa bắt đầu', pct: 0, maXN: '',
  });

  custom.meetings[0].maHop = 'H-20261207-01';
  custom.meetings[0].ngay = '2026-12-07';
  custom.meetings[0].gioBatDau = '19:00';
  custom.meetings[0].maTB = 'TB-SH';
  custom.meetings[0].loai = 'Họp';
  custom.meetings[0].diaDiem = 'Phòng họp 1201';

  Core.recomputeScheduleAndValidate(custom);
  const buf = await Xlsx.exportWorkbookBuffer(custom, Core);
  const imp = await Xlsx.importWorkbookBuffer(buf, Core);

  assert.equal(imp.config.Weekend_Code, 1);
  assert.deepEqual(imp.holidays.map((h) => h.date), ['2027-01-01', '2027-02-08']);
  const imp11 = imp.items.find((x) => x.wbs === '1.1');
  assert.equal(imp11.cauPhan, 'Số hóa');
  assert.equal(imp11.maTB, 'TB-SH');
  assert.equal(imp11.trangThai, 'Đang làm');
  assert.equal(imp11.pct, 75);
  assert.equal(imp11.maXN, 'XN-2026-009');

  const imp35 = imp.items.find((x) => x.wbs === '3.5');
  assert.equal(imp35.startDateOverride, '2026-12-22');
  assert.equal(imp35.cauPhan, 'Quy trình');
  assert.equal(imp35.maTB, 'TB-QT');

  const impM0 = imp.meetings[0];
  assert.equal(impM0.maHop, 'H-20261207-01');
  assert.equal(impM0.ngay, '2026-12-07');
  assert.equal(impM0.gioBatDau, '19:00');
  assert.equal(impM0.diaDiem, 'Phòng họp 1201');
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
  assert.equal(imp.items[0].showGateLine, true);
  assert.equal(imp.meetings[0].pic, 'Ban QLDA');
  assert.equal(imp.meetings[0].accent, 'amber');
  assert.equal(imp.blocksRef[1].Tone, 'amber');
});

test('GX-4 CSV export & import round-trip preserves Vietnamese diacritics, quotes, and commas', () => {
  const data = Core.createDefaultData();
  data.items[1].name = 'Báo cáo "hiện trạng", demo & đồng bộ';
  Core.recomputeScheduleAndValidate(data);

  const csv = Xlsx.exportCsvText(data, Core);
  assert.equal(csv.charCodeAt(0), 0xfeff);
  const imp = Xlsx.importCsvText(csv, Core);
  assert.equal(imp.items.length, data.items.length);
  assert.equal(imp.items[1].name, 'Báo cáo "hiện trạng", demo & đồng bộ');
});

test('GX-5 negative cases: corrupt bytes, legacy .xls, and empty sheet fail loudly', async () => {
  await assert.rejects(
    () => Xlsx.importWorkbookBuffer(new Uint8Array([1, 2, 3, 4, 5]).buffer, Core),
    /\.xlsx|không đọc được|hợp lệ/i,
  );
  const xlsHeader = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
  await assert.rejects(
    () => Xlsx.importWorkbookBuffer(xlsHeader.buffer, Core),
    /\.xls|\.xlsx/i,
  );
  const emptyBook = await Xlsx.buildSimpleXlsxForTest({ Gantt_Database: [['Period', 'WBS', 'Task_Name']] });
  await assert.rejects(
    () => Xlsx.importWorkbookBuffer(emptyBook, Core),
    /Gantt_Database|không có dữ liệu/i,
  );
});

test('GX-7 importPublicSheetCsvs: parses Google Sheet Public gviz CSV tabs into full Gantt dataset', () => {
  const csvs = {
    tongQuanCsv: 'Khóa,Giá trị\ncapNhatLuc,10:00 thứ Hai 07/12/2026\nduAn,Sun Construction Platform (SCP)\n',
    configCsv: [
      'Key,Value,Description,Holiday_Date,Holiday_Name,Notes',
      'Project_Title,Kế hoạch SCP Live,Tiêu đề,2027-01-01,Tết Dương lịch 2027,Nghỉ lễ',
      'Default_Start_Date,2026-12-07,Ngày bắt đầu,,,',
      'Weekend_Code,1,5 ngày/tuần,,,',
    ].join('\n'),
    blocksCsv: 'Rank,Block,Group_Tone,Owner,Wave,Steps,Layers\n01,Quy hoạch,gold,BĐN,WBS 3.1,0.1,Nội bộ\n02,Giá,deep,VPTĐ,WBS 3.2,2.3,DVDC\n',
    meetingsCsv: 'Time_Label,WBS_Link,Session_Title,PIC,Support_Units,Deliverable_Goal,Accent,MaHop,Ngay,Gio_BatDau,MaTB,TieuBan,Loai,DiaDiem\nTối T2 · 07/12,1.1,Họp demo live,Tiểu ban Số hóa,Ban Thư ký,Chốt demo,gold,H-20261207-01,2026-12-07,19:00,TB-SH,Tiểu ban Số hóa,Họp,Teams\n',
    ganttCsv: [
      'Period,WBS,Parent,Row_Type,Task_Name,PIC,Support_Units,Deliverable,Focus_Blocks,Compartment,Layers_Scope,Start_Day,End_Day,Duration_Days,Start_Date,End_Date,Mode,Priority,Deps,Milestone_Label,Show_Gate_Line,Alignment_Notes,Validation_Warning,Auto_Rollup,Start_Date_Override,End_Date_Override,CauPhan,MaTB,TieuBan,TrangThai,Pct_HoanThanh,QuaHan,MaXN',
      'Tuần 1,1,,phase,Nhóm Live 1,Tiểu ban Số hóa,,Biên bản,"Quy hoạch, Giá",Chung,Nội bộ,1,3,3,2026-12-07,2026-12-09,Nền tảng,Đợt,,Mốc 1,Có,,✓ Đồng bộ,Có,,,Chung,TB-SH,Tiểu ban Số hóa,Đang làm,50,Không,',
      'Tuần 1,1.1,1,task,Việc Live 1.1,Tiểu Ban G4,Ban Thư ký,Đầu ra 1.1,Giá,Số hóa,Nội bộ,1,3,3,2026-12-07,2026-12-09,Họp,Đường găng,,,Không,,✓ Hợp lệ,Không,,,Số hóa,TB-SH,Tiểu ban Số hóa,Đang làm,50,Không,XN-2026-001',
    ].join('\n'),
  };

  const imp = Xlsx.importPublicSheetCsvs(csvs, Core);
  assert.equal(imp.updatedAt, '10:00 thứ Hai 07/12/2026');
  assert.equal(imp.config.Project_Title, 'Kế hoạch SCP Live');
  assert.equal(imp.config.Weekend_Code, 1);
  assert.deepEqual(imp.holidays.map((h) => h.date), ['2027-01-01']);
  assert.equal(imp.blocksRef.length, 2);
  assert.equal(imp.blocksRef[1].Tone, 'amber');
  assert.equal(imp.meetings.length, 1);
  assert.equal(imp.meetings[0].maHop, 'H-20261207-01');
  assert.equal(imp.items.length, 2);
  assert.equal(imp.items[0].autoRollup, true);
  assert.equal(imp.items[0].showGateLine, true);
  assert.equal(imp.items[1].cauPhan, 'Số hóa');
  assert.equal(imp.items[1].pct, 50);
  assert.equal(imp.items[1].maXN, 'XN-2026-001');

  // Negative case: empty P_Gantt_Database CSV must throw
  assert.throws(() => Xlsx.importPublicSheetCsvs({ ganttCsv: 'Period,WBS\n' }, Core), /P_Gantt_Database|không có dữ liệu/i);
});
