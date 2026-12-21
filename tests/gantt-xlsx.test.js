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

  // Negative case: empty P_Gantt_Database CSV must throw by default
  assert.throws(() => Xlsx.importPublicSheetCsvs({ ganttCsv: 'Period,WBS\n' }, Core), /P_Gantt_Database|không có dữ liệu/i);
});

test('GX-8 resilient Excel import: handles OOXML t="d", dd/mm/yyyy, mm/dd/yyyy, US-swapped serials, and writes yyyy-mm-dd Summary_Dashboard', async () => {
  // 1. Reproduce live-sheet US-swapped serial bug (2026-07-12..2027-11-01 alongside intact 2026-12-14..2026-12-31)
  const swappedBook = await Xlsx.buildSimpleXlsxForTest({
    Config_Metadata: [
      ['Key', 'Value', 'Description', '', 'Holiday_Date', 'Holiday_Name', 'Notes'],
      ['Default_Start_Date', 46363, '2026-12-07', '', 46388, 'Tết Dương lịch 2027', ''],
      ['Weekend_Code', 11, '6d', '', '', '', ''],
    ],
    Gantt_Database: [
      ['Period', 'WBS', 'Parent', 'Row_Type', 'Task_Name', 'PIC', 'Start_Day', 'End_Day', 'Start_Date', 'End_Date', 'Priority'],
      ['Tuần 1', '1', '', 'phase', 'Nhóm 1', 'TB-SH', 1, 3, 46215, 46277, 'Đợt'],
      ['Tuần 1', '1.1', '1', 'task', 'Báo cáo hiện trạng', 'TB-SH', 1, 1, 46215, 46215, 'Đường găng'],
      ['Tuần 1', '1.3', '1', 'task', 'Chốt 4 thư viện', 'TB-QT', 1, 3, 46215, 46277, 'Đường găng'],
      ['Nhóm 2', '2', '', 'phase', 'Nền tảng lõi', 'TB-SH', 3, 30, 46277, 46692, 'Đợt'],
      ['Nhóm 2', '2.1', '2', 'task', 'Kiến trúc tổng thể', 'TB-SH', 3, 7, 46277, 46370, 'Đường găng'],
      ['Nhóm 2', '2.3', '2', 'task', 'Tích hợp hệ sinh thái', 'TB-SH', 8, 26, 46371, 46539, 'Đợt'],
      ['Nhóm 2', '2.3.1', '2.3', 'task', 'Tích hợp ECM', 'TB-SH', 8, 22, 46371, 46387, 'Cao'],
      ['Nhóm 2', '2.3.2', '2.3', 'task', 'Tích hợp Data Platform', 'TB-SH', 8, 26, 46371, 46539, 'Đường găng'],
      ['Nhóm 2', '2.7', '2', 'task', 'Thiết lập ANBM', 'TB-SH', 3, 30, 46277, 46692, 'Cao'],
      ['Nhóm 5', '5', '', 'phase', 'Dev/Test MVPs', 'TB-SH', 6, 282, 46368, 46692, 'Dự kiến'],
      ['Nhóm 5', '5.1', '5', 'task', 'Lọc nạp dữ liệu', 'TB-DL', 6, 25, 46368, 46508, 'Dự kiến'],
      ['Nhóm 5', '5.2', '5', 'task', 'Dev & test từng block', 'TB-SH', 11, 30, 46374, 46692, 'Dự kiến'],
    ],
  });
  const impSwapped = await Xlsx.importWorkbookBuffer(swappedBook, Core);
  Core.recomputeScheduleAndValidate(impSwapped);
  assert.equal(Core.getMaxDay(impSwapped.items), 30, 'repaired 30-day plan must not blow up to 282 days');
  const byWbs = Object.fromEntries(impSwapped.items.map((x) => [x.wbs, x]));
  assert.equal(byWbs['1.1'].startDateOverride, '', 'repaired date matching Start_Day=1 must not become a literal override');
  assert.equal(byWbs['2.3.2'].endDateOverride, '', 'repaired 2027-01-06 matching End_Day=26 must not become a literal override');
  assert.equal(byWbs['2.7'].effEnd, 30);
  assert.equal(byWbs['5'].effEnd, 30, 'phase with corrupted End_Day=282 must heal and roll up to children End_Day=30');

  // 2. dd/mm/yyyy strings with blank Start_Day/End_Day
  const dmyBook = await Xlsx.buildSimpleXlsxForTest({
    Config_Metadata: [
      ['Key', 'Value', 'Description', '', 'Holiday_Date', 'Holiday_Name'],
      ['Default_Start_Date', '07/12/2026', '', '', '01/01/2027', 'Tết Dương lịch'],
      ['Weekend_Code', 11, '', '', '', ''],
    ],
    Gantt_Database: [
      ['Period', 'WBS', 'Parent', 'Row_Type', 'Task_Name', 'Start_Date', 'End_Date'],
      ['Tuần 1', '1', '', 'phase', 'Nhóm DMY', '07/12/2026', '15/12/2026'],
      ['Tuần 1', '1.1', '1', 'task', 'Việc DMY 1', '07/12/2026', '09/12/2026'],
      ['Tuần 1', '1.2', '1', 'task', 'Việc DMY 2', '15/12/2026', '06/01/2027'],
    ],
  });
  const impDmy = await Xlsx.importWorkbookBuffer(dmyBook, Core);
  Core.recomputeScheduleAndValidate(impDmy);
  assert.equal(impDmy.config.Default_Start_Date, '2026-12-07');
  assert.deepEqual(impDmy.holidays.map((h) => h.date), ['2027-01-01']);
  assert.deepEqual(impDmy.meetings, [], 'workbook without Weekly_Meetings must not leak sample meetings');
  assert.deepEqual(impDmy.blocksRef, [], 'workbook without Prioritized_Blocks_Ref must not leak sample blocks');
  assert.equal(impDmy.items.find((x) => x.wbs === '1.1').effEnd, 3);
  assert.equal(impDmy.items.find((x) => x.wbs === '1.2').effStart, 8);
  assert.equal(impDmy.items.find((x) => x.wbs === '1.2').effEnd, 26);

  // 3. mm/dd/yyyy strings inferred from workbook cells (12/15/2026 proves MDY)
  const mdyBook = await Xlsx.buildSimpleXlsxForTest({
    Config_Metadata: [
      ['Key', 'Value'],
      ['Default_Start_Date', '12/07/2026'],
      ['Weekend_Code', 11],
    ],
    Gantt_Database: [
      ['Period', 'WBS', 'Parent', 'Row_Type', 'Task_Name', 'Start_Date', 'End_Date'],
      ['Tuần 1', '1', '', 'phase', 'Nhóm MDY', '12/07/2026', '12/15/2026'],
      ['Tuần 1', '1.1', '1', 'task', 'Việc MDY 1', '12/07/2026', '12/09/2026'],
      ['Tuần 1', '1.2', '1', 'task', 'Việc MDY 2', '12/15/2026', '12/18/2026'],
    ],
  });
  const impMdy = await Xlsx.importWorkbookBuffer(mdyBook, Core);
  Core.recomputeScheduleAndValidate(impMdy);
  assert.equal(impMdy.config.Default_Start_Date, '2026-12-07');
  assert.deepEqual(impMdy.holidays, [], 'workbook without holidays must not leak default holidays');
  assert.equal(impMdy.items.find((x) => x.wbs === '1.1').effEnd, 3);
  assert.equal(impMdy.items.find((x) => x.wbs === '1.2').effEnd, 11);

  // 4. OOXML t="d" ISO date cell must be parsed as ISO string and infer Default_Start_Date when Config_Metadata is absent
  const isoSheetXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
    '<row r="1"><c r="A1" t="inlineStr"><is><t>WBS</t></is></c><c r="B1" t="inlineStr"><is><t>Row_Type</t></is></c><c r="C1" t="inlineStr"><is><t>Task_Name</t></is></c><c r="D1" t="inlineStr"><is><t>Start_Date</t></is></c><c r="E1" t="inlineStr"><is><t>End_Date</t></is></c></row>' +
    '<row r="2"><c r="A2" t="inlineStr"><is><t>1</t></is></c><c r="B2" t="inlineStr"><is><t>phase</t></is></c><c r="C2" t="inlineStr"><is><t>Nhóm ISO</t></is></c><c r="D2" t="d"><v>2026-12-14</v></c><c r="E2" t="d"><v>2026-12-16</v></c></row>' +
    '</sheetData></worksheet>';
  const isoZip = await Xlsx.zipFiles({
    '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    '_rels/.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    'xl/workbook.xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Gantt_Database" sheetId="1" r:id="rId1"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
    'xl/worksheets/sheet1.xml': isoSheetXml,
  });
  const isoBook = await Xlsx.readXlsxBuffer(isoZip);
  assert.equal(isoBook.sheets['Gantt_Database'].cells['D2'].v, '2026-12-14');
  assert.equal(isoBook.sheets['Gantt_Database'].cells['E2'].v, '2026-12-16');
  const impIso = await Xlsx.importWorkbookBuffer(isoZip, Core);
  assert.equal(impIso.config.Default_Start_Date, '2026-12-14', 'single-sheet workbook without Config_Metadata derives Default_Start_Date from earliest task date');
  assert.deepEqual(impIso.meetings, []);
  assert.deepEqual(impIso.blocksRef, []);
  assert.deepEqual(impIso.holidays, []);
  assert.equal(impIso.items[0].start, 1);
  assert.equal(impIso.items[0].end, 3);

  // 5. Exported Summary_Dashboard uses unambiguous yyyy-mm-dd format and 3-level phase rollup covers end sub-tasks
  const exportedBuf = await Xlsx.exportWorkbookBuffer(impSwapped, Core);
  const exportedBook = await Xlsx.readXlsxBuffer(exportedBuf);
  assert.match(String(exportedBook.sheets['Summary_Dashboard'].cells['B10'].f), /yyyy-mm-dd/i);
  assert.match(String(exportedBook.sheets['Summary_Dashboard'].cells['B10'].v), /2026-12-07 → 2027-01-11/);
});

test('GX-9 importPublicSheetCsvs({ allowEmpty: true }): returns honest empty state with webAppUrl and zero leaked sample seed data', () => {
  const emptyPublic = {
    tongQuanCsv: 'Khóa,Giá trị\ncapNhatLuc,16:00 thứ Hai 07/12/2026\nduAn,Sun Construction Platform (SCP)\nwebAppUrl,https://script.google.com/macros/s/AKfycbTEST/exec\n',
    configCsv: 'Key,Value,Description,Holiday_Date,Holiday_Name,Notes\n',
    blocksCsv: 'Rank,Block,Group_Tone,Owner,Wave,Steps,Layers\n',
    meetingsCsv: 'Time_Label,WBS_Link,Session_Title,PIC,Support_Units,Deliverable_Goal,Accent,MaHop,Ngay,Gio_BatDau,MaTB,TieuBan,Loai,DiaDiem\n',
    ganttCsv: 'Period,WBS,Parent,Row_Type,Task_Name,PIC,Support_Units,Deliverable,Focus_Blocks,Compartment,Layers_Scope,Start_Day,End_Day,Duration_Days,Start_Date,End_Date,Mode,Priority,Deps,Milestone_Label,Show_Gate_Line,Alignment_Notes,Validation_Warning,Auto_Rollup,Start_Date_Override,End_Date_Override,CauPhan,MaTB,TieuBan,TrangThai,Pct_HoanThanh,QuaHan,MaXN\n',
  };

  const imp = Xlsx.importPublicSheetCsvs(emptyPublic, Core, { allowEmpty: true });
  assert.equal(imp.isEmpty, true);
  assert.deepEqual(imp.items, []);
  assert.deepEqual(imp.meetings, []);
  assert.deepEqual(imp.blocksRef, []);
  assert.deepEqual(imp.holidays, []);
  assert.equal(imp.webAppUrl, 'https://script.google.com/macros/s/AKfycbTEST/exec');
  assert.equal(imp.updatedAt, '16:00 thứ Hai 07/12/2026');

  // Negative case: missing/corrupt header CSV without WBS column must STILL throw even with allowEmpty: true
  assert.throws(() => Xlsx.importPublicSheetCsvs({ ganttCsv: '<html>404</html>' }, Core, { allowEmpty: true }), /P_Gantt_Database|không có dữ liệu/i);
});

test('GX-10 exportWorkbookBuffer emits OOXML dataValidations & progress rollup formulas, and importWorkbookBuffer infers CauPhan & normalizes % decimals', async () => {
  const data = Core.createEmptyData();
  data.config.Default_Start_Date = '2026-12-07';
  data.items = [
    { wbs: '2', parent: '', type: 'phase', period: 'Nhóm 2', name: 'Nền tảng lõi', start: 1, end: 10, autoRollup: true, priority: 'Đợt', cauPhan: 'Chung', trangThai: 'Chưa bắt đầu', pct: 0, blocks: ['Giá'], deps: [] },
    { wbs: '2.3', parent: '2', type: 'task', period: 'Nhóm 2', name: 'Tích hợp hệ sinh thái', start: 1, end: 10, autoRollup: true, priority: 'Đợt', cauPhan: 'Số hóa', trangThai: 'Chưa bắt đầu', pct: 0, blocks: ['Giá'], deps: [] },
    { wbs: '2.3.1', parent: '2.3', type: 'task', period: 'Nhóm 2', name: 'Tích hợp ECM', start: 1, end: 5, autoRollup: false, priority: 'Cao', cauPhan: 'Số hóa', trangThai: 'Đang làm', pct: 40, blocks: ['Mua sắm'], deps: [] },
    { wbs: '2.3.2', parent: '2.3', type: 'task', period: 'Nhóm 2', name: 'Tích hợp Data Platform', start: 1, end: 10, autoRollup: false, priority: 'Đường găng', cauPhan: 'Dữ liệu', trangThai: 'Hoàn thành', pct: 100, blocks: ['Giá'], deps: [] },
  ];
  Core.recomputeScheduleAndValidate(data);

  const buf = await Xlsx.exportWorkbookBuffer(data, Core);
  const entries = await Xlsx.unzipRawEntries(buf);
  const sheet1Xml = new TextDecoder('utf-8').decode(entries['xl/worksheets/sheet1.xml']);
  assert.match(sheet1Xml, /<dataValidations\b/, 'Gantt_Database worksheet XML must contain <dataValidations>');
  assert.match(sheet1Xml, /Quy trình,Dữ liệu,Số hóa/, 'Gantt_Database CauPhan dropdown must be embedded in .xlsx');
  assert.match(sheet1Xml, /Chưa bắt đầu,Đang làm,Hoàn thành,Tạm dừng/, 'Gantt_Database TrangThai dropdown must be embedded in .xlsx');

  const sheet2Xml = new TextDecoder('utf-8').decode(entries['xl/worksheets/sheet2.xml']);
  assert.match(sheet2Xml, /<dataValidations\b/, 'Weekly_Meetings worksheet XML must contain <dataValidations>');

  const book = await Xlsx.readXlsxBuffer(buf);
  const gSheet = book.sheets['Gantt_Database'];
  // Phase (row 2) and summary task (row 3) must carry live AVERAGE rollup formulas on Pct_HoanThanh (col AA = index 26)
  assert.match(String(gSheet.cells['AA3'].f || ''), /AVERAGE\(AA4,AA5\)/);
  assert.match(String(gSheet.cells['AA2'].f || ''), /AVERAGE\(AA4,AA5\)/);

  // Import workbook where tasks lack CauPhan and Pct_HoanThanh is string "60%" or % formatted decimal 0.5
  const pctXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
    '<row r="1"><c r="A1" t="inlineStr"><is><t>WBS</t></is></c><c r="B1" t="inlineStr"><is><t>Row_Type</t></is></c><c r="C1" t="inlineStr"><is><t>Task_Name</t></is></c><c r="D1" t="inlineStr"><is><t>Compartment</t></is></c><c r="E1" t="inlineStr"><is><t>CauPhan</t></is></c><c r="F1" t="inlineStr"><is><t>Pct_HoanThanh</t></is></c><c r="G1" t="inlineStr"><is><t>Start_Day</t></is></c><c r="H1" t="inlineStr"><is><t>End_Day</t></is></c></row>' +
    '<row r="2"><c r="A2" t="inlineStr"><is><t>1.1</t></is></c><c r="B2" t="inlineStr"><is><t>task</t></is></c><c r="C2" t="inlineStr"><is><t>Lọc nạp dữ liệu</t></is></c><c r="D2" t="inlineStr"><is><t>Dữ liệu</t></is></c><c r="E2" t="inlineStr"><is><t>Chung</t></is></c><c r="F2" t="inlineStr"><is><t>60%</t></is></c><c r="G2"><v>1</v></c><c r="H2"><v>3</v></c></row>' +
    '<row r="3"><c r="A3" t="inlineStr"><is><t>1.2</t></is></c><c r="B3" t="inlineStr"><is><t>task</t></is></c><c r="C3" t="inlineStr"><is><t>Demo số hóa</t></is></c><c r="D3" t="inlineStr"><is><t>Công nghệ</t></is></c><c r="E3" t="inlineStr"><is><t></t></is></c><c r="F3" s="1"><v>0.5</v></c><c r="G3"><v>1</v></c><c r="H3"><v>2</v></c></row>' +
    '</sheetData></worksheet>';
  const stylesPct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="0"/>' +
    '<fonts count="1"><font><sz val="10"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' +
    '<borders count="1"><border/></borders>' +
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs>' +
    '</styleSheet>';
  const pctZip = await Xlsx.zipFiles({
    '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    '_rels/.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    'xl/workbook.xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Gantt_Database" sheetId="1" r:id="rId1"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
    'xl/styles.xml': stylesPct,
    'xl/worksheets/sheet1.xml': pctXml,
  });

  const impPct = await Xlsx.importWorkbookBuffer(pctZip, Core);
  assert.equal(impPct.items[0].cauPhan, 'Dữ liệu');
  assert.equal(impPct.items[0].pct, 60);
  assert.equal(impPct.items[1].cauPhan, 'Số hóa');
  assert.equal(impPct.items[1].pct, 50);
});



test('GX-BC cột BaoCao_Tuan: xuất .xlsx có cột + ô chọn, nạp lại giữ nguyên "Chưa nhận được thông tin"', async () => {
  const d = Core.createDefaultData();
  d.items.find((x) => x.wbs === '1.1').baoCaoTuan = 'Chưa nhận được thông tin';
  d.items.find((x) => x.wbs === '1.2').baoCaoTuan = 'Đã nhận';
  Core.recomputeScheduleAndValidate(d);
  const buf = await Xlsx.exportWorkbookBuffer(d, Core);
  const back = await Xlsx.importWorkbookBuffer(buf, Core);
  assert.equal(back.items.find((x) => x.wbs === '1.1').baoCaoTuan, 'Chưa nhận được thông tin');
  assert.equal(back.items.find((x) => x.wbs === '1.2').baoCaoTuan, 'Đã nhận');
  assert.equal(back.items.find((x) => x.wbs === '1.3').baoCaoTuan, '');
});
