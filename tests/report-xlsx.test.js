'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../gantt/gantt-core.js');
const RC = require('../report/report-core.js');
const Xlsx = require("../gantt/gantt-xlsx.js");
const RX = require("../report/report-xlsx.js");

// Bộ dữ liệu nhỏ theo khung WBS của lộ trình MVP v1 (không chứa thông tin cá nhân)
function makeData() {
  const T = (wbs, parent, name, pic, maTB, s, e, pct, bc, extra) => Object.assign({
    wbs, parent, type: 'task', name, pic, maTB, startDateOverride: s, endDateOverride: e,
    trangThai: pct >= 100 ? 'Hoàn thành' : (pct > 0 ? 'Đang làm' : 'Chưa bắt đầu'), pct, baoCaoTuan: bc || '',
    cauPhan: 'Quy trình', autoRollup: true, deps: [], priority: 'Cao',
  }, extra || {});
  const P = (wbs, period, name) => ({ wbs, parent: '', type: 'phase', period, name, pic: 'Tiểu ban Số hóa', autoRollup: true, deps: [] });
  const items = [
    P('1', 'BCĐ 11/01', 'Hạng mục BCĐ'),
    T('1.1', '1', 'Mã dự án & WBS', 'Tiểu ban G0–G1', 'TB-CBDT', '2026-12-08', '2027-01-11', 20, 'Đã nhận'),
    T('1.2', '1', 'Thư viện TMĐT', 'Tiểu ban G2', 'TB-PDDT', '2026-12-07', '2027-01-11', 40, 'Chưa nhận được thông tin'),
    T('1.3', '1', 'Thư viện Đơn giá', 'Tiểu ban G4', 'TB-DTMS', '2026-12-07', '2027-01-11', 60, 'Đã nhận'),
    T('1.8', '1', 'Nền tảng ECM', 'Tiểu ban Số hóa', 'TB-CNSH', '2026-12-07', '2027-01-11', 50),
    P('2', 'MVP1A · 31/01', 'MVP1A'),
    T('2.1', '2', 'AI bóc tách', 'Tiểu ban G2', 'TB-PDDT', '2026-12-08', '2027-01-30', 10, 'Chưa nhận được thông tin'),
    T('2.3', '2', 'LCNT', 'Tiểu ban G4', 'TB-DTMS', '2026-12-08', '2027-01-30', 0, 'Đã nhận'),
    T('2.4', '2', 'Rà soát chéo', 'Tổ Thư ký', 'TB-TK', '2026-12-10', '2026-12-16', 30, '', { priority: 'Đường găng' }),
    T('2.5', '2', 'Đặc tả', 'Tổ Thư ký', 'TB-TK', '2026-12-21', '2026-12-24', 0),
  ];
  const data = { items, meetings: [{ ngay: '2026-12-22', sessionTitle: 'Họp thư viện TMĐT', pic: 'Tiểu ban G2' }], config: { Default_Start_Date: '2026-12-07', Weekend_Code: 11 }, holidays: [] };
  data.items.forEach((it) => { it.hasChildren = data.items.some((c) => c.parent === it.wbs); it.depth = it.wbs.split('.').length - 1; });
  Core.recomputeScheduleAndValidate(data);
  return data;
}

const opts = { periodStart: '2026-12-14', periodEnd: '2026-12-19', today: '2026-12-21' };

test('RX-1 xuất mẫu rồi nạp lại giữ nguyên nhận định, lựa chọn và cập nhật đầu việc', async () => {
  const data = makeData();
  const m = RC.computeReport(data, Core, opts);
  const boxes = RX.templateBoxes(m);
  assert.ok(boxes.some((b) => b.key === 'bcd-1'));
  m.findings.forEach((f) => assert.ok(boxes.some((b) => b.key === 'risk-' + f.key + '-note' && b.findingKey === f.key)));
  const sel = [m.findings[1].key];
  const mSel = RC.computeReport(data, Core, Object.assign({ riskSelection: sel }, opts));
  assert.deepEqual(mSel.riskSelected, sel);
  assert.equal(mSel.riskCards.length, 3, '1 phát hiện + 2 thẻ tự nhập');
  const state = {
    notes: { 'bcd-1': 'Dòng 1<br>Dòng <b>2</b> & "trích"', 'res-extra': '' },
    selection: sel,
    taskUpdates: { '1.2': { pct: 55, baoCaoTuan: 'Đã nhận' } },
    source: 'test', exportedAt: 'now',
  };
  const buf = await RX.buildTemplateBuffer(mSel, data, Core, Xlsx, state);
  const wb = await Xlsx.readXlsxBuffer(buf);
  assert.deepEqual(wb.sheetNames, ['Huong_dan', 'Nhap_lieu', 'Cap_nhat_dau_viec', 'Du_lieu']);
  const got = await RX.parseTemplateBuffer(buf, Xlsx);
  assert.deepEqual(got.period, { start: '2026-12-14', end: '2026-12-19', today: '2026-12-21' });
  assert.equal(got.notes['bcd-1'], 'Dòng 1<br>Dòng 2 &amp; &quot;trích&quot;');
  assert.equal(got.notes['bcd-2'], '');
  assert.deepEqual(got.selection, sel);
  assert.deepEqual(got.taskUpdates, { '1.2': { pct: 55, baoCaoTuan: 'Đã nhận' } });
  assert.deepEqual(got.warnings, []);
  // sheet cập nhật chỉ có đầu việc lá, kèm số liệu War Room
  // sheet cập nhật chỉ gồm đúng các WBS báo cáo đang dùng
  const tRows = wb.sheets.Cap_nhat_dau_viec.rows;
  assert.deepEqual(tRows.slice(1).map((r) => r[0].v), m.usedItems.map((u) => u.wbs));
  const r12 = tRows.find((r) => r[0] && r[0].v === '1.2');
  assert.equal(r12[7].v, 40);
  assert.equal(r12[9].v, 'Chưa nhận được thông tin');
  assert.match(r12[3].v, /Hạng mục BCĐ/);
});

test('RX-2 đọc ô người dùng điền: %, chữ thường, giá trị sai, chọn quá 3', async () => {
  const buf = await Xlsx.buildSimpleXlsxForTest({
    Huong_dan: [['Khóa', 'Giá trị'], ['Phien_ban', RX.TEMPLATE_VERSION], ['Ky_Tu', '2026-12-14'], ['Ky_Den', '2026-12-19']],
    Nhap_lieu: [
      ['Mã ô', 'Phần', 'Nội dung', 'Gợi ý', 'Nhận định (điền)', 'Đưa lên báo cáo (Có)'],
      ['bcd-1', '', '', '', 'A\nB', ''],
      ['risk-QUA_HAN-note', '', '', '', '', 'có'],
      ['risk-BAO_CAO-note', '', '', '', '', 'Có'],
      ['risk-MOC_NGUY_CO:2-note', '', '', '', '', 'x'],
      ['risk-CHAM_KH-note', '', '', '', '', 'Có'],
    ],
    Cap_nhat_dau_viec: [
      ['WBS', 'Đầu việc', 'Tiểu ban', 'Bắt đầu', 'Kết thúc', 'Tiến độ War Room (%)', 'Trạng thái War Room', 'Báo cáo tuần War Room', 'Tiến độ mới (%)', 'Trạng thái mới', 'Báo cáo tuần mới'],
      ['1.1', '', '', '', '', 20, '', '', '35%', '', ''],
      ['1.2', '', '', '', '', 40, '', '', '', 'hoàn thành', 'đã nhận'],
      ['1.3', '', '', '', '', 60, '', '', 140, 'Xong', 'abc'],
      ['2.5', '', '', '', '', 0, '', '', '', '', ''],
    ],
  });
  const got = await RX.parseTemplateBuffer(buf, Xlsx);
  assert.equal(got.notes['bcd-1'], 'A<br>B');
  assert.deepEqual(got.selection, ['QUA_HAN', 'BAO_CAO', 'MOC_NGUY_CO:2']);
  assert.deepEqual(got.taskUpdates, { '1.1': { pct: 35 }, '1.2': { trangThai: 'Hoàn thành', baoCaoTuan: 'Đã nhận' } });
  assert.equal(got.warnings.length, 4, got.warnings.join(' | '));
  await assert.rejects(RX.parseTemplateBuffer(await Xlsx.buildSimpleXlsxForTest({ Sheet1: [['a']] }), Xlsx), /Không phải mẫu/);
});

test('RX-3 áp cập nhật đầu việc: ghép Hoàn thành ⇔ 100%, số liệu và quy tắc tính lại', () => {
  const data = makeData();
  const before = RC.computeReport(data, Core, opts);
  const upd = { '1.2': { baoCaoTuan: 'Đã nhận', pct: 100 }, '2.1': { pct: 30 }, '2.5': { trangThai: 'Hoàn thành' }, '9.9': { pct: 10 } };
  const applied = RX.applyTaskUpdates(data.items, upd, Core);
  assert.deepEqual(applied.missing, ['9.9']);
  const by = (w) => applied.items.find((it) => it.wbs === w);
  assert.deepEqual([by('1.2').trangThai, by('1.2').pct, by('1.2').baoCaoTuan], ['Hoàn thành', 100, 'Đã nhận']);
  assert.deepEqual([by('2.1').trangThai, by('2.1').pct], ['Đang làm', 30]);
  assert.deepEqual([by('2.5').trangThai, by('2.5').pct], ['Hoàn thành', 100]);
  assert.equal(data.items.find((it) => it.wbs === '1.2').pct, 40, 'dữ liệu gốc không bị sửa');
  const d2 = { items: applied.items, meetings: data.meetings, config: data.config, holidays: data.holidays };
  Core.recomputeScheduleAndValidate(d2);
  const after = RC.computeReport(d2, Core, opts);
  assert.equal(before.totals.flagged, 2);
  assert.equal(after.totals.flagged, 1);
  assert.ok(after.bcd.rows.length === before.bcd.rows.length);
});

test('RX-5 báo cáo dùng đúng tập WBS; cập nhật cấp hạng mục ghi đè % gộp và tính lại cấp cha', () => {
  const data = makeData();
  // thêm hạng mục 2.2 có 2 đầu việc con
  const T = (wbs, parent, pct, bc) => ({ wbs, parent, type: 'task', name: 'Việc ' + wbs, pic: 'Tiểu ban G2', maTB: 'TB-PDDT', startDateOverride: '2026-12-08', endDateOverride: '2027-01-30', trangThai: pct ? 'Đang làm' : 'Chưa bắt đầu', pct, baoCaoTuan: bc || '', autoRollup: true, deps: [], priority: 'Cao' });
  data.items.push({ wbs: '2.2', parent: '2', type: 'task', name: 'Khung BMI', pic: 'Tiểu ban G2', autoRollup: true, deps: [] }, T('2.2.1', '2.2', 20, 'Chưa nhận được thông tin'), T('2.2.2', '2.2', 0));
  Core.recomputeScheduleAndValidate(data);
  const m = RC.computeReport(data, Core, opts);
  const used = m.usedItems.map((u) => u.wbs);
  ['1.1', '1.2', '1.3', '1.8', '2.1', '2.2', '2.3'].forEach((w) => assert.ok(used.includes(w), w + ' dùng trong báo cáo'));
  m.usedItems.forEach((u) => assert.ok(u.sections.length, u.wbs + ' có phần sử dụng'));
  assert.ok(!used.includes('2'), 'phase gộp không đưa vào mẫu khi báo cáo không dùng trực tiếp');
  assert.equal(m.usedItems.find((u) => u.wbs === '2.2').leafCount, 2);
  const ph2Before = data.items.find((it) => it.wbs === '2').effPct;
  const built = RX.buildReportData(data, { '2.2': { pct: 80, baoCaoTuan: 'Đã nhận' } }, Core);
  const by = (w) => built.data.items.find((it) => it.wbs === w);
  assert.equal(by('2.2').effPct, 80);
  assert.equal(by('2.2').effTrangThai, 'Đang làm');
  assert.equal(by('2.2.1').baoCaoTuan, 'Đã nhận', 'báo cáo tuần áp cho mọi đầu việc bên trong');
  assert.ok(by('2').effPct > ph2Before, 'cấp phase tính lại theo % ghi đè');
  const m2 = RC.computeReport(built.data, Core, opts);
  assert.equal([].concat(...m2.kpis.map((k) => k.rows || [])).find((r) => r.label === 'Khung BMI & TMĐT 3 tầng').value, '80%');
  const done = RX.buildReportData(data, { '2.2': { trangThai: 'Hoàn thành' } }, Core);
  assert.deepEqual(done.data.items.filter((it) => it.parent === '2.2').map((it) => [it.effPct, it.effTrangThai]), [[100, 'Hoàn thành'], [100, 'Hoàn thành']]);
});

test('RX-4 chuyển đổi chữ ⇄ HTML ô nhận định', () => {
  assert.equal(RX.htmlToText('a<br>b <b>c</b> &amp; d&nbsp;e'), 'a\nb c & d e');
  assert.equal(RX.textToHtml(' x <y>\r\nz '), 'x &lt;y&gt;<br>z');
});
