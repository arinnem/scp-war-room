'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../gantt/gantt-core.js');
const RC = require('../report/report-core.js');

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

const LAYOUT = Object.assign({}, RC.DEFAULT_LAYOUT, {
  kpis: [
    { kind: 'flags', title: 'Lưu ý trọng tâm' },
    { title: 'BCĐ', phase: '1', countdown: true, total: 'Tiến độ chung', items: [{ label: 'Mã DA', wbs: ['1.1'] }, { label: 'Thư viện', wbs: ['1.2', '1.3'] }, { label: 'ECM', wbs: ['1.8'] }] },
  ],
});

test('RP-1 kỳ mặc định: thứ Hai → thứ Bảy tuần trước; tuần ISO', () => {
  assert.deepEqual(RC.defaultPeriod('2026-12-21'), { start: '2026-12-14', end: '2026-12-19' });
  assert.deepEqual(RC.defaultPeriod('2026-12-23'), { start: '2026-12-14', end: '2026-12-19' });
  assert.equal(RC.isoWeek(RC.isoToUtc('2026-12-19')), 51);
  assert.equal(RC.isoWeek(RC.isoToUtc('2027-01-01')), 53);
  assert.equal(RC.isoWeek(RC.isoToUtc('2027-01-04')), 1);
});

test('RP-2 RAG tất định theo % kỳ vọng tuyến tính', () => {
  const s = RC.isoToUtc('2026-12-01');
  const e = RC.isoToUtc('2026-12-31');
  const mid = RC.isoToUtc('2026-12-16'); // 50% thời gian
  assert.equal(RC.ragFor(45, s, e, mid).code, 'g');
  assert.equal(RC.ragFor(30, s, e, mid).code, 'a');
  assert.equal(RC.ragFor(10, s, e, mid).code, 'r');
  assert.equal(RC.ragFor(100, s, e, mid).label, 'Hoàn thành');
});

test('RP-3 KPI được tách dòng, % gộp đúng; đếm cờ "Chưa nhận được thông tin" theo Tiểu ban', () => {
  const m = RC.computeReport(makeData(), Core, { today: '2026-12-21', layout: LAYOUT });
  assert.equal(m.period.start, '2026-12-14');
  assert.equal(m.period.week, 51);
  const flags = m.kpis[0];
  assert.equal(flags.value, m.findings.length + ' nội dung');
  assert.equal(flags.rows[0].label, m.findings[0].ruleName);
  const bcd = m.kpis[1];
  assert.equal(bcd.value, '11/01/2027');
  assert.equal(bcd.sub, 'còn 23 ngày');
  assert.deepEqual(bcd.rows.map((r) => [r.label, r.value]), [['Tiến độ chung', '43%'], ['Mã DA', '20%'], ['Thư viện', '50%'], ['ECM', '50%']]);
  assert.equal(bcd.rows[2].flag, true, 'nhóm có đầu việc gắn cờ được đánh dấu');
  assert.equal(m.totals.flagged, 2);
  assert.deepEqual(m.flaggedUnits.map((t) => [t.short, t.flagged]), [['TB G2', 2]]);
  const tk = m.tieuBan.find((t) => t.short === 'Tổ Thư ký');
  assert.equal(tk.statusLabel, 'Chưa đánh dấu');
});

test('RP-4 quá hạn, trọng tâm kỳ tới và kết quả trong kỳ lấy từ dữ liệu', () => {
  const m = RC.computeReport(makeData(), Core, { periodStart: '2026-12-14', periodEnd: '2026-12-19', today: '2026-12-21', layout: LAYOUT });
  const dates = m.next.map((x) => x.date);
  assert.ok(dates.includes('22/12'), 'lịch họp kỳ tới');
  assert.ok(dates.includes('24/12'), 'đầu việc đến hạn kỳ tới');
  assert.ok(m.next.some((x) => x.gate && x.date === '11/01'), 'mốc BCĐ');
  assert.ok(m.results.length > 0);
  assert.ok(m.gantt.timeline.days > 30);
  assert.ok(m.gantt.milestones.length >= 2);
});

test('RP-5 thiếu WBS trong bố cục thì bỏ qua, không lỗi', () => {
  const lay = Object.assign({}, LAYOUT, { bcdRows: [{ title: 'Không có', wbs: ['9.9'] }], ganttRows: [{ label: 'X', wbs: ['9.9'] }] });
  const m = RC.computeReport(makeData(), Core, { today: '2026-12-21', layout: lay });
  assert.equal(m.bcd.rows.length, 0);
  assert.equal(m.gantt.rows.length, 0);
});

test('RP-6 bộ quy tắc: phát hiện sinh từ dữ liệu, xếp theo điểm, tắt được quy tắc', () => {
  const data = makeData();
  const m = RC.computeReport(data, Core, { today: '2026-12-21', layout: LAYOUT });
  const byRule = (id) => m.findings.filter((f) => f.rule === id);
  assert.equal(byRule('BAO_CAO').length, 1);
  assert.match(byRule('BAO_CAO')[0].title, /từ 1 Tiểu ban \(2 đầu việc\)/);
  assert.match(byRule('BAO_CAO')[0].measures[0], /Tiểu ban Thanh tra, tuân thủ/);
  assert.equal(byRule('QUA_HAN').length, 1);
  assert.match(byRule('QUA_HAN')[0].title, /1 đầu việc đã quá hạn.*1 thuộc đường găng/);
  assert.match(byRule('CHUA_KHOI_DONG')[0].facts[0], /2\.3 LCNT/);
  for (let i = 1; i < m.findings.length; i++) assert.ok(m.findings[i - 1].score >= m.findings[i].score, 'giảm dần theo điểm');
  assert.ok(m.findings.every((f) => f.level === (f.score >= 70 ? 'r' : 'a')));
  assert.ok(m.rules.length === RC.DEFAULT_RULES.length);
  // tắt quy tắc
  const rules = RC.DEFAULT_RULES.map((r) => Object.assign({}, r, { enabled: r.id !== 'BAO_CAO' }));
  const m2 = RC.computeReport(data, Core, { today: '2026-12-21', layout: LAYOUT, rules });
  assert.equal(m2.findings.filter((f) => f.rule === 'BAO_CAO').length, 0);
});

test('RP-7 quy tắc mốc nguy cơ trễ và hạng mục 0% gần hạn', () => {
  const data = makeData();
  // dồn hạn giai đoạn 2 vào 05/01 để mốc rơi vào cửa sổ 45 ngày và tụt sau kỳ vọng
  data.items.filter((x) => x.parent === '2').forEach((x) => { x.endDateOverride = '2027-01-05'; });
  data.items.find((x) => x.wbs === '1.8').pct = 0;
  data.items.find((x) => x.wbs === '1.8').trangThai = 'Chưa bắt đầu';
  data.items.find((x) => x.wbs === '1.8').endDateOverride = '2027-01-10';
  Core.recomputeScheduleAndValidate(data);
  const m = RC.computeReport(data, Core, { today: '2026-12-21', layout: LAYOUT });
  const gate = m.findings.find((f) => f.rule === 'MOC_NGUY_CO');
  assert.ok(gate, 'có phát hiện mốc nguy cơ');
  assert.match(gate.title, /Nguy cơ trễ mốc MVP1A/);
  const zero = m.findings.find((f) => f.rule === 'ZERO_GAN_HAN');
  assert.ok(zero && zero.facts.some((x) => /Nền tảng ECM/.test(x)));
});

test('RP-8 chỉnh bố cục + / −: ẩn, thêm hạng mục War Room, thêm dòng tự nhập; mẫu dùng đúng các mục còn lại', () => {
  const data = makeData();
  const base = RC.computeReport(data, Core, { today: '2026-12-21', layout: LAYOUT });
  const edits = {
    hide: { 'bcd:1': 'x', 'kpi1:1': 'x', 'res:extra': 'x', ['tb:' + (base.tieuBan[0].ma || base.tieuBan[0].short)]: 'x' },
    add: { bcd: [{ id: 'a', wbs: '2.3' }, { id: 'b' }], kpi1: [{ id: 'c', wbs: '2.1' }], tb: [{ id: 'd' }], next: [{ id: 'e', wbs: '2.1' }], risk: [] },
  };
  const m = RC.computeReport(data, Core, { today: '2026-12-21', layout: LAYOUT, edits, riskSelection: [base.findings[0].key] });
  const bcdLabels = m.bcd.rows.map((r) => (r.free ? '(tự nhập)' : r.label));
  assert.equal(m.bcd.rows.length, base.bcd.rows.length - 1 + 2);
  assert.ok(!m.bcd.rows.some((r) => r.eid === 'bcd:1'), 'đã ẩn');
  assert.deepEqual(m.bcd.rows.map((r) => r.n), m.bcd.rows.map((_r, i) => i + 1), 'đánh số lại liên tục');
  assert.equal(bcdLabels[bcdLabels.length - 1], '(tự nhập)');
  const added = m.bcd.rows.find((r) => r.eid === 'bcd:+a');
  assert.equal(added.label, 'LCNT');
  assert.equal(added.phKey, 'bcd-add-a');
  assert.equal(m.bcd.rows[0].phKey, 'bcd-1', 'khóa nhận định của dòng gốc không đổi khi ẩn dòng khác');
  const kpi = m.kpis[1];
  assert.ok(!kpi.rows.some((r) => r.label === 'Thư viện'));
  assert.equal(kpi.rows[kpi.rows.length - 1].label, 'AI bóc tách');
  assert.ok(!m.results.some((r) => r.eid === 'res:extra'));
  assert.equal(m.tbCards.length, base.tieuBan.length);
  assert.equal(m.tbCards[m.tbCards.length - 1].free, true);
  assert.ok(m.next.some((x) => x.eid === 'next:+e' && x.title === 'AI bóc tách'));
  assert.equal(m.riskCards.length, 1, 'đã bỏ thẻ tự nhập (risk = [])');
  // mẫu Excel: hạng mục bị ẩn không còn lý do xuất hiện từ BCĐ
  const u12 = m.usedItems.find((u) => u.wbs === '1.2');
  assert.ok(!u12 || u12.sections.indexOf('Hạng mục BCĐ') < 0);
  assert.ok(m.usedItems.find((u) => u.wbs === '2.3').sections.includes('Hạng mục BCĐ'));
});
