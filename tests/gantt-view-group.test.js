// Chế độ xem gom nhóm 3 cấu phần / 5 bước: chỉ chèn dòng ảo khi hiển thị, không sửa dữ liệu gốc.
const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../gantt/gantt-core.js');

function sample() {
  const data = Core.createEmptyData();
  data.config.Default_Start_Date = '2026-12-07';
  const t = (wbs, parent, cauPhan, mode, start, end, trangThai, pct) => ({
    wbs, parent, type: 'task', name: 'Việc ' + wbs, cauPhan, mode, start, end, trangThai, pct,
    startDateOverride: '', endDateOverride: '', autoRollup: false, deps: [], blocks: [], priority: 'Trung bình',
  });
  data.items = [
    { wbs: '1', parent: '', type: 'phase', name: 'MVP', start: 1, end: 1, autoRollup: true, deps: [], blocks: [], cauPhan: 'Chung' },
    Object.assign(t('1.1', '1', 'Quy trình', 'Hạng mục', 1, 1, 'Chưa bắt đầu', 0), { autoRollup: true }),
    t('1.1.1', '1.1', 'Số hóa', 'B3 · Phát triển', 4, 8, 'Đang làm', 40),
    t('1.1.2', '1.1', 'Quy trình', 'B1 · Đầu bài', 1, 3, 'Hoàn thành', 100),
    t('1.1.3', '1.1', 'Dữ liệu', 'B3 · Phát triển', 2, 6, 'Chưa bắt đầu', 0),
    t('1.1.4', '1.1', 'Quy trình', 'Điều phối', 2, 2, 'Chưa bắt đầu', 0),
    t('1.2', '1', 'Số hóa', 'B5 · Golive', 9, 9, 'Chưa bắt đầu', 0),
  ];
  Core.recomputeScheduleAndValidate(data);
  return data;
}

test('VG-1 taskBuoc đọc bước từ cột Mode', () => {
  assert.equal(Core.taskBuoc({ mode: 'B4 · Kiểm thử SIT/UAT' }), 4);
  assert.equal(Core.taskBuoc({ mode: 'b2' }), 2);
  assert.equal(Core.taskBuoc({ mode: 'Song song' }), 0);
  assert.equal(Core.taskBuoc({}), 0);
});

test('VG-2 chế độ WBS giữ nguyên danh sách dòng', () => {
  const data = sample();
  const rows = Core.getVisibleRows(data.items, {});
  assert.equal(Core.applyViewGrouping(rows, 'wbs', new Set()), rows);
});

test('VG-3 gom theo 3 cấu phần: thứ tự Quy trình → Dữ liệu → Số hóa, dòng ảo có ngày & % gộp', () => {
  const data = sample();
  const before = JSON.stringify(data.items);
  const out = Core.applyViewGrouping(Core.getVisibleRows(data.items, {}), 'cauphan', new Set());
  assert.deepEqual(out.map((r) => r.wbs), ['1', '1.1', '1.1~Quy trình', '1.1.2', '1.1.4', '1.1~Dữ liệu', '1.1.3', '1.1~Số hóa', '1.1.1', '1.2']);
  const qt = out.find((r) => r.wbs === '1.1~Quy trình');
  assert.equal(qt.virtual, true);
  assert.equal(qt.effStart, 1);
  assert.equal(qt.effEnd, 3);
  assert.equal(qt.effPct, 50);
  assert.equal(qt.effTrangThai, 'Đang làm');
  assert.equal(out.find((r) => r.wbs === '1.1.2').depth, 3);
  assert.equal(JSON.stringify(data.items), before, 'không sửa dữ liệu gốc');
});

test('VG-4 gom theo 5 bước: B1 → B3, việc không có bước xếp cuối; thu gọn nhóm ảo ẩn việc con', () => {
  const data = sample();
  const rows = Core.getVisibleRows(data.items, {});
  const out = Core.applyViewGrouping(rows, 'buoc', new Set(['1.1~B3']));
  assert.deepEqual(out.map((r) => r.wbs), ['1', '1.1', '1.1~B1', '1.1.2', '1.1~B3', '1.1~B0', '1.1.4', '1.2']);
  assert.equal(out.find((r) => r.wbs === '1.1~B3').name, 'B3 · Phát triển (2)');
});

test('VG-5 dòng ảo không bao giờ lọt vào dữ liệu xuất (items gốc không có virtual)', () => {
  const data = sample();
  Core.applyViewGrouping(Core.getVisibleRows(data.items, {}), 'cauphan', new Set());
  assert.ok(data.items.every((it) => !it.virtual && String(it.wbs).indexOf('~') < 0));
});
