// Cập nhật tuần (PR "weekly rhythm"): cột cập nhật tuần trên Gantt_Database, đầu mối + tên khác (PIC) của tiểu ban,
// Form "Cập nhật tuần" (bước tiếp theo, ngày dự kiến xong, mức rủi ro), hạn 14:00 thứ Sáu trong điểm "đúng deadline",
// nâng cấp an toàn từ Sheet/Form cũ, và hourlyJob tự làm mới lựa chọn trong Form.
const test = require('node:test');
const assert = require('node:assert/strict');
const { load } = require('./gas-sim.js');

function boot() {
  const g = load({ now: '2026-12-07T09:00:00+07:00' }); // thứ Hai 07/12/2026
  g.ctx.setup();
  return g;
}
const cfgOf = (g) => Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
const capNhatForm = (g) => g.forms.find((f) => f.id === cfgOf(g).FORM_CAP_NHAT_ID);
const row = (g, wbs) => g.ctx.read_(g.ctx.SH.GANTT_DB).find((r) => String(r.WBS) === wbs);

test('AC-40 setup(): cột cập nhật tuần, dropdown, tên khác (PIC) cho tiểu ban đã có, Form cập nhật tuần và hạn 14:00 thứ Sáu', () => {
  const g = boot();
  const head = g.sheet('Gantt_Database').rows[0];
  for (const h of ['Loai_PhuTrach', 'HoTro_MaTV', 'BuocTiepTheo', 'NgayDuKienXong', 'MucRuiRo', 'CapNhatLuc']) assert.ok(head.includes(h), 'thiếu cột ' + h);
  assert.equal(head.indexOf('MaXN'), 31, 'các cột cũ giữ nguyên vị trí (công thức AB/AA không lệch)');

  const gd = g.sheet('Gantt_Database');
  const col = (h) => head.indexOf(h) + 1;
  assert.deepEqual([...gd.getRange(3, col('Loai_PhuTrach')).getDataValidation().getCriteriaValues()[0]], ['Cá nhân', 'Tiểu ban', 'Chính + hỗ trợ']);
  assert.deepEqual([...gd.getRange(3, col('MucRuiRo')).getDataValidation().getCriteriaValues()[0]], ['Xanh', 'Vàng', 'Đỏ']);
  const tbHead = g.sheet('DM_TieuBan').rows[0];
  const dmRule = g.sheet('DM_TieuBan').getRange(2, tbHead.indexOf('Đầu mối cập nhật (Mã TV)') + 1).getDataValidation();
  assert.equal(dmRule, null, 'Người báo cáo có thể nhiều mã TV nên không gắn dropdown 1 giá trị');

  const tb = g.sheet('DM_TieuBan').table();
  assert.equal(tb.length, 6, 'không tự thêm tiểu ban (danh mục thật do Tổ Thư ký quản lý)');
  assert.match(tb.find((t) => t['Mã TB'] === 'TB-SH')['Tên khác (PIC)'], /Số hóa/);
  assert.match(tb.find((t) => t['Mã TB'] === 'TB-TK')['Tên khác (PIC)'], /Thư ký/);
  assert.equal(tb.find((t) => t['Mã TB'] === 'TB-SH')['Tên tiểu ban'], 'Tiểu ban Số hóa', 'không đổi tên tiểu ban đã nhập');
  // Tên khác theo mã cổng: "Cổng G4" trong Ghi chú → G4; "vòng đời G0–G7" ở tiểu ban chung KHÔNG thành tên khác
  g.ctx.append_(g.ctx.SH.TIEU_BAN, [
    { 'Mã TB': 'TB-DTMS', 'Tên tiểu ban': 'Đấu thầu và mua sắm', 'Cấu phần chính': 'Quy trình', 'Ghi chú': 'Cổng G4 (QĐ 18)' },
    { 'Mã TB': 'TB-CNSH', 'Tên tiểu ban': 'Tiểu ban Công nghệ và số hóa', 'Cấu phần chính': 'Số hóa', 'Ghi chú': 'Đồng hành vòng đời G0–G7' },
    { 'Mã TB': 'TB-X', 'Tên tiểu ban': 'Tiểu ban khác', 'Cấu phần chính': 'Chung', 'Ghi chú': '', 'Tên khác (PIC)': 'Giữ nguyên' },
  ]);
  g.ctx.dienTenKhacTieuBan_();
  const tb2 = g.sheet('DM_TieuBan').table();
  assert.equal(tb2.find((t) => t['Mã TB'] === 'TB-DTMS')['Tên khác (PIC)'], 'G4');
  assert.doesNotMatch(tb2.find((t) => t['Mã TB'] === 'TB-CNSH')['Tên khác (PIC)'], /G0|G7/);
  assert.equal(tb2.find((t) => t['Mã TB'] === 'TB-X')['Tên khác (PIC)'], 'Giữ nguyên');

  const f = capNhatForm(g);
  const titles = f.items.map((i) => i.title);
  for (const t of ['Việc đã làm trong tuần', 'Bước tiếp theo', 'Ngày dự kiến xong', 'Mức rủi ro']) assert.ok(titles.includes(t), 'Form thiếu ' + t);
  assert.equal(cfgOf(g).GIO_HAN_CAP_NHAT_TUAN, '14:00');

  // Chạy lại setup không thêm tiểu ban hay nhân đôi câu hỏi
  g.ctx.setup();
  assert.equal(g.sheet('DM_TieuBan').table().length, tb2.length);
  assert.equal(capNhatForm(g).items.filter((i) => i.title === 'Bước tiếp theo').length, 1);
});

test('AC-41 nâng cấp Sheet/Form cũ: thêm tiêu đề cột mới ở cuối, thêm câu hỏi tuần còn thiếu, giữ dữ liệu cũ', () => {
  const g = boot();
  const gd = g.sheet('Gantt_Database');
  const before = gd.table().map((r) => [r.WBS, r.TrangThai, r.Pct_HoanThanh]);
  // Mô phỏng Sheet trước nâng cấp: chỉ có 32 cột tiêu đề; DM_TieuBan chỉ có 4 cột; Form chưa có câu hỏi tuần
  for (let c = 33; c <= 38; c++) gd.put(1, c, '');
  g.sheet('DM_TieuBan').put(1, 5, ''); g.sheet('DM_TieuBan').put(1, 6, '');
  const f = capNhatForm(g);
  f.items = f.items.filter((i) => !['Bước tiếp theo', 'Ngày dự kiến xong', 'Mức rủi ro'].includes(i.title));

  const logs = [];
  g.ctx.Logger.log = (m) => logs.push(String(m));
  g.ctx.setup();
  assert.ok(!logs.some((m) => /khác chuẩn/.test(m)), 'không báo sai khi tiêu đề đã đúng (vd Config_Metadata có cột trống giữa): ' + logs.join(' | '));
  const head = gd.rows[0];
  assert.deepEqual(head.slice(32, 38), ['Loai_PhuTrach', 'HoTro_MaTV', 'BuocTiepTheo', 'NgayDuKienXong', 'MucRuiRo', 'CapNhatLuc']);
  assert.deepEqual(g.sheet('DM_TieuBan').rows[0].slice(4, 6), ['Đầu mối cập nhật (Mã TV)', 'Tên khác (PIC)']);
  assert.deepEqual(gd.table().map((r) => [r.WBS, r.TrangThai, r.Pct_HoanThanh]), before);
  assert.equal(capNhatForm(g).items.filter((i) => i.title === 'Mức rủi ro').length, 1);
});

test('AC-42 Form cập nhật tuần ghi bước tiếp theo, ngày dự kiến xong, mức rủi ro và thời điểm cập nhật lên đầu việc', () => {
  const g = boot();
  g.clock.set('2026-12-10T10:30:00+07:00');
  g.submit('F_CapNhat', {
    'Họ tên': 'TV07 – Thành viên mẫu 7',
    'Đầu việc': '1.2 – Họp đồng bộ 3 cấu phần',
    'Trạng thái': 'Đang làm',
    '% hoàn thành': '60',
    'Việc đã làm trong tuần': 'Chốt danh mục dữ liệu chủ',
    'Bước tiếp theo': 'Trình Ban Triển khai duyệt',
    'Ngày dự kiến xong': '18/12/2026',
    'Mức rủi ro': 'Vàng',
  });
  const r = row(g, '1.2');
  assert.equal(r.BuocTiepTheo, 'Trình Ban Triển khai duyệt');
  assert.equal(r.NgayDuKienXong, '2026-12-18');
  assert.equal(r.MucRuiRo, 'Vàng');
  assert.ok(r.CapNhatLuc instanceof Date);
  const log = g.sheet('CapNhatNgay').table().at(-1);
  assert.equal(log['Việc đã làm'], 'Chốt danh mục dữ liệu chủ');
  assert.equal(log['Ngày dự kiến xong'], '2026-12-18');
  assert.equal(log['Mức rủi ro'], 'Vàng');

  // Public KHÔNG có cột mới chứa mã thành viên hỗ trợ
  const cfg = cfgOf(g);
  const pHead = g.files[cfg.PUBLIC_SHEET_ID].getSheetByName('P_Gantt_Database').rows[0];
  assert.ok(!pHead.includes('HoTro_MaTV') && !pHead.includes('PhuTrach_MaTV'));
});

test('AC-43 importGanttPayload giữ cột cập nhật tuần theo WBS và suy MaTB từ PIC (G4, tên khác)', () => {
  const g = boot();
  g.ctx.append_(g.ctx.SH.TIEU_BAN, [{ 'Mã TB': 'TB-DTMS', 'Tên tiểu ban': 'Đấu thầu và mua sắm', 'Cấu phần chính': 'Quy trình', 'Ghi chú': 'Cổng G4 (QĐ 18)' }]);
  g.ctx.dienTenKhacTieuBan_();
  g.submit('F_CapNhat', {
    'Họ tên': 'TV07 – Thành viên mẫu 7', 'Đầu việc': '1.1 – Báo cáo hiện trạng & demo số hóa',
    'Trạng thái': 'Đang làm', '% hoàn thành': '30', 'Việc đã làm trong tuần': 'x',
    'Bước tiếp theo': 'Demo lần 2', 'Mức rủi ro': 'Đỏ',
  });
  const items = g.sheet('Gantt_Database').table().map((r) => ({
    period: r.Period, wbs: r.WBS, parent: r.Parent, type: r.Row_Type, name: r.Task_Name, pic: r.PIC,
    start: Number(r.Start_Day), end: Number(r.End_Day), autoRollup: r.Row_Type === 'phase',
  }));
  items.push({ period: 'Tuần 2–3 · Thiết kế', wbs: '3.9', parent: '3', type: 'task', name: 'Rà soát gói thầu mẫu', pic: 'Tiểu Ban G4', start: 10, end: 11 });
  items.push({ period: 'Tuần 2–3 · Thiết kế', wbs: '3.10', parent: '3', type: 'task', name: 'Chuẩn hóa dữ liệu chủ', pic: 'Tiểu ban Quy trình & Kiến trúc và dữ liệu chủ', start: 10, end: 11 });
  g.ctx.importGanttPayload({ items, meetings: [], blocksRef: [], config: {} });
  const r = row(g, '1.1');
  assert.equal(r.BuocTiepTheo, 'Demo lần 2');
  assert.equal(r.MucRuiRo, 'Đỏ');
  assert.ok(r.CapNhatLuc);
  assert.equal(row(g, '3.9').MaTB, 'TB-DTMS');
  assert.equal(row(g, '3.10').MaTB, 'TB-QT');
});

test('AC-44 điểm "đúng deadline" tính hạn cập nhật tuần 14:00 thứ Sáu; đầu việc giao cả tiểu ban tính cho đầu mối', () => {
  const run = (nopTV10) => {
    const g = boot();
    // Đầu việc của TV10 giao cho cả Tiểu ban Số hóa; đầu mối cập nhật là TV03
    const tv10 = g.ctx.read_(g.ctx.SH.GANTT_DB).find((r) => r.PhuTrach_MaTV === 'TV10' && r.Row_Type === 'task');
    g.ctx.set_(g.ctx.SH.GANTT_DB, tv10._row, { Loai_PhuTrach: 'Tiểu ban' });
    const sh = g.ctx.read_(g.ctx.SH.TIEU_BAN).find((t) => t['Mã TB'] === 'TB-SH');
    g.ctx.set_(g.ctx.SH.TIEU_BAN, sh._row, { 'Đầu mối cập nhật (Mã TV)': 'TV03' });
    if (nopTV10) {
      g.clock.set('2026-12-11T13:59:00+07:00');
      g.submit('F_CapNhat', { 'Họ tên': 'TV03 – Thành viên mẫu 3', 'Đầu việc': tv10.WBS + ' – ' + tv10.Task_Name, 'Trạng thái': 'Đang làm', '% hoàn thành': '10', 'Việc đã làm trong tuần': 'x' });
    }
    g.clock.set('2026-12-11T15:00:00+07:00');
    const name = g.ctx.weeklyScore();
    const dg = g.files[cfgOf(g).DONGGOP_SHEET_ID].getSheetByName(name).table();
    return dg.find((r) => r['Mã TV'] === 'TV03')['Đúng deadline'];
  };
  assert.equal(run(true), 100, 'nộp trước 14:00 thứ Sáu = đúng hạn');
  assert.equal(run(false), 0, 'không nộp = trễ hạn');
});

test('AC-45 hourlyJob tự làm mới lựa chọn trong Form (đầu việc mới thêm trực tiếp trên Sheet)', () => {
  const g = boot();
  const gd = g.sheet('Gantt_Database');
  const head = gd.rows[0];
  const r = gd.getLastRow() + 1;
  const put = (h, v) => gd.put(r, head.indexOf(h) + 1, v);
  put('WBS', '9.1'); put('Parent', ''); put('Row_Type', 'task'); put('Task_Name', 'Việc mới thêm trên Sheet'); put('TrangThai', 'Chưa bắt đầu');
  g.ctx.hourlyJob();
  const dv = capNhatForm(g).items.find((i) => i.title === 'Đầu việc');
  assert.ok(dv.choices.includes('9.1 – Việc mới thêm trên Sheet'));
});
