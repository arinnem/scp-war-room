// Hộp thư Outlook: mọi email cần gửi được ghi vào tab HopThuOutlook để Power Automate tạo bản nháp trong Outlook.
const test = require('node:test');
const assert = require('node:assert/strict');
const { load } = require('./gas-sim.js');

function boot(now) { const g = load({ now }); g.ctx.setup(); return g; }
const hopThu = (g) => g.sheet('HopThuOutlook').table();
function hopKetLuan(g) {
  const hop = g.sheet('Weekly_Meetings').table().find((m) => m.MaHop);
  g.submit('F_KetLuan', {
    'Cuộc họp': hop.MaHop + ' – ' + hop.Session_Title,
    'Có mặt': 'TV06 – Thành viên mẫu 6, TV07 – Thành viên mẫu 7', 'Đến muộn': '', 'Vắng có phép': '',
    'Kết luận (mỗi dòng một kết luận)': '1. Thống nhất hiện trạng SCP',
    'Người cần xác nhận kết luận': 'TV06 – Thành viên mẫu 6, TV02 – Thành viên mẫu 2',
  });
}

test('AC-54 hourlyJob tự đưa email xác nhận + email cập nhật tuần vào hộp thư Outlook (đủ To/CC/tiêu đề/HTML, không lặp, không ra Public)', () => {
  const g = boot('2026-12-09T09:00:00+07:00'); // thứ Tư
  hopKetLuan(g);
  g.ctx.hourlyJob();
  const rows = hopThu(g);
  const xnRows = rows.filter((r) => String(r.Ma).startsWith('XN-'));
  const phieu = rows.filter((r) => String(r.Ma).startsWith('PHIEU-2026-12-11-'));
  const coEmail = g.ctx.getComposerData().items.filter((it) => it.to).length;
  assert.ok(coEmail >= 1);
  assert.equal(xnRows.length, coEmail);
  assert.ok(phieu.length > 0);
  for (const r of rows) {
    assert.equal(r.TrangThai, 'Chờ tạo nháp');
    assert.match(String(r.To), /@/);
    assert.equal(r.Cc, 'scp.hub@sungroup.com.vn');
    assert.ok(r.Subject);
  }
  // Ảnh QR nhúng bị bỏ, link xác nhận vẫn còn
  assert.doesNotMatch(String(xnRows[0].BodyHtml), /data:image/);
  assert.match(String(xnRows[0].BodyHtml), /exec\?t=/);
  // Email tuần: link phiếu + War Room bấm được
  assert.match(String(phieu[0].BodyHtml), /<a href="https:\/\/script\.google\.com\/macros\/s\/TEST\/exec\?u=[0-9a-f]{32}">/);
  assert.match(String(phieu[0].BodyHtml), /<a href="https:\/\/arinnem\.github\.io\/scp-war-room\/dashboard\/\?sheet=/);
  // Chạy lại không tạo trùng; dòng đã tạo nháp không bị ghi đè
  g.ctx.set_(g.ctx.SH.HOP_THU, rows[0]._row || 2, { TrangThai: 'Đã tạo nháp' });
  g.ctx.hourlyJob();
  assert.equal(hopThu(g).length, rows.length);
  assert.equal(hopThu(g)[0].TrangThai, 'Đã tạo nháp');
  // Không lọt sang file Public
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((x) => [x['Khóa'], x['Giá trị']]));
  const pub = g.files[cfg.PUBLIC_SHEET_ID];
  assert.equal(pub.getSheetByName('HopThuOutlook'), null);
  assert.doesNotMatch(JSON.stringify(pub.getSheets().map((s) => s.rows)), /@example\.com|exec\?u=/);
});

test('AC-55 email cập nhật tuần chỉ tự vào hộp thư từ 08:00 thứ Hai đến trước hạn thứ Sáu; menu và nút báo cáo đưa vào ngay', () => {
  const tuan = (g) => hopThu(g).filter((r) => String(r.Ma).startsWith('PHIEU-')).length;
  let g = boot('2026-12-20T12:00:00+07:00'); // Chủ nhật
  g.ctx.hourlyJob(); assert.equal(tuan(g), 0);
  g = boot('2026-12-21T07:30:00+07:00'); // thứ Hai trước 08:00
  g.ctx.hourlyJob(); assert.equal(tuan(g), 0);
  g = boot('2026-12-21T08:30:00+07:00'); // thứ Hai sau 08:00
  g.ctx.hourlyJob(); assert.ok(tuan(g) > 0);
  assert.ok(hopThu(g).every((r) => String(r.Ma).startsWith('PHIEU-2026-12-25-') || String(r.Ma).startsWith('XN-')));
  g = boot('2026-12-25T15:00:00+07:00'); // thứ Sáu sau hạn: tuần này đã qua hạn
  g.ctx.hourlyJob(); assert.equal(tuan(g), 0);
  // Menu: đưa ngay (kể cả Chủ nhật)
  g = boot('2026-12-20T12:00:00+07:00');
  let msg = '';
  g.ctx.SpreadsheetApp.getUi = () => ({ alert: (m) => { msg = m; } });
  g.ctx.menuHopThuOutlook();
  assert.ok(tuan(g) > 0);
  assert.match(msg, /Drafts/);
  // Nút báo cáo: một bản nháp mỗi báo cáo mỗi ngày
  const mail = { to: 'a@example.com', cc: 'scp.hub@sungroup.com.vn', subject: '[SCP] Tin nhanh 20/12/2026', html: '<p>x</p><img src="data:image/gif;base64,AAA">' };
  assert.equal(g.ctx.hopThuBaoCao(mail).moi, 1);
  assert.equal(g.ctx.hopThuBaoCao(mail).moi, 0);
  const bc = hopThu(g).find((r) => String(r.Ma).startsWith('BC-'));
  assert.equal(bc.BodyHtml, '<p>x</p>');
  assert.throws(() => g.ctx.hopThuBaoCao({ subject: 'x' }), /người nhận/);
});

test('AC-56 dọn hộp thư: xóa dòng đã tạo nháp quá 14 ngày chỉ khi không còn dòng chờ', () => {
  const g = boot('2026-12-20T12:00:00+07:00');
  const old = new g.ctx.Date('2026-11-30T09:00:00+07:00');
  g.ctx.append_(g.ctx.SH.HOP_THU, [
    { Ma: 'A', To: 'a@example.com', Subject: 's', BodyHtml: 'b', TrangThai: 'Đã tạo nháp', TaoLuc: old },
    { Ma: 'B', To: 'b@example.com', Subject: 's', BodyHtml: 'b', TrangThai: 'Chờ tạo nháp', TaoLuc: old },
  ]);
  assert.equal(g.ctx.hopThuDon_(), 0);
  g.ctx.set_(g.ctx.SH.HOP_THU, 3, { TrangThai: 'Đã tạo nháp' });
  g.ctx.append_(g.ctx.SH.HOP_THU, [{ Ma: 'C', To: 'c@example.com', Subject: 's', BodyHtml: 'b', TrangThai: 'Đã tạo nháp', TaoLuc: new g.ctx.Date() }]);
  assert.equal(g.ctx.hopThuDon_(), 2);
  assert.deepEqual(hopThu(g).map((r) => r.Ma), ['C']);
});
