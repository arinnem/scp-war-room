// Hộp thư Outlook: mọi email cần gửi được ghi vào tab HopThuOutlook, rồi tải về thành bản nháp .eml mở bằng Outlook.
const test = require('node:test');
const assert = require('node:assert/strict');
const { load, unzipSim } = require('./gas-sim.js');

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
  let dlg = null;
  g.ctx.SpreadsheetApp.getUi = () => ({ showModalDialog: (h, t) => { dlg = { h, t }; } });
  g.ctx.menuHopThuOutlook();
  assert.ok(tuan(g) > 0);
  assert.equal(dlg.h.name, 'HopThuEml');
  assert.match(dlg.t, /\.eml/);
  // Nút báo cáo: trả file .eml ngay; một dòng mỗi báo cáo mỗi ngày, đánh dấu đã tạo nháp
  const mail = { to: 'a@example.com', cc: 'scp.hub@sungroup.com.vn', subject: '[SCP] Tin nhanh 20/12/2026', html: '<p>x</p><img src="data:image/gif;base64,AAA">' };
  const r1 = g.ctx.hopThuBaoCao(mail);
  assert.equal(r1.moi, 1);
  assert.equal(r1.ten, 'SCP Tin nhanh 20 12 2026.eml');
  assert.match(Buffer.from(r1.b64, 'base64').toString('utf8'), /^X-Unsent: 1\r\nTo: a@example\.com\r\nCc: scp\.hub@sungroup\.com\.vn\r\n/);
  assert.equal(g.ctx.hopThuBaoCao(mail).moi, 0);
  const bc = hopThu(g).find((r) => String(r.Ma).startsWith('BC-'));
  assert.equal(bc.BodyHtml, '<p>x</p>');
  assert.equal(bc.TrangThai, 'Đã tạo nháp');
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

/** Giải mã một file .eml do hệ thống tạo: tiêu đề (RFC 2047) + nội dung HTML (base64). */
function docEml(eml) {
  const [head, body] = eml.split('\r\n\r\n');
  const h = {};
  head.replace(/\r\n /g, ' ').split('\r\n').forEach((l) => { const i = l.indexOf(': '); h[l.slice(0, i)] = l.slice(i + 2); });
  const subject = h.Subject.replace(/=\?UTF-8\?B\?([^?]*)\?=\s?/g, (_, b) => Buffer.from(b, 'base64').toString('utf8'));
  return { h, subject, html: Buffer.from(body.replace(/\r\n/g, ''), 'base64').toString('utf8'), lines: eml.split('\r\n') };
}

test('AC-57 bản nháp .eml: Outlook mở như email mới (X-Unsent), đủ To/CC/tiêu đề có dấu/HTML có link; tải từng email, tải .zip, đưa về chờ', () => {
  const g = boot('2026-12-21T09:00:00+07:00'); // thứ Hai
  hopKetLuan(g);
  g.ctx.hourlyJob();
  const ds = g.ctx.hopThuDanhSach();
  assert.ok(ds.cho.length >= 2);
  assert.equal(ds.daTai.length, 0);
  // Tên file không dấu, không ký tự lạ, không trùng
  const ten = ds.cho.map((x) => x.ten);
  assert.equal(new Set(ten.map((t) => t.toLowerCase())).size, ten.length);
  for (const t of ten) assert.match(t, /^[A-Za-z0-9 _.()-]+\.eml$/);
  // Một email cập nhật tuần
  const p = ds.cho.find((x) => x.ma.startsWith('PHIEU-'));
  const r = g.ctx.hopThuTaiEml(p.row, p.ma);
  const eml = Buffer.from(r.b64, 'base64').toString('utf8');
  const e = docEml(eml);
  assert.equal(e.lines[0], 'X-Unsent: 1');
  assert.match(e.h.To, /^[^,\s]+@example\.com$/);
  assert.equal(e.h.Cc, 'scp.hub@sungroup.com.vn');
  assert.match(e.h['Content-Type'], /text\/html; charset="utf-8"/);
  assert.equal(e.h['Content-Transfer-Encoding'], 'base64');
  assert.equal(e.subject, p.subject);
  assert.match(e.subject, /[ạảấầẩẫậắằẳẵặẹẻẽếềểễệịọỏốồổỗộớờởỡợụủứừửữựỳỵỷỹđ]/i);
  assert.ok(e.lines.every((l) => l.length <= 998));
  assert.ok(e.h.Subject.split(/\s+/).every((w) => w.length <= 75));
  assert.match(e.html, /<a href="https:\/\/script\.google\.com\/macros\/s\/TEST\/exec\?u=[0-9a-f]{32}">/);
  // Đã tải → "Đã tạo nháp"; tải lại vẫn được; đưa về chờ
  const row = () => hopThu(g).find((x) => x.Ma === p.ma);
  assert.equal(row().TrangThai, 'Đã tạo nháp');
  assert.ok(row().NhapLuc);
  assert.equal(g.ctx.hopThuDanhSach().daTai[0].ma, p.ma);
  assert.ok(g.ctx.hopThuTaiEml(p.row, p.ma).b64);
  g.ctx.hopThuTaiLai(p.row, p.ma);
  assert.equal(row().TrangThai, 'Chờ tạo nháp');
  // Sai mã dòng (tab vừa bị sửa) → báo lỗi, không tải nhầm email của người khác
  assert.throws(() => g.ctx.hopThuTaiEml(p.row, 'MA-KHAC'), /vừa thay đổi/);
  // Tải tất cả: một file .zip, mỗi email một .eml, rồi không còn email chờ
  const n = g.ctx.hopThuDanhSach().cho.length;
  const z = g.ctx.hopThuTaiZip();
  assert.equal(z.n, n);
  assert.match(z.ten, /^Ban nhap Outlook 2026-12-21 0900\.zip$/);
  const files = unzipSim(Array.from(Buffer.from(z.b64, 'base64')));
  assert.equal(files.length, n);
  for (const f of files) {
    assert.match(f.getName(), /\.eml$/);
    const x = docEml(f.getDataAsString());
    assert.equal(x.lines[0], 'X-Unsent: 1');
    assert.match(x.h.To, /@/);
  }
  assert.equal(g.ctx.hopThuDanhSach().cho.length, 0);
  assert.equal(g.ctx.hopThuTaiZip().n, 0);
});

test('AC-58 .eml: địa chỉ lạ bị bỏ, thiếu người nhận thì báo lỗi; tiêu đề không dấu giữ nguyên', () => {
  const g = boot('2026-12-21T09:00:00+07:00');
  const e = docEml(g.ctx.emlTuEmail_({ to: 'a@example.com; b@example.com\nkhong-hop-le', cc: '', subject: 'Plain subject', html: '<p>Xin chào</p>' }));
  assert.equal(e.h.To, 'a@example.com, b@example.com');
  assert.equal(e.h.Cc, undefined);
  assert.equal(e.h.Subject, 'Plain subject');
  assert.match(e.html, /<p>Xin chào<\/p>/);
  assert.throws(() => g.ctx.emlTuEmail_({ to: 'khong-hop-le', subject: 'x' }), /người nhận/);
  assert.equal(g.ctx.tenFileEml_('M', 'Đề xuất: Họp G1/G2?'), 'De xuat Hop G1 G2.eml');
});
