// Báo cáo tuần / báo cáo công việc của từng tiểu ban, gửi người phụ trách tiểu ban.
const test = require('node:test');
const assert = require('node:assert/strict');
const { load, unzipSim } = require('./gas-sim.js');
const R = require('../apps-script/Reports.js');

function boot(now) { const g = load({ now }); g.ctx.setup(); return g; }
const hopThu = (g) => g.sheet('HopThuOutlook').table();
function chonBaoCao(g, tb, ma) {
  const t = g.ctx.read_(g.ctx.SH.TIEU_BAN).find((x) => x['Mã TB'] === tb);
  g.ctx.set_(g.ctx.SH.TIEU_BAN, t._row, { 'Đầu mối cập nhật (Mã TV)': ma });
}
const cua = (g, loai, tb) => g.ctx.baoCaoTB_(loai).find((x) => x.ma === tb);

test('AC-90 báo cáo công việc tiểu ban: gửi Trưởng + người báo cáo, đổi được ở CauHinh; đủ việc của mọi người trong tiểu ban', () => {
  const g = boot('2026-12-09T09:00:00+07:00');
  chonBaoCao(g, 'TB-SH', 'TV09');
  let x = cua(g, 'congviec', 'TB-SH');
  assert.equal(x.mail.to, 'tv06@example.com; tv09@example.com');
  assert.equal(x.mail.cc, 'scp.hub@sungroup.com.vn');
  assert.match(x.mail.subject, /TB-SH – Báo cáo công việc và nhắc cập nhật – hạn 14:00 thứ Sáu 11\/12\/2026/);
  for (const s of ['1.1', '1.2', '2.1', '4.2', 'Thành viên mẫu 7', 'Thành viên mẫu 10', 'Quá hạn', 'Chưa cập nhật', '#capnhat']) assert.ok(x.mail.html.includes(s), 'thiếu ' + s);
  assert.ok(!x.mail.html.includes('Chốt yêu cầu &amp; Master data'), 'không lẫn việc của tiểu ban khác');
  assert.doesNotMatch(x.mail.html, /[0-9a-f]{32}/, 'không chứa mã cập nhật');
  g.ctx.setCfg_('NHAN_BAO_CAO_TIEU_BAN', 'Người báo cáo');
  assert.equal(cua(g, 'congviec', 'TB-SH').mail.to, 'tv09@example.com');
  assert.equal(cua(g, 'congviec', 'TB-DL').mail.to, 'tv04@example.com');
  g.ctx.setCfg_('NHAN_BAO_CAO_TIEU_BAN', 'Trưởng tiểu ban');
  assert.equal(cua(g, 'congviec', 'TB-SH').mail.to, 'tv06@example.com');
  // Tổ Thư ký mẫu không có Trưởng: báo rõ thay vì gửi nhầm
  assert.match(cua(g, 'congviec', 'TB-TK').loi, /chưa có người báo cáo hoặc Trưởng/);
});

test('AC-91 báo cáo tuần tiểu ban: việc xong, nội dung cập nhật, vướng mắc trong tuần; bỏ cập nhật tuần trước', () => {
  const g = boot('2026-12-04T09:00:00+07:00'); // thứ Sáu tuần trước
  g.ctx.ghiCapNhat_({ maTV: 'TV07', maDV: '1.2', pct: 10, viec: 'Việc tuần trước' });
  g.clock.set('2026-12-10T09:00:00+07:00');
  g.ctx.ghiCapNhat_({ maTV: 'TV07', maDV: '1.1', tt: 'Hoàn thành – gửi nghiệm thu', viec: 'Đã demo <xong>' });
  g.ctx.ghiCapNhat_({ maTV: 'TV10', maDV: '2.1', pct: 40, viec: 'Dự thảo kế hoạch', vuong: 'Cần TB-QT gửi luồng', rui: 'Đỏ' });
  const h = cua(g, 'tuan', 'TB-SH').mail;
  assert.match(h.subject, /TB-SH – Báo cáo tuần 07\/12\/2026 – 11\/12\/2026/);
  assert.match(h.html, /Hoàn thành trong tuần \(1\)/);
  assert.match(h.html, /Nội dung đã cập nhật trong tuần \(2\)/);
  assert.match(h.html, /Vướng mắc, đề xuất \(1\)/);
  assert.ok(h.html.includes('Đã demo &lt;xong&gt;') && h.html.includes('Cần TB-QT gửi luồng') && h.html.includes('1/4'));
  assert.ok(!h.html.includes('Việc tuần trước'));
});

test('AC-92 hộp thư: báo cáo công việc từ thứ Hai 08:00 đến hạn thứ Sáu, báo cáo tuần sau hạn; không lặp, không ra Public', () => {
  const dem = (g, p) => hopThu(g).filter((r) => String(r.Ma).startsWith(p)).length;
  let g = boot('2026-12-21T07:30:00+07:00');
  g.ctx.hourlyJob(); assert.equal(dem(g, 'TB'), 0);
  g.clock.set('2026-12-21T08:30:00+07:00'); g.ctx.hourlyJob();
  const n = dem(g, 'TBVIEC-2026-12-25-'); assert.ok(n >= 3); assert.equal(dem(g, 'TBTUAN-'), 0);
  g.clock.set('2026-12-22T08:30:00+07:00'); g.ctx.hourlyJob(); assert.equal(dem(g, 'TBVIEC-'), n);
  g.clock.set('2026-12-25T15:00:00+07:00'); g.ctx.hourlyJob();
  const m = dem(g, 'TBTUAN-2026-12-25-'); assert.ok(m >= 3); assert.equal(dem(g, 'TBVIEC-'), n);
  g.clock.set('2026-12-27T15:00:00+07:00'); g.ctx.hourlyJob(); assert.equal(dem(g, 'TBTUAN-'), m);
  const zip = g.ctx.baoCaoTBZip('tuan');
  assert.equal(unzipSim(Array.from(Buffer.from(zip.b64, 'base64'))).length, zip.n);
});

test('AC-93 tiểu ban rất nhiều đầu việc: email vẫn dưới giới hạn ô Sheet, HTML không bị cắt, việc quá hạn đứng đầu', () => {
  const viec = Array.from({ length: 200 }, (_, i) => ({ wbs: '9.' + i, ten: 'Đầu việc rất dài '.repeat(12) + i, han: i === 199 ? '2026-12-01' : '2027-03-01', pct: 5, ttCu: 'Đang làm', nguoi: ['Người ' + (i % 30)], rui: '', buoc: '', daCapNhat: false }));
  const d = { cfg: { hopThuChung: 'a@b.vn', dashboardUrl: 'https://x.vn/' }, tb: { ma: 'TB-X', ten: 'X' }, nhan: [{ hoTen: 'A', email: 'a@x.vn' }], hanTxt: 'h', capNhatUrl: '', tong: { soViec: 200, hoanThanh: 0, pct: 5 }, viec, xong: [], capNhat: [], choXN: [], lich: [] };
  for (const f of [R.congViecTB, R.tuanTB]) {
    const h = f(d, new Date('2026-12-23T09:00:00+07:00')).html;
    assert.ok(h.length <= 45000, String(h.length)); assert.match(h, /dòng khác/); assert.match(h, /<\/div>$/);
  }
  const h = R.congViecTB(d, new Date('2026-12-23T09:00:00+07:00')).html;
  assert.ok(h.indexOf('9.199') > 0 && h.indexOf('9.199') < h.indexOf('9.0<'));
});
