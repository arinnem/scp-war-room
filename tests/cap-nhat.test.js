// Bảng "Cập nhật tiến độ" trong War Room: nhập trực tiếp hoặc Excel, bằng link cá nhân hoặc mã tiểu ban (doPost JSON).
const test = require('node:test');
const assert = require('node:assert/strict');
const { load } = require('./gas-sim.js');
const CapNhat = require('../dashboard/cap-nhat.js');

function boot() {
  const g = load({ now: '2026-12-09T09:00:00+07:00' });
  g.ctx.setup();
  return g;
}
const goi = (g, body) => JSON.parse(g.ctx.doPost({ parameter: {}, postData: { contents: JSON.stringify(body) } }).getContent());
const row = (g, wbs) => g.ctx.read_(g.ctx.SH.GANTT_DB).find((r) => String(r.WBS) === wbs);
const tbSH = (g) => {
  const t = g.ctx.read_(g.ctx.SH.TIEU_BAN).find((x) => x['Mã TB'] === 'TB-SH');
  g.ctx.set_(g.ctx.SH.TIEU_BAN, t._row, { 'Đầu mối cập nhật (Mã TV)': 'TV09' });
  return g.ctx.tbTokens_()['TB-SH'];
};

test('CN-1 link cá nhân: mở danh sách, nhập trực tiếp đủ 8 ô, ghi như phiếu Excel; việc của người khác bị bỏ qua', () => {
  const g = boot(), u = g.ctx.phieuTokens_().TV07;
  const m = goi(g, { action: 'cnMo', u });
  assert.equal(m.ok, true);
  assert.equal(m.loai, 'canhan');
  assert.deepEqual(m.rows.map((r) => r.wbs), ['1.1', '1.2']);
  assert.ok(!('capNhatLuc' in m.rows[0]));
  g.clock.set('2026-12-09T09:05:00+07:00');
  const r = goi(g, { action: 'cnLuu', u, moc: m.moc, rows: [
    { wbs: '1.1', tt: 'Đang làm', pct: 55, viec: 'Xong khảo sát', buoc: 'Demo', ngay: '2026-12-17', rui: 'Vàng', vuong: 'Cần dữ liệu', link: 'https://example.com/a' },
    { wbs: '1.2', tt: 'Hoàn thành – gửi nghiệm thu' }, { wbs: '3.1', pct: 10 }] });
  assert.deepEqual(r.capNhat, ['1.1', '1.2']);
  assert.match(r.boQua[0], /^3\.1: không thuộc/);
  const a = row(g, '1.1');
  assert.deepEqual([a.TrangThai, Number(a.Pct_HoanThanh), a.BuocTiepTheo, a.NgayDuKienXong, a.MucRuiRo, a.Link_SanPham], ['Đang làm', 55, 'Demo', '2026-12-17', 'Vàng', 'https://example.com/a']);
  assert.deepEqual([row(g, '1.2').TrangThai, Number(row(g, '1.2').Pct_HoanThanh)], ['Hoàn thành', 100]);
  const log = g.sheet('CapNhatNgay').table();
  assert.equal(log[log.length - 2]['Vướng mắc'], 'Cần dữ liệu');
  // Gửi lại đúng yêu cầu cũ (mất mạng rồi bấm lại): không ghi lần hai
  const lai = goi(g, { action: 'cnLuu', u, moc: m.moc, rows: [{ wbs: '1.1', viec: 'Xong khảo sát' }] });
  assert.deepEqual(lai.capNhat, []);
  assert.match(lai.boQua[0], /đã có cập nhật lúc 09:05/);
});

test('CN-2 mã tiểu ban: cần đúng mã và người nộp hợp lệ; không ghi đè cập nhật mới hơn', () => {
  const g = boot(), k = tbSH(g);
  const m = goi(g, { action: 'cnMo', k });
  assert.equal(m.loai, 'tieuban');
  assert.ok(m.nguoi.some((n) => n.ma === 'TV09'));
  assert.doesNotMatch(JSON.stringify(m), /@/, 'không trả email');
  const [w0, w1] = m.rows.map((r) => r.wbs);
  g.clock.set('2026-12-09T10:00:00+07:00');
  g.ctx.ghiCapNhat_({ maTV: 'TV07', maDV: w1, pct: 70 });
  g.clock.set('2026-12-09T11:00:00+07:00');
  const rows = [{ wbs: w0, pct: 40 }, { wbs: w1, pct: 20 }];
  assert.match(goi(g, { action: 'cnLuu', k, maTV: 'TV07', moc: m.moc, rows }).error, /chọn tên người nộp/);
  assert.match(goi(g, { action: 'cnLuu', k: '0'.repeat(32), maTV: 'TV09', moc: m.moc, rows }).error, /không đúng/);
  const r = goi(g, { action: 'cnLuu', k, maTV: 'TV09', moc: m.moc, rows });
  assert.deepEqual(r.capNhat, [w0]);
  assert.equal(Number(row(g, w1).Pct_HoanThanh), 70);
});

test('CN-3 Excel qua cùng đường: tải và nộp phiếu đều cần mã', () => {
  const g = boot(), u = g.ctx.phieuTokens_().TV07, k = tbSH(g);
  const khong = goi(g, { action: 'cnTai', maTB: 'TB-SH' });
  assert.deepEqual([khong.ok, khong.b64], [false, undefined]);
  assert.match(khong.error, /Cần nhập Mã cập nhật tiểu ban/);
  assert.match(goi(g, { action: 'cnTai', k: '0'.repeat(32), maTB: 'TB-SH' }).error, /không đúng/);
  assert.equal(goi(g, { action: 'cnTai', u: '0'.repeat(32) }).ok, false);
  assert.match(goi(g, { action: 'cnTai', k, maTB: 'TB-SH' }).name, /^PhieuTieuBan_TB-SH_/);
  const p = goi(g, { action: 'cnTai', u });
  assert.match(p.name, /^PhieuCapNhat_TV07_/);
  assert.equal(goi(g, { action: 'cnNop', u, b64: p.b64 }).khongDoi, 2);
  assert.match(goi(g, { action: 'cnNop', k, maTV: 'TV09', b64: p.b64 }).error, /không phải phiếu tiểu ban/);
});

test('CN-4 máy chủ từ chối yêu cầu thiếu mã, thiếu mốc, rỗng; ô sai bị bỏ qua; chữ dạng công thức giữ nguyên là chữ', () => {
  const g = boot(), u = g.ctx.phieuTokens_().TV07, moc = Date.now() * 2;
  for (const a of ['cnMo', 'cnLuu', 'cnTai', 'cnNop']) assert.equal(goi(g, { action: a, moc, rows: [{ wbs: '1.1', pct: 1 }] }).ok, false, a);
  assert.match(goi(g, { action: 'cnLuu', u, rows: [{ wbs: '1.1', pct: 1 }] }).error, /thời điểm/);
  assert.match(goi(g, { action: 'cnLuu', u, moc, rows: [] }).error, /Chưa có đầu việc/);
  assert.equal(goi(g, { action: 'toString' }).ok, false);
  const p = g.ctx.phieuTuNhap_([{ wbs: '1.1', tt: 'Lạ', pct: 'abc', rui: 'Tím', ngay: '99/99/2026', buoc: '=IMPORTXML("x")', viec: '- mục 1' }], moc, '');
  assert.equal(p.loi.length, 4);
  assert.equal(p.rows[0].buoc, '\'=IMPORTXML("x")');
  assert.equal(p.rows[0].viec, '- mục 1');
});

test('CN-5 phía trang: đọc link, chỉ gửi ô đã đổi, ô trống giữ nguyên, kiểm tra % và link', () => {
  const ma = 'a'.repeat(32);
  assert.deepEqual(CapNhat.docHash('#phieu=' + ma), { mo: true, u: ma, sai: false });
  assert.equal(CapNhat.docHash('#phieu=abc').sai, true);
  assert.equal(CapNhat.docHash('#tieuban'), null);
  const goc = { wbs: '1.1', tt: 'Đang làm', pct: 30, buoc: 'A', ngay: '', rui: '', link: '' };
  assert.equal(CapNhat.thayDoi(goc, { pct: '30', buoc: '', tt: 'Đang làm' }), null);
  assert.deepEqual(CapNhat.thayDoi(goc, { pct: '0', viec: ' x ' }), { wbs: '1.1', pct: 0, viec: 'x' });
  assert.match(CapNhat.loiDong({ wbs: '1', pct: 120 }), /0 đến 100/);
  assert.match(CapNhat.loiDong({ wbs: '1', link: 'javascript:1' }), /http/);
  assert.equal(CapNhat.loiDong({ wbs: '1', pct: 100 }), '');
});

test('CN-N1 bản nháp: giữ dòng còn khác hệ thống, bỏ dòng đã trùng, báo dòng không còn trong danh sách', () => {
  const rows = [{ wbs: '1.1', pct: 30, buoc: 'A' }, { wbs: '1.2', pct: 50 }];
  const g = CapNhat.napNhap(rows, { nhap: { '1.1': { pct: '45' }, '1.2': { pct: '50' }, '9.9': { pct: '1' } }, moc: { '1.1': 111, '1.2': 111 }, canh: { '1.1': true } });
  assert.deepEqual(g, { nhap: { '1.1': { pct: '45' } }, moc: { '1.1': 111 }, canh: { '1.1': true }, mat: ['9.9'] });
  assert.deepEqual(CapNhat.napNhap(rows, undefined), { nhap: {}, moc: {}, canh: {}, mat: [] });
});

test('CN-N2 nhận ra dòng máy chủ không ghi vì có cập nhật mới hơn, theo đúng câu báo của máy chủ', () => {
  const g = boot(), k = tbSH(g), m = goi(g, { action: 'cnMo', k }), w = m.rows[0].wbs;
  g.clock.set('2026-12-09T10:00:00+07:00');
  g.ctx.ghiCapNhat_({ maTV: 'TV07', maDV: w, pct: 70 });
  const r = goi(g, { action: 'cnLuu', k, maTV: 'TV09', moc: m.moc, rows: [{ wbs: w, pct: 20 }, { wbs: '9.9', pct: 1 }] });
  assert.deepEqual(CapNhat.dongBiVuot(r.boQua), [w]);
});

test('CN-L1 lịch sử: câu thay đổi %, nhận ra % sửa ngoài bảng cập nhật, tách việc chưa có cập nhật khi tìm', () => {
  const d = CapNhat.doiPct;
  assert.equal(d({ pct: 40, pctTruoc: 20 }), '20% → 40%');
  assert.equal(d({ pct: 40, pctTruoc: '' }), '40%');
  assert.equal(d({ pct: 20, pctTruoc: 0 }), '0% → 20%');
  assert.equal(d({ pct: 40, pctTruoc: 40 }), 'Giữ nguyên 40%');
  assert.equal(d({ pct: '', pctTruoc: 40 }), 'Không đổi %');
  assert.equal(CapNhat.pctLech({ pct: 60, ls: [{ pct: '' }, { pct: 40 }, { pct: 20 }] }), 40);
  assert.equal(CapNhat.pctLech({ pct: '', ls: [{ pct: 0 }] }), null);
  assert.equal(CapNhat.pctLech({ pct: 40, ls: [{ pct: 40 }] }), null);
  assert.equal(CapNhat.pctLech({ pct: 40, ls: [{ pct: '' }] }), null, 'chưa ghi % lần nào thì không so sánh');
  const rows = [{ wbs: '1.1', ten: 'Khảo sát', ls: [{ pct: 1 }] }, { wbs: '1.2', ten: 'Khảo nghiệm', ls: [] }, { wbs: '2.1', ten: 'Demo', ls: [{ pct: 1 }] }];
  const c = CapNhat.chiaLichSu(rows, ' KHẢO ');
  assert.deepEqual([c.co.map((r) => r.wbs), c.chua.map((r) => r.wbs)], [['1.1'], ['1.2']]);
  assert.equal(CapNhat.chiaLichSu(rows, '').co.length, 2);
});
