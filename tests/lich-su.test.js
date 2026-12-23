// Lịch sử cập nhật của từng đầu việc (cnLichSu) và lời chào email gửi cả tiểu ban.
const test = require('node:test');
const assert = require('node:assert/strict');
const { load } = require('./gas-sim.js');
const R = require('../apps-script/Reports.js');

function boot(now) { const g = load({ now: now || '2026-12-09T09:00:00+07:00' }); g.ctx.setup(); return g; }
const goi = (g, b) => JSON.parse(g.ctx.doPost({ parameter: {}, postData: { contents: JSON.stringify(Object.assign({ action: 'cnLichSu' }, b)) } }).getContent());
const viec = (r, wbs) => r.rows.find((x) => x.wbs === wbs);
const doiTen = (g, ma, ten) => { const t = g.ctx.read_(g.ctx.SH.TIEU_BAN).find((x) => x['Mã TB'] === ma); g.ctx.set_(g.ctx.SH.TIEU_BAN, t._row, { 'Tên tiểu ban': ten }); };

test('LS-1 tên gọi tiểu ban: chỉ thêm "Tiểu ban" khi tên chưa có', () => {
  assert.equal(R.tenTB('Trình phê duyệt đầu tư'), 'Tiểu ban Trình phê duyệt đầu tư');
  assert.equal(R.tenTB('Tổ chức thi công'), 'Tiểu ban Tổ chức thi công');
  for (const s of ['Tiểu ban Số hóa', 'TIỂU BAN SỐ HÓA', 'Tổ Thư ký dự án SCP', 'Ban Triển khai dự án']) assert.equal(R.tenTB(s), s);
});

test('LS-2 email gửi tiểu ban chào theo tên tiểu ban, không nêu tên người nhận; người nhận giữ nguyên', () => {
  const g = boot();
  const cua = () => g.ctx.baoCaoTB_('congviec').find((x) => x.ma === 'TB-SH').mail;
  const truong = g.ctx.read_(g.ctx.SH.THANH_VIEN).find((m) => m['Mã TV'] === 'TV06')['Họ tên'];
  const kiem = (ten) => {
    const m = cua(), k = g.ctx.tbEmailMa_('TB-SH');
    assert.ok(m.html.includes('<p>Kính gửi anh/chị ' + ten + ',</p>'));
    assert.ok(k.body.startsWith('Kính gửi anh/chị ' + ten + ',\n\nAnh/chị là Trưởng hoặc người báo cáo của ' + ten + ' (TB-SH).'));
    assert.ok(!k.body.includes(truong));
    assert.ok(!m.html.slice(0, m.html.indexOf('</p>')).includes(truong));
    assert.match(m.to, /tv06@example\.com/); assert.match(k.to, /tv06@example\.com/);
  };
  kiem('Tiểu ban Số hóa');
  doiTen(g, 'TB-SH', 'Công nghệ và số hóa');
  kiem('Tiểu ban Công nghệ và số hóa');
});

test('LS-3 lịch sử theo mã tiểu ban: 20% → 40%, ô % trống, đầu việc đã Hoàn thành, không lẫn tiểu ban khác', () => {
  const g = boot('2026-12-04T09:00:00+07:00'), k = g.ctx.tbTokens_()['TB-SH'];
  g.ctx.ghiCapNhat_({ maTV: 'TV10', maDV: '2.1', tt: 'Đang làm', pct: 20, viec: 'Khảo sát', dongGop: 'BÍ MẬT ĐÓNG GÓP' });
  g.clock.set('2026-12-08T09:00:00+07:00');
  g.ctx.ghiCapNhat_({ maTV: 'TV10', maDV: '2.1', viec: 'Họp nhóm' });
  g.clock.set('2026-12-10T10:30:00+07:00');
  g.ctx.ghiCapNhat_({ maTV: 'TV99', maDV: '2.1', pct: 40, viec: 'Dự thảo', buoc: 'Trình duyệt', vuong: 'Thiếu dữ liệu', rui: 'Vàng', ngay: '2026-12-20', link: 'https://x.vn/a' });
  g.ctx.ghiCapNhat_({ maTV: 'TV07', maDV: '1.1', tt: 'Hoàn thành – gửi nghiệm thu' });
  g.ctx.ghiCapNhat_({ maTV: 'TV05', maDV: '1.3', pct: 5, viec: 'Việc của tiểu ban khác' });
  const r = goi(g, { k });
  assert.equal(r.ok, true);
  const v = viec(r, '2.1');
  assert.equal(v.pct, 40);
  assert.deepEqual(v.ls.map((x) => [x.pct, x.pctTruoc]), [[40, 20], ['', 20], [20, '']]);
  assert.deepEqual(v.ls[0], { t: new Date('2026-12-10T10:30:00+07:00').getTime(), luc: '10:30 10/12/2026', nguoi: 'TV99', tt: '', pct: 40, pctTruoc: 20,
    viec: 'Dự thảo', buoc: 'Trình duyệt', vuong: 'Thiếu dữ liệu', rui: 'Vàng', ngay: '2026-12-20', link: 'https://x.vn/a' });
  assert.equal(v.ls[2].nguoi, 'Thành viên mẫu 10');
  assert.equal(viec(r, '1.1').tt, 'Hoàn thành');
  assert.equal(viec(r, '1.1').ls[0].pct, 100);
  assert.deepEqual(viec(r, '1.2').ls, []);
  const tb = {}; g.ctx.read_(g.ctx.SH.GANTT_DB).forEach((x) => { tb[x.WBS] = x.MaTB; });
  assert.ok(r.rows.every((x) => tb[x.wbs] === 'TB-SH'));
  assert.doesNotMatch(JSON.stringify(r), /BÍ MẬT|Việc của tiểu ban khác|@example\.com|[0-9a-f]{32}/);
});

test('LS-4 link cá nhân chỉ thấy đầu việc của mình, kể cả đã xong; mã sai bị từ chối', () => {
  const g = boot(), u = g.ctx.phieuTokens_().TV07;
  g.ctx.ghiCapNhat_({ maTV: 'TV07', maDV: '1.1', tt: 'Hoàn thành' });
  const r = goi(g, { u });
  assert.deepEqual(r.rows.map((x) => x.wbs).sort(), ['1.1', '1.2']);
  for (const b of [{}, { k: 'f'.repeat(32) }, { u: 'f'.repeat(32) }, { k: u }]) {
    const x = goi(g, b); assert.equal(x.ok, false); assert.equal(x.rows, undefined); assert.match(x.error, /không đúng|không hợp lệ/);
  }
});

test('LS-5 ô % định dạng phần trăm, ngày dạng chữ, chữ không phải số; giữ 60 lần gần nhất', () => {
  const g = boot(), k = g.ctx.tbTokens_()['TB-SH'], C = g.ctx.SH.CAP_NHAT;
  g.ctx.append_(C, [
    { 'Thời điểm': '05/12/2026 08:15', 'Mã TV': 'TV10', 'Mã ĐV': '2.1', '% hoàn thành': '30%' },
    { 'Thời điểm': '2026-12-06', 'Mã TV': 'TV10', 'Mã ĐV': '2.1', '% hoàn thành': 0.4 },
    { 'Thời điểm': new Date('2026-12-07T08:00:00+07:00'), 'Mã TV': 'TV10', 'Mã ĐV': '2.1', '% hoàn thành': 'gần xong' },
    { 'Thời điểm': 'không rõ', 'Mã TV': 'TV10', 'Mã ĐV': '2.1', '% hoàn thành': 90 },
  ]);
  g.ctx.sheet_(C).getRange(3, C.head.indexOf('% hoàn thành') + 1).setNumberFormat('0%');
  const v = viec(goi(g, { k }), '2.1');
  assert.deepEqual(v.ls.map((x) => [x.pct, x.pctTruoc]), [['', 40], [40, 30], [30, '']]);
  assert.equal(v.ls[2].luc, '08:15 05/12/2026');
  assert.equal(v.cat, undefined);
  g.ctx.append_(C, Array.from({ length: 65 }, (_, i) => ({ 'Thời điểm': new Date(Date.parse('2026-12-08T00:00:00+07:00') + i * 60000), 'Mã TV': 'TV10', 'Mã ĐV': '2.1', '% hoàn thành': i })));
  const w = viec(goi(g, { k }), '2.1');
  assert.equal(w.ls.length, 60); assert.equal(w.cat, true);
  assert.equal(w.ls[0].pct, 64); assert.deepEqual([w.ls[59].pct, w.ls[59].pctTruoc], [5, 4]);
});
