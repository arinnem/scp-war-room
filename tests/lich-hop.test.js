// Quản lý lịch họp trên War Room: quyền, thêm / sửa / xóa / khôi phục, chống ghi đè, không lộ dữ liệu cá nhân ra Public.
const test = require('node:test');
const assert = require('node:assert/strict');
const { load } = require('./gas-sim.js');
const L = require('../dashboard/lich-hop.js');

function boot() { const g = load({ now: '2026-12-23T09:00:00+07:00' }); g.ctx.setup(); g.ma = g.ctx.tbTokens_(); g.u = g.ctx.phieuTokens_(); return g; }
const goi = (g, action, b) => JSON.parse(g.ctx.doPost({ parameter: {}, postData: { contents: JSON.stringify(Object.assign({ action }, b)) } }).getContent());
const lich = (g) => g.ctx.read_(g.ctx.SH.WEEKLY_MEETINGS);
const pub = (g) => g.files[g.ctx.cfg_()['PUBLIC_SHEET_ID']].getSheetByName('P_Weekly_Meetings').table();
const MOI = { tieuDe: 'Họp chốt demo', maTB: 'TB-SH', ngay: '2026-12-24', gio: '09:00', gioKT: '10:00', loai: 'Họp', diaDiem: 'P.301', mucTieu: 'Chốt phạm vi' };
const tim = (r, t) => r.hop.find((h) => h.tieuDe === t);

test('AC-94 quyền: cần mã đúng; tiểu ban chỉ sửa lịch của mình; Tổ Thư ký sửa mọi lịch; thành viên thường không sửa được', () => {
  const g = boot();
  assert.equal(goi(g, 'lhMo', {}).ok, false);
  assert.match(goi(g, 'lhLuu', { k: '0'.repeat(32), hop: MOI }).error, /không đúng/);
  const sh = goi(g, 'lhMo', { k: g.ma['TB-SH'] });
  assert.ok(sh.ok && !sh.toanBo && sh.hop.length && sh.hop.every((h) => h.maTB === 'TB-SH'));
  assert.doesNotMatch(JSON.stringify(sh), /@example\.com|[0-9a-f]{32}/);
  assert.equal(goi(g, 'lhMo', { u: g.u.TV06 }).ok, true); // Trưởng
  assert.match(goi(g, 'lhMo', { u: g.u.TV07 }).error, /chưa có quyền/);
  const tk = goi(g, 'lhMo', { u: g.u.TV09 });
  assert.ok(tk.toanBo && new Set(tk.hop.map((h) => h.maTB)).size > 1);
  assert.equal(goi(g, 'lhMo', { k: g.ma['TB-TK'] }).toanBo, true);
  // không sửa, xóa, hay chuyển lịch sang tiểu ban khác
  const cuaQT = tk.hop.find((h) => h.maTB === 'TB-QT');
  assert.match(goi(g, 'lhXoa', { k: g.ma['TB-SH'], hop: cuaQT }).error, /tiểu ban khác/);
  assert.match(goi(g, 'lhLuu', { k: g.ma['TB-SH'], hop: Object.assign({}, cuaQT, { maTB: 'TB-SH' }) }).error, /tiểu ban khác/);
  assert.match(goi(g, 'lhLuu', { k: g.ma['TB-SH'], hop: Object.assign({}, MOI, { maTB: 'TB-QT' }) }).error, /chủ trì/);
});

test('AC-95 thêm, sửa, xóa, khôi phục: ghi Sheet, cập nhật Public ngay, thành phần mời không ra Public', () => {
  const g = boot(), k = g.ma['TB-SH'];
  let r = goi(g, 'lhLuu', { k, hop: MOI });
  assert.ok(r.ok, r.error); assert.match(r.bao, /Đã thêm/);
  let h = lich(g).find((x) => x.Session_Title === MOI.tieuDe);
  assert.equal(h.MaHop, 'H-20261224-01'); assert.equal(h.Time_Label, 'T5 · 24/12 (09:00)'); assert.equal(h.ThanhPhan_MaTV, 'TV06, TV07, TV10'); assert.equal(h.TrangThai_Hop, 'Dự kiến');
  assert.ok(pub(g).some((x) => x.Session_Title === MOI.tieuDe && x.Ngay === '2026-12-24'));
  assert.doesNotMatch(JSON.stringify(pub(g)), /TV0\d/);
  assert.match(goi(g, 'lhLuu', { k, hop: MOI }).error, /Đã có mục lịch/);

  const cu = tim(r, MOI.tieuDe);
  r = goi(g, 'lhLuu', { k, hop: Object.assign({}, cu, { ngay: '2026-12-25', gio: '14:00', gioKT: '', thanhPhan: ['TV06', 'TV02', 'TV99'] }) });
  assert.ok(r.ok, r.error);
  h = lich(g).find((x) => x.Session_Title === MOI.tieuDe);
  assert.equal(h.MaHop, 'H-20261224-01'); assert.equal(g.ctx.ymdCell_(h.Ngay), '2026-12-25'); assert.equal(h.ThanhPhan_MaTV, 'TV06, TV02'); assert.equal(h.Time_Label, 'T6 · 25/12 (14:00)');
  // bản cũ của người khác không ghi đè được
  assert.match(goi(g, 'lhLuu', { k, hop: Object.assign({}, cu, { tieuDe: 'x' }) }).error, /người khác thay đổi/);
  assert.match(goi(g, 'lhXoa', { k, hop: cu }).error, /người khác thay đổi/);
  // mã họp không cấp trùng dù cuộc họp trước đã dời ngày; Form đăng ký cũng vậy
  goi(g, 'lhLuu', { k, hop: Object.assign({}, MOI, { tieuDe: 'Họp 2' }) });
  g.submit('F_LichTuan', { 'Tiểu ban': 'TB-SH – Tiểu ban Số hóa', 'Ngày': '2026-12-24', 'Giờ (HH:mm)': '16:00', 'Nội dung': 'Họp 3', 'Loại': 'Họp', 'Địa điểm / Link': '' });
  const ma = lich(g).map((x) => x.MaHop).filter(Boolean);
  assert.equal(new Set(ma).size, ma.length); assert.ok(ma.includes('H-20261224-03'));

  r = goi(g, 'lhXoa', { k, hop: tim(r, MOI.tieuDe) });
  assert.ok(r.ok, r.error); assert.equal(tim(r, MOI.tieuDe).trangThai, 'Hủy');
  assert.ok(!pub(g).some((x) => x.Session_Title === MOI.tieuDe));
  assert.match(goi(g, 'lhLuu', { k, hop: tim(r, MOI.tieuDe) }).error, /đã bị xóa/);
  r = goi(g, 'lhKhoiPhuc', { k, hop: tim(r, MOI.tieuDe) });
  assert.equal(tim(r, MOI.tieuDe).trangThai, 'Dự kiến');
  assert.ok(pub(g).some((x) => x.Session_Title === MOI.tieuDe));
});

test('AC-96 kiểm tra dữ liệu ở máy chủ; cuộc họp có biên bản không xóa hay đổi loại; mục không phải Họp không có mã họp', () => {
  const g = boot(), k = g.ma['TB-SH'], sai = (o) => goi(g, 'lhLuu', { k, hop: Object.assign({}, MOI, o) }).error;
  assert.match(sai({ tieuDe: ' ' }), /nội dung/); assert.match(sai({ ngay: '2026-13-40' }), /ngày/); assert.match(sai({ gio: '25:00' }), /giờ bắt đầu/);
  assert.match(sai({ gioKT: '08:00' }), /kết thúc/); assert.match(sai({ loai: 'Khác' }), /loại/);
  let r = goi(g, 'lhLuu', { k, hop: Object.assign({}, MOI, { tieuDe: '=HYPERLINK("x")', loai: 'Làm việc' }) });
  const h = lich(g).find((x) => /HYPERLINK/.test(x.Session_Title));
  assert.equal(h.Session_Title[0], "'"); assert.equal(h.MaHop, ''); assert.equal(h.ThanhPhan_MaTV, '');
  const hop = lich(g).find((x) => x.MaHop === 'H-20261207-01');
  g.submit('F_KetLuan', { 'Cuộc họp': hop.MaHop + ' – ' + hop.Session_Title, 'Có mặt': 'TV06 – Thành viên mẫu 6', 'Đến muộn': '', 'Vắng có phép': '', 'Kết luận (mỗi dòng một kết luận)': '1. Xong', 'Người cần xác nhận kết luận': '' });
  r = goi(g, 'lhMo', { k });
  const co = r.hop.find((x) => x.maHop === hop.MaHop);
  assert.equal(co.bienBan, true);
  assert.match(goi(g, 'lhXoa', { k, hop: co }).error, /biên bản/);
  assert.match(goi(g, 'lhLuu', { k, hop: Object.assign({}, co, { loai: 'Làm việc' }) }).error, /biên bản/);
});

test('AC-97 nạp lại Gantt: cuộc họp đã xóa vẫn giữ dòng để khôi phục, không hiện lại trên Public', () => {
  const g = boot(), k = g.ma['TB-SH'];
  let r = goi(g, 'lhLuu', { k, hop: MOI });
  r = goi(g, 'lhXoa', { k, hop: tim(r, MOI.tieuDe) });
  g.ctx.importGanttPayload({ config: {}, items: [{ wbs: '1', type: 'phase', name: 'A', start: 1, end: 2 }, { wbs: '1.1', parent: '1', type: 'task', name: 'B', start: 1, end: 2, maTB: 'TB-SH', cauPhan: 'Số hóa' }], meetings: [] });
  assert.equal(lich(g).length, 1);
  assert.equal(pub(g).length, 0);
  r = goi(g, 'lhKhoiPhuc', { k, hop: tim(r, MOI.tieuDe) }); // dòng đã đổi vị trí
  assert.ok(r.ok, r.error); assert.equal(pub(g).length, 1);
});

test('AC-98 lich-hop.js: kiểm tra ô nhập, chia lịch sắp tới / đã qua / đã xóa', () => {
  assert.equal(L.loiHop(MOI), ''); assert.match(L.loiHop(Object.assign({}, MOI, { gioKT: '09:00' })), /kết thúc/); assert.match(L.loiHop(Object.assign({}, MOI, { ngay: '' })), /ngày/);
  const h = (ngay, trangThai) => ({ ngay, gio: '09:00', trangThai });
  const c = L.chiaLich([h('2026-12-25'), h('2026-12-23'), h('2026-12-20'), h('2026-12-21'), h('2026-12-24', 'Hủy'), h('')], '2026-12-23');
  assert.deepEqual(c.toi.map((x) => x.ngay), ['', '2026-12-23', '2026-12-25']);
  assert.deepEqual(c.qua.map((x) => x.ngay), ['2026-12-21', '2026-12-20']); assert.equal(c.xoa.length, 1);
});

test('AC-99 "+ Thêm cuộc họp": tải xong thì mở thẳng form, không báo lỗi, con trỏ ở ô Nội dung', async () => {
  // DOM tối thiểu: form chỉ tồn tại khi #lhMain đang chứa nó, giống trình duyệt
  const CN = require('../dashboard/cap-nhat.js');
  const el = () => ({ innerHTML: '', hidden: false, dataset: {}, setAttribute() {}, addEventListener() {}, querySelectorAll: () => [], appendChild() {} });
  const nut = { lhMsg: el(), lhMain: el(), lhFt: el(), lhTP: el() };
  let focus = 0;
  const o = () => ({ value: '', focus() { focus = nut.lhMain.innerHTML; } });
  const form = { elements: { tieuDe: o(), ngay: o(), gio: o(), gioKT: o(), maTB: o(), loai: { value: 'Họp' }, diaDiem: o(), mucTieu: o() } };
  const dlg = Object.assign(el(), { open: false, showModal() { this.open = true; }, querySelector: (s) => (s === '#lhF' ? (/id="lhF"/.test(nut.lhMain.innerHTML) ? form : null) : nut[s.slice(1)] || el()) });
  const cu = { document: global.document, goiVoi: CN.goiVoi, docKho: CN.docKho, nhoMa: CN.nhoMa };
  let tra;
  global.document = { createElement: (t) => (t === 'dialog' ? dlg : el()), head: el(), body: el() };
  CN.docKho = () => ({ u: '', k: 'a'.repeat(32), ds: [] });
  CN.nhoMa = () => {};
  CN.goiVoi = () => new Promise((ok) => { tra = ok; });
  try {
    L.mo(true);
    assert.match(nut.lhMain.innerHTML, /Đang tải lịch họp/);
    tra({ ma: 'TB-SH', ten: 'Số hóa', toanBo: false, tb: [{ ma: 'TB-SH', ten: 'Số hóa' }], tv: [], hop: [], loai: ['Họp'] });
    await new Promise((r) => setTimeout(r, 0));
    assert.equal(nut.lhMsg.innerHTML, '');
    assert.match(nut.lhMain.innerHTML, /Thêm cuộc họp/);
    assert.equal(focus, nut.lhMain.innerHTML); // form không bị vẽ lại sau khi đặt con trỏ
  } finally {
    global.document = cu.document; CN.goiVoi = cu.goiVoi; CN.docKho = cu.docKho; CN.nhoMa = cu.nhoMa;
  }
});
