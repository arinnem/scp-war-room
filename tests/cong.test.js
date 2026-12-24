// Cổng nhập mã ở đầu trang và mã tiểu ban tự đặt trong Google Sheet.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { load } = require('./gas-sim.js');
const CapNhat = require('../dashboard/cap-nhat.js');
const Cong = require('../dashboard/cong.js');

function boot() {
  const g = load({ now: '2026-12-09T09:00:00+07:00' });
  g.ctx.setup();
  g.ctx.tbTokens_();
  return g;
}
const goi = (g, body) => JSON.parse(g.ctx.doPost({ parameter: {}, postData: { contents: JSON.stringify(body) } }).getContent());
const datMa = (g, tb, ma) => {
  const t = g.ctx.read_(g.ctx.SH.TIEU_BAN).find((x) => x['Mã TB'] === tb);
  g.ctx.set_(g.ctx.SH.TIEU_BAN, t._row, { 'Mã cập nhật tiểu ban': ma });
};

test('CONG-1 đổi mã trong Sheet: mã mới dùng được ngay, mã cũ bị từ chối ngay, không bị ghi đè', () => {
  const g = boot(), cu = g.ctx.tbTokens_()['TB-SH'];
  assert.equal(goi(g, { action: 'cnMo', k: cu }).ma, 'TB-SH');
  datMa(g, 'TB-SH', ' SoHoa-2026 ');
  for (const k of ['SoHoa-2026', 'sohoa-2026', ' SOHOA-2026']) assert.equal(goi(g, { action: 'cnMo', k }).ma, 'TB-SH', k);
  assert.match(goi(g, { action: 'cnMo', k: cu }).error, /không đúng/);
  assert.equal(goi(g, { action: 'lhMo', k: 'sohoa-2026' }).ma, 'TB-SH');
  assert.ok(goi(g, { action: 'cnTai', k: 'sohoa-2026', maTB: 'TB-SH' }).b64);
  g.ctx.tbMaData();
  assert.equal(g.ctx.tbTokens_()['TB-SH'], 'SoHoa-2026');
  datMa(g, 'TB-SH', 20261224); // ô số
  assert.equal(goi(g, { action: 'cnMo', k: '20261224' }).ma, 'TB-SH');
});

test('CONG-2 mã trống được tạo mới; mã quá ngắn hoặc trùng không mở được và không gửi email', () => {
  const g = boot();
  datMa(g, 'TB-SH', '');
  assert.match(goi(g, { action: 'cnMo', k: '' }).error, /không đúng/);
  assert.match(g.ctx.tbTokens_()['TB-SH'], /^[0-9a-f]{32}$/);
  datMa(g, 'TB-SH', '12345');
  assert.match(goi(g, { action: 'cnMo', k: '12345' }).error, /không đúng/);
  assert.throws(() => g.ctx.tbEmailMa_('TB-SH'), /từ 6 đến 64 ký tự/);
  datMa(g, 'TB-SH', 'trung-ma'); datMa(g, 'TB-QT', 'TRUNG-MA');
  assert.match(goi(g, { action: 'cnMo', k: 'trung-ma' }).error, /không đúng/);
  const sh = g.sheet('DM_TieuBan'), c = g.ctx.SH.TIEU_BAN.head.indexOf('Mã cập nhật tiểu ban') + 1;
  assert.equal(sh.getNumFmt(2, c), '@');
  assert.match(sh.getValidation(2, c).formula, /G\$2:G\$51=G2/);
  assert.equal(sh.getValidation(2, c).allowInvalid, false);
});

test('CONG-3 chuẩn hóa mã ở trình duyệt giống máy chủ', () => {
  const g = boot();
  for (const v of ['ABCDEF', ' Mã Số Hóa ', 'Mã Số'.normalize('NFD') + ' 1', '12345', '', null, 'x'.repeat(65), 123456]) {
    assert.equal(CapNhat.chuanMa(v), g.ctx.tbChuanMa_(v), String(v));
  }
  assert.equal(CapNhat.chuanMa(' SoHoa-2026 '), 'sohoa-2026');
});

test('CONG-4 còn mã hay không, chuyển hướng gantt/report và quay về', () => {
  for (const x of [null, '', '{', 'null', '{}', '{"u":"","k":"","ds":[],"nhap":{"TB-SH":{}}}']) assert.equal(Cong.coMa(x), false, String(x));
  assert.equal(Cong.coMa('{"k":"sohoa-2026"}'), true);
  assert.equal(Cong.coMa('{"u":"","k":"","ds":[{"k":"sohoa-2026"}]}'), true);
  const url = Cong.denCong('A B', 'gantt', '#key=x');
  assert.equal(url, '../dashboard/?sheet=A%20B&ve=gantt#key=x');
  assert.equal(Cong.veDau('?sheet=A%20B&ve=gantt'), '../gantt/?sheet=A%20B');
  assert.equal(Cong.veDau('?sheet=X&ve=https://evil.example'), '');
  assert.ok(Cong.biTuChoi('Mã cập nhật tiểu ban không đúng hoặc đã được cấp lại.'));
  assert.ok(!Cong.biTuChoi('Không kết nối được tới hệ thống.'));
});

test('CONG-5 ba trang đều nạp cổng trong <head>', () => {
  const head = (f) => fs.readFileSync(path.join(__dirname, '..', f), 'utf8').split('</head>')[0];
  assert.match(head('dashboard/index.html'), /<script src="cong\.js"><\/script>/);
  assert.match(head('gantt/index.html'), /<script src="\.\.\/dashboard\/cong\.js" data-ve="gantt"><\/script>/);
  assert.match(head('report/index.html'), /<script src="\.\.\/dashboard\/cong\.js" data-ve="report"><\/script>/);
});

const batDemo = (g, v) => { g.ctx.setCfg_('CHE_DO_DEMO', v); g.ctx.publishPublic(); };
const tongQuan = (g) => Object.fromEntries(g.files[g.ctx.cfg_().PUBLIC_SHEET_ID].getSheetByName('P_TongQuan').rows);

test('DEMO-1 mặc định tắt: mã demo và đồng bộ không mã đều bị từ chối, trang không nhận cờ demo', () => {
  const g = boot(); g.ctx.publishPublic();
  assert.equal(g.ctx.cfg_().CHE_DO_DEMO, 'Tắt');
  assert.equal(tongQuan(g).cheDoDemo, undefined);
  for (const action of ['cnMo', 'cnLichSu', 'cnTai', 'cnLuu', 'cnNop', 'lhMo', 'lhLuu', 'lhXoa']) {
    assert.match(goi(g, { action, k: 'demo:tb-sh', maTV: 'TV06', rows: [], hop: {} }).error, /không đúng/, action);
  }
  assert.match(goi(g, { action: 'syncGantt', dataset: { items: [{ wbs: '1' }] } }).error, /GANTT_SYNC_KEY/);
});

test('DEMO-2 bật: mở, lưu, Excel, lịch họp, đồng bộ Gantt đều không cần mã; tắt thì từ chối lại ngay', () => {
  const g = boot(); batDemo(g, 'Bật'.normalize('NFD'));
  assert.equal(tongQuan(g).cheDoDemo, '1');
  const k = CapNhat.maDemo('TB-SH'), mo = goi(g, { action: 'cnMo', k });
  assert.equal(mo.ma, 'TB-SH');
  assert.ok(mo.rows.length);
  const luu = goi(g, { action: 'cnLuu', k, maTV: mo.nguoi[0].ma, moc: mo.moc, rows: [{ wbs: mo.rows[0].wbs, pct: 37 }] });
  assert.deepEqual(luu.capNhat, [mo.rows[0].wbs]);
  assert.ok(goi(g, { action: 'cnTai', k, maTB: 'TB-SH' }).b64);
  assert.equal(goi(g, { action: 'lhMo', k }).ma, 'TB-SH');
  assert.match(goi(g, { action: 'cnMo', k: 'demo:khong-co' }).error, /không đúng/);
  assert.match(goi(g, { action: 'cnMo', k: 'sai-ma-roi' }).error, /không đúng/);
  assert.equal(goi(g, { action: 'cnMo', k: g.ctx.tbTokens_()['TB-SH'] }).ma, 'TB-SH');
  const viec = { wbs: '1', type: 'phase', name: 'Giai đoạn', startDate: '2026-12-07', endDate: '2026-12-10' };
  assert.equal(goi(g, { action: 'syncGantt', dataset: { items: [viec], meetings: [] } }).ok, true);
  batDemo(g, 'Tắt');
  assert.match(goi(g, { action: 'cnMo', k }).error, /không đúng/);
  assert.equal(tongQuan(g).cheDoDemo, undefined);
});

test('DEMO-3 mở không mã thì không trả họ tên thành viên', () => {
  const g = boot(); batDemo(g, 'Bật');
  const k = 'demo:tb-sh', mo = goi(g, { action: 'cnMo', k });
  const luu = goi(g, { action: 'cnLuu', k, maTV: mo.nguoi[0].ma, moc: mo.moc, rows: [{ wbs: mo.rows[0].wbs, pct: 41 }] });
  const tat = JSON.stringify([mo, luu, goi(g, { action: 'cnLichSu', k }), goi(g, { action: 'lhMo', k })]);
  assert.doesNotMatch(tat, /Thành viên mẫu|@example/);
  assert.equal(mo.nguoi[0].hoTen, 'Trưởng tiểu ban');
  assert.match(JSON.stringify(goi(g, { action: 'cnMo', k: g.ctx.tbTokens_()['TB-SH'] })), /Thành viên mẫu/);
});

test('DEMO-4 sửa ô CHE_DO_DEMO trong CauHinh: trang web nhận ngay; ô có danh sách Bật / Tắt', () => {
  const g = boot(); g.ctx.publishPublic();
  const sh = g.sheet('CauHinh'), row = g.ctx.read_(g.ctx.SH.CAU_HINH).find((r) => r['Khóa'] === 'CHE_DO_DEMO')._row;
  assert.ok(sh.getValidation(row, 2));
  sh.getRange(row, 2).setValue('Bật');
  g.ctx.onSheetEditHandler({ range: sh.getRange(row, 2) });
  assert.equal(tongQuan(g).cheDoDemo, '1');
});

test('DEMO-5 lựa chọn tiểu ban khi demo không được tính là mã', () => {
  assert.equal(Cong.coMa('{"k":"demo:tb-sh","ds":[{"k":"demo:tb-sh"}]}'), false);
  assert.equal(Cong.coMa('{"k":"demo:tb-sh","ds":[{"k":"sohoa-2026"}]}'), true);
});
