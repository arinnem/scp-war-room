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
