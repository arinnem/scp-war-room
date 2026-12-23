// Phiếu Excel cập nhật tuần: tải phiếu cá nhân (.xlsx điền sẵn), nộp lại để cập nhật như Form;
// chỉ thành viên từ Ban Triển khai xuống tiểu ban phải nhập liệu (Ban Chỉ đạo không phải nhập).
const test = require('node:test');
const assert = require('node:assert/strict');
const zlib = require('zlib');
const { load, unzipSim } = require('./gas-sim.js');
const Phieu = require('../apps-script/Phieu.js');

const filesOf = (bytes) => Object.fromEntries(unzipSim(bytes).map((e) => [e.getName(), e.getDataAsString()]));
const b64 = (bytes) => Buffer.from(bytes.map((x) => x & 255)).toString('base64');

function boot() {
  const g = load({ now: '2026-12-09T09:00:00+07:00' }); // thứ Tư 09/12/2026
  g.ctx.setup();
  return g;
}
const row = (g, wbs) => g.ctx.read_(g.ctx.SH.GANTT_DB).find((r) => String(r.WBS) === wbs);
const tokenOf = (g, ma) => g.ctx.phieuTokens_()[ma];
/** "Người dùng điền phiếu": lấy phiếu hệ thống tạo, đọc lại, sửa các ô nhập rồi lưu thành .xlsx mới. */
function dienPhieu(g, ma, sua) {
  const r = g.ctx.taiPhieu(tokenOf(g, ma));
  const files = filesOf(Array.from(Buffer.from(r.b64, 'base64')));
  const p = Phieu.parse(files);
  const rows = g.ctx.phieuDauViec_(g.ctx.memberBy_(ma)).map((x) => Object.assign({}, x, sua[x.wbs] || {}));
  Object.keys(sua).filter((w) => !rows.some((x) => x.wbs === w)).forEach((w) => rows.push(Object.assign({ wbs: w, ten: 'x' }, sua[w])));
  return { meta: p, b64: b64(Phieu.buildXlsx({ maTV: p.maTV, rows })) };
}

test('AC-46 Phieu: tạo .xlsx hợp lệ (dropdown, ngày, sheet ẩn _meta) và đọc lại đúng; đọc được file Excel đã lưu lại (sharedStrings, đổi thứ tự cột, %, ngày)', () => {
  const bytes = Phieu.buildXlsx({ maTV: 'TV07', tieuDe: 'Phiếu', rows: [
    { wbs: '1.1', ten: 'Báo cáo <hiện trạng> & demo', tb: 'TB-SH', han: '2026-12-11', ttCu: 'Đang làm', tt: 'Đang làm', pct: 40, buoc: 'Demo', ngay: '2026-12-18', rui: 'Vàng' },
  ] });
  const files = filesOf(bytes);
  for (const f of ['[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/styles.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml']) assert.ok(files[f], 'thiếu ' + f);
  assert.match(files['xl/workbook.xml'], /name="_meta"[^>]*state="hidden"/);
  assert.match(files['xl/worksheets/sheet1.xml'], /type="list"[^>]*sqref="F4:F4"><formula1>&quot;Chưa bắt đầu,Đang làm,Hoàn thành – gửi nghiệm thu,Tạm dừng&quot;/);
  assert.match(files['xl/worksheets/sheet1.xml'], /<pane [^>]*state="frozen"/);
  const p = Phieu.parse(files);
  assert.equal(p.maTV, 'TV07');
  assert.deepEqual(p.rows.map(({ dong, ...r }) => r), [{ wbs: '1.1', tt: 'Đang làm', pct: 40, viec: '', buoc: 'Demo', ngay: '2026-12-18', rui: 'Vàng', vuong: '', link: '' }]);
  assert.deepEqual(p.loi, []);

  // File kiểu Excel lưu lại: sharedStrings có rich text, cột đổi thứ tự, % dạng 0.45, ngày serial và dd/mm/yyyy, giá trị sai
  const H = Phieu.COLS.map((c) => c.h);
  const order = [0, 5, 6, 9, 10, 7, 8, 11, 12, 1, 2, 3, 4];
  const sst = H.concat(['3.2', 'Đang làm', 'Hoàn thành – gửi nghiệm thu', 'Tím', 'Xong mục A', '2.2']);
  const si = sst.map((s, i) => (i === H.length + 4 ? '<si><r><t>Xong </t></r><r><t>mục A</t></r></si>' : '<si><t>' + s.replace(/&/g, '&amp;') + '</t></si>')).join('');
  const c = (ref, idx) => '<c r="' + ref + '" t="s"><v>' + idx + '</v></c>';
  const col = (k) => String.fromCharCode(65 + order.indexOf(Phieu.COLS.findIndex((x) => x.k === k)));
  const rowHead = '<row r="3">' + order.map((ci, j) => c(String.fromCharCode(65 + j) + '3', ci)).join('') + '</row>';
  const r4 = '<row r="4">' + c(col('wbs') + '4', H.length) + c(col('tt') + '4', H.length + 2) + '<c r="' + col('pct') + '4" s="9"><v>0.45</v></c>' +
    '<c r="' + col('ngay') + '4" s="5"><v>46377</v></c>' + c(col('rui') + '4', H.length + 3) + c(col('viec') + '4', H.length + 4) + '</row>';
  const r5 = '<row r="5">' + c(col('wbs') + '5', H.length + 5) + '<c r="' + col('pct') + '5" t="str"><v>abc</v></c><c r="' + col('ngay') + '5" t="inlineStr"><is><t>31/12/2026</t></is></c></row>';
  const excel = {
    'xl/workbook.xml': '<workbook xmlns:r="x"><sheets><sheet name="CapNhatTuan" sheetId="1" r:id="rId7"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="rId7" Type="ws" Target="/xl/worksheets/sheet9.xml"/></Relationships>',
    'xl/sharedStrings.xml': '<sst>' + si + '</sst>',
    'xl/worksheets/sheet9.xml': '<worksheet><sheetData>' + rowHead + r4 + r5 + '</sheetData></worksheet>',
  };
  const q = Phieu.parse(excel);
  assert.equal(q.maTV, '', 'không có _meta vẫn đọc được');
  assert.equal(q.rows[0].wbs, '3.2');
  assert.equal(q.rows[0].tt, 'Hoàn thành – gửi nghiệm thu');
  assert.equal(q.rows[0].pct, 45);
  assert.equal(q.rows[0].ngay, '2026-12-21');
  assert.equal(q.rows[0].rui, '', 'Tím không hợp lệ → bỏ ô');
  assert.equal(q.rows[0].viec, 'Xong mục A');
  assert.equal(q.rows[1].ngay, '2026-12-31');
  assert.equal(q.rows[1].pct, null);
  assert.equal(q.loi.length, 2);
  assert.match(q.loi.join(' '), /Tím/);
  assert.match(q.loi.join(' '), /abc/);

  // Zip nén deflate (Excel thật luôn nén) cũng đọc được qua Utilities.unzip
  assert.equal(Phieu.toYmd('2026-2-30'), '');
  assert.equal(Phieu.toPct('45%'), 45);
  assert.equal(Phieu.toPct(1), 1);
  assert.equal(Phieu.toBase64([0, 255, 16, 77]), Buffer.from([0, 255, 16, 77]).toString('base64'));
  assert.equal(Phieu.crc32(Array.from(Buffer.from('abc'))), zlib.crc32 ? zlib.crc32('abc') : 0x352441c2);
});

test('AC-47 chỉ Ban Triển khai → tiểu ban phải nhập liệu: Ban Chỉ đạo không có trong Form cập nhật, không có link phiếu, không bị tính hạn cập nhật tuần', () => {
  const g = boot();
  const tv = g.ctx.read_(g.ctx.SH.THANH_VIEN);
  g.ctx.set_(g.ctx.SH.THANH_VIEN, tv.find((r) => r['Mã TV'] === 'TV04')._row, { 'Vai trò': 'Phó Ban Chỉ đạo', 'Mã TB': '' });
  g.ctx.refreshFormChoices();
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  const f1 = g.forms.find((f) => f.id === cfg.FORM_CAP_NHAT_ID), f3 = g.forms.find((f) => f.id === cfg.FORM_KET_LUAN_ID);
  const choices = (f, t) => f.items.find((i) => i.title === t).choices.join('|');
  assert.doesNotMatch(choices(f1, 'Họ tên'), /TV04/);
  assert.match(choices(f1, 'Họ tên'), /TV05/);
  assert.match(choices(f3, 'Có mặt'), /TV04/, 'Ban Chỉ đạo vẫn có trong điểm danh họp');

  const tok = g.ctx.phieuTokens_();
  assert.ok(!tok.TV04 && /^[0-9a-f]{32}$/.test(tok.TV05));
  assert.equal(g.ctx.phieuTokens_().TV05, tok.TV05, 'link ổn định, không đổi mỗi lần mở menu');
  assert.ok(!g.sheet('DM_ThanhVien').table().find((r) => r['Mã TV'] === 'TV04')['Mã phiếu cập nhật']);

  // TV04 đang phụ trách 4.1 nhưng là Ban Chỉ đạo → không có hạn cập nhật tuần; TV05 (thành viên tiểu ban) có
  g.clock.set('2026-12-11T16:00:00+07:00');
  const name = g.ctx.weeklyScore();
  const sc = g.files[cfg.DONGGOP_SHEET_ID].getSheetByName(name).table();
  assert.match(sc.find((r) => r['Mã TV'] === 'TV04')['Dữ liệu tính'], /0 hạn/);
  assert.doesNotMatch(sc.find((r) => r['Mã TV'] === 'TV05')['Dữ liệu tính'], /\b0 hạn/);
});

test('AC-48 phiếu Excel: link cá nhân → tải phiếu điền sẵn → nộp → Gantt & CapNhatNgay cập nhật như Form; chặn phiếu người khác, việc không thuộc mình, link sai', () => {
  const g = boot();
  const t7 = tokenOf(g, 'TV07');
  const page = g.ctx.doGet({ parameter: { u: t7 } });
  assert.equal(page.tpl.name, 'PhieuPage');
  const vm = JSON.parse(page.tpl.vm);
  assert.equal(vm.state, 'ok');
  assert.equal(vm.soViec, 2);
  assert.match(vm.han, /^14:00 thứ Sáu 11\/12\/2026$/);
  assert.equal(JSON.parse(g.ctx.doGet({ parameter: { u: 'f'.repeat(32) } }).tpl.vm).state, 'invalid');

  const tai = g.ctx.taiPhieu(t7);
  assert.match(tai.name, /^PhieuCapNhat_TV07_20261209\.xlsx$/);
  const p = Phieu.parse(filesOf(Array.from(Buffer.from(tai.b64, 'base64'))));
  assert.equal(p.maTV, 'TV07');
  assert.deepEqual(p.rows.map((r) => r.wbs), ['1.1', '1.2']);

  g.clock.set('2026-12-10T15:00:00+07:00');
  const nCapNhat = g.sheet('CapNhatNgay').table().length;
  const d = dienPhieu(g, 'TV07', {
    '1.1': { tt: 'Đang làm', pct: 55, viec: 'Xong khảo sát', buoc: 'Demo cho BTK', ngay: '2026-12-17', rui: 'Vàng', vuong: 'Cần TB Dữ liệu cấp mẫu' },
    '1.2': { tt: 'Hoàn thành – gửi nghiệm thu', pct: 100, link: 'https://example.com/sp' },
    '3.1': { tt: 'Đang làm', pct: 10 },
  });
  const r = g.ctx.nopPhieu(t7, d.b64);
  assert.deepEqual([...r.capNhat], ['1.1', '1.2']);
  assert.equal(r.boQua.length, 1);
  assert.match(r.boQua[0], /^3\.1: không thuộc/);
  const a = row(g, '1.1');
  assert.equal(a.TrangThai, 'Đang làm');
  assert.equal(Number(a.Pct_HoanThanh), 55);
  assert.equal(a.BuocTiepTheo, 'Demo cho BTK');
  assert.equal(a.NgayDuKienXong, '2026-12-17');
  assert.equal(a.MucRuiRo, 'Vàng');
  assert.ok(a.CapNhatLuc instanceof Date);
  assert.equal(row(g, '1.2').TrangThai, 'Hoàn thành');
  assert.equal(Number(row(g, '1.2').Pct_HoanThanh), 100);
  assert.equal(row(g, '1.2').Link_SanPham, 'https://example.com/sp');
  assert.ok(g.sheet('XacNhan').table().some((x) => x['Loại'] === 'NTSP' && String(x['Đối tượng']) === '1.2'), 'tự tạo yêu cầu nghiệm thu');
  assert.equal(row(g, '3.1').TrangThai, 'Chưa bắt đầu', 'không sửa việc của người khác');
  const log = g.sheet('CapNhatNgay').table().slice(nCapNhat);
  assert.equal(log.length, 2);
  assert.equal(log[0]['Mã TV'], 'TV07');
  assert.equal(log[0]['Vướng mắc'], 'Cần TB Dữ liệu cấp mẫu');

  // Nộp lại phiếu mới tải, không sửa gì → không ghi thêm
  const again = g.ctx.taiPhieu(t7);
  const r2 = g.ctx.nopPhieu(t7, again.b64);
  assert.deepEqual([...r2.capNhat], []);
  assert.equal(r2.khongDoi, 1, '1.1 không đổi; 1.2 đã Hoàn thành nên không còn trong phiếu');

  // Phiếu của TV05 nộp vào link TV07 → từ chối
  const d5 = dienPhieu(g, 'TV05', { '1.3': { pct: 20 } });
  assert.throws(() => g.ctx.nopPhieu(t7, d5.b64), /của TV05/);
  assert.throws(() => g.ctx.nopPhieu('0'.repeat(32), d5.b64), /không hợp lệ/);
  assert.throws(() => g.ctx.nopPhieu(t7, Buffer.from('not a zip').toString('base64')), /\.xlsx/);
  // Public vẫn không có mã/ tên thành viên
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((x) => [x['Khóa'], x['Giá trị']]));
  const pub = JSON.stringify(g.files[cfg.PUBLIC_SHEET_ID].getSheetByName('P_Gantt_Database').rows);
  assert.doesNotMatch(pub, /TV0\d|Thành viên mẫu/);
});

test('AC-49 đầu việc giao cả tiểu ban nằm trong phiếu của đầu mối; menu link phiếu liệt kê người phải nhập liệu kèm nội dung email', () => {
  const g = boot();
  const tv10task = g.ctx.read_(g.ctx.SH.GANTT_DB).find((r) => r.PhuTrach_MaTV === 'TV10' && r.Row_Type === 'task');
  g.ctx.set_(g.ctx.SH.GANTT_DB, tv10task._row, { Loai_PhuTrach: 'Tiểu ban' });
  const sh = g.ctx.read_(g.ctx.SH.TIEU_BAN).find((t) => t['Mã TB'] === 'TB-SH');
  g.ctx.set_(g.ctx.SH.TIEU_BAN, sh._row, { 'Đầu mối cập nhật (Mã TV)': 'TV06' });
  // Đầu mối nhận cả đầu việc chung của tiểu ban (2.1, 4.2) và đầu việc riêng của thành viên tiểu ban (1.1, 1.2 của TV07)
  assert.deepEqual([...g.ctx.phieuDauViec_(g.ctx.memberBy_('TV06')).map((r) => r.wbs)], ['1.1', '1.2', '2.1', '4.2']);
  assert.deepEqual([...g.ctx.phieuDauViec_(g.ctx.memberBy_('TV07')).map((r) => r.wbs)], ['1.1', '1.2'], 'người phụ trách vẫn tự cập nhật được');

  let shown = null;
  g.ctx.SpreadsheetApp.getUi = () => ({ showModalDialog: (h, title) => { shown = { h, title }; }, alert: () => {} });
  g.ctx.menuLinkPhieu();
  assert.match(shown.title, /hạn 14:00 thứ Sáu 11\/12\/2026/);
  const list = JSON.parse(shown.h.tpl.data);
  assert.equal(list.length, 10);
  const x = list.find((m) => m.ma === 'TV06');
  assert.match(x.link, /\/dashboard\/\?sheet=[^#]+#phieu=[0-9a-f]{32}$/);
  assert.equal(x.soViec, 4);
  assert.match(x.body, new RegExp(x.link.replace(/[?.]/g, '\\$&')));
  assert.match(x.subject, /14:00 thứ Sáu/);
});

test('AC-50 Apps Script không cho file .gs và .html trùng tên: mọi file trong apps-script/ có tên gốc khác nhau', () => {
  const fs = require('fs');
  const names = fs.readdirSync(require('path').join(__dirname, '..', 'apps-script')).filter((f) => /\.(js|html)$/.test(f)).map((f) => f.replace(/\.(js|html)$/, ''));
  assert.deepEqual(names.filter((n, i) => names.indexOf(n) !== i), []);
});

test('AC-51 dữ liệu thật: đầu việc chỉ có MaTB (chưa có người phụ trách) vào phiếu của đầu mối → trưởng tiểu ban → thành viên; giờ hạn dạng ô giờ; Chủ nhật hiện hạn thứ Sáu tuần sau', () => {
  const g = load({ now: '2026-12-20T12:00:00+07:00' }); // Chủ nhật 20/12/2026
  g.ctx.setup();
  const gd = g.ctx.read_(g.ctx.SH.GANTT_DB);
  // Bỏ người phụ trách như Sheet thật (chỉ có MaTB)
  gd.filter((r) => r.Row_Type === 'task').forEach((r) => g.ctx.set_(g.ctx.SH.GANTT_DB, r._row, { PhuTrach_MaTV: '' }));
  const mem = (ma) => g.ctx.memberBy_(ma);
  const wbsOf = (ma) => [...g.ctx.phieuDauViec_(mem(ma)).map((r) => r.wbs)];
  assert.deepEqual(wbsOf('TV06'), ['1.1', '1.2', '2.1', '4.2'], 'TB-SH chưa có đầu mối → Trưởng tiểu ban TV06');
  assert.deepEqual(wbsOf('TV07'), [], 'thành viên thường không nhận việc của cả tiểu ban');
  assert.deepEqual(wbsOf('TV09'), ['2.2', '2.3', '3.4'], 'TB-TK không có trưởng → thành viên của tổ');
  const sh = g.ctx.read_(g.ctx.SH.TIEU_BAN).find((t) => t['Mã TB'] === 'TB-SH');
  g.ctx.set_(g.ctx.SH.TIEU_BAN, sh._row, { 'Đầu mối cập nhật (Mã TV)': 'TV07' });
  assert.deepEqual(wbsOf('TV07'), ['1.1', '1.2', '2.1', '4.2'], 'có đầu mối → đầu mối nhận');
  assert.deepEqual(wbsOf('TV06'), []);

  // CauHinh: Google Sheets đổi "14:00" thành ô giờ (Date 30/12/1899)
  const c = g.ctx.read_(g.ctx.SH.CAU_HINH).find((r) => r['Khóa'] === 'GIO_HAN_CAP_NHAT_TUAN');
  g.ctx.set_(g.ctx.SH.CAU_HINH, c._row, { 'Giá trị': new Date('1899-12-30T14:00:00+07:00') });
  const t7 = g.ctx.phieuTokens_().TV07;
  assert.equal(JSON.parse(g.ctx.doGet({ parameter: { u: t7 } }).tpl.vm).han, '14:00 thứ Sáu 25/12/2026');
  g.clock.set('2026-12-25T13:59:00+07:00');
  assert.equal(JSON.parse(g.ctx.doGet({ parameter: { u: t7 } }).tpl.vm).han, '14:00 thứ Sáu 25/12/2026');
  g.clock.set('2026-12-25T14:01:00+07:00');
  assert.equal(JSON.parse(g.ctx.doGet({ parameter: { u: t7 } }).tpl.vm).han, '14:00 thứ Sáu 01/01/2027');
});

test('AC-52 War Room cho mọi thành viên: trang phiếu, email link phiếu và mô tả Form cập nhật tuần đều có link Tổng quan (file Public)', () => {
  const g = boot();
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((x) => [x['Khóa'], x['Giá trị']]));
  assert.match(cfg.DASHBOARD_URL, /^https:\/\/\S+\?sheet=/);
  const vm = JSON.parse(g.ctx.phieuPage_(tokenOf(g, 'TV07')).tpl.vm);
  assert.equal(vm.dashboardUrl, cfg.DASHBOARD_URL);
  assert.equal(vm.ganttUrl, cfg.GANTT_URL);
  let shown = null;
  g.ctx.SpreadsheetApp.getUi = () => ({ showModalDialog: (h) => { shown = h; }, alert: () => {} });
  g.ctx.menuLinkPhieu();
  JSON.parse(shown.tpl.data).forEach((m) => assert.ok(m.body.includes(cfg.DASHBOARD_URL), m.ma));
  assert.ok(g.ctx.formCapNhatDesc_().includes(cfg.DASHBOARD_URL));
  // Link không phải https (ví dụ javascript:) bị bỏ qua
  assert.deepEqual({ ...g.ctx.warRoomLinks_({ DASHBOARD_URL: 'javascript:alert(1)', GANTT_URL: '' }) }, { dashboard: '', gantt: '' });
  // Link phiếu (token) không lọt vào trang War Room công khai
  assert.doesNotMatch(cfg.DASHBOARD_URL, /u=|key=/);
});

test('AC-53 email soạn sẵn mở thẳng trong Outlook: link mailto có người nhận, CC hộp thư chung, tiêu đề, nội dung (link phiếu + War Room), dưới 2000 ký tự', () => {
  const g = boot();
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((x) => [x['Khóa'], x['Giá trị']]));
  let shown = null;
  g.ctx.SpreadsheetApp.getUi = () => ({ showModalDialog: (h) => { shown = h; }, alert: () => {} });
  g.ctx.menuLinkPhieu();
  const list = JSON.parse(shown.tpl.data);
  assert.ok(list.length > 0);
  for (const x of list) {
    assert.ok(x.mailto.startsWith('mailto:' + x.email + '?'), x.ma);
    assert.ok(x.mailto.length <= 1900, x.ma + ' ' + x.mailto.length);
    const q = new URLSearchParams(x.mailto.slice(x.mailto.indexOf('?') + 1));
    if (cfg.HOP_THU_CHUNG) assert.equal(q.get('cc'), String(cfg.HOP_THU_CHUNG));
    assert.equal(q.get('subject'), x.subject);
    assert.ok(q.get('body').includes(x.link));
    assert.ok(q.get('body').includes(cfg.DASHBOARD_URL));
    assert.match(q.get('body'), /\r\n/);
  }
  // Nội dung quá dài → dùng bản rút gọn vẫn giữ link
  const dai = g.ctx.mailtoUrl_('a@b.vn', '', 'T', 'x'.repeat(3000), 'ngắn https://l');
  assert.ok(dai.length < 200 && decodeURIComponent(dai).includes('https://l'));
});

test('AC-61 đường dự phòng khi google.script.run treo: link tải trực tiếp (?u=…&tai=1) và nộp bằng form POST (doPost action=nopPhieu)', () => {
  const g = boot();
  const t7 = tokenOf(g, 'TV07');
  // Trang phiếu có link tải trực tiếp và địa chỉ web app cho form dự phòng
  const vm = JSON.parse(g.ctx.phieuPage_(t7).tpl.vm);
  assert.equal(vm.webUrl, 'https://script.google.com/macros/s/TEST/exec');
  assert.equal(vm.taiUrl, vm.webUrl + '?u=' + t7 + '&tai=1');
  // Tải trực tiếp trả về trang có file phiếu
  const tai = g.ctx.doGet({ parameter: { u: t7, tai: '1' } });
  assert.equal(tai.tpl.name, 'PhieuKetQua');
  const vt = JSON.parse(tai.tpl.vm);
  assert.equal(vt.ok, true);
  assert.equal(vt.cheDo, 'tai');
  assert.match(vt.name, /^PhieuCapNhat_TV07_\d{8}\.xlsx$/);
  assert.equal(vt.b64, g.ctx.taiPhieu(t7).b64);
  assert.equal(vt.quayLai, vm.webUrl + '?u=' + t7);
  // Nộp bằng form POST: ghi như nopPhieu
  g.clock.set('2026-12-10T15:00:00+07:00');
  const d = dienPhieu(g, 'TV07', { '1.1': { tt: 'Đang làm', pct: 40 } });
  const nop = g.ctx.doPost({ parameter: { action: 'nopPhieu', u: t7, b64: d.b64 }, postData: { contents: 'action=nopPhieu' } });
  const vn = JSON.parse(nop.tpl.vm);
  assert.equal(vn.ok, true);
  assert.ok(vn.kq.capNhat.length > 0);
  // Link sai: báo lỗi, không lộ link quay lại
  const sai = JSON.parse(g.ctx.doGet({ parameter: { u: '0'.repeat(32), tai: '1' } }).tpl.vm);
  assert.equal(sai.ok, false);
  assert.match(sai.loi, /không hợp lệ/);
  assert.equal(sai.quayLai, '');
  // doPost đồng bộ Gantt (JSON) vẫn đi đường cũ
  const gantt = g.ctx.doPost({ parameter: {}, postData: { contents: '{"action":"x"}' } });
  assert.match(gantt.getContent(), /không được hỗ trợ/);
});

test('AC-62 báo Hoàn thành: % tự thành 100 (công thức trong phiếu Excel + khi ghi); đầu việc chờ nghiệm thu hoặc 100% không còn bị tính quá hạn', () => {
  // Phiếu Excel: ô % là công thức theo cột Trạng thái, Excel tính lại khi mở
  const files = filesOf(Phieu.buildXlsx({ maTV: 'TV07', rows: [
    { wbs: '1.1', ten: 'A', tb: 'TB', han: '2026-12-11', ttCu: 'Đang làm', tt: 'Đang làm', pct: 40 },
    { wbs: '1.2', ten: 'B', tb: 'TB', han: '2026-12-11', ttCu: 'Chưa bắt đầu', tt: '', pct: '' },
  ] }));
  const s1 = files['xl/worksheets/sheet1.xml'];
  assert.match(s1, /<c r="G4" s="4"><f>IF\(F4=&quot;Hoàn thành – gửi nghiệm thu&quot;,100,40\)<\/f><v>40<\/v><\/c>/);
  assert.match(s1, /<c r="G5" s="4" t="str"><f>IF\(F5=&quot;Hoàn thành – gửi nghiệm thu&quot;,100,&quot;&quot;\)<\/f><v><\/v><\/c>/);
  assert.match(files['xl/workbook.xml'], /<calcPr [^>]*fullCalcOnLoad="1"/);
  assert.deepEqual(Phieu.parse(files).rows.map((r) => r.pct), [40, null]);

  // Nộp "Hoàn thành" với % cũ 30 → ghi 100% và Hoàn thành ngay (nghiệm thu theo dõi riêng)
  const g = boot();
  const t7 = tokenOf(g, 'TV07');
  g.clock.set('2026-12-10T15:00:00+07:00');
  const d = dienPhieu(g, 'TV07', { '1.1': { tt: 'Hoàn thành – gửi nghiệm thu', pct: 30 } });
  assert.deepEqual([...g.ctx.nopPhieu(t7, d.b64).capNhat], ['1.1']);
  const r = row(g, '1.1');
  assert.equal(r.TrangThai, 'Hoàn thành');
  assert.equal(Number(r.Pct_HoanThanh), 100);

  // Quá hạn: bỏ Chờ nghiệm thu và 100%; vẫn tính đầu việc đang làm dở
  const now = new g.ctx.Date('2026-12-21T09:00:00+07:00');
  const han = new g.ctx.Date('2026-12-07T17:00:00+07:00');
  const dv = [
    { ma: 'A', trangThai: 'Chờ nghiệm thu', pct: 100, han },
    { ma: 'B', trangThai: 'Đang làm', pct: 100, han },
    { ma: 'C', trangThai: 'Đang làm', pct: 10, han },
    { ma: 'D', trangThai: 'Hoàn thành', pct: 100, han },
  ];
  const snap = g.ctx.Core.publicSnapshot({ tieuBan: [], dauViec: dv, xacNhan: [], lich: [], thanhVien: [] }, now);
  assert.deepEqual(snap.dauViec.filter((v) => v.quaHan === 'Có').map((v) => v.ma), ['C']);
  const P = g.ctx.Reports.phanLoaiViec;
  const viec = [
    { wbs: 'A', han: '2026-12-07', pct: 50, ttCu: 'Chờ nghiệm thu' },
    { wbs: 'B', han: '2026-12-07', pct: 100, ttCu: 'Đang làm' },
    { wbs: 'C', han: '2026-12-07', pct: 10, ttCu: 'Đang làm' },
    { wbs: 'E', han: '2026-12-22', pct: 100, ttCu: 'Đang làm' },
    { wbs: 'F', han: '2026-12-22', pct: 0, ttCu: 'Chưa bắt đầu' },
  ];
  const pl = P(viec, now, 7);
  assert.deepEqual(pl.quaHan.map((v) => v.wbs).join(), 'C');
  assert.deepEqual(pl.sapDen.map((v) => v.wbs).join(), 'F');
});

test('AC-63 chọn người báo cáo cho từng tiểu ban (nhiều người, cả người ngoài tiểu ban) thay cho Trưởng tiểu ban; Ban Chỉ đạo / mã sai bị bỏ; nghiệm thu vẫn gửi Trưởng', () => {
  const g = load({ now: '2026-12-20T12:00:00+07:00' });
  g.ctx.setup();
  g.ctx.read_(g.ctx.SH.GANTT_DB).filter((r) => r.Row_Type === 'task').forEach((r) => g.ctx.set_(g.ctx.SH.GANTT_DB, r._row, { PhuTrach_MaTV: '' }));
  const wbsOf = (ma) => [...g.ctx.phieuDauViec_(g.ctx.memberBy_(ma)).map((r) => r.wbs)].join();
  const d0 = g.ctx.nguoiBaoCaoData();
  const sh0 = d0.tb.find((t) => t.ma === 'TB-SH');
  assert.deepEqual([...sh0.chon], []);
  assert.match(sh0.macDinh, /^Trưởng tiểu ban: TV06/);
  assert.equal(sh0.soViec, 4);

  // Chọn TV07 (trong TB) + TV09 (Tổ Thư ký); mã không tồn tại bị bỏ
  const r = g.ctx.luuNguoiBaoCao({ 'TB-SH': ['TV07', 'TV09', 'TV99', 'TV07'] });
  assert.equal(r.doi, 1);
  const row = g.ctx.read_(g.ctx.SH.TIEU_BAN).find((t) => t['Mã TB'] === 'TB-SH');
  assert.equal(row['Đầu mối cập nhật (Mã TV)'], 'TV07, TV09');
  assert.deepEqual([...r.data.tb.find((t) => t.ma === 'TB-SH').chon], ['TV07', 'TV09']);
  assert.equal(wbsOf('TV07'), '1.1,1.2,2.1,4.2');
  assert.match(wbsOf('TV09'), /1\.1,1\.2,2\.1/);
  assert.equal(wbsOf('TV06'), '', 'Trưởng tiểu ban không còn phải báo cáo');
  // Đầu việc có người phụ trách riêng: người báo cáo cập nhật thay được; chỉ người báo cáo chịu hạn thứ Sáu
  g.ctx.luuNguoiBaoCao({ 'TB-SH': ['TV09'] });
  const f = g.ctx.nguoiCapNhatFn_();
  assert.deepEqual([...f({ owners: 'TV07', maTB: 'TB-SH', loai: 'Cá nhân' })], ['TV07', 'TV09']);
  assert.deepEqual([...f({ owners: 'TV07', maTB: 'TB-SH', loai: 'Cá nhân' }, true)], ['TV09']);
  assert.deepEqual([...f({ owners: 'TV05', maTB: 'TB-DL', loai: 'Cá nhân' })], ['TV05'], 'tiểu ban chưa chọn người báo cáo: như cũ');
  assert.deepEqual([...f({ owners: 'TV05', maTB: 'TB-DL', loai: 'Cá nhân' }, true)], ['TV05']);
  const tbSH = g.ctx.nguoiBaoCaoData().tb.find((t) => t.ma === 'TB-SH');
  assert.equal(tbSH.tongViec, 4);
  // Tiểu ban không có trong lựa chọn thì giữ nguyên
  assert.equal(g.ctx.luuNguoiBaoCao({}).doi, 0);
  // Nghiệm thu vẫn gửi Trưởng tiểu ban
  const dv = g.ctx.read_(g.ctx.SH.GANTT_DB).find((x) => x.Row_Type === 'task' && x.MaTB === 'TB-SH');
  g.ctx.xnChoDauViec_(dv, 'NTSP');
  const xn = g.ctx.read_(g.ctx.SH.XAC_NHAN).filter((x) => x['Đối tượng'] === dv.WBS).map((x) => x['Mã TV xác nhận']);
  assert.deepEqual([...xn], ['TV06']);
  // Bỏ hết → về mặc định Trưởng tiểu ban
  g.ctx.luuNguoiBaoCao({ 'TB-SH': [] });
  assert.equal(wbsOf('TV06'), '1.1,1.2,2.1,4.2');
});

test('AC-64 hộp thoại Link phiếu: ẩn nút mở Outlook, tải email cập nhật tuần dạng .eml (từng người hoặc .zip tất cả)', () => {
  const g = boot();
  const html = require('fs').readFileSync(require('path').join(__dirname, '..', 'apps-script', 'PhieuLinks.html'), 'utf8');
  assert.doesNotMatch(html, /'>Mở email trong Outlook<\/a>/);
  assert.match(html, /Tải email \(\.eml\)/);
  assert.match(html, /Tải tất cả \(\.zip\)/);
  const one = g.ctx.phieuLinkEml('TV07');
  assert.match(one.ten, /^TV07 .*\.eml$/);
  const eml = Buffer.from(one.b64, 'base64').toString('utf8');
  assert.match(eml, /^X-Unsent: 1\r\nTo: /);
  assert.match(eml, /Subject: =\?UTF-8\?B\?/);
  const body = Buffer.from(eml.split('\r\n\r\n')[1].replace(/\r\n/g, ''), 'base64').toString('utf8');
  assert.match(body, /#phieu=[0-9a-f]{32}/);
  const all = g.ctx.phieuLinkEml('');
  assert.equal(all.mime, 'application/zip');
  assert.ok(all.n >= 2);
  assert.throws(() => g.ctx.phieuLinkEml('TV99'), /Không tìm thấy/);
});

test('AC-65 phiếu Excel cả tiểu ban từ War Room: ai cũng tải bản xem; mã tiểu ban chỉ người báo cáo + Trưởng giữ, tải bản đủ và nộp; bỏ qua dòng đã có cập nhật sau lúc tải', () => {
  const g = boot();
  const tok = g.ctx.tbTokens_();
  assert.match(tok['TB-SH'], /^[0-9a-f]{32}$/);
  assert.notEqual(tok['TB-SH'], tok['TB-QT']);
  // Trang web: danh sách tiểu ban có việc, không lộ mã / tên người
  const page = g.ctx.doGet({ parameter: { tb: '1' } });
  assert.equal(page.tpl.name, 'TbPage');
  assert.doesNotMatch(page.tpl.vm, /[0-9a-f]{32}|TV0\d|Thành viên mẫu/);
  assert.ok(JSON.parse(page.tpl.vm).tb.some((t) => t.ma === 'TB-SH'));

  // Người giữ mã: Trưởng (mặc định) + người báo cáo đã chọn
  assert.deepEqual([...g.ctx.tbNguoiGiuMa_('TB-SH').map((m) => m.ma)], ['TV06']);
  g.ctx.luuNguoiBaoCao({ 'TB-SH': ['TV09'] });
  assert.deepEqual([...g.ctx.tbNguoiGiuMa_('TB-SH').map((m) => m.ma)], ['TV09', 'TV06']);
  const kiem = g.ctx.tbKiemMa(tok['TB-SH']);
  assert.equal(kiem.maTB, 'TB-SH');
  assert.throws(() => g.ctx.tbKiemMa('0'.repeat(32)), /không đúng/);

  // Tải bản xem (không mã): không có Bước tiếp theo / link; bản đủ (có mã) thì có
  const wbs = [...g.ctx.tbDauViec_('TB-SH').map((r) => r.wbs)];
  assert.ok(wbs.length >= 2);
  g.ctx.set_(g.ctx.SH.GANTT_DB, g.ctx.read_(g.ctx.SH.GANTT_DB).find((r) => String(r.WBS) === wbs[0])._row, { BuocTiepTheo: 'Bước bí mật', Link_SanPham: 'https://intra/x' });
  const xem = g.ctx.tbTaiPhieu('TB-SH');
  assert.equal(xem.day, false);
  const filesXem = filesOf(Array.from(Buffer.from(xem.b64, 'base64')));
  assert.doesNotMatch(filesXem['xl/worksheets/sheet1.xml'], /Bước bí mật|intra/);
  const day = g.ctx.tbTaiPhieu('TB-SH', tok['TB-SH']);
  assert.equal(day.day, true);
  assert.match(filesOf(Array.from(Buffer.from(day.b64, 'base64')))['xl/worksheets/sheet1.xml'], /Bước bí mật/);
  assert.equal(g.ctx.tbTaiPhieu('TB-SH', tok['TB-QT']).day, false, 'mã tiểu ban khác: chỉ bản xem');

  // Điền phiếu: đổi 2 dòng
  g.clock.set('2026-12-09T10:00:00+07:00');
  const tai = g.ctx.tbTaiPhieu('TB-SH', tok['TB-SH']);
  const p = Phieu.parse(filesOf(Array.from(Buffer.from(tai.b64, 'base64'))));
  assert.equal(p.maTV, 'TB:TB-SH');
  assert.equal(typeof p.moc, 'number');
  const rows = g.ctx.tbDauViec_('TB-SH').map((r) => Object.assign({}, r, r.wbs === wbs[0] ? { pct: 55 } : r.wbs === wbs[1] ? { pct: 66 } : {}));
  const b64file = b64(Phieu.buildXlsx({ maTV: p.maTV, moc: p.moc, rows }));

  // Người khác cập nhật wbs[1] sau lúc tải
  g.clock.set('2026-12-09T11:00:00+07:00');
  g.ctx.ghiCapNhat_({ maTV: 'TV07', maDV: wbs[1], pct: 70 });
  g.clock.set('2026-12-09T12:00:00+07:00');

  assert.throws(() => g.ctx.nopPhieuTB('0'.repeat(32), 'TV09', b64file), /không đúng/);
  assert.throws(() => g.ctx.nopPhieuTB(tok['TB-SH'], 'TV07', b64file), /chọn tên người nộp/, 'thành viên thường không nộp được');
  assert.throws(() => g.ctx.nopPhieuTB(tok['TB-QT'], 'TV02', b64file), /của tiểu ban TB-SH/);
  const r = g.ctx.nopPhieuTB(tok['TB-SH'], 'TV09', b64file);
  assert.deepEqual([...r.capNhat], [wbs[0]]);
  assert.equal(r.boQua.length, 1);
  assert.match(r.boQua[0], new RegExp('^' + wbs[1].replace('.', '\\.') + ': đã có cập nhật lúc'));
  const gd = (w) => g.ctx.read_(g.ctx.SH.GANTT_DB).find((x) => String(x.WBS) === w);
  assert.equal(Number(gd(wbs[0]).Pct_HoanThanh), 55);
  assert.equal(Number(gd(wbs[1]).Pct_HoanThanh), 70, 'không ghi đè cập nhật mới hơn');
  const cn = g.sheet('CapNhatNgay').table();
  assert.equal(cn[cn.length - 1]['Mã TV'], 'TV09');

  // Phiếu tiểu ban không nộp được ở link cá nhân, và ngược lại
  assert.throws(() => g.ctx.nopPhieu(g.ctx.phieuTokens_().TV09, b64file), /TB:TB-SH/);
  const ca = g.ctx.taiPhieu(g.ctx.phieuTokens_().TV07);
  assert.throws(() => g.ctx.nopPhieuTB(tok['TB-SH'], 'TV09', ca.b64), /không phải phiếu tiểu ban/);

  // Đường dự phòng (GET tải bản xem, POST nộp) và cấp mã mới
  const kq = JSON.parse(g.ctx.doGet({ parameter: { tb: '1', taiTB: 'TB-SH' } }).tpl.vm);
  assert.equal(kq.ok, true);
  const post = JSON.parse(g.ctx.doPost({ parameter: { action: 'nopPhieuTB', ma: tok['TB-SH'], maTV: 'TV09', b64: b64file }, postData: { contents: 'x' } }).tpl.vm);
  assert.equal(post.ok, true);
  g.ctx.tbCapMaMoi('TB-SH');
  assert.throws(() => g.ctx.tbKiemMa(tok['TB-SH']), /không đúng/);
  // Email gửi mã: chỉ người giữ mã
  const em = g.ctx.tbEmailMa_('TB-SH');
  assert.equal(em.to.split('; ').length, 2);
  assert.match(em.body, /\/dashboard\/\?sheet=[^#]+#capnhat/);
  assert.match(g.ctx.tbMaEml('TB-SH').ten, /^TB-SH .*\.eml$/);
});
