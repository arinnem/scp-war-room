// Sinh dữ liệu MẪU cho dashboard (dashboard/data/*.csv) bằng chính luồng Apps Script trên môi trường mô phỏng.
// Chạy: node tools/make-mock.js
const fs = require('fs');
const path = require('path');
const { load } = require('../tests/gas-sim.js');

const g = load({ now: '2026-11-27T09:00:00+07:00' });
g.ctx.setup();
const hop = g.sheet('Hop').table()[0];
g.clock.set('2026-11-30T11:00:00+07:00');
g.submit('F_KetLuan', { 'Cuộc họp': hop['Mã họp'] + ' – x', 'Có mặt': 'TV06 – a, TV07 – b', 'Kết luận (mỗi dòng một kết luận)': 'Thống nhất phạm vi BRD phân hệ Thiết kế\nGiao Tiểu ban Dữ liệu chốt danh mục dữ liệu chủ', 'Người cần xác nhận kết luận': 'TV06 – a, TV04 – b' });
g.ctx.getComposerData().items.forEach((it) => g.ctx.markSent(it.row, it.kind, 'Outlook', it.hanIso));
g.ctx.respond(g.sheet('XacNhan').table()[0]['Token'], 'dongy');
g.submit('F_CapNhat', { 'Họ tên': 'TV05 – x', 'Đầu việc': 'DV-003 – x', 'Trạng thái': 'Hoàn thành – gửi nghiệm thu', '% hoàn thành': '100', 'Việc đã làm hôm nay': 'Xong' });
g.submit('F_LichTuan', { 'Tiểu ban': 'TB-QT – x', 'Ngày': new g.clock.Date('2026-12-02T00:00:00+07:00'), 'Giờ (HH:mm)': '14:00', 'Nội dung': 'Workshop luồng E2E Thanh toán', 'Loại': 'Họp', 'Địa điểm / Link': 'Phòng 1201' });
g.submit('F_LichTuan', { 'Tiểu ban': 'TB-SH – x', 'Ngày': new g.clock.Date('2026-12-03T00:00:00+07:00'), 'Giờ (HH:mm)': '17:00', 'Nội dung': 'Hạn nộp bản nháp SRS khung', 'Loại': 'Hạn nộp sản phẩm', 'Địa điểm / Link': '' });
g.ctx.hourlyJob();

const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
const pub = g.files[cfg.PUBLIC_SHEET_ID];
const out = path.join(__dirname, '..', 'dashboard', 'data');
fs.mkdirSync(out, { recursive: true });
const q = (v) => { const s = String(v == null ? '' : v); return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
for (const s of pub.sheets.filter((x) => x.name.startsWith('P_'))) {
  fs.writeFileSync(path.join(out, s.name + '.csv'), s.rows.map((r) => r.map(q).join(',')).join('\n') + '\n');
  console.log(s.name, s.rows.length - 1);
}
