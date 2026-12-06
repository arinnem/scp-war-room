// Sinh dữ liệu MẪU thống nhất (dashboard/data/P_*.csv) bằng chính luồng Apps Script trên bộ dữ liệu chủ Gantt v4.
// Chạy: node tools/make-mock.js
const fs = require('fs');
const path = require('path');
const { load } = require('../tests/gas-sim.js');

const g = load({ now: '2026-12-07T09:00:00+07:00' });
g.ctx.setup();
const hop = g.sheet('Weekly_Meetings').table().find((m) => m.MaHop);
g.clock.set('2026-12-08T11:00:00+07:00');
g.submit('F_KetLuan', {
  'Cuộc họp': hop.MaHop + ' – ' + hop.Session_Title,
  'Có mặt': 'TV06 – a, TV07 – b',
  'Kết luận (mỗi dòng một kết luận)': 'Thống nhất hiện trạng SCP và kết quả demo số hóa\nGiao Tiểu ban Dữ liệu chuẩn bị danh mục 4 thư viện dùng chung',
  'Người cần xác nhận kết luận': 'TV06 – a, TV04 – b',
});
g.ctx.getComposerData().items.forEach((it) => g.ctx.markSent(it.row, it.kind, 'Outlook', it.hanIso));
g.ctx.respond(g.sheet('XacNhan').table()[0]['Token'], 'dongy');
g.submit('F_CapNhat', {
  'Họ tên': 'TV07 – x',
  'Đầu việc': '1.1 – Báo cáo hiện trạng & demo số hóa',
  'Trạng thái': 'Hoàn thành – gửi nghiệm thu',
  '% hoàn thành': '100',
  'Việc đã làm hôm nay': 'Hoàn thành báo cáo hiện trạng & demo số hóa',
});
g.submit('F_CapNhat', {
  'Họ tên': 'TV05 – x',
  'Đầu việc': '1.3 – Chốt yêu cầu & Master data 4 thư viện',
  'Trạng thái': 'Đang làm',
  '% hoàn thành': '60',
  'Việc đã làm hôm nay': 'Tổng hợp yêu cầu thư viện TMĐT & suất đầu tư',
});
g.submit('F_LichTuan', {
  'Tiểu ban': 'TB-QT – Tiểu ban Quy trình',
  'Ngày': new g.clock.Date('2026-12-15T00:00:00+07:00'),
  'Giờ (HH:mm)': '14:00',
  'Nội dung': 'Workshop rà soát luồng E2E 6 Block ưu tiên',
  'Loại': 'Họp',
  'Địa điểm / Link': 'Phòng 1201',
});
g.ctx.hourlyJob();

const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
const pub = g.files[cfg.PUBLIC_SHEET_ID];
const out = path.join(__dirname, '..', 'dashboard', 'data');
fs.mkdirSync(out, { recursive: true });
// Xóa 2 file legacy nếu còn tồn tại để giữ 1 bộ Public thống nhất duy nhất
for (const legacy of ['P_DauViec.csv', 'P_Lich.csv']) {
  const p = path.join(out, legacy);
  if (fs.existsSync(p)) fs.unlinkSync(p);
}
const q = (v) => { const s = String(v == null ? '' : v); return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
for (const s of pub.sheets.filter((x) => x.name.startsWith('P_'))) {
  fs.writeFileSync(path.join(out, s.name + '.csv'), s.rows.map((r) => r.map(q).join(',')).join('\n') + '\n', 'utf8');
  console.log(s.name, s.rows.length - 1);
}
