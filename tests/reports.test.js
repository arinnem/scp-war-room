// Test các bản tin/báo cáo — AC-10 tin nhanh; AC-11 lịch tuần; AC-12 bản tin toàn ban không có điểm cá nhân;
// AC-13 báo cáo Ban Triển khai có bảng đóng góp + trạng thái duyệt TT&KSRR; AC-14 người nhận + CC hộp thư chung.
const test = require('node:test');
const assert = require('node:assert/strict');
const R = require('../apps-script/Reports.js');

const at = (s) => new Date(s);
const NOW = at('2026-11-27T17:30:00+07:00'); // thứ Sáu
const DATA = {
  cfg: { hopThuChung: 'scp.hub@sungroup.com.vn', dashboardUrl: 'https://arinnem.github.io/scp-war-room/' },
  tieuBan: [{ ma: 'TB-QT', ten: 'Tiểu ban Quy trình' }, { ma: 'TB-SH', ten: 'Tiểu ban Số hóa' }],
  thanhVien: [
    { ma: 'TV01', hoTen: 'Nguyễn Văn Ánh', email: 'tv01@example.com', maTB: 'TB-SH', banTrienKhai: true, active: true },
    { ma: 'TV02', hoTen: 'Trần Thị Bích', email: 'tv02@example.com', maTB: 'TB-QT', banTrienKhai: false, active: true },
    { ma: 'TV03', hoTen: 'Lê Đức Cường', email: 'tv03@example.com', maTB: 'TB-QT', banTrienKhai: false, active: false },
  ],
  dauViec: [
    { ma: 'DV-001', ten: 'BRD phân hệ Thiết kế', cauPhan: 'Số hóa', maTB: 'TB-SH', phuTrach: 'TV01', han: at('2026-11-26T17:00:00+07:00'), trangThai: 'Đang làm', pct: 60 },
    { ma: 'DV-002', ten: 'Luồng E2E thanh toán', cauPhan: 'Quy trình', maTB: 'TB-QT', phuTrach: 'TV02', han: at('2026-11-30T17:00:00+07:00'), trangThai: 'Đang làm', pct: 40 },
    { ma: 'DV-003', ten: 'Danh mục dữ liệu chủ', cauPhan: 'Dữ liệu', maTB: 'TB-QT', phuTrach: 'TV02', han: at('2026-11-25T17:00:00+07:00'), trangThai: 'Hoàn thành', pct: 100, xongLuc: at('2026-11-25T10:00:00+07:00') },
  ],
  xacNhan: [
    { ma: 'XN-2026-012', tieuDe: 'KL họp Số hóa', hoTen: 'Nguyễn Văn Ánh', maTB: 'TB-SH', trangThai: 'Đồng ý', ketQuaLuc: at('2026-11-27T10:00:00+07:00'), han: at('2026-12-01T17:00:00+07:00') },
    { ma: 'XN-2026-013', tieuDe: 'Yêu cầu BRD', hoTen: 'Trần Thị Bích', maTB: 'TB-QT', trangThai: 'Chờ xác nhận', han: at('2026-11-30T17:00:00+07:00') },
  ],
  lich: [
    { ngay: '2026-11-30', gio: '09:00', noiDung: 'Họp Tiểu ban Số hóa', maTB: 'TB-SH', loai: 'Họp', diaDiem: 'P.301' },
    { ngay: '2026-12-02', gio: '14:00', noiDung: 'Workshop luồng E2E', maTB: 'TB-QT', loai: 'Họp', diaDiem: 'Teams' },
    { ngay: '2026-12-09', gio: '09:00', noiDung: 'Tuần sau nữa', maTB: 'TB-QT', loai: 'Họp', diaDiem: '' },
  ],
  diem: { tuan: '23/11/2026 – 27/11/2026', daDuyet: false, rows: [
    { ma: 'TV01', hoTen: 'Nguyễn Văn Ánh', tieuBan: 'Tiểu ban Số hóa', hop: 100, deadline: 50, sanpham: null, chudong: 25, tong: 60.7, nhanXet: '' },
  ] },
};

test('AC-10 tin nhanh: quá hạn theo tiểu ban, xác nhận trong ngày, họp ngày làm việc kế tiếp', () => {
  const m = R.tinNhanh(DATA, NOW, []);
  assert.match(m.subject, /^\[SCP\] Tin nhanh 27\/11\/2026/);
  for (const s of ['DV-001', 'BRD phân hệ Thiết kế', 'Tiểu ban Số hóa', 'XN-2026-012', 'Nguyễn Văn Ánh', 'Đồng ý', 'Họp Tiểu ban Số hóa', '09:00', 'XN-2026-013'])
    assert.ok(m.html.includes(s), 'thiếu ' + s);
  assert.ok(!m.html.includes('Workshop luồng E2E'), 'chỉ ngày làm việc kế tiếp');
  assert.ok(!m.html.includes('DV-003'), 'việc đã xong không phải quá hạn');
});

test('AC-11 lịch tuần tới: đủ các ngày T2–T6 tuần sau, đúng tiêu đề', () => {
  const m = R.lichTuan(DATA, NOW, []);
  assert.equal(m.subject, '[SCP] Lịch làm việc và lịch họp dự kiến tuần 30/11/2026 – 04/12/2026');
  assert.ok(m.html.includes('Workshop luồng E2E') && m.html.includes('Họp Tiểu ban Số hóa'));
  assert.ok(!m.html.includes('Tuần sau nữa'));
  assert.ok(m.html.includes('thứ Hai 30/11/2026') && m.html.includes('thứ Sáu 04/12/2026'));
});

test('AC-12 bản tin tuần toàn ban: số liệu theo tiểu ban, không lộ điểm hay tên người phụ trách', () => {
  const m = R.banTinTuan(DATA, NOW);
  assert.ok(m.html.includes('Tiểu ban Quy trình') && m.html.includes('Tiểu ban Số hóa'));
  for (const s of ['60.7', 'Nguyễn Văn Ánh', 'Trần Thị Bích', 'Điểm']) assert.ok(!m.html.includes(s), 'lộ ' + s);
});

test('AC-13 báo cáo Ban Triển khai: có bảng đóng góp, ghi rõ chờ TT&KSRR duyệt', () => {
  const m = R.baoCaoBTK(DATA, NOW);
  assert.ok(m.html.includes('60.7') && m.html.includes('Nguyễn Văn Ánh'));
  assert.ok(m.html.includes('Chờ Tiểu ban Thanh tra & KSRR duyệt'));
  assert.ok(m.html.includes('—'), 'chỉ số không có dữ liệu hiển thị —');
  const ok = R.baoCaoBTK({ ...DATA, diem: { ...DATA.diem, daDuyet: true } }, NOW);
  assert.ok(ok.html.includes('Đã được Tiểu ban Thanh tra & KSRR duyệt'));
});

test('AC-14 người nhận: toàn ban = thành viên đang hoạt động; BTK = Ban Triển khai; luôn CC scp.hub', () => {
  assert.equal(R.tinNhanh(DATA, NOW, []).to, 'tv01@example.com; tv02@example.com');
  assert.equal(R.baoCaoBTK(DATA, NOW).to, 'tv01@example.com');
  for (const m of [R.tinNhanh(DATA, NOW, []), R.lichTuan(DATA, NOW, []), R.banTinTuan(DATA, NOW), R.baoCaoBTK(DATA, NOW)])
    assert.equal(m.cc, 'scp.hub@sungroup.com.vn');
  assert.throws(() => R.baoCaoBTK({ ...DATA, thanhVien: [] }, NOW), /Ban Triển khai/);
});

test('AC-15 báo cáo tuần không đếm trùng đầu việc tổng hợp (isSummary) trong thống kê cấu phần & tiểu ban', () => {
  const d3 = {
    ...DATA,
    dauViec: [
      { ma: '2.3', ten: 'Tích hợp hệ sinh thái', cauPhan: 'Số hóa', maTB: 'TB-SH', han: at('2026-12-10T17:00:00+07:00'), trangThai: 'Đang làm', pct: 50, isSummary: true },
      { ma: '2.3.1', ten: 'Tích hợp ECM', cauPhan: 'Số hóa', maTB: 'TB-SH', han: at('2026-12-10T17:00:00+07:00'), trangThai: 'Hoàn thành', pct: 100, xongLuc: at('2026-11-26T10:00:00+07:00'), isSummary: false },
      { ma: '2.3.2', ten: 'Tích hợp Data Platform', cauPhan: 'Dữ liệu', maTB: 'TB-SH', han: at('2026-12-10T17:00:00+07:00'), trangThai: 'Chưa bắt đầu', pct: 0, isSummary: false },
    ],
  };
  const m = R.banTinTuan(d3, NOW);
  // Summary task 2.3 must NOT be counted as a 3rd task under Số hóa or TB-SH (Số hóa has 1 task, Dữ liệu has 1 task, TB-SH has 2 tasks)
  assert.match(m.html, /Số hóa<\/td><td[^>]*>1<\/td><td[^>]*>1<\/td><td[^>]*>100%/);
  assert.match(m.html, /Tiểu ban Số hóa<\/td><td[^>]*>2<\/td><td[^>]*>1<\/td>/);
});

