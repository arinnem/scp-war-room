// Test lõi logic SCP War Room — table-driven, gắn AC, có ca âm, dữ liệu tiếng Việt + UTC+7.
// AC-1 SLA ngày làm việc + ngày nghỉ; AC-2 hạn 17:00 (UTC+7); AC-3 quét quá hạn → mặc nhiên đồng ý / chuyển Ban GĐ;
// AC-4 nhắc trước hạn; AC-5 email có hướng dẫn, hạn, cảnh báo mặc nhiên, CC scp.hub; AC-6 chấm điểm 30/30/30/10;
// AC-7 snapshot public không lộ token/email/tên cá nhân; AC-8 mã XN tuần tự; AC-9 token.
const test = require('node:test');
const assert = require('node:assert/strict');
const C = require('../apps-script/Core.js');

const HOL = ['2027-01-01'];
const at = (s) => new Date(s); // ISO có offset +07:00

test('AC-1 addWorkingDays: bỏ T7, CN và ngày nghỉ', () => {
  const cases = [
    ['2026-11-27', 2, [], '2026-12-01'], // T6 → T2(1) → T3(2)
    ['2026-11-25', 2, [], '2026-11-27'], // T4 → T6
    ['2026-11-28', 1, [], '2026-11-30'], // gửi T7 → T2
    ['2026-12-31', 1, HOL, '2027-01-04'], // 1/1 nghỉ, 2-3/1 cuối tuần
    ['2026-11-26', 3, [], '2026-12-01'],
  ];
  for (const [from, n, hol, want] of cases) assert.equal(C.addWorkingDays(from, n, hol), want, `${from}+${n}`);
});

test('AC-1 addWorkingDays: số ngày không hợp lệ thì báo lỗi', () => {
  for (const bad of [0, -1, 1.5, NaN, '2']) assert.throws(() => C.addWorkingDays('2026-11-27', bad, []), /SLA/);
  assert.throws(() => C.addWorkingDays('27/11/2026', 2, []), /ngày/);
});

test('AC-2 computeDeadline: 17:00 giờ Việt Nam ngày làm việc thứ N, tính theo ngày giờ VN', () => {
  const cases = [
    ['2026-11-27T10:42:00+07:00', 2, '2026-12-01T17:00:00+07:00'],
    // 23:30 giờ VN T6 = 16:30 UTC T6 — vẫn là ngày T6 theo giờ VN
    ['2026-11-27T23:30:00+07:00', 2, '2026-12-01T17:00:00+07:00'],
    // 06:00 giờ VN T7 = 23:00 UTC T6 — phải tính theo T7 (VN)
    ['2026-11-28T06:00:00+07:00', 3, '2026-12-02T17:00:00+07:00'],
  ];
  for (const [sent, n, want] of cases)
    assert.equal(C.computeDeadline(at(sent), n, [], '17:00').toISOString(), at(want).toISOString(), sent);
});

test('AC-2 formatVN hiển thị giờ, thứ, ngày theo UTC+7', () => {
  assert.equal(C.formatVN(at('2026-12-01T17:00:00+07:00')), '17:00 thứ Ba 01/12/2026');
  assert.equal(C.formatVN(at('2026-11-29T08:05:00+07:00')), '08:05 Chủ nhật 29/11/2026');
  assert.equal(C.formatVN(null), '');
});

const TYPES = { KLH: { sla: 2, auto: true }, YCNV: { sla: 3, auto: true }, TDPV: { sla: 3, auto: false } };

test('AC-3 sweep: quá hạn + đang chờ → mặc nhiên đồng ý hoặc chuyển Ban GĐ; còn lại giữ nguyên', () => {
  const now = at('2026-12-01T17:01:00+07:00');
  const due = at('2026-12-01T17:00:00+07:00');
  const later = at('2026-12-02T17:00:00+07:00');
  const rows = [
    { loai: 'KLH', trangThai: 'Chờ xác nhận', han: due },
    { loai: 'TDPV', trangThai: 'Chờ xác nhận', han: due },
    { loai: 'KLH', trangThai: 'Chờ xác nhận', han: later },
    { loai: 'KLH', trangThai: 'Đồng ý', han: due },
    { loai: 'KLH', trangThai: 'Chưa gửi', han: null },
    { loai: 'KLH', trangThai: 'Đã hủy', han: due },
    { loai: 'XXX', trangThai: 'Chờ xác nhận', han: due }, // loại lạ: không tự đồng ý
  ];
  const out = C.sweep(rows, now, TYPES);
  assert.deepEqual(out.map((u) => [u.index, u.trangThai]), [
    [0, 'Đồng ý (mặc nhiên)'],
    [1, 'Quá hạn – chuyển Ban GĐ dự án'],
    [6, 'Quá hạn – chuyển Ban GĐ dự án'],
  ]);
  assert.equal(out[0].kenh, 'Hệ thống – quá hạn SLA');
  assert.equal(out[0].ketQuaLuc.toISOString(), due.toISOString());
});

test('AC-3 sweep: đúng thời điểm hạn chưa tính là quá hạn', () => {
  const due = at('2026-12-01T17:00:00+07:00');
  assert.equal(C.sweep([{ loai: 'KLH', trangThai: 'Chờ xác nhận', han: due }], due, TYPES).length, 0);
});

test('AC-4 reminderDue: nhắc khi còn ≤1 ngày làm việc, chưa nhắc, còn chờ', () => {
  const han = at('2026-12-01T17:00:00+07:00'); // T3
  const base = { trangThai: 'Chờ xác nhận', han, daNhac: false };
  const cases = [
    [base, '2026-11-30T09:00:00+07:00', true], // T2: ngày làm việc liền trước
    [base, '2026-11-27T16:00:00+07:00', false], // T6: còn 2 ngày làm việc
    [base, '2026-12-01T10:00:00+07:00', true], // ngày hạn
    [{ ...base, daNhac: true }, '2026-11-30T09:00:00+07:00', false],
    [{ ...base, trangThai: 'Đồng ý' }, '2026-11-30T09:00:00+07:00', false],
    [base, '2026-12-01T17:30:00+07:00', false], // đã quá hạn
  ];
  for (const [row, now, want] of cases) assert.equal(C.reminderDue(row, at(now), [], 1), want, now);
});

const CFG = { hopThuChung: 'scp.hub@sungroup.com.vn' };
const XN = {
  ma: 'XN-2026-012', loai: 'KLH', tenLoai: 'Kết luận cuộc họp', tieuDe: 'Kết luận họp Tiểu ban Số hóa 27/11/2026',
  noiDung: 'Thống nhất phạm vi BRD phân hệ Thiết kế.\nGiao Tiểu ban Dữ liệu chốt danh mục dữ liệu chủ.',
  phienBan: 1, taoLuc: at('2026-11-27T10:30:00+07:00'), slaNgay: 2,
};
const NGUOI = { hoTen: 'Nguyễn Văn Ánh', email: 'tv01@example.com', chucDanh: 'Trưởng Tiểu ban Số hóa' };
const HAN = at('2026-12-01T17:00:00+07:00');

test('AC-5 buildEmail: người nhận, CC hộp thư chung, tiêu đề có mã + hạn', () => {
  const e = C.buildEmail({ xn: XN, nguoi: NGUOI, han: HAN, link: 'https://x/exec?t=abc', qrSrc: 'data:image/gif;base64,AA', cfg: CFG });
  assert.equal(e.to, 'tv01@example.com');
  assert.equal(e.cc, 'scp.hub@sungroup.com.vn');
  assert.equal(e.subject, '[SCP][XN-2026-012] Đề nghị xác nhận: Kết luận họp Tiểu ban Số hóa 27/11/2026 – hạn 17:00 01/12/2026');
});

test('AC-5 buildEmail: nội dung có hướng dẫn 3 cách, hạn, cảnh báo mặc nhiên, link, QR, không chuyển tiếp', () => {
  const e = C.buildEmail({ xn: XN, nguoi: NGUOI, han: HAN, link: 'https://x/exec?t=abc', qrSrc: 'cid:qr', cfg: CFG });
  for (const s of [
    'Kính gửi anh/chị Nguyễn Văn Ánh – Trưởng Tiểu ban Số hóa', 'XN-2026-012', 'Cách 1', 'Cách 2', 'Cách 3',
    'XÁC NHẬN XN-2026-012', '17:00 thứ Ba 01/12/2026', '2 ngày làm việc', 'tự động ghi nhận anh/chị ĐỒNG Ý',
    'https://x/exec?t=abc', 'src="cid:qr"', 'không chuyển tiếp', 'Tổ Thư ký dự án SCP', 'Giao Tiểu ban Dữ liệu',
  ]) assert.ok(e.html.includes(s), 'html thiếu: ' + s);
  assert.ok(e.text.includes('https://x/exec?t=abc') && e.text.includes('ĐỒNG Ý'));
});

test('AC-5 buildEmail: loại không cho mặc nhiên thì cảnh báo chuyển Ban GĐ, không nói tự đồng ý', () => {
  const e = C.buildEmail({ xn: { ...XN, loai: 'TDPV', tenLoai: 'Thay đổi phạm vi' }, nguoi: NGUOI, han: HAN, link: 'L', qrSrc: 'Q', cfg: { ...CFG, autoAllowed: false } });
  assert.ok(!e.html.includes('tự động ghi nhận')); // "KHÔNG ĐỒNG Ý" ở Cách 3 vẫn hợp lệ
  assert.ok(e.html.includes('Ban Giám đốc dự án'));
});

test('AC-5 buildEmail: escape HTML trong nội dung, email nhắc có tiền tố NHẮC', () => {
  const e = C.buildEmail({ xn: { ...XN, noiDung: '<script>x</script> & "a"' }, nguoi: NGUOI, han: HAN, link: 'L', qrSrc: 'Q', cfg: CFG, nhac: true });
  assert.ok(!e.html.includes('<script>'));
  assert.ok(e.html.includes('&lt;script&gt;'));
  assert.ok(e.subject.startsWith('[NHẮC] '));
  assert.throws(() => C.buildEmail({ xn: XN, nguoi: { ...NGUOI, email: '' }, han: HAN, link: 'L', qrSrc: 'Q', cfg: CFG }), /email/);
});

test('AC-6 scoreMember: trọng số 30/30/30/10, bỏ chỉ số không có dữ liệu và chia lại trọng số', () => {
  const W = { hop: 30, deadline: 30, sanpham: 30, chudong: 10 };
  const cases = [
    { name: 'đủ dữ liệu',
      inp: { diemDanh: ['Có mặt', 'Có mặt', 'Đến muộn', 'Vắng không phép'],
        hanMuc: [{ hanLuc: 1, xongLuc: 1 }, { hanLuc: 2, xongLuc: 3 }],
        nghiemThu: ['Đạt lần đầu', 'Làm lại'], chuDong: 2 },
      want: { hop: 67.5, deadline: 50, sanpham: 50, chudong: 50, tong: 55.3 } },
    { name: 'không họp, không nghiệm thu',
      inp: { diemDanh: [], hanMuc: [{ hanLuc: 5, xongLuc: 4 }], nghiemThu: [], chuDong: 0 },
      want: { hop: null, deadline: 100, sanpham: null, chudong: 0, tong: 75 } },
    { name: 'việc quá hạn chưa xong tính trễ',
      inp: { diemDanh: ['Vắng có phép'], hanMuc: [{ hanLuc: 5, xongLuc: null }], nghiemThu: [], chuDong: 9 },
      want: { hop: 50, deadline: 0, sanpham: null, chudong: 100, tong: 35.7 } },
  ];
  for (const c of cases) assert.deepEqual(C.scoreMember(c.inp, W), c.want, c.name);
  assert.deepEqual(C.scoreMember({ diemDanh: [], hanMuc: [], nghiemThu: [], chuDong: 0 }, W).tong, 0);
});

test('AC-7 publicSnapshot: không có token, email, tên cá nhân; gộp xác nhận theo mã', () => {
  const now = at('2026-11-30T09:00:00+07:00');
  const data = {
    tieuBan: [{ ma: 'TB-SH', ten: 'Tiểu ban Số hóa', cauPhan: 'Số hóa' }],
    dauViec: [
      { ma: 'DV-001', ten: 'BRD phân hệ Thiết kế', cauPhan: 'Số hóa', maTB: 'TB-SH', phuTrach: 'TV01', han: at('2026-11-27T17:00:00+07:00'), trangThai: 'Đang làm', pct: 60 },
      { ma: 'DV-002', ten: 'Danh mục dữ liệu chủ', cauPhan: 'Dữ liệu', maTB: 'TB-SH', phuTrach: 'TV02', han: at('2026-12-05T17:00:00+07:00'), trangThai: 'Hoàn thành', pct: 100 },
    ],
    xacNhan: [
      { ma: 'XN-2026-012', loai: 'KLH', tieuDe: 'KL họp', maTB: 'TB-SH', email: 'tv01@example.com', token: 'SECRET1', hoTen: 'Nguyễn Văn Ánh', trangThai: 'Đồng ý', han: at('2026-12-01T17:00:00+07:00') },
      { ma: 'XN-2026-012', loai: 'KLH', tieuDe: 'KL họp', maTB: 'TB-SH', email: 'tv02@example.com', token: 'SECRET2', hoTen: 'Trần Thị Bích', trangThai: 'Chờ xác nhận', han: at('2026-12-01T17:00:00+07:00') },
      { ma: 'XN-2026-010', loai: 'KLH', tieuDe: 'KL cũ', maTB: 'TB-SH', email: 'x', token: 'SECRET3', hoTen: 'Lê Đức', trangThai: 'Đã hủy', han: null },
    ],
    lich: [{ ngay: '2026-12-02', gio: '09:00', noiDung: 'Họp Tiểu ban Số hóa', maTB: 'TB-SH', loai: 'Họp', diaDiem: 'P.301' },
           { ngay: '2026-12-20', gio: '09:00', noiDung: 'Xa', maTB: 'TB-SH', loai: 'Họp', diaDiem: '' }],
    diemDanhTB: [{ maTB: 'TB-SH', tinhTrang: 'Có mặt' }, { maTB: 'TB-SH', tinhTrang: 'Vắng không phép' }],
  };
  const s = C.publicSnapshot(data, now);
  const blob = JSON.stringify(s);
  for (const secret of ['SECRET', 'example.com', 'Nguyễn Văn Ánh', 'Trần Thị Bích', 'TV01']) assert.ok(!blob.includes(secret), 'lộ: ' + secret);
  assert.equal(s.dauViec.find((d) => d.ma === 'DV-001').quaHan, 'Có');
  assert.equal(s.dauViec.find((d) => d.ma === 'DV-002').quaHan, 'Không');
  assert.deepEqual(s.xacNhan.map((x) => [x.ma, x.tinhTrang]), [['XN-2026-012', 'Chờ 1/2']]);
  assert.equal(s.lich.length, 1);
  const tb = s.tieuBan[0];
  assert.deepEqual([tb.soDV, tb.hoanThanh, tb.quaHan, tb.xnCho, tb.tyLeDuHop], [2, 1, 1, 1, 50]);
  assert.equal(s.tongQuan.capNhatLuc, '09:00 thứ Hai 30/11/2026');
});

test('AC-8 nextXnCode: tuần tự theo năm, bỏ qua mã sai định dạng', () => {
  assert.equal(C.nextXnCode([], 2026), 'XN-2026-001');
  assert.equal(C.nextXnCode(['XN-2026-009', 'XN-2026-012', 'XN-2025-099', 'abc'], 2026), 'XN-2026-013');
});

test('AC-9 newToken: 32 ký tự hex từ nguồn ngẫu nhiên, từ chối nguồn yếu', () => {
  let i = 0; const rnd = () => [0x1a, 0x2b, 0xff, 0x00][i++ % 4];
  const t = C.newToken(rnd);
  assert.match(t, /^[0-9a-f]{32}$/);
  assert.throws(() => C.newToken(), /ngẫu nhiên/);
});
