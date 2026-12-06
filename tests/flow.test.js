// Kiểm thử luồng đầu-cuối Apps Script trên môi trường mô phỏng.
// AC-20 setup; AC-21 form kết luận → điểm danh + XN; AC-22 soạn email (QR, CC scp.hub); AC-23 đã gửi → hạn SLA;
// AC-24 xác nhận qua link; AC-25 quá hạn → mặc nhiên + ý kiến sau hạn; AC-26 hoàn thành → nghiệm thu → làm lại;
// AC-27 phiên bản mới hủy token cũ; AC-28 dữ liệu public không lộ token/email/tên; AC-29 điểm đóng góp tuần, file riêng.
const test = require('node:test');
const assert = require('node:assert/strict');
const { load } = require('./gas-sim.js');

function boot() {
  const g = load({ now: '2026-11-27T10:00:00+07:00' }); // thứ Sáu
  g.ctx.setup();
  return g;
}
const xn = (g) => g.sheet('XacNhan').table();

test('AC-20 setup: đủ tab, 3 form + tab phản hồi, file Public chia sẻ link, file Đóng góp riêng, 3 trigger; chạy lại không nhân đôi', () => {
  const g = boot();
  for (const t of ['CauHinh', 'LoaiXN', 'DM_TieuBan', 'DM_ThanhVien', 'DauViec', 'Hop', 'DiemDanh', 'KetLuan', 'XacNhan', 'LichTuan', 'CapNhatNgay', 'F_CapNhat', 'F_LichTuan', 'F_KetLuan'])
    assert.ok(g.sheet(t), 'thiếu tab ' + t);
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  assert.equal(cfg.HOP_THU_CHUNG, 'scp.hub@sungroup.com.vn');
  assert.ok(g.files[cfg.PUBLIC_SHEET_ID].sharing);
  assert.equal(g.files[cfg.DONGGOP_SHEET_ID].sharing, undefined, 'file đóng góp không được chia sẻ công khai');
  assert.deepEqual(g.triggers.map((t) => t.fn).sort(), ['hourlyJob', 'onFormSubmitHandler', 'weeklyScore']);
  assert.deepEqual(g.sheet('LoaiXN').table().map((r) => [r['Mã loại'], r['SLA (ngày làm việc)']]), [['KLH', 2], ['YCNV', 3], ['NTSP', 3]]);
  const n = g.sheet('DM_ThanhVien').table().length;
  g.ctx.setup();
  assert.equal(g.sheet('DM_ThanhVien').table().length, n);
  assert.equal(g.forms.length, 3);
  assert.equal(g.triggers.length, 3);
  const f3 = g.forms[2];
  assert.ok(f3.items.find((i) => i.title === 'Cuộc họp').choices.some((c) => c.startsWith('H-')));
});

function hopKetLuan(g) {
  const hop = g.sheet('Hop').table()[0];
  g.submit('F_KetLuan', {
    'Cuộc họp': hop['Mã họp'] + ' – ' + hop['Tiêu đề'], 'Có mặt': 'TV06 – Thành viên mẫu 6, TV07 – Thành viên mẫu 7',
    'Đến muộn': '', 'Vắng có phép': '', 'Kết luận (mỗi dòng một kết luận)': '1. Thống nhất phạm vi BRD phân hệ Thiết kế\n- Giao Tiểu ban Dữ liệu chốt danh mục dữ liệu chủ',
    'Người cần xác nhận kết luận': 'TV06 – Thành viên mẫu 6, TV02 – Thành viên mẫu 2',
  });
  return hop;
}

test('AC-21 form kết luận: điểm danh (vắng không phép cho người mời mà không có mặt), kết luận, XN cho từng người', () => {
  const g = boot();
  const hop = hopKetLuan(g);
  const dd = g.sheet('DiemDanh').table().map((r) => [r['Mã TV'], r['Tình trạng']]);
  assert.deepEqual(dd, [['TV06', 'Có mặt'], ['TV07', 'Có mặt'], ['TV10', 'Vắng không phép']]);
  assert.deepEqual(g.sheet('KetLuan').table().map((r) => r['Nội dung kết luận']), ['Thống nhất phạm vi BRD phân hệ Thiết kế', 'Giao Tiểu ban Dữ liệu chốt danh mục dữ liệu chủ']);
  const rows = xn(g);
  assert.equal(rows.length, 2);
  assert.ok(rows.every((r) => r['Mã XN'] === 'XN-2026-001' && r['Loại'] === 'KLH' && r['Trạng thái'] === 'Chưa gửi' && /^[0-9a-f]{32}$/.test(r['Token'])));
  assert.notEqual(rows[0]['Token'], rows[1]['Token']);
  assert.equal(g.sheet('Hop').table().find((h) => h['Mã họp'] === hop['Mã họp'])['Mã XN kết luận'], 'XN-2026-001');
});

test('AC-22/23 soạn email: link riêng + QR, CC scp.hub, hạn; Đã gửi → Chờ xác nhận, hạn 17:00 ngày làm việc thứ 2', () => {
  const g = boot();
  hopKetLuan(g);
  const d = g.ctx.getComposerData();
  assert.equal(d.items.length, 2);
  const it = d.items[0];
  const tok = xn(g)[0]['Token'];
  assert.equal(it.cc, 'scp.hub@sungroup.com.vn');
  assert.equal(it.to, 'tv06@example.com');
  assert.ok(it.html.includes('https://script.google.com/macros/s/TEST/exec?t=' + tok));
  assert.match(it.html, /src="data:image\/gif;base64,/);
  assert.ok(it.html.includes('17:00 thứ Ba 01/12/2026'));
  assert.ok(it.subject.includes('XN-2026-001'));
  const r = g.ctx.markSent(it.row, it.kind, 'Outlook – Tổ Thư ký', it.hanIso);
  assert.equal(r.han, '17:00 thứ Ba 01/12/2026');
  const row = xn(g)[0];
  assert.equal(row['Trạng thái'], 'Chờ xác nhận');
  assert.equal(row['Kênh gửi'], 'Outlook – Tổ Thư ký');
  assert.equal(g.ctx.getComposerData().items.length, 1, 'chỉ còn người chưa gửi');
});

test('AC-22 thiếu địa chỉ ứng dụng web thì báo hướng dẫn triển khai, không soạn email lỗi', () => {
  const g = load({ webUrl: '' }); g.ctx.setup(); hopKetLuan(g);
  assert.match(g.ctx.getComposerData().error, /Ứng dụng web/);
});

test('AC-24 xác nhận qua link: đồng ý ghi nhận thời điểm, kênh; không đồng ý bắt buộc lý do; token sai → invalid', () => {
  const g = boot();
  hopKetLuan(g);
  g.ctx.getComposerData().items.forEach((it) => g.ctx.markSent(it.row, it.kind, 'Outlook', it.hanIso));
  const [a, b] = xn(g);
  g.clock.set('2026-11-28T08:15:00+07:00');
  const vm = g.ctx.respond(a['Token'], 'dongy', '');
  assert.equal(vm.state, 'done');
  assert.equal(vm.trangThai, 'Đồng ý');
  assert.equal(vm.ketQuaLuc, '08:15 thứ Bảy 28/11/2026');
  assert.throws(() => g.ctx.respond(b['Token'], 'khong', '  '), /lý do/);
  assert.equal(g.ctx.respond(b['Token'], 'khong', 'Cần bổ sung phạm vi').trangThai, 'Không đồng ý');
  assert.equal(g.ctx.respond(a['Token'], 'khong', 'đổi ý').trangThai, 'Đồng ý', 'đã trả lời thì không đổi');
  assert.equal(g.ctx.respond('deadbeef', 'dongy').state, 'invalid');
  const page = g.ctx.doGet({ parameter: { t: '<script>' } });
  assert.equal(JSON.parse(page.tpl.vm).state, 'invalid');
  assert.equal(xn(g)[0]['Kênh'], 'Link/QR');
});

test('AC-25 quá hạn: quét theo giờ → Đồng ý (mặc nhiên) tại thời điểm hạn; mở link sau hạn → expired; gửi ý kiến sau hạn', () => {
  const g = boot();
  hopKetLuan(g);
  g.ctx.getComposerData().items.forEach((it) => g.ctx.markSent(it.row, it.kind, 'Outlook', it.hanIso));
  g.clock.set('2026-12-01T16:59:00+07:00'); g.ctx.hourlyJob();
  assert.ok(xn(g).every((r) => r['Trạng thái'] === 'Chờ xác nhận'));
  g.clock.set('2026-12-01T17:05:00+07:00'); g.ctx.hourlyJob();
  const r = xn(g)[0];
  assert.equal(r['Trạng thái'], 'Đồng ý (mặc nhiên)');
  assert.equal(r['Kênh'], 'Hệ thống – quá hạn SLA');
  const vm = g.ctx.respond(r['Token'], 'dongy');
  assert.equal(vm.state, 'expired');
  assert.throws(() => g.ctx.respond(r['Token'], 'sauhan', ''), /ý kiến/);
  assert.match(g.ctx.respond(r['Token'], 'sauhan', 'Đề nghị bổ sung kết luận 2').ykSauHan, /Đề nghị bổ sung/);
  assert.equal(xn(g)[0]['Trạng thái'], 'Đồng ý (mặc nhiên)', 'ý kiến sau hạn không đổi kết quả');
});

test('AC-25 nhắc trước hạn: thứ Hai (còn 1 ngày làm việc) composer có email nhắc; đánh dấu rồi thì hết', () => {
  const g = boot();
  hopKetLuan(g);
  g.ctx.getComposerData().items.forEach((it) => g.ctx.markSent(it.row, it.kind, 'Outlook', it.hanIso));
  g.clock.set('2026-11-30T09:00:00+07:00');
  const d = g.ctx.getComposerData();
  assert.equal(d.items.length, 2);
  assert.ok(d.items.every((i) => i.kind === 'nhac' && i.subject.startsWith('[NHẮC]')));
  d.items.forEach((it) => g.ctx.markSent(it.row, it.kind));
  assert.equal(g.ctx.getComposerData().items.length, 0);
});

test('AC-26 cập nhật "Hoàn thành" → Chờ nghiệm thu + yêu cầu NTSP; không đồng ý → Làm lại; lần sau đồng ý vẫn ghi Làm lại', () => {
  const g = boot();
  g.submit('F_CapNhat', { 'Họ tên': 'TV07 – Thành viên mẫu 7', 'Đầu việc': 'DV-005 – BRD phân hệ Thiết kế', 'Trạng thái': 'Hoàn thành – gửi nghiệm thu',
    '% hoàn thành': '100', 'Link sản phẩm': 'https://sharepoint/brd', 'Việc đã làm hôm nay': 'Hoàn thiện BRD', 'Đóng góp thêm ngoài việc được giao': 'Rà soát giúp Tiểu ban Dữ liệu' });
  let dv = g.sheet('DauViec').table().find((r) => r['Mã ĐV'] === 'DV-005');
  assert.equal(dv['Trạng thái'], 'Chờ nghiệm thu');
  const nt = xn(g).filter((r) => r['Loại'] === 'NTSP');
  assert.equal(nt.length, 1);
  assert.equal(nt[0]['Mã TV xác nhận'], 'TV06');
  assert.ok(nt[0]['Nội dung'].includes('https://sharepoint/brd'));
  g.ctx.respond(nt[0]['Token'], 'khong', 'Thiếu phần phân quyền');
  dv = g.sheet('DauViec').table().find((r) => r['Mã ĐV'] === 'DV-005');
  assert.deepEqual([dv['Trạng thái'], dv['Nghiệm thu']], ['Đang làm', 'Làm lại']);
  g.submit('F_CapNhat', { 'Họ tên': 'TV07 – Thành viên mẫu 7', 'Đầu việc': 'DV-005 – BRD phân hệ Thiết kế', 'Trạng thái': 'Hoàn thành – gửi nghiệm thu', '% hoàn thành': '100', 'Việc đã làm hôm nay': 'Bổ sung' });
  const nt2 = xn(g).filter((r) => r['Loại'] === 'NTSP' && r['Trạng thái'] === 'Chưa gửi')[0];
  g.ctx.respond(nt2['Token'], 'dongy');
  dv = g.sheet('DauViec').table().find((r) => r['Mã ĐV'] === 'DV-005');
  assert.deepEqual([dv['Trạng thái'], dv['Nghiệm thu'], dv['% hoàn thành']], ['Hoàn thành', 'Làm lại', 100]);
});

test('AC-27 phiên bản mới: token cũ báo đã cập nhật, dòng mới phiên bản 2 chưa gửi', () => {
  const ui = { alerts: [], alert(m) { this.alerts.push(m); } };
  const g = load({ ui }); g.ctx.setup(); hopKetLuan(g);
  const old = xn(g)[0];
  g.main.activeSheet = 'XacNhan'; g.main.activeRow = 2;
  g.ctx.menuPhienBanMoi();
  assert.equal(g.ctx.respond(old['Token'], 'dongy').state, 'cancelled');
  const v2 = xn(g).filter((r) => r['Phiên bản'] === 2);
  assert.equal(v2.length, 2);
  assert.ok(v2.every((r) => r['Mã XN'] === 'XN-2026-001' && r['Trạng thái'] === 'Chưa gửi'));
});

test('AC-28 file Public: không có token, email, tên; có lịch, đầu việc, xác nhận gộp', () => {
  const g = boot();
  hopKetLuan(g);
  g.ctx.hourlyJob();
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  const pub = g.files[cfg.PUBLIC_SHEET_ID];
  const blob = JSON.stringify(pub.sheets.map((s) => s.rows));
  for (const t of xn(g).map((r) => r['Token']).concat(['example.com', 'Thành viên mẫu'])) assert.ok(!blob.includes(t), 'lộ ' + t);
  assert.equal(pub.getSheetByName('P_XacNhan').table()[0].tinhTrang, 'Chờ 2/2');
  assert.equal(pub.getSheetByName('P_DauViec').table().length, 6);
  assert.ok(pub.getSheetByName('P_Lich').table().length >= 1);
  assert.equal(pub.getSheetByName('P_TongQuan').table()[0]['Giá trị'], '10:00 thứ Sáu 27/11/2026');
});

test('AC-29 điểm đóng góp: tab tuần trong file riêng, chờ duyệt; giữ nhận xét khi tính lại; báo cáo BTK đọc được', () => {
  const g = boot();
  g.clock.set('2026-11-30T11:00:00+07:00'); // sau cuộc họp thứ Hai 30/11
  hopKetLuan(g);
  g.submit('F_CapNhat', { 'Họ tên': 'TV07 – Thành viên mẫu 7', 'Đầu việc': 'DV-006 – Khung SRS nền tảng SCP', 'Trạng thái': 'Đang làm', '% hoàn thành': '40', 'Việc đã làm hôm nay': 'Viết SRS', 'Đóng góp thêm ngoài việc được giao': 'Phát hiện rủi ro trùng dữ liệu' });
  g.clock.set('2026-12-04T15:00:00+07:00');
  const name = g.ctx.weeklyScore();
  assert.equal(name, 'Tuan 30-11-2026');
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  const dg = g.files[cfg.DONGGOP_SHEET_ID];
  const cd = dg.getSheetByName('GhiNhanChuDong');
  assert.equal(cd.table().length, 1);
  cd.put(2, 4, 'Có');
  const tab = dg.getSheetByName(name);
  tab.put(8, 10, 'Tích cực'); // hàng của TV07 (TV01..TV10 → hàng 2..11)
  g.ctx.weeklyScore();
  const rows = dg.getSheetByName(name).table();
  const tv07 = rows.find((r) => r['Mã TV'] === 'TV07');
  assert.equal(tv07['Chủ động'], 25);
  assert.equal(tv07['Tham gia họp'], 100);
  assert.equal(tv07['Nhận xét TT&KSRR'], 'Tích cực');
  assert.equal(tv07['Trạng thái duyệt'], 'Chờ duyệt');
  assert.equal(rows.find((r) => r['Mã TV'] === 'TV10')['Tham gia họp'], 0);
  const s = g.ctx.latestScores_();
  assert.equal(s.daDuyet, false);
  assert.equal(s.tuan, '30/11/2026 – 04/12/2026');
  const btk = g.ctx.Reports.baoCaoBTK(Object.assign(g.ctx.reportData_(), { diem: s }), new g.clock.Date());
  assert.ok(btk.to.split('; ').length === 5 && btk.html.includes('Thành viên mẫu 7'));
});

test('AC-11 form lịch tuần: tạo lịch + cuộc họp dự kiến với thành phần là thành viên tiểu ban', () => {
  const g = boot();
  g.submit('F_LichTuan', { 'Tiểu ban': 'TB-DL – Tiểu ban Dữ liệu', 'Ngày': new g.clock.Date('2026-12-02T00:00:00+07:00'), 'Giờ (HH:mm)': '14:00', 'Nội dung': 'Workshop dữ liệu chủ', 'Loại': 'Họp', 'Địa điểm / Link': 'Teams' });
  const l = g.sheet('LichTuan').table()[0];
  assert.deepEqual([l['Ngày'], l['Giờ'], l['Loại']], ['2026-12-02', '14:00', 'Họp']);
  const h = g.sheet('Hop').table().find((x) => x['Mã họp'] === l['Nguồn']);
  assert.equal(h['Thành phần (Mã TV, cách nhau dấu phẩy)'], 'TV04, TV05');
  const m = g.ctx.Reports.lichTuan(g.ctx.reportData_(), new g.clock.Date(), []);
  assert.ok(m.html.includes('Workshop dữ liệu chủ'));
});
