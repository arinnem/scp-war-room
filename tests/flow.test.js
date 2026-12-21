// Kiểm thử luồng đầu-cuối Apps Script với BỘ DỮ LIỆU CHỦ DUY NHẤT (Gantt_Database, Weekly_Meetings, Prioritized_Blocks_Ref, Config_Metadata, Summary_Dashboard).
// AC-20 setup (1 master dataset, 5 Gantt tabs + formulas); AC-21 form kết luận → điểm danh + XN;
// AC-22/23 soạn email (QR, CC scp.hub) + hạn SLA; AC-24 xác nhận qua link; AC-25 quá hạn → mặc nhiên + nhắc trước hạn;
// AC-26 hoàn thành → nghiệm thu → làm lại (trên Gantt_Database); AC-27 phiên bản mới;
// AC-28 file Public thống nhất (P_Gantt_Database, P_Weekly_Meetings, P_Prioritized_Blocks_Ref, P_Config_Metadata, P_XacNhan, P_TieuBan) không lộ token/email/tên;
// AC-29 điểm đóng góp tuần; AC-11 form lịch tuần ghi vào Weekly_Meetings;
// AC-30 importGanttPayload nạp file .xlsx offline giữ nguyên trường vận hành theo khóa WBS/MaHop và tự publish Public.
const test = require('node:test');
const assert = require('node:assert/strict');
const { load } = require('./gas-sim.js');

function boot() {
  const g = load({ now: '2026-12-07T09:00:00+07:00' }); // thứ Hai 07/12/2026 (T+1 của kế hoạch v4)
  g.ctx.setup();
  return g;
}
const xn = (g) => g.sheet('XacNhan').table();

test('AC-20 setup: 1 bộ dữ liệu chủ duy nhất (5 tab Gantt có công thức), không tạo tab DauViec/Hop/LichTuan/NgayNghi trùng lặp, chạy lại không nhân đôi', () => {
  const g = boot();
  const required = [
    'Gantt_Database', 'Weekly_Meetings', 'Prioritized_Blocks_Ref', 'Config_Metadata', 'Summary_Dashboard',
    'CauHinh', 'LoaiXN', 'DM_TieuBan', 'DM_ThanhVien', 'DiemDanh', 'KetLuan', 'XacNhan', 'CapNhatNgay',
    'F_CapNhat', 'F_LichTuan', 'F_KetLuan',
  ];
  for (const t of required) assert.ok(g.sheet(t), 'thiếu tab ' + t);

  // Single master data invariant: legacy duplicate tabs must NOT exist
  for (const legacy of ['DauViec', 'Hop', 'LichTuan', 'NgayNghi']) {
    assert.equal(g.sheet(legacy), null, 'không được tạo tab trùng lặp ' + legacy);
  }

  // Canonical v4 template seeded (4 phases, 12 tasks, 4 meetings, 6 blocks, 1 holiday)
  const gRows = g.sheet('Gantt_Database').table();
  assert.equal(gRows.filter((r) => r.Row_Type === 'phase').length, 4);
  assert.equal(gRows.filter((r) => r.Row_Type === 'task').length, 12);
  assert.equal(gRows.find((r) => r.WBS === '3.2').PIC, 'Tiểu Ban G4');
  assert.equal(gRows.find((r) => r.WBS === '3.4').PIC, 'Tiểu Ban Thư ký');
  assert.equal(g.sheet('Weekly_Meetings').table().length, 4);
  assert.equal(g.sheet('Prioritized_Blocks_Ref').table().length, 6);

  // Formulas written on Gantt_Database & Summary_Dashboard
  const gd = g.sheet('Gantt_Database');
  assert.match(gd.getFormula(2, 12), /^=MIN\(L3:L5\)$/);
  assert.match(gd.getFormula(3, 15), /WORKDAY\.INTL\(Config_Metadata!\$B\$4-1,L3/);
  const sd = g.sheet('Summary_Dashboard');
  assert.match(sd.getFormula(4, 2), /COUNTIF\(Gantt_Database!D2:D\d+,"phase"\)/);

  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  assert.equal(cfg.HOP_THU_CHUNG, 'scp.hub@sungroup.com.vn');
  assert.ok(cfg.DASHBOARD_URL.includes('sheet=' + cfg.PUBLIC_SHEET_ID));
  assert.ok(cfg.GANTT_URL.includes('sheet=' + cfg.PUBLIC_SHEET_ID));
  assert.ok(g.files[cfg.PUBLIC_SHEET_ID].sharing);
  assert.equal(g.files[cfg.DONGGOP_SHEET_ID].sharing, undefined, 'file đóng góp không được chia sẻ công khai');
  assert.deepEqual(g.triggers.map((t) => t.fn).sort(), ['hourlyJob', 'onFormSubmitHandler', 'onSheetEditHandler', 'weeklyScore']);

  // Idempotent re-run
  const n = g.sheet('Gantt_Database').table().length;
  g.ctx.setup();
  assert.equal(g.sheet('Gantt_Database').table().length, n);
  assert.equal(g.forms.length, 3);
  assert.equal(g.triggers.length, 4);
  const f1 = g.forms[0];
  const dvChoices = f1.items.find((i) => i.title === 'Đầu việc').choices;
  assert.ok(dvChoices.some((c) => c.startsWith('1.1 – ')), 'Form cập nhật phải lấy đầu việc từ Gantt_Database');
  assert.ok(!dvChoices.some((c) => /^1 – /.test(c)), 'Form cập nhật không được liệt kê dòng phase');
  const f3 = g.forms[2];
  assert.ok(f3.items.find((i) => i.title === 'Cuộc họp').choices.some((c) => c.startsWith('H-')));
});

function hopKetLuan(g) {
  const hop = g.sheet('Weekly_Meetings').table().find((m) => m.MaHop);
  g.submit('F_KetLuan', {
    'Cuộc họp': hop.MaHop + ' – ' + hop.Session_Title,
    'Có mặt': 'TV06 – Thành viên mẫu 6, TV07 – Thành viên mẫu 7',
    'Đến muộn': '', 'Vắng có phép': '',
    'Kết luận (mỗi dòng một kết luận)': '1. Thống nhất hiện trạng SCP\n- Giao Tiểu ban Dữ liệu chuẩn bị 4 thư viện',
    'Người cần xác nhận kết luận': 'TV06 – Thành viên mẫu 6, TV02 – Thành viên mẫu 2',
  });
  return hop;
}

test('AC-21 form kết luận: điểm danh, kết luận, XN và cập nhật trực tiếp Weekly_Meetings', () => {
  const g = boot();
  const hop = hopKetLuan(g);
  const dd = g.sheet('DiemDanh').table().map((r) => [r['Mã TV'], r['Tình trạng']]);
  assert.deepEqual(dd, [['TV06', 'Có mặt'], ['TV07', 'Có mặt'], ['TV10', 'Vắng không phép']]);
  assert.deepEqual(g.sheet('KetLuan').table().map((r) => r['Nội dung kết luận']), [
    'Thống nhất hiện trạng SCP',
    'Giao Tiểu ban Dữ liệu chuẩn bị 4 thư viện',
  ]);
  const rows = xn(g);
  assert.equal(rows.length, 2);
  assert.ok(rows.every((r) => r['Mã XN'] === 'XN-2026-001' && r['Loại'] === 'KLH' && r['Trạng thái'] === 'Chưa gửi' && /^[0-9a-f]{32}$/.test(r['Token'])));
  assert.notEqual(rows[0]['Token'], rows[1]['Token']);
  const updated = g.sheet('Weekly_Meetings').table().find((h) => h.MaHop === hop.MaHop);
  assert.equal(updated.MaXN_KetLuan, 'XN-2026-001');
  assert.equal(updated.TrangThai_Hop, 'Đã họp');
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
  assert.ok(it.html.includes('17:00 thứ Tư 09/12/2026'));
  assert.ok(it.subject.includes('XN-2026-001'));
  const r = g.ctx.markSent(it.row, it.kind, 'Outlook – Tổ Thư ký', it.hanIso);
  assert.equal(r.han, '17:00 thứ Tư 09/12/2026');
  const row = xn(g)[0];
  assert.equal(row['Trạng thái'], 'Chờ xác nhận');
  assert.equal(g.ctx.getComposerData().items.length, 1);
});

test('AC-22 thiếu địa chỉ ứng dụng web thì báo hướng dẫn triển khai, không soạn email lỗi', () => {
  const g = load({ now: '2026-12-07T09:00:00+07:00', webUrl: '' });
  g.ctx.setup();
  hopKetLuan(g);
  assert.match(g.ctx.getComposerData().error, /Ứng dụng web/);
});

test('AC-24 xác nhận qua link: đồng ý ghi nhận thời điểm, kênh; không đồng ý bắt buộc lý do; token sai → invalid', () => {
  const g = boot();
  hopKetLuan(g);
  g.ctx.getComposerData().items.forEach((it) => g.ctx.markSent(it.row, it.kind, 'Outlook', it.hanIso));
  const [a, b] = xn(g);
  g.clock.set('2026-12-08T08:15:00+07:00');
  const vm = g.ctx.respond(a['Token'], 'dongy', '');
  assert.equal(vm.state, 'done');
  assert.equal(vm.trangThai, 'Đồng ý');
  assert.equal(vm.ketQuaLuc, '08:15 thứ Ba 08/12/2026');
  assert.throws(() => g.ctx.respond(b['Token'], 'khong', '  '), /lý do/);
  assert.equal(g.ctx.respond(b['Token'], 'khong', 'Cần bổ sung phạm vi').trangThai, 'Không đồng ý');
  assert.equal(g.ctx.respond(a['Token'], 'khong', 'đổi ý').trangThai, 'Đồng ý');
  assert.equal(g.ctx.respond('deadbeef', 'dongy').state, 'invalid');
  const page = g.ctx.doGet({ parameter: { t: '<script>' } });
  assert.equal(JSON.parse(page.tpl.vm).state, 'invalid');
  assert.equal(xn(g)[0]['Kênh'], 'Link/QR');
});

test('AC-25 quá hạn & nhắc trước hạn: quét theo giờ → Đồng ý (mặc nhiên), mở link sau hạn → expired, gửi ý kiến sau hạn', () => {
  const g = boot();
  hopKetLuan(g);
  g.ctx.getComposerData().items.forEach((it) => g.ctx.markSent(it.row, it.kind, 'Outlook', it.hanIso));
  // Thứ Ba 08/12 (còn 1 ngày làm việc trước hạn 09/12): có email nhắc
  g.clock.set('2026-12-08T09:00:00+07:00');
  const rem = g.ctx.getComposerData();
  assert.equal(rem.items.length, 2);
  assert.ok(rem.items.every((i) => i.kind === 'nhac' && i.subject.startsWith('[NHẮC]')));
  rem.items.forEach((it) => g.ctx.markSent(it.row, it.kind));
  assert.equal(g.ctx.getComposerData().items.length, 0);

  g.clock.set('2026-12-09T16:59:00+07:00'); g.ctx.hourlyJob();
  assert.ok(xn(g).every((r) => r['Trạng thái'] === 'Chờ xác nhận'));
  g.clock.set('2026-12-09T17:05:00+07:00'); g.ctx.hourlyJob();
  const r = xn(g)[0];
  assert.equal(r['Trạng thái'], 'Đồng ý (mặc nhiên)');
  assert.equal(r['Kênh'], 'Hệ thống – quá hạn SLA');
  const vm = g.ctx.respond(r['Token'], 'dongy');
  assert.equal(vm.state, 'expired');
  assert.throws(() => g.ctx.respond(r['Token'], 'sauhan', ''), /ý kiến/);
  assert.match(g.ctx.respond(r['Token'], 'sauhan', 'Đề nghị bổ sung kết luận 2').ykSauHan, /Đề nghị bổ sung/);
  assert.equal(xn(g)[0]['Trạng thái'], 'Đồng ý (mặc nhiên)');
});

test('AC-26 cập nhật "Hoàn thành" trên Gantt_Database → Hoàn thành 100% ngay + NTSP (nghiệm thu riêng); không đồng ý → Làm lại; lần sau đồng ý vẫn ghi Làm lại', () => {
  const g = boot();
  g.submit('F_CapNhat', {
    'Họ tên': 'TV07 – Thành viên mẫu 7',
    'Đầu việc': '1.1 – Báo cáo hiện trạng & demo số hóa',
    'Trạng thái': 'Hoàn thành – gửi nghiệm thu',
    '% hoàn thành': '100',
    'Link sản phẩm': 'https://sharepoint/demo-scp',
    'Việc đã làm trong tuần': 'Hoàn thiện báo cáo hiện trạng',
    'Đóng góp thêm ngoài việc được giao': 'Hỗ trợ chuẩn hóa dữ liệu',
  });
  let dv = g.sheet('Gantt_Database').table().find((r) => r.WBS === '1.1');
  assert.deepEqual([dv.TrangThai, Number(dv.Pct_HoanThanh)], ['Hoàn thành', 100], 'Hoàn thành ⇔ 100%, không còn Chờ nghiệm thu');
  const nt = xn(g).filter((r) => r['Loại'] === 'NTSP');
  assert.equal(nt.length, 1);
  assert.equal(nt[0]['Mã TV xác nhận'], 'TV06');
  assert.ok(nt[0]['Nội dung'].includes('https://sharepoint/demo-scp'));
  g.ctx.respond(nt[0]['Token'], 'khong', 'Thiếu phụ lục hệ thống');
  dv = g.sheet('Gantt_Database').table().find((r) => r.WBS === '1.1');
  assert.deepEqual([dv.TrangThai, dv.NghiemThu], ['Đang làm', 'Làm lại']);
  assert.ok(Number(dv.Pct_HoanThanh) < 100, 'không đạt nghiệm thu thì tiến độ dưới 100%');
  g.submit('F_CapNhat', {
    'Họ tên': 'TV07 – Thành viên mẫu 7',
    'Đầu việc': '1.1 – Báo cáo hiện trạng & demo số hóa',
    'Trạng thái': 'Hoàn thành – gửi nghiệm thu',
    '% hoàn thành': '100',
    'Việc đã làm trong tuần': 'Đã bổ sung phụ lục',
  });
  const nt2 = xn(g).filter((r) => r['Loại'] === 'NTSP' && r['Trạng thái'] === 'Chưa gửi')[0];
  g.ctx.respond(nt2['Token'], 'dongy');
  dv = g.sheet('Gantt_Database').table().find((r) => r.WBS === '1.1');
  assert.deepEqual([dv.TrangThai, dv.NghiemThu, dv.Pct_HoanThanh], ['Hoàn thành', 'Làm lại', 100]);
});

test('AC-27 phiên bản mới: token cũ báo đã cập nhật, dòng mới phiên bản 2 chưa gửi', () => {
  const ui = { alerts: [], alert(m) { this.alerts.push(m); } };
  const g = load({ now: '2026-12-07T09:00:00+07:00', ui });
  g.ctx.setup();
  hopKetLuan(g);
  const old = xn(g)[0];
  g.main.activeSheet = 'XacNhan'; g.main.activeRow = 2;
  g.ctx.menuPhienBanMoi();
  assert.equal(g.ctx.respond(old['Token'], 'dongy').state, 'cancelled');
  const v2 = xn(g).filter((r) => r['Phiên bản'] === 2);
  assert.equal(v2.length, 2);
  assert.ok(v2.every((r) => r['Mã XN'] === 'XN-2026-001' && r['Trạng thái'] === 'Chưa gửi'));
});

test('AC-28 file Public thống nhất: không lộ token/email/tên; đủ 7 tab Public (P_Gantt_Database, P_Weekly_Meetings, P_Prioritized_Blocks_Ref, P_Config_Metadata, P_XacNhan, P_TieuBan, P_TongQuan)', () => {
  const g = boot();
  hopKetLuan(g);
  g.ctx.hourlyJob();
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  const pub = g.files[cfg.PUBLIC_SHEET_ID];
  const blob = JSON.stringify(pub.sheets.map((s) => s.rows));
  for (const t of xn(g).map((r) => r['Token']).concat(['example.com', 'Thành viên mẫu', 'PhuTrach_MaTV', 'ThanhPhan_MaTV'])) {
    assert.ok(!blob.includes(t), 'lộ dữ liệu riêng tư: ' + t);
  }
  assert.equal(pub.getSheetByName('P_XacNhan').table()[0].tinhTrang, 'Chờ 2/2');
  const pGantt = pub.getSheetByName('P_Gantt_Database').table();
  assert.equal(pGantt.length, 16);
  assert.equal(pGantt.filter((r) => r.Row_Type === 'task').length, 12);
  assert.equal(pGantt.find((r) => r.WBS === '1').Auto_Rollup, 'Có');
  assert.equal(pub.getSheetByName('P_Weekly_Meetings').table().length, 4);
  assert.equal(pub.getSheetByName('P_Prioritized_Blocks_Ref').table().length, 6);
  assert.ok(pub.getSheetByName('P_Config_Metadata').table().some((r) => r.Key === 'Default_Start_Date' && r.Value === '2026-12-07'));
  assert.equal(pub.getSheetByName('P_TongQuan').table()[0]['Giá trị'], '09:00 thứ Hai 07/12/2026');
});

test('AC-29 điểm đóng góp: tính từ Gantt_Database & Weekly_Meetings, giữ nhận xét khi tính lại', () => {
  const g = boot();
  hopKetLuan(g);
  g.submit('F_CapNhat', {
    'Họ tên': 'TV07 – Thành viên mẫu 7',
    'Đầu việc': '1.2 – Họp đồng bộ 3 cấu phần',
    'Trạng thái': 'Đang làm',
    '% hoàn thành': '40',
    'Việc đã làm trong tuần': 'Tổng hợp tài liệu 3 lớp',
    'Đóng góp thêm ngoài việc được giao': 'Phát hiện rủi ro trùng dữ liệu',
  });
  g.clock.set('2026-12-11T15:00:00+07:00');
  const name = g.ctx.weeklyScore();
  assert.equal(name, 'Tuan 07-12-2026');
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  const dg = g.files[cfg.DONGGOP_SHEET_ID];
  const cd = dg.getSheetByName('GhiNhanChuDong');
  assert.equal(cd.table().length, 1);
  cd.put(2, 4, 'Có');
  const tab = dg.getSheetByName(name);
  tab.put(8, 10, 'Tích cực');
  g.ctx.weeklyScore();
  const rows = dg.getSheetByName(name).table();
  const tv07 = rows.find((r) => r['Mã TV'] === 'TV07');
  assert.equal(tv07['Chủ động'], 25);
  assert.equal(tv07['Tham gia họp'], 100);
  assert.equal(tv07['Nhận xét TT&KSRR'], 'Tích cực');
  assert.equal(rows.find((r) => r['Mã TV'] === 'TV10')['Tham gia họp'], 0);
  const s = g.ctx.latestScores_();
  assert.equal(s.daDuyet, false);
  const btk = g.ctx.Reports.baoCaoBTK(Object.assign(g.ctx.reportData_(), { diem: s }), new g.clock.Date());
  assert.ok(btk.to.split('; ').length === 5 && btk.html.includes('Thành viên mẫu 7'));
});

test('AC-11 form lịch tuần: ghi trực tiếp vào Weekly_Meetings với MaHop và thành phần tiểu ban', () => {
  const g = boot();
  g.submit('F_LichTuan', {
    'Tiểu ban': 'TB-DL – Tiểu ban Dữ liệu',
    'Ngày': new g.clock.Date('2026-12-15T00:00:00+07:00'),
    'Giờ (HH:mm)': '14:00',
    'Nội dung': 'Workshop dữ liệu chủ',
    'Loại': 'Họp',
    'Địa điểm / Link': 'Teams',
  });
  const m = g.sheet('Weekly_Meetings').table().find((x) => x.Session_Title === 'Workshop dữ liệu chủ');
  assert.ok(m, 'lịch tuần mới phải nằm trong Weekly_Meetings');
  assert.deepEqual([m.Ngay, m.Gio_BatDau, m.Loai], ['2026-12-15', '14:00', 'Họp']);
  assert.match(m.MaHop, /^H-20261215-/);
  assert.equal(m.ThanhPhan_MaTV, 'TV04, TV05');
  const rep = g.ctx.Reports.lichTuan(g.ctx.reportData_(), new g.clock.Date(), []);
  assert.ok(rep.html.includes('Workshop dữ liệu chủ'));
});

test('AC-30 importGanttPayload: nạp dữ liệu offline .xlsx giữ nguyên trường vận hành theo khóa WBS (không nối theo vị trí) và tự publish Public', () => {
  const g = boot();
  // Cập nhật tiến độ thật trên task 1.1 trước khi nạp lại bản offline chỉ có 23 cột cơ bản
  g.submit('F_CapNhat', {
    'Họ tên': 'TV07 – Thành viên mẫu 7',
    'Đầu việc': '1.1 – Báo cáo hiện trạng & demo số hóa',
    'Trạng thái': 'Đang làm',
    '% hoàn thành': '80',
    'Link sản phẩm': 'https://sharepoint/v4-progress',
    'Việc đã làm trong tuần': 'Chạy demo',
  });

  // Nạp payload đã đảo thứ tự/thêm việc 3.5 nhưng KHÔNG gửi kèm cột vận hành cho 1.1 -> phải giữ nguyên 80% & link theo khóa WBS='1.1'!
  const existingItems = g.sheet('Gantt_Database').table().map((r) => ({
    period: r.Period, wbs: r.WBS, parent: r.Parent, type: r.Row_Type, name: r.Task_Name,
    pic: r.WBS === '1.1' ? 'Tiểu ban Số hóa (Đã sửa offline)' : r.PIC,
    support: r.Support_Units, deliverable: r.Deliverable,
    blocks: String(r.Focus_Blocks).split(/,\s*/).filter(Boolean),
    compartment: r.Compartment, layers: r.Layers_Scope,
    start: Number(r.Start_Day), end: Number(r.End_Day),
    startDateOverride: '', endDateOverride: '', autoRollup: r.Row_Type === 'phase',
    mode: r.Mode, priority: r.Priority,
    deps: String(r.Deps).split(/,\s*/).filter(Boolean),
    milestone: r.Milestone_Label, showGateLine: r.Show_Gate_Line === 'Có', notes: r.Alignment_Notes,
  }));
  existingItems.splice(13, 0, {
    period: 'Tuần 2–3 · Thiết kế', wbs: '3.5', parent: '3', type: 'task',
    name: 'Kiểm thử nạp file offline từ sidebar', pic: 'Tiểu Ban G4', support: 'Tiểu ban Số hóa',
    deliverable: 'Biên bản kiểm thử', blocks: ['Giá'], compartment: 'Công nghệ', layers: 'Nội bộ',
    start: 10, end: 12, startDateOverride: '', endDateOverride: '', autoRollup: false,
    mode: 'Song song', priority: 'Cao', deps: ['3.3'], milestone: '', showGateLine: false, notes: '',
    cauPhan: 'Số hóa', maTB: 'TB-SH',
  });

  const summary = g.ctx.importGanttPayload({
    config: {
      Project_Title: 'Kế hoạch SCP (Nạp từ Offline)',
      Project_Subtitle: 'Bản cập nhật offline',
      Default_Start_Date: '2026-12-07',
      Weekend_Code: 11,
      Lead_Badge_Label: 'Đầu mối MVPs',
      Lead_Badge_Value: 'Tiểu ban Số hóa',
      Weekly_Heading: 'Lịch họp tuần tới',
      Weekly_Summary_Goal: 'Chốt MVPs',
    },
    holidays: [{ date: '2027-01-01', name: 'Tết Dương lịch 2027' }],
    blocksRef: g.sheet('Prioritized_Blocks_Ref').table().map((b) => ({
      Rank: b.Rank, Block: b.Block, Tone: b.Group_Tone === 'deep' ? 'amber' : 'gold',
      Owner: b.Owner, Wave: b.Wave, Steps: b.Steps, Layers: b.Layers,
    })),
    meetings: g.sheet('Weekly_Meetings').table().map((m) => ({
      timeLabel: m.Time_Label, wbsLink: m.WBS_Link, sessionTitle: m.Session_Title,
      pic: m.PIC, supportUnits: m.Support_Units, deliverableGoal: m.Deliverable_Goal, accent: m.Accent,
    })),
    items: existingItems,
  });

  assert.equal(summary.items, 17);
  const t11 = g.sheet('Gantt_Database').table().find((r) => r.WBS === '1.1');
  assert.equal(t11.PIC, 'Tiểu ban Số hóa (Đã sửa offline)');
  assert.equal(t11.TrangThai, 'Đang làm', 'trạng thái vận hành phải được giữ lại theo khóa WBS');
  assert.equal(t11.Pct_HoanThanh, 80, '% hoàn thành phải được giữ lại theo khóa WBS');
  assert.equal(t11.Link_SanPham, 'https://sharepoint/v4-progress');

  const t35 = g.sheet('Gantt_Database').table().find((r) => r.WBS === '3.5');
  assert.ok(t35, 'hạng mục mới 3.5 phải được ghi vào Gantt_Database');
  assert.equal(t35.CauPhan, 'Số hóa');

  // Public sheet must be auto-republished with 17 rows & updated title
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  const pub = g.files[cfg.PUBLIC_SHEET_ID];
  assert.equal(pub.getSheetByName('P_Gantt_Database').table().length, 17);
  assert.ok(pub.getSheetByName('P_Config_Metadata').table().some((r) => r.Key === 'Project_Title' && r.Value === 'Kế hoạch SCP (Nạp từ Offline)'));

  // Negative case: empty items payload must reject loudly
  assert.throws(() => g.ctx.importGanttPayload({ items: [] }), /Gantt_Database|trống|hợp lệ/i);
});

test('AC-31 setup() nâng cấp từ Google Sheet cũ: xóa 4 tab legacy (DauViec/Hop/LichTuan/NgayNghi), xóa P_DauViec/P_Lich ở Public, bổ sung GANTT_URL và giữ cấu hình cũ', () => {
  const g = load({ now: '2026-12-07T09:00:00+07:00' });
  // Giả lập file Google Sheet cũ đã chạy setup v1 (có tab DauViec/Hop/LichTuan/NgayNghi + CauHinh cũ chưa có GANTT_URL + file Public cũ có P_DauViec/P_Lich)
  const oldPub = g.ctx.SpreadsheetApp.create('SCP War Room – Public (cũ)');
  oldPub.insertSheet('P_DauViec').getRange(1, 1, 2, 2).setValues([['ma', 'ten'], ['DV-001', 'Việc cũ v1']]);
  oldPub.insertSheet('P_Lich').getRange(1, 1, 2, 2).setValues([['ngay', 'noiDung'], ['2026-12-08', 'Họp cũ v1']]);

  const legacyMaster = [
    ['DauViec', [['Mã ĐV', 'Tên đầu việc'], ['DV-001', 'Chốt danh mục 33 luồng E2E'], ['DV-002', 'Việc cũ 2']]],
    ['Hop', [['Mã họp', 'Tiêu đề'], ['H-OLD-01', 'Họp cũ']]],
    ['LichTuan', [['Ngày', 'Nội dung'], ['2026-12-08', 'Lịch cũ']]],
    ['NgayNghi', [['Ngày (YYYY-MM-DD)', 'Lý do'], ['2027-01-01', 'Tết']]],
  ];
  for (const [name, rows] of legacyMaster) {
    const sh = g.main.insertSheet(name);
    sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  }
  const cauHinh = g.main.insertSheet('CauHinh');
  cauHinh.getRange(1, 1, 4, 3).setValues([
    ['Khóa', 'Giá trị', 'Ghi chú'],
    ['HOP_THU_CHUNG', 'custom.scp@sungroup.com.vn', 'Đã chỉnh thực tế'],
    ['DASHBOARD_URL', 'https://arinnem.github.io/scp-war-room/dashboard/?sheet=' + oldPub.getId(), 'Cũ'],
    ['PUBLIC_SHEET_ID', oldPub.getId(), 'File Public cũ'],
  ]);

  g.ctx.setup();

  // 4 tab legacy phải bị xóa khỏi file chính
  for (const oldName of ['DauViec', 'Hop', 'LichTuan', 'NgayNghi']) {
    assert.equal(g.sheet(oldName), null, `tab cũ ${oldName} phải được xóa khi nâng cấp`);
  }
  // 5 tab Gantt mới có đúng 16 hạng mục v4, không còn DV-001
  const gdRows = g.sheet('Gantt_Database').table();
  assert.equal(gdRows.length, 16);
  assert.ok(!gdRows.some((r) => String(r.WBS).startsWith('DV-')), 'không được còn mã việc cũ DV-*');
  assert.equal(gdRows.find((r) => r.WBS === '1.1').Task_Name, 'Báo cáo hiện trạng & demo số hóa');

  // CauHinh phải giữ giá trị tùy chỉnh cũ VÀ tự bổ sung GANTT_URL gắn ?sheet=<PUBLIC_SHEET_ID>
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  assert.equal(cfg.HOP_THU_CHUNG, 'custom.scp@sungroup.com.vn');
  assert.equal(cfg.PUBLIC_SHEET_ID, oldPub.getId());
  assert.equal(cfg.GANTT_URL, 'https://arinnem.github.io/scp-war-room/gantt/?sheet=' + oldPub.getId());

  // File Public cũ phải xóa P_DauViec, P_Lich và chỉ còn bộ 7 tab Public thống nhất
  assert.equal(oldPub.getSheetByName('P_DauViec'), null, 'P_DauViec cũ phải bị xóa khỏi file Public');
  assert.equal(oldPub.getSheetByName('P_Lich'), null, 'P_Lich cũ phải bị xóa khỏi file Public');
  assert.equal(oldPub.getSheetByName('P_Gantt_Database').table().length, 16);
});

test('AC-32 replaceWithV4Template(): xóa sạch việc cũ + tab cũ, thay bằng bộ chuẩn v4, bảo toàn DM_ThanhVien, làm mới Form và Public', () => {
  const g = boot();
  // Chèn việc cũ/rác vào Gantt_Database & Weekly_Meetings, thêm lại tab legacy và sửa 1 thành viên thật
  g.sheet('Gantt_Database').getRange(2, 1, 2, 5).setValues([
    ['Cũ', 'DV-001', '', 'task', 'Công việc cũ cần xóa 1'],
    ['Cũ', 'DV-002', '', 'task', 'Công việc cũ cần xóa 2'],
  ]);
  g.sheet('Weekly_Meetings').getRange(2, 1, 1, 3).setValues([['T2 cũ', 'DV-001', 'Họp cũ cần xóa']]);
  g.main.insertSheet('DauViec').getRange(1, 1, 2, 2).setValues([['Mã ĐV', 'Tên'], ['DV-001', 'Rác']]);
  g.sheet('DM_ThanhVien').put(2, 2, 'Nguyễn Văn Thật');

  const cfg0 = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  const pub = g.files[cfg0.PUBLIC_SHEET_ID];
  pub.insertSheet('P_DauViec').getRange(1, 1, 2, 2).setValues([['ma', 'ten'], ['DV-001', 'Rác Public']]);

  const res = g.ctx.replaceWithV4Template();
  assert.deepEqual(Array.from(res.removedLegacyTabs), ['DauViec']);
  assert.equal(res.items, 16);
  assert.equal(res.meetings, 4);
  assert.equal(res.blocks, 6);
  assert.equal(res.publicUpdated, true);

  assert.equal(g.sheet('DauViec'), null);
  assert.equal(pub.getSheetByName('P_DauViec'), null);

  const items = g.sheet('Gantt_Database').table();
  assert.equal(items.length, 16);
  assert.ok(!items.some((r) => String(r.WBS).startsWith('DV-') || /cũ cần xóa/i.test(r.Task_Name)));
  assert.equal(items.find((r) => r.WBS === '2.3').PIC, 'Tiểu Ban Thư ký');
  assert.equal(items.find((r) => r.WBS === '4.2').Task_Name, 'Dev, test & chạy thử nghiệm theo kế hoạch từng block');

  const meetings = g.sheet('Weekly_Meetings').table();
  assert.equal(meetings.length, 4);
  assert.ok(!meetings.some((m) => /cũ cần xóa/i.test(m.Session_Title)));

  // Danh mục thành viên thật không bị xóa
  assert.equal(g.sheet('DM_ThanhVien').table().find((m) => m['Mã TV'] === 'TV01')['Họ tên'], 'Nguyễn Văn Thật');

  // Form cập nhật phải hiển thị đúng 12 task v4, không còn DV-001
  const dvChoices = g.forms[0].items.find((i) => i.title === 'Đầu việc').choices;
  assert.equal(dvChoices.length, 12);
  assert.ok(dvChoices.every((c) => !c.startsWith('DV-')));
  assert.ok(dvChoices.some((c) => c.startsWith('1.1 – ')));

  // Public sheet đã đồng bộ đúng 16 dòng v4
  assert.equal(pub.getSheetByName('P_Gantt_Database').table().length, 16);

  // Trường hợp âm / biên: gọi replaceWithV4Template() trước khi chạy setup() (chưa có PUBLIC_SHEET_ID/Form) vẫn hoạt động an toàn
  const bare = load({ now: '2026-12-07T09:00:00+07:00' });
  bare.main.insertSheet('DauViec').getRange(1, 1, 2, 2).setValues([['Mã ĐV', 'Tên'], ['DV-001', 'Cũ']]);
  bare.main.insertSheet('Hop').getRange(1, 1, 2, 2).setValues([['Mã họp', 'Tên'], ['H-01', 'Cũ']]);
  const bareRes = bare.ctx.replaceWithV4Template();
  assert.deepEqual(Array.from(bareRes.removedLegacyTabs).sort(), ['DauViec', 'Hop']);
  assert.equal(bareRes.items, 16);
  assert.equal(bareRes.publicUpdated, false);
  assert.equal(bare.sheet('DauViec'), null);
  assert.equal(bare.sheet('Hop'), null);
  assert.equal(bare.sheet('Gantt_Database').table().length, 16);
});

test('AC-33 Config_Metadata!E3:E10 phải để ô trống thật (không ghi chuỗi rỗng "") để WORKDAY.INTL trên Google Sheets không báo #VALUE!', () => {
  const g = boot();
  const shCfg = g.sheet('Config_Metadata');
  // Hàng 2 (index 1) có ngày lễ 2027-01-01 ở cột E (index 4)
  assert.ok(shCfg.rows[1][4] instanceof Date, 'E2 phải là Date thật');
  // Các hàng 3..10 (index 2..9) KHÔNG được ghi chuỗi rỗng "" vào cột E (index 4)
  for (let rIdx = 2; rIdx < 10; rIdx++) {
    const cellVal = shCfg.rows[rIdx] ? shCfg.rows[rIdx][4] : undefined;
    assert.notEqual(cellVal, '', `Config_Metadata!E${rIdx + 1} không được chứa chuỗi rỗng "" (gây lỗi #VALUE! trong WORKDAY.INTL)`);
    assert.equal(cellVal, undefined, `Config_Metadata!E${rIdx + 1} phải là ô trống thật`);
  }
});

test('AC-34 setup() sinh GANTT_SYNC_KEY bảo mật trong CauHinh; publishPublic() xuất webAppUrl vào P_TongQuan và TUYỆT ĐỐI không lộ GANTT_SYNC_KEY ra Public', () => {
  const g = boot();
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  assert.match(String(cfg.GANTT_SYNC_KEY || ''), /^[0-9a-f]{32}$/, 'GANTT_SYNC_KEY phải là chuỗi 32 hex ngẫu nhiên');

  const pub = g.files[cfg.PUBLIC_SHEET_ID];
  const tq = Object.fromEntries(pub.getSheetByName('P_TongQuan').table().map((r) => [r['Khóa'], r['Giá trị']]));
  assert.equal(tq.webAppUrl, 'https://script.google.com/macros/s/TEST/exec', 'P_TongQuan phải chứa webAppUrl để trang /gantt/ biết endpoint đồng bộ');

  // Kiểm tra bảo mật: GANTT_SYNC_KEY không được xuất hiện ở bất kỳ tab nào của file Public
  const pubDump = JSON.stringify(pub.sheets.map((s) => s.rows));
  assert.ok(!pubDump.includes(cfg.GANTT_SYNC_KEY), 'GANTT_SYNC_KEY tuyệt đối không được lộ ra file Public');
});

test('AC-35 doPost(e) đồng bộ Gantt từ web War Room: chặn sai mã/thiếu mã, nạp đúng dữ liệu mới giữ trạng thái theo khóa WBS và cập nhật Public ngay', () => {
  const g = boot();
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  const syncKey = cfg.GANTT_SYNC_KEY;

  // Cập nhật tiến độ thật của task 1.1 trước khi đồng bộ file Excel mới từ web
  g.submit('F_CapNhat', {
    'Họ tên': 'TV07 – Thành viên mẫu 7',
    'Đầu việc': '1.1 – Báo cáo hiện trạng & demo số hóa',
    'Trạng thái': 'Đang làm',
    '% hoàn thành': '75',
    'Link sản phẩm': 'https://sharepoint/live-doc',
    'Việc đã làm trong tuần': 'Đang hoàn thiện',
  });

  const post = (payload) => {
    const out = g.ctx.doPost({ postData: { contents: typeof payload === 'string' ? payload : JSON.stringify(payload) } });
    assert.equal(out.getMimeType(), 'application/json');
    return JSON.parse(out.getContent());
  };

  // Negative cases: sai khóa, thiếu khóa, hành động lạ, JSON lỗi
  const badKey = post({ action: 'syncGantt', syncKey: '00000000000000000000000000000000', dataset: { items: [{ wbs: '1', type: 'task', name: 'Hack' }] } });
  assert.equal(badKey.ok, false);
  assert.match(badKey.error, /GANTT_SYNC_KEY|không chính xác/i);
  assert.equal(g.sheet('Gantt_Database').table().length, 16, 'yêu cầu sai khóa tuyệt đối không được sửa dữ liệu');

  const badAction = post({ action: 'dropAll', syncKey });
  assert.equal(badAction.ok, false);

  const badJson = post('{invalid-json');
  assert.equal(badJson.ok, false);

  // Happy path: gửi bộ dữ liệu Excel mới có tên dự án mới + thêm task 4.3, giữ nguyên 75% của task 1.1
  const newItems = g.sheet('Gantt_Database').table().map((r) => ({
    period: r.Period, wbs: r.WBS, parent: r.Parent, type: r.Row_Type,
    name: r.WBS === '1.1' ? 'Báo cáo hiện trạng & demo số hóa (Bản Excel mới)' : r.Task_Name,
    pic: r.PIC, support: r.Support_Units, deliverable: r.Deliverable,
    blocks: String(r.Focus_Blocks).split(/,\s*/).filter(Boolean),
    compartment: r.Compartment, layers: r.Layers_Scope,
    start: Number(r.Start_Day), end: Number(r.End_Day),
    startDateOverride: '', endDateOverride: '', autoRollup: r.Row_Type === 'phase',
    mode: r.Mode, priority: r.Priority,
    deps: String(r.Deps).split(/,\s*/).filter(Boolean),
    milestone: r.Milestone_Label, showGateLine: r.Show_Gate_Line === 'Có', notes: r.Alignment_Notes,
  }));
  newItems.push({
    period: 'Nhóm 4 · Dự kiến (25n)', wbs: '4.3', parent: '4', type: 'task',
    name: 'Nghiệm thu UAT toàn trình từ file Excel mới', pic: 'Tiểu ban Số hóa', support: 'Ban Thư ký',
    deliverable: 'Biên bản UAT', blocks: ['Giá'], compartment: 'Kiểm thử', layers: 'Nội bộ',
    start: 26, end: 30, startDateOverride: '', endDateOverride: '', autoRollup: false,
    mode: 'Gối đầu', priority: 'Cao', deps: ['4.2'], milestone: '', showGateLine: false, notes: '',
    cauPhan: 'Số hóa', maTB: 'TB-SH',
  });

  const okRes = post({
    action: 'syncGantt',
    syncKey,
    dataset: {
      overwriteStatus: false,
      config: {
        Project_Title: 'Kế hoạch SCP — Cập nhật từ Excel Web',
        Project_Subtitle: 'Đồng bộ trực tiếp từ /gantt/',
        Default_Start_Date: '2026-12-07',
        Weekend_Code: 11,
        Lead_Badge_Label: 'Đầu mối MVPs',
        Lead_Badge_Value: 'Tiểu ban Số hóa',
        Weekly_Heading: 'Lịch họp tuần tới',
        Weekly_Summary_Goal: 'Chốt MVPs',
      },
      holidays: [{ date: '2027-01-01', name: 'Tết Dương lịch 2027' }],
      blocksRef: g.sheet('Prioritized_Blocks_Ref').table(),
      meetings: g.sheet('Weekly_Meetings').table().map((m) => ({
        timeLabel: m.Time_Label, wbsLink: m.WBS_Link, sessionTitle: m.Session_Title,
        pic: m.PIC, supportUnits: m.Support_Units, deliverableGoal: m.Deliverable_Goal, accent: m.Accent,
      })),
      items: newItems,
    },
  });

  assert.equal(okRes.ok, true);
  assert.equal(okRes.items, 17);
  assert.equal(okRes.meetings, 4);
  assert.ok(okRes.updatedAt);

  // Master sheet giữ nguyên tiến độ 75% của task 1.1 theo khóa WBS và có task mới 4.3
  const t11 = g.sheet('Gantt_Database').table().find((r) => r.WBS === '1.1');
  assert.equal(t11.Task_Name, 'Báo cáo hiện trạng & demo số hóa (Bản Excel mới)');
  assert.equal(t11.TrangThai, 'Đang làm');
  assert.equal(t11.Pct_HoanThanh, 75);
  assert.equal(t11.Link_SanPham, 'https://sharepoint/live-doc');
  assert.ok(g.sheet('Gantt_Database').table().some((r) => r.WBS === '4.3'));

  // File Public tự động phản ánh ngay để Dashboard & Gantt đồng nhất 100%
  const pub = g.files[cfg.PUBLIC_SHEET_ID];
  assert.equal(pub.getSheetByName('P_Gantt_Database').table().length, 17);
  assert.ok(pub.getSheetByName('P_Gantt_Database').table().some((r) => r.WBS === '4.3'));
  assert.ok(pub.getSheetByName('P_Config_Metadata').table().some((r) => r.Key === 'Project_Title' && r.Value === 'Kế hoạch SCP — Cập nhật từ Excel Web'));
});

test('AC-36 3-level WBS formulas, yyyy-mm-dd date validation, and clearGanttData() preserve directory/config/webAppUrl', () => {
  const g = boot();
  // Import 3-level WBS where sub-task 2.4.1 is the LAST row of phase 2
  const res = g.ctx.importGanttPayload({
    config: { Default_Start_Date: '2026-12-07', Weekend_Code: 11, Project_Title: 'SCP 3-Level' },
    holidays: [{ date: '2027-01-01', name: 'Tết Dương lịch 2027' }],
    blocksRef: [],
    meetings: [{ timeLabel: 'T2 · 07/12', wbsLink: '2.4', sessionTitle: 'Họp thử nghiệm AI', pic: 'TB-SH', maHop: 'H-20261207-99', maTB: 'TB-SH', ngay: '2026-12-07', gioBatDau: '14:00' }],
    items: [
      { wbs: '2', parent: '', type: 'phase', period: 'Nhóm 2', name: 'Nền tảng lõi', start: 3, end: 3, autoRollup: true, priority: 'Đợt' },
      { wbs: '2.4', parent: '2', type: 'task', period: 'Nhóm 2', name: 'Nghiên cứu AI', start: 16, end: 20, autoRollup: true, priority: 'Cao' },
      { wbs: '2.4.1', parent: '2.4', type: 'task', period: 'Nhóm 2', name: 'AI lập TMĐT', start: 16, end: 26, autoRollup: false, priority: 'Đường găng' },
    ],
  });
  assert.equal(res.items, 3);
  const gd = g.sheet('Gantt_Database');
  // Phase 2 (row 2) rollup formulas must span row 3..4 (including descendant 2.4.1 on row 4!)
  assert.equal(gd.getFormula(2, 12), '=MIN(L3:L4)');
  assert.equal(gd.getFormula(2, 13), '=MAX(M3:M4)');
  // Sub-task 2.4.1 (row 4) Validation_Warning must reference parent row 3 (O$3 / P$3)
  assert.match(gd.getFormula(4, 23), /O\$3/);
  // Summary_Dashboard range uses yyyy-mm-dd and handles empty sheets safely
  assert.match(g.sheet('Summary_Dashboard').getFormula(10, 2), /yyyy-mm-dd/i);
  // ymdCell_ validates month/day strictly
  assert.equal(g.ctx.ymdCell_('2026-14-12'), '');
  assert.equal(g.ctx.ymdCell_('07/12/2026'), '2026-12-07');
  assert.equal(g.ctx.ymdCell_('2026/12/07'), '2026-12-07');

  // clearGanttData() clears 5 Gantt tabs + DiemDanh/KetLuan while preserving DM_ThanhVien, DM_TieuBan, CauHinh, webAppUrl
  hopKetLuan(g);
  g.sheet('DM_ThanhVien').put(2, 2, 'Nguyễn Văn Thật');
  const cleared = g.ctx.clearGanttData();
  assert.equal(cleared.publicUpdated, true);
  assert.equal(g.sheet('Gantt_Database').table().length, 0);
  assert.equal(g.sheet('Weekly_Meetings').table().length, 0);
  assert.equal(g.sheet('Prioritized_Blocks_Ref').table().length, 0);
  assert.equal(g.sheet('DiemDanh').table().length, 0);
  assert.equal(g.sheet('KetLuan').table().length, 0);
  assert.equal(g.sheet('DM_ThanhVien').table().find((m) => m['Mã TV'] === 'TV01')['Họ tên'], 'Nguyễn Văn Thật');
  assert.ok(g.sheet('DM_TieuBan').table().length > 0);
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  const pub = g.files[cfg.PUBLIC_SHEET_ID];
  assert.equal(pub.getSheetByName('P_Gantt_Database').table().length, 0);
  const tq = Object.fromEntries(pub.getSheetByName('P_TongQuan').table().map((r) => [r['Khóa'], r['Giá trị']]));
  assert.equal(tq.webAppUrl, 'https://script.google.com/macros/s/TEST/exec');
});

test('AC-37 webUrl_: prefers configured CauHinh.WEB_APP_URL over ScriptApp fallback and handles fallback failure cleanly', () => {
  const g = load({ now: '2026-12-07T09:00:00+07:00', webUrl: 'https://script.google.com/macros/s/STALE-DEV/dev' });
  g.ctx.setup();
  const cfgSh = g.sheet('CauHinh');
  const rowIdx = cfgSh.table().findIndex((r) => r['Khóa'] === 'WEB_APP_URL') + 2;
  assert.ok(rowIdx >= 2, 'WEB_APP_URL row must exist in CauHinh');

  // 1. Configured WEB_APP_URL takes precedence over ScriptApp.getService().getUrl()
  cfgSh.put(rowIdx, 2, 'https://script.google.com/macros/s/PROD-CONFIGURED/exec');
  g.ctx.publishPublic();
  const cfg = Object.fromEntries(cfgSh.table().map((r) => [r['Khóa'], r['Giá trị']]));
  const pub = g.files[cfg.PUBLIC_SHEET_ID];
  const tq1 = Object.fromEntries(pub.getSheetByName('P_TongQuan').table().map((r) => [r['Khóa'], r['Giá trị']]));
  assert.equal(tq1.webAppUrl, 'https://script.google.com/macros/s/PROD-CONFIGURED/exec');

  // 2. When WEB_APP_URL is blank, falls back to ScriptApp.getService().getUrl()
  cfgSh.put(rowIdx, 2, '   ');
  g.ctx.publishPublic();
  const tq2 = Object.fromEntries(pub.getSheetByName('P_TongQuan').table().map((r) => [r['Khóa'], r['Giá trị']]));
  assert.equal(tq2.webAppUrl, 'https://script.google.com/macros/s/STALE-DEV/dev');

  // 3. Negative case: blank WEB_APP_URL + ScriptApp.getService().getUrl() throws -> returns '' cleanly without crash
  const origGetService = g.ctx.ScriptApp.getService;
  g.ctx.ScriptApp.getService = () => ({ getUrl: () => { throw new Error('no web deployment'); } });
  try {
    assert.equal(g.ctx.webUrl_(), '');
    const comp = g.ctx.getComposerData();
    assert.match(String(comp.error || ''), /Chưa có địa chỉ ứng dụng web/i);
  } finally {
    g.ctx.ScriptApp.getService = origGetService;
  }
});

test('AC-38 DataValidation boxes: setup(), importGanttPayload(), and clearGanttData() apply and PRESERVE dropdowns across Gantt_Database, Weekly_Meetings, DM_TieuBan, and DM_ThanhVien', () => {
  const g = boot();
  const gd = g.sheet('Gantt_Database');
  const wm = g.sheet('Weekly_Meetings');

  // Verify required validation boxes exist after setup()
  const assertHasList = (sh, row, col, expectedSubset, label) => {
    const dv = sh.getRange(row, col).getDataValidation();
    assert.ok(dv, `${label} must have data validation`);
    assert.equal(dv.getCriteriaType(), 'VALUE_IN_LIST', `${label} must be VALUE_IN_LIST`);
    const vals = dv.getCriteriaValues()[0];
    for (const v of expectedSubset) assert.ok(vals.includes(v), `${label} missing choice ${v}`);
  };
  const assertHasRange = (sh, row, col, expectedSheet, label) => {
    const dv = sh.getRange(row, col).getDataValidation();
    assert.ok(dv, `${label} must have data validation`);
    assert.equal(dv.getCriteriaType(), 'VALUE_IN_RANGE', `${label} must be VALUE_IN_RANGE`);
    assert.ok(String(dv.getCriteriaValues()[0]).startsWith(expectedSheet + '!'), `${label} must reference ${expectedSheet}`);
  };

  // Row 2 is phase '1', Row 3 is task '1.1'
  assertHasList(gd, 3, 4, ['phase', 'task'], 'Gantt_Database.Row_Type');
  assertHasList(gd, 3, 18, ['Đường găng', 'Cao', 'Trung bình', 'Dự kiến'], 'Gantt_Database.Priority');
  assertHasList(gd, 3, 21, ['Có', 'Không'], 'Gantt_Database.Show_Gate_Line');
  assertHasList(gd, 3, 24, ['Quy trình', 'Dữ liệu', 'Số hóa'], 'Gantt_Database.CauPhan (task)');
  assert.ok(!gd.getRange(3, 24).getDataValidation().getCriteriaValues()[0].includes('Chung'), 'Task row CauPhan dropdown must NOT include Chung');
  assertHasList(gd, 2, 24, ['Chung', 'Quy trình', 'Dữ liệu', 'Số hóa'], 'Gantt_Database.CauPhan (phase)');
  assertHasRange(gd, 3, 25, 'DM_TieuBan', 'Gantt_Database.MaTB');
  assertHasRange(gd, 3, 26, 'DM_ThanhVien', 'Gantt_Database.PhuTrach_MaTV');
  assertHasList(gd, 3, 27, ['Chưa bắt đầu', 'Đang làm', 'Hoàn thành', 'Tạm dừng'], 'Gantt_Database.TrangThai');
  const pctRule = gd.getRange(3, 28).getDataValidation();
  assert.ok(pctRule && pctRule.getCriteriaType() === 'NUMBER_BETWEEN', 'Gantt_Database.Pct_HoanThanh must have 0-100 validation');
  assert.deepEqual(pctRule.getCriteriaValues(), [0, 100]);
  assertHasList(gd, 3, 31, ['Đạt lần đầu', 'Làm lại'], 'Gantt_Database.NghiemThu');

  // Weekly_Meetings dropdowns
  assertHasList(wm, 2, 7, ['gold', 'amber'], 'Weekly_Meetings.Accent');
  assertHasRange(wm, 2, 9, 'DM_TieuBan', 'Weekly_Meetings.MaTB');
  assertHasList(wm, 2, 13, ['Họp', 'Làm việc', 'Hạn nộp sản phẩm'], 'Weekly_Meetings.Loai');
  assertHasList(wm, 2, 16, ['Dự kiến', 'Đã họp', 'Hủy'], 'Weekly_Meetings.TrangThai_Hop');

  // Importing new Gantt payload (which clears sheet data) MUST preserve all validation boxes
  g.ctx.importGanttPayload({
    config: { Default_Start_Date: '2026-12-07', Weekend_Code: 11, Project_Title: 'Import Validation Check' },
    holidays: [],
    blocksRef: [],
    meetings: [{ timeLabel: 'T2 · 07/12', wbsLink: '1.1', sessionTitle: 'Họp thử', pic: 'TB-SH' }],
    items: [
      { wbs: '1', parent: '', type: 'phase', period: 'Nhóm 1', name: 'Nhóm 1', start: 1, end: 2, autoRollup: true, priority: 'Đợt' },
      { wbs: '1.1', parent: '1', type: 'task', period: 'Nhóm 1', name: 'Thiết kế luồng quy trình', compartment: 'Quy trình', start: 1, end: 2, priority: 'Cao' },
    ],
  });
  assertHasList(gd, 3, 24, ['Quy trình', 'Dữ liệu', 'Số hóa'], 'CauPhan dropdown preserved after importGanttPayload');
  assertHasRange(gd, 3, 25, 'DM_TieuBan', 'MaTB dropdown preserved after importGanttPayload');
  assertHasList(gd, 3, 27, ['Chưa bắt đầu', 'Hoàn thành'], 'TrangThai dropdown preserved after importGanttPayload');

  // clearGanttData() MUST preserve dropdowns on row 2+ for manual entry
  g.ctx.clearGanttData();
  assertHasList(gd, 2, 27, ['Chưa bắt đầu', 'Hoàn thành'], 'TrangThai dropdown preserved after clearGanttData');
  assertHasRange(gd, 2, 25, 'DM_TieuBan', 'MaTB dropdown preserved after clearGanttData');
});

test('AC-39 CauPhan enforcement on tasks, 3-level progress rollup, no double-counting in P_TieuBan, and onSheetEditHandler instant Public sync', () => {
  const g = boot();
  // Every seeded v4 task must have canonical CauPhan (never 'Chung' or empty)
  const v4Tasks = g.sheet('Gantt_Database').table().filter((r) => r.Row_Type === 'task');
  for (const t of v4Tasks) {
    assert.ok(['Quy trình', 'Dữ liệu', 'Số hóa'].includes(t.CauPhan), `v4 task ${t.WBS} CauPhan must be canonical, got "${t.CauPhan}"`);
  }

  // Import a 3-level WBS where tasks arrive with blank or 'Chung' CauPhan (simulating uploaded Excel)
  g.ctx.importGanttPayload({
    config: { Default_Start_Date: '2026-12-07', Weekend_Code: 11, Project_Title: 'SCP 3-Level Progress' },
    holidays: [],
    blocksRef: [],
    meetings: [],
    overwriteStatus: true,
    items: [
      { wbs: '2', parent: '', type: 'phase', period: 'Nhóm 2', name: 'Nền tảng lõi số hóa', start: 1, end: 10, autoRollup: true, priority: 'Đợt', cauPhan: 'Chung' },
      { wbs: '2.3', parent: '2', type: 'task', period: 'Nhóm 2', name: 'Tích hợp hệ sinh thái CNTT', compartment: 'Công nghệ & Tích hợp', pic: 'Tiểu ban Số hóa', start: 1, end: 10, autoRollup: true, priority: 'Đợt', cauPhan: 'Chung' },
      { wbs: '2.3.1', parent: '2.3', type: 'task', period: 'Nhóm 2', name: 'Tích hợp ECM', compartment: 'Dữ liệu & Công nghệ', pic: 'Tiểu ban Số hóa', start: 1, end: 5, priority: 'Cao', cauPhan: '', maTB: 'TB-SH', trangThai: 'Đang làm', pct: 40 },
      { wbs: '2.3.2', parent: '2.3', type: 'task', period: 'Nhóm 2', name: 'Tích hợp Data Platform & Master Data 4 thư viện', compartment: 'Dữ liệu & Công nghệ', pic: 'Tiểu ban Số hóa', start: 1, end: 10, priority: 'Đường găng', cauPhan: 'Chung', maTB: 'TB-DL', trangThai: 'Hoàn thành', pct: 100 },
      { wbs: '2.5', parent: '2', type: 'task', period: 'Nhóm 2', name: 'Thiết kế luồng quy trình E2E', compartment: 'Quy trình', pic: 'Tiểu ban Quy trình', start: 2, end: 8, priority: 'Cao', cauPhan: '', maTB: 'TB-QT', trangThai: 'Chưa bắt đầu', pct: 0 },
    ],
  });

  const rows = g.sheet('Gantt_Database').table();
  const byWbs = Object.fromEntries(rows.map((r) => [r.WBS, r]));
  // Tasks must NEVER stay 'Chung' or blank
  for (const w of ['2.3', '2.3.1', '2.3.2', '2.5']) {
    assert.ok(['Quy trình', 'Dữ liệu', 'Số hóa'].includes(byWbs[w].CauPhan), `Task ${w} must have canonical CauPhan, got "${byWbs[w].CauPhan}"`);
  }
  assert.equal(byWbs['2'].CauPhan, 'Chung');
  assert.equal(byWbs['2.3.2'].CauPhan, 'Dữ liệu');
  assert.equal(byWbs['2.5'].CauPhan, 'Quy trình');

  // Rollup formulas on summary task 2.3 and phase 2
  const gd = g.sheet('Gantt_Database');
  assert.match(gd.getFormula(3, 28), /AVERAGE\(AB4,AB5\)/);
  assert.match(gd.getFormula(2, 28), /AVERAGE\(.*AB4.*AB5.*AB6.*\)/);

  // Public P_TieuBan must count ONLY leaf tasks (3 leaf tasks: 2.3.1, 2.3.2, 2.5), NOT double-count summary task 2.3!
  const cfg = Object.fromEntries(g.sheet('CauHinh').table().map((r) => [r['Khóa'], r['Giá trị']]));
  const pub = g.files[cfg.PUBLIC_SHEET_ID];
  const pTB = pub.getSheetByName('P_TieuBan').table();
  const tbSH = pTB.find((t) => t.ma === 'TB-SH');
  assert.equal(Number(tbSH.soDV), 1, 'TB-SH has 1 leaf task (2.3.1), must not double-count summary task 2.3');
  const pGD = pub.getSheetByName('P_Gantt_Database').table();
  assert.equal(pGD.find((r) => r.WBS === '2.3').Is_Summary, 'Có');
  assert.equal(pGD.find((r) => r.WBS === '2.3.1').Is_Summary, 'Không');

  // onSheetEditHandler: editing Pct_HoanThanh or TrangThai in Gantt_Database updates Public immediately
  assert.equal(typeof g.ctx.onSheetEditHandler, 'function', 'onSheetEditHandler must be defined');
  gd.put(4, 28, 80); // 2.3.1 Pct_HoanThanh = 80
  g.ctx.onSheetEditHandler({ range: gd.getRange(4, 28, 1, 1) });
  const pGD2 = pub.getSheetByName('P_Gantt_Database').table();
  assert.equal(Number(pGD2.find((r) => r.WBS === '2.3.1').Pct_HoanThanh), 80);

  // Editing TrangThai to 'Hoàn thành' auto-sets Pct_HoanThanh to 100
  gd.put(6, 27, 'Hoàn thành'); // 2.5 TrangThai
  g.ctx.onSheetEditHandler({ range: gd.getRange(6, 27, 1, 1) });
  assert.equal(gd.get(6, 28), 100);
  assert.equal(Number(pub.getSheetByName('P_Gantt_Database').table().find((r) => r.WBS === '2.5').Pct_HoanThanh), 100);

  // Hoàn thành ⇔ 100%: gõ 100% thì tự thành Hoàn thành; rời Hoàn thành thì % xuống dưới 100
  gd.put(4, 28, 100); // 2.3.1 Pct = 100
  g.ctx.onSheetEditHandler({ range: gd.getRange(4, 28, 1, 1) });
  assert.equal(gd.get(4, 27), 'Hoàn thành');
  gd.put(4, 27, 'Đang làm');
  g.ctx.onSheetEditHandler({ range: gd.getRange(4, 27, 1, 1) });
  assert.equal(gd.get(4, 28), 99);
  gd.put(4, 28, 60);
  gd.put(6, 28, 60); // 2.5 đang Hoàn thành mà % hạ xuống → Đang làm
  g.ctx.onSheetEditHandler({ range: gd.getRange(6, 28, 1, 1) });
  assert.equal(gd.get(6, 27), 'Đang làm');
});






test('AC-63 nạp lại Gantt khi dòng phase/task đổi chỗ: không vướng ô chọn Cấu phần cũ theo vị trí (lỗi "X22 violates the data validation")', () => {
  const g = boot();
  const gd = g.sheet('Gantt_Database');
  const head = gd.table();
  // Đặt 1 nhóm phase mới lên đầu để mọi dòng dịch xuống 1: phase ("Chung") rơi vào ô từng chỉ nhận Quy trình/Dữ liệu/Số hóa
  const items = [{ wbs: '0', type: 'phase', name: 'Quickwin', start: 1, end: 3, cauPhan: 'Chung' }]
    .concat(head.map((r) => ({
      wbs: String(r.WBS), parent: String(r.Parent || ''), type: r.Row_Type, name: r.Task_Name, pic: r.PIC,
      start: Number(r.Start_Day) || 1, end: Number(r.End_Day) || 1, cauPhan: r.CauPhan, maTB: r.MaTB,
    })));
  items.push({ wbs: '0.1', parent: '0', type: 'task', name: 'Việc nhanh', start: 1, end: 3, cauPhan: 'Số hóa', trangThai: 'Đang làm', pct: 100 });
  const res = g.ctx.importGanttPayload({ items, meetings: [], overwriteStatus: true });
  assert.equal(res.items, head.length + 2);
  const after = gd.table();
  assert.equal(after[0].WBS, '0');
  assert.equal(after[0].CauPhan, 'Chung');
  const q = after.find((r) => r.WBS === '0.1');
  assert.deepEqual([q.TrangThai, Number(q.Pct_HoanThanh)], ['Hoàn thành', 100], '100% ⇒ Hoàn thành khi nạp');
  // Ô chọn được cài lại đúng theo dòng: dòng phase nhận "Chung", dòng task thì không
  const cp = 24;
  assert.ok(gd.getRange(2, cp).getDataValidation().getCriteriaValues()[0].indexOf('Chung') >= 0);
  const taskRow = after.findIndex((r) => r.Row_Type === 'task') + 2;
  assert.equal(gd.getRange(taskRow, cp).getDataValidation().getCriteriaValues()[0].indexOf('Chung'), -1);
});

test('AC-64 BaoCao_Tuan: nạp "Chưa nhận được thông tin" ra Sheet + Public; thành viên cập nhật thì tự thành "Đã nhận"; % không bị đụng', () => {
  const g = boot();
  const gd = g.sheet('Gantt_Database');
  const items = gd.table().map((r) => ({
    wbs: String(r.WBS), parent: String(r.Parent || ''), type: r.Row_Type, name: r.Task_Name, pic: r.PIC,
    start: Number(r.Start_Day) || 1, end: Number(r.End_Day) || 1, cauPhan: r.CauPhan, maTB: r.MaTB,
    baoCaoTuan: String(r.WBS) === '1.1' ? 'Chưa nhận được thông tin' : '',
  }));
  g.ctx.importGanttPayload({ items, meetings: [] });
  const r11 = gd.table().find((r) => r.WBS === '1.1');
  assert.equal(r11.BaoCao_Tuan, 'Chưa nhận được thông tin');
  const pub = g.ctx.SpreadsheetApp.openById(g.sheet('CauHinh').table().find((r) => r['Khóa'] === 'PUBLIC_SHEET_ID')['Giá trị']);
  const p11 = pub.getSheetByName('P_Gantt_Database').table().find((r) => r.WBS === '1.1');
  assert.equal(p11.BaoCao_Tuan, 'Chưa nhận được thông tin');
  assert.equal(Number(p11.Pct_HoanThanh), 0, 'cờ báo cáo không ghi vào ô %');
  // Nạp lại không kèm cờ → giữ cờ cũ theo WBS
  g.ctx.importGanttPayload({ items: items.map((x) => Object.assign({}, x, { baoCaoTuan: '' })), meetings: [] });
  assert.equal(gd.table().find((r) => r.WBS === '1.1').BaoCao_Tuan, 'Chưa nhận được thông tin');
  g.submit('F_CapNhat', {
    'Họ tên': 'TV07 – Thành viên mẫu 7',
    'Đầu việc': '1.1 – Báo cáo hiện trạng & demo số hóa',
    'Trạng thái': 'Đang làm',
    '% hoàn thành': '30',
    'Việc đã làm trong tuần': 'Gửi báo cáo tuần',
  });
  assert.equal(gd.table().find((r) => r.WBS === '1.1').BaoCao_Tuan, 'Đã nhận');
});

test('AC-65 WBS/Parent ghi dạng văn bản (@) để Google Sheets không đổi "4.10" thành 4.1', () => {
  const g = boot();
  const gd = g.sheet('Gantt_Database');
  const items = gd.table().map((r) => ({ wbs: String(r.WBS), parent: String(r.Parent || ''), type: r.Row_Type, name: r.Task_Name,
    start: Number(r.Start_Day) || 1, end: Number(r.End_Day) || 1, cauPhan: r.CauPhan, maTB: r.MaTB }));
  items.push({ wbs: '4.10', parent: '4', type: 'task', name: 'Việc số 10', start: 1, end: 2, cauPhan: 'Số hóa' });
  g.ctx.importGanttPayload({ items, meetings: [] });
  const row = gd.table().findIndex((r) => r.WBS === '4.10') + 2;
  assert.ok(row >= 2);
  assert.equal(gd.getRange(row, 2).getNumberFormat(), '@');
  assert.equal(gd.getRange(row, 3).getNumberFormat(), '@');
});
