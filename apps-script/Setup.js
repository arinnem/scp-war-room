/**
 * Chạy setup() MỘT LẦN từ trình soạn thảo Apps Script (chọn hàm setup → Chạy).
 * Có thể chạy lại an toàn: chỉ tạo phần còn thiếu, không xóa dữ liệu.
 */
function setup() {
  var ss = ss_();
  ss.setSpreadsheetTimeZone(TZ);
  Object.keys(SH).forEach(function (k) { ensureSheet_(SH[k]); });
  formats_(); // định dạng trước khi ghi mẫu để ngày/giờ giữ dạng chữ
  seed_();
  var cfg = cfg_();
  if (!cfg['PUBLIC_SHEET_ID']) {
    var pub = SpreadsheetApp.create('SCP War Room – Public (dữ liệu dashboard)');
    pub.setSpreadsheetTimeZone(TZ);
    DriveApp.getFileById(pub.getId()).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    setCfg_('PUBLIC_SHEET_ID', pub.getId());
  }
  if (!cfg['DONGGOP_SHEET_ID']) {
    var dg = SpreadsheetApp.create('SCP War Room – Đóng góp thành viên (HẠN CHẾ: Ban Triển khai + TT&KSRR)');
    dg.setSpreadsheetTimeZone(TZ);
    var hd = dg.getSheets()[0].setName('HuongDan');
    hd.getRange(1, 1, 6, 1).setValues([
      ['File này chỉ chia sẻ cho Ban Triển khai dự án và Tiểu ban Thanh tra & KSRR. Không chia sẻ công khai.'],
      ['Tab "Tuan dd-mm-yyyy": hệ thống tự tính chiều thứ Sáu; TT&KSRR ghi Nhận xét và đổi Trạng thái duyệt thành "Đã duyệt".'],
      ['Tab "GhiNhanChuDong": hệ thống chép mục "Đóng góp thêm" từ form cập nhật hằng ngày; TT&KSRR ghi Có/Không ở cột Duyệt.'],
      ['Trọng số: tham gia họp 30 · đúng deadline 30 · đúng sản phẩm 30 · chủ động 10 (sửa ở tab CauHinh của file chính).'],
      ['Đúng deadline gồm cả hạn đầu việc và hạn xác nhận; xác nhận "mặc nhiên" tính là không phản hồi đúng hạn.'],
      ['Chỉ số không có dữ liệu trong kỳ được bỏ qua và trọng số chia lại cho các chỉ số còn lại.'],
    ]);
    var cd = dg.insertSheet('GhiNhanChuDong');
    cd.getRange(1, 1, 1, 5).setValues([['Thời điểm', 'Mã TV', 'Nội dung đóng góp thêm', 'Duyệt (Có/Không)', 'Ghi chú TT&KSRR']]).setFontWeight('bold').setBackground('#f5efe0');
    cd.setFrozenRows(1);
    setCfg_('DONGGOP_SHEET_ID', dg.getId());
  }
  var c0 = cfg_(), du = String(c0['DASHBOARD_URL'] || '');
  if (du && du.indexOf('sheet=') < 0) setCfg_('DASHBOARD_URL', du + (du.indexOf('?') < 0 ? '?' : '&') + 'sheet=' + c0['PUBLIC_SHEET_ID']);
  createForms_();
  installTriggers_();
  refreshFormChoices();
  publishPublic();
  var c = cfg_();
  var msg = 'Đã cài đặt xong.\n\nForm cập nhật hằng ngày: ' + c['FORM_CAP_NHAT_URL'] + '\nForm đăng ký lịch tuần: ' + c['FORM_LICH_URL'] +
    '\nForm kết luận họp: ' + c['FORM_KET_LUAN_URL'] + '\nDashboard: ' + c['DASHBOARD_URL'] +
    '\n\nBước tiếp theo: Triển khai → Triển khai mới → Ứng dụng web (Thực thi: Tôi; Ai có quyền truy cập: Bất kỳ ai).';
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { /* chạy từ trình soạn thảo */ }
  return msg;
}

function ensureSheet_(def) {
  var ss = ss_(), s = ss.getSheetByName(def.name);
  if (!s) s = ss.insertSheet(def.name);
  if (s.getLastRow() === 0) {
    s.getRange(1, 1, 1, def.head.length).setValues([def.head]).setFontWeight('bold').setBackground('#f5efe0').setWrap(true);
    s.setFrozenRows(1);
  }
  return s;
}
function isEmpty_(def) { return sheet_(def).getLastRow() < 2; }
function vnDate_(ymd) { var p = ymd.split('-'); return new Date(+p[0], +p[1] - 1, +p[2], 17, 0, 0); }

function seed_() {
  if (isEmpty_(SH.CAU_HINH)) append_(SH.CAU_HINH, [
    ['HOP_THU_CHUNG', 'scp.hub@sungroup.com.vn', 'Luôn CC trong mọi email; là bằng chứng đã gửi'],
    ['GIO_HET_HAN', '17:00', 'Giờ hết hạn xác nhận trong ngày làm việc cuối'],
    ['NHAC_TRUOC_NGAY', 1, 'Soạn email nhắc khi còn số ngày làm việc này'],
    ['TRONG_SO_HOP', 30, 'Trọng số tham gia họp'], ['TRONG_SO_DEADLINE', 30, 'Trọng số đúng deadline'],
    ['TRONG_SO_SANPHAM', 30, 'Trọng số đúng sản phẩm'], ['TRONG_SO_CHUDONG', 10, 'Trọng số chủ động / đóng góp thêm'],
    ['DASHBOARD_URL', 'https://arinnem.github.io/scp-war-room/dashboard/', 'Sau setup: thêm ?sheet=<PUBLIC_SHEET_ID>'],
    ['WEB_APP_URL', '', 'Tự lấy sau khi Triển khai ứng dụng web; chỉ điền tay nếu cần'],
  ].map(function (r) { return { 'Khóa': r[0], 'Giá trị': r[1], 'Ghi chú': r[2] }; }));
  if (isEmpty_(SH.LOAI_XN)) append_(SH.LOAI_XN, [
    ['KLH', 'Kết luận cuộc họp', 2, 'Có'], ['YCNV', 'Yêu cầu nghiệp vụ', 3, 'Có'], ['NTSP', 'Nghiệm thu sản phẩm', 3, 'Có'],
  ].map(function (r) { return { 'Mã loại': r[0], 'Tên loại': r[1], 'SLA (ngày làm việc)': r[2], 'Cho phép mặc nhiên đồng ý': r[3] }; }));
  if (isEmpty_(SH.NGAY_NGHI)) append_(SH.NGAY_NGHI, [{ 'Ngày (YYYY-MM-DD)': '2027-01-01', 'Lý do': 'Tết Dương lịch (bổ sung lịch nghỉ Tết Nguyên đán khi có thông báo)' }]);
  if (isEmpty_(SH.TIEU_BAN)) append_(SH.TIEU_BAN, [
    ['TB-BTK', 'Ban Triển khai dự án', 'Chung'], ['TB-QT', 'Tiểu ban Quy trình', 'Quy trình'], ['TB-DL', 'Tiểu ban Dữ liệu', 'Dữ liệu'],
    ['TB-SH', 'Tiểu ban Số hóa', 'Số hóa'], ['TB-TT', 'Tiểu ban Thanh tra & KSRR', 'Chung'], ['TB-TK', 'Tổ Thư ký dự án SCP', 'Chung'],
  ].map(function (r) { return { 'Mã TB': r[0], 'Tên tiểu ban': r[1], 'Cấu phần chính': r[2], 'Ghi chú': 'MẪU – sửa theo quyết định' }; }));
  if (isEmpty_(SH.THANH_VIEN)) {
    var tv = [
      ['TV01', 'TB-BTK', 'Trưởng ban', 'Trưởng Ban Triển khai', 'Có'], ['TV02', 'TB-QT', 'Trưởng tiểu ban', 'Trưởng Tiểu ban Quy trình', 'Có'],
      ['TV03', 'TB-QT', 'Thành viên', '', 'Không'], ['TV04', 'TB-DL', 'Trưởng tiểu ban', 'Trưởng Tiểu ban Dữ liệu', 'Có'],
      ['TV05', 'TB-DL', 'Thành viên', '', 'Không'], ['TV06', 'TB-SH', 'Trưởng tiểu ban', 'Trưởng Tiểu ban Số hóa', 'Có'],
      ['TV07', 'TB-SH', 'Thành viên', '', 'Không'], ['TV08', 'TB-TT', 'Trưởng tiểu ban', 'Trưởng Tiểu ban Thanh tra & KSRR', 'Có'],
      ['TV09', 'TB-TK', 'Thư ký', 'Tổ Thư ký dự án SCP', 'Không'], ['TV10', 'TB-SH', 'Thành viên', '', 'Không'],
    ];
    append_(SH.THANH_VIEN, tv.map(function (r, i) {
      return { 'Mã TV': r[0], 'Họ tên': 'Thành viên mẫu ' + (i + 1), 'Email': r[0].toLowerCase() + '@example.com', 'Mã TB': r[1], 'Vai trò': r[2],
        'Chức danh trong email': r[3], 'Ban Triển khai': r[4], 'Đang hoạt động': 'Có' };
    }));
  }
  if (isEmpty_(SH.DAU_VIEC)) {
    var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    var plus = function (n) { return vnDate_(Core.addWorkingDays(today, n, [])); };
    var minus = function (n) { return vnDate_(Core.subWorkingDays(today, n, [])); };
    var dv = [
      ['DV-001', 'Chốt danh mục 33 luồng E2E', 'Quy trình', 'TB-QT', 'TV03', 'Danh mục luồng E2E (Excel)', minus(2), 'Đang làm', 70],
      ['DV-002', 'Mô tả chi tiết luồng Thanh toán', 'Quy trình', 'TB-QT', 'TV02', 'Tài liệu luồng (Word)', plus(4), 'Đang làm', 30],
      ['DV-003', 'Danh mục dữ liệu chủ dự án', 'Dữ liệu', 'TB-DL', 'TV05', 'Danh mục dữ liệu chủ (Excel)', plus(3), 'Đang làm', 50],
      ['DV-004', 'Từ điển dữ liệu hợp đồng', 'Dữ liệu', 'TB-DL', 'TV04', 'Từ điển dữ liệu', plus(8), 'Chưa bắt đầu', 0],
      ['DV-005', 'BRD phân hệ Thiết kế', 'Số hóa', 'TB-SH', 'TV07', 'BRD (Word)', minus(1), 'Đang làm', 60],
      ['DV-006', 'Khung SRS nền tảng SCP', 'Số hóa', 'TB-SH', 'TV10', 'SRS khung', plus(6), 'Đang làm', 20],
    ];
    append_(SH.DAU_VIEC, dv.map(function (r) {
      return { 'Mã ĐV': r[0], 'Tên đầu việc': r[1], 'Cấu phần': r[2], 'Mã TB': r[3], 'Phụ trách (Mã TV)': r[4], 'Sản phẩm yêu cầu': r[5],
        'Ngày giao': vnDate_(today), 'Hạn hoàn thành': r[6], 'Trạng thái': r[7], '% hoàn thành': r[8], 'Ghi chú': 'MẪU' };
    }));
  }
  if (isEmpty_(SH.HOP)) {
    var t = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), n1 = Core.addWorkingDays(t, 1, []), n2 = Core.addWorkingDays(t, 2, []);
    append_(SH.HOP, [
      { 'Mã họp': 'H-' + n1.replace(/-/g, '') + '-01', 'Tiêu đề': 'Họp Tiểu ban Số hóa – rà soát BRD', 'Mã TB chủ trì': 'TB-SH', 'Ngày': n1, 'Giờ bắt đầu': '09:00', 'Giờ kết thúc': '10:30',
        'Địa điểm / Link': 'Teams', 'Thành phần (Mã TV, cách nhau dấu phẩy)': 'TV06, TV07, TV10', 'Trạng thái': 'Dự kiến' },
      { 'Mã họp': 'H-' + n2.replace(/-/g, '') + '-01', 'Tiêu đề': 'Họp Ban Triển khai – giao ban tuần', 'Mã TB chủ trì': 'TB-BTK', 'Ngày': n2, 'Giờ bắt đầu': '14:00', 'Giờ kết thúc': '15:30',
        'Địa điểm / Link': 'Phòng họp', 'Thành phần (Mã TV, cách nhau dấu phẩy)': 'TV01, TV02, TV04, TV06, TV08, TV09', 'Trạng thái': 'Dự kiến' },
    ]);
  }
}

function formats_() {
  var rule = function (list) { return SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(false).build(); };
  var col = function (def, name) { return def.head.indexOf(name) + 1; };
  var dv = sheet_(SH.DAU_VIEC);
  dv.getRange(2, col(SH.DAU_VIEC, 'Trạng thái'), 500, 1).setDataValidation(rule(TRANG_THAI_DV));
  dv.getRange(2, col(SH.DAU_VIEC, 'Cấu phần'), 500, 1).setDataValidation(rule(['Quy trình', 'Dữ liệu', 'Số hóa', 'Chung']));
  dv.getRange(2, col(SH.DAU_VIEC, 'Nghiệm thu'), 500, 1).setDataValidation(rule(['Đạt lần đầu', 'Làm lại']));
  dv.getRange(2, col(SH.DAU_VIEC, 'Hạn hoàn thành'), 500, 1).setNumberFormat('dd/MM/yyyy');
  dv.getRange(2, col(SH.DAU_VIEC, 'Ngày giao'), 500, 1).setNumberFormat('dd/MM/yyyy');
  dv.getRange(2, col(SH.DAU_VIEC, 'Ngày hoàn thành'), 500, 1).setNumberFormat('dd/MM/yyyy');
  sheet_(SH.DIEM_DANH).getRange(2, 3, 1000, 1).setDataValidation(rule(TINH_TRANG_HOP));
  var xn = sheet_(SH.XAC_NHAN);
  ['Tạo lúc', 'Hạn', 'Gửi lúc', 'Kết quả lúc'].forEach(function (h) { xn.getRange(2, col(SH.XAC_NHAN, h), 2000, 1).setNumberFormat('HH:mm dd/MM/yyyy'); });
  xn.getRange(2, col(SH.XAC_NHAN, 'Token'), 2000, 1).setFontColor('#9aa5b1');
  sheet_(SH.HOP).getRange(2, col(SH.HOP, 'Ngày'), 500, 1).setNumberFormat('@');
  sheet_(SH.LICH_TUAN).getRange(2, 1, 1000, 2).setNumberFormat('@');
  sheet_(SH.HOP).getRange(2, col(SH.HOP, 'Giờ bắt đầu'), 500, 2).setNumberFormat('@');
}

function createForms_() {
  var ss = ss_(), cfg = cfg_();
  var mk = function (key, title, desc, tab, build) {
    if (cfg[key + '_ID']) return;
    var before = ss.getSheets().map(function (s) { return s.getSheetId(); });
    var f = FormApp.create(title).setDescription(desc).setCollectEmail(false).setAllowResponseEdits(false).setLimitOneResponsePerUser(false)
      .setConfirmationMessage('Đã ghi nhận. Cảm ơn anh/chị!');
    build(f);
    f.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    SpreadsheetApp.flush();
    var added = ss.getSheets().filter(function (s) { return before.indexOf(s.getSheetId()) < 0; })[0];
    if (added) added.setName(tab);
    setCfg_(key + '_ID', f.getId());
    setCfg_(key + '_URL', f.getPublishedUrl());
  };
  var req = function (it) { return it.setRequired(true); };
  mk('FORM_CAP_NHAT', 'SCP – Cập nhật công việc hằng ngày',
    'Mỗi thành viên cập nhật trước 16:30 hằng ngày, mỗi đầu việc một lần gửi. Chọn "Hoàn thành – gửi nghiệm thu" khi sản phẩm đã xong: hệ thống tự tạo yêu cầu nghiệm thu gửi Trưởng tiểu ban.',
    FORM_TAB.CAP_NHAT, function (f) {
      req(f.addListItem().setTitle('Họ tên').setChoiceValues(['(đang cập nhật)']));
      req(f.addListItem().setTitle('Đầu việc').setChoiceValues(['(đang cập nhật)']));
      req(f.addListItem().setTitle('Trạng thái').setChoiceValues(['Chưa bắt đầu', 'Đang làm', 'Hoàn thành – gửi nghiệm thu', 'Tạm dừng']));
      f.addTextItem().setTitle('% hoàn thành').setHelpText('Số từ 0 đến 100')
        .setValidation(FormApp.createTextValidation().requireNumberBetween(0, 100).setHelpText('Nhập số từ 0 đến 100').build());
      f.addTextItem().setTitle('Link sản phẩm').setHelpText('Link SharePoint/OneDrive của sản phẩm (nếu có)');
      req(f.addParagraphTextItem().setTitle('Việc đã làm hôm nay'));
      f.addParagraphTextItem().setTitle('Vướng mắc / đề xuất');
      f.addParagraphTextItem().setTitle('Đóng góp thêm ngoài việc được giao').setHelpText('Ý kiến, rủi ro phát hiện, hỗ trợ tiểu ban khác… Tiểu ban Thanh tra & KSRR sẽ xem xét ghi nhận.');
    });
  mk('FORM_LICH', 'SCP – Đăng ký lịch tuần tới',
    'Thư ký các tiểu ban đăng ký lịch họp, lịch làm việc, hạn nộp của tuần tiếp theo trước 12:00 thứ Sáu. Mỗi lần gửi một mục; bấm "Gửi câu trả lời khác" để đăng ký tiếp.',
    FORM_TAB.LICH, function (f) {
      req(f.addListItem().setTitle('Tiểu ban').setChoiceValues(['(đang cập nhật)']));
      req(f.addDateItem().setTitle('Ngày'));
      req(f.addTextItem().setTitle('Giờ (HH:mm)').setValidation(FormApp.createTextValidation().requireTextMatchesPattern('^([01]\\d|2[0-3]):[0-5]\\d$').setHelpText('Nhập dạng 09:00').build()));
      req(f.addTextItem().setTitle('Nội dung'));
      req(f.addListItem().setTitle('Loại').setChoiceValues(['Họp', 'Làm việc', 'Hạn nộp sản phẩm']));
      f.addTextItem().setTitle('Địa điểm / Link');
    });
  mk('FORM_KET_LUAN', 'SCP – Biên bản: điểm danh và kết luận cuộc họp',
    'Thư ký gửi trong vòng 24 giờ sau cuộc họp. Người không được chọn ở 3 mục điểm danh mà có trong thành phần mời sẽ ghi "Vắng không phép". Nếu chọn người cần xác nhận, hệ thống tự tạo mã XN để Tổ Thư ký gửi email xác nhận.',
    FORM_TAB.KET_LUAN, function (f) {
      req(f.addListItem().setTitle('Cuộc họp').setChoiceValues(['(đang cập nhật)']));
      f.addTextItem().setTitle('Tiêu đề họp phát sinh');
      f.addListItem().setTitle('Tiểu ban chủ trì').setChoiceValues(['(đang cập nhật)']);
      req(f.addCheckboxItem().setTitle('Có mặt').setChoiceValues(['(đang cập nhật)']));
      f.addCheckboxItem().setTitle('Đến muộn').setChoiceValues(['(đang cập nhật)']);
      f.addCheckboxItem().setTitle('Vắng có phép').setChoiceValues(['(đang cập nhật)']);
      req(f.addParagraphTextItem().setTitle('Kết luận (mỗi dòng một kết luận)'));
      f.addCheckboxItem().setTitle('Người cần xác nhận kết luận').setChoiceValues(['(đang cập nhật)']);
    });
}

function installTriggers_() {
  var keep = { onFormSubmitHandler: 1, hourlyJob: 1, weeklyScore: 1 };
  ScriptApp.getProjectTriggers().forEach(function (t) { if (keep[t.getHandlerFunction()]) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onFormSubmitHandler').forSpreadsheet(ss_()).onFormSubmit().create();
  ScriptApp.newTrigger('hourlyJob').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('weeklyScore').timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(15).inTimezone(TZ).create();
}
