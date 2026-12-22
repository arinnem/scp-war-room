/**
 * SCP War Room — Phiếu cập nhật tuần bằng Excel (.xlsx). Thuần JS, không gọi dịch vụ Google (chạy được cả Apps Script lẫn Node).
 *
 *  - buildXlsx(model)  → mảng byte của file .xlsx (zip "stored", không nén) gồm sheet CapNhatTuan + sheet ẩn _meta,
 *    có dropdown Trạng thái / Mức rủi ro, ô ngày dd/mm/yyyy, cột chỉ đọc tô xám, cố định tiêu đề.
 *  - parse(files)      → đọc lại file người dùng đã điền và lưu bằng Excel / Google Sheets / LibreOffice
 *    (files = { 'xl/workbook.xml': '<xml…>', … } — phần giải nén do Utilities.unzip đảm nhiệm trên Apps Script).
 *  - toBase64(bytes)   → chuỗi base64 để trang web tải file về.
 *
 * Không chứa email, token hay bí mật nào: _meta chỉ ghi Mã TV để đối chiếu với link cá nhân lúc nộp.
 */
var Phieu = (function () {
  var SHEET = 'CapNhatTuan';
  var META = '_meta';
  var MAGIC = 'SCP_PHIEU_CAP_NHAT_TUAN';
  var TRANG_THAI = ['Chưa bắt đầu', 'Đang làm', 'Hoàn thành – gửi nghiệm thu', 'Tạm dừng'];
  var RUI_RO = ['Xanh', 'Vàng', 'Đỏ'];
  // k: khóa nội bộ · h: tiêu đề cột (dùng để đọc lại, không phụ thuộc thứ tự) · ro: chỉ đọc · date/num/list: kiểu ô
  var COLS = [
    { k: 'wbs', h: 'WBS', w: 9, ro: true },
    { k: 'ten', h: 'Đầu việc', w: 42, ro: true },
    { k: 'tb', h: 'Tiểu ban', w: 14, ro: true },
    { k: 'han', h: 'Hạn kế hoạch', w: 13, ro: true, date: true },
    { k: 'ttCu', h: 'Trạng thái hiện tại', w: 16, ro: true },
    { k: 'tt', h: 'Trạng thái', w: 24, list: TRANG_THAI },
    { k: 'pct', h: '% hoàn thành', w: 11, num: true },
    { k: 'viec', h: 'Việc đã làm trong tuần', w: 40 },
    { k: 'buoc', h: 'Bước tiếp theo', w: 36 },
    { k: 'ngay', h: 'Ngày dự kiến xong', w: 14, date: true },
    { k: 'rui', h: 'Mức rủi ro', w: 11, list: RUI_RO },
    { k: 'vuong', h: 'Vướng mắc / cần tiểu ban nào hỗ trợ', w: 36 },
    { k: 'link', h: 'Link sản phẩm', w: 30 },
  ];
  var TT_COL = COLS.map(function (c) { return c.k; }).indexOf('tt');
  var HEAD_ROW = 3; // dòng 1: tiêu đề · dòng 2: hướng dẫn · dòng 3: tên cột · dữ liệu từ dòng 4

  // ───────────── tiện ích ─────────────
  function xesc(s) {
    return String(s == null ? '' : s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '')
      .replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; });
  }
  function xunesc(s) {
    return String(s).replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, function (m, e) {
      var l = e.toLowerCase();
      if (l === 'amp') return '&'; if (l === 'lt') return '<'; if (l === 'gt') return '>'; if (l === 'quot') return '"'; if (l === 'apos') return "'";
      var n = l.charAt(1) === 'x' ? parseInt(l.slice(2), 16) : parseInt(l.slice(1), 10);
      return isFinite(n) ? String.fromCodePoint(n) : m;
    });
  }
  function colName(i) { var s = ''; i++; while (i > 0) { var r = (i - 1) % 26; s = String.fromCharCode(65 + r) + s; i = Math.floor((i - 1) / 26); } return s; }
  function colIndex(ref) { var m = /^([A-Z]+)/.exec(ref); var n = 0; for (var i = 0; i < m[1].length; i++) n = n * 26 + (m[1].charCodeAt(i) - 64); return n - 1; }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function isValidYmd(y, m, d) { var t = new Date(Date.UTC(y, m - 1, d)); return t.getUTCFullYear() === y && t.getUTCMonth() === m - 1 && t.getUTCDate() === d; }
  function ymdToSerial(ymd) {
    var p = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(ymd || ''));
    return p ? Date.UTC(+p[1], +p[2] - 1, +p[3]) / 86400000 + 25569 : null;
  }
  function serialToYmd(n) {
    var d = new Date(Math.round((Number(n) - 25569) * 86400000));
    return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate());
  }
  /** Ngày người dùng nhập: số serial Excel, yyyy-mm-dd hoặc dd/mm/yyyy (kiểu Việt Nam). Sai → ''. */
  function toYmd(v) {
    if (v === '' || v == null) return '';
    if (typeof v === 'number') return v > 20000 && v < 80000 ? serialToYmd(v) : '';
    var s = String(v).trim(), m;
    if (/^\d+(\.\d+)?$/.test(s)) return toYmd(Number(s));
    if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s)) && isValidYmd(+m[1], +m[2], +m[3])) return m[1] + '-' + pad(+m[2]) + '-' + pad(+m[3]);
    if ((m = /^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})$/.exec(s)) && isValidYmd(+m[3], +m[2], +m[1])) return m[3] + '-' + pad(+m[2]) + '-' + pad(+m[1]);
    return '';
  }
  /** % hoàn thành: 45, "45", "45%", hoặc 0.45 (ô định dạng %) → 45. Sai → null. */
  function toPct(v) {
    if (v === '' || v == null) return null;
    var s = String(v).trim().replace(',', '.'), pctSign = /%$/.test(s);
    var n = Number(s.replace('%', ''));
    if (!isFinite(n)) return null;
    if (!pctSign && n > 0 && n < 1) n = n * 100;
    return Math.max(0, Math.min(100, Math.round(n)));
  }
  function utf8(str) {
    var out = [];
    for (var i = 0; i < str.length; i++) {
      var c = str.codePointAt(i);
      if (c > 0xffff) i++;
      if (c < 0x80) out.push(c);
      else if (c < 0x800) out.push(0xc0 | (c >> 6), 0x80 | (c & 63));
      else if (c < 0x10000) out.push(0xe0 | (c >> 12), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
      else out.push(0xf0 | (c >> 18), 0x80 | ((c >> 12) & 63), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
    }
    return out;
  }
  var CRC = (function () {
    var t = [];
    for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t.push(c >>> 0); }
    return t;
  })();
  function crc32(bytes) { var c = 0xffffffff; for (var i = 0; i < bytes.length; i++) c = CRC[(c ^ bytes[i]) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; }
  function u16(a, v) { a.push(v & 255, (v >>> 8) & 255); }
  function u32(a, v) { a.push(v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255); }
  /** Zip không nén (method 0). files: [{ name, data: string }]. Trả về mảng byte 0..255. */
  function zipStored(files) {
    var out = [], central = [];
    files.forEach(function (f) {
      var name = utf8(f.name), data = utf8(f.data), crc = crc32(data), off = out.length;
      u32(out, 0x04034b50); u16(out, 20); u16(out, 0x0800); u16(out, 0); u16(out, 0); u16(out, 0x21);
      u32(out, crc); u32(out, data.length); u32(out, data.length); u16(out, name.length); u16(out, 0);
      Array.prototype.push.apply(out, name);
      for (var i = 0; i < data.length; i += 8192) Array.prototype.push.apply(out, data.slice(i, i + 8192));
      u32(central, 0x02014b50); u16(central, 20); u16(central, 20); u16(central, 0x0800); u16(central, 0); u16(central, 0); u16(central, 0x21);
      u32(central, crc); u32(central, data.length); u32(central, data.length); u16(central, name.length); u16(central, 0); u16(central, 0);
      u16(central, 0); u16(central, 0); u32(central, 0); u32(central, off);
      Array.prototype.push.apply(central, name);
    });
    var cdOff = out.length;
    Array.prototype.push.apply(out, central);
    u32(out, 0x06054b50); u16(out, 0); u16(out, 0); u16(out, files.length); u16(out, files.length);
    u32(out, central.length); u32(out, cdOff); u16(out, 0);
    return out;
  }
  var B64 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  function toBase64(bytes) {
    var s = '';
    for (var i = 0; i < bytes.length; i += 3) {
      var a = bytes[i] & 255, b = i + 1 < bytes.length ? bytes[i + 1] & 255 : 0, c = i + 2 < bytes.length ? bytes[i + 2] & 255 : 0;
      var n = (a << 16) | (b << 8) | c;
      s += B64.charAt(n >> 18) + B64.charAt((n >> 12) & 63) + (i + 1 < bytes.length ? B64.charAt((n >> 6) & 63) : '=') + (i + 2 < bytes.length ? B64.charAt(n & 63) : '=');
    }
    return s;
  }

  // ───────────── tạo file ─────────────
  // Kiểu ô (cellXfs): 0 mặc định · 1 tiêu đề cột · 2 chỉ đọc · 3 chỉ đọc ngày · 4 nhập chữ · 5 nhập ngày · 6 tiêu đề phiếu · 7 hướng dẫn
  var STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/></numFmts>' +
    '<fonts count="4"><font><sz val="11"/><name val="Arial"/></font><font><b/><sz val="11"/><name val="Arial"/></font>' +
    '<font><b/><sz val="13"/><color rgb="FF7A5A00"/><name val="Arial"/></font><font><i/><sz val="10"/><color rgb="FF52606D"/><name val="Arial"/></font></fonts>' +
    '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFF5EFE0"/><bgColor indexed="64"/></patternFill></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFF1F3F5"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>' +
    '<border><left style="thin"><color rgb="FFD9DEE3"/></left><right style="thin"><color rgb="FFD9DEE3"/></right><top style="thin"><color rgb="FFD9DEE3"/></top><bottom style="thin"><color rgb="FFD9DEE3"/></bottom><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="8">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
    '<xf numFmtId="164" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

  function cell(ref, v, s) {
    if (v === '' || v == null) return s ? '<c r="' + ref + '" s="' + s + '"/>' : '';
    if (typeof v === 'number' && isFinite(v)) return '<c r="' + ref + '" s="' + (s || 0) + '"><v>' + v + '</v></c>';
    return '<c r="' + ref + '" s="' + (s || 0) + '" t="inlineStr"><is><t xml:space="preserve">' + xesc(v) + '</t></is></c>';
  }
  /**
   * Ô % hoàn thành: công thức tự ra 100 khi chọn "Hoàn thành – gửi nghiệm thu", ngược lại giữ % hiện tại.
   * Người dùng gõ số đè lên công thức vẫn được (hệ thống cũng tự đặt 100% khi nhận trạng thái Hoàn thành).
   */
  function pctCell(ref, v, s, ttRef) {
    var f = 'IF(' + ttRef + '="' + TRANG_THAI[2] + '",100,' + (v === '' ? '""' : v) + ')';
    if (v === '') return '<c r="' + ref + '" s="' + s + '" t="str"><f>' + xesc(f) + '</f><v></v></c>';
    return '<c r="' + ref + '" s="' + s + '"><f>' + xesc(f) + '</f><v>' + v + '</v></c>';
  }
  function listFormula(list) { return '"' + list.join(',').replace(/"/g, '""') + '"'; }

  /**
   * model: { maTV, tieuDe, huongDan, taoLuc, rows: [{ wbs, ten, tb, han, ttCu, tt, pct, buoc, ngay, rui }] }
   * (han/ngay dạng yyyy-mm-dd). Trả về mảng byte .xlsx.
   */
  function buildXlsx(model) {
    var rows = model.rows || [];
    var last = colName(COLS.length - 1);
    var x = ['<row r="1" ht="22" customHeight="1">' + cell('A1', model.tieuDe || 'Phiếu cập nhật tuần', 6) + '</row>',
      '<row r="2" ht="48" customHeight="1">' + cell('A2', model.huongDan || '', 7) + '</row>',
      '<row r="3" ht="32" customHeight="1">' + COLS.map(function (c, i) { return cell(colName(i) + '3', c.h, 1); }).join('') + '</row>'];
    rows.forEach(function (r, j) {
      var rn = HEAD_ROW + 1 + j;
      x.push('<row r="' + rn + '">' + COLS.map(function (c, i) {
        var v = r[c.k];
        if (c.date) v = ymdToSerial(v) == null ? '' : ymdToSerial(v);
        if (c.num) v = v === '' || v == null || !isFinite(Number(v)) ? '' : Number(v);
        if (c.list && c.list.indexOf(v) < 0) v = '';
        var s = c.ro ? (c.date ? 3 : 2) : (c.date ? 5 : 4);
        if (c.k === 'pct') return pctCell(colName(i) + rn, v, s, colName(TT_COL) + rn);
        return cell(colName(i) + rn, v, s);
      }).join('') + '</row>');
    });
    var end = HEAD_ROW + Math.max(rows.length, 1);
    var dv = [];
    COLS.forEach(function (c, i) {
      var rng = colName(i) + (HEAD_ROW + 1) + ':' + colName(i) + end;
      if (c.list) dv.push('<dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="Giá trị không hợp lệ" error="Chọn trong danh sách." sqref="' + rng + '"><formula1>' + xesc(listFormula(c.list)) + '</formula1></dataValidation>');
      else if (c.num && !c.ro) dv.push('<dataValidation type="decimal" allowBlank="1" showErrorMessage="1" error="Nhập số từ 0 đến 100." sqref="' + rng + '"><formula1>0</formula1><formula2>100</formula2></dataValidation>');
      else if (c.date && !c.ro) dv.push('<dataValidation type="date" operator="greaterThan" allowBlank="1" showErrorMessage="1" error="Nhập ngày dạng dd/mm/yyyy." sqref="' + rng + '"><formula1>36526</formula1></dataValidation>');
    });
    var sheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<dimension ref="A1:' + last + end + '"/>' +
      '<sheetViews><sheetView workbookViewId="0" tabSelected="1"><pane xSplit="2" ySplit="' + HEAD_ROW + '" topLeftCell="C' + (HEAD_ROW + 1) + '" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="15"/>' +
      '<cols>' + COLS.map(function (c, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + c.w + '" customWidth="1"/>'; }).join('') + '</cols>' +
      '<sheetData>' + x.join('') + '</sheetData>' +
      '<mergeCells count="2"><mergeCell ref="A1:' + last + '1"/><mergeCell ref="A2:' + last + '2"/></mergeCells>' +
      (dv.length ? '<dataValidations count="' + dv.length + '">' + dv.join('') + '</dataValidations>' : '') +
      '</worksheet>';
    var meta = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
      '<row r="1">' + cell('A1', MAGIC) + cell('B1', 1) + '</row>' +
      '<row r="2">' + cell('A2', 'Mã TV') + cell('B2', model.maTV || '') + '</row>' +
      '<row r="3">' + cell('A3', 'Tạo lúc') + cell('B3', model.taoLuc || '') + '</row>' +
      (model.moc ? '<row r="4">' + cell('A4', 'Mốc') + cell('B4', Number(model.moc)) + '</row>' : '') +
      '</sheetData></worksheet>';
    var files = [
      { name: '[Content_Types].xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>' },
      { name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
      { name: 'xl/workbook.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets><sheet name="' + SHEET + '" sheetId="1" r:id="rId1"/><sheet name="' + META + '" sheetId="2" state="hidden" r:id="rId2"/></sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>' },
      { name: 'xl/_rels/workbook.xml.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
      { name: 'xl/styles.xml', data: STYLES },
      { name: 'xl/worksheets/sheet1.xml', data: sheet },
      { name: 'xl/worksheets/sheet2.xml', data: meta },
    ];
    return zipStored(files);
  }

  // ───────────── đọc file đã điền ─────────────
  function attr(tag, name) { var m = new RegExp('\\s' + name + '="([^"]*)"').exec(tag); return m ? xunesc(m[1]) : null; }
  function textOf(xml) { var s = '', re = /<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/g, m; while ((m = re.exec(xml))) s += xunesc(m[1]); return s; }
  function sharedStrings(xml) {
    if (!xml) return [];
    var out = [], re = /<(?:\w+:)?si(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?si>|<(?:\w+:)?si\s*\/>/g, m;
    while ((m = re.exec(xml))) out.push(m[1] == null ? '' : textOf(m[1].replace(/<(?:\w+:)?rPh[\s\S]*?<\/(?:\w+:)?rPh>/g, '')));
    return out;
  }
  /** → { rowNumber: { colIndex: value } } (value: chuỗi hoặc số). */
  function sheetCells(xml, sst) {
    var rows = {}, re = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g, m;
    while ((m = re.exec(xml))) {
      var a = m[1], body = m[2] || '', ref = attr(a, 'r');
      if (!ref) continue;
      var t = attr(a, 't'), v = /<(?:\w+:)?v>([\s\S]*?)<\/(?:\w+:)?v>/.exec(body), val;
      if (t === 's') val = v ? (sst[Number(v[1])] || '') : '';
      else if (t === 'inlineStr') val = textOf(body);
      else if (t === 'str' || t === 'e') val = v ? xunesc(v[1]) : '';
      else if (t === 'b') val = v ? (v[1] === '1' ? 'TRUE' : 'FALSE') : '';
      else val = v ? Number(v[1]) : '';
      var rn = Number(/\d+$/.exec(ref)[0]);
      (rows[rn] = rows[rn] || {})[colIndex(ref)] = val;
    }
    return rows;
  }
  function resolveSheets(files) {
    var wb = files['xl/workbook.xml'];
    if (!wb) throw new Error('File không phải phiếu Excel (.xlsx) hợp lệ.');
    var rels = files['xl/_rels/workbook.xml.rels'] || '', target = {}, out = {}, m;
    var rre = /<(?:\w+:)?Relationship\b([^>]*)\/?>/g;
    while ((m = rre.exec(rels))) target[attr(m[1], 'Id')] = attr(m[1], 'Target');
    var sre = /<(?:\w+:)?sheet\b([^>]*)\/?>/g;
    while ((m = sre.exec(wb))) {
      var t = target[attr(m[1], 'r:id')] || '';
      var p = t.charAt(0) === '/' ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
      out[attr(m[1], 'name')] = p;
    }
    return out;
  }
  function str(v) { return v == null ? '' : (typeof v === 'number' ? String(v) : String(v).trim()); }

  /**
   * files: { đường dẫn trong zip: nội dung XML }. Trả về { maTV, rows: [{ dong, wbs, tt, pct, viec, buoc, ngay, rui, vuong, link }], loi: [] }.
   * Đọc theo TÊN cột ở dòng có ô "WBS" (người dùng có đổi thứ tự cột vẫn đọc đúng).
   */
  function parse(files) {
    var paths = resolveSheets(files), sst = sharedStrings(files['xl/sharedStrings.xml']);
    var mainPath = paths[SHEET] || paths[Object.keys(paths).filter(function (n) { return n !== META; })[0]];
    if (!mainPath || !files[mainPath]) throw new Error('Không thấy sheet "' + SHEET + '" trong file.');
    var maTV = '', moc = null;
    if (paths[META] && files[paths[META]]) {
      var meta = sheetCells(files[paths[META]], sst);
      if (meta[1] && meta[1][0] === MAGIC && meta[2]) maTV = str(meta[2][1]);
      if (meta[1] && meta[1][0] === MAGIC && meta[4] && typeof meta[4][1] === 'number' && isFinite(meta[4][1])) moc = meta[4][1];
    }
    var cells = sheetCells(files[mainPath], sst), rowNums = Object.keys(cells).map(Number).sort(function (a, b) { return a - b; });
    var headRow = rowNums.filter(function (r) { return str(cells[r][0]) === 'WBS'; })[0];
    if (!headRow) throw new Error('Không thấy dòng tiêu đề có cột "WBS". Vui lòng dùng đúng phiếu tải từ hệ thống.');
    var pos = {};
    Object.keys(cells[headRow]).forEach(function (ci) {
      var h = str(cells[headRow][ci]);
      COLS.forEach(function (c) { if (c.h === h) pos[c.k] = Number(ci); });
    });
    var miss = COLS.filter(function (c) { return !c.ro && pos[c.k] == null; }).map(function (c) { return c.h; });
    if (miss.length) throw new Error('Phiếu thiếu cột: ' + miss.join(', ') + '. Vui lòng tải lại phiếu mới.');
    var out = [], loi = [];
    rowNums.filter(function (r) { return r > headRow; }).forEach(function (r) {
      var c = cells[r], g = function (k) { return pos[k] == null ? '' : c[pos[k]]; };
      var wbs = str(g('wbs'));
      if (!wbs) return;
      var rec = { dong: r, wbs: wbs, tt: str(g('tt')), pct: toPct(g('pct')), viec: str(g('viec')), buoc: str(g('buoc')), ngay: toYmd(g('ngay')), rui: str(g('rui')), vuong: str(g('vuong')), link: str(g('link')) };
      if (rec.tt && TRANG_THAI.indexOf(rec.tt) < 0) { loi.push('Dòng ' + r + ' (' + wbs + '): Trạng thái "' + rec.tt + '" không có trong danh sách — bỏ qua ô này.'); rec.tt = ''; }
      if (rec.rui && RUI_RO.indexOf(rec.rui) < 0) { loi.push('Dòng ' + r + ' (' + wbs + '): Mức rủi ro "' + rec.rui + '" không hợp lệ (Xanh/Vàng/Đỏ) — bỏ qua ô này.'); rec.rui = ''; }
      if (str(g('pct')) && rec.pct == null) loi.push('Dòng ' + r + ' (' + wbs + '): % hoàn thành "' + str(g('pct')) + '" không phải số — bỏ qua ô này.');
      if (str(g('ngay')) && !rec.ngay) loi.push('Dòng ' + r + ' (' + wbs + '): Ngày dự kiến xong "' + str(g('ngay')) + '" không đọc được (dùng dd/mm/yyyy) — bỏ qua ô này.');
      out.push(rec);
    });
    return { maTV: maTV, moc: moc, rows: out, loi: loi };
  }

  return { SHEET: SHEET, COLS: COLS, TRANG_THAI: TRANG_THAI, RUI_RO: RUI_RO, buildXlsx: buildXlsx, parse: parse, toBase64: toBase64,
    toYmd: toYmd, toPct: toPct, zipStored: zipStored, crc32: crc32 };
})();
if (typeof module !== 'undefined') module.exports = Phieu;
