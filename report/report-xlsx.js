/**
 * SCP War Room — Mẫu Excel nhập liệu cho Báo cáo định kỳ Ban Chỉ đạo.
 * UMD thuần (Browser: window.ReportXlsx · Node: require). Không gọi mạng, không đụng DOM.
 *
 * Xuất: file .xlsx gồm
 *   - Huong_dan            : kỳ báo cáo + hướng dẫn (khóa kỳ dùng khi nạp lại)
 *   - Nhap_lieu            : danh sách phẳng mọi ô nhận định của báo cáo; cột "Nhận định" để điền,
 *                            cột "Đưa lên báo cáo" chọn tối đa 3 nội dung cần lưu ý
 *   - Cap_nhat_dau_viec    : các đầu việc lá với số liệu War Room; 3 cột "mới" để cập nhật tiến độ,
 *                            trạng thái, báo cáo tuần (để trống = giữ số liệu War Room)
 *   - Du_lieu              : số liệu tính tự động (chỉ đọc) để đối chiếu
 * Nạp: đọc lại file đã điền → { period, notes, selection, taskUpdates, warnings }.
 * Cập nhật đầu việc chỉ áp vào báo cáo trên trình duyệt, không ghi về Google Sheet.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.ReportXlsx = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const TEMPLATE_VERSION = 'scp-report-template/1';
  const SHEET_GUIDE = 'Huong_dan';
  const SHEET_INPUT = 'Nhap_lieu';
  const SHEET_TASKS = 'Cap_nhat_dau_viec';
  const SHEET_DATA = 'Du_lieu';
  const TRANG_THAI = ['Chưa bắt đầu', 'Đang làm', 'Hoàn thành', 'Tạm dừng'];
  const BAO_CAO = ['Đã nhận', 'Chưa nhận được thông tin'];
  const YES = /^(có|co|x|yes|y|1|true|✓|✔)$/i;

  // Kiểu ô (chỉ số trong cellXfs của styles bên dưới)
  const S = { cell: 0, head: 1, input: 2, title: 3, ro: 4, sec: 5, note: 6, pctRo: 7 };

  // ───────── chuyển đổi văn bản ô nhận định (HTML gọn) ⇄ chữ thuần ─────────
  function htmlToText(html) {
    return String(html || '')
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<\/?(b|strong|i|em|u)>/gi, '')
      .replace(/<[^>]+>/g, '')
      .replace(/&nbsp;/g, ' ')
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'")
      .replace(/&amp;/g, '&')
      .trim();
  }
  function textToHtml(text) {
    return String(text == null ? '' : text).replace(/\r\n?/g, '\n').trim()
      .replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; })
      .replace(/\n/g, '<br>');
  }

  // ───────── danh sách ô nhận định (khớp với các ô vàng trên trang báo cáo) ─────────
  /**
   * @param {object} m  model từ ReportCore.computeReport
   * @returns {Array<{key, section, context, hint, findingKey?}>}
   */
  function templateBoxes(m) {
    const out = [];
    const add = function (key, section, context, hint, extra) { out.push(Object.assign({ key, section, context, hint }, extra || {})); };
    m.kpis.forEach(function (k) {
      (k.rows || []).filter(function (r) { return r.free; }).forEach(function (r) {
        add(r.phKey, 'Thẻ chỉ số', k.title + ' — dòng tự nhập: tên chỉ tiêu', 'Chỉ tiêu (tự nhập)');
        add(r.phKey + '-v', 'Thẻ chỉ số', k.title + ' — dòng tự nhập: số', 'Số');
      });
    });
    m.bcd.rows.forEach(function (r) {
      if (r.free) { add(r.phKey, 'Hạng mục BCĐ', r.n + '. (dòng tự nhập)', 'Hạng mục / nội dung báo cáo BCĐ (tự nhập)'); return; }
      const parts = r.parts && r.parts.length ? ' · ' + r.parts.map(function (p) { return p.label + ' ' + p.pct + '%'; }).join(' · ') : '';
      add(r.phKey, 'Hạng mục BCĐ', r.n + '. ' + r.label + ' — ' + (r.lead || '—') + ' · ' + r.pct + '% · ' + r.rag.label + parts +
        (r.flaggedCount ? ' · ' + r.flaggedTb.join(', ') + ' chưa nhận TT' : ''), 'Nhận định ngắn: kết quả / vướng mắc chính');
    });
    m.gantt.rows.filter(function (r) { return r.free; }).forEach(function (r) {
      add(r.phKey, 'Lộ trình', '(dòng tự nhập)', 'Hạng mục (tự nhập)');
    });
    m.results.forEach(function (r) {
      if (r.free) {
        add(r.phKey, 'Kết quả trong kỳ', r.extra ? 'Khác (ngoài trang Quản lý tiến độ SCP)' : 'Khác (dòng tự nhập)', r.extra ? 'Bổ sung kết quả khác ngoài trang Quản lý tiến độ SCP (nếu có)' : 'Kết quả (tự nhập)');
        return;
      }
      const facts = (r.active ? (r.done ? 'Xong ' + r.done + '/' + r.active + ' đầu việc trong kỳ' : r.active + ' đầu việc đang chạy') + ' · ' : '') + 'tiến độ ' + r.pct + '%' + (r.lead ? ' · ' + r.lead : '');
      add(r.phKey, 'Kết quả trong kỳ', '[' + r.tag + '] ' + r.name + ': ' + facts, 'Kết quả nổi bật trong kỳ');
    });
    m.next.filter(function (x) { return x.free; }).forEach(function (x) {
      add(x.phKey, 'Trọng tâm kỳ tới', x.extra ? 'Khác' : 'Khác (dòng tự nhập)', x.extra ? 'Trọng tâm / chỉ đạo khác cho kỳ tới' : 'Trọng tâm kỳ tới (tự nhập)');
    });
    (m.tbCards || m.tieuBan).forEach(function (t) {
      if (t.free) {
        add(t.phKey + '-name', 'Tiểu ban', 'Thẻ tự nhập — tên đơn vị', 'Đơn vị (tự nhập)');
        add(t.phKey, 'Tiểu ban', 'Thẻ tự nhập — ghi chú', 'Ghi chú tuần');
        return;
      }
      add(t.phKey || ('tb-' + (t.ma || t.short)), 'Tiểu ban', t.short + ' — ' + t.statusLabel + ' · ' + t.taskCount + ' đầu việc · ' + t.pct + '% · ' + t.done + ' xong' +
        (t.flagged ? ' · ' + t.flagged + ' gắn cờ' : ''), 'Ghi chú tuần');
    });
    m.findings.forEach(function (f) {
      const ctx = '[' + f.score + ' điểm · ' + f.ruleName + '] ' + f.title + (f.facts.length ? ' — ' + f.facts.join('; ') : '');
      add('risk-' + f.key + '-note', 'Nội dung cần lưu ý', ctx, 'Nhận định: ảnh hưởng tới mốc / đường găng', { findingKey: f.key });
      add('risk-' + f.key + '-measure', 'Nội dung cần lưu ý', '↳ Biện pháp mặc định: ' + f.measures.join(' '), 'Biện pháp bổ sung (nếu có)');
    });
    (m.tbCards || []).forEach(function (t) {
      (t.parts || []).filter(function (x) { return x.free; }).forEach(function (x) {
        add(x.phKey, 'Tiểu ban', (t.short || 'Thẻ tự nhập') + ' — dòng thông tin tự nhập', 'Thông tin (tự nhập)');
      });
    });
    (m.riskCards || []).forEach(function (c) {
      const name = c.finding ? c.finding.title : 'Thẻ tự nhập';
      (c.facts || []).filter(function (x) { return x.free; }).forEach(function (x) { add(x.phKey, 'Nội dung cần lưu ý', name + ' — diễn giải tự nhập', 'Diễn giải (tự nhập)'); });
      (c.measures || []).filter(function (x) { return x.free; }).forEach(function (x) { add(x.phKey, 'Nội dung cần lưu ý', name + ' — biện pháp tự nhập', 'Biện pháp (tự nhập)'); });
    });
    (m.riskCards || []).filter(function (c) { return c.manual; }).forEach(function (c, i) {
      const note = 'Thẻ tự nhập ' + (i + 1);
      add('risk-' + c.id + '-title', 'Nội dung cần lưu ý', note + ' — tiêu đề', 'Nội dung cần lưu ý (nhận định)');
      add('risk-' + c.id + '-body', 'Nội dung cần lưu ý', note + ' — mô tả', 'Mô tả, tác động tới mốc');
      add('risk-' + c.id + '-measure', 'Nội dung cần lưu ý', note + ' — giải pháp', 'Giải pháp, đơn vị thực hiện, thời hạn');
    });
    return out;
  }

  // ───────── dựng XML ─────────
  function xmlEscape(s) {
    return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; })
      // bỏ ký tự điều khiển không hợp lệ trong XML
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  }
  function colLetters(i) {
    let s = '';
    let n = i + 1;
    while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function cellXml(addr, c) {
    if (c == null) return '';
    const spec = typeof c === 'object' ? c : { v: c };
    const s = spec.s != null ? spec.s : S.cell;
    if (typeof spec.v === 'number' && isFinite(spec.v)) return '<c r="' + addr + '" s="' + s + '"><v>' + spec.v + '</v></c>';
    if (spec.v == null || spec.v === '') return '<c r="' + addr + '" s="' + s + '"/>';
    return '<c r="' + addr + '" t="inlineStr" s="' + s + '"><is><t xml:space="preserve">' + xmlEscape(spec.v) + '</t></is></c>';
  }
  function estHeight(row, widths) {
    let lines = 1;
    row.forEach(function (c, i) {
      const v = c == null ? '' : String(typeof c === 'object' ? (c.v == null ? '' : c.v) : c);
      if (!v) return;
      const per = Math.max(4, Math.floor((widths[i] || 10) * 1.15));
      const n = v.split('\n').reduce(function (acc, line) { return acc + Math.max(1, Math.ceil(line.length / per)); }, 0);
      if (n > lines) lines = n;
    });
    return Math.min(160, Math.max(18, lines * 15 + 3));
  }
  /**
   * sheet = { rows: [[cell]], widths: [], freeze: n, autoFilter: 'A1:F1', validations: [], protect: bool, hidden: [colIdx] }
   */
  function sheetXml(sh) {
    const widths = sh.widths || [];
    const cols = widths.length ? '<cols>' + widths.map(function (w, i) {
      return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"' + ((sh.hidden || []).indexOf(i) >= 0 ? ' hidden="1"' : '') + '/>';
    }).join('') + '</cols>' : '';
    const view = sh.freeze
      ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="' + sh.freeze + '" topLeftCell="A' + (sh.freeze + 1) + '" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
      : '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';
    const rows = sh.rows.map(function (row, r) {
      if (!row) return '';
      const cells = row.map(function (c, i) { return cellXml(colLetters(i) + (r + 1), c); }).join('');
      const ht = row.htFixed || estHeight(row, widths);
      return '<row r="' + (r + 1) + '" ht="' + ht + '" customHeight="1">' + cells + '</row>';
    }).join('');
    const prot = sh.protect
      ? '<sheetProtection sheet="1" objects="1" scenarios="1" formatCells="0" formatColumns="0" formatRows="0" autoFilter="0" sort="0" selectLockedCells="0" selectUnlockedCells="0"/>'
      : '';
    const af = sh.autoFilter ? '<autoFilter ref="' + sh.autoFilter + '"/>' : '';
    const dv = (sh.validations || []).length ? '<dataValidations count="' + sh.validations.length + '">' + sh.validations.map(function (d) {
      if (d.type === 'whole') {
        return '<dataValidation type="whole" operator="between" allowBlank="1" showErrorMessage="1" errorTitle="Tiến độ" error="Nhập số nguyên 0–100" sqref="' + d.sqref + '"><formula1>' + d.min + '</formula1><formula2>' + d.max + '</formula2></dataValidation>';
      }
      return '<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="' + d.sqref + '"><formula1>' + xmlEscape('"' + d.values.join(',') + '"') + '</formula1></dataValidation>';
    }).join('') + '</dataValidations>' : '';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      view + cols + '<sheetData>' + rows + '</sheetData>' + prot + af + dv + '</worksheet>';
  }
  function stylesXml() {
    const border = '<border><left style="thin"><color rgb="FFD5DEEB"/></left><right style="thin"><color rgb="FFD5DEEB"/></right><top style="thin"><color rgb="FFD5DEEB"/></top><bottom style="thin"><color rgb="FFD5DEEB"/></bottom><diagonal/></border>';
    const al = '<alignment vertical="top" wrapText="1"/>';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="5">' +
      '<font><sz val="10"/><color rgb="FF1B2433"/><name val="Calibri"/></font>' +
      '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>' +
      '<font><b/><sz val="14"/><color rgb="FF0B3A82"/><name val="Calibri"/></font>' +
      '<font><b/><sz val="10"/><color rgb="FF0B3A82"/><name val="Calibri"/></font>' +
      '<font><i/><sz val="9"/><color rgb="FF5B6678"/><name val="Calibri"/></font>' +
      '</fonts>' +
      '<fills count="6">' +
      '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FF0B4AA2"/><bgColor indexed="64"/></patternFill></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF6D6"/><bgColor indexed="64"/></patternFill></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFF2F5FA"/><bgColor indexed="64"/></patternFill></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFE3ECF8"/><bgColor indexed="64"/></patternFill></fill>' +
      '</fills>' +
      '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>' + border + '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="8">' +
      // 0 cell (khóa)
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">' + al + '</xf>' +
      // 1 head
      '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
      // 2 input (mở khóa, nền vàng)
      '<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1">' + al + '<protection locked="0"/></xf>' +
      // 3 title
      '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="center"/></xf>' +
      // 4 read-only (nền xám nhạt)
      '<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1">' + al + '</xf>' +
      // 5 section
      '<xf numFmtId="0" fontId="3" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' + al + '</xf>' +
      // 6 note
      '<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
      // 7 read-only canh giữa
      '<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top"/></xf>' +
      '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  }
  function packageFiles(sheets) {
    const files = Object.create(null);
    files['[Content_Types].xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      sheets.map(function (_s, i) {
        return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
      }).join('') + '</Types>';
    files['_rels/.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>';
    files['xl/workbook.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<bookViews><workbookView activeTab="1"/></bookViews><sheets>' +
      sheets.map(function (s, i) { return '<sheet name="' + xmlEscape(s.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>'; }).join('') +
      '</sheets>' +
      (function () {
        const names = sheets.map(function (s, i) {
          return s.autoFilter ? '<definedName name="_xlnm._FilterDatabase" localSheetId="' + i + '" hidden="1">\'' + xmlEscape(s.name) + '\'!$' + s.autoFilter.replace(/([A-Z]+)(\d+)/g, '$1$$$2').replace(':', ':$') + '</definedName>' : '';
        }).join('');
        return names ? '<definedNames>' + names + '</definedNames>' : '';
      })() +
      '</workbook>';
    files['xl/_rels/workbook.xml.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      sheets.map(function (_s, i) {
        return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>';
      }).join('') +
      '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>';
    files['xl/styles.xml'] = stylesXml();
    sheets.forEach(function (s, i) { files['xl/worksheets/sheet' + (i + 1) + '.xml'] = sheetXml(s); });
    return files;
  }

  // ───────── dựng nội dung các sheet ─────────
  function ddmmyyyyFromMs(ms) {
    const d = new Date(ms);
    const p = function (n) { return (n < 10 ? '0' : '') + n; };
    return p(d.getUTCDate()) + '/' + p(d.getUTCMonth() + 1) + '/' + d.getUTCFullYear();
  }

  /**
   * @param {object} m       model (ReportCore.computeReport) — đã áp cập nhật đầu việc hiện có
   * @param {object} data    { items, config, holidays } gốc từ War Room (chưa áp cập nhật), đã recompute
   * @param {object} Core    GanttCore
   * @param {object} state   { notes: {key: html}, selection: [findingKey] | null, taskUpdates: {wbs: {pct, trangThai, baoCaoTuan}}, source, exportedAt }
   */
  function buildTemplateSheets(m, data, Core, state) {
    const st = state || {};
    const notes = st.notes || {};
    const upd = st.taskUpdates || {};
    const sel = m.riskSelected || (Array.isArray(st.selection) ? st.selection : m.findings.slice(0, 3).map(function (f) { return f.key; }));
    const per = m.period;

    // Huong_dan
    const guide = {
      name: SHEET_GUIDE, widths: [16, 34, 90],
      rows: [
        [{ v: 'Mẫu nhập liệu Báo cáo định kỳ Ban Chỉ đạo – Dự án SCP', s: S.title }],
        [{ v: 'Kỳ ' + per.startLabel + ' – ' + per.endLabel + ' · Tuần ' + per.week + ' · Đơn vị lập: Tiểu ban Thư ký Dự án SCP', s: S.note }],
        null,
        [{ v: 'Khóa', s: S.head }, { v: 'Giá trị', s: S.head }, { v: 'Ý nghĩa (không sửa các dòng này)', s: S.head }],
        [{ v: 'Phien_ban', s: S.ro }, { v: TEMPLATE_VERSION, s: S.ro }, { v: 'Phiên bản mẫu', s: S.ro }],
        [{ v: 'Ky_Tu', s: S.ro }, { v: per.start, s: S.ro }, { v: 'Ngày đầu kỳ báo cáo (yyyy-mm-dd)', s: S.ro }],
        [{ v: 'Ky_Den', s: S.ro }, { v: per.end, s: S.ro }, { v: 'Ngày chốt số liệu (yyyy-mm-dd) — nhận định được lưu theo ngày này', s: S.ro }],
        [{ v: 'Ngay_Lap', s: S.ro }, { v: per.today || '', s: S.ro }, { v: 'Ngày lập báo cáo', s: S.ro }],
        [{ v: 'Tuan', s: S.ro }, { v: per.week, s: S.ro }, { v: 'Tuần ISO của kỳ', s: S.ro }],
        [{ v: 'Nguon', s: S.ro }, { v: st.source || '', s: S.ro }, { v: 'Nguồn số liệu hệ thống lúc xuất', s: S.ro }],
        [{ v: 'Xuat_Luc', s: S.ro }, { v: st.exportedAt || '', s: S.ro }, { v: 'Thời điểm xuất mẫu', s: S.ro }],
        null,
        [{ v: 'Cách dùng', s: S.sec }, { v: '', s: S.sec }, { v: '', s: S.sec }],
        [{ v: '1', s: S.cell }, { v: 'Sheet Nhap_lieu', s: S.cell }, { v: 'Điền cột "Nhận định" (ô vàng) cho từng ô của báo cáo. Đã có sẵn những gì bạn điền trên web. Xóa trắng ô = bỏ nhận định đó. Xuống dòng bằng Alt+Enter.', s: S.cell }],
        [{ v: '2', s: S.cell }, { v: 'Nội dung cần lưu ý', s: S.cell }, { v: 'Ở các dòng phát hiện của hệ thống, ghi "Có" vào cột "Đưa lên báo cáo" cho tối đa 3 nội dung. Để trống cả cột = lấy 3 nội dung điểm cao nhất. Thêm / bớt mục và thẻ tự nhập bằng nút + / − trên trang báo cáo; mẫu này theo đúng bố cục lúc xuất.', s: S.cell }],
        [{ v: '3', s: S.cell }, { v: 'Sheet Cap_nhat_dau_viec', s: S.cell }, { v: 'Chỉ gồm các hạng mục / đầu việc báo cáo đang dùng (cột "Dùng ở phần"). Muốn sửa số liệu thì điền 3 cột "mới" (ô vàng): tiến độ %, trạng thái, báo cáo tuần. Để trống = giữ số liệu hệ thống. Hoàn thành luôn đi với 100%. Với dòng Hạng mục: % mới thay cho % gộp trên báo cáo; Hoàn thành / Báo cáo tuần áp cho mọi đầu việc bên trong.', s: S.cell }],
        [{ v: '4', s: S.cell }, { v: 'Nạp lại', s: S.cell }, { v: 'Lưu file, mở trang Báo cáo BCĐ → "Nạp Excel". Báo cáo được dựng lại ngay. Cập nhật đầu việc chỉ áp vào báo cáo trên máy này, không ghi về trang Quản lý tiến độ SCP — nhớ cập nhật trang chính hoặc Gantt sau.', s: S.cell }],
        [{ v: '5', s: S.cell }, { v: 'Sheet Du_lieu', s: S.cell }, { v: 'Số liệu tính tự động để đối chiếu (chỉ đọc, không được nạp lại).', s: S.cell }],
      ],
    };

    // Nhap_lieu
    const boxes = templateBoxes(m);
    const inputRows = [[
      { v: 'Mã ô', s: S.head }, { v: 'Phần', s: S.head }, { v: 'Nội dung / số liệu hệ thống', s: S.head },
      { v: 'Gợi ý', s: S.head }, { v: 'Nhận định (điền)', s: S.head }, { v: 'Đưa lên báo cáo (Có)', s: S.head },
    ]];
    let lastSec = '';
    boxes.forEach(function (b) {
      const isSel = b.findingKey ? sel.indexOf(b.findingKey) >= 0 : false;
      inputRows.push([
        { v: b.key, s: S.ro }, { v: b.section, s: b.section === lastSec ? S.ro : S.sec },
        { v: b.context, s: S.ro }, { v: b.hint, s: S.ro },
        { v: htmlToText(notes[b.key]), s: S.input },
        b.findingKey ? { v: isSel ? 'Có' : '', s: S.input } : { v: '', s: S.ro },
      ]);
      lastSec = b.section;
    });
    const input = {
      name: SHEET_INPUT, widths: [20, 16, 70, 30, 60, 12], freeze: 1, protect: true,
      autoFilter: 'A1:F' + inputRows.length, rows: inputRows,
      validations: [{ type: 'list', values: ['Có'], sqref: 'F2:F' + inputRows.length }],
    };

    // Cap_nhat_dau_viec — đúng các hạng mục / đầu việc báo cáo đang dùng (model.usedItems)
    const items = data.items || [];
    const byWbs = new Map(items.map(function (it) { return [String(it.wbs), it]; }));
    const dayMs = function (day) {
      const d = Core.getWorkingDate(day, data.config, data.holidays);
      return Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
    };
    const leavesOf = leafIndex(items);
    const taskRows = [[
      { v: 'WBS', s: S.head }, { v: 'Hạng mục / đầu việc', s: S.head }, { v: 'Loại', s: S.head }, { v: 'Dùng ở phần', s: S.head }, { v: 'Tiểu ban', s: S.head },
      { v: 'Bắt đầu', s: S.head }, { v: 'Kết thúc', s: S.head },
      { v: 'Tiến độ hiện tại (%)', s: S.head }, { v: 'Trạng thái hiện tại', s: S.head }, { v: 'Báo cáo tuần hiện tại', s: S.head },
      { v: 'Tiến độ mới (%)', s: S.head }, { v: 'Trạng thái mới', s: S.head }, { v: 'Báo cáo tuần mới', s: S.head },
    ]];
    (m.usedItems || []).forEach(function (ui) {
      const it = byWbs.get(String(ui.wbs));
      if (!it) return;
      const u = upd[String(it.wbs)] || {};
      const pct = typeof it.effPct === 'number' ? it.effPct : (Number(it.pct) || 0);
      const s0 = typeof it.effStart === 'number' ? it.effStart : it.start;
      const e0 = typeof it.effEnd === 'number' ? it.effEnd : it.end;
      let bc = it.baoCaoTuan || '';
      if (!ui.leaf) {
        const lv = leavesOf(it.wbs);
        const fl = lv.filter(function (x) { return String(x.baoCaoTuan || '').trim() === BAO_CAO[1]; }).length;
        bc = fl ? fl + '/' + lv.length + ' đầu việc chưa nhận TT' : '';
      }
      taskRows.push([
        { v: String(it.wbs), s: S.ro }, { v: it.name || '', s: S.ro },
        { v: ui.leaf ? 'Đầu việc' : 'Hạng mục (' + ui.leafCount + ' đầu việc)', s: S.ro }, { v: ui.sections.join('\n'), s: S.ro },
        { v: it.pic || '', s: S.ro },
        { v: isFinite(s0) ? ddmmyyyyFromMs(dayMs(s0)) : '', s: S.pctRo }, { v: isFinite(e0) ? ddmmyyyyFromMs(dayMs(e0)) : '', s: S.pctRo },
        { v: Math.round(pct), s: S.pctRo }, { v: it.effTrangThai || it.trangThai || '', s: S.ro }, { v: bc, s: S.ro },
        { v: u.pct != null ? u.pct : '', s: S.input }, { v: u.trangThai || '', s: S.input }, { v: u.baoCaoTuan || '', s: S.input },
      ]);
    });
    const n = taskRows.length;
    const tasks = {
      name: SHEET_TASKS, widths: [8, 44, 16, 22, 20, 11, 11, 11, 14, 18, 11, 14, 18], freeze: 1, protect: true,
      autoFilter: 'A1:M' + n, rows: taskRows,
      validations: [
        { type: 'whole', min: 0, max: 100, sqref: 'K2:K' + n },
        { type: 'list', values: TRANG_THAI, sqref: 'L2:L' + n },
        { type: 'list', values: BAO_CAO, sqref: 'M2:M' + n },
      ],
    };

    // Du_lieu (chỉ đọc)
    const dr = [[{ v: 'Số liệu tự động – Kỳ ' + per.startLabel + ' – ' + per.endLabel + ' (chỉ đọc)', s: S.title }], null];
    const sec = function (t) { dr.push([{ v: t, s: S.sec }, { v: '', s: S.sec }, { v: '', s: S.sec }, { v: '', s: S.sec }]); };
    sec('Thẻ chỉ số');
    m.kpis.forEach(function (k) {
      dr.push([{ v: k.title, s: S.cell }, { v: String(k.value) + (k.sub ? ' (' + k.sub + ')' : ''), s: S.cell },
        { v: (k.rows || []).map(function (r) { return r.label + ': ' + r.value; }).join('\n'), s: S.cell }, { v: '', s: S.cell }]);
    });
    sec('Hạng mục báo cáo BCĐ (bàn giao ' + m.bcd.deadline + ')');
    m.bcd.rows.forEach(function (r) {
      dr.push([{ v: r.n + '. ' + r.label, s: S.cell }, { v: r.lead || '—', s: S.cell }, { v: r.pct + '% · ' + r.rag.label + ' (kỳ vọng ' + r.rag.expected + '%)', s: S.cell },
        { v: r.next ? r.next.name + ' ' + r.next.date : 'Bàn giao ' + r.end, s: S.cell }]);
    });
    sec('Tiểu ban');
    m.tieuBan.forEach(function (t) {
      dr.push([{ v: t.short, s: S.cell }, { v: t.statusLabel, s: S.cell }, { v: t.taskCount + ' đầu việc · ' + t.pct + '% · ' + t.done + ' xong', s: S.cell },
        { v: t.flagged ? t.flagged + ' gắn cờ' : '', s: S.cell }]);
    });
    sec('Phát hiện từ quy tắc hệ thống');
    m.findings.forEach(function (f) {
      dr.push([{ v: f.score + ' điểm', s: S.cell }, { v: f.ruleName, s: S.cell }, { v: f.title, s: S.cell }, { v: f.facts.join('\n'), s: S.cell }]);
    });
    const dataSheet = { name: SHEET_DATA, widths: [38, 28, 50, 60], rows: dr };

    return [guide, input, tasks, dataSheet];
  }

  async function buildTemplateBuffer(m, data, Core, Xlsx, state) {
    return Xlsx.zipFiles(packageFiles(buildTemplateSheets(m, data, Core, state)));
  }

  // ───────── đọc file đã điền ─────────
  function cellText(c) {
    if (!c || c.v == null) return '';
    return String(c.v).trim();
  }
  function headerIndex(row, label) {
    for (let i = 0; i < row.length; i++) {
      if (cellText(row[i]).toLowerCase().indexOf(label.toLowerCase()) === 0) return i;
    }
    return -1;
  }
  function normStatus(v) {
    const s = String(v || '').trim();
    if (!s) return '';
    const hit = TRANG_THAI.find(function (x) { return x.toLowerCase() === s.toLowerCase(); });
    return hit || null;
  }
  function normBaoCao(v) {
    const s = String(v || '').trim();
    if (!s) return '';
    if (/^đã/i.test(s)) return BAO_CAO[0];
    if (/^chưa/i.test(s)) return BAO_CAO[1];
    return null;
  }
  function parsePct(c) {
    if (!c || c.v == null || c.v === '') return '';
    let v = c.v;
    if (typeof v === 'string') {
      const t = v.trim();
      if (!t) return '';
      const num = Number(t.replace('%', '').replace(',', '.'));
      if (!isFinite(num)) return null;
      v = num;
    } else if (c.isPctFmt) {
      v = v * 100;
    }
    if (!isFinite(v) || v < 0 || v > 100) return null;
    return Math.round(v);
  }

  /**
   * @returns {{ period: {start, end, today}, notes: {key: html}, selection: string[]|null, taskUpdates: {wbs: {...}}, warnings: string[], counts }}
   */
  async function parseTemplateBuffer(buffer, Xlsx) {
    const wb = await Xlsx.readXlsxBuffer(buffer);
    const out = { period: {}, notes: {}, selection: null, taskUpdates: {}, warnings: [], counts: { notes: 0, tasks: 0 } };
    const guide = wb.sheets[SHEET_GUIDE];
    const input = wb.sheets[SHEET_INPUT];
    if (!guide || !input) throw new Error('Không phải mẫu nhập liệu Báo cáo BCĐ (thiếu sheet ' + SHEET_GUIDE + ' / ' + SHEET_INPUT + ').');
    const meta = {};
    guide.rows.forEach(function (row) {
      const k = cellText(row && row[0]);
      if (/^[A-Za-z_]+$/.test(k)) meta[k] = cellText(row[1]);
    });
    if (meta.Phien_ban && meta.Phien_ban !== TEMPLATE_VERSION) out.warnings.push('Phiên bản mẫu khác (' + meta.Phien_ban + '); vẫn đọc theo cột.');
    out.period = { start: meta.Ky_Tu || '', end: meta.Ky_Den || '', today: meta.Ngay_Lap || '' };
    if (!/^\d{4}-\d{2}-\d{2}$/.test(out.period.end)) throw new Error('Sheet ' + SHEET_GUIDE + ' thiếu Ky_Den hợp lệ.');

    // Nhap_lieu
    const h = input.rows[0] || [];
    const iKey = headerIndex(h, 'Mã ô');
    const iNote = headerIndex(h, 'Nhận định');
    const iSel = headerIndex(h, 'Đưa lên');
    if (iKey < 0 || iNote < 0) throw new Error('Sheet ' + SHEET_INPUT + ' thiếu cột "Mã ô" hoặc "Nhận định".');
    const sel = [];
    for (let r = 1; r < input.rows.length; r++) {
      const row = input.rows[r] || [];
      const key = cellText(row[iKey]);
      if (!key) continue;
      const text = row[iNote] && row[iNote].v != null ? String(row[iNote].v) : '';
      out.notes[key] = textToHtml(text);
      if (out.notes[key]) out.counts.notes += 1;
      const mm = /^risk-(.+)-note$/.exec(key);
      if (mm && iSel >= 0 && YES.test(cellText(row[iSel]))) sel.push(mm[1]);
    }
    if (sel.length > 3) out.warnings.push('Chọn ' + sel.length + ' nội dung cần lưu ý; chỉ lấy 3 nội dung đầu.');
    out.selection = sel.length ? sel.slice(0, 3) : null;

    // Cap_nhat_dau_viec
    const ts = wb.sheets[SHEET_TASKS];
    if (ts && ts.rows.length > 1) {
      const th = ts.rows[0] || [];
      const cW = headerIndex(th, 'WBS');
      const cP = headerIndex(th, 'Tiến độ mới');
      const cS = headerIndex(th, 'Trạng thái mới');
      const cB = headerIndex(th, 'Báo cáo tuần mới');
      for (let r = 1; r < ts.rows.length; r++) {
        const row = ts.rows[r] || [];
        const wbs = cellText(row[cW]);
        if (!wbs) continue;
        const p = cP >= 0 ? parsePct(row[cP]) : '';
        const s = cS >= 0 ? normStatus(cellText(row[cS])) : '';
        const b = cB >= 0 ? normBaoCao(cellText(row[cB])) : '';
        if (p === null) out.warnings.push('WBS ' + wbs + ': tiến độ mới không hợp lệ (cần 0–100), bỏ qua.');
        if (s === null) out.warnings.push('WBS ' + wbs + ': trạng thái mới "' + cellText(row[cS]) + '" không hợp lệ, bỏ qua.');
        if (b === null) out.warnings.push('WBS ' + wbs + ': báo cáo tuần mới "' + cellText(row[cB]) + '" không hợp lệ, bỏ qua.');
        const u = {};
        if (p !== '' && p !== null) u.pct = p;
        if (s) u.trangThai = s;
        if (b) u.baoCaoTuan = b;
        if (Object.keys(u).length) { out.taskUpdates[wbs] = u; out.counts.tasks += 1; }
      }
    }
    return out;
  }

  // ───────── áp cập nhật lên dữ liệu (bản sao) ─────────
  function leafIndex(items) {
    const kids = new Map();
    items.forEach(function (it) {
      const p = String(it.parent || '');
      if (!kids.has(p)) kids.set(p, []);
      kids.get(p).push(it);
    });
    return function leavesOf(wbs) {
      const out = [];
      const stack = (kids.get(String(wbs)) || []).slice();
      const seen = new Set();
      while (stack.length) {
        const n = stack.pop();
        if (seen.has(n.wbs)) continue;
        seen.add(n.wbs);
        const k = kids.get(String(n.wbs)) || [];
        if (!k.length) { if (n.type === 'task') out.push(n); } else k.forEach(function (x) { stack.push(x); });
      }
      return out;
    };
  }
  function derive(u, curStatus, curPct) {
    let stv = u.trangThai || curStatus || 'Chưa bắt đầu';
    const pct = u.pct != null ? u.pct : (Number(curPct) || 0);
    if (u.pct != null && !u.trangThai) {
      if (pct >= 100) stv = 'Hoàn thành';
      else if (pct > 0 && (stv === 'Chưa bắt đầu' || stv === 'Hoàn thành')) stv = 'Đang làm';
      else if (pct === 0 && stv === 'Hoàn thành') stv = 'Chưa bắt đầu';
    }
    return { trangThai: stv, pct };
  }

  /**
   * Bước 1 (trước recompute): áp cập nhật lên bản sao items.
   *  - Đầu việc lá: đổi trạng thái/%, báo cáo tuần (ghép đôi Hoàn thành ⇔ 100%).
   *  - Hạng mục (có việc con): Báo cáo tuần và "Hoàn thành/100%" áp cho mọi đầu việc lá bên trong;
   *    % khác 100 được giữ lại thành nodeOverrides để áp sau recompute.
   */
  function applyTaskUpdates(items, updates, Core) {
    const upd = updates || {};
    const hasKids = new Set(items.map(function (it) { return String(it.parent || ''); }));
    const clones = items.map(function (it) { return Object.assign({}, it); });
    const byWbs = new Map(clones.map(function (it) { return [String(it.wbs), it]; }));
    const leavesOf = leafIndex(clones);
    const missing = [];
    const nodeOverrides = {};
    // hạng mục trước (cấp nông → sâu), đầu việc lá sau để lá được ưu tiên
    const keys = Object.keys(upd).sort(function (a, b) {
      const la = hasKids.has(a) ? 0 : 1;
      const lb = hasKids.has(b) ? 0 : 1;
      return (la - lb) || (a.split('.').length - b.split('.').length);
    });
    keys.forEach(function (w) {
      const u = upd[w];
      const it = byWbs.get(w);
      if (!it) { missing.push(w); return; }
      if (!hasKids.has(w)) {
        const d = derive(u, it.trangThai, it.pct);
        const paired = Core.pairStatusPct(d.trangThai, d.pct);
        it.trangThai = paired.trangThai;
        it.pct = paired.pct;
        if (u.baoCaoTuan) it.baoCaoTuan = u.baoCaoTuan;
        return;
      }
      const lv = leavesOf(w);
      if (u.baoCaoTuan) lv.forEach(function (x) { x.baoCaoTuan = u.baoCaoTuan; });
      const done = u.trangThai === 'Hoàn thành' || u.pct === 100;
      if (done) lv.forEach(function (x) { x.trangThai = 'Hoàn thành'; x.pct = 100; });
      else if (u.pct != null || u.trangThai) nodeOverrides[w] = { pct: u.pct, trangThai: u.trangThai };
    });
    return { items: clones, missing, nodeOverrides };
  }

  /**
   * Bước 2 (sau recompute): ghi đè % / trạng thái của hạng mục và tính lại các cấp cha.
   * Cấp phase lấy trung bình đầu việc lá; lá nằm dưới hạng mục bị ghi đè được tính bằng % ghi đè.
   */
  function applyNodeOverrides(items, overrides, Core) {
    const keys = Object.keys(overrides || {});
    if (!keys.length) return;
    const byWbs = new Map(items.map(function (it) { return [String(it.wbs), it]; }));
    const leavesOf = leafIndex(items);
    const depth = function (w) { return String(w).split('.').length; };
    keys.forEach(function (w) {
      const it = byWbs.get(w);
      if (!it) return;
      const d = derive(overrides[w], it.effTrangThai, it.effPct);
      const paired = Core.pairStatusPct(d.trangThai, d.pct);
      it.effPct = paired.pct;
      it.effTrangThai = paired.trangThai;
    });
    const coveredPct = function (leaf) {
      let p = byWbs.get(String(leaf.parent || ''));
      let val = leaf.effPct || 0;
      while (p) {
        if (overrides[String(p.wbs)]) val = p.effPct || 0;
        p = byWbs.get(String(p.parent || ''));
      }
      return val;
    };
    const anc = new Set();
    keys.forEach(function (w) {
      let p = byWbs.get(String((byWbs.get(w) || {}).parent || ''));
      while (p) { if (!overrides[String(p.wbs)]) anc.add(String(p.wbs)); p = byWbs.get(String(p.parent || '')); }
    });
    Array.from(anc).sort(function (a, b) { return depth(b) - depth(a); }).forEach(function (w) {
      const it = byWbs.get(w);
      const kids = items.filter(function (x) { return String(x.parent || '') === w; });
      const vals = it.type === 'phase' ? leavesOf(w).map(coveredPct) : kids.map(function (x) { return x.effPct || 0; });
      if (!vals.length) return;
      const avg = Math.round(vals.reduce(function (a, b) { return a + b; }, 0) / vals.length);
      it.effPct = avg;
      if (vals.every(function (v) { return v >= 100; })) it.effTrangThai = 'Hoàn thành';
      else if (avg > 0) it.effTrangThai = 'Đang làm';
    });
  }

  /** Dữ liệu cho báo cáo: bản sao War Room + cập nhật từ mẫu Excel, đã recompute. */
  function buildReportData(data, updates, Core) {
    const a = applyTaskUpdates(data.items, updates, Core);
    const d = { items: a.items, meetings: data.meetings, config: data.config, holidays: data.holidays };
    Core.recomputeScheduleAndValidate(d);
    applyNodeOverrides(d.items, a.nodeOverrides, Core);
    return { data: d, missing: a.missing, applied: Object.keys(updates || {}).length - a.missing.length };
  }

  return {
    TEMPLATE_VERSION,
    SHEET_GUIDE, SHEET_INPUT, SHEET_TASKS, SHEET_DATA,
    htmlToText, textToHtml,
    templateBoxes, buildTemplateSheets, buildTemplateBuffer,
    parseTemplateBuffer, applyTaskUpdates, applyNodeOverrides, buildReportData,
  };
});
