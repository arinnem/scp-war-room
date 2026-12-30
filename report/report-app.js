/**
 * SCP War Room — trang tạo Báo cáo định kỳ Ban Chỉ đạo.
 * Số liệu tất định lấy từ Google Sheet công khai (như trang Gantt) qua ReportCore.computeReport;
 * phần nhận định bằng lời là các ô vàng (contenteditable) người lập điền, tự lưu localStorage theo kỳ.
 */
(function () {
  'use strict';
  const Core = window.GanttCore;
  const Xlsx = window.GanttXlsx;
  const RC = window.ReportCore;
  const RX = window.ReportXlsx;
  const $ = function (id) { return document.getElementById(id); };
  const esc = function (s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  };

  const params = new URLSearchParams(location.search || '');
  const sheetId = (params.get('sheet') || '').trim();
  const isLocal = !sheetId;
  const STORE = 'scp-report:';

  let data = null; // số liệu War Room gốc (đã recompute)
  let model = null;
  let srcLabel = '';
  let updCount = 0;

  // ───────── nạp dữ liệu (cùng nguồn với Gantt/Dashboard) ─────────
  function csvUrl(tab) {
    if (isLocal) return '../dashboard/data/' + tab + '.csv?v=' + Date.now();
    return Nguon.bang(sheetId, tab);
  }
  async function fetchTab(tab) {
    const res = await fetch(csvUrl(tab), { cache: 'no-store' });
    if (!res.ok) throw new Error(tab + ': HTTP ' + res.status);
    return res.text();
  }
  async function load() {
    setSrc('', 'Đang tải ' + (isLocal ? 'dữ liệu cục bộ' : 'Google Sheet') + '…');
    try {
      const got = await Promise.all([
        fetchTab('P_TongQuan'), fetchTab('P_Gantt_Database'), fetchTab('P_Weekly_Meetings'),
        fetchTab('P_Prioritized_Blocks_Ref').catch(function () { return ''; }), fetchTab('P_Config_Metadata'),
      ]);
      const imported = Xlsx.importPublicSheetCsvs(
        { tongQuanCsv: got[0], ganttCsv: got[1], meetingsCsv: got[2], blocksCsv: got[3], configCsv: got[4] },
        Core, { allowEmpty: true }
      );
      if (window.Cong) window.Cong.trangCon('report', Boolean(imported.demo));
      data = { items: imported.items, meetings: imported.meetings || [], config: imported.config, holidays: imported.holidays || [] };
      Core.recomputeScheduleAndValidate(data);
      srcLabel = (isLocal ? 'Dữ liệu cục bộ' : 'Google Sheet') + ' · ' + (imported.updatedAt || 'đã tải') + ' · ' + data.items.length + ' dòng';
      setSrc('ok', srcLabel);
      render();
    } catch (err) {
      setSrc('err', 'Không tải được dữ liệu: ' + (err && err.message ? err.message : err));
      $('p1').innerHTML = '<p style="padding:30px">Không tải được dữ liệu hệ thống. Mở trang từ Dashboard (có tham số <code>?sheet=</code>) và kiểm tra chia sẻ Google Sheet công khai.</p>';
    }
  }
  function setSrc(cls, text) {
    $('srcState').className = 'src ' + cls;
    $('srcText').textContent = text;
  }

  // ───────── ô nhận định ─────────
  function storeKey(key) { return STORE + (model ? model.period.end : '') + ':' + key; }
  function ph(key, hint, tag, inline) {
    let v = '';
    try { v = localStorage.getItem(storeKey(key)) || ''; } catch (e) { /* bỏ qua */ }
    const t = tag || 'div';
    return '<' + t + ' class="ph' + (inline ? ' inline' : '') + (v ? ' filled' : '') + '" contenteditable="true" data-key="' + esc(key) +
      '" data-hint="' + esc(hint) + '">' + v + '</' + t + '>';
  }
  function cleanHtml(html) {
    // chỉ giữ chữ + định dạng đậm/nghiêng/xuống dòng
    const box = document.createElement('div');
    box.innerHTML = html;
    box.querySelectorAll('*').forEach(function (n) {
      if (!/^(B|STRONG|I|EM|BR|U)$/.test(n.tagName)) n.replaceWith.apply(n, Array.from(n.childNodes));
      else Array.from(n.attributes).forEach(function (a) { n.removeAttribute(a.name); });
    });
    const out = box.innerHTML.trim();
    return /^(<br\s*\/?>|\s|&nbsp;)*$/i.test(out) ? '' : out;
  }
  function bindPh() {
    document.querySelectorAll('.ph').forEach(function (el) {
      el.addEventListener('input', function () {
        const v = cleanHtml(el.innerHTML);
        try { v ? localStorage.setItem(storeKey(el.dataset.key), v) : localStorage.removeItem(storeKey(el.dataset.key)); } catch (e) { /* bỏ qua */ }
        el.classList.toggle('filled', !!v);
        countPh();
      });
      el.addEventListener('blur', function () {
        const v = cleanHtml(el.innerHTML);
        if (!v) el.innerHTML = '';
      });
      el.addEventListener('paste', function (e) {
        e.preventDefault();
        const text = (e.clipboardData || window.clipboardData).getData('text/plain');
        document.execCommand('insertText', false, text);
      });
    });
    countPh();
  }
  function countPh() {
    const all = document.querySelectorAll('.ph');
    const left = Array.from(all).filter(function (x) { return !x.classList.contains('filled'); }).length;
    const el = $('phCount');
    el.textContent = left ? ('Còn ' + left + '/' + all.length + ' ô nhận định chưa điền') : 'Đã điền đủ nhận định';
    el.classList.toggle('ok', !left);
  }

  // ───────── nút + / − (chỉnh bố cục theo kỳ) ─────────
  function delBtn(eid, label) {
    return eid ? '<button type="button" class="ed-x" data-del="' + esc(eid) + '" data-label="' + esc(label || '') + '" title="Bỏ khỏi báo cáo kỳ này">−</button>' : '';
  }
  function addBtn(list, text) {
    return '<button type="button" class="ed-plus" data-add="' + esc(list) + '" title="Thêm vào báo cáo kỳ này">+' + (text ? ' ' + esc(text) : '') + '</button>';
  }

  // gạch đầu dòng trong thẻ (ẩn từng dòng, thêm dòng tự nhập)
  function bulletList(items, list, hint) {
    return '<ul class="ed-ul">' + items.map(function (x) {
      return '<li class="ed-host">' + (x.free ? ph(x.phKey, hint, 'span', true) : esc(x.text)) + delBtn(x.eid, x.free ? 'Dòng tự nhập' : x.text) + '</li>';
    }).join('') + '<li class="ed-row">' + addBtn(list) + '</li></ul>';
  }
  function tbParts(t) {
    return '<span class="tb-parts">' + t.parts.map(function (x) {
      return '<span class="tbp ed-host' + (x.flag ? ' fl' : '') + '">' + (x.free ? ph(x.phKey, 'Thông tin (tự nhập)', 'span', true) : esc(x.text)) + delBtn(x.eid, x.free ? 'Dòng tự nhập' : x.text) + '</span>';
    }).join('') + '<span class="ed-row">' + addBtn(t.partsList) + '</span>.</span>';
  }

  // ───────── dựng báo cáo ─────────
  function pbar(p) {
    return '<div class="pbar"><div class="pbar-t"><div class="pbar-f" style="width:' + p + '%"></div></div><b>' + p + '%</b></div>';
  }
  function ragBadge(r) {
    return '<span class="rag rag-' + r.code + '" title="Kỳ vọng theo thời gian: ' + r.expected + '%"><i></i>' + esc(r.label) + '</span>';
  }
  function kiList(rows, list) {
    return '<ul class="ki">' + rows.map(function (r) {
      if (r.free) {
        return '<li class="ed-host">' + ph(r.phKey, 'Chỉ tiêu (tự nhập)', 'span', true) + ' <b>' + ph(r.phKey + '-v', 'Số', 'span', true) + '</b>' + delBtn(r.eid, 'Dòng tự nhập') + '</li>';
      }
      return '<li class="ed-host ' + (r.strong ? 'tot ' : '') + (r.flag ? 'flag' : '') + '">' + esc(r.label) + ' <b>' + esc(r.value) + '</b>' + delBtn(r.eid, r.label) + '</li>';
    }).join('') + (list ? '<li class="ed-row">' + addBtn(list) + '</li>' : '') + '</ul>';
  }

  function renderP1(m) {
    const per = m.period;
    let h = '<header id="hdr"><div>' +
      '<span class="pill">Báo cáo định kỳ Dự án Sun Construction Platform (SCP) · Kỳ ' + esc(per.startLabel) + ' – ' + esc(per.endLabel) + ' (Tuần ' + per.week + ')</span>' +
      '<h1>Báo cáo Tổng quan Tiến độ Dự án SCP</h1>' +
      '<h2>Kính gửi Ban Chỉ đạo Dự án SCP · <i>Số liệu chốt đến ' + esc(per.endLabel) + '</i></h2>' +
      '</div><p class="meta">Đơn vị lập: <b>Tiểu ban Thư ký Dự án SCP</b></p></header>';

    h += '<div class="kpis">' + m.kpis.map(function (k) {
      if (k.kind === 'flags') {
        return '<div class="kpi amber"><div class="kl">' + esc(k.title) + '</div><div class="kv">' + esc(k.value) + '</div>' + kiList(k.rows, k.list) + '</div>';
      }
      return '<div class="kpi" style="--kc:' + esc(k.color || '#0B4AA2') + '"><div class="kl">' + esc(k.title) + '</div>' +
        '<div class="kv">' + esc(k.value) + (k.sub ? ' <span style="font-size:16px;font-weight:600;color:var(--mute)">(' + esc(k.sub) + ')</span>' : '') + '</div>' +
        kiList(k.rows, k.list) + '</div>';
    }).join('') + '</div>';

    h += '<div class="phd">Mức độ sẵn sàng các hạng mục báo cáo Ban Chỉ đạo <small>Mốc bàn giao ' + esc(m.bcd.deadline) + '</small></div>' +
      '<table class="bcd-tbl"><thead><tr><th style="width:43%">Hạng mục bàn giao ' + esc(m.bcd.deadline) + '</th><th style="width:20%">Tiểu ban chủ trì</th>' +
      '<th style="width:15%">Mốc trung gian</th><th style="width:12%">Tiến độ</th><th style="width:10%">Trạng thái</th></tr></thead><tbody>' +
      m.bcd.rows.map(function (r) {
        if (r.free) {
          return '<tr class="ed-host"><td colspan="5"><b class="hm">' + r.n + '.</b> ' + ph(r.phKey, 'Hạng mục / nội dung báo cáo BCĐ (tự nhập)', 'span', true) + delBtn(r.eid, 'Dòng tự nhập') + '</td></tr>';
        }
        const chips = r.chips && r.parts.length
          ? '<span class="subi">' + r.parts.map(function (p) {
            return '<span class="' + (p.pct === 0 ? 'z' : '') + '">' + esc(p.label.replace(/^Thư viện\s+/i, '')) + ' <b>' + p.pct + '%</b></span>';
          }).join('') + '</span>'
          : '';
        const flag = r.flaggedCount ? '<span class="nobao">' + esc(r.flaggedTb.join(', ')) + ' chưa nhận TT</span>' : '';
        return '<tr class="ed-host"><td><b class="hm">' + r.n + '. ' + esc(r.label) + '</b>' + chips + flag +
          '<span class="sub">' + ph(r.phKey, 'Nhận định ngắn: kết quả / vướng mắc chính', 'span', true) + '</span>' + delBtn(r.eid, r.label) + '</td>' +
          '<td>' + esc(r.lead || '—') + '</td>' +
          '<td>' + (r.next ? esc(r.next.name) + ' <b>' + esc(r.next.date) + '</b>' : 'Bàn giao <b>' + esc(r.end) + '</b>') + '</td>' +
          '<td>' + pbar(r.pct) + '</td><td>' + ragBadge(r.rag) + '</td></tr>';
      }).join('') + '<tr class="ed-row"><td colspan="5">' + addBtn('bcd', 'hạng mục') + '</td></tr></tbody></table>';

    const tl = m.gantt.timeline;
    h += '<div class="phd">Lộ trình triển khai các hạng mục chính <small>' + esc(tl.start) + ' – ' + esc(tl.end) + ' (vạch đỏ: chốt kỳ ' + esc(per.endLabel.slice(0, 5)) + ')</small></div>' +
      '<div class="card"><div class="eg" id="eg"></div></div>';
    h += '<div class="pf"><span><b>Báo cáo định kỳ Ban Chỉ đạo – Dự án SCP</b> · Kỳ ' + esc(per.startLabel) + ' – ' + esc(per.endLabel) +
      ' · Số liệu tự động từ Quản lý tiến độ SCP' + (updCount ? ' (kèm ' + updCount + ' cập nhật đầu việc của Tiểu ban Thư ký)' : '') + '</span><span>Trang 1/2</span></div>';
    $('p1').innerHTML = h;
    renderGantt(m);
  }

  function renderGantt(m) {
    const tl = m.gantt.timeline;
    const N = tl.days;
    const P = function (d) { return (d / N * 100).toFixed(3) + '%'; };
    const dayOf = function (ms) { return Math.round((ms - tl.startMs) / 86400000); };
    let acc = 0;
    const mgl = tl.months.slice(1).map(function (mo) { return '<div class="mgl" style="left:' + P(mo.startDay) + '"></div>'; }).join('');
    const today = mgl + '<div class="today" style="left:' + P(tl.cutDay + 0.5) + '"></div>';
    const cols = tl.months.map(function (mo) { return mo.days + 'fr'; }).join(' ');
    let h = '<div class="h">Hạng mục trọng tâm</div><div class="h">Tiểu ban chủ trì</div><div class="h c">Thời gian</div>' +
      '<div class="h tm" style="grid-template-columns:' + cols + '">' + tl.months.map(function (mo) { acc += mo.days; return '<span class="mo">' + esc(mo.label) + '</span>'; }).join('') +
      '<span class="tf" style="left:' + P(tl.cutDay + 0.5) + '">' + esc(m.period.endLabel.slice(0, 5)) + '</span></div>';
    const ms = m.gantt.milestones;
    const first = ms[0];
    const last = ms[ms.length - 1];
    h += '<div class="nm" style="color:var(--sh)">◆ Mốc triển khai chính</div><div class="pic">Ban Chỉ đạo &amp; BQL Dự án</div>' +
      '<div class="dt">' + (first ? esc(first.date) + ' – ' + esc(last.date) : '—') + '</div>' +
      '<div class="tr" style="min-height:52px">' + today + ms.map(function (x, i) {
        const d = dayOf(x.ms);
        const pos = (i % 2 ? 'dn' : 'up') + (d > N - 12 ? ' lf' : '');
        return '<div class="ms go" style="left:' + P(d + 0.5) + '"></div><div class="msl ' + pos + '" style="left:' + P(d + 0.5) + '">' + esc(x.label) + '</div>';
      }).join('') + '</div>';
    m.gantt.rows.forEach(function (r) {
      if (r.free) {
        h += '<div class="nm ed-host"><span>' + ph(r.phKey, 'Hạng mục (tự nhập)', 'span', true) + '</span>' + delBtn(r.eid, 'Dòng tự nhập') + '</div><div class="pic"></div><div class="dt"></div><div class="tr">' + today + '</div>';
        return;
      }
      const s = dayOf(r.startMs);
      const end = Math.min(dayOf(r.endMs) + 1, N);
      const lbl = end > N - 12
        ? '<span class="pl" style="right:calc(100% - ' + P(end) + ' + 6px)">' + r.pct + '%</span>'
        : '<span class="pl" style="left:calc(' + P(end) + ' + 6px)">' + r.pct + '%</span>';
      h += '<div class="nm ed-host"><span>' + esc(r.label) + (r.flaggedCount ? ' <span class="nobao">' + esc(r.flaggedTb.join(', ')) + ' chưa nhận TT</span>' : '') + '</span>' + delBtn(r.eid, r.label) + '</div>' +
        '<div class="pic">' + esc(r.lead || '—') + '</div><div class="dt">' + esc(r.start) + ' – ' + esc(r.end) + '</div>' +
        '<div class="tr" style="--cc:' + esc(r.color || '#0B4AA2') + '">' + today + '<div class="pb" style="left:' + P(s) + ';width:' + P(Math.max(0.6, end - s)) + ';--p:' + r.pct + '%"><i></i></div>' + lbl + '</div>';
    });
    h += '<div class="ed-row ed-grid">' + addBtn('gantt', 'hạng mục') + '</div>';
    $('eg').innerHTML = h;
  }

  function renderP2(m) {
    const per = m.period;
    let h = '<div class="phd" style="margin-top:0">Kết quả trong kỳ báo cáo &amp; Trọng tâm triển khai kỳ tới</div><div class="two-col">';
    h += '<div class="box"><div class="box-hd" style="--bc:var(--sh)">Kết quả trong kỳ báo cáo <small>' + esc(per.startLabel) + ' – ' + esc(per.endLabel) + '</small></div><div class="box-bd"><ul class="hl-list">' +
      (m.results.some(function (r) { return !r.free; }) ? '' : '<li class="empty-li">Không có đầu việc nào chạy trong kỳ.</li>') +
      m.results.map(function (r) {
        if (r.free) {
          return '<li class="ed-host"><span class="hl-tag">Khác</span><div>' + ph(r.phKey, r.extra ? 'Bổ sung kết quả khác ngoài trang Quản lý tiến độ SCP (nếu có)' : 'Kết quả (tự nhập)') + '</div>' + delBtn(r.eid, r.extra ? 'Dòng "Khác"' : 'Dòng tự nhập') + '</li>';
        }
        const facts = (r.active ? (r.done ? 'Xong ' + r.done + '/' + r.active + ' đầu việc trong kỳ' : r.active + ' đầu việc đang chạy') + ' · ' : '') + 'tiến độ ' + r.pct + '%' + (r.lead ? ' · ' + r.lead : '');
        return '<li class="ed-host"><span class="hl-tag' + (r.tag === 'Hoàn thành' ? ' go' : '') + '">' + esc(r.tag) + '</span><div><b>' + esc(r.name) + ':</b> <span class="auto-note">' + esc(facts) + '.</span> ' +
          ph(r.phKey, 'Kết quả nổi bật trong kỳ', 'span', true) + '</div>' + delBtn(r.eid, r.name) + '</li>';
      }).join('') +
      '<li class="ed-row">' + addBtn('res') + '</li></ul></div></div>';
    h += '<div class="box"><div class="box-hd" style="--bc:var(--navy)">Trọng tâm triển khai kỳ tới <small>đến ' + esc(per.nextEndLabel) + '</small></div><div class="box-bd"><ul class="hl-list">' +
      (m.next.some(function (x) { return !x.free; }) ? '' : '<li class="empty-li">Không có đầu việc đến hạn trong kỳ tới.</li>') +
      m.next.map(function (x) {
        if (x.free) {
          return '<li class="ed-host"><span class="hl-tag">Khác</span><div>' + ph(x.phKey, x.extra ? 'Trọng tâm / chỉ đạo khác cho kỳ tới' : 'Trọng tâm kỳ tới (tự nhập)') + '</div>' + delBtn(x.eid, x.extra ? 'Dòng "Khác"' : 'Dòng tự nhập') + '</li>';
        }
        const body = x.gate ? '<b>' + esc(x.title) + '</b>' : '<b>' + esc(x.title) + (x.texts.length ? ':</b> ' + esc(x.texts.join('; ')) : '</b>') + (x.lead ? ' <span class="auto-note">(' + esc(x.lead) + ')</span>' : '');
        return '<li class="ed-host"><span class="hl-tag' + (x.gate ? ' go' : '') + '">' + esc(x.date) + '</span><div>' + body + '</div>' + delBtn(x.eid, x.date + ' ' + x.title) + '</li>';
      }).join('') +
      '<li class="ed-row">' + addBtn('next') + '</li></ul></div></div></div>';

    // Tình hình cập nhật của các Tiểu ban (cột Báo cáo tuần)
    h += '<div class="phd">Tình hình cập nhật thông tin của các Tiểu ban <small>Tuần ' + per.week + ' · theo cột Báo cáo tuần</small></div><div class="tbs">' +
      m.tbCards.map(function (t) {
        if (t.free) {
          return '<div class="tb ed-host"><h4>' + ph(t.phKey + '-name', 'Đơn vị (tự nhập)', 'span', true) + '</h4><p>' + tbParts(t) + ' ' + ph(t.phKey, 'Ghi chú tuần', 'span', true) + '</p>' + delBtn(t.eid, 'Thẻ tự nhập') + '</div>';
        }
        const cls = t.status === 'r' ? 'r' : (t.status === 'g' ? '' : 'a');
        const st = t.status === 'r' ? 'r' : (t.status === 'g' ? 'g' : 'a');
        return '<div class="tb ed-host ' + cls + '"><h4>' + esc(t.short) + ' <span class="st ' + st + '">' + esc(t.statusLabel) + '</span></h4>' +
          '<p>' + tbParts(t) + ' ' + ph(t.phKey, 'Ghi chú tuần', 'span', true) + '</p>' + delBtn(t.eid, t.short) + '</div>';
      }).join('') + '<div class="ed-row ed-card">' + addBtn('tb', 'thẻ') + '</div></div>';

    // Nội dung cần lưu ý: phát hiện từ bộ quy tắc (chọn tối đa 3) + thẻ nhận định thủ công cho đủ 3
    const cards = m.riskCards.filter(function (c) { return c.finding; }).map(function (c) {
      const f = c.finding;
      return {
        eid: c.eid, delLabel: f.title,
        cls: f.level === 'r' ? 'red' : '', rag: f.level,
        title: f.title,
        body: bulletList(c.facts, c.factsList, 'Diễn giải (tự nhập)') +
          ph('risk-' + f.key + '-note', 'Nhận định: ảnh hưởng tới mốc / đường găng'),
        lb: 'Biện pháp kiểm soát',
        measures: bulletList(c.measures, c.measuresList, 'Biện pháp (tự nhập)') +
          ph('risk-' + f.key + '-measure', 'Biện pháp bổ sung (nếu có)'),
        rule: f.ruleName,
      };
    });
    m.riskCards.filter(function (c) { return c.manual; }).forEach(function (c) {
      const k = c.id;
      cards.push({
        eid: c.eid, delLabel: 'Thẻ tự nhập',
        cls: '', rag: 'a', titlePh: ph('risk-' + k + '-title', 'Nội dung cần lưu ý (nhận định)', 'span'),
        body: ph('risk-' + k + '-body', 'Mô tả, tác động tới mốc') + bulletList(c.facts, c.factsList, 'Diễn giải (tự nhập)'),
        lb: 'Giải pháp / Biện pháp kiểm soát',
        measures: ph('risk-' + k + '-measure', 'Giải pháp, đơn vị thực hiện, thời hạn') + bulletList(c.measures, c.measuresList, 'Biện pháp (tự nhập)'),
      });
    });
    h += '<div class="phd">Nội dung cần lưu ý và biện pháp kiểm soát <small>' + m.findings.length + ' phát hiện từ ' + m.rules.length + ' quy tắc hệ thống</small></div><div class="risks">' + cards.map(function (c, i) {
      return '<div class="risk-card ed-host ' + c.cls + '">' + delBtn(c.eid, c.delLabel) + '<div class="risk-n">' + (i + 1) + '</div><div class="risk-l"><span class="rag rag-' + c.rag + '"><i></i>' +
        (c.rule ? 'Quy tắc: ' + esc(c.rule) : 'Nội dung cần lưu ý') + '</span>' +
        '<h3>' + (c.titlePh || esc(c.title)) + '</h3>' + c.body + '</div><div class="risk-r"><span class="lb">' + esc(c.lb) + '</span>' + c.measures + '</div></div>';
    }).join('') + (cards.length < 3 ? '<div class="ed-row ed-card">' + addBtn('risk', 'nội dung cần lưu ý') + '</div>' : '') + '</div>';
    const others = m.findings.filter(function (f) { return m.riskSelected.indexOf(f.key) < 0; });
    if (others.length) {
      h += '<p class="risk-more"><b>Nội dung khác hệ thống phát hiện:</b> ' + others.map(function (f) { return esc(f.title); }).join(' · ') + '</p>';
    }
    h += '<div class="pf"><span><b>Báo cáo định kỳ Ban Chỉ đạo – Dự án SCP</b> · Kết quả &amp; Nội dung cần lưu ý · Kỳ ' + esc(per.startLabel) + ' – ' + esc(per.endLabel) + '</span><span>Trang 2/2</span></div>';
    $('p2').innerHTML = h;
  }

  // Chọn phát hiện đưa lên thẻ: mặc định 3 mục điểm cao nhất; người lập chọn lại trong bảng "Quy tắc lưu ý"
  function selKey(m) { return STORE + m.period.end + ':__risk_sel'; }
  function renderRulesPanel(m) {
    const sel = m.riskSelected;
    const box = $('rulesPanel');
    $('rulesCount').textContent = String(m.findings.length);
    box.innerHTML = '<div class="rp-sec">Phát hiện kỳ này <small>(chọn tối đa 3 đưa lên báo cáo; xếp theo điểm)</small></div>' +
      (m.findings.length ? m.findings.map(function (f) {
        return '<label class="rp-item"><input type="checkbox" data-fkey="' + esc(f.key) + '"' + (sel.indexOf(f.key) >= 0 ? ' checked' : '') + '>' +
          '<span class="rp-score ' + f.level + '">' + f.score + '</span><span><b>' + esc(f.title) + '</b><br><small>' + esc(f.ruleName) + '</small></span></label>';
      }).join('') : '<p class="rp-empty">Không có phát hiện nào.</p>') +
      '<div class="rp-sec">Quy tắc đang áp dụng</div><ul class="rp-rules">' + m.rules.map(function (r) {
        return '<li><b>' + esc(r.name) + '</b> <span class="rp-hit">' + r.hits + '</span><br><small>' + esc(r.text) + '</small></li>';
      }).join('') + '</ul><button type="button" class="pb-btn" id="btnRulesReset">Về mặc định (3 mục điểm cao nhất)</button>';
    box.querySelectorAll('input[data-fkey]').forEach(function (cb) {
      cb.addEventListener('change', function () {
        const keys = Array.from(box.querySelectorAll('input[data-fkey]:checked')).map(function (x) { return x.dataset.fkey; });
        if (keys.length > 3) { cb.checked = false; return; }
        try { localStorage.setItem(selKey(m), JSON.stringify(keys)); } catch (e) { /* bỏ qua */ }
        render();
        $('rulesPop').open = true;
      });
    });
    $('btnRulesReset').addEventListener('click', function () {
      try { localStorage.removeItem(selKey(m)); } catch (e) { /* bỏ qua */ }
      render();
      $('rulesPop').open = true;
    });
  }

  // ───────── cập nhật đầu việc từ mẫu Excel (chỉ áp vào báo cáo, không ghi về War Room) ─────────
  function updKey() { return STORE + $('inEnd').value + ':__task_upd'; }
  function readJson(key) {
    try { return JSON.parse(localStorage.getItem(key) || 'null'); } catch (e) { return null; }
  }
  function writeJson(key, val) {
    try { val == null ? localStorage.removeItem(key) : localStorage.setItem(key, JSON.stringify(val)); } catch (e) { /* bỏ qua */ }
  }
  function reportData() {
    const upd = readJson(updKey());
    updCount = 0;
    if (!upd || !Object.keys(upd).length) return data;
    const built = RX.buildReportData(data, upd, Core);
    updCount = built.applied;
    return built.data;
  }
  function showUpdState() {
    $('updState').hidden = !updCount;
    $('updText').textContent = 'Đang áp ' + updCount + ' cập nhật đầu việc từ Excel';
  }
  function toast(html, isErr) {
    const old = document.querySelector('.tpl-toast');
    if (old) old.remove();
    const el = document.createElement('div');
    el.className = 'tpl-toast' + (isErr ? ' err' : '');
    el.innerHTML = html + '<button type="button" aria-label="Đóng">×</button>';
    el.querySelector('button').addEventListener('click', function () { el.remove(); });
    document.body.appendChild(el);
    if (!isErr) setTimeout(function () { if (el.isConnected && !el.querySelector('ul')) el.remove(); }, 8000);
  }
  function periodNotes() {
    const pre = STORE + model.period.end + ':';
    const notes = {};
    Object.keys(localStorage).forEach(function (k) {
      if (k.indexOf(pre) === 0 && k.slice(pre.length).indexOf('__') !== 0) notes[k.slice(pre.length)] = localStorage.getItem(k);
    });
    return notes;
  }
  async function exportTemplate() {
    if (!model) return;
    const now = new Date();
    const state = {
      notes: periodNotes(),
      selection: readJson(selKey(model)),
      taskUpdates: readJson(updKey()) || {},
      source: srcLabel,
      exportedAt: now.toLocaleString('vi-VN'),
    };
    const buf = await RX.buildTemplateBuffer(model, data, Core, Xlsx, state);
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    a.download = 'mau-nhap-lieu-BCD-' + model.period.end.replace(/-/g, '') + '-tuan' + model.period.week + '.xlsx';
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  }
  async function importTemplate(file) {
    let got;
    try {
      got = await RX.parseTemplateBuffer(await file.arrayBuffer(), Xlsx);
    } catch (err) {
      toast('<b>Không nạp được file.</b> ' + esc(err && err.message ? err.message : err), true);
      return;
    }
    const moved = got.period.end !== $('inEnd').value;
    if (got.period.start) $('inStart').value = got.period.start;
    $('inEnd').value = got.period.end;
    if (got.period.today) $('inToday').value = got.period.today;
    const pre = STORE + got.period.end + ':';
    Object.keys(got.notes).forEach(function (k) {
      try { got.notes[k] ? localStorage.setItem(pre + k, got.notes[k]) : localStorage.removeItem(pre + k); } catch (e) { /* bỏ qua */ }
    });
    writeJson(pre + '__risk_sel', got.selection);
    writeJson(pre + '__task_upd', Object.keys(got.taskUpdates).length ? got.taskUpdates : null);
    render();
    const missing = Object.keys(got.taskUpdates).filter(function (w) { return !data.items.some(function (it) { return String(it.wbs) === w; }); });
    const warns = got.warnings.concat(missing.map(function (w) { return 'WBS ' + w + ' không có trong hệ thống, bỏ qua.'; }));
    toast('<b>Đã nạp mẫu Excel</b> kỳ ' + esc(model.period.startLabel) + ' – ' + esc(model.period.endLabel) + ': ' + got.counts.notes + ' nhận định, ' +
      updCount + ' cập nhật đầu việc' + (got.selection ? ', chọn ' + got.selection.length + ' nội dung cần lưu ý' : '') + '.' +
      (moved ? ' Đã chuyển sang kỳ của file.' : '') +
      (warns.length ? '<ul>' + warns.map(function (w) { return '<li>' + esc(w) + '</li>'; }).join('') + '</ul>' : ''));
  }

  // ───────── chỉnh bố cục + / − (lưu theo kỳ) ─────────
  function editKey() { return STORE + $('inEnd').value + ':__edits'; }
  function getEdits() {
    const e = readJson(editKey()) || {};
    e.hide = e.hide || {};
    e.add = e.add || {};
    return e;
  }
  function hasEdits() {
    const e = readJson(editKey());
    return !!(e && ((e.hide && Object.keys(e.hide).length) || (e.add && Object.keys(e.add).length)));
  }
  function saveEdits(e) { writeJson(editKey(), e); }
  function newId() { return Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36); }
  function explicitRisk(e) {
    if (!Array.isArray(e.add.risk)) e.add.risk = model.riskManualIds.map(function (id) { return { id }; });
  }
  function doDelete(eid, label) {
    const e = getEdits();
    const m = /^(.+):\+([^:]+)$/.exec(eid);
    if (/^risk:f:/.test(eid)) {
      explicitRisk(e);
      writeJson(selKey(model), model.riskSelected.filter(function (k) { return 'risk:f:' + k !== eid; }));
    } else if (/^risk:m:/.test(eid)) {
      explicitRisk(e);
      const id = eid.slice(7);
      e.add.risk = e.add.risk.filter(function (a) { return String(a.id) !== id; });
    } else if (m) {
      e.add[m[1]] = (e.add[m[1]] || []).filter(function (a) { return String(a.id) !== m[2]; });
    } else {
      e.hide[eid] = label || eid;
    }
    saveEdits(e);
    render();
  }
  function doAdd(list, what) {
    const e = getEdits();
    if (what.restore) delete e.hide[what.restore];
    else if (list === 'risk' && what.finding) {
      explicitRisk(e);
      writeJson(selKey(model), model.riskSelected.concat([what.finding]).slice(0, 3));
    } else if (list === 'risk') {
      explicitRisk(e);
      e.add.risk.push({ id: newId() });
    } else {
      e.add[list] = (e.add[list] || []).concat([what.wbs ? { id: newId(), wbs: what.wbs } : { id: newId() }]);
    }
    saveEdits(e);
    render();
  }
  function closeMenu() { const mm = document.querySelector('.ed-menu'); if (mm) mm.remove(); }
  function openMenu(btn) {
    closeMenu();
    const list = btn.dataset.add;
    const e = getEdits();
    const hiddenHere = Object.keys(e.hide).filter(function (k) { return k.indexOf(list + ':') === 0; });
    const menu = document.createElement('div');
    menu.className = 'ed-menu';
    let h = '';
    if (hiddenHere.length) {
      h += '<div class="em-sec">Hiện lại</div>' + hiddenHere.map(function (k) {
        return '<button type="button" class="em-it" data-restore="' + esc(k) + '">↺ ' + esc(e.hide[k] === true ? k : e.hide[k]) + '</button>';
      }).join('');
    }
    if (list === 'risk') {
      const pick = model.findings.filter(function (f) { return model.riskSelected.indexOf(f.key) < 0; });
      if (pick.length) {
        h += '<div class="em-sec">Phát hiện của hệ thống</div>' + pick.map(function (f) {
          return '<button type="button" class="em-it" data-finding="' + esc(f.key) + '"><span class="rp-score ' + f.level + '">' + f.score + '</span> ' + esc(f.title) + '</button>';
        }).join('');
      }
      h += '<button type="button" class="em-it em-free" data-free="1">✎ Thẻ tự nhập</button>';
    } else {
      if (list !== 'tb' && list.indexOf('~') < 0) {
        h += '<div class="em-sec">Hạng mục trên hệ thống (số liệu tự tính)</div><input type="search" class="em-q" placeholder="Tìm WBS hoặc tên…" autocomplete="off"><div class="em-res"></div>';
      }
      h += '<button type="button" class="em-it em-free" data-free="1">✎ ' + (list === 'tb' ? 'Thẻ tự nhập' : 'Dòng tự nhập') + '</button>';
      if (list.indexOf('~') >= 0 && !hiddenHere.length) { doAdd(list, { free: true }); return; }
    }
    menu.innerHTML = h;
    document.body.appendChild(menu);
    const r = btn.getBoundingClientRect();
    menu.style.top = (window.scrollY + r.bottom + 4) + 'px';
    menu.style.left = Math.max(8, Math.min(window.scrollX + r.left, window.scrollX + document.documentElement.clientWidth - menu.offsetWidth - 8)) + 'px';
    const q = menu.querySelector('.em-q');
    const res = menu.querySelector('.em-res');
    const cur = new Map((model._items || []).map(function (x) { return [String(x.wbs), x]; }));
    function search() {
      const t = (q.value || '').trim().toLowerCase();
      const hits = data.items.filter(function (it) {
        return !t || String(it.wbs).toLowerCase().indexOf(t) === 0 || String(it.name || '').toLowerCase().indexOf(t) >= 0;
      }).slice(0, 40);
      res.innerHTML = hits.map(function (it) {
        const c = cur.get(String(it.wbs)) || it;
        return '<button type="button" class="em-it" data-wbs="' + esc(it.wbs) + '"><b>' + esc(it.wbs) + '</b> ' + esc(it.name || '') + ' <small>' + Math.round(c.effPct || 0) + '%</small></button>';
      }).join('') || '<p class="rp-empty">Không tìm thấy.</p>';
    }
    if (q) { q.addEventListener('input', search); search(); setTimeout(function () { q.focus(); }, 0); }
    menu.addEventListener('click', function (ev) {
      const b = ev.target.closest('button');
      if (!b) return;
      ev.stopPropagation();
      if (b.dataset.restore) doAdd(list, { restore: b.dataset.restore });
      else if (b.dataset.finding) doAdd(list, { finding: b.dataset.finding });
      else if (b.dataset.wbs) doAdd(list, { wbs: b.dataset.wbs });
      else if (b.dataset.free) doAdd(list, { free: true });
      closeMenu();
    });
  }

  function render() {
    if (!data) return;
    const rd = reportData();
    showUpdState();
    model = RC.computeReport(rd, Core, {
      periodStart: $('inStart').value, periodEnd: $('inEnd').value, today: $('inToday').value,
      edits: readJson(editKey()) || {}, riskSelection: readJson(STORE + $('inEnd').value + ':__risk_sel'),
    });
    $('btnResetLayout').hidden = !hasEdits();
    model._items = rd.items;
    $('pbSub').textContent = 'Kỳ ' + model.period.startLabel + ' – ' + model.period.endLabel + ' · Tuần ' + model.period.week;
    document.title = 'Báo cáo định kỳ Ban Chỉ đạo – Dự án SCP (Kỳ ' + model.period.startLabel + ' – ' + model.period.endLabel + ')';
    renderP1(model);
    renderP2(model);
    renderRulesPanel(model);
    bindPh();
    if (document.body.classList.contains('free-edit')) setFreeEdit(true);
  }

  // ───────── sửa tự do, tải HTML, in ─────────
  function setFreeEdit(on) {
    document.body.classList.toggle('free-edit', on);
    document.querySelectorAll('.w .nm, .w .pic, .w td, .w h1, .w h2, .w .pill, .w .meta, .w .kv, .w .ki li, .w .hl-list li > div, .w .tb p, .w .risk-card h3, .w .risk-card p, .w .risk-card li')
      .forEach(function (el) { if (!el.closest('.ph') && !el.querySelector('.ph')) el.setAttribute('contenteditable', on ? 'true' : 'false'); });
    $('btnFreeEdit').classList.toggle('on', on);
  }
  async function saveHtml() {
    let css = '';
    try { css = await (await fetch('report.css')).text(); } catch (e) { /* bỏ qua */ }
    const doc = document.documentElement.cloneNode(true);
    doc.querySelectorAll('script, #gen-bar, .tpl-toast, .ed-x, .ed-row, .ed-menu, link[rel=stylesheet][href="report.css"], #btnSaveHtml, #homeLink').forEach(function (n) { n.remove(); });
    const phong = doc.querySelector('link[href="fonts/fonts.css"]'); // file tải về không có thư mục fonts/ bên cạnh
    if (phong) phong.setAttribute('href', 'https://fonts.googleapis.com/css2?family=Be+Vietnam+Pro:wght@400;500;600;700;800&family=Oswald:wght@500;600;700&display=swap');
    doc.querySelectorAll('[contenteditable]').forEach(function (n) { n.removeAttribute('contenteditable'); });
    doc.querySelectorAll('.ph').forEach(function (n) { if (!n.textContent.trim()) n.remove(); else n.classList.add('filled'); });
    doc.querySelectorAll('ul.ed-ul > li, .tb-parts > .tbp').forEach(function (n) { if (!n.textContent.replace(/−/g, '').trim()) n.remove(); });
    doc.querySelector('body').classList.remove('has-gen', 'free-edit', 'slide-mode');
    const st = document.createElement('style');
    st.textContent = css;
    doc.querySelector('head').appendChild(st);
    const sc = document.createElement('script');
    sc.textContent = '(' + initNav.toString() + ')();';
    doc.querySelector('body').appendChild(sc);
    const html = '<!DOCTYPE html>\n' + doc.outerHTML;
    const name = 'bao-cao-BCD-' + model.period.end.replace(/-/g, '') + '-tuan' + model.period.week + '.html';
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([html], { type: 'text/html;charset=utf-8' }));
    a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  }

  // Điều hướng trình chiếu (cũng nhúng vào bản HTML tải về)
  function initNav() {
    const slides = Array.from(document.querySelectorAll('section.pg'));
    const tabs = Array.from(document.querySelectorAll('#pres-bar .pb-tab'));
    const btnMode = document.getElementById('btnMode');
    const btnPrev = document.getElementById('btnPrev');
    const btnNext = document.getElementById('btnNext');
    const btnPrint = document.getElementById('btnPrint');
    let cur = 0;
    let slide = false;
    function ui() {
      tabs.forEach(function (t, i) { t.classList.toggle('on', i === cur); });
      slides.forEach(function (s, i) { s.classList.toggle('active-slide', i === cur); });
      if (btnPrev) btnPrev.disabled = cur <= 0;
      if (btnNext) btnNext.disabled = cur >= slides.length - 1;
    }
    function go(i) {
      cur = Math.max(0, Math.min(slides.length - 1, i));
      ui();
      if (slide) window.scrollTo({ top: 0, behavior: 'smooth' });
      else window.scrollTo({ top: slides[cur].getBoundingClientRect().top + window.scrollY - 120, behavior: 'smooth' });
    }
    tabs.forEach(function (t) { t.addEventListener('click', function () { go(Number(t.dataset.slide)); }); });
    if (btnPrev) btnPrev.addEventListener('click', function () { go(cur - 1); });
    if (btnNext) btnNext.addEventListener('click', function () { go(cur + 1); });
    if (btnPrint) btnPrint.addEventListener('click', function () { window.print(); });
    if (btnMode) btnMode.addEventListener('click', function () {
      slide = !slide;
      document.body.classList.toggle('slide-mode', slide);
      btnMode.classList.toggle('on', slide);
      btnMode.querySelector('span').textContent = slide ? 'Xem cuộn' : 'Chế độ Slide';
      ui();
    });
    document.addEventListener('keydown', function (e) {
      if (!slide || (e.target && e.target.isContentEditable)) return;
      if (e.key === 'ArrowRight' || e.key === 'PageDown') { e.preventDefault(); go(cur + 1); }
      else if (e.key === 'ArrowLeft' || e.key === 'PageUp') { e.preventDefault(); go(cur - 1); }
    });
    ui();
  }

  function boot() {
    if (sheetId) $('homeLink').setAttribute('href', '../dashboard/?sheet=' + encodeURIComponent(sheetId));
    else if (params.get('src') === 'local') $('homeLink').setAttribute('href', '../dashboard/?src=local');
    const todayIso = RC.utcToIso(Date.UTC(new Date().getFullYear(), new Date().getMonth(), new Date().getDate()));
    const p = RC.defaultPeriod(params.get('today') || todayIso);
    $('inToday').value = params.get('today') || todayIso;
    $('inStart').value = params.get('from') || p.start;
    $('inEnd').value = params.get('to') || p.end;
    ['inStart', 'inEnd', 'inToday'].forEach(function (id) { $(id).addEventListener('change', render); });
    $('btnFreeEdit').addEventListener('click', function () { setFreeEdit(!document.body.classList.contains('free-edit')); });
    $('btnClearNotes').addEventListener('click', function () {
      if (!model || !confirm('Xóa toàn bộ nhận định đã điền cho kỳ ' + model.period.startLabel + ' – ' + model.period.endLabel + ' trên máy này?')) return;
      const pre = STORE + model.period.end + ':';
      Object.keys(localStorage).forEach(function (k) { if (k.indexOf(pre) === 0 && k !== pre + '__task_upd') localStorage.removeItem(k); });
      render();
    });
    $('btnSaveHtml').addEventListener('click', function () { if (model) saveHtml(); });
    $('btnExportTpl').addEventListener('click', function () {
      exportTemplate().catch(function (err) { toast('<b>Không xuất được mẫu Excel.</b> ' + esc(err && err.message ? err.message : err), true); });
    });
    $('btnImportTpl').addEventListener('click', function () { $('tplFile').value = ''; $('tplFile').click(); });
    $('tplFile').addEventListener('change', function () { if ($('tplFile').files[0]) importTemplate($('tplFile').files[0]); });
    $('btnClearUpd').addEventListener('click', function () {
      if (!confirm('Bỏ các cập nhật đầu việc từ Excel của kỳ này và quay về số liệu hệ thống?')) return;
      writeJson(updKey(), null);
      render();
    });
    document.addEventListener('click', function (e) {
      const del = e.target.closest('[data-del]');
      const add = e.target.closest('[data-add]');
      if (del) { e.preventDefault(); closeMenu(); doDelete(del.dataset.del, del.dataset.label); return; }
      if (add) { e.preventDefault(); e.stopPropagation(); openMenu(add); return; }
      if (!e.target.closest('.ed-menu')) closeMenu();
    });
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape') closeMenu(); });
    $('btnResetLayout').addEventListener('click', function () {
      if (!model || !confirm('Khôi phục bố cục mặc định cho kỳ ' + model.period.startLabel + ' – ' + model.period.endLabel + '? (Nhận định đã điền vẫn giữ.)')) return;
      writeJson(editKey(), null);
      writeJson(selKey(model), null);
      render();
    });
    document.addEventListener('click', function (e) {
      const pop = $('rulesPop');
      if (pop && pop.open && !pop.contains(e.target)) pop.open = false;
    });
    initNav();
    load();
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot);
  else boot();
})();
