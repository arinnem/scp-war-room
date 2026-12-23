/**
 * SCP War Room — Báo cáo định kỳ Ban Chỉ đạo: tính số liệu tất định từ dữ liệu Gantt.
 * UMD thuần (Browser: window.ReportCore · Node: require). Không gọi mạng, không đụng DOM.
 *
 * Đầu vào: data = { items, meetings, config, holidays } đã qua GanttCore.recomputeScheduleAndValidate
 * (có effStart/effEnd theo ngày làm việc, effPct, effTrangThai).
 * Đầu ra: một "model" báo cáo gồm các con số / danh sách tính được; phần nhận định bằng lời
 * do người lập điền ở trang báo cáo.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.ReportCore = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const MS_DAY = 86400000;
  const BAO_CAO_CHUA = 'Chưa nhận được thông tin';
  const BAO_CAO_DA = 'Đã nhận';

  // Bố cục mặc định theo lộ trình MVP v1 (WBS). Thiếu WBS nào thì ô đó tự bỏ qua.
  const DEFAULT_LAYOUT = {
    kpis: [
      { kind: 'flags', title: 'Lưu ý trọng tâm' },
      {
        title: 'Mốc kế tiếp · Ban Chỉ đạo', phase: '1', color: '#0B4AA2', countdown: true,
        total: 'Tiến độ chung hạng mục BCĐ',
        items: [
          { label: 'Mã DA & WBS cấp 4', wbs: ['1.1'] },
          { label: 'Bộ 6 thư viện GĐ1', wbs: ['1.2', '1.3', '1.4', '1.5', '1.6', '1.7'] },
          { label: 'ECM, SAP, BPM & BIM', wbs: ['1.8'] },
        ],
      },
      {
        title: 'Mốc Golive đợt đầu', phase: '2', color: '#1E7BE0',
        total: 'MVP1A',
        items: [
          { label: 'AI bóc tách khối lượng', wbs: ['2.1'] },
          { label: 'Khung BMI & TMĐT 3 tầng', wbs: ['2.2'] },
          { label: 'Đấu thầu / LCNT', wbs: ['2.3'] },
        ],
      },
      {
        title: 'Lộ trình mở rộng', phase: '4', color: '#1E8F86',
        items: [
          { label: 'MVP1B · Quy hoạch & Thiết kế', wbs: ['3'], strong: true },
          { label: 'MVP2 · Giá, Đấu thầu, Mua sắm', wbs: ['4'], strong: true },
        ],
      },
    ],
    bcdPhase: '1',
    bcdRows: [
      { title: 'Phân hệ Mã dự án ĐTXD chuẩn & cây WBS cấp 4', wbs: ['1.1'] },
      { title: 'Bộ 6 thư viện tra cứu GĐ1', wbs: ['1.2', '1.3', '1.4', '1.5', '1.6', '1.7'], chips: true, lead: 'Tiểu ban chuyên môn được phân công' },
      { title: 'Lõi nền tảng ECM, tích hợp SAP & lõi phê duyệt BPM', wbs: ['1.8'] },
    ],
    ganttRows: [
      { label: 'Bộ 6 thư viện GĐ1', wbs: ['1.2', '1.3', '1.4', '1.5', '1.6', '1.7'], lead: 'Tiểu ban chuyên môn được phân công', color: '#0B4AA2' },
      { label: 'Phân hệ Mã dự án ĐTXD chuẩn & cây WBS cấp 4', wbs: ['1.1'], color: '#0B4AA2' },
      { label: 'Lõi nền tảng SCP: ECM, SAP, BPM & thiết kế BIM', wbs: ['1.8'], color: '#0B4AA2' },
      { label: 'MVP1A · AI bóc tách, khung BMI & TMĐT 3 tầng', wbs: ['2.1', '2.2'], color: '#1E7BE0' },
      { label: 'Đấu thầu chạy sớm ở MVP1 · LCNT', wbs: ['2.3'], color: '#1E7BE0' },
      { label: 'MVP1B · Quy hoạch, Pháp lý QH & Quản lý Thiết kế', wbs: ['3'], color: '#2B78C5' },
      { label: 'MVP2 · Giá GĐ2, Đấu thầu, Mua sắm, Hợp đồng, Tiến độ', wbs: ['4'], color: '#1E8F86' },
    ],
    milestonePhases: ['1', '2', '3', '4'],
    nextDays: 14,
    maxResults: 6,
    maxNext: 7,
  };

  /**
   * Bộ quy tắc nhận diện "Nội dung cần lưu ý" — chạy trên dữ liệu War Room, không viết tay.
   * Mỗi quy tắc: id, tên, bật/tắt, tham số, mức điểm (để xếp hạng) và biện pháp gợi ý mặc định.
   * Điểm ≥ 70 → mức đỏ, còn lại → vàng. Sửa tham số tại đây hoặc truyền opts.rules.
   */
  const DEFAULT_RULES = [
    { id: 'MOC_NGUY_CO', name: 'Mốc cổng sắp tới có nguy cơ trễ', enabled: true,
      params: { windowDays: 45, lagPoints: 15 },
      describe: 'Giai đoạn có mốc trong {windowDays} ngày tới và tiến độ thấp hơn kỳ vọng theo thời gian ≥ {lagPoints} điểm.',
      measures: ['Chốt danh sách việc bắt buộc cho mốc; việc không kịp chuyển sang đợt sau.', 'Họp điều phối với các Tiểu ban chủ trì các hạng mục thấp nhất.'] },
    { id: 'BAO_CAO', name: 'Chưa nhận được thông tin báo cáo tuần', enabled: true, params: {},
      describe: 'Đầu việc có cột Báo cáo tuần = "Chưa nhận được thông tin", gom theo Tiểu ban chủ trì.',
      measures: ['Gửi danh sách đơn vị "Chưa nhận được thông tin" cho Tiểu ban Thanh tra, tuân thủ để ghi nhận và xử lý.', 'Hệ thống giữ cờ đến khi Tiểu ban gửi phiếu cập nhật.'] },
    { id: 'QUA_HAN', name: 'Đầu việc quá hạn chưa hoàn thành', enabled: true, params: {},
      describe: 'Đầu việc có ngày kết thúc ≤ ngày chốt kỳ nhưng chưa đạt 100%.',
      measures: ['Tiểu ban chủ trì xác nhận ngày hoàn thành mới và cập nhật trên trang Quản lý tiến độ SCP.', 'Đầu việc thuộc đường găng: báo cáo BCĐ nếu ảnh hưởng mốc.'] },
    { id: 'CHAM_KH', name: 'Hạng mục chậm so với kế hoạch', enabled: true, params: { lagPoints: 25 },
      describe: 'Hạng mục (cấp 2) có tiến độ thấp hơn kỳ vọng theo thời gian ≥ {lagPoints} điểm.',
      measures: ['Rà soát nguồn lực và lập kế hoạch bù cho các hạng mục chậm.'] },
    { id: 'ZERO_GAN_HAN', name: 'Hạng mục chưa có tiến độ khi gần đến hạn', enabled: true, params: { windowDays: 30 },
      describe: 'Hạng mục (cấp 2) vẫn 0% và đến hạn trong ≤ {windowDays} ngày.',
      measures: ['Xác định đầu mối và tổ chức buổi lấy đầu bài / khởi động ngay trong tuần.'] },
    { id: 'CHUA_KHOI_DONG', name: 'Đầu việc đến ngày bắt đầu nhưng chưa khởi động', enabled: true, params: { graceDays: 3 },
      describe: 'Đầu việc đã qua ngày bắt đầu > {graceDays} ngày mà vẫn 0% và chưa tạm dừng.',
      measures: ['Tiểu ban chủ trì xác nhận lại ngày bắt đầu hoặc cập nhật tiến độ thực tế.'] },
    { id: 'PHU_THUOC', name: 'Đầu việc bị chặn bởi việc phụ thuộc', enabled: true, params: {},
      describe: 'Đầu việc chưa xong có việc phụ thuộc (cột Deps) đã quá hạn mà chưa xong.',
      measures: ['Ưu tiên gỡ việc phụ thuộc; cân nhắc làm song song phần không phụ thuộc.'] },
    { id: 'TAM_DUNG', name: 'Đầu việc đang tạm dừng', enabled: true, params: {},
      describe: 'Đầu việc có trạng thái "Tạm dừng".',
      measures: ['Xác nhận lý do tạm dừng và thời điểm tiếp tục.'] },
  ];

  // ───────── tiện ích ngày ─────────
  function isoToUtc(iso) {
    const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(iso || ''));
    return m ? Date.UTC(+m[1], +m[2] - 1, +m[3]) : NaN;
  }
  function utcToIso(ms) {
    const d = new Date(ms);
    return d.getUTCFullYear() + '-' + String(d.getUTCMonth() + 1).padStart(2, '0') + '-' + String(d.getUTCDate()).padStart(2, '0');
  }
  function ddmm(ms) {
    const d = new Date(ms);
    return String(d.getUTCDate()).padStart(2, '0') + '/' + String(d.getUTCMonth() + 1).padStart(2, '0');
  }
  function ddmmyyyy(ms) {
    return ddmm(ms) + '/' + new Date(ms).getUTCFullYear();
  }
  // Tuần ISO-8601 của một ngày
  function isoWeek(ms) {
    const d = new Date(ms);
    const day = (d.getUTCDay() + 6) % 7; // 0 = thứ Hai
    const th = Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate() - day + 3); // thứ Năm cùng tuần
    const y = new Date(th).getUTCFullYear();
    return 1 + Math.floor((th - Date.UTC(y, 0, 1)) / MS_DAY / 7);
  }
  // Kỳ mặc định: thứ Hai → thứ Bảy của tuần trước (so với ngày lập)
  function defaultPeriod(todayIso) {
    const t = isoToUtc(todayIso);
    const dow = (new Date(t).getUTCDay() + 6) % 7; // 0 = thứ Hai
    const monThis = t - dow * MS_DAY;
    const mon = monThis - 7 * MS_DAY;
    return { start: utcToIso(mon), end: utcToIso(mon + 5 * MS_DAY) };
  }
  // Viết tắt tên Tiểu ban: "Tiểu ban G2" → "TB G2"
  function shortTb(name) {
    return String(name || '').replace(/^\s*Tiểu\s+ban\s+/i, 'TB ').trim();
  }
  function avg(list) {
    if (!list.length) return 0;
    return Math.round(list.reduce(function (s, x) { return s + (Number(x) || 0); }, 0) / list.length);
  }
  function uniq(list) {
    const out = [];
    list.forEach(function (x) { if (x && out.indexOf(x) < 0) out.push(x); });
    return out;
  }

  /**
   * Đánh giá RAG tất định: so % thực tế với % kỳ vọng theo thời gian đã trôi qua (tuyến tính).
   * lệch ≥ −10 điểm: Bám sát · ≥ −25: Cần bám sát · thấp hơn: Chậm. 100% = Hoàn thành.
   */
  function ragFor(pct, startMs, endMs, asOfMs) {
    const p = Math.max(0, Math.min(100, Math.round(Number(pct) || 0)));
    if (p >= 100) return { code: 'g', label: 'Hoàn thành', expected: 100 };
    let expected = 0;
    if (asOfMs >= endMs) expected = 100;
    else if (asOfMs > startMs) expected = Math.round(((asOfMs - startMs) / Math.max(MS_DAY, endMs - startMs)) * 100);
    const diff = p - expected;
    if (diff >= -10) return { code: 'g', label: 'Bám sát', expected };
    if (diff >= -25) return { code: 'a', label: 'Cần bám sát', expected };
    return { code: 'r', label: 'Chậm', expected };
  }

  function computeReport(data, Core, opts) {
    opts = opts || {};
    const layout = opts.layout || DEFAULT_LAYOUT;
    const items = (data && data.items) || [];
    const config = (data && data.config) || {};
    const holidays = (data && data.holidays) || [];
    const meetings = (data && data.meetings) || [];

    const today = opts.today || utcToIso(Date.now());
    const per = (opts.periodStart && opts.periodEnd) ? { start: opts.periodStart, end: opts.periodEnd } : defaultPeriod(today);
    const pStart = isoToUtc(per.start);
    const pEnd = isoToUtc(per.end);
    const nextEnd = pEnd + (layout.nextDays || 14) * MS_DAY;

    const byWbs = new Map();
    items.forEach(function (it) { byWbs.set(String(it.wbs), it); });

    // Chỉnh sửa bố cục của người lập (nút + / − trên trang, lưu theo kỳ):
    // edits = { hide: { '<eid>': true }, add: { '<listId>': [{ id, wbs? }] } } — wbs: hạng mục War Room (số liệu tự tính), không có wbs: dòng tự nhập
    const edits = opts.edits || {};
    const hidden = edits.hide || {};
    const isHidden = function (eid) { return !!hidden[eid]; };
    const addsOf = function (list) { return Array.isArray((edits.add || {})[list]) ? edits.add[list] : []; };
    const childrenOf = new Map();
    items.forEach(function (it) {
      const p = String(it.parent || '');
      if (!childrenOf.has(p)) childrenOf.set(p, []);
      childrenOf.get(p).push(it);
    });
    function dateMs(day) {
      const d = Core.getWorkingDate(day, config, holidays);
      return Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
    }
    function isLeaf(it) {
      return it.type === 'task' && !(childrenOf.get(String(it.wbs)) || []).length;
    }
    function leavesUnder(wbs) {
      const out = [];
      const root = byWbs.get(String(wbs));
      if (!root) return out;
      const stack = [root];
      const seen = new Set();
      while (stack.length) {
        const n = stack.pop();
        if (seen.has(n.wbs)) continue;
        seen.add(n.wbs);
        const kids = childrenOf.get(String(n.wbs)) || [];
        if (!kids.length && n.type === 'task') out.push(n);
        kids.forEach(function (k) { stack.push(k); });
      }
      return out;
    }
    const leaves = items.filter(isLeaf);
    const flaggedLeaf = function (it) { return String(it.baoCaoTuan || '').trim() === BAO_CAO_CHUA; };

    // Gộp một nhóm WBS: % = trung bình % các WBS (như cách gộp hạng mục), ngày = min/max
    function group(wbsList, label, extra) {
      const nodes = wbsList.map(function (w) { return byWbs.get(String(w)); }).filter(Boolean);
      if (!nodes.length) return null;
      const lv = [];
      nodes.forEach(function (n) { (isLeaf(n) ? [n] : leavesUnder(n.wbs)).forEach(function (x) { lv.push(x); }); });
      const s = Math.min.apply(null, nodes.map(function (n) { return n.effStart || 1; }));
      const e = Math.max.apply(null, nodes.map(function (n) { return n.effEnd || 1; }));
      const sMs = dateMs(s);
      const eMs = dateMs(e);
      const pct = nodes.length === 1 ? Math.round(Number(nodes[0].effPct) || 0) : avg(nodes.map(function (n) { return n.effPct; }));
      const leads = uniq(nodes.map(function (n) { return n.pic; }));
      const flagged = lv.filter(flaggedLeaf);
      const flaggedTb = uniq(flagged.map(function (x) { return shortTb(x.pic); }));
      // mốc trung gian: đầu việc lá chưa xong, kết thúc sớm nhất sau ngày chốt kỳ
      const upcoming = lv.filter(function (x) { return (x.effPct || 0) < 100 && dateMs(x.effEnd) > pEnd; })
        .sort(function (a, b) { return a.effEnd - b.effEnd; })[0];
      return Object.assign({
        label: label || (nodes.length === 1 ? nodes[0].name : ''),
        wbs: nodes.map(function (n) { return n.wbs; }),
        startMs: sMs, endMs: eMs, start: ddmm(sMs), end: ddmm(eMs), pct,
        lead: leads.length > 2 ? '' : leads.map(shortTb).join(', '),
        support: uniq(nodes.map(function (n) { return n.support; })).join(', '),
        rag: ragFor(pct, sMs, eMs, pEnd),
        flaggedCount: flagged.length, flaggedTb,
        leafCount: lv.length,
        doneCount: lv.filter(function (x) { return (x.effPct || 0) >= 100; }).length,
        next: upcoming ? { name: upcoming.name, date: ddmm(dateMs(upcoming.effEnd)) } : null,
        parts: nodes.length > 1 ? nodes.map(function (n) { return { label: n.name, pct: Math.round(Number(n.effPct) || 0), flagged: leavesUnder(n.wbs).some(flaggedLeaf) }; }) : [],
      }, extra || {});
    }

    // ── Báo cáo tuần theo Tiểu ban chủ trì (cột BaoCao_Tuan) ──
    const tbMap = new Map();
    leaves.forEach(function (it) {
      const key = it.maTB || it.pic || '—';
      if (!tbMap.has(key)) tbMap.set(key, { ma: it.maTB || '', name: it.pic || key, short: shortTb(it.pic || key), tasks: [], flagged: 0, received: 0 });
      const g = tbMap.get(key);
      g.tasks.push(it);
      const bc = String(it.baoCaoTuan || '').trim();
      if (bc === BAO_CAO_CHUA) g.flagged += 1;
      else if (bc === BAO_CAO_DA) g.received += 1;
    });
    const tieuBan = Array.from(tbMap.values()).map(function (g) {
      const status = g.flagged ? 'r' : (g.received ? 'g' : 'n');
      return {
        ma: g.ma, name: g.name, short: g.short,
        taskCount: g.tasks.length,
        pct: avg(g.tasks.map(function (x) { return x.effPct; })),
        done: g.tasks.filter(function (x) { return (x.effPct || 0) >= 100; }).length,
        flagged: g.flagged, received: g.received,
        status,
        statusLabel: status === 'r' ? BAO_CAO_CHUA : (status === 'g' ? BAO_CAO_DA : 'Chưa đánh dấu'),
        flaggedNames: g.tasks.filter(flaggedLeaf).map(function (x) { return x.name; }),
      };
    }).sort(function (a, b) {
      const o = { r: 0, g: 1, n: 2 };
      return (o[a.status] - o[b.status]) || a.short.localeCompare(b.short, 'vi');
    });
    const flaggedTotal = tieuBan.reduce(function (s, t) { return s + t.flagged; }, 0);
    const flaggedUnits = tieuBan.filter(function (t) { return t.status === 'r'; });

    // ── KPI ──
    function addedKpiRows(list) {
      return addsOf(list).map(function (a) {
        const eid = list + ':+' + a.id;
        if (!a.wbs) return { free: true, id: a.id, eid, phKey: 'free-' + list + '-' + a.id };
        const g = group([a.wbs]);
        return g ? { label: g.label, value: g.pct + '%', flag: g.flaggedCount > 0, wbs: g.wbs, eid, added: true } : null;
      }).filter(Boolean);
    }
    const kpis = layout.kpis.map(function (k, ki) {
      const list = 'kpi' + ki;
      if (k.kind === 'flags') {
        return {
          kind: 'flags', title: k.title, list,
          value: flaggedUnits.length ? (flaggedUnits.length + ' Tiểu ban') : 'Đủ thông tin',
          rows: flaggedUnits.map(function (t) { return { label: t.short + ' · đầu việc gắn cờ', value: String(t.flagged), flag: true }; })
            .concat([{ label: 'Tổng đầu việc "' + BAO_CAO_CHUA + '"', value: String(flaggedTotal), strong: true, flag: flaggedTotal > 0 }]),
        };
      }
      const ph = byWbs.get(String(k.phase));
      const rows = [];
      if (k.total && ph && !isHidden(list + ':total')) rows.push({ label: k.total, value: Math.round(ph.effPct || 0) + '%', strong: true, eid: list + ':total' });
      k.items.forEach(function (x, j) {
        const g = group(x.wbs, x.label);
        if (g && !isHidden(list + ':' + j)) rows.push({ label: x.label, value: g.pct + '%', strong: !!x.strong, flag: g.flaggedCount > 0, wbs: g.wbs, eid: list + ':' + j });
      });
      addedKpiRows(list).forEach(function (r) { rows.push(r); });
      const endMs = ph ? dateMs(ph.effEnd) : NaN;
      return {
        kind: 'phase', title: k.title, color: k.color, list,
        value: ph ? ddmmyyyy(endMs) : '—',
        sub: (ph && k.countdown) ? ('còn ' + Math.max(0, Math.round((endMs - pEnd) / MS_DAY)) + ' ngày') : '',
        rows,
      };
    });

    // ── Bảng sẵn sàng BCĐ ──
    const bcdPhaseItem = byWbs.get(String(layout.bcdPhase));
    const bcd = {
      deadline: bcdPhaseItem ? ddmmyyyy(dateMs(bcdPhaseItem.effEnd)) : '',
      rows: layout.bcdRows.map(function (r, i) {
        if (isHidden('bcd:' + i)) return null;
        const g = group(r.wbs, r.title, { phKey: 'bcd-' + (i + 1), eid: 'bcd:' + i });
        if (!g) return null;
        if (r.lead) g.lead = r.lead;
        g.chips = !!r.chips;
        return g;
      }).filter(Boolean).concat(addsOf('bcd').map(function (a) {
        const eid = 'bcd:+' + a.id;
        if (!a.wbs) return { free: true, id: a.id, eid, phKey: 'bcd-free-' + a.id };
        const g = group([a.wbs], null, { phKey: 'bcd-add-' + a.id, eid, added: true });
        if (g) g.chips = false;
        return g;
      }).filter(Boolean)),
    };
    bcd.rows.forEach(function (r, i) { r.n = i + 1; });

    // ── Gantt điều hành ──
    const gRows = layout.ganttRows.map(function (r, i) {
      if (isHidden('gantt:' + i)) return null;
      const g = group(r.wbs, r.label, { color: r.color, eid: 'gantt:' + i });
      if (g && r.lead) g.lead = r.lead;
      return g;
    }).filter(Boolean).concat(addsOf('gantt').map(function (a) {
      const eid = 'gantt:+' + a.id;
      if (!a.wbs) return { free: true, id: a.id, eid, phKey: 'gantt-free-' + a.id };
      return group([a.wbs], null, { color: '#5B6678', eid, added: true });
    }).filter(Boolean));
    const milestones = (layout.milestonePhases || []).map(function (w) {
      const ph = byWbs.get(String(w));
      if (!ph) return null;
      const ms = dateMs(ph.effEnd);
      return { ms, date: ddmm(ms), label: ddmm(ms) + ' · ' + String(ph.period || ph.name || '').replace(/\s*·?\s*\d{2}\/\d{2}\s*$/, '').trim() };
    }).filter(Boolean);
    // gộp mốc trùng ngày
    const msMerged = [];
    milestones.sort(function (a, b) { return a.ms - b.ms; }).forEach(function (m) {
      const last = msMerged[msMerged.length - 1];
      if (last && last.ms === m.ms) last.label += ' & ' + m.label.split(' · ').slice(1).join(' · ');
      else msMerged.push(m);
    });
    let tlStart = gRows.length ? Math.min.apply(null, gRows.map(function (g) { return g.startMs; })) : pStart;
    let tlEnd = gRows.length ? Math.max.apply(null, gRows.map(function (g) { return g.endMs; })) : nextEnd;
    tlStart = Math.min(tlStart, pStart);
    tlEnd = Math.max(tlEnd, pEnd + MS_DAY);
    const months = [];
    let mCur = Date.UTC(new Date(tlStart).getUTCFullYear(), new Date(tlStart).getUTCMonth(), 1);
    while (mCur <= tlEnd) {
      const d = new Date(mCur);
      const next = Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 1);
      const a = Math.max(mCur, tlStart);
      const b = Math.min(next - MS_DAY, tlEnd);
      if (b >= a) months.push({ label: 'T' + String(d.getUTCMonth() + 1).padStart(2, '0') + '/' + d.getUTCFullYear(), days: Math.round((b - a) / MS_DAY) + 1, startDay: Math.round((a - tlStart) / MS_DAY) });
      mCur = next;
    }
    const timeline = {
      startMs: tlStart, endMs: tlEnd, start: ddmm(tlStart), end: ddmmyyyy(tlEnd),
      days: Math.round((tlEnd - tlStart) / MS_DAY) + 1,
      cutDay: Math.round((pEnd - tlStart) / MS_DAY),
      months,
    };

    // ── Kết quả trong kỳ: hạng mục có đầu việc lá chạy trong kỳ ──
    const results = [];
    items.filter(function (it) {
      return (it.type === 'task' && String(it.parent || '') && byWbs.get(String(it.parent)) && byWbs.get(String(it.parent)).type === 'phase');
    }).forEach(function (sec) {
      const r = resultFor(sec, false);
      if (r) results.push(r);
    });
    function resultFor(sec, force) {
      const lv = isLeaf(sec) ? [sec] : leavesUnder(sec.wbs);
      const active = lv.filter(function (x) {
        const s = dateMs(x.effStart);
        const e = dateMs(x.effEnd);
        return s <= pEnd && e >= pStart;
      });
      if (!active.length && !force) return null;
      const doneIn = active.filter(function (x) { return (x.effPct || 0) >= 100; });
      const allDone = lv.length ? lv.every(function (x) { return (x.effPct || 0) >= 100; }) : (sec.effPct || 0) >= 100;
      return {
        wbs: sec.wbs, name: sec.name, lead: shortTb(sec.pic), pct: Math.round(sec.effPct || 0),
        tag: allDone ? 'Hoàn thành' : 'Đang chạy',
        done: doneIn.length, active: active.length,
        doneNames: doneIn.map(function (x) { return x.name; }).slice(0, 3),
        activeNames: active.filter(function (x) { return (x.effPct || 0) < 100; }).map(function (x) { return x.name; }).slice(0, 3),
        eid: 'res:' + sec.wbs, phKey: 'res-' + sec.wbs,
      };
    }
    results.sort(function (a, b) { return (a.tag === b.tag ? 0 : (a.tag === 'Hoàn thành' ? -1 : 1)) || (b.done - a.done) || (b.pct - a.pct); });

    // ── Trọng tâm kỳ tới: đầu việc lá đến hạn trong N ngày sau kỳ + lịch họp + mốc ──
    const nextList = [];
    leaves.forEach(function (x) {
      const e = dateMs(x.effEnd);
      if ((x.effPct || 0) < 100 && e > pEnd && e <= nextEnd) {
        const parent = byWbs.get(String(x.parent || ''));
        nextList.push({ ms: e, date: ddmm(e), title: parent && parent.type !== 'phase' ? parent.name : x.name, text: x.name, lead: shortTb(x.pic), kind: 'task', wbs: x.wbs });
      }
    });
    meetings.forEach(function (m) {
      const ms = isoToUtc(m.ngay || m.date || '');
      if (!isNaN(ms) && ms > pEnd && ms <= nextEnd) nextList.push({ ms, date: ddmm(ms), title: 'Họp', text: m.sessionTitle || '', lead: shortTb(m.pic), kind: 'meeting' });
    });
    // gom theo ngày + tiêu đề để gọn
    const nextGroups = [];
    nextList.sort(function (a, b) { return a.ms - b.ms; }).forEach(function (x) {
      const g = nextGroups.find(function (y) { return y.date === x.date && y.title === x.title; });
      if (g) { if (g.texts.indexOf(x.text) < 0) g.texts.push(x.text); if (x.wbs) g.wbs.push(x.wbs); }
      else nextGroups.push({ ms: x.ms, date: x.date, title: x.title, texts: [x.text], lead: x.lead, kind: x.kind, wbs: x.wbs ? [x.wbs] : [] });
    });
    const gates = msMerged.filter(function (m) { return m.ms > pEnd; }).slice(0, 2).map(function (m) {
      return { ms: m.ms, date: m.date, title: 'Mốc ' + m.label.split(' · ').slice(1).join(' · '), texts: [], gate: true };
    });

    // ── Bộ quy tắc "Nội dung cần lưu ý" ──
    const rules = (opts.rules || DEFAULT_RULES).filter(function (r) { return r.enabled !== false; });
    const level2 = items.filter(function (it) {
      const par = byWbs.get(String(it.parent || ''));
      return it.type === 'task' && par && par.type === 'phase';
    });
    function gapOf(it) {
      const sMs = dateMs(it.effStart);
      const eMs = dateMs(it.effEnd);
      const r = ragFor(it.effPct, sMs, eMs, pEnd);
      return { pct: Math.round(it.effPct || 0), expected: r.expected, gap: Math.round(it.effPct || 0) - r.expected, endMs: eMs };
    }
    function lst(arr, n, f) {
      const out = arr.slice(0, n).map(f);
      if (arr.length > n) out.push('… và ' + (arr.length - n) + ' mục khác');
      return out;
    }
    function fill(text, params) {
      return String(text || '').replace(/\{(\w+)\}/g, function (_, k) { return params && params[k] != null ? params[k] : ''; });
    }
    const findings = [];
    rules.forEach(function (rule) {
      const P = Object.assign({}, rule.params || {});
      let f = null;
      if (rule.id === 'MOC_NGUY_CO') {
        items.filter(function (x) { return x.type === 'phase'; }).forEach(function (ph) {
          const g = gapOf(ph);
          const days = Math.round((g.endMs - pEnd) / MS_DAY);
          if (days < 0 || days > P.windowDays || g.gap > -P.lagPoints) return;
          const kids = (childrenOf.get(String(ph.wbs)) || []).map(function (k) { return { k, g: gapOf(k) }; })
            .filter(function (x) { return x.g.pct < 100; }).sort(function (a, b) { return a.g.gap - b.g.gap; });
          findings.push({
            rule: rule.id, key: rule.id + ':' + ph.wbs,
            count: 1, wbs: [ph.wbs].concat(kids.slice(0, 3).map(function (x) { return x.k.wbs; })),
            title: 'Nguy cơ trễ mốc ' + String(ph.period || ph.name) + ' (' + ddmm(g.endMs) + ')',
            facts: ['Tiến độ ' + g.pct + '%, kỳ vọng theo thời gian ' + g.expected + '%, còn ' + days + ' ngày.']
              .concat(lst(kids, 3, function (x) { return 'Thấp nhất: ' + x.k.name + ' · ' + x.g.pct + '% (kỳ vọng ' + x.g.expected + '%) · ' + shortTb(x.k.pic); })),
            score: 60 + Math.min(30, -g.gap) + Math.max(0, 20 - Math.round(days / 3)),
          });
        });
        return;
      }
      if (rule.id === 'BAO_CAO' && flaggedUnits.length) {
        const critical = leaves.some(function (x) { return flaggedLeaf(x) && x.priority === 'Đường găng'; });
        f = {
          count: flaggedTotal, wbs: leaves.filter(flaggedLeaf).map(function (x) { return x.wbs; }),
          title: 'Chưa nhận được thông tin báo cáo tuần từ ' + flaggedUnits.length + ' Tiểu ban (' + flaggedTotal + ' đầu việc)',
          facts: lst(flaggedUnits, 4, function (t) { return t.short + ': ' + t.flagged + ' đầu việc (' + t.flaggedNames.slice(0, 2).join('; ') + (t.flaggedNames.length > 2 ? '…' : '') + ')'; }),
          score: 45 + 4 * flaggedTotal + 6 * flaggedUnits.length + (critical ? 15 : 0),
        };
      }
      if (rule.id === 'QUA_HAN') {
        const od = leaves.filter(function (x) { return (x.effPct || 0) < 100 && dateMs(x.effEnd) <= pEnd && x.effTrangThai !== 'Tạm dừng'; })
          .map(function (x) { return { wbs: x.wbs, name: x.name, lead: shortTb(x.pic), end: ddmm(dateMs(x.effEnd)), pct: Math.round(x.effPct || 0), critical: x.priority === 'Đường găng' }; })
          .sort(function (a, b) { return (b.critical - a.critical) || a.wbs.localeCompare(b.wbs, 'vi', { numeric: true }); });
        if (od.length) {
          const crit = od.filter(function (x) { return x.critical; }).length;
          f = {
            count: od.length, wbs: od.map(function (x) { return x.wbs; }),
            title: od.length + ' đầu việc đã quá hạn nhưng chưa hoàn thành' + (crit ? ' (' + crit + ' thuộc đường găng)' : ''),
            facts: lst(od, 3, function (x) { return x.wbs + ' ' + x.name + ' · hạn ' + x.end + ' · ' + x.pct + '%' + (x.lead ? ' · ' + x.lead : ''); }),
            score: 35 + 5 * od.length + 15 * crit,
          };
        }
      }
      if (rule.id === 'CHAM_KH') {
        const slow = level2.map(function (x) { return { x, g: gapOf(x) }; })
          .filter(function (o) { return o.g.pct < 100 && o.g.gap <= -P.lagPoints; }).sort(function (a, b) { return a.g.gap - b.g.gap; });
        if (slow.length) {
          f = {
            count: slow.length, wbs: slow.map(function (o) { return o.x.wbs; }),
            title: slow.length + ' hạng mục chậm so với kế hoạch (thấp hơn kỳ vọng ≥ ' + P.lagPoints + ' điểm)',
            facts: lst(slow, 3, function (o) { return o.x.name + ': ' + o.g.pct + '% / kỳ vọng ' + o.g.expected + '% · ' + shortTb(o.x.pic); }),
            score: 30 + 6 * slow.length + Math.min(20, -slow[0].g.gap - P.lagPoints),
          };
        }
      }
      if (rule.id === 'ZERO_GAN_HAN') {
        const z = level2.map(function (x) { return { x, g: gapOf(x) }; })
          .filter(function (o) { const d = (o.g.endMs - pEnd) / MS_DAY; return o.g.pct === 0 && d >= 0 && d <= P.windowDays; })
          .sort(function (a, b) { return a.g.endMs - b.g.endMs; });
        if (z.length) {
          f = {
            count: z.length, wbs: z.map(function (o) { return o.x.wbs; }),
            title: z.length + ' hạng mục vẫn 0% khi còn ≤ ' + P.windowDays + ' ngày đến hạn',
            facts: lst(z, 3, function (o) { return o.x.name + ' · hạn ' + ddmm(o.g.endMs) + ' · ' + shortTb(o.x.pic); }),
            score: 35 + 8 * z.length,
          };
        }
      }
      if (rule.id === 'CHUA_KHOI_DONG') {
        const ns = leaves.filter(function (x) {
          return (x.effPct || 0) === 0 && x.effTrangThai !== 'Tạm dừng' && dateMs(x.effStart) <= pEnd - P.graceDays * MS_DAY && dateMs(x.effEnd) > pEnd;
        });
        if (ns.length) {
          f = {
            count: ns.length, wbs: ns.map(function (x) { return x.wbs; }),
            title: ns.length + ' đầu việc đã đến ngày bắt đầu nhưng chưa khởi động',
            facts: lst(ns, 3, function (x) { return x.wbs + ' ' + x.name + ' · bắt đầu ' + ddmm(dateMs(x.effStart)) + ' · ' + shortTb(x.pic); }),
            score: 20 + 3 * ns.length,
          };
        }
      }
      if (rule.id === 'PHU_THUOC') {
        const bl = [];
        leaves.forEach(function (x) {
          if ((x.effPct || 0) >= 100) return;
          (x.validDeps || x.deps || []).forEach(function (d) {
            const dep = byWbs.get(String(d));
            if (dep && (dep.effPct || 0) < 100 && dateMs(dep.effEnd) <= pEnd) bl.push({ x, dep });
          });
        });
        if (bl.length) {
          f = {
            count: bl.length, wbs: bl.map(function (o) { return o.x.wbs; }),
            title: bl.length + ' đầu việc bị chặn bởi việc phụ thuộc chưa xong',
            facts: lst(bl, 3, function (o) { return o.x.wbs + ' ' + o.x.name + ' ← chờ ' + o.dep.wbs + ' ' + o.dep.name; }),
            score: 25 + 4 * bl.length,
          };
        }
      }
      if (rule.id === 'TAM_DUNG') {
        const pz = leaves.filter(function (x) { return x.effTrangThai === 'Tạm dừng'; });
        if (pz.length) {
          f = {
            count: pz.length, wbs: pz.map(function (x) { return x.wbs; }),
            title: pz.length + ' đầu việc đang tạm dừng',
            facts: lst(pz, 3, function (x) { return x.wbs + ' ' + x.name + ' · ' + shortTb(x.pic); }),
            score: 15 + 3 * pz.length,
          };
        }
      }
      if (f) findings.push(Object.assign({ rule: rule.id, key: rule.id }, f));
    });
    findings.forEach(function (f) {
      const rule = rules.find(function (r) { return r.id === f.rule; }) || {};
      f.ruleName = rule.name || f.rule;
      f.ruleText = fill(rule.describe, rule.params);
      f.measures = (rule.measures || []).slice();
      f.score = Math.round(f.score);
      f.level = f.score >= 70 ? 'r' : 'a';
    });
    findings.sort(function (a, b) { return b.score - a.score; });
    // Thẻ KPI "Lưu ý trọng tâm": tóm tắt các phát hiện của bộ quy tắc (không viết tay)
    kpis.forEach(function (k, i) {
      if (k.kind !== 'flags') return;
      const list = k.list;
      const vis = findings.filter(function (f) { return !isHidden(list + ':' + f.key); });
      const top = vis.slice(0, 4);
      kpis[i] = {
        kind: 'flags', title: k.title, list,
        value: vis.length ? (vis.length + ' nội dung') : 'Không có',
        rows: top.map(function (f) {
          const label = f.rule === 'MOC_NGUY_CO' ? f.title.replace(/^Nguy cơ trễ mốc\s*/, 'Mốc nguy cơ trễ: ') : f.ruleName;
          return { label: label, value: f.rule === 'MOC_NGUY_CO' ? '!' : String(f.count), flag: f.level === 'r', eid: list + ':' + f.key };
        }).concat(vis.length > top.length ? [{ label: '… và ' + (vis.length - top.length) + ' nội dung khác', value: '' }] : [])
          .concat(addedKpiRows(list)),
      };
    });
    const ruleSummary = rules.map(function (r) {
      const hits = findings.filter(function (f) { return f.rule === r.id; });
      return { id: r.id, name: r.name, text: fill(r.describe, r.params), hits: hits.length };
    });

    const all = leaves.length;
    const resultsShown = results.filter(function (r) { return !isHidden(r.eid); }).slice(0, layout.maxResults || 7);
    addsOf('res').forEach(function (a) {
      const eid = 'res:+' + a.id;
      if (!a.wbs) { resultsShown.push({ free: true, id: a.id, eid, phKey: 'res-free-' + a.id }); return; }
      const sec = byWbs.get(String(a.wbs));
      const r = sec ? resultFor(sec, true) : null;
      if (r) resultsShown.push(Object.assign(r, { eid, phKey: 'res-add-' + a.id, added: true }));
    });
    if (!isHidden('res:extra')) resultsShown.push({ free: true, id: 'extra', eid: 'res:extra', phKey: 'res-extra', extra: true });

    gates.forEach(function (g) { g.eid = 'next:' + g.date + '|' + g.title; });
    nextGroups.forEach(function (g) { g.eid = 'next:' + g.date + '|' + g.title; });
    const nextShown = gates.filter(function (g) { return !isHidden(g.eid); });
    nextGroups.filter(function (g) { return !isHidden(g.eid); }).slice(0, Math.max(0, (layout.maxNext || 7) - nextShown.length)).forEach(function (g) { nextShown.push(g); });
    addsOf('next').forEach(function (a) {
      const eid = 'next:+' + a.id;
      if (!a.wbs) return;
      const it = byWbs.get(String(a.wbs));
      if (!it) return;
      const e = dateMs(it.effEnd);
      nextShown.push({ ms: e, date: ddmm(e), title: it.name, texts: [], lead: shortTb(it.pic), kind: 'task', wbs: [it.wbs], eid, added: true });
    });
    nextShown.sort(function (a, b) { return a.ms - b.ms; });
    addsOf('next').forEach(function (a) { if (!a.wbs) nextShown.push({ free: true, id: a.id, eid: 'next:+' + a.id, phKey: 'next-free-' + a.id }); });
    if (!isHidden('next:extra')) nextShown.push({ free: true, id: 'extra', eid: 'next:extra', phKey: 'next-extra', extra: true });

    // Thẻ Tiểu ban hiển thị (ẩn được; thêm thẻ tự nhập)
    tieuBan.forEach(function (t) { t.eid = 'tb:' + (t.ma || t.short); t.phKey = 'tb-' + (t.ma || t.short); });
    const tbCards = tieuBan.filter(function (t) { return !isHidden(t.eid); })
      .concat(addsOf('tb').map(function (a) { return { free: true, id: a.id, eid: 'tb:+' + a.id, phKey: 'tb-free-' + a.id }; }));

    // Thẻ "Nội dung cần lưu ý": phát hiện được chọn (mặc định 3 điểm cao nhất) + thẻ tự nhập
    const selKeys = Array.isArray(opts.riskSelection) ? opts.riskSelection : null;
    const selFindings = selKeys
      ? selKeys.map(function (k) { return findings.find(function (f) { return f.key === k; }); }).filter(Boolean).slice(0, 3)
      : findings.slice(0, 3);
    let manualIds = addsOf('risk').map(function (a) { return String(a.id); });
    if (!Array.isArray((edits.add || {}).risk)) {
      manualIds = [];
      for (let k = 1; selFindings.length + manualIds.length < 3; k++) manualIds.push(String(k));
    }
    const riskCards = selFindings.map(function (f) { return { finding: f, eid: 'risk:f:' + f.key }; })
      .concat(manualIds.slice(0, Math.max(0, 3 - selFindings.length)).map(function (id) { return { manual: true, id, eid: 'risk:m:' + id }; }));
    // Từng gạch đầu dòng trong thẻ: ẩn được, thêm dòng tự nhập (danh sách 'rf~<khóa>' = diễn giải, 'rm~<khóa>' = biện pháp)
    function bullets(list, texts) {
      return texts.map(function (t, i) { return { text: t, eid: list + ':' + i }; }).filter(function (x) { return !isHidden(x.eid); })
        .concat(addsOf(list).map(function (a) { return { free: true, eid: list + ':+' + a.id, phKey: list.replace('~', '-') + '-' + a.id }; }));
    }
    riskCards.forEach(function (c) {
      const key = c.finding ? c.finding.key : 'm' + c.id;
      c.factsList = 'rf~' + key;
      c.measuresList = 'rm~' + key;
      c.facts = bullets(c.factsList, c.finding ? c.finding.facts : []);
      c.measures = bullets(c.measuresList, c.finding ? c.finding.measures : []);
    });
    tbCards.forEach(function (t) {
      const key = t.free ? 'f' + t.id : (t.ma || t.short);
      t.partsList = 'tbp~' + key;
      const texts = t.free ? [] : [t.taskCount + ' đầu việc', t.pct + '% tiến độ', t.done + ' xong']
        .concat(t.flagged ? [t.flagged + ' gắn cờ → TB Thanh tra, tuân thủ'] : []);
      t.parts = bullets(t.partsList, texts);
      t.parts.forEach(function (x) { if (/gắn cờ/.test(x.text || '')) x.flag = true; });
    });

    // Các WBS báo cáo thực sự dùng (theo thứ tự xuất hiện) — dùng cho mẫu Excel cập nhật số liệu
    const usedMap = new Map();
    function use(w, section) {
      const it = byWbs.get(String(w));
      if (!it) return;
      if (!usedMap.has(it.wbs)) usedMap.set(it.wbs, { wbs: it.wbs, leaf: isLeaf(it), leafCount: isLeaf(it) ? 1 : leavesUnder(it.wbs).length, sections: [] });
      const u = usedMap.get(it.wbs);
      if (u.sections.indexOf(section) < 0) u.sections.push(section);
    }
    bcd.rows.forEach(function (r) { (r.wbs || []).forEach(function (w) { use(w, 'Hạng mục BCĐ'); }); });
    kpis.forEach(function (k) { (k.rows || []).forEach(function (r) { (r.wbs || []).forEach(function (w) { use(w, 'Thẻ chỉ số'); }); }); });
    gRows.forEach(function (r) { (r.wbs || []).forEach(function (w) { use(w, 'Lộ trình'); }); });
    resultsShown.forEach(function (r) { if (r.wbs) use(r.wbs, 'Kết quả trong kỳ'); });
    nextShown.forEach(function (x) { (x.wbs || []).forEach(function (w) { use(w, 'Trọng tâm kỳ tới'); }); });
    findings.forEach(function (f) { (f.wbs || []).forEach(function (w) { use(w, 'Lưu ý: ' + f.ruleName); }); });

    return {
      period: { start: per.start, end: per.end, today, startLabel: ddmm(pStart), endLabel: ddmmyyyy(pEnd), week: isoWeek(pEnd), nextEndLabel: ddmmyyyy(nextEnd) },
      reportDate: today,
      totals: {
        phases: items.filter(function (x) { return x.type === 'phase'; }).length,
        tasks: items.filter(function (x) { return x.type === 'task'; }).length,
        leaves: all,
        done: leaves.filter(function (x) { return (x.effPct || 0) >= 100; }).length,
        flagged: flaggedTotal,
      },
      kpis, bcd, gantt: { rows: gRows, milestones: msMerged, timeline },
      results: resultsShown,
      next: nextShown,
      tieuBan, tbCards, flaggedUnits, findings, rules: ruleSummary,
      riskCards, riskSelected: selFindings.map(function (f) { return f.key; }), riskManualIds: manualIds,
      usedItems: Array.from(usedMap.values()),
    };
  }

  return {
    BAO_CAO_CHUA, BAO_CAO_DA, DEFAULT_LAYOUT, DEFAULT_RULES,
    isoToUtc, utcToIso, ddmm, ddmmyyyy, isoWeek, defaultPeriod, shortTb, ragFor, computeReport,
  };
});
