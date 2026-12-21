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
    const kpis = layout.kpis.map(function (k) {
      if (k.kind === 'flags') {
        return {
          kind: 'flags', title: k.title,
          value: flaggedUnits.length ? (flaggedUnits.length + ' Tiểu ban') : 'Đủ thông tin',
          rows: flaggedUnits.map(function (t) { return { label: t.short + ' · đầu việc gắn cờ', value: String(t.flagged), flag: true }; })
            .concat([{ label: 'Tổng đầu việc "' + BAO_CAO_CHUA + '"', value: String(flaggedTotal), strong: true, flag: flaggedTotal > 0 }]),
        };
      }
      const ph = byWbs.get(String(k.phase));
      const rows = [];
      if (k.total && ph) rows.push({ label: k.total, value: Math.round(ph.effPct || 0) + '%', strong: true });
      k.items.forEach(function (x) {
        const g = group(x.wbs, x.label);
        if (g) rows.push({ label: x.label, value: g.pct + '%', strong: !!x.strong, flag: g.flaggedCount > 0 });
      });
      const endMs = ph ? dateMs(ph.effEnd) : NaN;
      return {
        kind: 'phase', title: k.title, color: k.color,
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
        const g = group(r.wbs, r.title, { n: i + 1 });
        if (!g) return null;
        if (r.lead) g.lead = r.lead;
        g.chips = !!r.chips;
        return g;
      }).filter(Boolean),
    };

    // ── Gantt điều hành ──
    const gRows = layout.ganttRows.map(function (r) {
      const g = group(r.wbs, r.label, { color: r.color });
      if (g && r.lead) g.lead = r.lead;
      return g;
    }).filter(Boolean);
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
      const lv = isLeaf(sec) ? [sec] : leavesUnder(sec.wbs);
      const active = lv.filter(function (x) {
        const s = dateMs(x.effStart);
        const e = dateMs(x.effEnd);
        return s <= pEnd && e >= pStart;
      });
      if (!active.length) return;
      const doneIn = active.filter(function (x) { return (x.effPct || 0) >= 100; });
      const allDone = lv.every(function (x) { return (x.effPct || 0) >= 100; });
      results.push({
        wbs: sec.wbs, name: sec.name, lead: shortTb(sec.pic), pct: Math.round(sec.effPct || 0),
        tag: allDone ? 'Hoàn thành' : 'Đang chạy',
        done: doneIn.length, active: active.length,
        doneNames: doneIn.map(function (x) { return x.name; }).slice(0, 3),
        activeNames: active.filter(function (x) { return (x.effPct || 0) < 100; }).map(function (x) { return x.name; }).slice(0, 3),
      });
    });
    results.sort(function (a, b) { return (a.tag === b.tag ? 0 : (a.tag === 'Hoàn thành' ? -1 : 1)) || (b.done - a.done) || (b.pct - a.pct); });

    // ── Trọng tâm kỳ tới: đầu việc lá đến hạn trong N ngày sau kỳ + lịch họp + mốc ──
    const nextList = [];
    leaves.forEach(function (x) {
      const e = dateMs(x.effEnd);
      if ((x.effPct || 0) < 100 && e > pEnd && e <= nextEnd) {
        const parent = byWbs.get(String(x.parent || ''));
        nextList.push({ ms: e, date: ddmm(e), title: parent && parent.type !== 'phase' ? parent.name : x.name, text: x.name, lead: shortTb(x.pic), kind: 'task' });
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
      if (g) { if (g.texts.indexOf(x.text) < 0) g.texts.push(x.text); }
      else nextGroups.push({ ms: x.ms, date: x.date, title: x.title, texts: [x.text], lead: x.lead, kind: x.kind });
    });
    const gates = msMerged.filter(function (m) { return m.ms > pEnd; }).slice(0, 2).map(function (m) {
      return { ms: m.ms, date: m.date, title: 'Mốc ' + m.label.split(' · ').slice(1).join(' · '), texts: [], gate: true };
    });

    // ── Cảnh báo tất định ──
    const overdue = leaves.filter(function (x) { return (x.effPct || 0) < 100 && dateMs(x.effEnd) <= pEnd; })
      .map(function (x) { return { wbs: x.wbs, name: x.name, lead: shortTb(x.pic), end: ddmm(dateMs(x.effEnd)), pct: Math.round(x.effPct || 0), critical: x.priority === 'Đường găng' }; })
      .sort(function (a, b) { return (b.critical - a.critical) || a.wbs.localeCompare(b.wbs, 'vi', { numeric: true }); });

    const all = leaves.length;
    return {
      period: { start: per.start, end: per.end, startLabel: ddmm(pStart), endLabel: ddmmyyyy(pEnd), week: isoWeek(pEnd), nextEndLabel: ddmmyyyy(nextEnd) },
      reportDate: today,
      totals: {
        phases: items.filter(function (x) { return x.type === 'phase'; }).length,
        tasks: items.filter(function (x) { return x.type === 'task'; }).length,
        leaves: all,
        done: leaves.filter(function (x) { return (x.effPct || 0) >= 100; }).length,
        flagged: flaggedTotal,
      },
      kpis, bcd, gantt: { rows: gRows, milestones: msMerged, timeline },
      results: results.slice(0, layout.maxResults || 7),
      next: gates.concat(nextGroups.slice(0, Math.max(0, (layout.maxNext || 7) - gates.length))).sort(function (a, b) { return a.ms - b.ms; }),
      tieuBan, flaggedUnits, overdue,
    };
  }

  return {
    BAO_CAO_CHUA, BAO_CAO_DA, DEFAULT_LAYOUT,
    isoToUtc, utcToIso, ddmm, ddmmyyyy, isoWeek, defaultPeriod, shortTb, ragFor, computeReport,
  };
});
