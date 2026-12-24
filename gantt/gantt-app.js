/**
 * SCP War Room — Gantt UI Controller.
 * Binds DOM rendering, filters, split-pane sync, SVG dependency arrows,
 * Inspector/Quick-Edit drawer, and offline 5-sheet .xlsx / CSV import & export.
 */
(function () {
  'use strict';

  const DEFAULT_XLSX_FILENAME = 'SCP_Gantt_MVPs_Resilient_Database-v4.xlsx';
  const DEFAULT_CSV_FILENAME = 'SCP_Gantt_MVPs_Resilient_Database-v4.csv';
  const TOAST_DURATION_MS = 3400;
  const AUTO_REFRESH_MS = 10 * 60 * 1000;
  const DAY_WIDTH_DETAIL_PX = 46;
  const MIN_TEXT_SCALE = 90;
  const MAX_TEXT_SCALE = 125;

  function bootGanttApp() {
    const Core = window.GanttCore;
    const Xlsx = window.GanttXlsx;
    const Offline = window.GanttOffline;
    if (!Core || !Xlsx) {
      const el = document.getElementById('warnSummaryText');
      if (el) el.textContent = '⚠ Không tải được mô-đun GanttCore / GanttXlsx.';
      const banner = document.getElementById('warnBanner');
      if (banner) banner.classList.add('show');
      return;
    }

    const esc = Core.esc;
    const params = new URLSearchParams(window.location.search || '');
    const isStandalone = Boolean(document.body && document.body.dataset.standalone === '1');
    const sheetId = isStandalone ? '' : (params.get('sheet') || '').trim();
    const isLocalCsv = !isStandalone && !sheetId && params.get('src') === 'local';

    const reportLink = document.getElementById('reportLink');
    if (reportLink && sheetId) reportLink.setAttribute('href', '../report/?sheet=' + encodeURIComponent(sheetId));
    if (reportLink && isStandalone) reportLink.style.display = 'none';
    const homeLink = document.getElementById('homeLink');
    if (homeLink) {
      if (sheetId) {
        homeLink.setAttribute('href', '../dashboard/?sheet=' + encodeURIComponent(sheetId));
      } else if (isLocalCsv) {
        homeLink.setAttribute('href', '../dashboard/?src=local');
      }
    }

    const data = (sheetId && typeof Core.createEmptyData === 'function')
      ? Core.createEmptyData()
      : Core.createDefaultData();

    const SYNC_KEY_SESSION = (window.GanttSync && window.GanttSync.SYNC_KEY_SESSION) || 'scp_gantt_sync_key_session';
    const SYNC_URL_SESSION = 'scp_gantt_webapp_url_session';

    function readSessionValue(key) {
      if (typeof sessionStorage === 'undefined') return '';
      try { return sessionStorage.getItem(key) || ''; } catch (err) {
        console.warn('sessionStorage read unavailable:', err);
        return '';
      }
    }

    function writeSessionValue(key, val) {
      if (typeof sessionStorage === 'undefined') return;
      try {
        if (val) sessionStorage.setItem(key, val);
        else sessionStorage.removeItem(key);
      } catch (err) {
        console.warn('sessionStorage write unavailable:', err);
      }
    }

    function captureAdminHashKey() {
      if (isStandalone || !sheetId || !window.GanttSync || typeof window.GanttSync.captureSyncKeyFromLocation !== 'function') {
        return false;
      }
      const res = window.GanttSync.captureSyncKeyFromLocation(
        window.location,
        window.history,
        typeof sessionStorage !== 'undefined' ? sessionStorage : null
      );
      return Boolean(res && res.captured);
    }

    const capturedBookmarkKey = captureAdminHashKey();

    // Chế độ xem gom nhóm (wbs / cauphan / buoc) – nhớ lựa chọn trong localStorage, mặc định 3 cấu phần
    function readViewGroupPref() {
      try {
        const v = typeof localStorage !== 'undefined' ? localStorage.getItem('gantt.viewGroup') : '';
        if (Core.VIEW_GROUP_MODES.indexOf(v) >= 0) return v;
      } catch (err) { /* bỏ qua */ }
      return 'cauphan';
    }

    // Ô chọn "Bước" (ghi vào cột Mode dạng "B1 · Đầu bài"); giữ nguyên Mode tự do nếu không phải bước
    function buocSelectHtml(id, mode) {
      const cur = Core.taskBuoc({ mode: mode });
      const opts = ['<option value="0"' + (cur === 0 ? ' selected' : '') + '>Điều phối / khác</option>'];
      for (let b = 1; b <= 5; b++) {
        opts.push(`<option value="${b}" ${cur === b ? 'selected' : ''}>${esc(Core.BUOC_LABELS[b])}</option>`);
      }
      return `<div><div class="dp-label">Bước (5 bước)</div><select id="${id}" class="edit-field">${opts.join('')}</select></div>`;
    }
    // Lịch họp tuần: mặc định ẩn để dành chỗ cho Gantt; nhớ lựa chọn trong localStorage
    function readWeeklyBarPref() {
      try {
        return typeof localStorage !== 'undefined' && localStorage.getItem('gantt.showWeekly') === '1';
      } catch (err) { return false; }
    }
    function modeFromBuoc(sel, prevMode) {
      const b = Number(sel && sel.value) || 0;
      if (b) return Core.BUOC_LABELS[b];
      return Core.taskBuoc({ mode: prevMode }) ? 'Điều phối' : (prevMode || 'Điều phối');
    }

    const DEFAULT_TB_CODES = [
      'TB-BTK', 'TB-CHDT', 'TB-CBDT', 'TB-PDDT', 'TB-KHTDDA', 'TB-DTMS',
      'TB-KSTCTT', 'TB-QLTC', 'TB-TTQT', 'TB-QTNT', 'TB-BGVH', 'TB-TT', 'TB-TK', 'TB-QT', 'TB-CNXDTK', 'TB-CNSH'
    ];

    const state = {
      search: '',
      period: 'all',
      picFilter: 'all',
      priority: 'all',
      cauPhanFilter: 'all',
      statusFilter: 'all',
      activeBlock: '',
      tableMode: 'compact',
      viewGroup: readViewGroupPref(),
      zoom: 'fit',
      timeScale: 'calendar',
      depMode: 'crit',
      textScale: 100,
      showWeeklyBar: readWeeklyBarPref(),
      openMeetingIds: new Set(),
      warnListOpen: false,
      collapsed: new Set(),
      selectedWbs: null,
      drawerMode: 'view',
      selectedMeetingId: null,
      warnings: [],
      rowWarningsMap: new Map(),
      sourceMode: sheetId ? 'loading' : 'offline',
      sourceLabel: sheetId ? 'Đang tải Google Sheet…' : 'Mẫu chuẩn v4',
      loadError: '',
      webAppUrl: '',
      demo: false, // Google Sheet đang bật CHE_DO_DEMO: đồng bộ không cần mã
      pendingSyncLabel: '',
      hasAdminKey: Boolean(capturedBookmarkKey || readSessionValue(SYNC_KEY_SESSION)),
      hasProgressEdits: false,
      tieuBanList: [],
    };

    function renderCauPhanPill(cp, isTask) {
      const val = String(cp || '').trim();
      if (!val || (isTask && val === 'Chung')) {
        return `<span class="cp-pill cp-miss" title="Cần gán Quy trình / Dữ liệu / Số hóa">⚠ ${esc(val || 'Chưa gán')}</span>`;
      }
      const cls = val === 'Quy trình' ? 'cp-qt'
        : (val === 'Dữ liệu' ? 'cp-dl'
          : (val === 'Số hóa' ? 'cp-sh' : 'cp-chung'));
      return `<span class="cp-pill ${cls}" title="${esc(val)}">${esc(val)}</span>`;
    }

    function getKnownMaTBCodes() {
      const seen = new Set(DEFAULT_TB_CODES);
      (state.tieuBanList || []).forEach(function (t) { if (t && t.ma) seen.add(t.ma); });
      (data.items || []).forEach(function (it) { if (it && it.maTB) seen.add(String(it.maTB).trim()); });
      return Array.from(seen).filter(Boolean);
    }

    function parseCsvRowsSimple(csv) {
      const rows = [];
      let cur = '';
      let row = [];
      let q = false;
      for (let i = 0; i < csv.length; i++) {
        const ch = csv[i];
        if (q) {
          if (ch === '"' && csv[i + 1] === '"') { cur += '"'; i++; }
          else if (ch === '"') q = false;
          else cur += ch;
        } else if (ch === '"') q = true;
        else if (ch === ',') { row.push(cur); cur = ''; }
        else if (ch === '\n' || ch === '\r') {
          if (ch === '\r' && csv[i + 1] === '\n') i++;
          row.push(cur);
          if (row.some(function (x) { return x !== ''; })) rows.push(row);
          row = [];
          cur = '';
        } else cur += ch;
      }
      if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
      return rows;
    }

    function wireStatusPctSync(selEl, pctEl) {
      if (!selEl || !pctEl) return;
      selEl.addEventListener('change', function () {
        const st = selEl.value;
        const cur = Number(pctEl.value) || 0;
        if (st === 'Hoàn thành') pctEl.value = '100';
        else if (st === 'Chưa bắt đầu') pctEl.value = '0';
        else if (st === 'Đang làm' && (cur <= 0 || cur >= 100)) pctEl.value = '25';
        else if (st !== 'Hoàn thành' && cur >= 100) pctEl.value = '99'; // Hoàn thành ⇔ 100%
      });
      pctEl.addEventListener('change', function () {
        const p = Math.max(0, Math.min(100, Math.round(Number(pctEl.value) || 0)));
        pctEl.value = String(p);
        if (p >= 100) selEl.value = 'Hoàn thành';
        else if (p === 0 && selEl.value !== 'Tạm dừng') selEl.value = 'Chưa bắt đầu';
        else if (p > 0 && p < 100 && (selEl.value === 'Chưa bắt đầu' || selEl.value === 'Hoàn thành')) selEl.value = 'Đang làm';
      });
    }

    const tooltip = document.getElementById('tooltip');
    const drawerBackdrop = document.getElementById('drawerBackdrop');
    const drawerPanel = document.getElementById('drawerPanel');
    const leftPane = document.getElementById('leftPane');
    const splitContainer = document.getElementById('splitContainer');
    const leftBody = document.getElementById('leftBody');
    const rightBody = document.getElementById('rightBody');
    const resizer = document.getElementById('resizer');
    const startDateInput = document.getElementById('startDateInput');
    const excelInput = document.getElementById('excelFileInput');
    const dropOverlay = document.getElementById('dropOverlay');
    const sourceModePill = document.getElementById('sourceModePill');
    const sourceModeText = document.getElementById('sourceModeText');
    const btnBackToSheet = document.getElementById('btnBackToSheet');
    const btnSyncToSheet = document.getElementById('btnSyncToSheet');
    const syncSheetModal = document.getElementById('syncSheetModal');
    const syncSummaryBox = document.getElementById('syncSummaryBox');
    const syncWebAppWrap = document.getElementById('syncWebAppWrap');
    const syncWebAppInput = document.getElementById('syncWebAppInput');
    const syncKeyInput = document.getElementById('syncKeyInput');
    const btnCopyAdminBookmark = document.getElementById('btnCopyAdminBookmark');
    const syncOverwriteStatus = document.getElementById('syncOverwriteStatus');
    const syncErrorBox = document.getElementById('syncErrorBox');
    const btnConfirmSyncSheet = document.getElementById('btnConfirmSyncSheet');
    const btnCancelSyncSheet = document.getElementById('btnCancelSyncSheet');
    const btnCloseSyncModal = document.getElementById('btnCloseSyncModal');

    let toastTimer = null;
    let refreshTimer = null;

    function showToast(msg, isWarn) {
      const t = document.getElementById('toast');
      t.textContent = msg;
      t.classList.toggle('is-warn', Boolean(isWarn));
      t.classList.add('show');
      clearTimeout(toastTimer);
      toastTimer = setTimeout(function () { t.classList.remove('show'); }, TOAST_DURATION_MS);
    }

    function renderModeUI() {
      if (!sourceModePill || !sourceModeText) return;
      sourceModePill.classList.remove('mode-live', 'mode-offline', 'mode-loading');
      if (state.sourceMode === 'live') {
        sourceModePill.classList.add('mode-live');
        sourceModeText.textContent = 'Google Sheet · ' + (state.sourceLabel || 'Đã đồng bộ') + (state.hasAdminKey ? ' · Tự đồng bộ' : '');
      } else if (state.sourceMode === 'loading') {
        sourceModePill.classList.add('mode-loading');
        sourceModeText.textContent = state.sourceLabel || 'Đang tải Google Sheet…';
      } else {
        sourceModePill.classList.add('mode-offline');
        sourceModeText.textContent = 'Offline · ' + (state.sourceLabel || 'Mẫu chuẩn v4');
      }
      if (btnBackToSheet) {
        const showBack = Boolean(sheetId && !isStandalone && state.sourceMode === 'offline');
        btnBackToSheet.style.display = showBack ? 'inline-flex' : 'none';
        btnBackToSheet.textContent = state.loadError ? '↺ Thử tải lại Google Sheet' : '↺ Quay lại Google Sheet';
      }
      if (btnSyncToSheet) {
        const showSync = Boolean(sheetId && !isStandalone && state.sourceMode === 'offline' && !state.loadError && window.GanttSync);
        btnSyncToSheet.style.display = showSync ? 'inline-flex' : 'none';
      }
    }

    function switchToOfflineMode(label) {
      if (refreshTimer) {
        clearInterval(refreshTimer);
        refreshTimer = null;
      }
      state.sourceMode = 'offline';
      state.sourceLabel = label || 'Bản chỉnh sửa cục bộ';
      state.pendingSyncLabel = label || 'Bản chỉnh sửa cục bộ';
      state.loadError = '';
      renderModeUI();
    }

    function applyDataset(src) {
      const baseCfg = (src && src.isEmpty && typeof Core.createEmptyData === 'function')
        ? Core.createEmptyData().config
        : Core.createDefaultData().config;
      data.config = Object.assign({}, baseCfg, src.config || {});
      data.holidays = Array.isArray(src.holidays) ? src.holidays.map(function (h) { return Object.assign({}, h); }) : [];
      data.blocksRef = Array.isArray(src.blocksRef) ? src.blocksRef.map(function (b) { return Object.assign({}, b); }) : [];
      data.meetings = Array.isArray(src.meetings) ? src.meetings.map(function (m) { return Object.assign({}, m); }) : [];
      data.items = Array.isArray(src.items) ? src.items.map(function (it) {
        return Object.assign({}, it, {
          deps: Array.isArray(it.deps) ? it.deps.slice() : [],
          blocks: Array.isArray(it.blocks) ? it.blocks.slice() : [],
        });
      }) : [];
    }

    function fmtRange(s, e) {
      return Core.fmtRange(s, e, state.timeScale, data.config, data.holidays);
    }

    function fmtRangeLong(s, e) {
      return Core.fmtRangeLong(s, e, data.config, data.holidays);
    }

    function getActiveCols() {
      return state.tableMode === 'full' ? Core.FULL_COLS : Core.COMPACT_COLS;
    }

    function getDayWidth(dayCount) {
      if (state.zoom === 'day') return DAY_WIDTH_DETAIL_PX;
      const rightEl = document.getElementById('rightPane');
      const avail = Math.max(360, (rightEl ? rightEl.clientWidth : 640) - 12);
      if (dayCount <= 5) return Math.max(84, Math.floor(avail / dayCount));
      if (dayCount <= 15) return Math.max(38, Math.floor(avail / dayCount));
      return Math.max(25, Math.floor(avail / dayCount));
    }

    // ==================== 1. HEADER, BLOCKS, FILTERS & ACCORDION ====================

    function renderConfigUI() {
      document.getElementById('appTitle').textContent = data.config.Project_Title || 'Kế hoạch Triển khai Dự án SCP';
      document.getElementById('appSubtitle').textContent = data.config.Project_Subtitle || '';
      document.getElementById('kpiLeadLbl').textContent = data.config.Lead_Badge_Label || 'Đầu mối';
      document.getElementById('kpiLeadVal').textContent = data.config.Lead_Badge_Value || '—';
      document.getElementById('weeklyHeading').textContent = data.config.Weekly_Heading || 'Lịch họp tuần';
      document.getElementById('weeklyGoalText').textContent = data.config.Weekly_Summary_Goal || '';
      startDateInput.value = data.config.Default_Start_Date || '';
      document.getElementById('weekendSelect').value = String(
        Number(data.config.Weekend_Code) === Core.WEEKEND_SAT_SUN ? Core.WEEKEND_SAT_SUN : Core.WEEKEND_SUN_ONLY
      );

      const totalPhases = data.items.filter(function (x) { return x.type === 'phase'; }).length;
      const leafTasks = typeof Core.collectLeafTasks === 'function'
        ? Core.collectLeafTasks(data.items)
        : data.items.filter(function (x) { return x.type === 'task' && !x.hasChildren; });
      const totalTasks = data.items.filter(function (x) { return x.type === 'task'; }).length;
      const avgPct = leafTasks.length
        ? Math.round(leafTasks.reduce(function (s, t) {
          return s + (Number(t.effPct != null ? t.effPct : t.pct) || 0);
        }, 0) / leafTasks.length)
        : 0;
      document.getElementById('kpiPhases').textContent = `${totalPhases} Nhóm · ${totalTasks} Việc`;
      document.getElementById('kpiMilestones').textContent = `${totalPhases} Mốc ◆`;
      document.getElementById('kpiDays').textContent = `${data.items.length ? Core.getMaxDay(data.items) : 0} ngày`;
      const kpiProgEl = document.getElementById('kpiProgress');
      if (kpiProgEl) kpiProgEl.textContent = `${avgPct}%`;

      const warnCount = state.warnings.length;
      const warnPill = document.getElementById('kpiWarnPill');
      const warnBanner = document.getElementById('warnBanner');
      if (warnCount > 0) {
        warnPill.style.display = 'inline-flex';
        document.getElementById('kpiWarnVal').textContent = String(warnCount);
        warnBanner.classList.add('show');
        document.getElementById('warnSummaryText').textContent = `⚠ Phát hiện ${warnCount} cảnh báo lệch ngày cha–con hoặc dữ liệu lịch trình.`;
        const wl = document.getElementById('warnList');
        wl.innerHTML = state.warnings.map(function (w) { return `<li>${esc(w.msg)}</li>`; }).join('');
        wl.classList.toggle('open', state.warnListOpen);
        document.getElementById('btnToggleWarnList').textContent = state.warnListOpen ? 'Ẩn chi tiết' : 'Xem chi tiết';
      } else {
        warnPill.style.display = 'none';
        warnBanner.classList.remove('show');
      }
    }

    function renderBlocksRibbon() {
      const container = document.getElementById('blocksLeft');
      const list = data.blocksRef.length
        ? data.blocksRef
        : Array.from(new Set(data.items.flatMap(function (x) { return x.blocks || []; }))).map(function (b, i) {
          return { Block: b, Tone: i >= 3 ? 'amber' : 'gold' };
        });

      if (state.activeBlock && !list.some(function (x) { return x.Block === state.activeBlock; })) {
        state.activeBlock = '';
      }

      if (!list.length) {
        container.innerHTML = '<span class="ribbon-label">Chưa có Block trọng tâm</span>';
        return;
      }

      container.innerHTML = `<span class="ribbon-label">${list.length} Block trọng tâm ưu tiên:</span>` +
        list.map(function (b, idx) {
          const isDeep = b.Tone === 'amber' || b.Tone === 'deep' || (!b.Tone && idx >= Math.ceil(list.length / 2));
          const activeCls = state.activeBlock === b.Block ? 'active' : '';
          return `<button type="button" class="block-pill ${activeCls}" data-block="${esc(b.Block)}"><span class="block-dot ${isDeep ? 'deep' : ''}"></span>${esc(b.Block)}</button>`;
        }).join('') +
        `<button type="button" class="block-clear-btn" id="btnClearBlock" style="display:${state.activeBlock ? 'inline-block' : 'none'}">✕ Bỏ lọc Block</button>`;
    }

    function renderPeriodFilter() {
      const seg = document.getElementById('periodSeg');
      const periods = Core.extractUniquePeriods(data.items);
      if (state.period !== 'all' && periods.indexOf(state.period) < 0) {
        state.period = 'all';
      }
      const maxD = data.items.length ? Core.getMaxDay(data.items) : 0;
      seg.innerHTML =
        `<button type="button" class="seg-btn ${state.period === 'all' ? 'active' : ''}" data-period="all">Toàn trình (${maxD}n)</button>` +
        periods.map(function (p) {
          return `<button type="button" class="seg-btn ${state.period === p ? 'active' : ''}" data-period="${esc(p)}">${esc(p)}</button>`;
        }).join('');
    }

    function renderPicFilter() {
      const sel = document.getElementById('picFilterSelect');
      if (!sel) return;
      const units = Core.extractUniqueUnits(data.items);
      if (state.picFilter !== 'all' && units.indexOf(state.picFilter) < 0) {
        state.picFilter = 'all';
      }
      sel.innerHTML = '<option value="all">PIC / Đơn vị: Tất cả</option>' +
        units.map(function (u) {
          return `<option value="${esc(u)}" ${state.picFilter === u ? 'selected' : ''}>${esc(u)}</option>`;
        }).join('');
    }

    function renderMeetingsAccordion() {
      const sec = document.getElementById('weeklySection');
      const shell = document.getElementById('meetingsAccordion');
      if (!data.meetings.length || !state.showWeeklyBar) {
        sec.classList.add('hidden');
        return;
      }
      sec.classList.remove('hidden');

      const colsCount = Math.min(4, Math.max(1, data.meetings.length));
      shell.style.gridTemplateColumns = `repeat(${colsCount}, minmax(0, 1fr))`;

      const allOpen = data.meetings.every(function (m) { return state.openMeetingIds.has(m.id); });
      document.getElementById('btnExpandAllMeetings').textContent = allOpen ? 'Thu gọn' : 'Mở tất cả';

      shell.innerHTML = data.meetings.map(function (m) {
        const isOpen = state.openMeetingIds.has(m.id);
        return `
          <div class="acc-item ${isOpen ? 'open' : ''}" data-meeting-id="${esc(m.id)}">
            <button type="button" class="acc-trigger" data-toggle-meeting="${esc(m.id)}" aria-expanded="${isOpen ? 'true' : 'false'}">
              <div class="acc-trigger-main">
                <div class="acc-time-line tabular-nums">
                  <span class="acc-dot ${m.accent === 'amber' ? 'amber' : ''}"></span>
                  <span>${esc(m.timeLabel || 'Chưa chốt giờ')}</span>
                </div>
                <div class="acc-title" title="${esc(m.sessionTitle)}">${esc(m.sessionTitle)}</div>
              </div>
              <svg class="acc-chevron" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 9l-7 7-7-7"/>
              </svg>
            </button>
            <div class="acc-panel">
              <div class="acc-content">
                <div><span class="acc-meta-lbl">PIC:</span> ${esc(m.pic || '—')}</div>
                <div><span class="acc-meta-lbl">Phối hợp:</span> ${esc(m.supportUnits || '—')}</div>
                <div><span class="acc-meta-lbl">Mục tiêu / Đầu ra:</span> ${esc(m.deliverableGoal || '—')}</div>
                <div class="acc-footer-links">
                  ${m.wbsLink ? `<button type="button" class="acc-link" data-jump-wbs="${esc(m.wbsLink)}">Chi tiết WBS ${esc(m.wbsLink)} ›</button>` : '<span></span>'}
                  <button type="button" class="acc-link subtle" data-edit-meeting="${esc(m.id)}">Sửa</button>
                </div>
              </div>
            </div>
          </div>`;
      }).join('');
    }

    // ==================== 2. MAIN GANTT RENDER ENGINE ====================

    function renderAll(extraImportWarnings) {
      const computed = Core.recomputeScheduleAndValidate(data, extraImportWarnings);
      state.warnings = computed.warnings;
      state.rowWarningsMap = computed.rowWarningsMap;

      renderModeUI();
      renderConfigUI();
      renderBlocksRibbon();
      renderPeriodFilter();
      renderPicFilter();
      renderMeetingsAccordion();

      clampLeftPane();
      const rows = Core.applyViewGrouping(Core.getVisibleRows(data.items, state), state.viewGroup, state.collapsed);
      const cols = getActiveCols();
      const totalTableW = cols.reduce(function (s, c) { return s + c.width; }, 0);
      const range = Core.getPeriodRange(data.items, state.period);
      const startDay = range.startDay;
      const endDay = range.endDay;
      const dayCount = Math.max(1, endDay - startDay + 1);
      const dw = getDayWidth(dayCount);
      const totalGanttW = dayCount * dw;

      // Left Frozen Header
      const leftHeader = document.getElementById('leftHeader');
      leftHeader.style.width = `${totalTableW}px`;
      leftHeader.innerHTML = cols.map(function (c) {
        return `<div class="th-cell ${c.align === 'center' ? 'center' : ''}" style="width:${c.width}px"><span class="cell-ellipsis">${esc(c.label)}</span></div>`;
      }).join('');

      // Left Frozen Body
      if (!rows.length) {
        const emptyMsg = data.items.length === 0
          ? 'Chưa có dữ liệu kế hoạch. Bấm "Nạp .xlsx" hoặc kéo-thả file Excel (.xlsx) vào trang để nạp dữ liệu mới.'
          : 'Không có hạng mục nào khớp bộ lọc hiện tại.';
        const resetBtn = data.items.length ? ' <button type="button" class="ghost-btn" data-reset-filters="1">Xóa bộ lọc</button>' : '';
        leftBody.innerHTML = `<div style="padding:32px;text-align:center;color:#5A5854;">${esc(emptyMsg)}${resetBtn}</div>`;
      } else {
        leftBody.innerHTML = `<div style="width:${totalTableW}px">` + rows.map(function (item) {
          const selCls = state.selectedWbs === item.wbs ? 'is-selected' : '';
          const rowWarns = state.rowWarningsMap.get(item.wbs) || [];
          if (item.type === 'phase') {
            const isCol = state.collapsed.has(item.wbs);
            const isDraft = item.styleType === 'Dự kiến' || item.priority === 'Dự kiến';
            const phPct = Math.max(0, Math.min(100, Math.round(Number(item.effPct != null ? item.effPct : item.pct) || 0)));
            return `
              <div class="left-phase-row ${isDraft ? 'is-p2' : ''} ${selCls}" data-wbs="${esc(item.wbs)}" data-type="phase">
                <div class="phase-title-wrap">
                  <span class="chevron">${isCol ? '▶' : '▼'}</span>
                  <span class="phase-wbs tabular-nums">Nhóm ${esc(item.wbs)}</span>
                  <span class="phase-name" title="${esc(item.name)}">${esc(item.name)}</span>
                  ${rowWarns.length ? `<span class="warn-badge-inline" title="${esc(rowWarns.join(' | '))}">⚠ Lệch ngày</span>` : ''}
                  <span class="phase-pct-pill tabular-nums" title="Tiến độ gộp giai đoạn">${phPct}%</span>
                  <span class="phase-badge tabular-nums">${esc(fmtRange(item.effStart, item.effEnd))}</span>
                </div>
              </div>`;
          }
          if (item.virtual) {
            const vPct = Math.max(0, Math.min(100, Math.round(Number(item.effPct) || 0)));
            const vIndent = 14 * Math.max(0, (item.depth || 1) - 1);
            return `<div class="left-task-row is-view-group" data-wbs="${esc(item.wbs)}" data-type="group" style="width:${totalTableW}px">
              <div class="td-cell" style="width:${totalTableW}px;padding-left:${10 + vIndent}px">
                <button type="button" class="sub-toggle" data-toggle-sub="${esc(item.wbs)}" title="Mở / thu gọn nhóm">${state.collapsed.has(item.wbs) ? '▶' : '▼'}</button>
                ${item.viewGroup === 'cauphan' ? renderCauPhanPill(item.cauPhan, true) : ''}
                <span class="vg-name">${esc(item.name)}</span>
                <span class="vg-meta tabular-nums">${esc(fmtRange(item.effStart, item.effEnd))} · ${vPct}%</span>
              </div>
            </div>`;
          }
          const isSummaryTask = Boolean(item.hasChildren);
          const isSubtask = (item.depth || 0) >= 2;
          const hierarchyCls = (isSummaryTask ? ' is-summary-task' : '') + (isSubtask ? ' is-subtask' : '');
          const cells = cols.map(function (c) {
            let val = '';
            if (c.key === 'wbs') {
              val = `<span class="tabular-nums" style="font-size:calc(13px * var(--text-scale));font-weight:500;color:#5A5854;">${esc(item.wbs)}</span>`;
            } else if (c.key === 'name') {
              const toggleBtn = isSummaryTask
                ? `<button type="button" class="sub-toggle" data-toggle-sub="${esc(item.wbs)}" title="Mở / thu gọn mục con">${state.collapsed.has(item.wbs) ? '▶' : '▼'}</button>`
                : '';
              const subMarker = isSubtask ? '<span class="subtask-marker">↳</span>' : '';
              const star = item.priority === 'Đường găng' ? '<span style="color:#D99B26;margin-right:4px;">★</span>' : '';
              const warnMark = rowWarns.length ? `<span style="color:#8C4A08;margin-left:4px;" title="${esc(rowWarns.join(' | '))}">⚠</span>` : '';
              val = `<div class="task-name-clamp${isSubtask ? ' subtask-indent' : ''}" title="${esc(item.name)}">${toggleBtn}${subMarker}${star}${esc(item.name)}${warnMark}</div>`;
            } else if (c.key === 'cauPhan') {
              val = renderCauPhanPill(item.cauPhan, true);
            } else if (c.key === 'maTB') {
              val = `<span class="tabular-nums cell-ellipsis" style="color:#5A5854;font-size:calc(12px * var(--text-scale));" title="${esc(item.maTB || '')}">${esc(item.maTB || '—')}</span>`;
            } else if (c.key === 'pic') {
              val = `<div class="sub-clamp" style="color:#1D1D1F;" title="${esc(item.pic)}">${esc(item.pic || '—')}</div>`;
            } else if (c.key === 'support') {
              val = `<div class="sub-clamp" style="color:#5A5854;" title="${esc(item.support)}">${esc(item.support || '—')}</div>`;
            } else if (c.key === 'deliverable') {
              val = `<div class="sub-clamp" title="${esc(item.deliverable)}">${esc(item.deliverable || '—')}</div>`;
            } else if (c.key === 'compartment') {
              val = `<span class="cell-ellipsis" style="color:#5A5854;" title="${esc(item.compartment)}">${esc(item.compartment || '—')}</span>`;
            } else if (c.key === 'priority') {
              const isDraft = item.styleType === 'Dự kiến' || item.priority === 'Dự kiến';
              const pCls = item.priority === 'Đường găng' ? 'crit' : (item.priority === 'Cao' ? 'high' : (isDraft ? 'draft' : 'med'));
              val = `<span class="pill-tag ${pCls}">${esc(item.priority)}</span>`;
            } else if (c.key === 'progress') {
              const pNum = Math.max(0, Math.min(100, Math.round(Number(item.effPct != null ? item.effPct : item.pct) || 0)));
              const stStr = String(item.effTrangThai || item.trangThai || 'Chưa bắt đầu');
              const stCls = stStr === 'Hoàn thành' ? 'done' : (stStr === 'Đang làm' ? 'doing' : '');
              const chuaBC = !item.virtual && item.baoCaoTuan === (Core.BAO_CAO_CHUA || 'Chưa nhận được thông tin');
              val = `<div class="prog-cell" title="${esc(stStr)} · ${pNum}%${chuaBC ? ' · Chưa nhận được thông tin báo cáo tuần' : ''}">
                <div class="prog-cell-top">${chuaBC ? '<span class="prog-nobao">Chưa nhận TT</span>' : `<span class="prog-st-txt ${stCls}">${esc(stStr)}</span>`}<span class="prog-pct-num tabular-nums">${pNum}%</span></div>
                <div class="prog-bar-mini"><span class="prog-bar-mini-fill ${pNum >= 100 ? 'done' : ''}" style="width:${pNum}%"></span></div>
              </div>`;
            } else if (c.key === 'range') {
              val = `<span class="tabular-nums" style="color:#5A5854;font-size:calc(12px * var(--text-scale));">${esc(fmtRange(item.effStart, item.effEnd))}</span>`;
            } else if (c.key === 'deps') {
              val = `<span class="tabular-nums" style="color:#7A7772;">${(item.validDeps || []).length ? esc(item.validDeps.join(', ')) : '—'}</span>`;
            }
            return `<div class="td-cell ${c.align === 'center' ? 'center' : ''}" style="width:${c.width}px">${val}</div>`;
          }).join('');
          return `<div class="left-task-row${hierarchyCls} ${selCls}" data-wbs="${esc(item.wbs)}" data-type="task">${cells}</div>`;
        }).join('') + '</div>';
      }

      // Right 2-Tier Frozen Header
      const milestoneDays = new Set(data.items.filter(function (x) { return x.type === 'phase'; }).map(function (x) { return x.effEnd; }));
      const daysPerWeek = Number(data.config.Weekend_Code) === Core.WEEKEND_SAT_SUN ? 5 : 6;
      const ganttHeader = document.getElementById('ganttHeader');
      ganttHeader.style.width = `${totalGanttW}px`;

      let topHtml = '<div class="gantt-hdr-top tabular-nums">';
      let cur = startDay;
      while (cur <= endDay) {
        const wk = Math.ceil(cur / daysPerWeek);
        const wkEnd = Math.min(wk * daysPerWeek, endDay);
        const span = wkEnd - cur + 1;
        const ds = Core.getWorkingDate(cur, data.config, data.holidays);
        const de = Core.getWorkingDate(wkEnd, data.config, data.holidays);
        const rangeLbl = state.timeScale === 'calendar' ? `${Core.fmtDDMM(ds)}–${Core.fmtDDMM(de)}` : `T+${cur}–${wkEnd}`;
        const label = span * dw >= 150 ? `Tuần ${wk} (${rangeLbl})` : (span * dw >= 68 ? `T${wk} (${Core.fmtDDMM(ds)})` : `T${wk}`);
        topHtml += `<div class="gantt-hdr-week ${wk === 1 ? 'w1' : ''}" style="width:${span * dw}px">${esc(label)}</div>`;
        cur = wkEnd + 1;
      }
      topHtml += '</div>';

      let botHtml = '<div class="gantt-hdr-bottom tabular-nums">';
      for (let d = startDay; d <= endDay; d++) {
        const isW1 = d <= daysPerWeek;
        const isMs = milestoneDays.has(d);
        const dt = Core.getWorkingDate(d, data.config, data.holidays);
        const dow = Core.VN_DOW[dt.getUTCDay()];
        let inner;
        if (state.timeScale === 'calendar') {
          const dateTxt = dw >= 38 ? Core.fmtDDMM(dt) : `${dt.getUTCDate()}/${dt.getUTCMonth() + 1}`;
          inner = `<span class="day-dow">${esc(dow)}</span><span>${esc(dateTxt)}</span>${isMs ? '<span class="ms-tiny">◆</span>' : ''}`;
        } else {
          const relTxt = dw >= 38 ? `T+${d}` : `${d}`;
          inner = `<span>${esc(relTxt)}</span>${isMs ? '<span class="ms-tiny">◆</span>' : ''}`;
        }
        botHtml += `<div class="gantt-hdr-day ${isW1 ? 'w1' : ''} ${isMs ? 'is-ms' : ''}" style="width:${dw}px" title="${esc(fmtRangeLong(d, d))}">${inner}</div>`;
      }
      botHtml += '</div>';
      ganttHeader.innerHTML = topHtml + botHtml;

      // Right Grid, Bars, Milestones, Gate Lines & SVG Arrows
      const ganttGrid = document.getElementById('ganttGrid');
      let totalH = 0;
      const coords = new Map();
      rows.forEach(function (item) {
        const h = item.type === 'phase' ? Core.PHASE_ROW_HEIGHT : Core.TASK_ROW_HEIGHT;
        const x1 = (item.effStart - startDay) * dw + 3;
        const x2 = (item.effEnd - startDay + 1) * dw - 3;
        coords.set(item.wbs, { x1, x2, y: totalH + h / 2, h });
        totalH += h;
      });

      ganttGrid.style.width = `${totalGanttW}px`;
      ganttGrid.style.height = `${Math.max(totalH + 20, 220)}px`;

      let bgHtml = '<div style="position:absolute;inset:0;pointer-events:none;z-index:1;">';
      for (let d = startDay; d <= endDay; d++) {
        const left = (d - startDay) * dw;
        const bg = d <= daysPerWeek ? '#FFFDF9' : '#FFFFFF';
        bgHtml += `<div style="position:absolute;top:0;bottom:0;left:${left}px;width:${dw}px;background:${bg};border-right:1px solid #F1ECE4;"></div>`;
      }
      bgHtml += '</div>';

      // Dynamic vertical gate lines
      let bndHtml = '';
      const drawnGateDays = new Set();
      data.items.forEach(function (it) {
        if (!it.showGateLine) return;
        const gd = it.effEnd;
        if (gd < startDay || gd >= endDay || drawnGateDays.has(gd)) return;
        drawnGateDays.add(gd);
        const bx = (gd - startDay + 1) * dw;
        const shortLbl = it.milestone ? it.milestone.split(':')[0] : `Mốc ${it.wbs}`;
        const datePart = state.timeScale === 'calendar' ? Core.fmtDDMM(Core.getWorkingDate(gd, data.config, data.holidays)) : `T+${gd}`;
        bndHtml += `<div class="bnd-line" style="left:${bx}px;"><span class="bnd-pill">${esc(shortLbl)} · ${esc(datePart)}</span></div>`;
      });

      const rowsHtml = rows.map(function (item) {
        const selCls = state.selectedWbs === item.wbs ? 'is-selected' : '';
        const left = (item.effStart - startDay) * dw + 3;
        const width = Math.max((item.effEnd - item.effStart + 1) * dw - 6, 18);
        const isDraft = item.styleType === 'Dự kiến' || item.priority === 'Dự kiến';

        const pctVal = Math.max(0, Math.min(100, Math.round(Number(item.effPct != null ? item.effPct : item.pct) || 0)));

        if (item.type === 'phase') {
          const msX = (item.effEnd - startDay + 1) * dw - 2;
          const lblLeft = msX + 14;
          const shortMs = item.milestone ? item.milestone.split(':')[0] : '';
          return `
            <div class="gantt-phase-row ${isDraft ? 'is-p2' : ''} ${selCls}" data-wbs="${esc(item.wbs)}" data-type="phase">
              <div class="phase-bar ${isDraft ? 'p2' : ''}" style="left:${left}px;width:${width}px;">${pctVal > 0 ? `<div class="phase-bar-prog" style="width:${pctVal}%"></div>` : ''}</div>
              <div class="ms-diamond" data-wbs="${esc(item.wbs)}" style="left:${msX}px;" title="${esc(item.milestone)}"></div>
              ${lblLeft + 95 < totalGanttW ? `<span class="ms-inline-label tabular-nums" style="left:${lblLeft}px;">${esc(shortMs)}</span>` : ''}
            </div>`;
        }
        if (item.virtual) {
          return `
          <div class="gantt-task-row is-view-group" data-wbs="${esc(item.wbs)}" data-type="group">
            <div class="vg-bar tabular-nums" style="left:${left}px;width:${width}px;">${pctVal > 0 ? `<div class="vg-bar-prog" style="width:${pctVal}%"></div>` : ''}</div>
          </div>`;
        }
        let barCls = 'med';
        if (isDraft) barCls = 'draft';
        else if (item.priority === 'Đường găng') barCls = 'crit';
        else if (item.priority === 'Cao') barCls = 'high';

        const star = item.priority === 'Đường găng' ? '<span class="star-gold">★</span>' : '';
        const baseText = width >= 68 ? `${star}${esc(fmtRange(item.effStart, item.effEnd))}` : (item.priority === 'Đường găng' ? '★' : '');
        const pctSuffix = pctVal > 0 && width >= 104 ? ` · ${pctVal}%` : '';

        return `
          <div class="gantt-task-row ${selCls}" data-wbs="${esc(item.wbs)}" data-type="task">
            <div class="task-bar ${barCls} tabular-nums" data-wbs="${esc(item.wbs)}" style="left:${left}px;width:${width}px;">${pctVal > 0 ? `<div class="task-bar-prog" style="width:${pctVal}%"></div>` : ''}<span class="task-bar-lbl">${baseText}${pctSuffix}</span></div>
          </div>`;
      }).join('');

      // SVG Dependency Layer
      let svgHtml = '';
      if (state.depMode !== 'none') {
        const paths = [];
        rows.forEach(function (item) {
          if (item.type !== 'task' || !(item.validDeps || []).length) return;
          const tgt = coords.get(item.wbs);
          if (!tgt) return;
          item.validDeps.forEach(function (depWbs) {
            const src = coords.get(depWbs);
            if (!src) return;
            const srcItem = data.items.find(function (x) { return x.wbs === depWbs; });
            const isCritEdge = item.priority === 'Đường găng' && srcItem && srcItem.priority === 'Đường găng';
            if (state.depMode === 'crit' && !isCritEdge) return;

            const x1 = src.x2;
            const y1 = src.y;
            const x2 = tgt.x1;
            const y2 = tgt.y;
            const isOverlap = srcItem && item.effStart >= srcItem.effStart && item.effStart <= srcItem.effEnd;
            let d = '';
            let dashAttr = '';
            if (x2 >= x1 + 6) {
              const midX = x1 + 8;
              d = `M ${x1} ${y1} L ${midX} ${y1} L ${midX} ${y2} L ${x2 - 3} ${y2}`;
            } else if (isOverlap) {
              const dropX = Math.max(src.x1 + 8, Math.min(src.x2 - 6, x2 + 10));
              const sy = y2 > y1 ? y1 + 14 : y1 - 14;
              const ty = y2 > y1 ? y2 - 16 : y2 + 16;
              d = `M ${dropX} ${sy} L ${dropX} ${ty}`;
              dashAttr = ' stroke-dasharray="4 3"';
            } else {
              const dropY = y2 > y1 ? y1 + 18 : y1 - 18;
              d = `M ${x1} ${y1} L ${x1 + 8} ${y1} L ${x1 + 8} ${dropY} L ${x2 - 9} ${dropY} L ${x2 - 9} ${y2} L ${x2 - 3} ${y2}`;
            }
            const stroke = isCritEdge ? '#C88A1E' : (isOverlap ? '#B9976B' : '#CFC6B8');
            const sw = isCritEdge ? '1.5' : '1.25';
            paths.push(`<path class="dep-path" data-src="${esc(depWbs)}" data-tgt="${esc(item.wbs)}" data-overlap="${isOverlap ? '1' : '0'}" d="${d}" fill="none" stroke="${stroke}" stroke-width="${sw}"${dashAttr} marker-end="url(#arrAmber)" />`);
          });
        });

        svgHtml = `
          <svg id="depSvg" style="position:absolute;top:0;left:0;width:${totalGanttW}px;height:${Math.max(totalH, 220)}px;pointer-events:none;z-index:4;">
            <defs>
              <marker id="arrAmber" viewBox="0 0 10 10" refX="7" refY="5" markerWidth="5" markerHeight="5" orient="auto-start-reverse">
                <path d="M 0 1 L 8 5 L 0 9 z" fill="#C88A1E" />
              </marker>
              <marker id="arrActive" viewBox="0 0 10 10" refX="7" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
                <path d="M 0 1 L 8 5 L 0 9 z" fill="#9A5A17" />
              </marker>
            </defs>
            ${paths.join('')}
          </svg>`;
      }

      ganttGrid.innerHTML = bgHtml + svgHtml + rowsHtml + bndHtml;
      bindRowEvents();
    }

    // ==================== 3. HOVER, TOOLTIP & DRAWER ====================

    function clearHover() {
      document.querySelectorAll('.is-hovered').forEach(function (el) { el.classList.remove('is-hovered'); });
      document.querySelectorAll('.is-connected').forEach(function (el) { el.classList.remove('is-connected'); });
      document.querySelectorAll('.is-connected-bar').forEach(function (el) { el.classList.remove('is-connected-bar'); });
      document.querySelectorAll('.dep-path').forEach(function (p) {
        const tgtItem = data.items.find(function (x) { return x.wbs === p.dataset.tgt; });
        const srcItem = data.items.find(function (x) { return x.wbs === p.dataset.src; });
        const isCrit = tgtItem && srcItem && tgtItem.priority === 'Đường găng' && srcItem.priority === 'Đường găng';
        const isOv = p.dataset.overlap === '1';
        p.setAttribute('stroke', isCrit ? '#C88A1E' : (isOv ? '#B9976B' : '#CFC6B8'));
        p.setAttribute('stroke-width', isCrit ? '1.5' : '1.25');
        p.setAttribute('marker-end', 'url(#arrAmber)');
      });
    }

    function applyHover(wbs) {
      clearHover();
      const connected = Core.getConnectedSet(data.items, wbs);
      document.querySelectorAll(`[data-wbs="${CSS.escape(wbs)}"]`).forEach(function (el) {
        if (el.classList.contains('left-phase-row') || el.classList.contains('left-task-row') ||
            el.classList.contains('gantt-phase-row') || el.classList.contains('gantt-task-row')) {
          el.classList.add('is-hovered');
        }
      });
      connected.forEach(function (cw) {
        document.querySelectorAll(`[data-wbs="${CSS.escape(cw)}"]`).forEach(function (el) {
          if (el.classList.contains('left-task-row') || el.classList.contains('gantt-task-row')) {
            el.classList.add('is-connected');
          }
          if (el.classList.contains('task-bar')) {
            el.classList.add('is-connected-bar');
          }
        });
      });
      document.querySelectorAll('.dep-path').forEach(function (p) {
        if (p.dataset.src === wbs || p.dataset.tgt === wbs) {
          p.setAttribute('stroke', '#9A5A17');
          p.setAttribute('stroke-width', '2.2');
          p.setAttribute('marker-end', 'url(#arrActive)');
        }
      });
    }

    function moveTooltip(e) {
      const pad = 14;
      let x = e.clientX + pad;
      let y = e.clientY + pad;
      const r = tooltip.getBoundingClientRect();
      if (x + r.width > window.innerWidth - 10) x = e.clientX - r.width - pad;
      if (y + r.height > window.innerHeight - 10) y = e.clientY - r.height - pad;
      tooltip.style.left = `${Math.max(8, x)}px`;
      tooltip.style.top = `${Math.max(8, y)}px`;
    }

    function showTooltip(e, wbs) {
      const item = data.items.find(function (x) { return x.wbs === wbs; });
      if (!item) return;
      const tPct = Math.max(0, Math.min(100, Math.round(Number(item.effPct != null ? item.effPct : item.pct) || 0)));
      const tSt = item.effTrangThai || item.trangThai || 'Chưa bắt đầu';
      tooltip.innerHTML = `
        <div class="tt-head tabular-nums">
          <span>${item.type === 'phase' ? 'Nhóm ' + esc(item.wbs) : 'WBS ' + esc(item.wbs)} · ${esc(item.cauPhan || item.compartment || '—')}${item.maTB ? ' · ' + esc(item.maTB) : ''}</span>
          <span>${esc(fmtRange(item.effStart, item.effEnd))}</span>
        </div>
        <div class="tt-title">${esc(item.name)}</div>
        <div class="tt-row tabular-nums"><span>Tiến độ:</span> ${esc(tSt)} (${tPct}%)</div>
        <div class="tt-row tabular-nums"><span>Lịch trình:</span> ${esc(fmtRangeLong(item.effStart, item.effEnd))} (${item.effEnd - item.effStart + 1} ngày)</div>
        <div class="tt-row"><span>PIC:</span> ${esc(item.pic || '—')}</div>
        <div class="tt-row"><span>Phối hợp:</span> ${esc(item.support || '—')}</div>
        <div class="tt-row"><span>Đầu ra:</span> ${esc(item.deliverable || '—')}</div>
        ${item.milestone ? `<div class="tt-row" style="color:#F4C430;margin-top:5px;">◆ ${esc(item.milestone)}</div>` : ''}`;
      tooltip.style.display = 'block';
      moveTooltip(e);
    }

    function hideTooltip() {
      tooltip.style.display = 'none';
    }

    function bindRowEvents() {
      document.querySelectorAll('.left-phase-row, .gantt-phase-row').forEach(function (el) {
        const wbs = el.dataset.wbs;
        el.addEventListener('mouseenter', function () { applyHover(wbs); });
        el.addEventListener('mouseleave', function () { clearHover(); hideTooltip(); });
        el.addEventListener('click', function (e) {
          if (e.target.classList.contains('ms-diamond') || e.target.classList.contains('warn-badge-inline')) {
            openDrawer(wbs);
            return;
          }
          if (state.collapsed.has(wbs)) state.collapsed.delete(wbs);
          else state.collapsed.add(wbs);
          renderAll();
        });
      });

      document.querySelectorAll('.left-task-row, .gantt-task-row').forEach(function (el) {
        const wbs = el.dataset.wbs;
        el.addEventListener('mouseenter', function () { applyHover(wbs); });
        el.addEventListener('mouseleave', function () { clearHover(); hideTooltip(); });
        el.addEventListener('click', function (e) {
          if (e.target && e.target.closest && e.target.closest('[data-toggle-sub]')) {
            e.stopPropagation();
            if (state.collapsed.has(wbs)) state.collapsed.delete(wbs);
            else state.collapsed.add(wbs);
            renderAll();
            return;
          }
          if (el.dataset.type === 'group') {
            if (state.collapsed.has(wbs)) state.collapsed.delete(wbs);
            else state.collapsed.add(wbs);
            renderAll();
            return;
          }
          openDrawer(wbs);
        });
      });

      document.querySelectorAll('.task-bar, .ms-diamond').forEach(function (el) {
        const wbs = el.dataset.wbs;
        el.addEventListener('mouseenter', function (e) { showTooltip(e, wbs); });
        el.addEventListener('mousemove', function (e) { moveTooltip(e); });
        el.addEventListener('mouseleave', hideTooltip);
      });
    }

    function showDrawerShell() {
      drawerBackdrop.style.display = 'block';
      drawerPanel.setAttribute('aria-hidden', 'false');
      requestAnimationFrame(function () { drawerPanel.classList.add('open'); });
    }

    function openDrawer(wbs) {
      hideTooltip();
      state.selectedWbs = wbs;
      state.selectedMeetingId = null;
      state.drawerMode = 'view';
      renderDrawer();
      showDrawerShell();
      renderAll();
    }

    function openMeetingDrawer(meetingId) {
      hideTooltip();
      state.selectedWbs = null;
      state.selectedMeetingId = meetingId;
      state.drawerMode = meetingId ? 'meeting-edit' : 'meeting-add';
      renderDrawer();
      showDrawerShell();
    }

    function openAddTaskDrawer() {
      hideTooltip();
      state.selectedWbs = null;
      state.selectedMeetingId = null;
      state.drawerMode = 'task-add';
      renderDrawer();
      showDrawerShell();
    }

    function closeDrawer() {
      drawerPanel.classList.remove('open');
      drawerPanel.setAttribute('aria-hidden', 'true');
      setTimeout(function () { drawerBackdrop.style.display = 'none'; }, 180);
      state.selectedWbs = null;
      state.selectedMeetingId = null;
      state.drawerMode = 'view';
      renderAll();
    }

    function renderDrawer() {
      const body = document.getElementById('dpBody');

      // Meeting Add / Edit
      if (state.drawerMode === 'meeting-add' || state.drawerMode === 'meeting-edit') {
        const existing = state.drawerMode === 'meeting-edit'
          ? data.meetings.find(function (m) { return m.id === state.selectedMeetingId; })
          : null;
        document.getElementById('dpCrumb').textContent = 'Lịch họp tuần (Weekly_Meetings)';
        document.getElementById('dpTitle').textContent = existing ? 'Chỉnh sửa lịch họp' : 'Thêm buổi họp mới';
        body.innerHTML = `
          <form id="meetingForm" style="display:flex;flex-direction:column;gap:13px;">
            <div class="dp-grid">
              <div>
                <div class="dp-label">Thời gian (Time_Label)</div>
                <input id="mTime" type="text" required class="edit-field" placeholder="VD: Tối T2 · 07/12" value="${esc(existing ? existing.timeLabel : '')}" />
              </div>
              <div>
                <div class="dp-label">Liên kết WBS (WBS_Link)</div>
                <input id="mWbs" type="text" class="edit-field tabular-nums" placeholder="VD: 1.1" value="${esc(existing ? existing.wbsLink : '')}" />
              </div>
            </div>
            <div>
              <div class="dp-label">Tiêu đề buổi họp (Session_Title)</div>
              <input id="mTitle" type="text" required class="edit-field" value="${esc(existing ? existing.sessionTitle : '')}" />
            </div>
            <div class="dp-grid">
              <div>
                <div class="dp-label">PIC (Chủ trì)</div>
                <input id="mPic" type="text" class="edit-field" placeholder="VD: Tiểu ban Số hóa" value="${esc(existing ? existing.pic : '')}" />
              </div>
              <div>
                <div class="dp-label">Phối hợp (Support_Units)</div>
                <input id="mSupport" type="text" class="edit-field" placeholder="VD: Ban Dự án, Ban Thư ký" value="${esc(existing ? existing.supportUnits : '')}" />
              </div>
            </div>
            <div>
              <div class="dp-label">Mục tiêu / Đầu ra (Deliverable_Goal)</div>
              <textarea id="mGoal" rows="3" class="edit-field">${esc(existing ? existing.deliverableGoal : '')}</textarea>
            </div>
            <div style="display:flex;justify-content:space-between;align-items:center;margin-top:6px;">
              ${existing ? '<button type="button" class="action-btn" id="btnDeleteMeeting">Xóa lịch họp</button>' : '<span></span>'}
              <div style="display:flex;gap:10px;">
                <button type="button" class="action-btn" id="btnCancelMeeting">Hủy</button>
                <button type="submit" class="action-btn primary">Lưu lịch họp</button>
              </div>
            </div>
          </form>`;
        document.getElementById('btnCancelMeeting').addEventListener('click', closeDrawer);
        if (existing) {
          document.getElementById('btnDeleteMeeting').addEventListener('click', function () {
            data.meetings = data.meetings.filter(function (m) { return m.id !== existing.id; });
            state.openMeetingIds.delete(existing.id);
            if (state.sourceMode === 'live') switchToOfflineMode('Chỉnh sửa cục bộ');
            closeDrawer();
            showToast('Đã xóa lịch họp khỏi danh sách');
          });
        }
        document.getElementById('meetingForm').addEventListener('submit', function (e) {
          e.preventDefault();
          const payload = {
            id: existing ? existing.id : 'm_' + Date.now(),
            timeLabel: document.getElementById('mTime').value.trim(),
            wbsLink: document.getElementById('mWbs').value.trim(),
            sessionTitle: document.getElementById('mTitle').value.trim(),
            pic: document.getElementById('mPic').value.trim(),
            supportUnits: document.getElementById('mSupport').value.trim(),
            deliverableGoal: document.getElementById('mGoal').value.trim(),
            accent: existing ? existing.accent : 'gold',
            maHop: existing ? (existing.maHop || '') : '',
            ngay: existing ? (existing.ngay || '') : '',
            gioBatDau: existing ? (existing.gioBatDau || '') : '',
            maTB: existing ? (existing.maTB || '') : '',
            loai: existing ? (existing.loai || 'Họp') : 'Họp',
            diaDiem: existing ? (existing.diaDiem || '') : '',
          };
          if (existing) {
            const idx = data.meetings.findIndex(function (m) { return m.id === existing.id; });
            if (idx >= 0) data.meetings[idx] = payload;
            showToast('Đã cập nhật lịch họp');
          } else {
            data.meetings.push(payload);
            state.openMeetingIds.add(payload.id);
            showToast('Đã thêm lịch họp mới');
          }
          if (state.sourceMode === 'live') switchToOfflineMode('Chỉnh sửa cục bộ');
          closeDrawer();
        });
        return;
      }

      // Add New Task
      if (state.drawerMode === 'task-add') {
        const phases = data.items.filter(function (x) { return x.type === 'phase'; });
        document.getElementById('dpCrumb').textContent = 'Thêm hạng mục mới (Gantt_Database)';
        document.getElementById('dpTitle').textContent = 'Tạo hạng mục công việc mới';
        body.innerHTML = `
          <form id="addTaskForm" style="display:flex;flex-direction:column;gap:13px;">
            <div class="dp-grid">
              <div>
                <div class="dp-label">Thuộc Nhóm cha</div>
                <select id="ntParent" class="edit-field">
                  ${phases.map(function (p) { return `<option value="${esc(p.wbs)}">Nhóm ${esc(p.wbs)} · ${esc(p.name.slice(0, 32))}</option>`; }).join('')}
                </select>
              </div>
              <div>
                <div class="dp-label">Mã WBS mới</div>
                <input id="ntWbs" type="text" required class="edit-field tabular-nums" placeholder="VD: 3.5" />
              </div>
            </div>
            <div>
              <div class="dp-label">Tên hạng mục (Động từ + Đối tượng)</div>
              <textarea id="ntName" rows="2" required class="edit-field" placeholder="VD: Rà soát biểu mẫu đơn giá chuẩn"></textarea>
            </div>
            <div class="dp-grid">
              <div>
                <div class="dp-label">PIC (Chủ trì)</div>
                <input id="ntPic" type="text" class="edit-field" placeholder="VD: Tiểu ban Số hóa" />
              </div>
              <div>
                <div class="dp-label">Phối hợp (Support_Units)</div>
                <input id="ntSupport" type="text" class="edit-field" placeholder="VD: Khối XD, Ban Thư ký" />
              </div>
            </div>
            <div>
              <div class="dp-label">Sản phẩm đầu ra (Deliverable)</div>
              <textarea id="ntDeliv" rows="2" class="edit-field"></textarea>
            </div>
            <div class="dp-grid">
              <div>
                <div class="dp-label">Ngày bắt đầu (T+x)</div>
                <input id="ntStart" type="number" min="1" max="120" class="edit-field tabular-nums" value="6" />
              </div>
              <div>
                <div class="dp-label">Ngày kết thúc (T+x)</div>
                <input id="ntEnd" type="number" min="1" max="120" class="edit-field tabular-nums" value="8" />
              </div>
            </div>
            <div class="dp-grid">
              <div>
                <div class="dp-label">Cấu phần chính</div>
                <select id="ntCauPhan" class="edit-field">
                  <option value="Quy trình" selected>Quy trình</option>
                  <option value="Dữ liệu">Dữ liệu</option>
                  <option value="Số hóa">Số hóa</option>
                </select>
              </div>
              ${buocSelectHtml('ntBuoc', '')}
              <div>
                <div class="dp-label">Mã Tiểu ban (MaTB)</div>
                <input id="ntMaTB" type="text" list="tbDatalistAdd" class="edit-field" placeholder="VD: TB-SH, TB-QT..." />
                <datalist id="tbDatalistAdd">
                  ${getKnownMaTBCodes().map(function (c) { return `<option value="${esc(c)}"></option>`; }).join('')}
                </datalist>
              </div>
            </div>
            <div class="dp-grid">
              <div>
                <div class="dp-label">Trạng thái tiến độ</div>
                <select id="ntTrangThai" class="edit-field">
                  ${(Core.TRANG_THAI_LIST || ['Chưa bắt đầu', 'Đang làm', 'Hoàn thành', 'Tạm dừng']).map(function (st) {
                    return `<option value="${esc(st)}">${esc(st)}</option>`;
                  }).join('')}
                </select>
              </div>
              <div>
                <div class="dp-label">% Hoàn thành (0–100)</div>
                <input id="ntPct" type="number" min="0" max="100" step="5" class="edit-field tabular-nums" value="0" />
              </div>
            </div>
            <div class="dp-grid">
              <div>
                <div class="dp-label">Mức ưu tiên</div>
                <select id="ntPriority" class="edit-field">
                  <option value="Đường găng">Đường găng</option>
                  <option value="Cao" selected>Cao</option>
                  <option value="Trung bình">Trung bình</option>
                  <option value="Dự kiến">Dự kiến</option>
                </select>
              </div>
              <div>
                <div class="dp-label">Phụ thuộc (WBS cách dấu phẩy)</div>
                <input id="ntDeps" type="text" class="edit-field tabular-nums" placeholder="VD: 2.3" />
              </div>
            </div>
            <div style="display:flex;justify-content:flex-end;gap:10px;margin-top:6px;">
              <button type="button" class="action-btn" id="btnCancelAddTask">Hủy</button>
              <button type="submit" class="action-btn primary">Thêm hạng mục</button>
            </div>
          </form>`;
        wireStatusPctSync(document.getElementById('ntTrangThai'), document.getElementById('ntPct'));
        document.getElementById('btnCancelAddTask').addEventListener('click', closeDrawer);
        document.getElementById('addTaskForm').addEventListener('submit', function (e) {
          e.preventDefault();
          const parentWbs = document.getElementById('ntParent').value;
          const newWbs = document.getElementById('ntWbs').value.trim();
          if (!newWbs || data.items.some(function (x) { return x.wbs === newWbs; })) {
            showToast('Mã WBS bị trùng hoặc trống. Vui lòng nhập mã khác.', true);
            return;
          }
          const parentObj = data.items.find(function (x) { return x.wbs === parentWbs; });
          const s = Math.max(1, parseInt(document.getElementById('ntStart').value, 10) || 1);
          const en = Math.max(s, parseInt(document.getElementById('ntEnd').value, 10) || s);
          const pri = document.getElementById('ntPriority').value;
          const ntCp = document.getElementById('ntCauPhan').value;
          const ntTb = document.getElementById('ntMaTB').value.trim();
          const ntSt = document.getElementById('ntTrangThai').value;
          const ntPct = Math.max(0, Math.min(100, Math.round(Number(document.getElementById('ntPct').value) || 0)));
          const newItem = {
            wbs: newWbs,
            parent: parentWbs,
            type: 'task',
            period: parentObj ? parentObj.period : 'Kế hoạch chính',
            name: document.getElementById('ntName').value.trim(),
            compartment: parentObj ? parentObj.compartment : 'Liên tiểu ban',
            layers: 'Nội bộ · Pháp lý · DVDC',
            start: s,
            end: en,
            startDateOverride: '',
            endDateOverride: '',
            autoRollup: false,
            mode: modeFromBuoc(document.getElementById('ntBuoc'), 'Song song'),
            priority: pri,
            styleType: pri === 'Dự kiến' ? 'Dự kiến' : 'Chính thức',
            showGateLine: false,
            deps: document.getElementById('ntDeps').value.split(/[,;]/).map(function (x) { return x.trim(); }).filter(Boolean),
            blocks: Core.DEFAULT_SIX_BLOCKS.slice(),
            milestone: '',
            pic: document.getElementById('ntPic').value.trim(),
            support: document.getElementById('ntSupport').value.trim(),
            deliverable: document.getElementById('ntDeliv').value.trim(),
            notes: '',
            cauPhan: ntCp || 'Quy trình',
            maTB: ntTb,
            trangThai: ntSt || 'Chưa bắt đầu',
            pct: ntPct,
            maXN: '',
          };
          if (ntPct > 0 || ntSt !== 'Chưa bắt đầu') state.hasProgressEdits = true;
          let insertIdx = data.items.length;
          for (let i = data.items.length - 1; i >= 0; i--) {
            if (data.items[i].parent === parentWbs || data.items[i].wbs === parentWbs) {
              insertIdx = i + 1;
              break;
            }
          }
          data.items.splice(insertIdx, 0, newItem);
          if (state.sourceMode === 'live') switchToOfflineMode('Chỉnh sửa cục bộ');
          closeDrawer();
          showToast(`Đã thêm hạng mục ${newWbs}`);
        });
        return;
      }

      // Task / Phase Inspector
      const item = data.items.find(function (x) { return x.wbs === state.selectedWbs; });
      if (!item) return;

      document.getElementById('dpCrumb').textContent = `${item.period} · ${item.type === 'phase' ? 'Nhóm ' + item.wbs : 'WBS ' + item.wbs}`;
      document.getElementById('dpTitle').textContent = item.name;

      const rowWarns = state.rowWarningsMap.get(item.wbs) || [];
      const upstream = (item.validDeps || []).map(function (w) {
        return data.items.find(function (x) { return x.wbs === w; });
      }).filter(Boolean);
      const downstream = data.items.filter(function (x) { return (x.validDeps || []).indexOf(item.wbs) >= 0; });

      if (state.drawerMode === 'view') {
        const effSt = item.effTrangThai || item.trangThai || 'Chưa bắt đầu';
        const effPctNum = Math.max(0, Math.min(100, Math.round(Number(item.effPct != null ? item.effPct : item.pct) || 0)));
        const statusSummary = `<div class="dp-section dp-grid">
            <div class="dp-card"><div class="dp-label">Tiến độ hiện tại${item.type === 'phase' || item.hasChildren ? ' (Tổng hợp)' : ''}</div><div class="dp-val">${esc(effSt)} · ${effPctNum}%</div></div>
            <div class="dp-card"><div class="dp-label">Cấu phần / Tiểu ban</div><div class="dp-val">${esc(item.cauPhan || '—')}${item.maTB ? ' · ' + esc(item.maTB) : ''}${item.maXN ? ' · ' + esc(item.maXN) : ''}</div></div>
          </div>`;
        body.innerHTML = `
          <div style="display:flex;justify-content:flex-end;gap:8px;margin-bottom:14px;">
            ${item.type === 'phase' && !item.autoRollup ? '<button type="button" class="action-btn" id="btnRollupOne">Cuộn lại ngày cha theo con</button>' : ''}
            <button type="button" class="action-btn primary" id="btnToggleEdit">Chỉnh sửa nhanh</button>
          </div>
          ${rowWarns.length ? `<div class="dp-warn-box">${rowWarns.map(function (w) { return `<div>⚠ ${esc(w)}</div>`; }).join('')}</div>` : ''}
          <div class="dp-section dp-grid">
            <div class="dp-card"><div class="dp-label">Lịch trình thực tế</div><div class="dp-val tabular-nums">${esc(fmtRangeLong(item.effStart, item.effEnd))} · ${item.effEnd - item.effStart + 1} ngày</div></div>
            <div class="dp-card"><div class="dp-label">Ưu tiên / Kiểu</div><div class="dp-val">${esc(item.priority)} · ${esc(item.mode)}</div></div>
            <div class="dp-card"><div class="dp-label">Cấu phần</div><div class="dp-val">${esc(item.compartment || '—')}</div></div>
            <div class="dp-card"><div class="dp-label">Kiến trúc 3 lớp</div><div class="dp-val">${esc(item.layers || '—')}</div></div>
          </div>
          ${statusSummary}
          <div class="dp-section"><div class="dp-label">PIC (Chủ trì)</div><div class="dp-val">${esc(item.pic || '—')}</div></div>
          <div class="dp-section"><div class="dp-label">Phối hợp (Support_Units)</div><div class="dp-val">${esc(item.support || '—')}</div></div>
          <div class="dp-section"><div class="dp-label">Sản phẩm đầu ra (Deliverable)</div><div class="dp-val" style="color:#5C3A1E;">${esc(item.deliverable || '—')}</div></div>
          <div class="dp-section">
            <div class="dp-label">Block trọng tâm liên quan</div>
            <div style="display:flex;flex-wrap:wrap;gap:6px;margin-top:4px;">
              ${(item.blocks || []).map(function (b) { return `<span class="pill-tag high">${esc(b)}</span>`; }).join('') || '<span style="color:#7A7772;">—</span>'}
            </div>
          </div>
          ${item.milestone ? `<div class="dp-section"><div class="dp-label">Mốc cổng kiểm soát (Milestone)</div><div class="dp-val" style="color:#7A430D;">◆ ${esc(item.milestone)}</div></div>` : ''}
          <div class="dp-section"><div class="dp-label">Ghi chú đồng bộ &amp; Ràng buộc</div><div class="dp-val">${esc(item.notes || '—')}</div></div>
          <div class="dp-section">
            <div class="dp-label">Phụ thuộc đầu vào (Upstream)</div>
            <div>${upstream.length ? upstream.map(function (u) { return `<button type="button" class="dep-chip" data-jump="${esc(u.wbs)}">← ${esc(u.wbs)} · ${esc(u.name.slice(0, 38))}</button>`; }).join('') : '<span style="color:#7A7772;">Không có</span>'}</div>
          </div>
          <div class="dp-section">
            <div class="dp-label">Mở khóa đầu ra (Downstream)</div>
            <div>${downstream.length ? downstream.map(function (d) { return `<button type="button" class="dep-chip" data-jump="${esc(d.wbs)}">→ ${esc(d.wbs)} · ${esc(d.name.slice(0, 38))}</button>`; }).join('') : '<span style="color:#7A7772;">Không có</span>'}</div>
          </div>`;

        document.getElementById('btnToggleEdit').addEventListener('click', function () {
          state.drawerMode = 'edit';
          renderDrawer();
        });
        const btnRollOne = document.getElementById('btnRollupOne');
        if (btnRollOne) {
          btnRollOne.addEventListener('click', function () {
            item.autoRollup = true;
            item.startDateOverride = '';
            item.endDateOverride = '';
            if (state.sourceMode === 'live') switchToOfflineMode('Chỉnh sửa cục bộ');
            renderAll();
            renderDrawer();
            showToast(`Đã cuộn lại ngày Nhóm ${item.wbs} theo các việc con`);
          });
        }
        body.querySelectorAll('[data-jump]').forEach(function (btn) {
          btn.addEventListener('click', function () { openDrawer(btn.dataset.jump); });
        });
      } else {
        const isRolledParent = item.type === 'phase' || Boolean(item.hasChildren);
        const curSt = String(isRolledParent ? (item.effTrangThai || item.trangThai || 'Chưa bắt đầu') : (item.trangThai || 'Chưa bắt đầu'));
        const curPct = Math.max(0, Math.min(100, Math.round(Number(isRolledParent ? (item.effPct != null ? item.effPct : item.pct) : item.pct) || 0)));
        const curCp = String(item.cauPhan || (item.type === 'phase' ? 'Chung' : 'Quy trình'));
        const cpOptions = item.type === 'phase'
          ? ['Chung', 'Quy trình', 'Dữ liệu', 'Số hóa']
          : ['Quy trình', 'Dữ liệu', 'Số hóa'];
        body.innerHTML = `
          <form id="quickEditForm" style="display:flex;flex-direction:column;gap:13px;">
            <div>
              <div class="dp-label">Tên hạng mục (Động từ + Đối tượng)</div>
              <textarea id="edName" rows="2" class="edit-field">${esc(item.name)}</textarea>
            </div>
            <div class="dp-grid">
              <div>
                <div class="dp-label">Cấu phần chính</div>
                <select id="edCauPhan" class="edit-field">
                  ${cpOptions.map(function (c) {
                    return `<option value="${esc(c)}" ${curCp === c ? 'selected' : ''}>${esc(c)}</option>`;
                  }).join('')}
                </select>
              </div>
              ${buocSelectHtml('edBuoc', item.mode)}
              <div>
                <div class="dp-label">Mã Tiểu ban (MaTB)</div>
                <input id="edMaTB" type="text" list="tbDatalistEdit" class="edit-field" value="${esc(item.maTB || '')}" placeholder="VD: TB-SH, TB-QT..." />
                <datalist id="tbDatalistEdit">
                  ${getKnownMaTBCodes().map(function (c) { return `<option value="${esc(c)}"></option>`; }).join('')}
                </datalist>
              </div>
            </div>
            <div class="dp-grid">
              <div>
                <div class="dp-label">Trạng thái tiến độ${isRolledParent ? ' (Tự cuộn từ việc con)' : ''}</div>
                <select id="edTrangThai" class="edit-field" ${isRolledParent ? 'disabled' : ''}>
                  ${(Core.TRANG_THAI_LIST || ['Chưa bắt đầu', 'Đang làm', 'Hoàn thành', 'Tạm dừng']).map(function (st) {
                    return `<option value="${esc(st)}" ${curSt === st ? 'selected' : ''}>${esc(st)}</option>`;
                  }).join('')}
                </select>
              </div>
              <div>
                <div class="dp-label">% Hoàn thành (0–100)</div>
                <input id="edPct" type="number" min="0" max="100" step="5" class="edit-field tabular-nums" value="${curPct}" ${isRolledParent ? 'readonly' : ''} />
              </div>
            </div>
            <div class="dp-grid">
              <div>
                <div class="dp-label">Báo cáo tuần</div>
                <select id="edBaoCao" class="edit-field">
                  <option value="" ${!item.baoCaoTuan ? 'selected' : ''}>— (chưa theo dõi)</option>
                  ${(Core.BAO_CAO_TUAN_LIST || ['Đã nhận', 'Chưa nhận được thông tin']).map(function (b) {
                    return `<option value="${esc(b)}" ${item.baoCaoTuan === b ? 'selected' : ''}>${esc(b)}</option>`;
                  }).join('')}
                </select>
              </div>
            </div>
            <div class="dp-grid">
              <div>
                <div class="dp-label">Ngày bắt đầu (T+x)</div>
                <input id="edStart" type="number" min="1" max="120" class="edit-field tabular-nums" value="${item.effStart}" />
              </div>
              <div>
                <div class="dp-label">Ngày kết thúc (T+x)</div>
                <input id="edEnd" type="number" min="1" max="120" class="edit-field tabular-nums" value="${item.effEnd}" />
              </div>
            </div>
            <div class="dp-grid">
              <div>
                <div class="dp-label">Gõ đè ngày dương lịch bắt đầu (tùy chọn)</div>
                <input id="edStartDate" type="date" class="edit-field tabular-nums" value="${esc(item.startDateOverride || '')}" />
              </div>
              <div>
                <div class="dp-label">Gõ đè ngày dương lịch kết thúc (tùy chọn)</div>
                <input id="edEndDate" type="date" class="edit-field tabular-nums" value="${esc(item.endDateOverride || '')}" />
              </div>
            </div>
            <div style="display:flex;justify-content:space-between;align-items:center;">
              <label style="display:inline-flex;align-items:center;gap:6px;font-size:12.5px;color:#5A5854;cursor:pointer;">
                <input id="edGateLine" type="checkbox" ${item.showGateLine ? 'checked' : ''} />
                Vẽ đường biên mốc dọc trên Gantt
              </label>
              <button type="button" class="ghost-btn" id="btnClearOverrides">Xóa ngày gõ đè</button>
            </div>
            <div>
              <div class="dp-label">Mức ưu tiên</div>
              <select id="edPriority" class="edit-field">
                <option value="Đường găng" ${item.priority === 'Đường găng' ? 'selected' : ''}>Đường găng</option>
                <option value="Cao" ${item.priority === 'Cao' ? 'selected' : ''}>Cao</option>
                <option value="Trung bình" ${item.priority === 'Trung bình' ? 'selected' : ''}>Trung bình</option>
                <option value="Dự kiến" ${item.priority === 'Dự kiến' ? 'selected' : ''}>Dự kiến</option>
                <option value="Đợt" ${item.priority === 'Đợt' ? 'selected' : ''}>Đợt</option>
              </select>
            </div>
            <div class="dp-grid">
              <div>
                <div class="dp-label">PIC (Chủ trì)</div>
                <input id="edPic" type="text" class="edit-field" value="${esc(item.pic)}" />
              </div>
              <div>
                <div class="dp-label">Phối hợp (Support_Units)</div>
                <input id="edSupport" type="text" class="edit-field" value="${esc(item.support)}" />
              </div>
            </div>
            <div>
              <div class="dp-label">Sản phẩm đầu ra (Deliverable)</div>
              <textarea id="edDeliv" rows="2" class="edit-field">${esc(item.deliverable)}</textarea>
            </div>
            <div>
              <div class="dp-label">Ghi chú đồng bộ</div>
              <textarea id="edNotes" rows="2" class="edit-field">${esc(item.notes)}</textarea>
            </div>
            <div style="display:flex;justify-content:space-between;align-items:center;margin-top:4px;">
              ${item.type === 'task' ? '<button type="button" class="action-btn" id="btnDeleteTask">Xóa hạng mục</button>' : '<span></span>'}
              <div style="display:flex;gap:10px;">
                <button type="button" class="action-btn" id="btnCancelEdit">Hủy</button>
                <button type="submit" class="action-btn primary">Lưu thay đổi</button>
              </div>
            </div>
          </form>`;
        if (!isRolledParent) {
          wireStatusPctSync(document.getElementById('edTrangThai'), document.getElementById('edPct'));
        }
        document.getElementById('btnCancelEdit').addEventListener('click', function () {
          state.drawerMode = 'view';
          renderDrawer();
        });
        const btnDelTask = document.getElementById('btnDeleteTask');
        if (btnDelTask) {
          btnDelTask.addEventListener('click', function () {
            data.items = data.items.filter(function (x) { return x.wbs !== item.wbs; });
            if (state.sourceMode === 'live') switchToOfflineMode('Chỉnh sửa cục bộ');
            closeDrawer();
            showToast(`Đã xóa hạng mục ${item.wbs}`);
          });
        }
        document.getElementById('btnClearOverrides').addEventListener('click', function () {
          document.getElementById('edStartDate').value = '';
          document.getElementById('edEndDate').value = '';
        });
        document.getElementById('quickEditForm').addEventListener('submit', function (e) {
          e.preventDefault();
          const newS = Math.max(1, parseInt(document.getElementById('edStart').value, 10) || item.effStart);
          const newE = Math.max(newS, parseInt(document.getElementById('edEnd').value, 10) || item.effEnd);
          const ovS = document.getElementById('edStartDate').value.trim();
          const ovE = document.getElementById('edEndDate').value.trim();

          if (item.type === 'phase' && (newS !== item.effStart || newE !== item.effEnd || ovS || ovE)) {
            item.autoRollup = false;
          }

          item.name = document.getElementById('edName').value.trim() || item.name;
          item.cauPhan = document.getElementById('edCauPhan').value;
          item.mode = modeFromBuoc(document.getElementById('edBuoc'), item.mode);
          item.maTB = document.getElementById('edMaTB').value.trim();
          const edBaoCao = document.getElementById('edBaoCao');
          if (edBaoCao) item.baoCaoTuan = edBaoCao.value;
          if (!isRolledParent) {
            const newSt = document.getElementById('edTrangThai').value;
            const newPct = Math.max(0, Math.min(100, Math.round(Number(document.getElementById('edPct').value) || 0)));
            if (newSt !== item.trangThai || newPct !== Number(item.pct || 0)) {
              state.hasProgressEdits = true;
            }
            item.trangThai = newSt;
            item.pct = newPct;
          }
          item.start = newS;
          item.end = newE;
          item.startDateOverride = ovS;
          item.endDateOverride = ovE;
          item.showGateLine = document.getElementById('edGateLine').checked;
          item.priority = document.getElementById('edPriority').value;
          item.styleType = item.priority === 'Dự kiến' ? 'Dự kiến' : 'Chính thức';
          item.pic = document.getElementById('edPic').value.trim();
          item.support = document.getElementById('edSupport').value.trim();
          item.deliverable = document.getElementById('edDeliv').value.trim();
          item.notes = document.getElementById('edNotes').value.trim();

          if (state.sourceMode === 'live') switchToOfflineMode('Chỉnh sửa cục bộ');
          state.drawerMode = 'view';
          renderAll();
          renderDrawer();
          showToast(`Đã cập nhật hạng mục ${item.wbs}`);
        });
      }
    }

    document.getElementById('btnCloseDrawer').addEventListener('click', closeDrawer);
    drawerBackdrop.addEventListener('click', closeDrawer);
    window.addEventListener('keydown', function (e) {
      if (e.key === 'Escape' && drawerPanel.classList.contains('open')) {
        closeDrawer();
      }
    });

    // ==================== 4. ACCORDION, WARNING BANNER, SCROLL SYNC & RESIZER ====================

    document.getElementById('meetingsAccordion').addEventListener('click', function (e) {
      const jumpBtn = e.target.closest('[data-jump-wbs]');
      if (jumpBtn) { openDrawer(jumpBtn.dataset.jumpWbs); return; }
      const editBtn = e.target.closest('[data-edit-meeting]');
      if (editBtn) { openMeetingDrawer(editBtn.dataset.editMeeting); return; }
      const trig = e.target.closest('[data-toggle-meeting]');
      if (trig) {
        const id = trig.dataset.toggleMeeting;
        if (state.openMeetingIds.has(id)) state.openMeetingIds.delete(id);
        else state.openMeetingIds.add(id);
        renderMeetingsAccordion();
        if (state.zoom === 'fit') renderAll();
      }
    });

    document.getElementById('btnExpandAllMeetings').addEventListener('click', function () {
      const allOpen = data.meetings.every(function (m) { return state.openMeetingIds.has(m.id); });
      if (allOpen) state.openMeetingIds.clear();
      else data.meetings.forEach(function (m) { state.openMeetingIds.add(m.id); });
      renderMeetingsAccordion();
    });

    document.getElementById('btnAddMeeting').addEventListener('click', function () { openMeetingDrawer(null); });

    document.getElementById('btnToggleWeeklyBar').addEventListener('click', function () {
      state.showWeeklyBar = !state.showWeeklyBar;
      try { localStorage.setItem('gantt.showWeekly', state.showWeeklyBar ? '1' : '0'); } catch (err) { /* bỏ qua */ }
      document.getElementById('weeklyBarToggleText').textContent = state.showWeeklyBar ? 'Ẩn lịch họp' : 'Hiện lịch họp';
      document.getElementById('weeklyBarToggleIcon').textContent = state.showWeeklyBar ? '▴' : '▾';
      renderMeetingsAccordion();
      if (state.zoom === 'fit') renderAll();
    });

    document.getElementById('kpiWarnPill').addEventListener('click', function () {
      state.warnListOpen = !state.warnListOpen;
      renderConfigUI();
    });
    document.getElementById('btnToggleWarnList').addEventListener('click', function () {
      state.warnListOpen = !state.warnListOpen;
      renderConfigUI();
    });
    document.getElementById('btnAutoRollupAll').addEventListener('click', function () {
      data.items.forEach(function (it) {
        if (it.type === 'phase') {
          it.autoRollup = true;
          it.startDateOverride = '';
          it.endDateOverride = '';
        }
      });
      renderAll();
      showToast('Đã tự động cuộn lại ngày cho tất cả các nhóm cha');
    });

    // 2-Way Vertical Scroll Sync
    let syncing = false;
    leftBody.addEventListener('scroll', function () {
      if (syncing) return;
      syncing = true;
      rightBody.scrollTop = leftBody.scrollTop;
      requestAnimationFrame(function () { syncing = false; });
    });
    rightBody.addEventListener('scroll', function () {
      if (syncing) return;
      syncing = true;
      leftBody.scrollTop = rightBody.scrollTop;
      requestAnimationFrame(function () { syncing = false; });
    });

    // Draggable Resizer (pointer capture: không "dính" chuột khi nhả ngoài cửa sổ; vẽ lại tối đa 1 lần/khung hình)
    let isResizing = false;
    let resizeRaf = 0;
    function maxLeftWidth() {
      const rect = splitContainer.getBoundingClientRect();
      const tableW = getActiveCols().reduce(function (s, c) { return s + c.width; }, 0) + 16;
      return Math.max(340, Math.min(rect.width - 320, tableW));
    }
    // Không để khung bảng rộng hơn bảng (tránh vùng trắng) và luôn chừa ≥320px cho timeline
    function clampLeftPane() {
      if (getComputedStyle(resizer).display === 'none') return;
      const w = leftPane.getBoundingClientRect().width;
      const maxW = maxLeftWidth();
      if (w > maxW + 1) leftPane.style.width = `${maxW}px`;
    }
    function startResize(e) {
      isResizing = true;
      if (e && e.cancelable) e.preventDefault();
      if (e && e.pointerId != null && resizer.setPointerCapture) {
        try { resizer.setPointerCapture(e.pointerId); } catch (err) { /* bỏ qua */ }
      }
      resizer.classList.add('active');
      document.body.style.cursor = 'col-resize';
      document.body.style.userSelect = 'none';
    }
    function doResize(clientX) {
      if (!isResizing) return;
      const rect = splitContainer.getBoundingClientRect();
      const newW = Math.max(340, Math.min(maxLeftWidth(), clientX - rect.left));
      leftPane.style.width = `${newW}px`;
      if (state.zoom === 'fit' && !resizeRaf) {
        resizeRaf = requestAnimationFrame(function () { resizeRaf = 0; renderAll(); });
      }
    }
    function stopResize() {
      if (!isResizing) return;
      isResizing = false;
      resizer.classList.remove('active');
      document.body.style.cursor = '';
      document.body.style.userSelect = '';
      if (state.zoom === 'fit') renderAll();
    }
    if (window.PointerEvent) {
      resizer.addEventListener('pointerdown', startResize);
      resizer.addEventListener('pointermove', function (e) { doResize(e.clientX); });
      resizer.addEventListener('pointerup', stopResize);
      resizer.addEventListener('pointercancel', stopResize);
      resizer.addEventListener('lostpointercapture', stopResize);
    } else {
      resizer.addEventListener('mousedown', startResize);
      window.addEventListener('mousemove', function (e) { doResize(e.clientX); });
      window.addEventListener('mouseup', stopResize);
    }
    window.addEventListener('blur', stopResize);
    window.addEventListener('resize', function () { clampLeftPane(); });

    // ==================== 5. TOOLBAR, TEXT ZOOM & DYNAMIC FILTERS ====================

    // Ô tìm kiếm: trình duyệt có thể tự điền URL/tài khoản đã lưu vào ô này khi người dùng bấm vào trang,
    // làm bảng rỗng. Bỏ qua giá trị có dạng URL (không ai tìm WBS bằng URL) và luôn có nút xóa nhanh.
    const searchEl = document.getElementById('searchInput');
    const searchClearBtn = document.getElementById('btnClearSearch');
    function looksAutofilled(v) { return /^\s*https?:\/\//i.test(v || ''); }
    function applySearch(v) {
      if (looksAutofilled(v)) { searchEl.value = ''; v = ''; }
      state.search = v || '';
      if (searchClearBtn) searchClearBtn.hidden = !state.search;
      renderAll();
    }
    searchEl.value = '';
    searchEl.addEventListener('input', function (e) { applySearch(e.target.value); });
    searchEl.addEventListener('change', function (e) { if (e.target.value !== state.search) applySearch(e.target.value); });
    if (searchClearBtn) searchClearBtn.addEventListener('click', function () { searchEl.value = ''; applySearch(''); searchEl.focus(); });

    // Bộ lọc gom trong popover: đếm số bộ lọc đang bật, nút xóa tất cả
    function updateFilterCount() {
      const el = document.getElementById('filterCount');
      if (!el) return;
      const n = ['picFilter', 'priority', 'cauPhanFilter', 'statusFilter'].filter(function (k) { return state[k] !== 'all'; }).length;
      el.textContent = String(n);
      el.hidden = !n;
    }
    function resetFilters() {
      state.search = ''; searchEl.value = ''; if (searchClearBtn) searchClearBtn.hidden = true;
      state.period = 'all'; state.picFilter = 'all'; state.priority = 'all'; state.cauPhanFilter = 'all'; state.statusFilter = 'all'; state.activeBlock = '';
      ['picFilterSelect', 'prioritySelect', 'cauPhanSelect', 'statusSelect'].forEach(function (id) { const el = document.getElementById(id); if (el) el.value = 'all'; });
      updateFilterCount();
      renderAll();
    }
    const resetBtnEl = document.getElementById('btnResetFilters');
    if (resetBtnEl) resetBtnEl.addEventListener('click', resetFilters);
    document.getElementById('leftBody').addEventListener('click', function (e) {
      if (e.target.closest('[data-reset-filters]')) { e.stopPropagation(); resetFilters(); }
    });
    ['picFilterSelect', 'prioritySelect', 'cauPhanSelect', 'statusSelect'].forEach(function (id) {
      const el = document.getElementById(id);
      if (el) el.addEventListener('change', function () { setTimeout(updateFilterCount, 0); });
    });
    // Đóng popover khi bấm ra ngoài hoặc nhấn Esc
    const pops = Array.prototype.slice.call(document.querySelectorAll('details.tb-pop'));
    document.addEventListener('click', function (e) {
      pops.forEach(function (d) { if (d.open && !d.contains(e.target)) d.open = false; });
    });
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') pops.forEach(function (d) { d.open = false; });
    });
    pops.forEach(function (d) {
      d.addEventListener('toggle', function () { if (d.open) pops.forEach(function (o) { if (o !== d) o.open = false; }); });
    });
    document.getElementById('periodSeg').addEventListener('click', function (e) {
      const btn = e.target.closest('.seg-btn');
      if (!btn) return;
      state.period = btn.dataset.period;
      renderAll();
    });
    document.getElementById('picFilterSelect').addEventListener('change', function (e) {
      state.picFilter = e.target.value;
      renderAll();
    });
    document.getElementById('prioritySelect').addEventListener('change', function (e) {
      state.priority = e.target.value;
      renderAll();
    });
    const cauPhanSelEl = document.getElementById('cauPhanSelect');
    if (cauPhanSelEl) {
      cauPhanSelEl.addEventListener('change', function (e) {
        state.cauPhanFilter = e.target.value;
        renderAll();
      });
    }
    const statusSelEl = document.getElementById('statusSelect');
    if (statusSelEl) {
      statusSelEl.addEventListener('change', function (e) {
        state.statusFilter = e.target.value;
        renderAll();
      });
    }
    const viewGroupSeg = document.getElementById('viewGroupSeg');
    if (viewGroupSeg) {
      viewGroupSeg.querySelectorAll('.seg-btn').forEach(function (b) { b.classList.toggle('active', b.dataset.group === state.viewGroup); });
      viewGroupSeg.addEventListener('click', function (e) {
        const btn = e.target.closest('.seg-btn');
        if (!btn || !btn.dataset.group) return;
        state.viewGroup = btn.dataset.group;
        try { localStorage.setItem('gantt.viewGroup', state.viewGroup); } catch (err) { /* bỏ qua */ }
        viewGroupSeg.querySelectorAll('.seg-btn').forEach(function (b) { b.classList.toggle('active', b === btn); });
        renderAll();
      });
    }

    document.getElementById('tableModeSeg').addEventListener('click', function (e) {
      const btn = e.target.closest('.seg-btn');
      if (!btn) return;
      state.tableMode = btn.dataset.mode;
      document.querySelectorAll('#tableModeSeg .seg-btn').forEach(function (b) { b.classList.toggle('active', b === btn); });
      leftPane.style.width = state.tableMode === 'full' ? '55%' : '38%';
      clampLeftPane();
      renderAll();
    });
    document.getElementById('zoomSeg').addEventListener('click', function (e) {
      const btn = e.target.closest('.seg-btn');
      if (!btn) return;
      state.zoom = btn.dataset.zoom;
      document.querySelectorAll('#zoomSeg .seg-btn').forEach(function (b) { b.classList.toggle('active', b === btn); });
      renderAll();
    });
    document.getElementById('timeScaleSeg').addEventListener('click', function (e) {
      const btn = e.target.closest('.seg-btn');
      if (!btn) return;
      state.timeScale = btn.dataset.scale;
      document.querySelectorAll('#timeScaleSeg .seg-btn').forEach(function (b) { b.classList.toggle('active', b === btn); });
      startDateInput.style.display = state.timeScale === 'calendar' ? 'inline-block' : 'none';
      renderAll();
    });
    startDateInput.addEventListener('change', function (e) {
      if (e.target.value) {
        data.config.Default_Start_Date = e.target.value;
        if (state.sourceMode === 'live') switchToOfflineMode('Chỉnh sửa cục bộ');
        renderAll();
      }
    });
    document.getElementById('weekendSelect').addEventListener('change', function (e) {
      data.config.Weekend_Code = Number(e.target.value) === Core.WEEKEND_SAT_SUN ? Core.WEEKEND_SAT_SUN : Core.WEEKEND_SUN_ONLY;
      if (state.sourceMode === 'live') switchToOfflineMode('Chỉnh sửa cục bộ');
      renderAll();
    });
    document.getElementById('depSelect').addEventListener('change', function (e) {
      state.depMode = e.target.value;
      renderAll();
    });

    function applyTextScale(pct) {
      state.textScale = Math.max(MIN_TEXT_SCALE, Math.min(MAX_TEXT_SCALE, pct));
      document.documentElement.style.setProperty('--text-scale', (state.textScale / 100).toFixed(2));
      document.getElementById('textScaleVal').textContent = `${state.textScale}%`;
    }
    document.getElementById('btnTextMinus').addEventListener('click', function () { applyTextScale(state.textScale - 5); });
    document.getElementById('btnTextPlus').addEventListener('click', function () { applyTextScale(state.textScale + 5); });
    document.getElementById('btnAddTask').addEventListener('click', openAddTaskDrawer);

    document.getElementById('blocksRibbon').addEventListener('click', function (e) {
      if (e.target.closest('#btnClearBlock')) {
        state.activeBlock = '';
        renderAll();
        return;
      }
      const pill = e.target.closest('.block-pill');
      if (pill) {
        const blk = pill.dataset.block;
        state.activeBlock = state.activeBlock === blk ? '' : blk;
        renderAll();
      }
    });

    // ==================== 6. LIVE GOOGLE SHEET & DUAL OFFLINE (.zip / .xlsx / .csv) ====================

    function downloadBlob(blob, filename) {
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
    }

    document.getElementById('btnExportExcel').addEventListener('click', async function () {
      try {
        const buf = await Xlsx.exportWorkbookBuffer(data, Core);
        const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        downloadBlob(blob, DEFAULT_XLSX_FILENAME);
        showToast('Đã xuất file Excel 5 sheet (.xlsx) kèm Summary_Dashboard & công thức');
      } catch (err) {
        const csv = Xlsx.exportCsvText(data, Core);
        downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8;' }), DEFAULT_CSV_FILENAME);
        showToast(`Xuất .xlsx gặp lỗi (${err.message}); đã tự chuyển sang xuất CSV UTF-8.`, true);
      }
    });

    const btnExportOfflineZip = document.getElementById('btnExportOfflineZip');
    if (btnExportOfflineZip) {
      btnExportOfflineZip.addEventListener('click', async function () {
        if (!Offline) {
          showToast('Không tìm thấy mô-đun đóng gói Offline (GanttOffline).', true);
          return;
        }
        const origLabel = btnExportOfflineZip.textContent;
        btnExportOfflineZip.disabled = true;
        btnExportOfflineZip.textContent = 'Đang đóng gói Offline…';
        try {
          const assets = await Offline.collectBrowserAssets();
          const pkg = await Offline.buildOfflinePackageZip(data, assets, Core, Xlsx, {
            xlsxFilename: DEFAULT_XLSX_FILENAME,
          });
          downloadBlob(new Blob([pkg.buffer], { type: 'application/zip' }), pkg.filename);
          showToast(`Đã xuất ${pkg.filename} (gồm HTML offline độc lập + Excel 5 sheet)`);
        } catch (err) {
          showToast(`Lỗi đóng gói Offline: ${err && err.message ? err.message : String(err)}`, true);
        } finally {
          btnExportOfflineZip.disabled = false;
          btnExportOfflineZip.textContent = origLabel;
        }
      });
    }

    let activeLoadPromise = null;

    function showSyncError(msg) {
      if (!syncErrorBox) return;
      if (msg) {
        syncErrorBox.textContent = msg;
        syncErrorBox.classList.add('show');
      } else {
        syncErrorBox.textContent = '';
        syncErrorBox.classList.remove('show');
      }
    }

    function closeSyncModal() {
      if (syncSheetModal) syncSheetModal.classList.remove('open');
      showSyncError('');
    }

    function openSyncModal(sourceLabel, initialError) {
      if (!syncSheetModal || !window.GanttSync || isStandalone || !sheetId) return;
      const phasesCount = data.items.filter(function (x) { return x.type === 'phase'; }).length;
      const tasksCount = data.items.filter(function (x) { return x.type === 'task'; }).length;
      const srcName = sourceLabel || state.pendingSyncLabel || 'dữ liệu hiện tại';
      if (syncSummaryBox) {
        syncSummaryBox.innerHTML =
          `<strong>Nguồn:</strong> ${esc(srcName)}<br>` +
          `<strong>Nội dung sẽ ghi vào Google Sheet:</strong> ${phasesCount} Nhóm · ${tasksCount} Việc · ${data.meetings.length} Lịch họp · ${data.blocksRef.length} Block trọng tâm.<br>` +
          `Sau khi lưu, toàn bộ <strong>Trang Tổng quan (Dashboard)</strong> và <strong>Biểu đồ Gantt</strong> sẽ đồng bộ dữ liệu mới ngay lập tức.`;
      }
      const effectiveUrl = state.webAppUrl || readSessionValue(SYNC_URL_SESSION);
      if (syncWebAppWrap && syncWebAppInput) {
        if (effectiveUrl && window.GanttSync.isValidWebAppUrl(effectiveUrl)) {
          syncWebAppWrap.style.display = 'none';
          syncWebAppInput.value = effectiveUrl;
        } else {
          syncWebAppWrap.style.display = 'block';
          syncWebAppInput.value = effectiveUrl || '';
        }
      }
      if (syncKeyInput) {
        syncKeyInput.value = readSessionValue(SYNC_KEY_SESSION);
      }
      const syncKeyWrap = document.getElementById('syncKeyWrap');
      if (syncKeyWrap) syncKeyWrap.style.display = state.demo ? 'none' : '';
      if (syncOverwriteStatus) syncOverwriteStatus.checked = Boolean(state.hasProgressEdits);
      if (initialError) {
        showSyncError(initialError);
      } else if (!effectiveUrl) {
        showSyncError('Google Sheet chưa có WEB_APP_URL trong P_TongQuan. Hãy dán link Ứng dụng web Apps Script (https://script.google.com/macros/s/.../exec) vào ô trên hoặc triển khai Web App rồi chạy "Cập nhật dashboard & Gantt ngay" trong Google Sheet.');
      } else {
        showSyncError('');
      }
      syncSheetModal.classList.add('open');
      if (syncKeyInput && !syncKeyInput.value && effectiveUrl) {
        setTimeout(function () { syncKeyInput.focus(); }, 30);
      }
    }

    async function syncDatasetToSheet(opts) {
      const webAppUrl = opts.webAppUrl;
      const syncKey = opts.syncKey;
      const overwriteStatus = Boolean(opts.overwriteStatus);
      const sourceLabel = opts.sourceLabel || state.pendingSyncLabel || '';
      const isAuto = Boolean(opts.isAuto);

      const res = await window.GanttSync.pushGanttToSheet({
        webAppUrl,
        syncKey,
        demo: state.demo,
        data,
        overwriteStatus,
      });
      state.hasProgressEdits = false;
      if (syncKey) {
        writeSessionValue(SYNC_KEY_SESSION, syncKey);
        state.hasAdminKey = true;
      }
      if (!state.webAppUrl) {
        state.webAppUrl = webAppUrl;
        writeSessionValue(SYNC_URL_SESSION, webAppUrl);
      }
      closeSyncModal();
      await loadFromPublicSheet(true);
      state.sourceMode = 'live';
      if (res.updatedAt) state.sourceLabel = res.updatedAt;
      state.pendingSyncLabel = '';
      renderModeUI();
      showToast(
        isAuto
          ? `Đã tự động đồng bộ ${res.items} hạng mục & ${res.meetings} lịch họp từ ${sourceLabel} lên Google Sheet — trang Quản lý tiến độ SCP đã cập nhật!`
          : `Đã đồng bộ ${res.items} hạng mục & ${res.meetings} lịch họp lên Google Sheet — trang Quản lý tiến độ SCP đã cập nhật!`
      );
      return res;
    }

    async function performSyncToSheet() {
      if (!window.GanttSync || !btnConfirmSyncSheet) return;
      const webAppUrl = (syncWebAppInput && syncWebAppInput.value.trim()) || state.webAppUrl || '';
      const syncKey = syncKeyInput ? syncKeyInput.value.trim() : '';
      const overwriteStatus = Boolean(syncOverwriteStatus && syncOverwriteStatus.checked);
      showSyncError('');

      const origText = btnConfirmSyncSheet.textContent;
      btnConfirmSyncSheet.disabled = true;
      btnConfirmSyncSheet.textContent = 'Đang đồng bộ lên Google Sheet…';
      try {
        await syncDatasetToSheet({
          webAppUrl,
          syncKey,
          overwriteStatus,
          sourceLabel: state.pendingSyncLabel,
          isAuto: false,
        });
      } catch (err) {
        showSyncError(err && err.message ? err.message : 'Không đồng bộ được lên Google Sheet.');
      } finally {
        btnConfirmSyncSheet.disabled = false;
        btnConfirmSyncSheet.textContent = origText;
      }
    }

    async function copyAdminBookmark() {
      if (!window.GanttSync || !sheetId) return;
      const key = (syncKeyInput && syncKeyInput.value.trim()) || readSessionValue(SYNC_KEY_SESSION);
      showSyncError('');
      try {
        const rootUrl = new URL('../?sheet=' + encodeURIComponent(sheetId), window.location.href).href;
        const bookmarkUrl = window.GanttSync.buildAdminBookmarkUrl(rootUrl, key);
        if (!navigator.clipboard || typeof navigator.clipboard.writeText !== 'function') {
          throw new Error('Trình duyệt không hỗ trợ tự sao chép Clipboard. Hãy lưu URL hiện tại kèm #key=<mã> làm Bookmark.');
        }
        await navigator.clipboard.writeText(bookmarkUrl);
        writeSessionValue(SYNC_KEY_SESSION, key);
        state.hasAdminKey = true;
        renderModeUI();
        showToast('Đã chép link Bookmark quản trị! Lưu vào thanh dấu trang riêng (không chia sẻ công khai) để tự đồng bộ không cần nhập mã.');
      } catch (err) {
        showSyncError(err && err.message ? err.message : 'Không tạo được link Bookmark quản trị.');
      }
    }

    async function handleExcelFile(file) {
      if (!file) return;
      try {
        let imported;
        if (/\.csv$/i.test(file.name)) {
          const text = await file.text();
          imported = Xlsx.importCsvText(text, Core);
        } else {
          const buf = await file.arrayBuffer();
          imported = await Xlsx.importWorkbookBuffer(buf, Core);
        }
        if (activeLoadPromise) {
          await activeLoadPromise;
        }
        applyDataset(imported);
        state.period = 'all';
        state.picFilter = 'all';
        state.cauPhanFilter = 'all';
        state.statusFilter = 'all';
        if (cauPhanSelEl) cauPhanSelEl.value = 'all';
        if (statusSelEl) statusSelEl.value = 'all';
        state.activeBlock = '';
        state.openMeetingIds.clear();
        state.hasProgressEdits = (imported.items || []).some(function (x) {
          return x.type === 'task' && ((Number(x.pct) || 0) > 0 || (x.trangThai && x.trangThai !== 'Chưa bắt đầu'));
        });
        const isLiveLinked = Boolean(sheetId && !isStandalone);
        switchToOfflineMode(isLiveLinked ? (file.name + ' (chưa lưu lên Sheet)') : file.name);
        state.pendingSyncLabel = file.name;
        renderAll(imported.importWarnings);
        if (isLiveLinked && window.GanttSync) {
          const savedKey = readSessionValue(SYNC_KEY_SESSION);
          const effectiveUrl = state.webAppUrl || readSessionValue(SYNC_URL_SESSION);
          if (savedKey && window.GanttSync.isValidWebAppUrl(effectiveUrl)) {
            state.sourceMode = 'loading';
            state.sourceLabel = 'Đang tự động đồng bộ ' + file.name + '…';
            renderModeUI();
            showToast(`Đã đọc ${data.items.length} hạng mục từ ${file.name} — đang tự động đồng bộ lên Google Sheet…`);
            try {
              await syncDatasetToSheet({
                webAppUrl: effectiveUrl,
                syncKey: savedKey,
                overwriteStatus: Boolean(state.hasProgressEdits),
                sourceLabel: file.name,
                isAuto: true,
              });
            } catch (syncErr) {
              const errMsg = syncErr && syncErr.message ? syncErr.message : 'Không tự động đồng bộ được lên Google Sheet.';
              if (/GANTT_SYNC_KEY|không chính xác/i.test(errMsg)) {
                writeSessionValue(SYNC_KEY_SESSION, '');
                state.hasAdminKey = false;
              }
              switchToOfflineMode(file.name + ' (lỗi đồng bộ)');
              state.pendingSyncLabel = file.name;
              showToast('Tự động đồng bộ thất bại: ' + errMsg, true);
              openSyncModal(file.name, errMsg);
            }
          } else {
            showToast(`Đã đọc ${data.items.length} hạng mục từ ${file.name} — xác nhận để đồng bộ lên Google Sheet.`);
            openSyncModal(file.name);
          }
        } else {
          showToast(`Đã nạp ${data.items.length} hạng mục & ${data.meetings.length} lịch họp từ ${file.name}`);
        }
      } catch (err) {
        showToast(err && err.message ? err.message : 'Lỗi đọc file Excel. Vui lòng kiểm tra định dạng .xlsx.', true);
      }
    }

    document.getElementById('btnImportExcel').addEventListener('click', function () { excelInput.click(); });
    excelInput.addEventListener('change', function (e) {
      if (e.target.files && e.target.files[0]) {
        handleExcelFile(e.target.files[0]);
      }
      excelInput.value = '';
    });

    function publicCsvUrl(tab) {
      if (isLocalCsv) {
        return '../dashboard/data/' + tab + '.csv?v=' + Date.now();
      }
      return 'https://docs.google.com/spreadsheets/d/' + encodeURIComponent(sheetId) +
        '/gviz/tq?tqx=out:csv&sheet=' + encodeURIComponent(tab) + '&t=' + Date.now();
    }

    async function fetchTabCsv(tab) {
      const res = await fetch(publicCsvUrl(tab), { cache: 'no-store' });
      if (!res.ok) throw new Error(`${tab}: HTTP ${res.status}`);
      return res.text();
    }

    async function loadFromPublicSheet(silent) {
      if (!sheetId && !isLocalCsv) return;
      if (!silent) {
        state.sourceMode = 'loading';
        state.sourceLabel = isLocalCsv ? 'Đang tải dữ liệu cục bộ…' : 'Đang tải Google Sheet…';
        state.loadError = '';
        renderModeUI();
      }
      try {
        const [tongQuanCsv, ganttCsv, meetingsCsv, blocksCsv, configCsv, tieuBanCsv] = await Promise.all([
          fetchTabCsv('P_TongQuan'),
          fetchTabCsv('P_Gantt_Database'),
          fetchTabCsv('P_Weekly_Meetings'),
          fetchTabCsv('P_Prioritized_Blocks_Ref'),
          fetchTabCsv('P_Config_Metadata'),
          fetchTabCsv('P_TieuBan').catch(function () { return ''; }),
        ]);
        const imported = Xlsx.importPublicSheetCsvs(
          { tongQuanCsv, ganttCsv, meetingsCsv, blocksCsv, configCsv },
          Core,
          { allowEmpty: !isLocalCsv }
        );
        if (tieuBanCsv) {
          const tbRows = parseCsvRowsSimple(tieuBanCsv);
          if (tbRows.length > 1) {
            const tbHdr = tbRows[0];
            const idxMa = tbHdr.indexOf('MaTB');
            const idxTen = tbHdr.indexOf('Ten');
            if (idxMa >= 0) {
              state.tieuBanList = tbRows.slice(1).map(function (r) {
                return { ma: String(r[idxMa] || '').trim(), ten: idxTen >= 0 ? String(r[idxTen] || '').trim() : '' };
              }).filter(function (x) { return x.ma; });
            }
          }
        }
        applyDataset(imported);
        state.hasProgressEdits = false;
        state.loadError = '';
        state.pendingSyncLabel = '';
        if (imported.webAppUrl) state.webAppUrl = imported.webAppUrl;
        state.demo = Boolean(imported.demo);
        if (window.Cong) window.Cong.trangCon('gantt', state.demo);
        if (isLocalCsv) {
          state.sourceMode = 'offline';
          state.sourceLabel = 'Dữ liệu đồng bộ · ' + (imported.updatedAt || 'cục bộ');
        } else {
          state.sourceMode = 'live';
          state.sourceLabel = imported.isEmpty
            ? (imported.updatedAt ? (imported.updatedAt + ' · Chưa có dữ liệu') : 'Chưa có dữ liệu')
            : (imported.updatedAt || 'Đã đồng bộ');
          if (!refreshTimer) {
            refreshTimer = setInterval(function () {
              if (state.sourceMode === 'live') loadFromPublicSheet(true);
            }, AUTO_REFRESH_MS);
          }
        }
        renderAll(imported.importWarnings);
        if (!silent) {
          if (imported.isEmpty) {
            showToast('Google Sheet hiện đang trống — bấm "Nạp .xlsx" hoặc kéo-thả file Excel để nạp kế hoạch mới.');
          } else {
            showToast(`Đã đồng bộ ${data.items.length} hạng mục & ${data.meetings.length} lịch họp từ ${isLocalCsv ? 'dữ liệu cục bộ' : 'Google Sheet'}`);
          }
        }
      } catch (err) {
        const msg = err && err.message ? err.message : String(err);
        state.sourceMode = 'offline';
        state.loadError = msg;
        state.sourceLabel = 'Lỗi tải Google Sheet';
        renderAll([{ wbs: '', type: 'load', msg: `Không tải được dữ liệu Google Sheet (${msg}). Kiểm tra chia sẻ file "Quản lý tiến độ SCP – Public" (Bất kỳ ai có đường liên kết – Người xem).` }]);
        if (!silent) {
          showToast(`Không tải được Google Sheet: ${msg}`, true);
        }
      }
    }

    if (btnBackToSheet) {
      btnBackToSheet.addEventListener('click', function () {
        loadFromPublicSheet(false);
      });
    }
    if (btnSyncToSheet) {
      btnSyncToSheet.addEventListener('click', function () {
        openSyncModal(state.pendingSyncLabel);
      });
    }
    if (btnCopyAdminBookmark) {
      btnCopyAdminBookmark.addEventListener('click', function () {
        copyAdminBookmark();
      });
    }
    if (btnConfirmSyncSheet) {
      btnConfirmSyncSheet.addEventListener('click', function () {
        performSyncToSheet();
      });
    }
    if (btnCancelSyncSheet) {
      btnCancelSyncSheet.addEventListener('click', function () {
        closeSyncModal();
        showToast('Đang xem tạm trên trình duyệt — bấm "↑ Lưu lên Google Sheet" khi muốn đồng bộ lên trang Quản lý tiến độ SCP.', true);
      });
    }
    if (btnCloseSyncModal) {
      btnCloseSyncModal.addEventListener('click', closeSyncModal);
    }
    if (syncSheetModal) {
      syncSheetModal.addEventListener('click', function (e) {
        if (e.target === syncSheetModal) closeSyncModal();
      });
    }
    if (syncKeyInput) {
      syncKeyInput.addEventListener('keydown', function (e) {
        if (e.key === 'Enter') {
          e.preventDefault();
          performSyncToSheet();
        }
      });
    }

    window.addEventListener('hashchange', function () {
      if (captureAdminHashKey()) {
        state.hasAdminKey = true;
        renderModeUI();
        showToast('Đã kích hoạt chế độ tự đồng bộ quản trị cho phiên này.');
      }
    });

    window.addEventListener('dragover', function (e) {
      e.preventDefault();
      dropOverlay.style.display = 'flex';
    });
    window.addEventListener('dragleave', function (e) {
      if (e.target === dropOverlay) dropOverlay.style.display = 'none';
    });
    window.addEventListener('drop', function (e) {
      e.preventDefault();
      dropOverlay.style.display = 'none';
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) {
        handleExcelFile(e.dataTransfer.files[0]);
      }
    });

    window.addEventListener('resize', function () {
      if (state.zoom === 'fit') renderAll();
    });

    // Startup hydration: standalone embedded snapshot -> live ?sheet=ID -> local ?src=local -> canonical v4 seed
    if (window.__GANTT_EMBEDDED_DATA__ && Array.isArray(window.__GANTT_EMBEDDED_DATA__.items)) {
      applyDataset(window.__GANTT_EMBEDDED_DATA__);
      state.sourceMode = 'offline';
      state.sourceLabel = window.__GANTT_EMBEDDED_DATA__.sourceLabel || 'Bản Offline';
      renderAll();
    } else if (sheetId || isLocalCsv) {
      renderAll();
      activeLoadPromise = loadFromPublicSheet(false).finally(function () { activeLoadPromise = null; });
    } else {
      state.sourceMode = 'offline';
      state.sourceLabel = 'Mẫu chuẩn v4';
      renderAll();
    }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', bootGanttApp);
  } else {
    bootGanttApp();
  }
})();
