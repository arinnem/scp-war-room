/**
 * SCP War Room — Browser-to-Google-Sheet Sync Client (UMD).
 * Sends Gantt datasets loaded from .xlsx or edited in /gantt/ to the deployed
 * Apps Script Web App doPost(e) endpoint using CORS-simple text/plain POST.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.GanttSync = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const WEB_APP_URL_RE = /^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec(?:\?[^\s]*)?$/;
  const SYNC_KEY_SESSION = 'scp_gantt_sync_key_session';

  function str(v, fallback) {
    if (v === undefined || v === null || v === '') return fallback === undefined ? '' : fallback;
    return String(v).trim();
  }

  function safeDecode(raw) {
    try {
      return decodeURIComponent(raw);
    } catch (err) {
      console.warn('Invalid percent-encoding in URL hash key:', err);
      return raw;
    }
  }

  function extractSyncKeyFromHash(hash) {
    const raw = String(hash == null ? '' : hash);
    if (!raw || raw === '#') return { syncKey: '', cleanedHash: '' };
    const body = raw.charAt(0) === '#' ? raw.slice(1) : raw;
    const parts = body.split('&');
    const kept = [];
    let syncKey = '';
    for (let i = 0; i < parts.length; i++) {
      const seg = parts[i];
      const match = /^(?:key|syncKey)=(.*)$/i.exec(seg);
      if (match) {
        const candidate = safeDecode(match[1]).trim();
        if (candidate) syncKey = candidate;
      } else if (seg !== '') {
        kept.push(seg);
      }
    }
    return {
      syncKey,
      cleanedHash: kept.length ? ('#' + kept.join('&')) : '',
    };
  }

  function captureSyncKeyFromLocation(loc, hist, storage) {
    if (!loc || !loc.hash) return { captured: false, syncKey: '', cleanedUrl: '' };
    const extracted = extractSyncKeyFromHash(loc.hash);
    if (!extracted.syncKey) return { captured: false, syncKey: '', cleanedUrl: '' };
    if (storage && typeof storage.setItem === 'function') {
      try {
        storage.setItem(SYNC_KEY_SESSION, extracted.syncKey);
      } catch (err) {
        console.warn('sessionStorage write unavailable while capturing bookmark key:', err);
      }
    }
    const cleanedUrl = String(loc.pathname || '') + String(loc.search || '') + extracted.cleanedHash;
    if (hist && typeof hist.replaceState === 'function') {
      try {
        hist.replaceState(null, '', cleanedUrl);
      } catch (err) {
        console.warn('history.replaceState unavailable while scrubbing bookmark key:', err);
      }
    }
    return {
      captured: true,
      syncKey: extracted.syncKey,
      cleanedUrl,
    };
  }

  function buildAdminBookmarkUrl(pageUrl, syncKey) {
    const key = str(syncKey);
    if (!key) {
      throw new Error('Vui lòng nhập Mã đồng bộ (GANTT_SYNC_KEY) trước khi tạo link Bookmark.');
    }
    let parsed;
    try {
      parsed = new URL(str(pageUrl));
    } catch (_err) {
      throw new Error('URL trang Quản lý tiến độ SCP không hợp lệ để tạo link Bookmark.');
    }
    if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') {
      throw new Error('URL trang Quản lý tiến độ SCP phải dùng giao thức https:// hoặc http://.');
    }
    parsed.hash = 'key=' + encodeURIComponent(key);
    return parsed.toString();
  }

  function isValidWebAppUrl(url) {
    return WEB_APP_URL_RE.test(str(url));
  }

  function buildSyncDataset(data, opts) {
    const src = data ? data : {};
    const options = opts ? opts : {};
    const rawItems = Array.isArray(src.items) ? src.items : [];
    if (!rawItems.length) {
      throw new Error('Không có hạng mục nào để đồng bộ lên Google Sheet.');
    }
    const cfg = src.config ? src.config : {};
    return {
      overwriteStatus: Boolean(options.overwriteStatus),
      config: {
        Project_Title: str(cfg.Project_Title),
        Project_Subtitle: str(cfg.Project_Subtitle),
        Default_Start_Date: str(cfg.Default_Start_Date, '2026-12-07'),
        Weekend_Code: Number(cfg.Weekend_Code) === 1 ? 1 : 11,
        Lead_Badge_Label: str(cfg.Lead_Badge_Label),
        Lead_Badge_Value: str(cfg.Lead_Badge_Value),
        Weekly_Heading: str(cfg.Weekly_Heading),
        Weekly_Summary_Goal: str(cfg.Weekly_Summary_Goal),
      },
      holidays: (Array.isArray(src.holidays) ? src.holidays : []).map(function (h) {
        return typeof h === 'string'
          ? { date: str(h), name: 'Ngày nghỉ lễ' }
          : { date: str(h && h.date), name: str(h && h.name, 'Ngày nghỉ lễ') };
      }).filter(function (h) { return Boolean(h.date); }),
      blocksRef: (Array.isArray(src.blocksRef) ? src.blocksRef : []).map(function (b) {
        return {
          Rank: str(b.Rank !== undefined ? b.Rank : b.rank),
          Block: str(b.Block !== undefined ? b.Block : b.block),
          Group_Tone: str(b.Group_Tone !== undefined ? b.Group_Tone : (b.Tone !== undefined ? b.Tone : b.tone), 'gold'),
          Owner: str(b.Owner !== undefined ? b.Owner : b.owner),
          Wave: str(b.Wave !== undefined ? b.Wave : b.wave),
          Steps: str(b.Steps !== undefined ? b.Steps : b.steps),
          Layers: str(b.Layers !== undefined ? b.Layers : b.layers),
        };
      }),
      meetings: (Array.isArray(src.meetings) ? src.meetings : []).map(function (m) {
        return {
          timeLabel: str(m.timeLabel),
          wbsLink: str(m.wbsLink),
          sessionTitle: str(m.sessionTitle),
          pic: str(m.pic),
          supportUnits: str(m.supportUnits),
          deliverableGoal: str(m.deliverableGoal),
          accent: str(m.accent, 'gold'),
          maHop: str(m.maHop),
          ngay: str(m.ngay),
          gioBatDau: str(m.gioBatDau),
          maTB: str(m.maTB),
          loai: str(m.loai, 'Họp'),
          diaDiem: str(m.diaDiem),
        };
      }),
      items: rawItems.map(function (it) {
        return {
          period: str(it.period),
          wbs: str(it.wbs),
          parent: str(it.parent),
          type: it.type === 'phase' ? 'phase' : 'task',
          name: str(it.name),
          pic: str(it.pic),
          support: str(it.support),
          deliverable: str(it.deliverable),
          blocks: Array.isArray(it.blocks) ? it.blocks.slice() : [],
          compartment: str(it.compartment),
          layers: str(it.layers),
          start: Number(it.start) || 1,
          end: Number(it.end) || 1,
          startDateOverride: str(it.startDateOverride),
          endDateOverride: str(it.endDateOverride),
          autoRollup: Boolean(it.autoRollup),
          mode: str(it.mode),
          priority: str(it.priority),
          deps: Array.isArray(it.deps) ? it.deps.slice() : [],
          milestone: str(it.milestone),
          showGateLine: Boolean(it.showGateLine),
          notes: str(it.notes),
          cauPhan: str(it.cauPhan),
          maTB: str(it.maTB),
          trangThai: str(it.trangThai),
          pct: it.pct === '' || it.pct == null ? '' : Number(it.pct),
          baoCaoTuan: str(it.baoCaoTuan),
        };
      }),
    };
  }

  async function pushGanttToSheet(params) {
    const p = params ? params : {};
    const url = str(p.webAppUrl);
    if (!isValidWebAppUrl(url)) {
      throw new Error('Web App URL không hợp lệ (phải có dạng https://script.google.com/macros/s/.../exec).');
    }
    const syncKey = str(p.syncKey);
    if (!syncKey && !p.demo) { // chế độ demo: máy chủ không đòi mã
      throw new Error('Vui lòng nhập Mã đồng bộ (GANTT_SYNC_KEY trong tab CauHinh của Google Sheet).');
    }
    const fetchFn = p.fetchImpl ? p.fetchImpl : (typeof fetch === 'function' ? fetch : null);
    if (!fetchFn) {
      throw new Error('Trình duyệt không hỗ trợ fetch để đồng bộ lên Google Sheet.');
    }
    const dataset = buildSyncDataset(p.data, { overwriteStatus: Boolean(p.overwriteStatus) });

    // Use text/plain so browsers skip CORS OPTIONS preflight (Google Apps Script does not serve doOptions)
    const res = await fetchFn(typeof Nguon === 'undefined' ? url : Nguon.webApp(url), {
      method: 'POST',
      redirect: 'follow',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ action: 'syncGantt', syncKey: syncKey, dataset: dataset }),
    });

    const rawText = await res.text();
    let body = null;
    try {
      body = JSON.parse(rawText);
    } catch (parseErr) {
      console.warn('Apps Script response is not valid JSON:', parseErr);
      body = null;
    }

    if (!res.ok) {
      throw new Error((body && body.error) ? body.error : ('Lỗi kết nối Apps Script Web App (HTTP ' + res.status + ').'));
    }
    if (!body || typeof body !== 'object') {
      throw new Error('Phản hồi từ Apps Script không phải JSON hợp lệ. Kiểm tra quyền triển khai Web App ("Ai có quyền truy cập: Bất kỳ ai").');
    }
    if (!body.ok) {
      throw new Error(body.error ? body.error : 'Đồng bộ lên Google Sheet thất bại.');
    }
    return {
      items: Number(body.items) || dataset.items.length,
      meetings: Number(body.meetings) || dataset.meetings.length,
      updatedAt: str(body.updatedAt),
    };
  }

  return {
    SYNC_KEY_SESSION,
    extractSyncKeyFromHash,
    captureSyncKeyFromLocation,
    buildAdminBookmarkUrl,
    isValidWebAppUrl,
    buildSyncDataset,
    pushGanttToSheet,
  };
});
