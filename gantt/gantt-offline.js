/**
 * SCP War Room — Dual Offline Package Builder (Standalone HTML + 5-sheet .xlsx in a .zip).
 * Runs in both Browser (window.GanttOffline) and Node CommonJS (module.exports).
 * Produces a 100% self-contained HTML file with embedded base64 SVN-Gilroy fonts & Sun Group logo
 * that opens via file:// with zero external network dependencies and supports further .xlsx import/re-export.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.GanttOffline = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const DEFAULT_XLSX_NAME = 'SCP_Gantt_MVPs_Resilient_Database-v4.xlsx';
  const FONT_PATHS = [
    '../dashboard/fonts/SVN-Gilroy-Regular.woff2',
    '../dashboard/fonts/SVN-Gilroy-Medium.woff2',
    '../dashboard/fonts/SVN-Gilroy-SemiBold.woff2',
    '../dashboard/fonts/SVN-Gilroy-Bold.woff2',
  ];
  const LOGO_PATH = '../dashboard/assets/sungroup.png';
  const FAVICON_PATH = '../dashboard/assets/favicon-32.png';

  function vnTodayStamp() {
    const d = new Date(Date.now() + 7 * 3600000);
    const y = d.getUTCFullYear();
    const m = String(d.getUTCMonth() + 1).padStart(2, '0');
    const day = String(d.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function escapeInlineScript(code) {
    return String(code).replace(/<\/(script)/gi, '<\\/$1');
  }

  function escapeJsonForScript(obj) {
    return JSON.stringify(obj)
      .replace(/</g, '\\u003c')
      .replace(/>/g, '\\u003e')
      .replace(/&/g, '\\u0026')
      .replace(/\u2028/g, '\\u2028')
      .replace(/\u2029/g, '\\u2029');
  }

  function replaceAllLiteral(str, search, replacement) {
    if (!search || str.indexOf(search) < 0) return str;
    return str.split(search).join(replacement);
  }

  function inlineFontUrls(cssText, fontsDataUri) {
    let out = String(cssText);
    const map = fontsDataUri || {};
    const keys = Object.keys(map);
    for (let i = 0; i < keys.length; i++) {
      const relPath = keys[i];
      const dataUri = map[relPath];
      if (!dataUri) continue;
      out = replaceAllLiteral(out, relPath, dataUri);
    }
    return out;
  }

  function buildStandaloneHtml(data, assets, core, opts) {
    const a = assets || {};
    const missing = [];
    if (!a.cssText || !String(a.cssText).trim()) missing.push('cssText');
    if (!a.coreJs || !String(a.coreJs).trim()) missing.push('coreJs');
    if (!a.xlsxJs || !String(a.xlsxJs).trim()) missing.push('xlsxJs');
    if (!a.offlineJs || !String(a.offlineJs).trim()) missing.push('offlineJs');
    if (!a.appJs || !String(a.appJs).trim()) missing.push('appJs');
    if (!a.bodyMarkup || !String(a.bodyMarkup).trim()) missing.push('bodyMarkup');
    if (missing.length) {
      throw new Error('Thiếu tài nguyên (assets/script) để tạo file HTML offline: ' + missing.join(', '));
    }

    const options = opts || {};
    const exportedAt = options.exportedAt || vnTodayStamp();
    const title = (data && data.config && data.config.Project_Title)
      ? data.config.Project_Title
      : 'Kế hoạch Triển khai Dự án SCP';

    const inlinedCss = inlineFontUrls(a.cssText, a.fontsDataUri);
    let markup = String(a.bodyMarkup);
    if (a.logoDataUri) {
      markup = replaceAllLiteral(markup, LOGO_PATH, a.logoDataUri);
      markup = replaceAllLiteral(markup, 'assets/sungroup.png', a.logoDataUri);
    }

    const seedPayload = {
      config: data.config,
      holidays: data.holidays,
      blocksRef: data.blocksRef,
      meetings: data.meetings,
      items: data.items,
      exportedAt,
      sourceLabel: options.sourceLabel || ('Bản Offline · ' + exportedAt),
    };

    const faviconTag = a.faviconDataUri
      ? `  <link rel="icon" id="ganttFavicon" href="${a.faviconDataUri}" />\n`
      : '';

    const openTag = '<script';
    const closeTag = '</' + 'script>';

    return '<!DOCTYPE html>\n' +
      '<html lang="vi">\n' +
      '<head>\n' +
      '  <meta charset="UTF-8" />\n' +
      '  <meta name="viewport" content="width=device-width, initial-scale=1.0" />\n' +
      '  <meta name="robots" content="noindex, nofollow" />\n' +
      `  <title>${core.esc(title)}</title>\n` +
      faviconTag +
      `  <style id="ganttStyles">\n${inlinedCss}\n  </style>\n` +
      '</head>\n' +
      '<body data-standalone="1">\n' +
      `${markup}\n` +
      `  ${openTag} id="ganttSeedData">window.__GANTT_EMBEDDED_DATA__ = ${escapeJsonForScript(seedPayload)};${closeTag}\n` +
      `  ${openTag} id="ganttCoreScript">\n${escapeInlineScript(a.coreJs)}\n  ${closeTag}\n` +
      `  ${openTag} id="ganttXlsxScript">\n${escapeInlineScript(a.xlsxJs)}\n  ${closeTag}\n` +
      `  ${openTag} id="ganttOfflineScript">\n${escapeInlineScript(a.offlineJs)}\n  ${closeTag}\n` +
      `  ${openTag} id="ganttAppScript">\n${escapeInlineScript(a.appJs)}\n  ${closeTag}\n` +
      '</body>\n' +
      '</html>\n';
  }

  async function buildOfflinePackageZip(data, assets, core, xlsxMod, opts) {
    if (!xlsxMod || typeof xlsxMod.exportWorkbookBuffer !== 'function' || typeof xlsxMod.zipFiles !== 'function') {
      throw new Error('Thiếu mô-đun GanttXlsx để đóng gói file offline (.zip).');
    }
    const options = opts || {};
    const dateStamp = options.dateStamp || vnTodayStamp();
    const htmlFilename = `SCP_Gantt_Offline_${dateStamp}.html`;
    const xlsxFilename = options.xlsxFilename || DEFAULT_XLSX_NAME;

    const htmlText = buildStandaloneHtml(data, assets, core, {
      exportedAt: dateStamp,
      sourceLabel: options.sourceLabel || ('Gói Offline · ' + dateStamp),
    });
    const xlsxBuf = await xlsxMod.exportWorkbookBuffer(data, core);

    const files = Object.create(null);
    files[htmlFilename] = htmlText;
    files[xlsxFilename] = new Uint8Array(xlsxBuf);
    const buffer = await xlsxMod.zipFiles(files);

    return {
      filename: `SCP_Gantt_Offline_${dateStamp}.zip`,
      htmlFilename,
      xlsxFilename,
      buffer,
    };
  }

  function extractCleanBodyMarkup(doc) {
    const clone = doc.body.cloneNode(true);
    // #homeLink trỏ về trang web, mở từ file offline sẽ là link hỏng
    clone.querySelectorAll('script, #homeLink').forEach(function (el) { el.remove(); });
    ['leftHeader', 'leftBody', 'ganttHeader', 'ganttGrid', 'meetingsAccordion', 'blocksLeft', 'periodSeg', 'warnList', 'dpBody'].forEach(function (id) {
      const el = clone.querySelector('#' + id);
      if (el) el.innerHTML = '';
    });
    const drawer = clone.querySelector('#drawerPanel');
    if (drawer) {
      drawer.classList.remove('open');
      drawer.setAttribute('aria-hidden', 'true');
    }
    const backdrop = clone.querySelector('#drawerBackdrop');
    if (backdrop) backdrop.style.display = 'none';
    const toast = clone.querySelector('#toast');
    if (toast) {
      toast.classList.remove('show', 'is-warn');
      toast.textContent = '';
    }
    const tip = clone.querySelector('#tooltip');
    if (tip) {
      tip.style.display = 'none';
      tip.innerHTML = '';
    }
    const overlay = clone.querySelector('#dropOverlay');
    if (overlay) overlay.style.display = 'none';
    const warnBanner = clone.querySelector('#warnBanner');
    if (warnBanner) warnBanner.classList.remove('show');
    const exportZipBtn = clone.querySelector('#btnExportOfflineZip');
    if (exportZipBtn) {
      exportZipBtn.removeAttribute('disabled');
      exportZipBtn.disabled = false;
      exportZipBtn.textContent = 'Xuất Offline (HTML + .xlsx)';
    }
    const backBtn = clone.querySelector('#btnBackToSheet');
    if (backBtn) backBtn.style.display = 'none';
    const syncBtn = clone.querySelector('#btnSyncToSheet');
    if (syncBtn) syncBtn.style.display = 'none';
    const syncModal = clone.querySelector('#syncSheetModal');
    if (syncModal) syncModal.classList.remove('open');
    const syncKeyInp = clone.querySelector('#syncKeyInput');
    if (syncKeyInp) syncKeyInp.setAttribute('value', '');
    const searchInp = clone.querySelector('#searchInput');
    if (searchInp) searchInp.setAttribute('value', '');
    return clone.innerHTML.trim();
  }

  function blobToDataUri(blob) {
    return new Promise(function (resolve, reject) {
      const reader = new FileReader();
      reader.onload = function () { resolve(String(reader.result || '')); };
      reader.onerror = function () { reject(new Error('Không mã hóa được tệp tài nguyên sang base64.')); };
      reader.readAsDataURL(blob);
    });
  }

  async function fetchTextAsset(url) {
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) throw new Error(`Không tải được ${url} (HTTP ${res.status})`);
    return res.text();
  }

  async function fetchDataUriAsset(url) {
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) throw new Error(`Không tải được ${url} (HTTP ${res.status})`);
    return blobToDataUri(await res.blob());
  }

  let cachedAssets = null;

  async function collectBrowserAssets() {
    if (typeof document === 'undefined') {
      throw new Error('collectBrowserAssets chỉ chạy trên trình duyệt.');
    }
    const bodyMarkup = extractCleanBodyMarkup(document);

    // Already inside a standalone exported HTML (works via file:// with zero network calls)
    const inlineStyle = document.getElementById('ganttStyles');
    const inlineCore = document.getElementById('ganttCoreScript');
    const inlineXlsx = document.getElementById('ganttXlsxScript');
    const inlineOffline = document.getElementById('ganttOfflineScript');
    const inlineApp = document.getElementById('ganttAppScript');
    if (inlineStyle && inlineCore && inlineXlsx && inlineOffline && inlineApp) {
      const logoImg = document.querySelector('.brand-logo');
      const favLink = document.getElementById('ganttFavicon') || document.querySelector('link[rel="icon"]');
      return {
        cssText: inlineStyle.textContent,
        coreJs: inlineCore.textContent,
        xlsxJs: inlineXlsx.textContent,
        offlineJs: inlineOffline.textContent,
        appJs: inlineApp.textContent,
        logoDataUri: logoImg ? logoImg.getAttribute('src') : '',
        faviconDataUri: favLink ? favLink.getAttribute('href') : '',
        fontsDataUri: {},
        bodyMarkup,
      };
    }

    if (cachedAssets) {
      return Object.assign({}, cachedAssets, { bodyMarkup });
    }

    const [cssText, coreJs, xlsxJs, offlineJs, appJs, logoDataUri, faviconDataUri] = await Promise.all([
      fetchTextAsset('gantt.css'),
      fetchTextAsset('gantt-core.js'),
      fetchTextAsset('gantt-xlsx.js'),
      fetchTextAsset('gantt-offline.js'),
      fetchTextAsset('gantt-app.js'),
      fetchDataUriAsset(LOGO_PATH),
      fetchDataUriAsset(FAVICON_PATH),
    ]);

    const fontsDataUri = Object.create(null);
    const fontUris = await Promise.all(FONT_PATHS.map(fetchDataUriAsset));
    for (let i = 0; i < FONT_PATHS.length; i++) {
      fontsDataUri[FONT_PATHS[i]] = fontUris[i];
    }

    cachedAssets = {
      cssText,
      coreJs,
      xlsxJs,
      offlineJs,
      appJs,
      logoDataUri,
      faviconDataUri,
      fontsDataUri,
    };
    return Object.assign({}, cachedAssets, { bodyMarkup });
  }

  return {
    DEFAULT_XLSX_NAME,
    FONT_PATHS,
    buildStandaloneHtml,
    buildOfflinePackageZip,
    collectBrowserAssets,
  };
});
