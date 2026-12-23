const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const ROOT = path.join(__dirname, '..');

function runIndexRedirect(search, hash = '') {
  const html = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8');
  const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/gi)].map((m) => m[1]);
  assert.ok(scripts.length >= 1, 'index.html must contain inline script');

  let replacedTo = null;
  const links = [
    { href: 'dashboard/', attrs: { href: 'dashboard/' } },
    { href: 'gantt/', attrs: { href: 'gantt/' } },
  ];
  const ctx = {
    URLSearchParams,
    encodeURIComponent,
    location: {
      search,
      hash,
      replace(url) { replacedTo = url; },
    },
    document: {
      querySelectorAll() {
        return links.map((l) => ({
          getAttribute(k) { return l.attrs[k]; },
          setAttribute(k, v) { l.attrs[k] = v; },
        }));
      },
    },
  };
  vm.createContext(ctx);
  for (const code of scripts) {
    vm.runInContext(code, ctx);
  }
  return { replacedTo, links: links.map((l) => l.attrs.href) };
}

test('NAV-1 root index.html: redirects ?sheet=<ID> directly to dashboard/?sheet=<ID> (Trang Tổng quan), preserves no-sheet portal and ?portal=1 override', () => {
  const r1 = runIndexRedirect('?sheet=1u1BT4W27PxRpWAlWRpuxB31bgOqze6ScySE_YNTT3ys');
  assert.equal(r1.replacedTo, 'dashboard/?sheet=1u1BT4W27PxRpWAlWRpuxB31bgOqze6ScySE_YNTT3ys');

  const r2 = runIndexRedirect('?sheet=SHEET_ABC_123', '#tongquan');
  assert.equal(r2.replacedTo, 'dashboard/?sheet=SHEET_ABC_123#tongquan');

  // Negative cases: no ?sheet= or explicit ?portal=1 must NOT redirect away from portal
  const rNoSheet = runIndexRedirect('');
  assert.equal(rNoSheet.replacedTo, null);

  const rPortal = runIndexRedirect('?sheet=SHEET_ABC_123&portal=1');
  assert.equal(rPortal.replacedTo, null);
  assert.deepEqual(rPortal.links, ['dashboard/?sheet=SHEET_ABC_123', 'gantt/?sheet=SHEET_ABC_123']);
});

test('NAV-2 gantt: #homeLink "← Về trang chính" is the first item of the header and returns to ../dashboard/ with ?sheet= or ?src=local preserved', () => {
  const ganttHtml = fs.readFileSync(path.join(ROOT, 'gantt', 'index.html'), 'utf8');
  assert.equal(ganttHtml.match(/id="homeLink"/g).length, 1);
  assert.match(ganttHtml, /<div class="header-main">\s*<a class="home-btn no-print" id="homeLink" href="\.\.\/dashboard\/"[^>]*>← Về trang chính<\/a>\s*<div class="brand-box">/);

  const appJs = fs.readFileSync(path.join(ROOT, 'gantt', 'gantt-app.js'), 'utf8');
  assert.match(appJs, /homeLink\.setAttribute\(\s*'href'\s*,\s*'\.\.\/dashboard\/\?sheet='\s*\+\s*encodeURIComponent\(sheetId\)/, 'gantt-app.js must wire #homeLink to ../dashboard/?sheet=<ID>');
  assert.match(appJs, /homeLink\.setAttribute\(\s*'href'\s*,\s*'\.\.\/dashboard\/\?src=local'\s*\)/, 'gantt-app.js must wire #homeLink to ../dashboard/?src=local in local CSV mode');

  // Bản offline (một file HTML) không có trang chính để về: gỡ khỏi markup, CSS ẩn thêm một lớp
  assert.match(fs.readFileSync(path.join(ROOT, 'gantt', 'gantt-offline.js'), 'utf8'), /querySelectorAll\('script, #homeLink'\)/);
  const css = fs.readFileSync(path.join(ROOT, 'gantt', 'gantt.css'), 'utf8');
  assert.match(css, /body\[data-standalone="1"\]\s+\.home-btn[\s\S]*?\{[^}]*display:\s*none/i);
});

test('NAV-2b report: #homeLink is the first item of #pres-bar, keeps ?sheet= / ?src=local, and is removed from print and the downloaded HTML', () => {
  const html = fs.readFileSync(path.join(ROOT, 'report', 'index.html'), 'utf8');
  assert.match(html, /<nav id="pres-bar"[^>]*>\s*<a class="pb-home" id="homeLink" href="\.\.\/dashboard\/"[^>]*>← Về trang chính<\/a>/);
  const js = fs.readFileSync(path.join(ROOT, 'report', 'report-app.js'), 'utf8');
  assert.match(js, /\$\('homeLink'\)\.setAttribute\('href', '\.\.\/dashboard\/\?sheet=' \+ encodeURIComponent\(sheetId\)\)/);
  assert.match(js, /\$\('homeLink'\)\.setAttribute\('href', '\.\.\/dashboard\/\?src=local'\)/);
  assert.match(js, /doc\.querySelectorAll\('[^']*#homeLink[^']*'\)\.forEach\(function \(n\) \{ n\.remove\(\)/);
  assert.match(fs.readFileSync(path.join(ROOT, 'report', 'report.css'), 'utf8'), /@media print \{[\s\S]*?#pres-bar \{ display: none !important; \}/);
});

test('NAV-3 dashboard/index.html: Biểu đồ Gantt link propagates both ?sheet=<ID> and ?src=local cleanly', () => {
  const dashHtml = fs.readFileSync(path.join(ROOT, 'dashboard', 'index.html'), 'utf8');
  assert.match(dashHtml, /id="ganttLink"\s+href="\.\.\/gantt\/"/);
  assert.match(dashHtml, /\$\('ganttLink'\)\.setAttribute\('href',\s*'\.\.\/gantt\/\?sheet='\s*\+\s*encodeURIComponent\(SHEET_ID\)\)/);
  assert.match(dashHtml, /\$\('ganttLink'\)\.setAttribute\('href',\s*'\.\.\/gantt\/\?src=local'\)/);
});

test('NAV-4 admin bookmark #key= flow: index.html forwards hash, dashboard & gantt capture/scrub key via GanttSync, and gantt exposes bookmark copy control', () => {
  // 1. Root index.html redirects ?sheet= while preserving #key=... for dashboard capture
  const rAdmin = runIndexRedirect('?sheet=SHEET_ADMIN_1', '#key=secret_hash_key');
  assert.equal(rAdmin.replacedTo, 'dashboard/?sheet=SHEET_ADMIN_1#key=secret_hash_key');

  // 2. dashboard/index.html loads ../gantt/gantt-sync.js and scrubs #key= BEFORE tab show()
  const dashHtml = fs.readFileSync(path.join(ROOT, 'dashboard', 'index.html'), 'utf8');
  assert.match(dashHtml, /<script\s+src="\.\.\/gantt\/gantt-sync\.js"><\/script>/, 'dashboard/index.html must load shared ../gantt/gantt-sync.js');
  const captureIdx = dashHtml.indexOf('captureSyncKeyFromLocation');
  const showIdx = dashHtml.indexOf("show(location.hash.slice(1) || 'tongquan')");
  assert.ok(captureIdx > 0, 'dashboard/index.html must call captureSyncKeyFromLocation');
  assert.ok(showIdx > captureIdx, 'dashboard/index.html must scrub #key= BEFORE routing initial tab hash');

  // 3. gantt/gantt-app.js captures #key= on boot and wires bookmark copy button in gantt/index.html
  const appJs = fs.readFileSync(path.join(ROOT, 'gantt', 'gantt-app.js'), 'utf8');
  assert.match(appJs, /captureSyncKeyFromLocation/, 'gantt-app.js must capture and scrub #key= from location hash on boot');
  assert.match(appJs, /buildAdminBookmarkUrl/, 'gantt-app.js must build private admin bookmark URL via GanttSync.buildAdminBookmarkUrl');

  const ganttHtml = fs.readFileSync(path.join(ROOT, 'gantt', 'index.html'), 'utf8');
  assert.match(ganttHtml, /id="btnCopyAdminBookmark"/, 'gantt/index.html sync modal must include #btnCopyAdminBookmark helper');
});

test('UI-1 dashboard/index.html: renders Phase progress section, CauPhan % progress & drilldown, TieuBan pctTB column, and excludes summary tasks from KPI double-counting', () => {
  const dashHtml = fs.readFileSync(path.join(ROOT, 'dashboard', 'index.html'), 'utf8');
  assert.match(dashHtml, /id="phases"/, 'dashboard/index.html must include #phases progress section');
  assert.match(dashHtml, /Is_Summary|isSummary/, 'dashboard/index.html must recognize summary tasks to avoid double-counting');
  assert.match(dashHtml, /data-cp=/, 'Ba cấu phần cards must support click-to-filter drilldown');
  assert.match(dashHtml, /pctTB/, 'Tiểu ban table must display pctTB progress');
});

test('UI-2 gantt/index.html & gantt-app.js: exposes CauPhan/status filters, header progress KPI, progress bar overlay, and quick-edit inputs for CauPhan, MaTB, TrangThai, and Pct_HoanThanh', () => {
  const ganttHtml = fs.readFileSync(path.join(ROOT, 'gantt', 'index.html'), 'utf8');
  assert.match(ganttHtml, /id="cauPhanSelect"/, 'gantt/index.html must include CauPhan filter dropdown');
  assert.match(ganttHtml, /id="statusSelect"/, 'gantt/index.html must include TrangThai filter dropdown');
  assert.match(ganttHtml, /id="kpiProgress"/, 'gantt/index.html must include header progress KPI pill');

  const appJs = fs.readFileSync(path.join(ROOT, 'gantt', 'gantt-app.js'), 'utf8');
  for (const fieldId of ['edCauPhan', 'edMaTB', 'edTrangThai', 'edPct', 'ntCauPhan', 'ntMaTB', 'ntTrangThai', 'ntPct']) {
    assert.ok(appJs.includes(fieldId), `gantt-app.js quick-edit/add form must include #${fieldId}`);
  }
  assert.match(appJs, /task-bar-prog/, 'gantt-app.js must render progress fill overlay inside Gantt bars');
});


