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

test('NAV-2 gantt/index.html & gantt-app.js: back button (#homeLink) labels "← Tổng quan" and returns directly to ../dashboard/ with ?sheet= or ?src=local preserved', () => {
  const ganttHtml = fs.readFileSync(path.join(ROOT, 'gantt', 'index.html'), 'utf8');
  const homeMatch = ganttHtml.match(/<a[^>]*id="homeLink"[^>]*>([^<]+)<\/a>/);
  assert.ok(homeMatch, 'gantt/index.html must include #homeLink anchor');
  assert.match(homeMatch[0], /href="\.\.\/dashboard\/"/, '#homeLink default href must point to ../dashboard/');
  assert.match(homeMatch[1], /Tổng quan/i, '#homeLink label must indicate returning to Tổng quan');

  const appJs = fs.readFileSync(path.join(ROOT, 'gantt', 'gantt-app.js'), 'utf8');
  assert.match(appJs, /homeLink\.setAttribute\(\s*'href'\s*,\s*'\.\.\/dashboard\/\?sheet='\s*\+\s*encodeURIComponent\(sheetId\)/, 'gantt-app.js must wire #homeLink to ../dashboard/?sheet=<ID>');
  assert.match(appJs, /homeLink\.setAttribute\(\s*'href'\s*,\s*'\.\.\/dashboard\/\?src=local'\s*\)/, 'gantt-app.js must wire #homeLink to ../dashboard/?src=local in local CSV mode');

  // Standalone CSS must keep hiding .home-link in offline single-file HTML
  const css = fs.readFileSync(path.join(ROOT, 'gantt', 'gantt.css'), 'utf8');
  assert.match(css, /body\[data-standalone="1"\]\s+\.home-link[\s\S]*?\{[^}]*display:\s*none/i);
});

test('NAV-3 dashboard/index.html: Biểu đồ Gantt link propagates both ?sheet=<ID> and ?src=local cleanly', () => {
  const dashHtml = fs.readFileSync(path.join(ROOT, 'dashboard', 'index.html'), 'utf8');
  assert.match(dashHtml, /id="ganttLink"\s+href="\.\.\/gantt\/"/);
  assert.match(dashHtml, /\$\('ganttLink'\)\.setAttribute\('href',\s*'\.\.\/gantt\/\?sheet='\s*\+\s*encodeURIComponent\(SHEET_ID\)\)/);
  assert.match(dashHtml, /\$\('ganttLink'\)\.setAttribute\('href',\s*'\.\.\/gantt\/\?src=local'\)/);
});
