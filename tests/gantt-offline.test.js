// Tests for standalone Offline HTML + Offline Excel .zip bundle builder (TDD RED -> GREEN).
// Covers: GO-1 self-contained HTML with embedded SVN-Gilroy fonts, base64 logo, zero CDN URLs, XSS-safe JSON embedding;
// GO-2 unified offline .zip package containing BOTH standalone HTML + 5-sheet .xlsx matching edited data;
// GO-3 negative case rejecting missing required asset inputs loudly.
const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../gantt/gantt-core.js');
const Xlsx = require('../gantt/gantt-xlsx.js');
const Offline = require('../gantt/gantt-offline.js');

function sampleAssets() {
  return {
    cssText: '@font-face{font-family:"SVN-Gilroy";src:url("../dashboard/fonts/SVN-Gilroy-Regular.woff2") format("woff2");font-weight:400}\nbody{background:#fff;}',
    coreJs: 'window.GanttCore={};',
    xlsxJs: 'window.GanttXlsx={};',
    offlineJs: 'window.GanttOffline={};',
    appJs: '/* app */',
    logoDataUri: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
    faviconDataUri: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
    fontsDataUri: {
      '../dashboard/fonts/SVN-Gilroy-Regular.woff2': 'data:font/woff2;base64,d09GMgABAAAAAA==',
    },
    bodyMarkup: '<div class="sun-stripe"></div><header><img class="brand-logo" src="../dashboard/assets/sungroup.png" /></header>',
  };
}

test('GO-1 buildStandaloneHtml: embeds SVN-Gilroy fonts, base64 logo, zero external CDN URLs, and escapes </script> safely', () => {
  const data = Core.createDefaultData();
  data.config.Project_Title = 'Kế hoạch Offline </script><script>alert(1)</script> — SCP';
  Core.recomputeScheduleAndValidate(data);

  const html = Offline.buildStandaloneHtml(data, sampleAssets(), Core, { exportedAt: '2026-12-07' });

  assert.ok(html.startsWith('<!DOCTYPE html>'));
  assert.ok(html.includes('data:font/woff2;base64,d09GMgABAAAAAA=='), 'SVN-Gilroy font must be inlined as base64 data URI');
  assert.ok(!html.includes('../dashboard/fonts/SVN-Gilroy-Regular.woff2'), 'relative font path must be rewritten');
  assert.ok(!html.includes('../dashboard/assets/sungroup.png'), 'relative logo path must be replaced with base64 data URI');
  assert.ok(html.includes('data:image/png;base64,'));
  assert.ok(html.includes('window.__GANTT_EMBEDDED_DATA__'));
  assert.ok(!html.includes('</script><script>alert(1)'), 'embedded JSON must escape </script> sequences');
  assert.ok(!/https?:\/\/(?:cdn\.|fonts\.googleapis)/i.test(html), 'standalone offline HTML must have zero external CDN links');
});

test('GO-2 buildOfflinePackageZip: bundles BOTH standalone offline HTML and valid 5-sheet .xlsx together', async () => {
  const data = Core.createDefaultData();
  data.items[1].pic = 'Tiểu Ban G4 (Offline Test)';
  Core.recomputeScheduleAndValidate(data);

  const pkg = await Offline.buildOfflinePackageZip(data, sampleAssets(), Core, Xlsx, { dateStamp: '2026-12-07' });
  assert.equal(pkg.filename, 'SCP_Gantt_Offline_2026-12-07.zip');

  const unzip = await Xlsx.unzipRawEntries(pkg.buffer);
  const names = Object.keys(unzip).sort();
  assert.deepEqual(names, [
    'SCP_Gantt_MVPs_Resilient_Database-v4.xlsx',
    'SCP_Gantt_Offline_2026-12-07.html',
  ]);

  const htmlText = new TextDecoder('utf-8').decode(unzip['SCP_Gantt_Offline_2026-12-07.html']);
  assert.ok(htmlText.includes('Tiểu Ban G4 (Offline Test)'));
  assert.ok(htmlText.includes('data:font/woff2;base64,'));

  const xlsxBytes = unzip['SCP_Gantt_MVPs_Resilient_Database-v4.xlsx'];
  const imp = await Xlsx.importWorkbookBuffer(xlsxBytes, Core);
  assert.deepEqual(imp.sheetNames, [
    'Gantt_Database',
    'Weekly_Meetings',
    'Prioritized_Blocks_Ref',
    'Config_Metadata',
    'Summary_Dashboard',
  ]);
  assert.equal(imp.items[1].pic, 'Tiểu Ban G4 (Offline Test)');
});

test('GO-3 negative case: missing required assets throws loudly instead of emitting hollow HTML', () => {
  const data = Core.createDefaultData();
  assert.throws(() => Offline.buildStandaloneHtml(data, { cssText: '' }, Core), /thiếu|assets|script/i);
});
