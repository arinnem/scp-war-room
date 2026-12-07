const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../gantt/gantt-core.js');
const Sync = require('../gantt/gantt-sync.js');

test('GS-1 buildSyncDataset: maps Gantt data into importGanttPayload contract and rejects empty items', () => {
  const data = Core.createDefaultData();
  const ds = Sync.buildSyncDataset(data, { overwriteStatus: true });

  assert.equal(ds.overwriteStatus, true);
  assert.equal(ds.config.Project_Title, data.config.Project_Title);
  assert.equal(ds.config.Default_Start_Date, data.config.Default_Start_Date);
  assert.equal(ds.config.Weekend_Code, data.config.Weekend_Code);
  assert.equal(ds.holidays.length, data.holidays.length);
  assert.equal(ds.blocksRef.length, data.blocksRef.length);
  assert.equal(ds.meetings.length, data.meetings.length);
  assert.equal(ds.items.length, data.items.length);
  assert.equal(ds.items[1].wbs, '1.1');
  assert.equal(ds.items[1].maTB, data.items[1].maTB);
  assert.equal(ds.meetings[0].maHop, data.meetings[0].maHop);

  // Negative case: empty items must fail loudly
  assert.throws(() => Sync.buildSyncDataset({ ...data, items: [] }), /hạng mục|trống/i);
});

test('GS-2 isValidWebAppUrl: accepts Google Apps Script exec URLs and rejects unsafe or malformed URLs', () => {
  assert.equal(Sync.isValidWebAppUrl('https://script.google.com/macros/s/AKfycbz12345_abc-DEF/exec'), true);
  assert.equal(Sync.isValidWebAppUrl('https://script.google.com/macros/s/AKfycbz12345_abc-DEF/exec?v=1'), true);
  assert.equal(Sync.isValidWebAppUrl('http://script.google.com/macros/s/AKfycbz123/exec'), false);
  assert.equal(Sync.isValidWebAppUrl('https://evil.example.com/macros/s/AKfycbz123/exec'), false);
  assert.equal(Sync.isValidWebAppUrl('javascript:alert(1)'), false);
  assert.equal(Sync.isValidWebAppUrl(''), false);
});

test('GS-3 & GS-4 pushGanttToSheet: posts CORS-simple text/plain payload and surfaces auth/server errors loudly', async () => {
  const data = Core.createDefaultData();
  const url = 'https://script.google.com/macros/s/AKfycbxTEST123456789/exec';
  const calls = [];
  const fakeFetchOk = async (target, init) => {
    calls.push({ target, init });
    return {
      ok: true,
      status: 200,
      async text() {
        return JSON.stringify({ ok: true, items: 16, meetings: 4, updatedAt: '16:10 Chủ nhật 06/12/2026' });
      },
    };
  };

  const res = await Sync.pushGanttToSheet({
    webAppUrl: url,
    syncKey: 'secret-key-123',
    data,
    overwriteStatus: false,
    fetchImpl: fakeFetchOk,
  });

  assert.equal(calls.length, 1);
  assert.equal(calls[0].target, url);
  assert.equal(calls[0].init.method, 'POST');
  // Must use text/plain to avoid CORS preflight OPTIONS failure on Google Apps Script Web Apps
  assert.equal(calls[0].init.headers['Content-Type'], 'text/plain;charset=utf-8');
  const sent = JSON.parse(calls[0].init.body);
  assert.equal(sent.action, 'syncGantt');
  assert.equal(sent.syncKey, 'secret-key-123');
  assert.equal(sent.dataset.items.length, 16);
  assert.equal(sent.dataset.overwriteStatus, false);
  assert.deepEqual(res, { items: 16, meetings: 4, updatedAt: '16:10 Chủ nhật 06/12/2026' });

  // Negative case 1: server rejects wrong sync key
  const fakeFetchBadKey = async () => ({
    ok: true,
    status: 200,
    async text() {
      return JSON.stringify({ ok: false, error: 'Mã đồng bộ (GANTT_SYNC_KEY) không chính xác.' });
    },
  });
  await assert.rejects(
    () => Sync.pushGanttToSheet({ webAppUrl: url, syncKey: 'wrong', data, fetchImpl: fakeFetchBadKey }),
    /GANTT_SYNC_KEY|không chính xác/i
  );

  // Negative case 2: missing syncKey or invalid URL must reject before network call
  await assert.rejects(
    () => Sync.pushGanttToSheet({ webAppUrl: url, syncKey: '   ', data, fetchImpl: fakeFetchOk }),
    /Mã đồng bộ/i
  );
  await assert.rejects(
    () => Sync.pushGanttToSheet({ webAppUrl: 'https://example.com/exec', syncKey: 'abc', data, fetchImpl: fakeFetchOk }),
    /Web App URL/i
  );
});

test('GS-5 extractSyncKeyFromHash: extracts key/syncKey from URL hash, preserves sibling fragments, and ignores unrelated hashes', () => {
  const cases = [
    { input: '#key=alpha9f01', syncKey: 'alpha9f01', cleanedHash: '' },
    { input: '#syncKey=beta_7788', syncKey: 'beta_7788', cleanedHash: '' },
    { input: '#lich&key=k%20with%2Bplus', syncKey: 'k with+plus', cleanedHash: '#lich' },
    { input: '#key=tok_99&dauviec', syncKey: 'tok_99', cleanedHash: '#dauviec' },
    // Negative cases: no key present or blank key
    { input: '', syncKey: '', cleanedHash: '' },
    { input: '#tongquan', syncKey: '', cleanedHash: '#tongquan' },
    { input: '#key=   ', syncKey: '', cleanedHash: '' },
    { input: '#tab=lich&other=1', syncKey: '', cleanedHash: '#tab=lich&other=1' },
  ];
  for (const tc of cases) {
    assert.deepEqual(Sync.extractSyncKeyFromHash(tc.input), {
      syncKey: tc.syncKey,
      cleanedHash: tc.cleanedHash,
    }, `Failed for input: ${tc.input}`);
  }
});

test('GS-6 captureSyncKeyFromLocation: persists hash key to sessionStorage and scrubs secret from browser address bar', () => {
  const store = new Map();
  const storage = {
    getItem(k) { return store.has(k) ? store.get(k) : null; },
    setItem(k, v) { store.set(k, String(v)); },
    removeItem(k) { store.delete(k); },
  };
  const replaced = [];
  const hist = {
    replaceState(_state, _title, url) { replaced.push(url); },
  };

  // Case 1: bare #key= on /gantt/
  const r1 = Sync.captureSyncKeyFromLocation(
    { pathname: '/scp-war-room/gantt/', search: '?sheet=SHEET_A', hash: '#key=my_secret_a1' },
    hist,
    storage
  );
  assert.deepEqual(r1, {
    captured: true,
    syncKey: 'my_secret_a1',
    cleanedUrl: '/scp-war-room/gantt/?sheet=SHEET_A',
  });
  assert.equal(store.get(Sync.SYNC_KEY_SESSION), 'my_secret_a1');
  assert.deepEqual(replaced, ['/scp-war-room/gantt/?sheet=SHEET_A']);

  // Case 2: combined tab hash + #key= on /dashboard/
  const r2 = Sync.captureSyncKeyFromLocation(
    { pathname: '/scp-war-room/dashboard/', search: '?sheet=SHEET_B', hash: '#lich&key=my_secret_b2' },
    hist,
    storage
  );
  assert.deepEqual(r2, {
    captured: true,
    syncKey: 'my_secret_b2',
    cleanedUrl: '/scp-war-room/dashboard/?sheet=SHEET_B#lich',
  });
  assert.equal(store.get(Sync.SYNC_KEY_SESSION), 'my_secret_b2');
  assert.equal(replaced[1], '/scp-war-room/dashboard/?sheet=SHEET_B#lich');

  // Negative case: unrelated hash must NOT touch sessionStorage or history
  const prevLen = replaced.length;
  const rNone = Sync.captureSyncKeyFromLocation(
    { pathname: '/scp-war-room/dashboard/', search: '?sheet=SHEET_B', hash: '#tongquan' },
    hist,
    storage
  );
  assert.deepEqual(rNone, { captured: false, syncKey: '', cleanedUrl: '' });
  assert.equal(replaced.length, prevLen);
  assert.equal(store.get(Sync.SYNC_KEY_SESSION), 'my_secret_b2');
});

test('GS-7 buildAdminBookmarkUrl: builds clean #key= bookmark URL and rejects invalid URLs or empty keys', () => {
  assert.equal(
    Sync.buildAdminBookmarkUrl('https://arinnem.github.io/scp-war-room/?sheet=S1#tongquan', 'k_alpha_1'),
    'https://arinnem.github.io/scp-war-room/?sheet=S1#key=k_alpha_1'
  );
  assert.equal(
    Sync.buildAdminBookmarkUrl('https://arinnem.github.io/scp-war-room/gantt/?sheet=S2', 'k+1/2'),
    'https://arinnem.github.io/scp-war-room/gantt/?sheet=S2#key=k%2B1%2F2'
  );

  // Negative cases
  assert.throws(() => Sync.buildAdminBookmarkUrl('https://arinnem.github.io/scp-war-room/?sheet=S1', '   '), /Mã đồng bộ/i);
  assert.throws(() => Sync.buildAdminBookmarkUrl('javascript:alert(1)', 'abc123'), /URL/i);
  assert.throws(() => Sync.buildAdminBookmarkUrl('file:///home/test.html', 'abc123'), /URL/i);
});

