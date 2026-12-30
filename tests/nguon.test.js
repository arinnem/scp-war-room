const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const Nguon = require('../dashboard/nguon.js');
const doc = (f) => fs.readFileSync(path.join(__dirname, '..', f), 'utf8');
const WEB = 'https://script.google.com/macros/s/AKfy_c-1/exec';

test('mặc định gọi thẳng Google (GitHub Pages không có máy chủ chuyển tiếp)', () => {
  assert.match(Nguon.bang('ID1', 'P_Lich'), /^https:\/\/docs\.google\.com\/spreadsheets\/d\/ID1\/gviz\/tq\?tqx=out:csv&sheet=P_Lich&t=\d+$/);
  assert.equal(Nguon.webApp(WEB), WEB);
});

test('bật chuyển tiếp: chỉ còn địa chỉ tương đối trên máy chủ', () => {
  assert.match(Nguon.bang('ID1', 'P_Lich', true), /^\.\.\/google\/bang\/ID1\?sheet=P_Lich&t=\d+$/);
  assert.equal(Nguon.webApp(WEB, true), '../google/web/AKfy_c-1');
  assert.equal(Nguon.webApp('https://example.com/x', true), 'https://example.com/x');
});

test('google-relay.sh tìm đúng dòng công tắc, và mọi trang nạp nguon.js, không tự ghép địa chỉ Google', () => {
  assert.ok(doc('dashboard/nguon.js').includes('var QUA_MAY_CHU = false;'));
  for (const f of ['dashboard/index.html', 'gantt/index.html', 'report/index.html']) assert.match(doc(f), /<script src="(\.\.\/dashboard\/)?nguon\.js">/, f);
  for (const f of ['dashboard/index.html', 'gantt/gantt-app.js', 'report/report-app.js']) assert.ok(!doc(f).includes('docs.google.com/spreadsheets'), f);
  assert.ok(!doc('report/index.html').includes('fonts.g'), 'report không được tải phông từ Google');
});
