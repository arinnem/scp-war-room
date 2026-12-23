/**
 * War Room – bảng "Cập nhật tiến độ" (mở ngay trong trang Tổng quan, không mở trang Google riêng).
 *  - Nhập trực tiếp: sửa từng đầu việc trên trang, phù hợp khi ít đầu việc.
 *  - Dùng Excel: tải phiếu điền sẵn, điền rồi nộp lại, phù hợp khi nhiều đầu việc.
 * Danh tính: link cá nhân trong email (#phieu=<mã>) hoặc Mã cập nhật tiểu ban. Mã được xóa khỏi thanh địa chỉ ngay khi đọc
 * và được ghi nhớ trên trình duyệt của máy này (localStorage) cho tới khi bấm Thoát. Nội dung đã nhập mà chưa lưu cũng được giữ
 * cùng chỗ, dưới dạng bản nháp. Gọi web app bằng POST text/plain (giống gantt-sync.js), không gửi cookie Google.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.CapNhat = factory();
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';
  var MA_RE = /^[0-9a-f]{32}$/;
  var PHIEN = 'scp_cap_nhat';
  var XONG_RE = /^Hoàn thành/;
  var COT = ['tt', 'pct', 'viec', 'buoc', 'ngay', 'rui', 'vuong', 'link'];

  /** '#phieu=<mã>' → { mo:true, u } · '#capnhat' → { mo:true, u:'' } · khác → null. */
  function docHash(hash) {
    var h = String(hash || '').replace(/^#/, '');
    if (h === 'capnhat') return { mo: true, u: '' };
    var m = /^phieu=(.*)$/.exec(h);
    if (!m) return null;
    var u = m[1].trim().toLowerCase();
    return { mo: true, u: MA_RE.test(u) ? u : '', sai: !MA_RE.test(u) };
  }
  /** Chỉ lấy ô người dùng đã đổi so với hệ thống; ô để trống = giữ nguyên. Không đổi gì → null. */
  function thayDoi(goc, nhap) {
    var o = { wbs: goc.wbs }, co = false;
    COT.forEach(function (k) {
      if (!nhap || nhap[k] === undefined) return;
      var moi = String(nhap[k]).trim(), cu = goc[k] == null ? '' : String(goc[k]).trim();
      if (moi === '' || moi === cu) return;
      o[k] = k === 'pct' ? Number(moi) : moi;
      co = true;
    });
    return co ? o : null;
  }
  /** Lỗi nhập của một dòng thay đổi ('' nếu hợp lệ). */
  function loiDong(o) {
    if (o.pct !== undefined && !(isFinite(o.pct) && o.pct >= 0 && o.pct <= 100)) return '% hoàn thành phải từ 0 đến 100.';
    if (o.link && !/^https?:\/\/\S+$/i.test(o.link)) return 'Link sản phẩm cần bắt đầu bằng http:// hoặc https://.';
    return '';
  }
  /**
   * Bản nháp đã giữ → phần còn dùng được với danh sách vừa tải: { nhap, moc, canh, mat }.
   * mat = mã đầu việc có trong nháp nhưng không còn trong danh sách. Dòng không khác hệ thống nữa thì bỏ.
   */
  function napNhap(rows, giu) {
    var o = { nhap: {}, moc: {}, canh: {}, mat: [] }, theo = {};
    giu = giu || {};
    rows.forEach(function (r) { theo[r.wbs] = r; });
    Object.keys(giu.nhap || {}).forEach(function (w) {
      if (!theo[w]) { o.mat.push(w); return; }
      if (!thayDoi(theo[w], giu.nhap[w])) return;
      o.nhap[w] = giu.nhap[w];
      if (Number(giu.moc && giu.moc[w])) o.moc[w] = Number(giu.moc[w]);
      if (giu.canh && giu.canh[w]) o.canh[w] = true;
    });
    return o;
  }
  /** Mã các dòng máy chủ không ghi vì đã có cập nhật mới hơn ('1.3.2: đã có cập nhật lúc …'). */
  function dongBiVuot(boQua) {
    return (boQua || []).map(function (x) { var m = /^(\S+): đã có cập nhật/.exec(x); return m ? m[1] : ''; }).filter(Boolean);
  }
  function dmy(s) { var p = String(s || '').split('-'); return p.length === 3 ? p[2] + '/' + p[1] + '/' + p[0] : (s || '—'); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }

  // ───────────── giao diện ─────────────
  var opt = { webUrl: '', onSaved: function () {} };
  var S = { u: '', k: '', d: null, ai: '', cach: '', nhap: {}, moc: {}, canh: {}, mo: {}, q: '', ban: false, tai: false, ds: [], biThoat: false };
  // ban = đang lưu/nộp · tai = đang tải danh sách · ds = các mã đã mở trên máy này · moc[wbs] = thời điểm mở danh sách khi bắt đầu sửa dòng đó
  // canh[wbs] = dòng chưa ghi được vì có cập nhật mới hơn · biThoat = tab khác đã thoát mã này trong lúc đang lưu
  var dlg = null, choMo = null, luot = 0, khoTam = null; // khoTam ≠ null: trình duyệt không cho lưu, chỉ giữ trong trang

  var CSS = '#cn{border:0;padding:0;margin:0 0 0 auto;width:min(760px,100vw);max-width:none;height:100dvh;max-height:none;background:var(--bg);color:var(--ink);font:inherit;box-shadow:-12px 0 40px rgba(16,32,48,.25)}' +
    '#cn::backdrop{background:rgba(16,32,48,.45)}#cn .cn-in{display:flex;flex-direction:column;height:100%}' +
    '#cn header{display:flex;justify-content:space-between;align-items:center;gap:12px;padding:16px 20px;background:var(--navy);color:#fff}#cn header h2{margin:0;font-size:18px;color:#fff}#cn header h2::before{display:none}' +
    '#cn .cn-x{border:1px solid rgba(255,255,255,.35);background:transparent;color:#fff;border-radius:999px;font:inherit;font-size:13px;padding:6px 14px;cursor:pointer}' +
    '#cn .cn-b{flex:1;overflow:auto;padding:16px 20px 24px}#cn .cn-c{background:#fff;border:1px solid var(--line);border-radius:12px;padding:14px 16px;margin-bottom:12px}' +
    '#cn label{display:block;font-size:12px;font-weight:600;color:var(--muted)}#cn input,#cn select,#cn textarea{display:block;width:100%;min-width:0;margin-top:4px;font:inherit;font-size:14px;font-weight:400;color:var(--ink);padding:9px 11px;border:1px solid #cfcabc;border-radius:9px;background:#fff}' +
    '#cn textarea{min-height:62px;resize:vertical}#cn input:disabled{background:#f1f3f5}' +
    '#cn :is(button,input,select,textarea,summary,a):focus-visible{outline:3px solid rgba(59,111,212,.55);outline-offset:1px}' +
    '#cn .cn-btn{font:inherit;font-weight:600;border-radius:10px;padding:11px 18px;border:1px solid #cfcabc;background:#fff;color:var(--ink);cursor:pointer}#cn .cn-btn.m{background:#1e7a4c;border-color:#1e7a4c;color:#fff}#cn .cn-btn:disabled{opacity:.55;cursor:default}' +
    '#cn .cn-2{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:12px}#cn .cn-way{text-align:left;font:inherit;padding:12px 14px;border-radius:12px;border:2px solid var(--line);background:#fff;color:var(--ink);cursor:pointer}#cn .cn-way b{display:block;font-size:15px}#cn .cn-way span{font-size:12px;color:var(--muted)}#cn .cn-way[aria-pressed=true]{border-color:var(--gold2);background:#fff9e8}' +
    '#cn details{background:#fff;border:1px solid var(--line);border-radius:12px;margin-bottom:8px}#cn details.sua{border-color:#1e7a4c}#cn summary{cursor:pointer;padding:12px 14px;display:flex;gap:10px;align-items:flex-start;justify-content:space-between;list-style:none}#cn summary::-webkit-details-marker{display:none}' +
    '#cn summary .t{font-weight:600}#cn summary .s{font-size:12px;color:var(--muted);margin-top:2px}#cn .cn-tag{flex:none;font-size:12px;font-weight:600;border-radius:999px;padding:3px 10px;background:#eef0f3;color:#3d4752}#cn details.sua .cn-tag{background:#e5f3eb;color:#1f6b42}' +
    '#cn .cn-f{display:grid;grid-template-columns:1fr 1fr;gap:10px 12px;padding:2px 14px 14px}#cn .cn-f .w{grid-column:1/-1}' +
    '#cn footer{margin:0;display:flex;align-items:center;justify-content:space-between;gap:12px;padding:12px 20px;background:#fff;border-top:1px solid var(--line);font-size:14px;color:var(--ink)}' +
    '#cn footer[hidden]{display:none}#cn .cn-m{border-left:4px solid #c98a00;background:#fff8e6;border-radius:8px;padding:10px 12px;margin-bottom:12px}#cn .cn-m.ok{border-color:#1e7a4c;background:#eaf6ef}#cn .cn-m.err{border-color:#b42318;background:#fdecea}#cn .cn-m ul{margin:6px 0 0 18px;padding:0}' +
    '#cn details:not(.sua) .cn-bo{display:none}#cn .cn-f .cn-m{margin:0}#cn .cn-act{display:flex;flex-wrap:wrap;gap:8px;margin-top:10px}#cn .cn-act .cn-btn{padding:8px 14px;font-size:13px;text-align:left}#cn .mu{font-size:13px;color:var(--muted)}@media(max-width:560px){#cn .cn-2,#cn .cn-f{grid-template-columns:1fr}#cn .cn-b{padding:12px}#cn footer{padding:10px 12px}}';

  function $(id) { return dlg.querySelector('#' + id); }
  function hopLe(x) { return !!x && (MA_RE.test(x.u) || MA_RE.test(x.k)); }
  /** { u, k: mã mở gần nhất; ds: [{ u, k, ma, ten, ai }]; nhap: { <mã TB/TV>: { nhap, moc, canh } } } */
  function docKho() {
    var p = khoTam;
    if (!p) {
      try {
        var cu = sessionStorage.getItem(PHIEN); // bản trước chỉ giữ theo tab: chuyển sang localStorage một lần
        if (cu !== null) { if (localStorage.getItem(PHIEN) === null) localStorage.setItem(PHIEN, cu); sessionStorage.removeItem(PHIEN); }
        p = JSON.parse(localStorage.getItem(PHIEN) || 'null');
      } catch (e) { p = null; }
    }
    p = p && typeof p === 'object' ? p : {};
    return { u: MA_RE.test(p.u) ? p.u : '', k: MA_RE.test(p.k) ? p.k : '', ds: Array.isArray(p.ds) ? p.ds.filter(hopLe) : [], nhap: p.nhap && typeof p.nhap === 'object' ? p.nhap : {} };
  }
  /** Đọc bản mới nhất rồi mới ghi, vì có thể nhiều tab cùng mở. */
  function ghiKho(sua) {
    var p = docKho(); sua(p); S.ds = p.ds;
    if (khoTam) { khoTam = p; return; }
    try {
      if (p.u || p.k || p.ds.length || Object.keys(p.nhap).length) localStorage.setItem(PHIEN, JSON.stringify(p));
      else localStorage.removeItem(PHIEN);
    } catch (e) { khoTam = p; }
  }
  function nhoPhien() { ghiKho(function (p) { p.u = S.u; p.k = S.k; }); }
  function nhoNhap() {
    if (!S.d) return;
    var g = napNhap(S.d.rows, S), co = Object.keys(g.nhap).length;
    ghiKho(function (p) { if (co) p.nhap[S.d.ma] = { nhap: g.nhap, moc: g.moc, canh: g.canh }; else delete p.nhap[S.d.ma]; });
  }
  /** Tab khác vừa thoát mã đang mở ở tab này → thoát theo. */
  function khoDoi(e) {
    if (e.key !== PHIEN && e.key !== null) return;
    var co = function (t) { try { return (JSON.parse(t || 'null') || {}).ds.some(cungMa); } catch (x) { return false; } };
    S.ds = docKho().ds;
    if ((S.u || S.k) && (e.key === null || (co(e.oldValue) && !co(e.newValue)))) {
      if (S.ban) { S.biThoat = true; return; }
      thoatTheo();
    } else if (dlg.open && !S.d && !S.tai && $('cnK') && !$('cnK').value) ve();
  }
  function thoatTheo() { S.biThoat = false; datMa(null); bao('Đã thoát ở một tab khác của trình duyệt.'); ve(); }

  /** Gọi web app bằng mã đang mở trong bảng này. */
  function goi(action, data, giay) { return goiVoi(S, action, data, giay); }
  /** Gọi web app bằng mã ai = { u | k }. Hết thời gian chờ → lỗi có hetGio = true (chưa biết máy chủ đã ghi hay chưa). */
  function goiVoi(ai, action, data, giay) {
    var ctl = new AbortController(), hen = setTimeout(function () { ctl.abort(); }, giay * 1000);
    var body = Object.assign({ action: action }, ai.u ? { u: ai.u } : (ai.k ? { k: ai.k } : {}), data || {});
    return fetch(opt.webUrl, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(body), credentials: 'omit', redirect: 'follow', signal: ctl.signal })
      .then(function (r) { return r.text(); })
      .then(function (t) {
        var j;
        try { j = JSON.parse(t); } catch (e) { throw new Error('Hệ thống chưa phản hồi đúng. Vui lòng thử lại sau ít phút.'); }
        if (!j.ok) throw new Error(j.error || 'Có lỗi, vui lòng thử lại.');
        return j;
      })
      .catch(function (e) {
        if (e.name === 'AbortError') { var x = new Error('Hệ thống phản hồi quá lâu.'); x.hetGio = true; throw x; }
        if (e instanceof TypeError) throw new Error('Không kết nối được tới hệ thống. Vui lòng kiểm tra mạng rồi thử lại.');
        throw e;
      }).finally(function () { clearTimeout(hen); });
  }

  function dung() {
    if (dlg) return;
    var st = document.createElement('style'); st.textContent = CSS; document.head.appendChild(st);
    dlg = document.createElement('dialog'); dlg.id = 'cn'; dlg.setAttribute('aria-labelledby', 'cnT');
    dlg.innerHTML = '<div class="cn-in"><header><h2 id="cnT">Cập nhật tiến độ</h2><button type="button" class="cn-x" id="cnX">Đóng</button></header>' +
      '<div class="cn-b"><div id="cnMsg" role="status" aria-live="polite"></div><div id="cnAi"></div><div id="cnWay"></div><div id="cnMain"></div></div><footer id="cnFt" hidden></footer></div>';
    document.body.appendChild(dlg);
    $('cnX').addEventListener('click', dong);
    dlg.addEventListener('cancel', function (e) { e.preventDefault(); dong(); });
    dlg.addEventListener('click', bam);
    dlg.addEventListener('input', go);
    dlg.addEventListener('change', go);
    dlg.addEventListener('toggle', function (e) { if (e.target.dataset && e.target.dataset.w) S.mo[e.target.dataset.w] = e.target.open; }, true);
    window.addEventListener('storage', khoDoi);
    window.addEventListener('beforeunload', function (e) { if (khoTam && dsSua().length) { e.preventDefault(); e.returnValue = ''; } });
  }
  function bao(html, loai) { $('cnMsg').innerHTML = html ? '<div class="cn-m ' + (loai || '') + '">' + html + '</div>' : ''; if (html) dlg.querySelector('.cn-b').scrollTop = 0; }
  function dsSua() { return !S.d ? [] : S.d.rows.map(function (r) { return thayDoi(r, S.nhap[r.wbs]); }).filter(Boolean); }
  function boSua() { return !dsSua().length || window.confirm('Có ' + dsSua().length + ' đầu việc đã sửa nhưng chưa lưu. Bỏ các thay đổi này?'); }
  /** Đang lưu/nộp thì chờ xong mới rời được. Nội dung chưa lưu đã nằm trong bản nháp; chỉ hỏi khi trình duyệt không cho lưu nháp. */
  function roiDuoc() {
    if (S.ban) { bao('Đang lưu, vui lòng chờ trong giây lát rồi bấm lại.'); return false; }
    return !khoTam || boSua();
  }
  function dong() { if (!roiDuoc()) return; if (khoTam) boNhap(); dlg.close(); }
  function boNhap() { S.nhap = {}; S.moc = {}; S.canh = {}; }
  function datMa(x) { luot++; S.tai = false; S.u = x && x.u || ''; S.k = x && x.k || ''; S.d = null; S.ai = ''; S.cach = ''; S.q = ''; boNhap(); }
  /** Bỏ danh sách đang mở (hoặc đang tải) và chuyển sang mã khác; không có mã → màn hình nhập mã. */
  function chuyen(x) {
    datMa(x); nhoPhien(); bao(''); ve();
    if (S.u || S.k) taiDanhSach();
  }
  /** Đổi tiểu ban / Hủy: về màn hình nhập mã nhưng chưa thoát, nên kho vẫn nhớ mã mở gần nhất; Đóng rồi mở lại sẽ vào lại tiểu ban đó. */
  function veNhapMa() { datMa(null); bao(''); ve(); }
  /** Thoát tiểu ban (hoặc link cá nhân) đang mở: xóa mã và bản nháp của riêng mục này. */
  function thoat() {
    if (S.ban) return roiDuoc();
    var n = dsSua().length, d = S.d;
    if (n && !window.confirm('Có ' + n + ' đầu việc đã nhập nhưng chưa lưu. Thoát sẽ xóa các nội dung này. Vẫn thoát?')) return;
    ghiKho(function (p) { p.ds = p.ds.filter(function (x) { return !cungMa(x); }); delete p.nhap[d.ma]; });
    chuyen(null);
    if (S.ds.length) bao('Đã thoát <b>' + esc(d.ma + ' – ' + d.ten) + '</b> trên máy này.', 'ok'); else dlg.close();
  }
  function thoatHet() {
    var n = Object.keys(docKho().nhap).length;
    if (n && !window.confirm('Có nội dung đã nhập nhưng chưa lưu ở ' + n + ' danh sách. Thoát tất cả sẽ xóa các nội dung này. Vẫn thoát?')) return;
    ghiKho(function (p) { p.ds = []; p.nhap = {}; });
    chuyen(null); dlg.close();
  }
  function cungMa(x) { return x.u === S.u && x.k === S.k; }

  function mo(u) {
    dung();
    if (u !== undefined && u !== S.u) datMa({ u: u });
    var p = docKho(); S.ds = p.ds;
    if (!S.u && !S.k) { S.u = p.u; S.k = p.u ? '' : p.k; }
    if (!dlg.open) dlg.showModal();
    bao(''); ve();
    if ((S.u || S.k) && !S.d && !S.tai) taiDanhSach();
  }
  function taiDanhSach(giuBao) {
    var n = ++luot; // đổi tiểu ban hoặc hủy trong lúc tải: bỏ kết quả của lượt cũ
    S.tai = true; S.d = null; ve();
    if (!giuBao) bao('');
    return goi('cnMo', {}, 60).then(function (r) {
      if (n !== luot) return;
      var kho = docKho(), g = napNhap(r.rows, kho.nhap[r.ma]), cu = kho.ds.filter(cungMa)[0], ai = S.ai || (cu && cu.ai) || '';
      S.d = r; S.nhap = g.nhap; S.moc = g.moc; S.canh = g.canh; S.mo = {};
      S.ai = r.nguoi.length === 1 ? r.nguoi[0].ma : (r.nguoi.some(function (x) { return x.ma === ai; }) ? ai : '');
      if (r.rows.length <= 3) r.rows.forEach(function (x) { S.mo[x.wbs] = true; });
      Object.keys(S.nhap).forEach(function (w) { S.mo[w] = true; });
      ghiKho(function (p) {
        p.u = S.u; p.k = S.k;
        p.ds = p.ds.filter(function (x) { return !cungMa(x) && x.ma !== r.ma; }).concat({ u: S.u, k: S.k, ma: r.ma, ten: r.ten, ai: S.ai });
      });
      Object.keys(S.nhap).forEach(function (w) { if (!S.moc[w]) S.moc[w] = r.moc; });
      nhoNhap();
      var con = Object.keys(S.nhap).length;
      if (!giuBao && (con || g.mat.length)) bao((con ? 'Còn <b>' + con + ' đầu việc đã nhập nhưng chưa lưu</b> từ lần trước. Vui lòng kiểm tra rồi bấm Lưu cập nhật.' : '') +
        (g.mat.length ? '<div>Đã bỏ nội dung chưa lưu của ' + esc(g.mat.join(', ')) + ' vì đầu việc không còn trong danh sách.</div>' : ''));
    }).catch(function (e) {
      if (n !== luot) return;
      if (/không hợp lệ|không đúng/.test(e.message)) {
        ghiKho(function (p) { // mã bị từ chối: quên mã này, lần sau mở lại tiểu ban dùng gần nhất còn lại
          p.ds = p.ds.filter(function (x) { return !cungMa(x); });
          var cuoi = p.ds[p.ds.length - 1] || {}; p.u = cuoi.u || ''; p.k = cuoi.k || '';
        });
        S.u = ''; S.k = '';
      }
      bao(esc(e.message), 'err');
    }).finally(function () { if (n === luot) { S.tai = false; ve(); } });
  }

  function ve() {
    var d = S.d;
    if (S.tai) { $('cnAi').innerHTML = '<div class="cn-c">Đang tải danh sách đầu việc…<div class="cn-act"><button type="button" class="cn-btn" data-a="doi">Hủy</button></div></div>'; $('cnWay').innerHTML = ''; $('cnMain').innerHTML = ''; $('cnFt').hidden = true; return; }
    $('cnAi').innerHTML = !d && (S.u || S.k) ? veChuaTai() : d
      ? '<div class="cn-c"><b>' + esc(d.ma + ' – ' + d.ten) + '</b> <span class="mu">· ' + d.rows.length + ' đầu việc đang mở · hạn ' + esc(d.han) + '</span>' +
        (d.loai === 'tieuban' ? '<label style="margin-top:10px">Người nộp<select id="cnNg">' + (d.nguoi.length > 1 ? '<option value="">Chọn tên của anh/chị…</option>' : '') +
          d.nguoi.map(function (n) { return '<option value="' + esc(n.ma) + '"' + (n.ma === S.ai ? ' selected' : '') + '>' + esc(n.ma + ' – ' + n.hoTen) + '</option>'; }).join('') + '</select></label>' : '') +
        '<div class="cn-act"><button type="button" class="cn-btn" data-a="doi">Đổi tiểu ban</button><button type="button" class="cn-btn" data-a="thoat">Thoát</button></div></div>'
      : '<div class="cn-c"><form id="cnF"><label>Mã cập nhật tiểu ban<input id="cnK" autocomplete="off" spellcheck="false" placeholder="Dán mã 32 ký tự trong email của Tổ Thư ký"></label>' +
        '<button class="cn-btn m" data-a="ma" type="submit" style="margin-top:10px">Mở danh sách đầu việc</button></form>' +
        (S.ds.length ? '<div style="margin-top:14px"><b>Đã mở trước đó</b><div class="cn-act">' + S.ds.map(function (x) { return '<button type="button" class="cn-btn" data-a="molai" data-m="' + esc(x.ma) + '">' + esc(x.ma + ' – ' + x.ten) + '</button>'; }).join('') +
          '<button type="button" class="cn-btn" data-a="thoathet">Thoát tất cả</button></div></div>' : '') +
        '<p class="mu" style="margin:10px 0 0">Cần mã để nhập trực tiếp và để tải, nộp phiếu Excel. Mở xong, anh/chị chọn <b>Nhập trực tiếp</b> hoặc <b>Dùng Excel</b>. Mã dành cho người báo cáo và Trưởng tiểu ban. Thành viên khác mở link cá nhân trong email hằng tuần để cập nhật đầu việc của mình.</p>' +
        '<p class="mu" style="margin:8px 0 0">Máy này ghi nhớ tiểu ban đã mở cho tới khi anh/chị bấm <b>Thoát</b>. Dùng máy chung thì nên bấm Thoát khi xong.</p></div>';
    var way = function (k, t, s) { return '<button type="button" class="cn-way" data-a="cach" data-k="' + k + '" aria-pressed="' + (S.cach === k) + '"><b>' + t + '</b><span>' + s + '</span></button>'; };
    if (!d) S.cach = '';
    else if (!S.cach) S.cach = 'nhap';
    $('cnWay').innerHTML = d ? '<div class="cn-2">' + way('nhap', 'Nhập trực tiếp', 'Khi có ít đầu việc cần cập nhật') + way('excel', 'Dùng Excel', 'Khi có nhiều đầu việc: tải phiếu, điền, nộp lại') + '</div>' : '';
    $('cnMain').innerHTML = !d ? '' : (S.cach === 'excel' ? veExcel() : veNhap());
    veChan();
  }
  /** Đã có mã nhưng chưa tải được danh sách (mất mạng, hệ thống chậm): vẫn đang đăng nhập, không hỏi lại mã. */
  function veChuaTai() {
    var x = S.ds.filter(cungMa)[0];
    return '<div class="cn-c"><b>' + (x ? esc(x.ma + ' – ' + x.ten) : 'Chưa tải được danh sách đầu việc') + '</b><p class="mu" style="margin:4px 0 0">' +
      (x ? 'Anh/chị vẫn đang đăng nhập, chỉ chưa tải được danh sách đầu việc. ' : '') + 'Không cần nhập lại mã, vui lòng bấm Thử lại.</p>' +
      '<div class="cn-act"><button type="button" class="cn-btn m" data-a="lai">Thử lại</button><button type="button" class="cn-btn" data-a="doi">Đổi tiểu ban</button></div></div>';
  }
  function veExcel() {
    return '<div class="cn-c"><b>Bước 1 · Tải phiếu Excel</b><p class="mu" style="margin:4px 0 10px">Phiếu đã điền sẵn đầu việc và thông tin hiện tại. Chỉ sửa các cột nền trắng rồi lưu.</p>' +
      '<button type="button" class="cn-btn" data-a="tai">Tải phiếu Excel</button></div>' +
      '<div class="cn-c"><label style="font-size:14px;color:var(--ink)">Bước 2 · Nộp phiếu đã điền<input type="file" id="cnFile" accept=".xlsx"></label>' +
      '<button type="button" class="cn-btn m" data-a="nop" style="margin-top:10px">Nộp phiếu</button></div>';
  }
  function chon(ds, v, giu) {
    return (ds.indexOf(v) < 0 ? '<option value="">' + giu + '</option>' : '') + ds.map(function (x) { return '<option' + (x === v ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join('');
  }
  function veDong(r) {
    var n = S.nhap[r.wbs] || {}, v = function (k) { return n[k] !== undefined ? n[k] : (r[k] == null ? '' : r[k]); }, sua = !!thayDoi(r, n), xong = XONG_RE.test(v('tt'));
    var o = function (k, nhan, html, w) { return '<label' + (w ? ' class="w"' : '') + '>' + nhan + html.replace('§', 'data-w="' + esc(r.wbs) + '" data-f="' + k + '"') + '</label>'; };
    return '<details data-w="' + esc(r.wbs) + '"' + (S.mo[r.wbs] ? ' open' : '') + (sua ? ' class="sua"' : '') + '><summary><span><span class="t">' + esc(r.wbs + ' · ' + r.ten) + '</span><div class="s">Hạn ' + esc(dmy(r.han)) + ' · ' + esc(r.ttCu) + '</div></span>' +
      '<span class="cn-tag">' + (sua ? 'Đã sửa' : (r.pct === '' || r.pct == null ? 0 : r.pct) + '%') + '</span></summary><div class="cn-f">' +
      (S.canh[r.wbs] ? '<div class="cn-m w">Đầu việc này đã có cập nhật mới hơn: ' + esc(r.ttCu) + ', ' + esc(r.pct || 0) + '%. Nội dung anh/chị nhập vẫn còn bên dưới và chưa được lưu. Kiểm tra lại, rồi bấm Lưu cập nhật để ghi đè hoặc Bỏ thay đổi.</div>' : '') +
      o('tt', 'Trạng thái', '<select §>' + chon(S.d.trangThai, v('tt'), 'Giữ nguyên: ' + esc(r.ttCu)) + '</select>') +
      o('pct', '% hoàn thành', '<input § type="number" min="0" max="100" step="1" inputmode="numeric" value="' + esc(xong ? 100 : v('pct')) + '"' + (xong ? ' disabled' : '') + '>') +
      o('viec', 'Việc đã làm trong tuần', '<textarea § maxlength="2000">' + esc(v('viec')) + '</textarea>', 1) +
      o('buoc', 'Bước tiếp theo', '<textarea § maxlength="2000">' + esc(v('buoc')) + '</textarea>', 1) +
      o('ngay', 'Ngày dự kiến xong', '<input § type="date" value="' + esc(v('ngay')) + '">') +
      o('rui', 'Mức rủi ro', '<select §>' + chon(S.d.ruiRo, v('rui'), 'Chưa chọn') + '</select>') +
      o('vuong', 'Vướng mắc / cần tiểu ban nào hỗ trợ', '<textarea § maxlength="2000">' + esc(v('vuong')) + '</textarea>', 1) +
      o('link', 'Link sản phẩm', '<input § type="url" maxlength="2000" placeholder="https://" value="' + esc(v('link')) + '">', 1) +
      '<div class="w cn-bo"><button type="button" class="cn-btn" data-a="bo" data-m="' + esc(r.wbs) + '" style="padding:8px 14px;font-size:13px">Bỏ thay đổi</button></div></div></details>';
  }
  function dsHien() {
    var q = S.q.trim().toLowerCase();
    return S.d.rows.filter(function (r) { return !q || (r.wbs + ' ' + r.ten).toLowerCase().indexOf(q) >= 0; });
  }
  function veNhap() {
    if (!S.d.rows.length) return '<div class="cn-c">Không có đầu việc nào đang mở.</div>';
    return (S.d.rows.length > 8 ? '<label style="margin-bottom:10px">Tìm đầu việc<input id="cnQ" type="search" placeholder="Mã hoặc tên đầu việc" value="' + esc(S.q) + '"></label>' : '') +
      '<p class="mu" style="margin:0 0 8px">Bấm vào đầu việc để sửa. Ô để trống được giữ nguyên như trên hệ thống.</p><div id="cnDs">' + dsHien().map(veDong).join('') + '</div>';
  }
  function veChan() {
    var f = $('cnFt'), n = dsSua().length;
    f.hidden = !(S.d && S.cach === 'nhap' && S.d.rows.length);
    if (f.hidden) return;
    // Sửa tại chỗ, không dựng lại nút: rời ô nhập phát sinh "change" giữa lúc nhấn và thả chuột, dựng lại nút sẽ làm mất cú bấm Lưu.
    if (!f.firstChild) f.innerHTML = '<span></span><button type="button" class="cn-btn m" data-a="luu"></button>';
    f.firstChild.textContent = n ? 'Đã sửa ' + n + ' đầu việc, chưa lưu' : 'Chưa sửa đầu việc nào';
    f.lastChild.disabled = !n || S.ban;
    f.lastChild.textContent = S.ban ? 'Đang lưu…' : 'Lưu cập nhật';
  }

  function go(e) {
    var t = e.target;
    if (t.id === 'cnNg') { S.ai = t.value; ghiKho(function (p) { p.ds.filter(cungMa).forEach(function (x) { x.ai = S.ai; }); }); return; }
    if (t.id === 'cnQ') { S.q = t.value; $('cnDs').innerHTML = dsHien().map(veDong).join(''); return; }
    var w = t.dataset && t.dataset.w, k = t.dataset && t.dataset.f;
    if (!w || !k) return;
    var n = S.nhap[w] = S.nhap[w] || {}, r = S.d.rows.filter(function (x) { return x.wbs === w; })[0], dt = t.closest('details');
    n[k] = t.value;
    if (k === 'tt') { // Hoàn thành ⇔ 100%
      var p = dt.querySelector('[data-f=pct]'), xong = XONG_RE.test(t.value);
      if (xong) { n.pct = '100'; p.value = 100; } else if (p.disabled) { delete n.pct; p.value = r.pct == null ? '' : r.pct; }
      p.disabled = xong;
    }
    var sua = !!thayDoi(r, n);
    if (!sua) { delete S.moc[w]; delete S.canh[w]; } else if (!S.moc[w]) S.moc[w] = S.d.moc;
    nhoNhap();
    dt.classList.toggle('sua', sua);
    dt.querySelector('.cn-tag').textContent = sua ? 'Đã sửa' : (r.pct || 0) + '%';
    veChan();
  }
  function bam(e) {
    var b = e.target.closest('[data-a]'); if (!b || b.disabled) return;
    var a = b.dataset.a;
    if (a === 'ma') {
      e.preventDefault();
      var v = $('cnK').value.trim().toLowerCase();
      if (!MA_RE.test(v)) return bao('Mã gồm 32 ký tự (chữ a–f và số). Vui lòng chép lại mã trong email.', 'err');
      chuyen({ k: v });
    }
    else if (a === 'lai') { if (roiDuoc()) taiDanhSach(); }
    else if (a === 'doi') { if (roiDuoc()) veNhapMa(); }
    else if (a === 'molai') chuyen(S.ds.filter(function (x) { return x.ma === b.dataset.m; })[0]);
    else if (a === 'thoat') thoat();
    else if (a === 'thoathet') thoatHet();
    else if (a === 'bo') { delete S.nhap[b.dataset.m]; delete S.moc[b.dataset.m]; delete S.canh[b.dataset.m]; nhoNhap(); ve(); }
    else if (a === 'cach') { S.cach = b.dataset.k; ve(); }
    else if (a === 'tai') taiFile(b, S.d.loai === 'tieuban' ? { maTB: S.d.ma } : {});
    else if (a === 'nop') nopFile(b);
    else if (a === 'luu') luu();
  }
  function thieuNguoi() {
    if (S.d.loai !== 'tieuban' || S.ai) return false;
    bao('Vui lòng chọn tên người nộp.', 'err'); $('cnNg').focus(); return true;
  }
  function ketQua(r) {
    var ghi = (r.loi || []).concat(r.boQua || []);
    return (r.capNhat.length ? '<b>Đã ghi nhận ' + r.capNhat.length + ' đầu việc:</b> ' + esc(r.capNhat.join(', ')) + '. War Room sẽ hiện số mới sau ít phút.' : '<b>Chưa có đầu việc nào được ghi.</b>') +
      (r.khongDoi ? '<div class="mu">' + r.khongDoi + ' dòng không thay đổi được bỏ qua.</div>' : '') +
      (ghi.length ? '<ul>' + ghi.map(function (x) { return '<li>' + esc(x) + '</li>'; }).join('') + '</ul>' : '');
  }
  /**
   * Ghi xong: xóa bản nháp, trừ (1) dòng chưa ghi được vì có cập nhật mới hơn, để người dùng xem và quyết định;
   * (2) ô được gõ thêm trong lúc đang lưu. gui = bản sao S.nhap lúc bấm Lưu.
   */
  function daGhi(r, gui) {
    var giu = {}, canh = {};
    Object.keys(S.nhap).forEach(function (w) {
      var cu = (gui || {})[w] || {}, them = {};
      Object.keys(S.nhap[w]).forEach(function (k) { if (S.nhap[w][k] !== cu[k]) them[k] = S.nhap[w][k]; });
      if (Object.keys(them).length) giu[w] = them;
    });
    dongBiVuot(r.boQua).forEach(function (w) { if (S.nhap[w]) { giu[w] = S.nhap[w]; canh[w] = true; } });
    // Câu của máy chủ viết cho phiếu Excel ("tải phiếu mới rồi nhập lại"); ở đây nội dung vẫn còn nên báo khác.
    r.boQua = (r.boQua || []).map(function (x) { return canh[dongBiVuot([x])[0]] ? x.replace(/, sau khi tải phiếu này\..*$/, '. Chưa ghi dòng này, nội dung anh/chị nhập vẫn còn bên dưới.') : x; });
    S.nhap = giu; S.moc = {}; S.canh = canh;
    if (r.capNhat.length) opt.onSaved(r);
    if (S.biThoat) { thoatTheo(); bao(ketQua(r), r.capNhat.length ? 'ok' : ''); return; }
    nhoNhap();
    bao(ketQua(r), r.capNhat.length && !(r.boQua || []).length ? 'ok' : '');
    taiDanhSach(true);
  }
  function khongRo(e) {
    if (S.biThoat) thoatTheo();
    bao(esc(e.message) + (e.hetGio ? ' Chưa rõ dữ liệu đã được ghi hay chưa: bấm Tải lại danh sách để kiểm tra trước khi nộp lại. ' +
      '<button type="button" class="cn-btn" data-a="lai">Tải lại danh sách</button>' : ''), 'err');
  }
  function luu() {
    if (thieuNguoi()) return;
    var ds = dsSua(), sai = ds.map(function (o) { var l = loiDong(o); return l && o.wbs + ': ' + l; }).filter(Boolean);
    if (sai.length) return bao(sai.map(esc).join('<br>'), 'err');
    // Bản nháp cũ dùng mốc lúc bắt đầu sửa, để máy chủ không ghi đè cập nhật của người khác xuất hiện sau đó.
    var moc = Math.min.apply(null, ds.map(function (o) { return S.moc[o.wbs] || S.d.moc; }));
    var gui = JSON.parse(JSON.stringify(S.nhap));
    S.ban = true; veChan(); bao('');
    goi('cnLuu', { maTV: S.ai, moc: moc, rows: ds }, 90).then(function (r) { daGhi(r, gui); }).catch(khongRo).finally(function () { S.ban = false; veChan(); });
  }
  function taiFile(b, data) {
    var nhan = b.textContent; b.disabled = true; b.textContent = 'Đang tạo phiếu…'; bao('');
    goi('cnTai', data, 60).then(function (r) {
      var bin = atob(r.b64), u8 = new Uint8Array(bin.length);
      for (var i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
      var url = URL.createObjectURL(new Blob([u8], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      var a = document.createElement('a'); a.href = url; a.download = r.name; dlg.appendChild(a); a.click(); a.remove();
      setTimeout(function () { URL.revokeObjectURL(url); }, 60000);
      bao('Đã tải <b>' + esc(r.name) + '</b> (' + esc(r.soViec) + ' đầu việc). File nằm trong thư mục Tải xuống của trình duyệt.', 'ok');
    }).catch(function (e) { bao(esc(e.message) + ' Vui lòng thử lại.', 'err'); }).finally(function () { b.disabled = false; b.textContent = nhan; });
  }
  function nopFile(b) {
    if (thieuNguoi()) return;
    var f = $('cnFile').files[0];
    if (!f) return bao('Vui lòng chọn file phiếu đã điền (.xlsx).', 'err');
    if (!/\.xlsx$/i.test(f.name)) return bao('Cần file .xlsx. Vui lòng mở file bằng Excel và lưu lại dạng .xlsx.', 'err');
    if (f.size > 6 * 1024 * 1024) return bao('File quá lớn (tối đa 6 MB).', 'err');
    if (!boSua()) return;
    b.disabled = true; b.textContent = 'Đang nộp…'; S.ban = true; bao('');
    new Promise(function (ok, loi) {
      var rd = new FileReader();
      rd.onload = function () { ok(String(rd.result).split(',')[1] || ''); };
      rd.onerror = function () { loi(new Error('Không đọc được file. Vui lòng đóng file trong Excel rồi chọn lại.')); };
      rd.readAsDataURL(f);
    }).then(function (b64) { return goi('cnNop', { maTV: S.ai, b64: b64 }, 90); }).then(function (r) { boNhap(); daGhi(r); }).catch(khongRo)
      .finally(function () { S.ban = false; b.disabled = false; b.textContent = 'Nộp phiếu'; });
  }

  // ── dùng chung với bảng Quản lý lịch họp (lich-hop.js): một lần đăng nhập cho cả hai bảng ──
  /** Ghi nhớ mã vừa mở thành công: x = { u, k, ma, ten }. */
  function nhoMa(x) {
    ghiKho(function (p) {
      var cu = p.ds.filter(function (y) { return y.u === x.u && y.k === x.k; })[0];
      p.u = x.u; p.k = x.k;
      p.ds = p.ds.filter(function (y) { return y !== cu && y.ma !== x.ma; }).concat({ u: x.u, k: x.k, ma: x.ma, ten: x.ten, ai: cu && cu.ai || '' });
    });
  }
  /** Thoát một mã trên máy này. Trả về false nếu người dùng muốn giữ nội dung tiến độ chưa lưu. */
  function quenMa(x) {
    if (x.ma && docKho().nhap[x.ma] && !window.confirm('Có nội dung tiến độ đã nhập nhưng chưa lưu ở ' + x.ma + '. Thoát sẽ xóa các nội dung này. Vẫn thoát?')) return false;
    ghiKho(function (p) {
      p.ds = p.ds.filter(function (y) { return !(y.u === x.u && y.k === x.k); }); delete p.nhap[x.ma];
      if (p.u === x.u && p.k === x.k) { p.u = ''; p.k = ''; }
    });
    if (cungMa(x)) datMa(null);
    return true;
  }

  /** Đọc và xóa mã khỏi thanh địa chỉ; gọi trước khi trang xử lý tab. Trả về true nếu đã nhận. */
  function nhanHash(loc, hist) {
    var h = docHash(loc.hash);
    if (!h) return false;
    try { hist.replaceState(null, '', loc.pathname + loc.search); } catch (e) { /* vẫn dùng được */ }
    choMo = h;
    if (opt.webUrl) moCho();
    return true;
  }
  function moCho() {
    if (!choMo) return;
    var h = choMo; choMo = null;
    mo(h.u || undefined);
    if (h.sai) bao('Link cá nhân bị thiếu ký tự. Vui lòng mở lại link đầy đủ trong email của Tổ Thư ký.', 'err');
  }
  /** Gọi mỗi lần trang tải xong dữ liệu (webUrl đã được trang kiểm tra). */
  function cauHinh(o) { Object.assign(opt, o); if (opt.webUrl) moCho(); }

  return { docHash: docHash, thayDoi: thayDoi, loiDong: loiDong, napNhap: napNhap, dongBiVuot: dongBiVuot, nhanHash: nhanHash, cauHinh: cauHinh, mo: mo,
    MA_RE: MA_RE, esc: esc, goiVoi: goiVoi, docKho: docKho, nhoMa: nhoMa, quenMa: quenMa, css: function (id) { return CSS.replace(/#cn\b/g, '#' + id); } };
});
