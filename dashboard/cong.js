/**
 * Cổng vào trang Quản lý tiến độ SCP: phải có Mã cập nhật tiểu ban (hoặc link cá nhân) mới thấy nội dung. Bên trong giữ nguyên như cũ.
 * Nạp ngay trong <head> của dashboard, gantt và report để nội dung không kịp hiện ra:
 *  - dashboard: chưa có mã → che trang, hiện màn hình nhập mã; máy đã ghi nhớ mã → vào thẳng và kiểm tra lại mã ở nền.
 *  - gantt, report (data-ve="gantt|report"): chưa có mã → chuyển sang dashboard nhập mã, xong thì quay lại.
 * Dùng chung mã đã ghi nhớ với cap-nhat.js. Trang không có ?sheet= (dữ liệu mẫu, bản offline) không cần mã.
 * Công tắc demo (CauHinh → CHE_DO_DEMO, trang nhận qua P_TongQuan.cheDoDemo): đang bật thì không hỏi mã ở trang nào; tắt thì khóa lại ngay lần tải dữ liệu kế tiếp.
 * Đây là cổng ở phía trình duyệt, không phải bảo mật dữ liệu: file Google "Public" vẫn đọc được bằng link của nó.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else { root.Cong = factory(); root.Cong.chan(document.currentScript.getAttribute('data-ve') || ''); }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';
  var PHIEN = 'scp_cap_nhat', DEMO = 'scp_demo', VE = ['gantt', 'report'];
  var LINK = /^#phieu=[0-9a-f]{32}$/i;

  /** Nội dung localStorage của cap-nhat.js → máy này còn nhớ mã nào không. */
  function coMa(raw) {
    try { var p = JSON.parse(raw || 'null'); return !!p && [p].concat(Array.isArray(p.ds) ? p.ds : []).some(maThat); } catch (e) { return false; }
  }
  /** Mã hoặc link cá nhân thật; "demo:<Mã TB>" chỉ là lựa chọn tiểu ban khi đang demo, không mở được cổng. */
  function maThat(x) { return !!(x && (x.u || (x.k && !/^demo:/.test(x.k)))); }
  /** Lần tải trước, file này đang bật demo. Nhớ để lần mở sau không hiện màn hình chờ và để gantt / report biết. */
  function demoNho(sheet) { try { return localStorage.getItem(DEMO) === sheet; } catch (e) { return false; } }
  function nhoDemo(sheet, bat) {
    try { if (bat) localStorage.setItem(DEMO, sheet); else if (demoNho(sheet)) localStorage.removeItem(DEMO); } catch (e) { /* chỉ mất phần ghi nhớ */ }
  }
  function sheetCua(search) { return (new URLSearchParams(search || '').get('sheet') || '').trim(); }
  /** Gantt / Báo cáo chưa có mã → địa chỉ màn hình nhập mã (giữ #key= của quản trị). */
  function denCong(sheet, ve, hash) { return '../dashboard/?sheet=' + encodeURIComponent(sheet) + '&ve=' + ve + (hash || ''); }
  /** Nhập mã xong quay về trang đã mở lúc đầu; chỉ nhận hai trang của mình. */
  function veDau(search) {
    var ve = new URLSearchParams(search || '').get('ve') || '';
    return VE.indexOf(ve) >= 0 ? '../' + ve + '/?sheet=' + encodeURIComponent(sheetCua(search)) : '';
  }
  /** Máy chủ từ chối mã (khác với mất mạng, hệ thống chậm). */
  function biTuChoi(loi) { return /không hợp lệ|không đúng/.test(loi || ''); }

  // ───────────── giao diện ─────────────
  var can = false, mo = true, demo = false, webUrl = null, loiTai = '', ban = false, daKiem = false, onDoi = function () {}, el = null, CN = null;
  // can = trang này cần mã · webUrl null: chưa tải xong dữ liệu trang (chưa biết có đang demo không nên chưa hỏi mã)

  var CSS = 'html.khoa body>*:not(#cong){display:none!important}#cong{min-height:100dvh;display:grid;place-items:center;padding:24px 16px;background:radial-gradient(900px 420px at 80% -10%,rgba(245,183,15,.25),transparent 60%),linear-gradient(130deg,var(--navy),var(--navy2))}' +
    '#cong form{width:min(440px,100%);background:#fff;border-radius:16px;padding:28px 26px;box-shadow:0 20px 60px rgba(0,0,0,.3)}#cong .du{font-size:12px;color:var(--muted)}#cong h1{font-size:24px;line-height:1.25;margin:2px 0 20px;color:var(--ink)}' +
    '#cong label{display:block;font-size:14px;font-weight:600}#cong input{display:block;width:100%;margin:6px 0 0;font:inherit;font-size:16px;color:var(--ink);padding:12px 13px;border:1px solid #9aa5b1;border-radius:10px;background:#fff}' +
    '#cong button{width:100%;margin-top:14px;font:inherit;font-size:15px;font-weight:600;padding:12px;border:0;border-radius:10px;background:var(--navy);color:#fff;cursor:pointer}#cong button:hover{background:var(--navy2)}#cong button:disabled{opacity:.6;cursor:default}' +
    '#cong :is(input,button):focus-visible{outline:3px solid rgba(59,111,212,.55);outline-offset:1px}#congMsg{font-size:14px}#congMsg:not(:empty){margin-top:12px}#congMsg.err{color:#a52a21}#cong p{font-size:13px;color:var(--muted);margin:16px 0 0}';

  /** Chạy trong <head>, trước khi vẽ trang. */
  function chan(ve) {
    var sheet = sheetCua(location.search), raw = null, doc = true;
    if (!sheet) return;
    try { raw = localStorage.getItem(PHIEN); } catch (e) { doc = false; }
    if (ve) { if (doc && !coMa(raw) && !demoNho(sheet)) location.replace(denCong(sheet, ve, location.hash)); return; } // không đọc được localStorage: cho qua để không lặp vòng
    if (new URLSearchParams(location.search).get('src') === 'local') return;
    can = true;
    var st = document.createElement('style'); st.textContent = CSS; document.head.appendChild(st);
    demo = demoNho(sheet);
    dat(demo || coMa(raw) || LINK.test(location.hash));
  }
  function dat(x) { mo = x; document.documentElement.classList.toggle('khoa', !x); }
  function conMa() { var p = CN.docKho(); return demo || [p].concat(p.ds).some(maThat); }

  /** Gọi khi thân trang và cap-nhat.js đã nạp. doi() được gọi mỗi khi cổng mở hoặc đóng. */
  function batDau(capNhat, doi) {
    if (!can) return;
    CN = capNhat; onDoi = doi;
    if (conMa()) { if (quayVe()) return; dat(true); }
    if (!mo) ve();
    window.addEventListener('storage', function (e) { if (e.key === PHIEN || e.key === null) xet(); });
    window.addEventListener('cnkho', xet); // link cá nhân kiểm tra xong sau khi người dùng đã đóng bảng
    document.addEventListener('close', function () { xet(); kiem(); }, true); // đóng bảng Cập nhật / Lịch họp, có thể vừa bấm Thoát
  }
  /** Người dùng mở Gantt / Báo cáo lúc đầu → quay lại đó. Đang demo mà trình duyệt không ghi nhớ được thì ở lại, tránh chuyển qua lại mãi. */
  function quayVe() {
    var d = veDau(location.search), p = CN.docKho();
    if (!d || !([p].concat(p.ds).some(maThat) || demoNho(sheetCua(location.search)))) return false;
    location.replace(d); return true;
  }
  /** Còn mã → mở, hết mã → khóa. Bảng đang mở thì đợi đóng (link cá nhân đang được kiểm tra, hoặc người dùng đang nhập mã khác). */
  function xet() {
    if (document.querySelector('dialog[open]')) return;
    var x = conMa();
    if (x === mo) return;
    dat(x);
    if (x) { if (el) { el.remove(); el = null; } } else ve();
    onDoi();
  }
  function ve() {
    if (el) el.remove();
    el = document.createElement('div'); el.id = 'cong';
    document.body.appendChild(el);
    if (webUrl === null && !loiTai) { el.innerHTML = '<form><div class="du">Sun Construction Platform</div><h1>Quản lý tiến độ SCP</h1><div role="status">Đang mở trang…</div></form>'; return; }
    el.innerHTML = '<form><div class="du">Sun Construction Platform</div><h1>Quản lý tiến độ SCP</h1>' +
      '<label for="congK">Mã tiểu ban</label><input id="congK" autocomplete="off" autocapitalize="off" spellcheck="false" aria-describedby="congMsg">' +
      '<button type="submit">Vào trang</button><div id="congMsg" role="status" aria-live="polite"></div>' +
      '<p>Mã nằm trong email của Tổ Thư ký gửi tiểu ban. Nếu có link cá nhân trong email hằng tuần, anh/chị mở link đó là vào được.</p>' +
      '<p>Máy này sẽ ghi nhớ mã. Dùng máy chung thì vào Cập nhật tiến độ và bấm Thoát khi xong.</p></form>';
    el.firstChild.addEventListener('submit', function (e) { e.preventDefault(); gui(); });
    el.querySelector('input').focus();
  }
  function bao(chu, loi) { if (!el) return; var m = el.querySelector('#congMsg'); m.className = loi ? 'err' : ''; m.textContent = chu; }
  function datBan(x) { ban = x; if (!el) return; var b = el.querySelector('button'); b.disabled = x; b.textContent = x ? 'Đang kiểm tra mã…' : 'Vào trang'; }
  function gui() {
    if (ban) return;
    var k = CN.chuanMa(el.querySelector('input').value);
    if (!k) return bao('Mã cần có ít nhất 6 ký tự. Vui lòng kiểm tra lại.', true);
    bao('');
    if (!webUrl) return bao(loiTai || 'Hệ thống chưa sẵn sàng để kiểm tra mã. Vui lòng báo Tổ Thư ký.', true);
    datBan(true);
    CN.goiVoi({ k: k }, 'cnMo', {}, 60, webUrl).then(function (r) {
      CN.nhoMa({ u: '', k: k, ma: r.ma, ten: r.ten });
      daKiem = true;
      if (!quayVe()) xet();
    }).catch(function (e) { bao(e.message, true); if (el) el.querySelector('input').select(); }).finally(function () { datBan(false); });
  }
  /** Mỗi lần mở trang, kiểm tra lại các mã đang nhớ: mã đã đổi trong Google Sheet thì quên, hết mã thì khóa. Mất mạng thì giữ nguyên. */
  function kiem() {
    if (demo || daKiem || !mo || !webUrl || document.querySelector('dialog[open]')) return;
    var p = CN.docKho(), x = p.u || p.k ? { u: p.u, k: p.u ? '' : p.k } : p.ds[p.ds.length - 1];
    if (!x) return;
    daKiem = true;
    CN.goiVoi(x, 'cnMo', {}, 60, webUrl).catch(function (e) {
      if (!biTuChoi(e.message)) return;
      if (document.querySelector('dialog[open]')) { daKiem = false; return; } // bảng tự báo lỗi mã; kiểm tra lại khi đóng
      CN.quenMa({ u: x.u, k: x.k });
      daKiem = false; xet(); kiem();
      if (!mo) bao('Mã đã ghi nhớ trên máy này không còn hiệu lực. Vui lòng nhập mã mới.', true);
    });
  }
  /** Trang tải xong dữ liệu: url đã được trang kiểm tra ('' nếu thiếu), batDemo = công tắc demo trong Google Sheet. */
  function cauHinh(url, batDemo) {
    if (!can) return;
    var cho = webUrl === null;
    webUrl = url; loiTai = ''; demo = !!batDemo;
    nhoDemo(sheetCua(location.search), demo);
    if (!demo) CN.boDemo();
    if (demo && quayVe()) return;
    xet();
    if (!mo && cho) ve();
    kiem();
  }
  /** gantt, report tải xong dữ liệu: demo vừa tắt mà máy này không có mã → về màn hình nhập mã. */
  function trangCon(ve, batDemo) {
    var sheet = sheetCua(location.search), raw;
    if (!sheet) return;
    nhoDemo(sheet, batDemo);
    if (batDemo) return;
    try { raw = localStorage.getItem(PHIEN); } catch (e) { return; }
    if (!coMa(raw)) location.replace(denCong(sheet, ve, location.hash));
  }
  function loiMang() {
    if (!can || webUrl) return;
    loiTai = 'Không kết nối được tới hệ thống. Vui lòng kiểm tra mạng rồi tải lại trang.';
    if (!mo) { ve(); bao(loiTai, true); }
  }
  /** Link cá nhân mở trong lúc đang khóa: cho bảng Cập nhật kiểm tra link; link sai thì đóng bảng sẽ khóa lại. */
  function nhanLink(hash) {
    if (!can || mo || !LINK.test(hash)) return;
    dat(true); if (el) { el.remove(); el = null; }
    onDoi();
  }

  return { coMa: coMa, denCong: denCong, veDau: veDau, biTuChoi: biTuChoi, chan: chan, batDau: batDau, cauHinh: cauHinh, trangCon: trangCon, loiMang: loiMang, nhanLink: nhanLink, dangMo: function () { return mo; } };
});
