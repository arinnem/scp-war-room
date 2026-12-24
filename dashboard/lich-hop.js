/**
 * War Room – bảng "Quản lý lịch họp" (mở từ tab Lịch): thêm, xem, sửa, xóa, khôi phục mục lịch trong Weekly_Meetings.
 * Dùng chung mã và phần ghi nhớ đăng nhập với bảng Cập nhật tiến độ (cap-nhat.js). Quyền do máy chủ quyết định (LichHop.js):
 * mỗi tiểu ban sửa lịch của mình, Tổ Thư ký sửa mọi lịch. Mỗi lần ghi, máy chủ trả lại danh sách mới nhất.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./cap-nhat.js'));
  else root.LichHop = factory(root.CapNhat);
})(typeof globalThis !== 'undefined' ? globalThis : this, function (CN) {
  'use strict';
  var esc = CN.esc, THU = ['Chủ nhật', 'Thứ Hai', 'Thứ Ba', 'Thứ Tư', 'Thứ Năm', 'Thứ Sáu', 'Thứ Bảy'];
  var GIO = /^([01]\d|2[0-3]):[0-5]\d$/;

  /** Lỗi nhập của một mục lịch ('' nếu hợp lệ). Máy chủ kiểm tra lại. */
  function loiHop(h) {
    if (!String(h.tieuDe || '').trim()) return 'Vui lòng nhập nội dung.';
    if (!h.maTB) return 'Vui lòng chọn tiểu ban chủ trì.';
    if (!/^\d{4}-\d{2}-\d{2}$/.test(h.ngay || '')) return 'Vui lòng chọn ngày.';
    if (!GIO.test(h.gio || '')) return 'Vui lòng nhập giờ bắt đầu.';
    if (h.gioKT && !(GIO.test(h.gioKT) && h.gioKT > h.gio)) return 'Giờ kết thúc phải sau giờ bắt đầu.';
    return '';
  }
  /** Chia lịch: toi = từ hôm nay (gần nhất trước) và mục chưa có ngày · qua = đã qua (mới nhất trước) · xoa = đã xóa. */
  function chiaLich(ds, homNay) {
    var khoa = function (h) { return h.ngay + ' ' + h.gio; }, tang = function (a, b) { return khoa(a) < khoa(b) ? -1 : khoa(a) > khoa(b) ? 1 : 0; };
    var con = ds.filter(function (h) { return h.trangThai !== 'Hủy'; });
    return {
      toi: con.filter(function (h) { return !h.ngay || h.ngay >= homNay; }).sort(tang),
      qua: con.filter(function (h) { return h.ngay && h.ngay < homNay; }).sort(tang).reverse(),
      xoa: ds.filter(function (h) { return h.trangThai === 'Hủy'; }).sort(tang).reverse(),
    };
  }
  function thanhVienTB(tv, maTB) { return tv.filter(function (m) { return m.maTB === maTB; }).map(function (m) { return m.ma; }); }
  function nhanNgay(ymd) {
    var p = String(ymd || '').split('-'); if (p.length !== 3) return 'Chưa có ngày';
    return THU[new Date(Date.UTC(+p[0], +p[1] - 1, +p[2])).getUTCDay()] + ' ' + p[2] + '/' + p[1] + '/' + p[0];
  }
  function homNay() { return new Date(Date.now() + 7 * 3600000).toISOString().slice(0, 10); }

  // ───────────── giao diện ─────────────
  var opt = { webUrl: '', demo: null, onSaved: function () {} };
  var S = { ai: null, d: null, form: null, goc: '', tuChonTP: false, khoaLoai: false, tai: false, ban: false, them: false };
  // ai = { u, k } đang dùng · form = mục đang thêm/sửa · goc = nội dung form lúc mở (để biết đã sửa chưa) · them = mở xong thì vào thẳng form thêm
  var dlg = null, luot = 0;
  var CSS = '#lh .lh-i{display:flex;gap:12px;justify-content:space-between;align-items:flex-start}#lh .lh-i b{display:block;overflow-wrap:anywhere}#lh .lh-i .cn-act{margin:0;flex:none}#lh .lh-i .cn-btn{padding:6px 12px;font-size:13px}' +
    '#lh h3{font-size:14px;margin:16px 0 8px}#lh details>.cn-c{border:0;border-top:1px solid var(--line);border-radius:0;margin:0}#lh .cn-f{padding:0}#lh .cn-f .w3{grid-column:1/-1;display:grid;grid-template-columns:2fr 1fr 1fr;gap:10px 12px}' +
    '#lh .tp{padding:4px 14px 12px;display:grid;grid-template-columns:1fr 1fr;gap:6px 12px}#lh .tp label{display:flex;gap:8px;align-items:center;font-size:13px;font-weight:400;color:var(--ink)}#lh .tp input{width:auto;margin:0;flex:none}#lh .tp .w{grid-column:1/-1;font-weight:600}' +
    '@media(max-width:560px){#lh .lh-i{flex-direction:column}#lh .cn-f .w3{grid-template-columns:1fr 1fr}#lh .cn-f .w3 label:first-child{grid-column:1/-1}#lh .tp{grid-template-columns:1fr}}';

  function $(id) { return dlg.querySelector('#' + id); }
  function dung() {
    if (dlg) return;
    var st = document.createElement('style'); st.textContent = CN.css('lh') + CSS; document.head.appendChild(st);
    dlg = document.createElement('dialog'); dlg.id = 'lh'; dlg.setAttribute('aria-labelledby', 'lhT');
    dlg.innerHTML = '<div class="cn-in"><header><h2 id="lhT">Quản lý lịch họp</h2><button type="button" class="cn-x" data-a="dong">Đóng</button></header>' +
      '<div class="cn-b"><div id="lhMsg" role="status" aria-live="polite"></div><div id="lhMain"></div></div><footer id="lhFt" hidden></footer></div>';
    document.body.appendChild(dlg);
    dlg.addEventListener('cancel', function (e) { e.preventDefault(); dong(); });
    // Chrome chỉ cho chặn "cancel" một lần giữa hai lần bấm chuột: tự bắt phím Esc để nội dung đang nhập không mất ở lần Esc thứ hai
    dlg.addEventListener('keydown', function (e) { if (e.key === 'Escape') { e.preventDefault(); dong(); } });
    dlg.addEventListener('click', bam);
    dlg.addEventListener('change', doi);
    dlg.addEventListener('submit', function (e) { e.preventDefault(); if (S.form) luu(); else nhapMa(); });
  }
  function bao(html, loai) { $('lhMsg').innerHTML = html ? '<div class="cn-m ' + (loai || '') + '">' + html + '</div>' : ''; if (html) dlg.querySelector('.cn-b').scrollTop = 0; }
  function daSua() { if (!S.form) return false; docForm(); return JSON.stringify(S.form) !== S.goc; }
  /** Rời form hoặc đóng bảng: chờ lưu xong; đã sửa mà chưa lưu thì hỏi. */
  function roiDuoc() {
    if (S.ban) { bao('Đang lưu, vui lòng chờ trong giây lát.'); return false; }
    return !daSua() || window.confirm('Nội dung vừa nhập chưa được lưu. Bỏ nội dung này?');
  }
  function dong() { if (!roiDuoc()) return; S.form = null; dlg.close(); }
  function dat(ai) { luot++; S.ai = ai; S.d = null; S.form = null; S.tai = false; }

  function mo(them) {
    dung();
    var p = CN.docKho(), con = S.ai && p.ds.some(function (x) { return x.u === S.ai.u && x.k === S.ai.k; });
    if (!con) dat(p.u || p.k ? { u: p.u, k: p.u ? '' : p.k } : null); // chưa đăng nhập, hoặc đã Thoát ở bảng kia
    S.them = !!them; S.form = null;
    if (!dlg.open) dlg.showModal();
    bao('');
    if (S.ai) tai(); else ve();
  }
  function loi(e) {
    if (/Hành động không được hỗ trợ/.test(e.message)) return 'Hệ thống chưa bật chức năng này. Tổ Thư ký cần triển khai phiên bản mới của Web app.';
    return esc(e.message);
  }
  function tai() {
    var n = ++luot, ai = S.ai; S.tai = true; S.d = null; ve();
    return CN.goiVoi(ai, 'lhMo', {}, 60).then(function (r) {
      if (n !== luot) return;
      S.d = r; S.tai = false; // hết tải trước khi vẽ form, nếu không moForm chỉ gặp dòng "Đang tải"
      CN.nhoMa({ u: ai.u || '', k: ai.k || '', ma: r.ma, ten: r.ten });
      if (S.them) moForm(null); else ve();
    }).catch(function (e) {
      if (n !== luot) return;
      S.tai = false; bao(loi(e), 'err');
      if (/không hợp lệ|không đúng|chưa có quyền/.test(e.message)) S.ai = null;
      ve();
    });
  }
  function nhapMa() {
    var v = CN.chuanMa($('lhK').value);
    if (!v) return bao('Mã cần có ít nhất 6 ký tự. Vui lòng chép lại mã trong email.', 'err');
    bao(''); dat({ u: '', k: v }); tai();
  }

  function ve() {
    var m = $('lhMain'); $('lhFt').hidden = true;
    if (S.tai) m.innerHTML = '<div class="cn-c">Đang tải lịch họp…</div>';
    else if (S.form) veForm();
    else if (S.d) m.innerHTML = veDanhSach();
    else if (S.ai) m.innerHTML = '<div class="cn-c">Chưa tải được lịch họp. Không cần nhập lại mã.<div class="cn-act"><button type="button" class="cn-btn m" data-a="lai">Thử lại</button><button type="button" class="cn-btn" data-a="doi">Đổi tiểu ban</button></div></div>';
    else m.innerHTML = veNhapMa();
  }
  function veNhapMa() {
    if (opt.demo) return '<div class="cn-c">' + CN.veDemo() + '</div>';
    var ds = CN.docKho().ds;
    return '<div class="cn-c"><form><label>Mã cập nhật tiểu ban<input id="lhK" autocomplete="off" spellcheck="false" placeholder="Dán mã trong email của Tổ Thư ký"></label>' +
      '<button class="cn-btn m" type="submit" style="margin-top:10px">Mở lịch họp</button></form>' +
      (ds.length ? '<div style="margin-top:14px"><b>Đã mở trước đó</b><div class="cn-act">' + ds.map(function (x, i) { return '<button type="button" class="cn-btn" data-a="molai" data-i="' + i + '">' + esc(x.ma + ' – ' + x.ten) + '</button>'; }).join('') + '</div></div>' : '') +
      '<p class="mu" style="margin:10px 0 0">Dùng cùng mã với bảng Cập nhật tiến độ. Mỗi tiểu ban sửa lịch của mình, Tổ Thư ký sửa được mọi lịch. Thư ký tiểu ban mở link cá nhân trong email hằng tuần trước, rồi quay lại đây.</p></div>';
  }
  function tenTB(ma) { var t = S.d.tb.filter(function (x) { return x.ma === ma; })[0]; return t ? t.ten : ma; }
  function veMuc(h) {
    var i = S.d.hop.indexOf(h), xoa = h.trangThai === 'Hủy';
    var nut = function (a, t) { return '<button type="button" class="cn-btn" data-a="' + a + '" data-i="' + i + '" aria-label="' + esc(t + ': ' + h.tieuDe) + '"' + (S.ban ? ' disabled' : '') + '>' + t + '</button>'; };
    return '<div class="cn-c lh-i"><div><b>' + esc(h.tieuDe || '(chưa có nội dung)') + '</b><span class="mu">' + esc(nhanNgay(h.ngay) + (h.gio ? ' · ' + h.gio + (h.gioKT ? '–' + h.gioKT : '') : '') + ' · ' + h.loai + ' · ' + tenTB(h.maTB) + (h.diaDiem ? ' · ' + h.diaDiem : '')) +
      (h.bienBan ? ' · Đã có biên bản' : '') + '</span></div><div class="cn-act">' + (xoa ? nut('khoiphuc', 'Khôi phục') : nut('sua', 'Sửa') + (h.bienBan ? '' : nut('xoa', 'Xóa'))) + '</div></div>';
  }
  function veDanhSach() {
    var d = S.d, c = chiaLich(d.hop, homNay());
    var gap = function (ten, ds) { return ds.length ? '<details><summary><span class="t">' + ten + ' (' + ds.length + ')</span></summary>' + ds.map(veMuc).join('') + '</details>' : ''; };
    return '<div class="cn-c"><b>' + esc(d.ma + ' – ' + d.ten) + '</b> <span class="mu">· ' + (d.toanBo ? 'sửa được lịch của mọi tiểu ban' : 'sửa được lịch của ' + esc(d.tb.map(function (t) { return t.ma; }).join(', '))) + '</span>' +
      '<div class="cn-act"><button type="button" class="cn-btn m" data-a="them">+ Thêm cuộc họp</button><button type="button" class="cn-btn" data-a="doi">Đổi tiểu ban</button><button type="button" class="cn-btn" data-a="thoat">Thoát</button></div></div>' +
      '<h3>Sắp tới (' + c.toi.length + ')</h3>' + (c.toi.length ? c.toi.map(veMuc).join('') : '<div class="cn-c mu">Chưa có lịch nào từ hôm nay.</div>') + gap('Đã qua', c.qua) + gap('Đã xóa', c.xoa);
  }

  function moForm(h) {
    var tb = S.d.tb.length === 1 ? S.d.tb[0].ma : (S.d.tb.some(function (t) { return t.ma === S.d.ma; }) ? S.d.ma : '');
    S.form = h ? { row: h.row, dau: h.dau, tieuDe: h.tieuDe, maTB: h.maTB, ngay: h.ngay, gio: h.gio, gioKT: h.gioKT, loai: h.loai, diaDiem: h.diaDiem, mucTieu: h.mucTieu, thanhPhan: h.thanhPhan.slice() }
      : { tieuDe: '', maTB: tb, ngay: '', gio: '', gioKT: '', loai: 'Họp', diaDiem: '', mucTieu: '', thanhPhan: thanhVienTB(S.d.tv, tb) };
    S.khoaLoai = !!(h && h.bienBan); S.tuChonTP = !!h; S.them = false;
    bao(''); ve(); docForm(); S.goc = JSON.stringify(S.form);
    $('lhF').elements.tieuDe.focus();
  }
  function veForm() {
    var f = S.form, d = S.d;
    var o = function (k, nhan, html, w) { return '<label' + (w ? ' class="w"' : '') + '>' + nhan + html.replace('§', 'name="' + k + '"') + '</label>'; };
    var chon = function (ds, v) { return ds.map(function (x) { return '<option value="' + esc(x.ma) + '"' + (x.ma === v ? ' selected' : '') + '>' + esc(x.ten) + '</option>'; }).join(''); };
    $('lhMain').innerHTML = '<form id="lhF" class="cn-c" novalidate><b style="display:block;margin-bottom:10px">' + (f.dau ? 'Sửa cuộc họp' : 'Thêm cuộc họp') + '</b><div class="cn-f">' +
      o('tieuDe', 'Nội dung', '<input § maxlength="300" value="' + esc(f.tieuDe) + '">', 1) +
      '<div class="w3">' + o('ngay', 'Ngày', '<input § type="date" value="' + esc(f.ngay) + '">') + o('gio', 'Bắt đầu', '<input § type="time" value="' + esc(f.gio) + '">') + o('gioKT', 'Kết thúc', '<input § type="time" value="' + esc(f.gioKT) + '">') + '</div>' +
      o('maTB', 'Tiểu ban chủ trì', '<select §>' + (d.tb.some(function (t) { return t.ma === f.maTB; }) ? '' : '<option value="">Chọn tiểu ban…</option>') + chon(d.tb, f.maTB) + '</select>') +
      o('loai', 'Loại', '<select §' + (S.khoaLoai ? ' disabled' : '') + '>' + chon(d.loai.map(function (x) { return { ma: x, ten: x }; }), f.loai) + '</select>') +
      o('diaDiem', 'Địa điểm hoặc link họp', '<input § maxlength="500" value="' + esc(f.diaDiem) + '">', 1) +
      o('mucTieu', 'Mục tiêu, kết quả cần có', '<textarea § maxlength="1000">' + esc(f.mucTieu) + '</textarea>', 1) +
      '</div><p class="mu" style="margin:10px 0 0">Nội dung, địa điểm và mục tiêu hiện công khai trên trang Quản lý tiến độ SCP, không ghi thông tin mật.</p></form><div id="lhTP"></div>';
    veTP(); veChan();
  }
  function veChan() {
    $('lhFt').hidden = false;
    $('lhFt').innerHTML = '<button type="button" class="cn-btn" data-a="huy"' + (S.ban ? ' disabled' : '') + '>Hủy</button><button type="submit" form="lhF" class="cn-btn m"' + (S.ban ? ' disabled' : '') + '>' + (S.ban ? 'Đang lưu…' : 'Lưu') + '</button>';
  }
  /** Thành phần mời theo tiểu ban; dùng để điểm danh nên chỉ có với loại Họp. */
  function veTP() {
    var f = S.form, nhom = {}, thuTu = [], moi = {};
    [].forEach.call($('lhTP').querySelectorAll('details[open]'), function (x) { moi[x.dataset.tb] = true; });
    if (f.loai !== 'Họp') { $('lhTP').innerHTML = ''; return; }
    S.d.tv.forEach(function (m) { var k = m.maTB || 'Khác'; if (!nhom[k]) { nhom[k] = []; thuTu.push(k); } nhom[k].push(m); });
    var so = function (k) { return nhom[k].filter(function (m) { return f.thanhPhan.indexOf(m.ma) >= 0; }).length; };
    thuTu.sort(function (a, b) { return (b === f.maTB) - (a === f.maTB) || (so(b) > 0) - (so(a) > 0) || (a < b ? -1 : 1); });
    $('lhTP').innerHTML = '<h3>Thành phần mời (' + f.thanhPhan.length + ' người)</h3><p class="mu" style="margin:0 0 8px">Người được mời mà không được điểm danh trong biên bản sẽ bị ghi Vắng không phép.</p>' + thuTu.map(function (k) {
      return '<details data-tb="' + esc(k) + '"' + (moi[k] ? ' open' : '') + '><summary><span class="t">' + esc(k) + '</span><span class="cn-tag">' + so(k) + '/' + nhom[k].length + '</span></summary><div class="tp">' +
        '<label class="w"><input type="checkbox" data-ca="' + esc(k) + '"' + (so(k) === nhom[k].length ? ' checked' : '') + '>Cả tiểu ban</label>' +
        nhom[k].map(function (m) { return '<label><input type="checkbox" data-tv="' + esc(m.ma) + '"' + (f.thanhPhan.indexOf(m.ma) >= 0 ? ' checked' : '') + '>' + esc(m.ma + ' – ' + m.hoTen) + '</label>'; }).join('') + '</div></details>';
    }).join('');
  }
  function docForm() {
    var e = $('lhF') && $('lhF').elements; if (!e || !S.form) return;
    ['tieuDe', 'ngay', 'gio', 'gioKT', 'maTB', 'loai', 'diaDiem', 'mucTieu'].forEach(function (k) { S.form[k] = e[k].value; });
  }
  function doi(e) {
    if (!S.form) return;
    var t = e.target, f = S.form, chon = null, bat = t.checked;
    if (t.dataset.tv) chon = [t.dataset.tv];
    else if (t.dataset.ca) chon = S.d.tv.filter(function (m) { return (m.maTB || 'Khác') === t.dataset.ca; }).map(function (m) { return m.ma; });
    if (chon) {
      S.tuChonTP = true;
      f.thanhPhan = f.thanhPhan.filter(function (x) { return chon.indexOf(x) < 0; }).concat(bat ? chon : []);
      veTP();
      var lai = [].filter.call($('lhTP').querySelectorAll('input'), function (x) { return x.dataset.tv === t.dataset.tv && x.dataset.ca === t.dataset.ca; })[0];
      if (lai) lai.focus();
      return;
    }
    docForm();
    if (t.name === 'maTB' && !S.tuChonTP) f.thanhPhan = thanhVienTB(S.d.tv, f.maTB); // chưa tự chọn người: mời cả tiểu ban chủ trì
    if (t.name === 'maTB' || t.name === 'loai') veTP();
  }

  /** Gửi một thay đổi; xong thì hiện danh sách mới máy chủ trả về. */
  function gui(action, hop) {
    var ai = S.ai;
    S.ban = true; bao(''); if (S.form) veChan(); else ve();
    return CN.goiVoi(ai, action, { hop: hop }, 90).then(function (r) {
      S.ban = false; S.d = r; S.form = null; ve(); bao(esc(r.bao), 'ok'); opt.onSaved(r);
    }).catch(function (e) {
      S.ban = false; if (S.form) veChan(); else ve();
      bao(loi(e) + (e.hetGio ? ' Chưa rõ đã lưu hay chưa: bấm Tải lại lịch để kiểm tra trước khi lưu lại.' : '') +
        (e.hetGio || /người khác thay đổi/.test(e.message) ? '<div class="cn-act"><button type="button" class="cn-btn" data-a="lai">Tải lại lịch</button></div>' : ''), 'err');
    });
  }
  function luu() {
    if (S.ban) return;
    docForm();
    var l = loiHop(S.form); if (l) return bao(l, 'err');
    gui('lhLuu', S.form);
  }
  function bam(e) {
    var b = e.target.closest('[data-a]'); if (!b || b.disabled) return;
    var a = b.dataset.a, h = S.d && S.d.hop[Number(b.dataset.i)];
    if (a === 'dong') dong();
    else if (S.ban) roiDuoc();
    else if (a === 'huy') { if (roiDuoc()) { S.form = null; bao(''); ve(); } }
    else if (a === 'lai') { if (roiDuoc()) { S.form = null; bao(''); tai(); } }
    else if (a === 'doi') { dat(null); bao(''); ve(); }
    else if (a === 'demo') { bao(''); dat({ u: '', k: CN.maDemo(b.dataset.m) }); tai(); }
    else if (a === 'molai') { var x = CN.docKho().ds[Number(b.dataset.i)]; bao(''); dat({ u: x.u, k: x.k }); tai(); }
    else if (a === 'thoat') { if (CN.quenMa({ u: S.ai.u, k: S.ai.k, ma: S.d.ma })) { var t = S.d.ma; dat(null); ve(); bao('Đã thoát <b>' + esc(t) + '</b> trên máy này.', 'ok'); } }
    else if (a === 'them') moForm(null);
    else if (a === 'sua') moForm(h);
    else if (a === 'xoa') { if (window.confirm('Xóa "' + h.tieuDe + '", ' + nhanNgay(h.ngay) + '? Mục này sẽ ẩn khỏi trang Quản lý tiến độ SCP, có thể khôi phục ở phần Đã xóa.')) gui('lhXoa', { row: h.row, dau: h.dau }); }
    else if (a === 'khoiphuc') gui('lhKhoiPhuc', { row: h.row, dau: h.dau });
  }
  function cauHinh(o) { Object.assign(opt, o); }

  return { loiHop: loiHop, chiaLich: chiaLich, thanhVienTB: thanhVienTB, cauHinh: cauHinh, mo: mo };
});
