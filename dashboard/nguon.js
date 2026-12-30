/**
 * Địa chỉ lấy dữ liệu Google. Bình thường trình duyệt gọi thẳng Google (GitHub Pages).
 * Trên máy chủ đã bật chuyển tiếp (deploy/docker/google-relay.sh đổi QUA_MAY_CHU thành true), trình duyệt chỉ gọi máy chủ, máy chủ gọi Google.
 * Đường dẫn tương đối: dashboard, gantt, report đều nằm sâu một cấp, nên chạy được ở / và /tien-do-scp/.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.Nguon = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  var QUA_MAY_CHU = false;
  function bang(sheetId, tab, quaMayChu) {
    var qua = quaMayChu === undefined ? QUA_MAY_CHU : quaMayChu, id = encodeURIComponent(sheetId), t = encodeURIComponent(tab);
    return qua ? '../google/bang/' + id + '?sheet=' + t + '&t=' + Date.now()
      : 'https://docs.google.com/spreadsheets/d/' + id + '/gviz/tq?tqx=out:csv&sheet=' + t + '&t=' + Date.now();
  }
  function webApp(url, quaMayChu) {
    var qua = quaMayChu === undefined ? QUA_MAY_CHU : quaMayChu, m = /^https:\/\/script\.google\.com\/macros\/s\/([\w-]+)\/exec/.exec(String(url || ''));
    return qua && m ? '../google/web/' + m[1] : url;
  }
  return { bang: bang, webApp: webApp };
});
