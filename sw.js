/* TAPACO Nhân sự – Service Worker: chỉ cache giao diện; dữ liệu luôn lấy từ Apps Script */
var CACHE = 'tapaco-hr-v411';
var SHELL = ['./index.html', './manifest.webmanifest', './icon-180.png', './icon-192.png', './icon-512.png'];
self.addEventListener('install', function (e) { self.skipWaiting(); e.waitUntil(caches.open(CACHE).then(function (c) { return c.addAll(SHELL).catch(function () {}); })); });
self.addEventListener('activate', function (e) { e.waitUntil(caches.keys().then(function (k) { return Promise.all(k.map(function (x) { if (x !== CACHE && x.indexOf('tapaco-chat-anh') !== 0) return caches.delete(x); })); }).then(function () { return self.clients.claim(); })); });
/* v4.11: MỞ NHANH – giao diện (index.html, biểu tượng) lấy ngay từ bộ nhớ máy, đồng thời tải bản mới chạy nền;
   bản mới khác bản đang dùng → báo app hiện nút "Cập nhật ngay". Tệp khác: mạng trước, mất mạng dùng bản lưu. */
function laVo(req) { var u = new URL(req.url); return req.mode === 'navigate' || (u.origin === self.location.origin && /(\/|index\.html|manifest\.webmanifest|icon-\d+\.png)$/.test(u.pathname)); }
function khoaVo(req) { var u = new URL(req.url); return req.mode === 'navigate' || /\/$/.test(u.pathname) ? './index.html' : u.pathname; }
self.addEventListener('fetch', function (e) {
  var req = e.request; if (req.method !== 'GET') return;
  if (/script\.google\.com|googleusercontent\.com|raw\.githubusercontent\.com|maps\.googleapis\.com|maps\.gstatic\.com/.test(req.url)) return;
  if (laVo(req)) {
    var k = khoaVo(req);
    e.respondWith(caches.open(CACHE).then(function (c) {
      return c.match(k, { ignoreSearch: true }).then(function (cu) {
        var kiem = Promise.resolve(), cuBan = cu && k === './index.html' ? cu.clone() : null;   // sao trước khi trả cu cho trang
        var moi = fetch(req.url, { cache: 'no-cache', credentials: 'same-origin' }).then(function (res) {
          if (res && res.status === 200 && res.type !== 'opaque') {
            var cp = res.clone();
            if (cuBan) kiem = Promise.all([cuBan.text(), res.clone().text()]).then(function (t) {
              if (t[0] === t[1]) return;
              return new Promise(function (ok) { setTimeout(ok, 2500); }).then(function () {   // chờ trang mở xong mới báo
                return self.clients.matchAll({ type: 'window' }).then(function (cs) { cs.forEach(function (x) { x.postMessage({ type: 'banMoi' }); }); });
              });
            }).catch(function () {});
            return c.put(k, cp).then(function () { return res; }, function () { return res; });
          }
          return res;
        }).catch(function () { return cu; });
        if (cu) { e.waitUntil(moi.then(function () { return kiem; }).catch(function () {})); return cu; }
        return moi;
      });
    }));
    return;
  }
  e.respondWith(fetch(req).then(function (res) {
    if (res && res.status === 200 && res.type !== 'opaque') { var cp = res.clone(); caches.open(CACHE).then(function (c) { c.put(req, cp); }); }
    return res;
  }).catch(function () { return caches.match(req); }));
});
/* thông báo đẩy (Firebase Cloud Messaging): app đang mở trên màn hình → app tự hiện banner + âm báo;
   app chạy nền / đã tắt → hiện thông báo hệ thống (chuông, rung, nổi trên thanh trạng thái) */
self.addEventListener('push', function (e) {
  var p = {}; try { p = e.data ? e.data.json() : {}; } catch (x) { p = { data: { t: 'TAPACO', b: e.data ? e.data.text() : '' } }; }
  var d = p.data || p, n = p.notification || {};
  var t = d.t || n.title || 'TAPACO', b = d.b || n.body || '', tag = d.tag || 'tapaco', mo = d.mo || '';
  var ios = /iPhone|iPad|iPod/.test(self.navigator.userAgent);
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(function (cs) {
    var dangXem = cs.filter(function (c) { return c.visibilityState === 'visible' && c.focused; })[0];
    if (dangXem && !ios) { dangXem.postMessage({ type: 'push', t: t, b: b, tag: tag, mo: mo, loai: d.loai || '' }); return; }
    return self.registration.showNotification(t, { body: b, tag: tag, renotify: d.im !== '1', silent: false, icon: 'icon-192.png', badge: 'icon-192.png',
      vibrate: d.im === '1' ? undefined : [220, 90, 220, 90, 220], requireInteraction: d.loai === 'duyet', timestamp: Date.now(), data: { mo: mo } });
  }));
});
/* bấm thông báo: mở app đúng màn hình (cuộc trò chuyện, bài viết, việc cần duyệt…) */
self.addEventListener('notificationclick', function (e) {
  var dt = e.notification.data || {}, mo = dt.mo || (dt.ht !== undefined ? '#chat=' + dt.ht : ''); e.notification.close();
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(function (cs) {
    for (var i = 0; i < cs.length; i++) { if ('focus' in cs[i]) { cs[i].postMessage({ type: 'mo', mo: mo }); return cs[i].focus(); } }
    return self.clients.openWindow('./index.html' + mo);
  }));
});
self.addEventListener('pushsubscriptionchange', function (e) {
  e.waitUntil(self.clients.matchAll({ type: 'window' }).then(function (cs) { cs.forEach(function (c) { c.postMessage({ type: 'pushDoi' }); }); }));
});
