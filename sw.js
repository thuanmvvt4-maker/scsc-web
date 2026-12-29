const CACHE = 'scsc-v7';
const ASSETS = ['/', '/index.html', '/soan-pmis.html', '/manifest.json', '/icon-192.png', '/icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(
    caches.open(CACHE)
      .then(c => c.addAll(ASSETS.map(u => new Request(u, { cache: 'reload' }))))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    const old = (await caches.keys()).filter(k => k.startsWith('scsc-v') && k !== CACHE);
    await Promise.all(old.map(k => caches.delete(k)));
    await self.clients.claim();
    // Vừa thay bản cũ → tự tải lại các trang đang mở để không còn chạy code cũ.
    // Không chờ (await): navigate cần service worker này kích hoạt xong mới hoàn tất.
    if (old.length) {
      const pages = await self.clients.matchAll({ type: 'window' });
      pages.forEach(p => p.navigate(p.url).catch(() => {}));
    }
  })());
});

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return; // Google... để trình duyệt tự tải
  // Trang web và config.json: luôn lấy từ mạng, chỉ dùng bản lưu khi mất mạng
  if (e.request.mode === 'navigate' || url.pathname.endsWith('.html') || url.pathname === '/config.json') {
    e.respondWith((async () => {
      try {
        const r = await fetch(e.request);
        if (r.ok) {
          const c = await caches.open(CACHE);
          await c.put(url.pathname, r.clone());
        }
        return r;
      } catch (err) {
        const hit = await caches.match(url.pathname);
        if (hit) return hit;
        throw err;
      }
    })());
    return;
  }
  e.respondWith(caches.match(e.request).then(hit => hit || fetch(e.request)));
});
