const V = 'people-v4', SHELL = ['./', 'index.html', 'app.js', 'crypto.js', 'sheets.js', 'config.js', 'manifest.json', 'icons/icon-180.png', 'icons/icon-192.png', 'icons/icon-512.png', 'img/avatar-01.png', 'img/avatar-02.png', 'img/avatar-03.png', 'img/avatar-04.png', 'img/avatar-05.png', 'img/avatar-06.png', 'img/avatar-07.png', 'img/avatar-08.png', 'img/badge-crown.png', 'img/badge-flag.png', 'img/badge-heart.png', 'img/bg-hills.png', 'img/char-laptop.png', 'img/deco-birthday.png', 'img/deco-gift.png', 'img/deco-meal.png', 'img/logo-hero.png', 'img/menu-inbox.png', 'img/menu-meeting.png', 'img/menu-people.png', 'img/menu-schedule.png', 'img/menu-search.png', 'img/menu-settings.png'];
self.addEventListener('install', (e) => { e.waitUntil(caches.open(V).then((c) => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener('activate', (e) => { e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== V).map((k) => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', (e) => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return; // Google API 등은 캐시하지 않음
  e.respondWith(fetch(e.request).then((r) => { const cp = r.clone(); caches.open(V).then((c) => c.put(e.request, cp)); return r; })
    .catch(() => caches.match(e.request, { ignoreSearch: true })));
});
