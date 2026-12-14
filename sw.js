/* Service worker Sampling Price Tag PHJ: menyimpan tampilan aplikasi di HP supaya cepat dibuka dan tetap
   terbuka walau sinyal lemah. Data (panggilan ke Apps Script) TIDAK disimpan di sini. */
const CACHE = 'phj-v1';
const SHELL = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

function save(req, res) {
  if (res && (res.ok || res.type === 'opaque')) { const cp = res.clone(); caches.open(CACHE).then(c => c.put(req, cp)); }
  return res;
}

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return; // POST ke Apps Script tidak disentuh
  const u = new URL(req.url);
  if (u.origin === self.location.origin) {
    // Utamakan versi terbaru dari GitHub; kalau jaringan lambat (>4 dtk) atau putus, pakai salinan di HP.
    e.respondWith(new Promise(resolve => {
      let done = false;
      const fallback = () => caches.match(req, { ignoreSearch: true }).then(m => m || caches.match('./index.html'));
      const t = setTimeout(() => fallback().then(m => { if (m && !done) { done = true; resolve(m); } }), 4000);
      fetch(req).then(res => { save(req, res); if (!done) { done = true; clearTimeout(t); resolve(res); } })
        .catch(() => fallback().then(m => { if (!done) { done = true; clearTimeout(t); resolve(m || Response.error()); } }));
    }));
    return;
  }
  if (u.host === 'fonts.googleapis.com' || u.host === 'fonts.gstatic.com') {
    e.respondWith(caches.match(req).then(m => m || fetch(req).then(res => save(req, res))));
  }
});
