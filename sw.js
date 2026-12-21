/* Service worker Sampling Price Tag PHJ: menyimpan tampilan aplikasi di HP supaya cepat dibuka dan tetap
   terbuka walau sinyal lemah. Data (panggilan ke Apps Script) TIDAK disimpan di sini.
   Domain github.io dipakai bersama aplikasi lain milik organisasi, jadi hanya cache berawalan "phj-" yang disentuh. */
const CACHE = 'phj-v4';
const SHELL = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png'];

self.addEventListener('install', e => {
  // Satu file gagal diunduh tidak menggagalkan pemasangan.
  e.waitUntil(caches.open(CACHE).then(c => Promise.all(SHELL.map(u => c.add(u).catch(() => {})))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('phj-') && k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

function save(req, res) {
  if (res && (res.ok || res.type === 'opaque')) { const cp = res.clone(); caches.open(CACHE).then(c => c.put(req, cp)); }
  return res;
}
const fromCache = req => caches.open(CACHE).then(c => c.match(req, { ignoreSearch: true }).then(m => m || (req.mode === 'navigate' ? c.match('./index.html') : undefined)));

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return; // POST ke Apps Script tidak disentuh
  const u = new URL(req.url);
  if (u.origin === self.location.origin) {
    if (!u.pathname.startsWith(new URL('./', self.registration.scope).pathname)) return; // hanya file aplikasi ini
    // Utamakan versi terbaru dari GitHub; kalau jaringan lambat (>4 dtk), putus, atau server error, pakai salinan di HP.
    e.respondWith(new Promise(resolve => {
      let done = false;
      const finish = r => { if (!done) { done = true; clearTimeout(t); resolve(r); } };
      const t = setTimeout(() => fromCache(req).then(m => { if (m) finish(m); }), 4000);
      fetch(req).then(res => {
        if (res.ok) { save(req, res); finish(res); }
        else fromCache(req).then(m => finish(m || res));
      }).catch(() => fromCache(req).then(m => finish(m || Response.error())));
    }));
    return;
  }
  if (u.host === 'fonts.googleapis.com' || u.host === 'fonts.gstatic.com') {
    e.respondWith(caches.open(CACHE).then(c => c.match(req)).then(m => m || fetch(req).then(res => save(req, res))));
  }
});
