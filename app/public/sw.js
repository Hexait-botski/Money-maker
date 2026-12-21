// Service worker Money Money: aplikacja otwiera się szybko i działa jako instalowana (PWA).
// Pliki z /assets/ (nazwy z hashem) - z pamięci; strona - zawsze najpierw z sieci (nowa wersja po wdrożeniu),
// z pamięci tylko bez internetu. Kursy (/api/) i baza (Supabase) nigdy nie są zapamiętywane tutaj.
const CACHE = 'mm-v1';

self.addEventListener('install', () => self.skipWaiting());

/** Po wielu wdrożeniach zostają stare pliki - trzymamy tylko ostatnie 40. */
function trim(cache) {
  return cache.keys().then((keys) => {
    const assets = keys.filter((k) => new URL(k.url).pathname.startsWith('/assets/'));
    return Promise.all(assets.slice(0, Math.max(0, assets.length - 40)).map((k) => cache.delete(k)));
  });
}

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches
      .keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim()),
  );
});

self.addEventListener('fetch', (e) => {
  const req = e.request;
  const url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== self.location.origin || url.pathname.startsWith('/api/')) return;

  if (url.pathname.startsWith('/assets/')) {
    e.respondWith(
      caches.match(req).then(
        (hit) =>
          hit ||
          fetch(req).then((res) => {
            if (res.ok) {
              const copy = res.clone();
              caches.open(CACHE).then((c) => c.put(req, copy).then(() => trim(c)));
            }
            return res;
          }),
      ),
    );
    return;
  }

  if (req.mode === 'navigate') {
    e.respondWith(
      fetch(req)
        .then((res) => {
          if (res.ok) {
            const copy = res.clone();
            caches.open(CACHE).then((c) => c.put('/', copy));
          }
          return res;
        })
        .catch(() => caches.match('/').then((hit) => hit || Response.error())),
    );
  }
});
