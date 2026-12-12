/* Service worker: conserva i file dell'app perchè si apra anche senza connessione.
   A ogni nuova versione si cambia il nome della cache. */
const CACHE = 'bilancio-1.0.0';
const FILE = [
  './', 'index.html', 'style.css', 'app.js', 'manifest.webmanifest',
  'lib/xlsx.full.min.js', 'icone/icon-192.png', 'icone/icon-512.png', 'icone/apple-touch-icon.png',
];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILE)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(nomi => Promise.all(nomi.filter(n => n !== CACHE).map(n => caches.delete(n))))
    .then(() => self.clients.claim()));
});

// Prima la rete, poi la copia: con la connessione arriva sempre la versione nuova, senza connessione si usa quella salvata.
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith(
    fetch(e.request)
      .then(r => { if (r.ok) { const copia = r.clone(); caches.open(CACHE).then(c => c.put(e.request, copia)); } return r; })
      .catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match('index.html')))
  );
});
