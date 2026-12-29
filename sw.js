const V = 'domestic-v1798563551-despeses-nomes-camera';
const SHELL = ['./', 'index.html', 'manifest.json', 'icon.svg', 'icon-192.png', 'icon-512.png'];
// Baixa sempre del servidor (no de la memòria cau del navegador) per a tindre l'última versió.
self.addEventListener('install', e => { e.waitUntil(caches.open(V).then(c => c.addAll(SHELL.map(u => new Request(u, { cache: 'reload' }))))); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== V).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  // Primer la còpia guardada: l'app s'obri a l'instant. Les versions noves arriben
  // perquè cada publicació canvia V (sw.js), i la pàgina es recarrega sola.
  e.respondWith(caches.open(V).then(c => c.match(e.request, { ignoreSearch: true }).then(r => r ||
    (e.request.mode === 'navigate' ? c.match('index.html') : null)).then(r => r ||
    fetch(e.request).then(n => { if (n.ok) c.put(e.request, n.clone()); return n; }))));
});
