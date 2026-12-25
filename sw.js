// Guarda la página en el celular para que abra sin internet. No toca los datos: esos los maneja index.html.
const CACHE = 'alc-pagina-v1', FUENTES = 'alc-fuentes-v1';
const ARCHIVOS = ['./', 'manifest.webmanifest', 'icono-192.png', 'icono-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ARCHIVOS.map(u => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(ks => Promise.all(ks.filter(k => k.startsWith('alc-') && k !== CACHE && k !== FUENTES).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

// Con señal se abre siempre la última versión; sin señal (o si tarda más de 4 s), la guardada.
async function pagina(e) {
  const c = await caches.open(CACHE);
  const red = fetch(e.request.url, { cache: 'no-cache' }).then(async r => {
    if (r.ok && !r.redirected) await c.put('./', r.clone());
    return r;
  });
  e.waitUntil(red.catch(() => {}));
  const guardada = await c.match('./');
  if (!guardada) return red;
  const espera = new Promise(ok => setTimeout(ok, 4000, null));
  const r = await Promise.race([red.catch(() => null), espera]);
  return r && r.ok ? r : guardada;
}
async function guardado(req, nombre) {
  const c = await caches.open(nombre);
  const g = await c.match(req);
  if (g) return g;
  const r = await fetch(req);
  if (r.ok || r.type === 'opaque') await c.put(req, r.clone());
  return r;
}
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  const u = new URL(e.request.url);
  if (e.request.mode === 'navigate') { e.respondWith(pagina(e)); return; }
  if (/^fonts\.(googleapis|gstatic)\.com$/.test(u.hostname)) { e.respondWith(guardado(e.request, FUENTES)); return; }
  if (u.origin === location.origin && /\/(manifest\.webmanifest|icono-\d+\.png)$/.test(u.pathname)) e.respondWith(guardado(e.request, CACHE));
});
