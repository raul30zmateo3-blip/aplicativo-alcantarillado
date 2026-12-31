// Guarda la página en el celular para que abra sin internet. No toca los datos: esos los maneja app.js.
const CACHE = 'alc-pagina-v2';
const ARCHIVOS = ['manifest.webmanifest', 'icono-192.png', 'icono-512.png', 'fuentes/inter.woff2', 'fuentes/inter-tight.woff2'];

// Guarda la página junto con el app.js y el estilo.css que pide (?v=N), para no mezclar versiones sin señal.
async function guardarPagina(c, r) {
  if (!r.ok) throw new Error('sin página');
  const partesDe = async p => [...(await p.clone().text()).matchAll(/(?:src|href)="((?:app\.js|estilo\.css)\?v=\d+)"/g)].map(m => new URL(m[1], self.registration.scope).href);
  const partes = await partesDe(r), previa = await c.match('./');
  const sirven = [...partes, ...(previa ? await partesDe(previa) : [])]; // la anterior puede estar abriéndose en este momento
  for (const u of partes) if (!(await c.match(u))) await c.add(new Request(u, { cache: 'reload' }));
  await c.put('./', r);
  for (const k of await c.keys()) if (/\?v=\d+$/.test(k.url) && !sirven.includes(k.url)) await c.delete(k);
}

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(async c => {
    await c.addAll(ARCHIVOS.map(u => new Request(u, { cache: 'reload' })));
    await guardarPagina(c, await fetch('./', { cache: 'reload' }));
  }).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(ks => Promise.all(ks.filter(k => k.startsWith('alc-') && k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

// Con señal se abre siempre la última versión; sin señal (o si tarda más de 4 s), la guardada.
async function pagina(e) {
  const c = await caches.open(CACHE);
  const red = fetch(e.request.url, { cache: 'no-cache' }).then(async r => {
    if (r.ok && !r.redirected) await guardarPagina(c, r.clone()).catch(() => {});
    return r;
  });
  e.waitUntil(red.catch(() => {}));
  const guardada = await c.match('./');
  if (!guardada) return red;
  const espera = new Promise(ok => setTimeout(ok, 4000, null));
  const r = await Promise.race([red.catch(() => null), espera]);
  return r && r.ok ? r : guardada;
}
async function guardado(req) {
  const c = await caches.open(CACHE);
  const g = await c.match(req);
  if (g) return g;
  const r = await fetch(req);
  if (r.ok) await c.put(req, r.clone());
  return r;
}
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  const u = new URL(e.request.url);
  if (e.request.mode === 'navigate') { e.respondWith(pagina(e)); return; }
  if (u.origin === location.origin && /\/(manifest\.webmanifest|icono-\d+\.png|fuentes\/[a-z-]+\.woff2|app\.js|estilo\.css)$/.test(u.pathname)) e.respondWith(guardado(e.request));
});
