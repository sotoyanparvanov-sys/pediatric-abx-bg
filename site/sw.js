/* Офлайн режим. Обвивката (HTML, шрифтове, иконки) – от кеша, обновява се във фона.
   Данните (data/app.json) – първо от мрежата (до 4 s), иначе запазеното копие.
   При нова версия на данните страницата показва „Има обновени данни“. */
const SHELL = 'abx-shell-v1', DATA = 'abx-data';
const SHELL_FILES = ['./', 'index.html', 'manifest.webmanifest', 'fonts/fonts.css',
  'fonts/ibm-plex-sans-cyrillic-400-normal.woff2', 'fonts/ibm-plex-sans-latin-400-normal.woff2',
  'fonts/ibm-plex-sans-cyrillic-500-normal.woff2', 'fonts/ibm-plex-sans-latin-500-normal.woff2',
  'fonts/ibm-plex-sans-cyrillic-600-normal.woff2', 'fonts/ibm-plex-sans-latin-600-normal.woff2',
  'fonts/ibm-plex-sans-cyrillic-700-normal.woff2', 'fonts/ibm-plex-sans-latin-700-normal.woff2',
  'fonts/literata-cyrillic-600-normal.woff2', 'fonts/literata-latin-600-normal.woff2',
  'fonts/literata-cyrillic-700-normal.woff2', 'fonts/literata-latin-700-normal.woff2',
  'icons/icon.svg', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/icon-180.png'];
const DATA_URL = new URL('data/app.json', self.registration.scope).href;

self.addEventListener('install', e => {
  e.waitUntil(Promise.all([
    caches.open(SHELL).then(c => c.addAll(SHELL_FILES)),
    caches.open(DATA).then(c => c.add(DATA_URL)),
  ]).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== SHELL && k !== DATA).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

async function dataFirst(req) {
  const cache = await caches.open(DATA);
  const cached = await cache.match(DATA_URL);
  const net = fetch(req, { cache: 'no-cache' }).then(async res => {
    if (res.ok) {
      const copy = res.clone();
      await cache.put(DATA_URL, res.clone());
      if (cached) {
        const [a, b] = await Promise.all([cached.clone().json().catch(() => null), copy.json().catch(() => null)]);
        if (a && b && a.meta.version !== b.meta.version) {
          (await self.clients.matchAll()).forEach(c => c.postMessage({ type: 'data-updated', version: b.meta.version }));
        }
      }
    }
    return res;
  });
  if (!cached) return net;
  const timeout = new Promise(r => setTimeout(() => r(null), 4000));
  return (await Promise.race([net.catch(() => null), timeout])) || cached;
}

async function shellFirst(req) {
  const cache = await caches.open(SHELL);
  const cached = await cache.match(req, { ignoreSearch: true });
  const net = fetch(req).then(res => { if (res.ok && res.type === 'basic') cache.put(req, res.clone()); return res; }).catch(() => null);
  return cached || (await net) || (req.mode === 'navigate' ? cache.match('index.html') : Response.error());
}

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return;
  if (url.href.split('?')[0] === DATA_URL) return e.respondWith(dataFirst(e.request));
  e.respondWith(shellFirst(e.request));
});
