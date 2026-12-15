/* אלון מורה – שמירת האפליקציה לשימוש בלי אינטרנט ועדכון אוטומטי */
const CACHE = 'alon-moreh-v6';
const PAGE = './index.html';
const SHELL = [PAGE, './manifest.webmanifest', './icon-192.png', './icon-512.png',
  'https://cdn.jsdelivr.net/npm/@hebcal/core@5.8.0/dist/bundle.min.js'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => Promise.all(SHELL.map(u => c.add(new Request(u, {cache: 'reload'})).catch(() => {})))).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});

const timeout = (p, ms) => Promise.race([p, new Promise((_, rej) => setTimeout(() => rej(new Error('timeout')), ms))]);

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  // נתונים מהשרת וקבצים מהדרייב – תמיד מהרשת (האפליקציה שומרת את הנתונים בעצמה)
  if (/script\.google|googleusercontent|drive\.google|googleapis\.com\/upload/.test(url.host + url.pathname)) return;

  // הדף עצמו: קודם מהרשת (כך שעדכונים מגיעים מיד), ובלי אינטרנט – מהעותק השמור
  if (req.mode === 'navigate' || (url.origin === location.origin && /\/(index\.html)?$/.test(url.pathname))) {
    e.respondWith((async () => {
      const c = await caches.open(CACHE);
      try {
        const res = await timeout(fetch(new URL('./index.html?_=' + Date.now(), self.location).href, {cache: 'no-store'}), 5000);
        if (res && res.ok) c.put(PAGE, res.clone());
        return res;
      } catch {
        return (await c.match(PAGE)) || Response.error();
      }
    })());
    return;
  }

  const cacheable = url.origin === location.origin || /cdn\.jsdelivr\.net|fonts\.(googleapis|gstatic)\.com/.test(url.host);
  if (!cacheable) return;
  // קבצים קבועים (ספריות, גופנים, אייקונים): מהשמור מיד, ומתעדכנים ברקע
  e.respondWith(caches.open(CACHE).then(async c => {
    const hit = await c.match(req);
    const net = fetch(req).then(res => { if (res && (res.ok || res.type === 'opaque')) c.put(req, res.clone()); return res; }).catch(() => null);
    if (hit) { e.waitUntil(net); return hit; }
    return (await net) || Response.error();
  }));
});

/* התראות – הודעה שמגיעה מהשרת (מניין חדש, יש מניין, מניין בוטל) */
self.addEventListener('push', e => {
  let d = {};
  try { const j = e.data ? e.data.json() : {}; d = j.data || j.notification || j; } catch { d = {body: e.data ? e.data.text() : ''}; }
  const title = d.title || 'לוח אלון מורה';
  e.waitUntil(self.registration.showNotification(title, {
    body: d.body || '', icon: './icon-192.png', badge: './icon-192.png', dir: 'rtl', lang: 'he',
    tag: d.tag || undefined, renotify: !!d.tag, data: {url: d.url || './#minyan'}
  }));
});
self.addEventListener('notificationclick', e => {
  e.notification.close();
  const url = new URL((e.notification.data && e.notification.data.url) || './#minyan', self.location).href;
  e.waitUntil(self.clients.matchAll({type: 'window', includeUncontrolled: true}).then(list => {
    for (const c of list) if (c.url.startsWith(self.registration.scope)) { c.navigate(url).catch(() => {}); return c.focus(); }
    return self.clients.openWindow(url);
  }));
});
