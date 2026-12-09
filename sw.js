const CACHE_NAME = 'vish-site-ledger-v18';
const META_CACHE = 'sl-notif-meta-v1';
const APP_SHELL = [
  './',
  './index.html',
  './manifest.webmanifest',
  './icons/logo.png',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/icon-maskable-512.png',
  './icons/apple-touch-icon.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => Promise.all(APP_SHELL.map((u) => cache.add(new Request(u, { cache: 'reload' })))))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE_NAME && k !== META_CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);

  // Never intercept cross-origin API calls (e.g. Google Apps Script) or cache-busted requests
  if (url.origin !== self.location.origin || url.searchParams.has('_t') || url.searchParams.has('_v')) {
    return;
  }

  // Network-first for navigation / HTML so pushed updates arrive immediately when online
  const isHtml = req.mode === 'navigate' || url.pathname === '/' || url.pathname.endsWith('/index.html') || url.pathname.endsWith('/');
  if (isHtml) {
    const netReq = req.mode === 'navigate' ? new Request(req.url, { cache: 'no-store' }) : req;
    event.respondWith(
      fetch(netReq)
        .then((res) => {
          if (res && res.ok) {
            const copy1 = res.clone();
            const copy2 = res.clone();
            event.waitUntil(
              caches.open(CACHE_NAME).then((cache) => Promise.all([
                cache.put('./index.html', copy1),
                cache.put('./', copy2)
              ]))
            );
          }
          return res;
        })
        .catch(() => caches.open(CACHE_NAME).then((cache) => cache.match(req).then((cached) => cached || cache.match('./index.html') || cache.match('./'))))
    );
    return;
  }

  // Stale-while-revalidate for static assets (manifest, icons)
  event.respondWith(
    caches.open(CACHE_NAME).then((cache) => cache.match(req).then((cached) => {
      const networkFetch = fetch(req)
        .then((res) => {
          if (res && res.ok) {
            cache.put(req, res.clone());
          }
          return res;
        })
        .catch(() => cached);
      if (cached) {
        event.waitUntil(networkFetch);
        return cached;
      }
      return networkFetch;
    }))
  );
});

self.addEventListener('push', (event) => {
  let data = {};
  try { data = event.data ? event.data.json() : {}; } catch (e) {
    data = { body: event.data ? event.data.text() : '' };
  }
  const title = data.title || 'VishLedger';
  const resolvedUrl = data.url || (data.tag === 'sl-unassigned-site' ? './?action=assign' : './');
  event.waitUntil(
    self.registration.showNotification(title, {
      body: data.body || 'New update',
      icon: './icons/icon-192.png',
      badge: './icons/icon-192.png',
      tag: data.tag || 'sl-push',
      renotify: true,
      data: { url: resolvedUrl, tag: data.tag || '' }
    })
  );
});

self.addEventListener('notificationclick', (event) => {
  event.notification.close();
  const targetUrl = (event.notification.data && event.notification.data.url) || './';
  const notifTag = (event.notification.data && event.notification.data.tag) || event.notification.tag || '';
  event.waitUntil(
    clients.matchAll({ type: 'window', includeUncontrolled: true }).then((list) => {
      for (const client of list) {
        if (client.url.indexOf('/vish-contractors-ledger') !== -1 || client.url.indexOf(self.registration.scope) === 0) {
          if (notifTag === 'sl-unassigned-site' || targetUrl.indexOf('action=assign') !== -1) {
            try { client.postMessage({ type: 'SL_ALERT_ACTION', action: 'assign' }); } catch (_) {}
          }
          if ('focus' in client) return client.focus();
        }
      }
      if (clients.openWindow) return clients.openWindow(targetUrl);
    })
  );
});

self.addEventListener('periodicsync', (event) => {
  if (event.tag !== 'sl-bg-sync') return;
  event.waitUntil((async () => {
    try {
      const mCache = await caches.open(META_CACHE);
      const mRes = await mCache.match('./_notif_meta.json');
      if (!mRes) return;
      const meta = await mRes.json();
      if (!meta || !meta.hajiriUrl) return;
      const res = await fetch(meta.hajiriUrl + (meta.hajiriUrl.includes('?') ? '&' : '?') + '_t=' + Date.now(), { cache: 'no-store' });
      if (!res.ok) return;
      const hj = await res.json();
      const workers = Array.isArray(hj && hj.workers) ? hj.workers : [];
      const wSites = (meta && meta.workerSites && typeof meta.workerSites === 'object') ? meta.workerSites : {};
      let pend = 0;
      const unassigned = [];
      workers.forEach((w) => {
        if (!w || w.isClosed) return;
        const p = w.pendingAttendance || {};
        Object.keys(p).forEach((k) => { if (p[k] !== null && p[k] !== undefined) pend++; });
        const hasAtt = w.attendance && Object.keys(w.attendance).length > 0;
        if (!wSites[w.id] && hasAtt) {
          unassigned.push(String(w.nameEn || w.name || w.nameHi || 'Worker'));
        }
      });
      const prevPend = meta.lastPendingCount || 0;
      const prevUn = meta.lastUnassignedSig || '';
      const nextUn = unassigned.join(',');
      if (pend !== prevPend || nextUn !== prevUn) {
        meta.lastPendingCount = pend;
        meta.lastUnassignedSig = nextUn;
        await mCache.put('./_notif_meta.json', new Response(JSON.stringify(meta)));
      }
      if (unassigned.length === 0) {
        const oldUn = await self.registration.getNotifications({ tag: 'sl-unassigned-site' });
        oldUn.forEach((n) => n.close());
      } else if (nextUn !== prevUn) {
        await self.registration.showNotification('Assign Site', {
          body: unassigned.join(', '),
          icon: './icons/icon-192.png',
          badge: './icons/icon-192.png',
          tag: 'sl-unassigned-site',
          renotify: true,
          data: { url: './?action=assign', tag: 'sl-unassigned-site' }
        });
      }
      if (pend === 0) {
        for (const t of ['sl-hj-pend', 'sl-hj-pending']) {
          const oldPend = await self.registration.getNotifications({ tag: t });
          oldPend.forEach((n) => n.close());
        }
      } else if (pend > prevPend) {
        await self.registration.showNotification('Hajiri Approval', {
          body: `${pend} waiting`,
          icon: './icons/icon-192.png',
          badge: './icons/icon-192.png',
          tag: 'sl-hj-pending',
          renotify: true,
          data: { url: './' }
        });
      }
    } catch (_) {}
  })());
});
