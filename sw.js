const CACHE_NAME = 'courier-printer-v24';
const CDN_CACHE_NAME = 'courier-printer-cdn-v1';
const LOCAL_ASSETS = [
    './',
    './index.html',
    './style.css',
    './db.js',
    './cloud.js',
    './ui.js',
    './script.js',
    './manifest.json',
    './icon-192.png',
    './icon-512.png'
];
const CDN_ASSETS = [
    'https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap',
    'https://fonts.googleapis.com/css2?family=Material+Symbols+Rounded:opsz,wght,FILL,GRAD@24,400,1,0',
    'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js',
    'https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.6.0/mammoth.browser.min.js',
    'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js',
    'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js',
    'https://cdnjs.cloudflare.com/ajax/libs/qrcode-generator/1.4.4/qrcode.min.js'
];
self.addEventListener('install', (event) => {
    event.waitUntil((async () => {
        const appCache = await caches.open(CACHE_NAME);
        await Promise.all(LOCAL_ASSETS.map((url) => appCache.add(new Request(url, { cache: 'reload' })).catch(() => {})));
        const cdnCache = await caches.open(CDN_CACHE_NAME);
        await Promise.all(CDN_ASSETS.map(async (url) => {
            const existing = await cdnCache.match(url);
            if (existing) return;
            try {
                const res = await fetch(new Request(url, { cache: 'reload' }));
                if (res && (res.ok || res.type === 'opaque')) await cdnCache.put(url, res);
            } catch (e) {}
        }));
        await self.skipWaiting();
    })());
});
self.addEventListener('activate', (event) => {
    event.waitUntil(
        caches.keys().then((keys) =>
            Promise.all(keys.filter((k) => k !== CACHE_NAME && k !== CDN_CACHE_NAME).map((k) => caches.delete(k)))
        ).then(() => self.clients.claim())
    );
});
self.addEventListener('fetch', (event) => {
    if (event.request.method !== 'GET') return;
    const url = event.request.url;
    if (url.includes('accounts.google.com') || url.includes('googleapis.com') || url.includes('postalpincode.in') || url.includes('openstreetmap.org') || url.includes('zippopotam.us')) {
        return;
    }
    const isCdn = url.includes('cdnjs.cloudflare.com') || url.includes('fonts.googleapis.com') || url.includes('fonts.gstatic.com');
    if (isCdn) {
        event.respondWith(
            caches.open(CDN_CACHE_NAME).then((cache) =>
                cache.match(event.request).then((cached) => {
                    if (cached) return cached;
                    return fetch(event.request).then((res) => {
                        if (res && (res.ok || res.type === 'opaque')) cache.put(event.request, res.clone());
                        return res;
                    }).catch(() => cached);
                })
            )
        );
        return;
    }
    event.respondWith(
        fetch(event.request).then((res) => {
            if (res && res.status === 200 && res.type === 'basic') {
                const copy = res.clone();
                caches.open(CACHE_NAME).then((cache) => cache.put(event.request, copy));
            }
            return res;
        }).catch(() => caches.match(event.request, { ignoreSearch: true }))
    );
});
