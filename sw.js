const CACHE_NAME = 'spmu-pwa-v22';
const CORE_ASSETS = ['./scan.html', './index.html', './config.js', './manifest.json', './icon.svg', './icon-192.png', './icon-512.png', './apple-touch-icon.png', './logoสพมai.png'];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(CORE_ASSETS)).then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const url = event.request.url;
  // ไม่แคช API ของ Google Apps Script และแผนที่เรียลไทม์
  if (event.request.method !== 'GET' || url.includes('script.google.com') || url.includes('script.googleusercontent.com')) {
    return;
  }
  // Network-First เพื่อให้เห็นอัปเดตจาก GitHub Pages ทันที และยังเปิดเปลือกแอปได้ตอนออฟไลน์
  event.respondWith(
    fetch(event.request)
      .then((res) => {
        if (res && res.status === 200 && url.startsWith(self.location.origin)) {
          const clone = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
        }
        return res;
      })
      .catch(() => caches.match(event.request))
  );
});