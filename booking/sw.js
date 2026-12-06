/* Service worker ของระบบรับข้อมูลยอดจอง (scope: booking/) — V1.40
   หน้าเว็บ: ดึงจากเน็ตก่อน (ได้เวอร์ชันล่าสุดเสมอ) ถ้าออฟไลน์ใช้สำเนาล่าสุด · ข้อมูลยอดจอง (Google Apps Script) ไม่ถูกแคช */
const C = 'hbk-1.40';
const SHELL = ['./', './index.html', './summary.html', './export.html', './manifest-dealer.webmanifest', './manifest-admin.webmanifest', './icons/dealer-192.png', './icons/admin-192.png', '../fonts/aphl-400.woff', '../fonts/aphl-700.woff'];
self.addEventListener('install', e => { e.waitUntil(caches.open(C).then(c => c.addAll(SHELL)).catch(() => {}).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x.startsWith('hbk-') && x !== C).map(x => caches.delete(x)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  e.respondWith(fetch(e.request).then(r => { if (r.ok && !u.pathname.endsWith('config.js')) { const c = r.clone(); caches.open(C).then(x => x.put(e.request, c)); } return r; })
    .catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || (e.request.mode === 'navigate' ? caches.match('./index.html') : Response.error()))));
});
