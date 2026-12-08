/* Service Worker — แอปแจ้งตัดหญ้า ทต.ท่าวังทอง
   กลยุทธ์: ไฟล์ของแอปเอง = ลองเน็ตก่อน (ได้เวอร์ชันล่าสุดเสมอ) ถ้าเน็ตไม่มี/ช้าเกิน 6 วิ ใช้ที่แคชไว้
            ไลบรารี/ฟอนต์จาก CDN = ใช้ที่แคชก่อน
            การเรียก API (script.google.com) และกระเบื้องแผนที่ = ไม่แคชเลย (ข้อมูลต้องสดเสมอ)
   ทุกครั้งที่แก้ไฟล์ในแอป ให้เปลี่ยนเลข VERSION ด้านล่าง เพื่อล้างแคชเก่า */
const VERSION = 'twt-2026-12-04-1';
const SHELL = [
  './', './index.html', './admin.html', './config.js', './gas-shim.js', './pwa.js',
  './manifest.webmanifest', './icons/icon-192.png', './icons/icon-512.png', './icons/apple-touch-icon.png'
];
const CDN_HOSTS = ['fonts.googleapis.com', 'fonts.gstatic.com', 'cdn.jsdelivr.net', 'cdnjs.cloudflare.com', 'unpkg.com'];

self.addEventListener('install', e => {
  e.waitUntil((async () => {
    const c = await caches.open(VERSION);
    await Promise.all(SHELL.map(u => c.add(u).catch(() => {})));   // ไฟล์ไหนโหลดไม่ได้ ไม่ให้ทั้งชุดล้ม
    self.skipWaiting();
  })());
});

self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter(k => k !== VERSION).map(k => caches.delete(k)));
    await self.clients.claim();
  })());
});

function fetchTimeout(req, ms){
  const ctl = new AbortController();
  const t = setTimeout(() => ctl.abort(), ms);
  return fetch(req, {signal: ctl.signal}).finally(() => clearTimeout(t));
}

async function networkFirst(req){
  const cache = await caches.open(VERSION);
  try{
    const res = await fetchTimeout(req, 6000);
    if(res && res.ok) cache.put(req, res.clone());
    return res;
  }catch(err){
    const hit = await cache.match(req, {ignoreSearch: true});
    if(hit) return hit;
    if(req.mode === 'navigate'){
      const idx = await cache.match('./index.html');
      if(idx) return idx;
    }
    throw err;
  }
}

async function cacheFirst(req){
  const cache = await caches.open(VERSION);
  const hit = await cache.match(req);
  if(hit) return hit;
  const res = await fetch(req);
  if(res && (res.ok || res.type === 'opaque')) cache.put(req, res.clone());
  return res;
}

self.addEventListener('fetch', e => {
  const req = e.request;
  if(req.method !== 'GET') return;                        // POST ไป API ปล่อยผ่านตามปกติ
  const url = new URL(req.url);
  if(url.origin === self.location.origin){ e.respondWith(networkFirst(req)); return; }
  if(CDN_HOSTS.includes(url.hostname)){ e.respondWith(cacheFirst(req).catch(() => fetch(req))); return; }
  // อื่น ๆ (API, แผนที่ OSM/Esri, รูปจาก Drive) → ปล่อยผ่าน ไม่แคช
});
