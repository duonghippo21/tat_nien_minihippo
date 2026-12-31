/* Mở game một lần khi có mạng, những lần sau mất mạng vẫn chạy được. Có mạng thì luôn lấy bản mới nhất. */
const KHO = 'quay-so-v3';
const TRANG = new URL('/quay-so', location.origin).href;
const TEP = ['run.webp', 'front.webp', 'logo.webp',
  'dong.webp', 'viking.webp', 'samurai.webp', 'lactuong.webp', 'robot.webp',
  'bac.webp', 'phihanh.webp', 'rongbac.webp', 'vang.webp', 'hoangde.webp',
  'fonts/anton-latin-400-normal.woff2',
  'fonts/anton-latin-ext-400-normal.woff2',
  'fonts/anton-vietnamese-400-normal.woff2',
  'fonts/montserrat-latin-600-normal.woff2',
  'fonts/montserrat-latin-800-normal.woff2',
  'fonts/montserrat-latin-ext-600-normal.woff2',
  'fonts/montserrat-latin-ext-800-normal.woff2',
  'fonts/montserrat-vietnamese-600-normal.woff2',
  'fonts/montserrat-vietnamese-800-normal.woff2',
];
/* trang bị chuyển hướng thì chép lại thành phản hồi sạch, trình duyệt mới chịu dùng khi mất mạng */
const sach = async r => r.redirected ? new Response(await r.blob(), { headers: r.headers }) : r;
self.addEventListener('install', e => { self.skipWaiting(); e.waitUntil(caches.open(KHO).then(async c => { await c.addAll(TEP); const r = await fetch(TRANG); if (!r.ok) throw new Error('trang'); await c.put(TRANG, await sach(r)); })); });
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x.startsWith('quay-so-') && x !== KHO).map(x => caches.delete(x)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  const khoa = e.request.mode === 'navigate' ? TRANG : e.request;
  e.respondWith((async () => {
    const kho = await caches.open(KHO), san = await kho.match(khoa);
    const mang = fetch(e.request).then(r => { if (r.ok) sach(r.clone()).then(x => kho.put(khoa, x)); return r; });
    if (!san) return mang;
    mang.catch(() => {});
    return Promise.race([mang.catch(() => san), new Promise(r => setTimeout(() => r(san), 3000))]);
  })());
});
