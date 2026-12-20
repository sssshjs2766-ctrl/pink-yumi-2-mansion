/* 핑크유미2 저택 PWA 서비스 워커
   - 앱 셸(HTML·manifest·이미지)을 캐시해서 오프라인에서도 열린다.
   - HTML·manifest·sw는 네트워크 우선(업데이트 즉시 반영), 이미지는 캐시 우선.
   - 코드를 고쳐 push하면 CACHE 버전을 올려 새 캐시로 바꾼다. */
const CACHE = 'pinkyumi2-mansion-v2';
const ASSETS = [
  './',
  './index.html',
  './apps-script/Code.gs',
  './manifest.webmanifest',
  './icon-192.png',
  './icon-512.png',
  './mansion_bg_v2.png',
  './char_boss.png',
  './char_boss_v2.png',
  './char_pink1.png',
  './char_pink2.png',
  './char_yumi.png',
  './stand_boss.png',
  './stand_pink1.png',
  './stand_pink2.png',
  './stand_yumi.png',
  './walk_boss_1.png',
  './walk_boss_2.png',
  './walk_boss_3.png',
  './walk_boss_4.png',
  './walk_pink1_1.png',
  './walk_pink1_2.png',
  './walk_pink1_3.png',
  './walk_pink1_4.png',
  './walk_pink2_1.png',
  './walk_pink2_2.png',
  './walk_pink2_3.png',
  './walk_pink2_4.png',
  './walk_yumi_1.png',
  './walk_yumi_2.png',
  './walk_yumi_3.png',
  './walk_yumi_4.png'
];

self.addEventListener('install', (e) => {
  e.waitUntil(
    caches.open(CACHE)
      .then((c) => c.addAll(ASSETS))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;

  const isImage = /\.(png|jpe?g|webp|gif|svg|ico)$/i.test(url.pathname);
  if (isImage) {
    /* 이미지는 캐시 우선, 없으면 네트워크에서 받아 캐시에 넣는다 */
    e.respondWith(
      caches.match(req).then((hit) => hit || fetch(req).then((res) => {
        if (res && res.ok) {
          const copy = res.clone();
          caches.open(CACHE).then((c) => c.put(req, copy));
        }
        return res;
      }))
    );
    return;
  }

  /* HTML·manifest 등은 네트워크 우선 → 실패(오프라인) 시 캐시 */
  e.respondWith(
    fetch(req).then((res) => {
      if (res && res.ok) {
        const copy = res.clone();
        caches.open(CACHE).then((c) => c.put(req, copy));
      }
      return res;
    }).catch(() => caches.match(req).then((hit) => {
      if (hit) return hit;
      if (req.mode === 'navigate') return caches.match('./index.html');
      return undefined;
    }))
  );
});
