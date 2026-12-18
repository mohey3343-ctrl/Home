/* برج الأندلس — شغّال من غير نت
   الصفحة نفسها: من النت الأول (عشان أي تحديث يوصل على طول)، ولو مفيش نت أو النت بطيء أوي ← النسخة المتخزّنة على الجهاز.
   الخطوط ومكتبة الصور: من التخزين لو موجودة. بيانات جوجل شيت (script.google.com) مش بتعدّي من هنا خالص. */
const CACHE = 'burj-app-v1';
const PAGE = './index.html';

self.addEventListener('install', e=>{
  e.waitUntil(caches.open(CACHE).then(c=> c.addAll(['./', PAGE])).then(()=> self.skipWaiting()));
});
self.addEventListener('activate', e=>{
  e.waitUntil(caches.keys()
    .then(keys=> Promise.all(keys.filter(k=> k !== CACHE).map(k=> caches.delete(k))))
    .then(()=> self.clients.claim()));
});

function networkFirst(req){
  const net = fetch(req).then(res=>{
    if(res && res.ok){ const copy = res.clone(); caches.open(CACHE).then(c=> c.put(req, copy)); }
    return res;
  });
  const fallback = ()=> caches.match(req, {ignoreSearch: true}).then(hit=> hit || caches.match(PAGE));
  // نت بطيء أوي: بعد 6 ثواني نفتح من النسخة المتخزّنة، والنسخة الجديدة بتتحفظ لما توصل
  const slow = new Promise(resolve=> setTimeout(()=> fallback().then(hit=> hit && resolve(hit)), 6000));
  return Promise.race([net.catch(fallback), slow]);
}
function cacheFirst(req){
  return caches.match(req).then(hit=> hit || fetch(req).then(res=>{
    if(res && (res.ok || res.type === 'opaque')){ const copy = res.clone(); caches.open(CACHE).then(c=> c.put(req, copy)); }
    return res;
  }));
}

self.addEventListener('fetch', e=>{
  const req = e.request;
  if(req.method !== 'GET') return;
  const url = new URL(req.url);
  if(url.origin === self.location.origin){ e.respondWith(networkFirst(req)); return; }
  if(/(^|\.)fonts\.(googleapis|gstatic)\.com$|(^|\.)cdnjs\.cloudflare\.com$/.test(url.hostname)) e.respondWith(cacheFirst(req));
});
