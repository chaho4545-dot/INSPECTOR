/* 검사원 자격인증 서비스 워커 — 자동 생성 (버전 3716156a4d) */
const VERSION='qe-3716156a4d';
const PRECACHE=["./", "index.html", "manifest.webmanifest", "icons/icon-180.png", "icons/icon-192.png", "icons/icon-512.png", "icons/maskable-192.png", "icons/maskable-512.png", "img/a_4m.jpg", "img/a_cal.jpg", "img/a_gate.jpg", "img/a_label.jpg", "img/a_photoA.jpg", "img/a_photoB.jpg", "img/g_2109694.jpg", "img/g_2188226.jpg", "img/g_2188408.jpg", "img/g_2219013.jpg", "img/g_2219392.jpg", "img/g_240127.jpg", "img/g_b240113.jpg", "img/g_d260240.jpg", "img/g_v600.jpg", "img/k_drawing.jpg", "img/k_nozzle.jpg", "img/k_sprue.jpg", "img/lg11.jpg", "img/lg12.jpg", "img/lg13.jpg", "img/lg14.jpg", "img/lg15.jpg", "img/lg16.jpg", "img/lg17.jpg", "img/lg18.jpg", "img/lg19.jpg", "img/lg20.jpg", "img/plate_b1.jpg", "img/plate_b2.jpg", "img/plate_b3.jpg", "img/plate_b4.jpg", "img/plate_c1.jpg", "img/plate_c2.jpg", "img/plate_c3.jpg", "img/plate_c4.jpg", "img/sm11.jpg", "img/sm12.jpg", "img/sm13.jpg", "img/sm14.jpg", "img/sm15.jpg", "img/sm16.jpg", "img/sm17.jpg", "img/sm18.jpg", "img/sm19.jpg", "img/sm20.jpg"];
self.addEventListener('install',e=>{e.waitUntil(caches.open(VERSION).then(c=>c.addAll(PRECACHE)).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==VERSION&&k.startsWith('qe-')).map(k=>caches.delete(k)))).then(()=>self.clients.claim()))});
const CDN=/^https:\/\/(www\.gstatic\.com\/firebasejs|cdn\.jsdelivr\.net|fonts\.(googleapis|gstatic)\.com)\//;
self.addEventListener('fetch',e=>{
  const req=e.request;if(req.method!=='GET')return;
  const url=new URL(req.url);
  if(url.origin===location.origin){
    if(url.pathname.startsWith('/api/'))return;                       // 사내 서버 API는 캐시하지 않음
    if(req.mode==='navigate'||url.pathname.endsWith('/')||url.pathname.endsWith('.html')){ // 화면: 네트워크 우선
      e.respondWith(fetch(req).then(r=>{const c=r.clone();caches.open(VERSION).then(x=>x.put('index.html',c));return r}).catch(()=>caches.match('index.html')));return}
    e.respondWith(caches.match(req,{ignoreSearch:true}).then(hit=>hit||fetch(req).then(r=>{if(r.ok){const c=r.clone();caches.open(VERSION).then(x=>x.put(req,c))}return r})));return}
  if(CDN.test(req.url)){                                               // Firebase SDK·엑셀·글꼴: 캐시 우선
    e.respondWith(caches.match(req).then(hit=>hit||fetch(req).then(r=>{const c=r.clone();caches.open(VERSION).then(x=>x.put(req,c));return r})))}
  // Firestore·인증 통신은 그대로 통과 (오프라인 저장은 Firestore가 자체 처리)
});
