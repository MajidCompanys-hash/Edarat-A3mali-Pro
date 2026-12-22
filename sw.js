// إدارة أعمالي — يجعل التطبيق يفتح بدون إنترنت
const CACHE = "idarat-a3mali-v145";
const CORE = ["./", "./index.html", "./manifest.webmanifest", "./icons/icon-192.png", "./icons/icon-512.png", "./icons/apple-touch-icon.png"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(CORE)).then(() => self.skipWaiting()));
});
self.addEventListener("message", e => { if (e.data === "skip") self.skipWaiting(); });
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE && k !== "push-cfg").map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  const url = new URL(e.request.url);
  if (e.request.method !== "GET") return;
  // Google sign-in and Drive always go straight to the network
  const isFont = url.host === "fonts.googleapis.com" || url.host === "fonts.gstatic.com";
  if (url.origin !== location.origin && !isFont) return;
  // Update check: always from the network, never cached
  if (url.pathname.endsWith("version.json")) { e.respondWith(fetch(e.request, { cache: "no-store" })); return; }
  // App page: network first so updates arrive, cache when offline
  if (e.request.mode === "navigate" || url.pathname.endsWith("index.html")) {
    e.respondWith(fetch(e.request, { cache: "no-cache" }).then(r => { if (r.ok) { const c = r.clone(); caches.open(CACHE).then(x => x.put("./index.html", c)); } return r; }).catch(() => caches.match("./index.html")));
    return;
  }
  // Icons and fonts: cache first
  {
    e.respondWith(caches.match(e.request).then(hit => hit || fetch(e.request).then(r => { if (r.ok || r.type === "opaque") { const c = r.clone(); caches.open(CACHE).then(x => x.put(e.request, c)); } return r; })));
  }
});

/* ---- notifications (Web Push): the push carries nothing; the phone asks the server what's new, then shows it ---- */
const PSC=async()=>{try{const c=await caches.open("push-cfg");const r=await c.match("cfg");return r?await r.json():{}}catch(e){return{}}};
self.addEventListener("push",e=>{e.waitUntil((async()=>{const cfg=await PSC();let l=[];
 if(cfg.api&&cfg.id){try{const r=await fetch(cfg.api+(cfg.api.includes("?")?"&":"?")+"action=pushmsg&id="+encodeURIComponent(cfg.id)+"&t="+Date.now(),{cache:"no-store"});const j=await r.json();l=j.l||[]}catch(err){}}
 if(!l.length)l=[{t:"🔔 إشعار جديد",b:"اضغط للاطلاع",u:{}}];
 for(const m of l.slice(-3))await self.registration.showNotification(m.t||"🔔",{body:m.b||"",icon:cfg.icon||"icons/icon-192.png",badge:cfg.icon||"icons/icon-192.png",tag:m.tag||undefined,renotify:!!m.tag,dir:"rtl",lang:"ar",data:{u:m.u||{},r:m.r||""},vibrate:[80,40,80]});
 try{if(self.navigator&&"setAppBadge"in self.navigator)self.navigator.setAppBadge(l.length)}catch(err){}})())});
self.addEventListener("notificationclick",e=>{e.notification.close();e.waitUntil((async()=>{const cfg=await PSC();const d=e.notification.data||{};const u=d.u||{};const scope=self.registration.scope;
 let url=u.url||"";if(!url){const base=(cfg.urls||{})[d.r]||scope;const x=new URL(base,scope);if(d.r==="o"){if(u.go)x.searchParams.set("go",u.go)}else{if(u.pd)x.searchParams.set("pd",u.pd);if(u.st)x.searchParams.set("st",u.st);if(u.v)x.searchParams.set("tab",u.v)}url=x.href}
 const cs=await clients.matchAll({type:"window",includeUncontrolled:true});for(const c of cs){if(c.url.startsWith(scope)&&"navigate"in c){try{await c.focus();await c.navigate(url);return}catch(err){}}}return clients.openWindow(url)})())});
