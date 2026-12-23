/* Viabilidade de Projetos — funciona sem rede depois da primeira visita.
   Só guarda o código da app (HTML, CSS, JS, ícones, letra) e o exemplo público da Lavandaria. Nunca guarda os Excel importados: esses são lidos no browser e não passam por aqui. */
const VERSAO = 'vp-20261223b';
const BASE = ['./', 'index.html', 'manifest.webmanifest', 'prod/processo.html', 'icons/icon.svg', 'icons/icon-192.png', 'icons/icon-512.png', 'exemplos/Lavandaria_HO_III.xlsx',
  'css/app.css?v=20261223b', 'js/formula.js?v=20261223b', 'js/funcs.js?v=20261223b', 'js/engine.js?v=20261223b', 'js/xlsx.js?v=20261223b', 'js/contract.js?v=20261223b', 'js/risco.js?v=20261223b', 'js/auto.js?v=20261223b', 'js/app.js?v=20261223b', 'js/present.js?v=20261223b'];
self.addEventListener('install', e => { e.waitUntil(caches.open(VERSAO).then(c => c.addAll(BASE)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSAO).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const r = e.request; if(r.method !== 'GET') return;
  const u = new URL(r.url), fonte = /fonts\.(googleapis|gstatic)\.com$/.test(u.hostname);
  if(u.origin !== location.origin && !fonte) return;
  // páginas: rede primeiro (para apanhar versões novas), cache se não houver rede
  if(r.mode === 'navigate'){ e.respondWith(fetch(r).then(res => { const c = res.clone(); caches.open(VERSAO).then(k => k.put(r, c)); return res; }).catch(() => caches.match(r).then(x => x || caches.match('index.html')))); return; }
  // código e letra: cache primeiro
  e.respondWith(caches.match(r).then(x => x || fetch(r).then(res => { if(res.ok || res.type === 'opaque'){ const c = res.clone(); caches.open(VERSAO).then(k => k.put(r, c)); } return res; })));
});
