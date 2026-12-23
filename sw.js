// Central de Obras ERP – service worker mínimo.
// Não guarda nada em cache: o app sempre busca a versão mais nova do site e da planilha.
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', e => {
  if (new URL(e.request.url).origin !== self.location.origin) return; // planilha e CDN: o navegador cuida
  e.respondWith(fetch(e.request));
});
