// Upozornění pro rodiče. Signál přijde bez obsahu, text si telefon vyzvedne u skriptu v tabulce.
const SBER = 'https://script.google.com/macros/s/AKfycbxOxIRKrLqqp7Dg18f2xS7hN-Dahbn_AbmO3KOoMuBpw0x6t6n70ngX9ghF2dDs4Zuxxg/exec';
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
async function text() {
  const p = await self.registration.pushManager.getSubscription();
  const r = await fetch(SBER, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ zpravaPro: p.endpoint }) });
  return (await r.json()).text;
}
self.addEventListener('push', e => e.waitUntil(
  Promise.race([text().catch(() => ''), new Promise(r => setTimeout(r, 10000, ''))])
    .then(t => self.registration.showNotification('Učení hrou', { body: t || 'Je tu novinka o cvičení, otevři přehled.', icon: '/ikony/rodice-192.png', lang: 'cs' }))
));
self.addEventListener('notificationclick', e => {
  e.notification.close();
  e.waitUntil(self.clients.matchAll({ type: 'window' }).then(l => l.length ? l[0].focus() : self.clients.openWindow('/rodice/')));
});
