// vytváří build.py
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('push', e => e.waitUntil(self.registration.showNotification('Učení hrou', { body: "Myška už se nudí, dáme pět minut učení?", icon: '/ikony/amelka-192.png', tag: 'pripominka', lang: 'cs' })));
self.addEventListener('notificationclick', e => {
  e.notification.close();
  e.waitUntil(self.clients.matchAll({ type: 'window' }).then(l => l.length ? l[0].focus() : self.clients.openWindow('/amelka/')));
});
