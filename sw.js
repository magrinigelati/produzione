// Service worker minimo: serve solo a rendere l'app installabile.
// Non salva niente in cache: schede e PIN passano sempre dalla rete.
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', () => {});
