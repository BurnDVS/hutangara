const CACHE = 'hutangara-shell-v1';
const SHELL = ['./', './manifest.webmanifest', './icon.svg'];
self.addEventListener('install', event => {
  event.waitUntil(caches.open(CACHE).then(cache => cache.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', event => {
  event.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(key => key.startsWith('hutangara-shell-') && key !== CACHE).map(key => caches.delete(key)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', event => {
  const url = new URL(event.request.url);
  const scope = self.registration.scope;
  if (event.request.method !== 'GET' || url.search || !SHELL.some(path => new URL(path, scope).href === url.href)) return;
  event.respondWith(fetch(event.request).catch(async () => (await caches.open(CACHE)).match(event.request)));
});
