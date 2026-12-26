/* Lets the app open without a signal. js/app.js puts one complete copy of the app in a cache named bsm-<test or live>-app-<version>;
   this only hands it out. The page itself comes from the internet when that works within 5 seconds, so updates still arrive. */
const HOME = new URL('./', self.location).pathname, PAGE = new URL('./kept-page', self.location).href;
async function kept(key) {
  const names = (await caches.keys()).filter(n => /^bsm-(?:\w+-)?app-\d+$/.test(n)).sort((a, b) => b.split('-').pop() - a.split('-').pop());
  for (const n of names) {
    const c = await caches.open(n);
    if (!await c.match(PAGE)) continue;   // that copy isn't complete
    const r = await c.match(key);
    if (r) return r;
  }
}
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return;
  if (e.request.mode === 'navigate') {
    if (url.pathname !== HOME && url.pathname !== `${HOME}index.html`) return;
    const net = fetch(e.request);
    const slow = new Promise(r => setTimeout(r, 5000)).then(() => kept(PAGE));
    e.respondWith(Promise.race([net, slow.then(r => r || net)]).catch(async err => { const r = await kept(PAGE); if (r) return r; throw err; }));
  } else if (url.searchParams.has('v')) e.respondWith(kept(url.href).then(r => r || fetch(e.request)));
});
