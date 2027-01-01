const CACHE = 'agentic-sheets-static-__CACHE_REVISION__';
const ASSETS = __ASSETS__;
const PACKED = __PACKED__;
// Fetched on first use, then kept with the installed files.
const ON_DEMAND = __ON_DEMAND__;
const scope = new URL(self.registration.scope);
async function unpack(cache, name, expected) {
  const response = await fetch(new URL(name + '.gz', scope), { cache: 'reload', redirect: 'error' });
  if (!response.ok) throw new Error('Packed asset unavailable: ' + name);
  const body = await new Response(response.body.pipeThrough(new DecompressionStream('gzip'))).arrayBuffer();
  const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', body));
  if (Array.from(digest, byte => byte.toString(16).padStart(2, '0')).join('') !== expected)
    throw new Error('Packed asset integrity failure: ' + name);
  await cache.put(new URL(name, scope), new Response(body, { headers: {
    'Content-Type': name.endsWith('.css') ? 'text/css' : name.endsWith('.json') ? 'application/json' : name.endsWith('.html') ? 'text/html; charset=utf-8' : /\.m?js$/.test(name) ? 'text/javascript' : 'text/plain',
  } }));
}
self.addEventListener('install', event => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE);
    await cache.addAll(ASSETS);
    await Promise.all(Object.entries(PACKED).map(([name, expected]) => unpack(cache, name, expected)));
    await self.skipWaiting();
  })());
});
self.addEventListener('activate', event => {
  event.waitUntil(caches.keys().then(names => Promise.all(names.filter(name => name.startsWith('agentic-sheets-static-') && name !== CACHE)
    .map(name => caches.delete(name)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', event => {
  const { request } = event, url = new URL(request.url);
  if (request.method !== 'GET' || url.origin !== scope.origin || !url.pathname.startsWith(scope.pathname)) return;
  event.respondWith(caches.open(CACHE).then(async cache => {
    const navigation = request.mode === 'navigate' && [scope.pathname, `${scope.pathname}index.html`].includes(url.pathname);
    const key = navigation ? new URL('index.html', scope).href : request, cached = await cache.match(key);
    if (cached) return cached;
    const name = url.pathname.slice(scope.pathname.length);
    if (!Object.hasOwn(ON_DEMAND, name)) return fetch(request);
    await unpack(cache, name, ON_DEMAND[name]);
    return cache.match(key);
  }));
});
