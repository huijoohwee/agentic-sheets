const CACHE = 'agentic-sheets-static-270482c58162cb8ced523961';
const ASSETS = ["./index.html","./core.mjs","./schema.mjs","./formula.mjs","./storage.mjs","./manifest.webmanifest","./shared-ui-profile.css","./floating-panel.js","./panel-section.js","./collection-layout.js","./skills-commands.js","./toolbar-icons.js","./icons.json","./floating-panel.mjs","./LICENSE","./LICENSE.design-system","./LICENSE.base","./artifact-manifest.json"];
const PACKED = {"browser-data-view.js":"df3a71ec0d78d7b414db45e87ee250fbd144f9da0344dff065d29c7a15a059dd","browser-data-view.css":"617630d50cd66a62ef3561da6f7ecb17bf9eff3756145c317419c382b5aa65ca","styles.css":"2d529db9b1c38eaa25cbcdadc3c2b668d30e5c1ae5384df9541d3ab365f74067","app.mjs":"0b05d447d32cfa66d0b9108ea057eb3c33922fb0331b2fd65dcf3a9b1a5e1337","record-views.mjs":"a691bb8c58b6b1f5c26a4b25b9f78877a0c34bd791cf3e92387b7ab8917ea00e","formula-engine.mjs":"1fb12dabdebf08ecd4619d4d28aaed6a3cf9e237c52f68953d4b8f0f512dbf20","workbook-model.mjs":"922117f8f0b20878c52a82910380e5508e53e9ddd8a90790fc490215dd62c2d2","facade.mjs":"fbf668d3ebe44fc40183847ba07ad9fd6f1a4cd6863416cfa94ae9086d057f97","exchange.mjs":"0436423b0e58d05d3dd0d37479c6c3831c41905d7cbb7d865ece6110f54a30af","workbench.mjs":"011c7e4d0fe2ec8028db608fa22968738d5887e30c03b4e20e08d749e269f60b"};
const scope = new URL(self.registration.scope);
self.addEventListener('install', event => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE);
    await cache.addAll(ASSETS);
    await Promise.all(Object.entries(PACKED).map(async ([name, expected]) => {
      const response = await fetch(new URL(name + '.gz', scope), { cache: 'reload', redirect: 'error' });
      if (!response.ok) throw new Error('Packed asset unavailable: ' + name);
      const body = await new Response(response.body.pipeThrough(new DecompressionStream('gzip'))).arrayBuffer();
      const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', body));
      if (Array.from(digest, byte => byte.toString(16).padStart(2, '0')).join('') !== expected)
        throw new Error('Packed asset integrity failure: ' + name);
      await cache.put(new URL(name, scope), new Response(body, { headers: {
        'Content-Type': name.endsWith('.css') ? 'text/css' : 'text/javascript',
      } }));
    }));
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
    return (await cache.match(navigation ? new URL('index.html', scope).href : request)) ?? fetch(request);
  }));
});
