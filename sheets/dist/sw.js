const CACHE = 'agentic-sheets-static-c56c59374a35805b2a7702ef';
const ASSETS = ["./index.html","./core.mjs","./schema.mjs","./formula.mjs","./storage.mjs","./manifest.webmanifest","./shared-ui-profile.css","./floating-panel.js","./panel-section.js","./collection-layout.js","./skills-commands.js","./toolbar-icons.js","./icons.json","./floating-panel.mjs","./LICENSE","./LICENSE.design-system","./LICENSE.base","./artifact-manifest.json"];
const PACKED = {"browser-data-view.js":"df3a71ec0d78d7b414db45e87ee250fbd144f9da0344dff065d29c7a15a059dd","browser-data-view.css":"617630d50cd66a62ef3561da6f7ecb17bf9eff3756145c317419c382b5aa65ca","styles.css":"2d529db9b1c38eaa25cbcdadc3c2b668d30e5c1ae5384df9541d3ab365f74067","app.mjs":"6452bed51e00513ac4c82356a95df5cedf9c5831f9a69ebac6ac92163abc18a1","record-views.mjs":"a691bb8c58b6b1f5c26a4b25b9f78877a0c34bd791cf3e92387b7ab8917ea00e","formula-catalog.mjs":"976fd8dfc16d323bbf0b99f1e130716f8855dd0f7d065e2e43e6be7b9a186951","formula-parser.mjs":"a18466a65ff552250eb6ddc74e3d3e37ae3c74aef2b76d50bd7066c91c9c5bca","formula-engine.mjs":"bca1fc9b127952a88213193c57418264446b8a24781c41c121832ba6abab2a46","formula-v1.mjs":"a00fd7813baf8369efb0d01b258861c663cf35d74d7e0c0bbf6fcba866e00774","formula-stats.mjs":"7010801fa9e981ca0e45f6ace7ec7e6426eff5ac73446729d6f263993b6892d2","workbook-model.mjs":"c73a62c5aa0db7f7a1adbefe993a98ff290d11e556bd61e654391279e7e7c7c2","facade.mjs":"47f858b469e2d278b501de9aa048cdc0d44942e8b5f31e81dffebb9611d286a0","exchange.mjs":"586f08e42a9740b0f93977c1be4617819a3a152d0288be6e0f924f3bcd61901d","workbench.mjs":"81d46a77819b157cc1c4ad741d80a9232ea1af88744e0f515c77520dd2370b6a"};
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
