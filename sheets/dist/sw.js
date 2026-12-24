const CACHE = 'agentic-sheets-static-878405b9f36c6c35a91a253b';
const ASSETS = ["./index.html","./core.mjs","./schema.mjs","./formula.mjs","./storage.mjs","./manifest.webmanifest","./shared-ui-profile.css","./floating-panel.js","./panel-section.js","./collection-layout.js","./skills-commands.js","./toolbar-icons.js","./icons.json","./floating-panel.mjs","./LICENSE","./LICENSE.design-system","./LICENSE.base","./artifact-manifest.json"];
const PACKED = {"browser-data-view.js":"34ac88535efe4608d923d13bcb6b102f7068effa83430336bf4f2d2ee3865362","browser-data-view.css":"33e75e16b06d8f32ea473f4f76533b20e1030677c5cc377db2029889de97c229","styles.css":"ad85079e6f33378028fd223b287cd61442f925a61a0a5979ecc272f6941c21dd","app.mjs":"6452bed51e00513ac4c82356a95df5cedf9c5831f9a69ebac6ac92163abc18a1","record-views.mjs":"a691bb8c58b6b1f5c26a4b25b9f78877a0c34bd791cf3e92387b7ab8917ea00e","toolbar.css":"ed6d0c1d81f3e988e617f24cf9b7d5bdb4c677f5769c7520760c394d05cc7ce7","floating-panel.css":"8712e2d68e1a20e52fb102463a4a5f78454678ca4e02729e5882b3c0093fc9ac","panel-section.css":"21b6026d6b81ba104d35ff9a2489b36d003924ebc40b59a58340f529b0bb371a","collection-layout.css":"b8569d65768e5c288bb2b1e8784d2a304ada4d16f5354ad35ff7a762a59d891a","skills-commands.css":"8f9da9ffbdc942ee9cf87dbac4ef8aa5e52fcf193f9c388b88b5399d7116c67e","formula-catalog.mjs":"976fd8dfc16d323bbf0b99f1e130716f8855dd0f7d065e2e43e6be7b9a186951","formula-parser.mjs":"4c76570dfeb4b39ebb05766054a676672ccd35c0242ccfe9675eef7a780b2f90","formula-engine.mjs":"4abee66d57d11c4b422f2b1b717d65a6002822bdedb27dfcfb9d6f77a3a5495e","formula-v1.mjs":"a00fd7813baf8369efb0d01b258861c663cf35d74d7e0c0bbf6fcba866e00774","formula-stats.mjs":"7010801fa9e981ca0e45f6ace7ec7e6426eff5ac73446729d6f263993b6892d2","workbook-model.mjs":"c2b942becdbf06da64ecac734b269790883f2163a824e3ba78b33b20c78b96c1","facade.mjs":"47f858b469e2d278b501de9aa048cdc0d44942e8b5f31e81dffebb9611d286a0","exchange.mjs":"c91fab4c5cb0c37d3137618049c045a673c915e834e7afa6cdf6341e04550632","csv.mjs":"826620f11353258ecf5e65cd58052bb90c87822af537780986e97c1041b060ab","workbench.mjs":"81d46a77819b157cc1c4ad741d80a9232ea1af88744e0f515c77520dd2370b6a"};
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
