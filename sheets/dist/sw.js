const CACHE = 'agentic-sheets-static-a8c542c91b345cf1abb088dd';
const ASSETS = ["./index.html","./formula.mjs","./manifest.webmanifest","./shared-ui-profile.css","./panel-section.js","./icons.json","./floating-panel.mjs","./LICENSE","./LICENSE.design-system","./LICENSE.base","./artifact-manifest.json"];
const PACKED = {"browser-data-view.js":"c290ed21d991db0d43ec98400af67d6fffa1a42469917682075822f5bf656a81","browser-data-view.css":"7951c236377c4d4f7339e9de5ec6e767942a1405e831e87de37723910d9b4ab5","styles.css":"bd25a481e02b1f0391bb854222a300b66055ad2ada251bf769f197e73c58dfc5","app.mjs":"ec2bd818ed9fd1ba32fe8f1ba9fb6d62e5610e0ab8647633b70aab95f13023e9","record-views.mjs":"402689898ead0cbb910ed7213fef4db8ef61736afcb8058222ee2bfd28a83460","core.mjs":"5104bdde81be560ae60b79caefe54a373015d18cf74f38bd4e16194cd45194d0","schema.mjs":"5cd3f00ea10aa6b39e863f2f21c919d5e9c2c6da9a38fc95e3870509ed4411a8","storage.mjs":"574487e709118d28c895cda73a1832bbbfdb495d3d9c2dac22b10ce95de19e8c","collection-layout.js":"ab011eb5a46738179baa0f6144febde811be80df6610b32b8cff38f3dfe0ed8c","floating-panel.js":"f8da1233a39f893deddd5b4472ad3f38dbd71254897c5867f7460439433a1e4a","toolbar-icons.js":"b630a307c79bfcb4bdd8b759e81579d2c747cde3a310a9dcc60d5fdb49179d80","skills-commands.js":"06b51ef98fdaf1d152cb52bc4d52eea03165aea384a64cd78e32cec7aa44388f","toolbar.css":"31cc6f005ca2e2c2516fb7a1b765740a22164b0cff3e3944a575d1a130500eef","floating-panel.css":"a3677962c78b2d9fe19573a58ee9841d79262818aaf5b08d209bbcec83490ee4","panel-section.css":"4b7893bbd2589545632cb73569e0275733a4b04310300fb28ca912d2f15d1c81","collection-layout.css":"4027ff92fec4e8b501c5974a6ae400fa9a8c99e62878a2d025195c2c2ab27491","skills-commands.css":"d503bedbfc7faa4905cc617aee45e53cd28e07d1676afc6e2996d27e1d6f6900","hover.css":"7293388a1834d819bedca41a3b21d477efc404c2e7fb252ce00a9cb32e52b45a","formula-catalog.mjs":"976fd8dfc16d323bbf0b99f1e130716f8855dd0f7d065e2e43e6be7b9a186951","formula-parser.mjs":"bb48498e5215c8d52d1b1592cb0571340ae5ddbc71b5299f4159769fbe4ec468","formula-engine.mjs":"203080cfa7278a778c6e927591486d7c019e10bb9ce37ba75da280f4ad7a6e5f","formula-v1.mjs":"a00fd7813baf8369efb0d01b258861c663cf35d74d7e0c0bbf6fcba866e00774","formula-stats.mjs":"7010801fa9e981ca0e45f6ace7ec7e6426eff5ac73446729d6f263993b6892d2","workbook-model.mjs":"5c212eeb32297fab9b27a45e5f89d163014cb3b10df2d2bf93889feb4ec1326a","structural-edit.mjs":"e09682755d3ec368ebdc24c4409a73e4796d4018b68e913a3ca3c54ad25c4ca4","grid-editing.mjs":"dddde272c25e2882baec718f876d5573f57adbf4f8620664aa332a3698b26c44","sheet-charts.mjs":"d5ecea55cc3ff8fb995975e0d93c34a163478e79083692f5884ae9317f7274aa","table-summary.mjs":"2f15fa92c9a09a02f136336514c6ba0eb968289100852a5e0e14b2e065780b74","table-view.mjs":"a447aea91b1b51e106984c71ad122a8b03e8602b35f0fcde7d6ed1a6fea7da56","grid-panes.mjs":"349d1b356d7ab72bdd1aaa2c99e975b9b0baae9ece2678eb1e885d0a6c213307","facade.mjs":"efb3b2af109b0a42129f48ff82a4441090e328a60be4558f7d01831748545140","exchange.mjs":"92a5c3d01f17d807ff27003498ae75ebf6588fab461c3b6772af9bbf63fe49fa","csv.mjs":"7661debf1881a7bba00110e249eed2062a08714b2fef3be254537c23919333e5","workbench.mjs":"c6011bf8bf8e3ecdfd968c4a20970a02408ad4221ea545b1e9fc5ac984711ae8"};
// Fetched on first use, then kept with the installed files.
const ON_DEMAND = {"presentation.mjs":"923884276e895c89cfa8206cba0c56c698904ea965417ae3b7a09d97b5d55485","graph-slides.mjs":"09f8b349cff5c5bb475861949d9c0d99b6b4538a62efa57aeb956fb2231f8438"};
const scope = new URL(self.registration.scope);
async function unpack(cache, name, expected) {
  const response = await fetch(new URL(name + '.gz', scope), { cache: 'reload', redirect: 'error' });
  if (!response.ok) throw new Error('Packed asset unavailable: ' + name);
  const body = await new Response(response.body.pipeThrough(new DecompressionStream('gzip'))).arrayBuffer();
  const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', body));
  if (Array.from(digest, byte => byte.toString(16).padStart(2, '0')).join('') !== expected)
    throw new Error('Packed asset integrity failure: ' + name);
  await cache.put(new URL(name, scope), new Response(body, { headers: {
    'Content-Type': name.endsWith('.css') ? 'text/css' : 'text/javascript',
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
