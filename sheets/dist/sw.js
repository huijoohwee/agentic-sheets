const CACHE = 'agentic-sheets-static-08ffa324dafdc1b016b0bfd3';
const ASSETS = ["./index.html","./formula.mjs","./manifest.webmanifest","./shared-ui-profile.css","./floating-panel.js","./panel-section.js","./collection-layout.js","./skills-commands.js","./toolbar-icons.js","./icons.json","./floating-panel.mjs","./LICENSE","./LICENSE.design-system","./LICENSE.base","./artifact-manifest.json"];
const PACKED = {"browser-data-view.js":"1d482ab9f4e0bda0d2f32cfa26e5f827f09a6ee0d19d6f9dcc5fe64d17452960","browser-data-view.css":"33e75e16b06d8f32ea473f4f76533b20e1030677c5cc377db2029889de97c229","styles.css":"5bd72b901f5e2c2fac133933cb932f7a6ee8defa3440f8d115026b7343af6630","app.mjs":"f7055da747ae127f1414f3386d0f765c16d57f3240d10c386064a2245fec0fad","record-views.mjs":"014758b93a8ec89ba90d59f2e2d923b1225fa73339c7c3db36f82334d2cc2ed2","core.mjs":"5104bdde81be560ae60b79caefe54a373015d18cf74f38bd4e16194cd45194d0","schema.mjs":"8e2605a7e175480f60533ee1d6d00f5d2d287d91e67913b67e5305a16cd6c3f7","storage.mjs":"574487e709118d28c895cda73a1832bbbfdb495d3d9c2dac22b10ce95de19e8c","toolbar.css":"67fd916f3044066aa67beeb60012b32efb5f91b541fc8acc8640ce53d52108fb","floating-panel.css":"9a0a385c599e7c151d323ca847e574dd85b1257fa83ce5c1da740222120e8c35","panel-section.css":"4b7893bbd2589545632cb73569e0275733a4b04310300fb28ca912d2f15d1c81","collection-layout.css":"367784c7a522e70f3c0496c5d413d1d1e4b09050637a4423db720f752a6262b0","skills-commands.css":"30e6fbbf80018010d98a4abbd46c3be84e759dd0f4627b9b521e981ba3ff5b1d","hover.css":"7293388a1834d819bedca41a3b21d477efc404c2e7fb252ce00a9cb32e52b45a","formula-catalog.mjs":"976fd8dfc16d323bbf0b99f1e130716f8855dd0f7d065e2e43e6be7b9a186951","formula-parser.mjs":"bb48498e5215c8d52d1b1592cb0571340ae5ddbc71b5299f4159769fbe4ec468","formula-engine.mjs":"7cb658336a139a8ea390fbdf568ad88786cfc0b546f6387625539b84c9ba3862","formula-v1.mjs":"a00fd7813baf8369efb0d01b258861c663cf35d74d7e0c0bbf6fcba866e00774","formula-stats.mjs":"7010801fa9e981ca0e45f6ace7ec7e6426eff5ac73446729d6f263993b6892d2","workbook-model.mjs":"44d7d77dd80615c179f86554c72bfb51013e74f948a58fb6beea0a0d42a1840c","structural-edit.mjs":"e09682755d3ec368ebdc24c4409a73e4796d4018b68e913a3ca3c54ad25c4ca4","grid-editing.mjs":"372f3c476d70c00f4df0f9875d976bb9ee3f990479cc7ec3b435fd8e2e4fca55","sheet-charts.mjs":"d5ecea55cc3ff8fb995975e0d93c34a163478e79083692f5884ae9317f7274aa","table-summary.mjs":"499f40e570b28104e4b181964349ca754639597522cc93502dab824b4aaeac6a","facade.mjs":"47f858b469e2d278b501de9aa048cdc0d44942e8b5f31e81dffebb9611d286a0","exchange.mjs":"2c104e353611813039d868238b4ffdf2167af5119540a70e9ae07ba2ed1c8ebc","csv.mjs":"7661debf1881a7bba00110e249eed2062a08714b2fef3be254537c23919333e5","workbench.mjs":"912f1e88cd84b91e3142bcdc30a63163db54497a25fb624fe5e0d1038b4162e6"};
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
