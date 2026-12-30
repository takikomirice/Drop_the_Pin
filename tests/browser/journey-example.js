const fs = require('node:fs');
const { harness, edit, plain } = require('../journey-harness');

async function startExample(page, baseURL, { mode = 'edit', language = 'ja', theme = 'dark', empty = false, cold = false } = {}) {
  const h = harness();
  const { api, pins, sheets, journeys } = h;
  const shared = mode === 'shared';
  const viewer = mode === 'viewer';
  const photo = !shared && process.env.DTP_GLASS_TOWER ? fs.readFileSync(process.env.DTP_GLASS_TOWER)
    : Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=', 'base64');
  const mimeType = !shared && process.env.DTP_GLASS_TOWER ? 'image/jpeg' : 'image/png';
  const base64 = photo.toString('base64');
  const displayPhoto = 'data:' + mimeType + ';base64,' + base64;
  pins[0].fileId = 'tower-photo';
  sheets.routes.rows[1][1] = journeys.tokyo.name;
  sheets.routes.rows[1][2] = theme === 'dark' ? '#83bdeb' : '#426886';
  pins[0].description = '夕方の東京タワー。街の明かりが少しずつ増えていくのが見えた。';
  const req = h.request();
  const receipt = api.saveJourney(req);
  h.id = receipt.id;
  api.buildSharedViewUrl_ = () => '';
  const grant = api.createShareLink({ ...edit, journey: { id: h.id, revision: 1 },
    routeTargets: [{ type:'pin-route',id:'tokyo-road' }, { type:'gpx-route',id:'split' }] });
  if (cold) sheets.route_cache.rows.length = 1;
  if (empty) for (const sheet of Object.values(sheets)) sheet.rows.length = 1;
  const methods = ['getJourney','saveJourney','saveTrackBundle','getRouteCache','putRouteCache','saveRouteGroup','getSharedViewData',
    'getSharedRoadRouteCache','createShareLink','listShareLinks'];
  api.CacheService.getScriptCache = () => ({ get: key => ['EDIT_TOKEN_synthetic','journey-' + 'a'.repeat(36)].includes(key) ? '1' : null });
  await page.exposeFunction('journeyServer', (method, payload) => {
    if (!methods.includes(method)) throw Error('Unexpected RPC');
    if (payload?.__editToken === 'edit-token-browser-test') payload.__editToken = edit.__editToken;
    if (payload?.journeyToken === 'viewer-journey-browser-test') payload.journeyToken = 'a'.repeat(36);
    if (method === 'getSharedViewData') payload = grant.token;
    if (method === 'getSharedRoadRouteCache') payload.token = grant.token;
    return plain(api[method](payload));
  });
  h.searches = 0;
  await page.route('**/*', route => {
    const url = new URL(route.request().url());
    if (url.origin === baseURL) return route.continue();
    if (url.hostname === 'router.project-osrm.org') {
      h.searches++;
      return route.fulfill({ json:{code:'Ok',routes:[{geometry:{type:'LineString',
        coordinates: journeys.tokyo.plan.segments[0].map(p=>[p.lng,p.lat])}}]} });
    }
    if (route.request().resourceType() !== 'image') return route.abort();
    return route.fulfill({ contentType:'image/svg+xml', body:'<svg xmlns="http://www.w3.org/2000/svg" width="256" height="256"><rect width="256" height="256" fill="#e6ebeb" stroke="#dce4e4"/></svg>' });
  });
  await page.addInitScript(({language,theme})=>{
    localStorage.setItem('dtp.language',language);
    localStorage.setItem('dtp-theme',theme);
  },{language,theme});
  await page.goto(shared ? '/map-shared' : '/map-edit' + (viewer ? '?viewer' : ''));
  h.metrics = await page.evaluate(async ({methods,responses,photo})=>{
    window.journeyMethods = methods;
    const api = window.__productionShared || window.__productionEdit;
    for (const [key,response] of Object.entries(responses)) __gasMock.enqueue(key,{response});
    for (let i=0;i<5;i++) {
      __gasMock.enqueue('getPinPhotoData',{response:photo});
      __gasMock.enqueue('getPinDriveMeta',{response:{ok:true}});
    }
    const start = performance.now();
    if (window.__productionShared) await api.initializeSharedView();
    else {
      api.state.initializing=true;
      api.state.narrowView=matchMedia('(max-width:640px)').matches;
      await api.initializeApp();
    }
    await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
    return {elapsedMs:performance.now()-start, calls:__gasMock.calls.map(c=>c.method)};
  }, {methods,photo:{ok:true,mimeType,base64,byteLength:photo.length},responses:shared?{}:{
    getAppSettings:{ok:true},getMapData:empty?[]:[{...pins[0],imageUrl:displayPhoto},...pins.slice(1,6)],getRouteGroups:plain(api.getRouteGroups()),
    getTracks:{...plain(api.getTracks()),tracks:plain(api.getTracks()).tracks.map(track=>({...track,visible:false}))},ensureMediaDriveStructure:{ok:true}
  }});
  return h;
}
module.exports = { startExample };
