const { test, expect } = require('@playwright/test');
const { startExample } = require('./journey-example');
test.use({ trace:'off', viewport:{width:1440,height:900},serviceWorkers:'block' });

test('road consent, confirmed plan, export, recorded track, manual correction, comparison, playback and share',async({page,baseURL})=>{
  const h=await startExample(page,baseURL,{cold:true});
  const by=id=>page.locator('#'+id);
  await by('route-dock-toggle').click();
  await page.locator('.route-road-actions button').click();
  await expect(by('app-confirmation-message')).toContainText('外部のOSRM');
  await expect(by('app-confirmation-message')).toContainText('6地点');
  expect(h.searches).toBe(0);
  await by('app-confirmation-confirm').click();
  await expect.poll(()=>h.sheets.route_cache.rows.length).toBe(2);
  expect(h.searches).toBe(1);
  await by('journey-open').click();
  await by('journey-choice').selectOption('pin-route:tokyo-road');
  await by('journey-name').fill('Trip');
  await by('journey-save').click();
  await expect(by('journey-revision')).toHaveText('v1');
  const download=page.waitForEvent('download');
  await by('journey-gpx').click();
  const exported = await download;
  expect(exported.suggestedFilename()).toBe('route.gpx');
  expect(h.searches).toBe(1);
  const id = h.api.journeyList_().find(j=>j.name==='Trip').id;
  await by('journey-close').click();
  async function importFile(file,name) {
    await by('route-add-btn').click();
    await by('route-add-file-item').click();
    const chooser = page.waitForEvent('filechooser');
    await by('route-track-import-gpx').click();
    await (await chooser).setFiles(file);
    await by('track-import-preview-name').fill(name);
    await by('track-import-preview-save').click();
    await expect.poll(()=>h.api.getTracks().tracks.some(track=>track.name===name)).toBe(true);
    if (await by('track-import-preview-close').isVisible()) await by('track-import-preview-close').click();
    return 'track:'+h.api.getTracks().tracks.find(track=>track.name===name).trackId;
  }
  const copy = await importFile({name:'plan.gpx',mimeType:'application/gpx+xml',
    buffer:require('node:fs').readFileSync(await exported.path())},'Reimported');
  await by('journey-open').click();
  await by('journey-choice').selectOption(copy);
  await expect(by('journey-summary')).toContainText('由来未確認');
  await expect(by('journey-recorded')).not.toBeChecked();
  await by('journey-close').click();
  const points=h.journeys.tokyo.actual.segments.flat();
  const xml='<gpx version="1.1" xmlns="http://www.topografix.com/GPX/1/1"><trk><trkseg>'+
    points.map(p=>'<trkpt lat="'+p.lat+'" lon="'+p.lng+'"><time>'+p.time+'</time></trkpt>').join('')+'</trkseg></trk></gpx>';
  const actual=await importFile({name:'record.gpx',mimeType:'application/gpx+xml',buffer:Buffer.from(xml)},'Record');
  await by('journey-open').click();
  await by('journey-choice').selectOption(id);
  await by('journey-actual').selectOption(actual);
  await expect(by('journey-recorded')).not.toBeChecked();
  await by('journey-recorded').check();
  await by('journey-save').click();
  await expect(by('journey-revision')).toHaveText('v2');
  await by('journey-use').click();
  await by('journey-point').fill('2');
  await by('journey-manual').click();
  await by('journey-save').click();
  await expect(by('journey-revision')).toHaveText('v3');
  await by('journey-mode').selectOption('both');
  await expect(by('journey-summary')).toContainText('−');
  await by('journey-play').click();
  await by('play-pause').click();
  await by('play-speed').click();
  await expect(by('play-speed')).toHaveText('1.5×');
  await page.keyboard.press('Escape');
  await expect(by('journey-choice')).toBeVisible();
  await by('journey-reload').click();
  await expect(by('journey-point')).toHaveValue('2');
  const latest=h.api.journeyList_().find(j=>j.name==='Trip');
  expect(h.read(latest.id).stops[0].match).toBe('manual');
  await by('journey-close').click();
  await by('share-open-btn').click();
  await by('share-journey-load').click();
  await by('share-journey').selectOption(latest.id);
  await by('share-create-btn').click();
  await expect(by('share-overlay')).toContainText('旅行の版と共有範囲');
  await by('share-route-all-btn').click();
  await by('share-create-btn').click();
  await expect.poll(()=>h.sheets.share_links.rows.length).toBe(3);
  const projection=h.api.getSharedViewData(h.sheets.share_links.rows.at(-1)[2]);
  expect(Object.keys(projection.journey).sort()).toEqual(['actual','plan','stops']);
  expect(Object.keys(projection.journey.actual.segments[0][0]).sort()).toEqual(['lat','lng']);
});

test('empty map has no playable path',async({page,baseURL})=>{
  await startExample(page,baseURL,{empty:true,language:'en'});
  await page.locator('#journey-open').click();
  await expect(page.locator('#journey-play')).toBeHidden();
  await expect(page.locator('#journey-name')).toBeVisible();
});

test('shared playback has no arrivals, matching, exports or general reads',async({page,baseURL})=>{
  await startExample(page,baseURL,{mode:'shared'});
  await page.locator('#shared-route-dock-toggle').click();
  await page.locator('.shared-play').first().click();
  await page.locator('#play-pause').click();
  await expect(page.locator('#play-stamp')).toBeHidden();
  await expect(page.locator('#journey-open,#journey-gpx')).toHaveCount(0);
  expect(await page.evaluate(()=>__gasMock.calls.some(c=>c.method==='getJourney'))).toBe(false);
});
async function openJourney(page,id) {
  await page.locator('#journey-open').click();
  await page.locator('#journey-choice').selectOption(id);
  await expect(page.locator('#journey-revision')).toHaveText('v1');
}

test('a partial write can be resent, concurrent revisions require reload, and repeated visits are renumbered',async({page,baseURL})=>{
  const h=await startExample(page,baseURL,{language:'en'});
  await openJourney(page,h.id);
  const by=id=>page.locator('#journey-'+id);
  await by('name').fill('New');
  await by('add').click();
  expect(await by('stops').locator('option').count()).toBe(7);
  await by('stops').selectOption('0');
  await by('remove').click();
  h.audit.before=w=>{ if(w.name==='journey_stops') throw new Error('synthetic interruption'); };
  await by('save').click();
  await expect(by('status')).toContainText('Save unverified');
  await expect(by('name')).toBeDisabled();
  expect(h.read(h.id).revision).toBe(1);
  expect(h.audit.locked).toBe(false);
  h.audit.before=null;
  await by('save').click();
  await expect(by('revision')).toHaveText('v2');
  expect(h.read(h.id).stops.at(-1).occurrence).toBe(1);
  const next=h.update(h.request(),{id:h.id,revision:2});
  next.journey.name='Concurrent';
  expect(h.api.saveJourney(next).ok).toBe(true);
  await by('name').fill('Local');
  await by('save').click();
  await expect(by('status')).toContainText('Changed elsewhere');
  await expect(by('name')).toHaveValue('Local');
  await by('reload').click();
  await page.locator('#app-confirmation-confirm').click();
  await expect(by('name')).toHaveValue('Concurrent');
  await expect(by('revision')).toHaveText('v3');
  await by('actual').selectOption('');
  await by('save').click();
  await expect(by('revision')).toHaveText('v4');
  expect(h.read(h.id).actual).toBeUndefined();
  expect(h.read(h.id).stops.every(s=>s.match==='pending')).toBe(true);
});

test('viewer media is opt-in, a seek cancels late audio, photo zoom pauses and Escape returns to the draft',async({page,baseURL})=>{
  const h=await startExample(page,baseURL,{mode:'viewer'});
  await openJourney(page,h.id);
  await expect(page.locator('#journey-save,#journey-gpx').filter({visible:true})).toHaveCount(0);
  await page.evaluate(()=>{
    window.playAttempts=0;
    document.addEventListener('play',()=>window.playAttempts++,true);
    __gasMock.enqueue('getViewerPinAudioData',{defer:'audio-late',audioSeed:1});
  });
  await page.locator('#journey-play').click();
  const audio=page.locator('#play-stamp .dtp-audio-play');
  const calls=()=>page.evaluate(()=>__gasMock.calls.map(c=>c.method).filter(m=>/PinAudioData$/.test(m)));
  await expect(audio).toBeVisible();
  expect(await calls()).toEqual([]);
  await audio.click();
  await expect.poll(calls).toEqual(['getViewerPinAudioData']);
  await expect(page.locator('#play-pause')).toHaveText('▶');
  await page.locator('#play-seek').fill('5000');
  await page.evaluate(()=>__gasMock.resolve('audio-late'));
  await expect(audio).toBeVisible();
  expect(await page.evaluate(()=>window.playAttempts)).toBe(0);
  await page.locator('#play-pause').click();
  await page.locator('#play-stamp .dtp-pin-photo').click();
  await expect(page.locator('#play-pause')).toHaveText('▶');
  await page.keyboard.press('Escape');
  await page.locator('#play-next').click();
  await page.locator('#play-prev').click();
  await page.keyboard.press('Escape');
  await expect(page.locator('#journey-play')).toBeFocused();
  expect(await calls()).toEqual(['getViewerPinAudioData']);
});

test('a revoked share cannot restart the previous playback',async({page,baseURL})=>{
  const h=await startExample(page,baseURL,{mode:'shared'});
  await page.locator('#shared-route-dock-toggle').click();
  await page.locator('.shared-play').first().click();
  await expect(page.locator('#play-pause')).toBeVisible();
  h.sheets.share_links.rows[1][5]=false;
  await page.evaluate(()=>__productionShared.initializeSharedView());
  await expect(page.locator('#route-player,.shared-play')).toHaveCount(0);
  expect(await page.evaluate(()=>__gasMock.calls.some(c=>c.method==='getJourney'))).toBe(false);
});

for(const reducedMotion of ['reduce','no-preference']) test('20000 points and ten playback round trips '+reducedMotion,async({page,baseURL})=>{
  test.setTimeout(90000);
  await page.emulateMedia({reducedMotion});
  const h=await startExample(page,baseURL);
  const point=h.journeys.tokyo.plan.segments[0][0];
  const samples=Array.from({length:20000},(_,i)=>({lat:point.lat+i/1e6,lng:point.lng+i/1e6}));
  h.track({sourceId:'dense',segments:[samples]});
  const request=h.request();
  request.requestId='dense';
  request.journey={name:'Dense',stops:[],actual:{...h.ref(h.read('track:dense').actual),kind:'recorded'}};
  const receipt=h.api.saveJourney(request);
  expect(receipt.ok).toBe(true);
  await openJourney(page,receipt.id);
  await page.evaluate(()=>{
    const listeners=new Set();
    for(const node of [window,document]) for(const fn of ['addEventListener','removeEventListener']){
      const original=node[fn];
      node[fn]=function(name,callback,...rest){
        if(['keydown','pagehide','dtp:languagechange'].includes(name))
          listeners[fn==='addEventListener'?'add':'delete'](callback);
        return original.call(this,name,callback,...rest);
      };
    }
    const map=__productionEdit.map,center=map.getCenter(),zoom=map.getZoom();
    window.playMetrics=()=>({
      listeners:listeners.size, layers:Object.keys(map._layers).length,
      mapEvents:Object.values(map._events).reduce((n,entries)=>n+entries.length,0),
      traces:document.querySelectorAll('.play-line,.play-head,#route-player').length,
      restored:map.getZoom()===zoom && map.getCenter().equals(center,1e-6)
    });
  });
  const start=await page.evaluate(()=>playMetrics());
  const timings=[];
  for(let i=0;i<10;i++){
    const before=Date.now();
    await page.locator('#journey-play').click();
    await page.locator('#play-pause').click();
    const seek=page.locator('#play-seek');
    const target=String(Math.floor(Number(await seek.getAttribute('max'))*0.82));
    await seek.fill(target);
    await expect(seek).toHaveValue(target);
    await page.locator('#play-back').click();
    await expect.poll(()=>page.evaluate(()=>playMetrics())).toEqual(start);
    timings.push(Date.now()-before);
  }
  if(process.env.DTP_GLASS_OUTPUT) require('node:fs').writeFileSync(require('node:path').join(
    process.env.DTP_GLASS_OUTPUT,'dense-'+reducedMotion+'.json'),JSON.stringify({start,timings,after:await page.evaluate(()=>playMetrics())}));
});


test('an expired viewer credential offers only recovery, no export or save',async({page,baseURL})=>{
  const h=await startExample(page,baseURL,{mode:'viewer',language:'en'});
  h.api.CacheService.getScriptCache=()=>({get:()=>null});
  await page.locator('#journey-open').click();
  await expect(page.locator('#journey-status')).toContainText('Check access');
  expect(await page.evaluate(()=>__gasMock.calls.filter(c=>c.method==='getJourney').length)).toBe(1);
  for(const id of ['play','save','exports','editor']) await expect(page.locator('#journey-'+id)).toBeHidden();
  await page.locator('#journey-close').click();
});

test('saved road geometry needs no transfer and each recalculation asks again',async({page,baseURL})=>{
  const nativeDialogs=[];
  page.on('dialog',dialog=>{ nativeDialogs.push(dialog.type()); return dialog.dismiss(); });
  const h=await startExample(page,baseURL,{language:'en'});
  await page.locator('#route-dock-toggle').click();
  const action=page.locator('.route-road-actions button');
  const overlay=page.locator('#app-confirmation-overlay');
  const confirm=page.locator('#app-confirmation-confirm');
  async function request() {
    await expect(action).toBeEnabled();
    await action.click();
    await expect(overlay).toBeVisible();
    await expect(page.locator('#app-confirmation-message')).toHaveText(/coordinates.*external OSRM.*driving route/);
    await expect(confirm).toHaveText('Send and search');
  }
  await expect(action).toHaveText('Recalculate route');
  await expect(overlay).toBeHidden();
  expect(h.searches).toBe(0);
  await request();
  // Consent time must not consume the five-second network timeout.
  await page.waitForTimeout(5200);
  expect(h.searches).toBe(0);
  await confirm.click();
  await expect.poll(()=>h.searches).toBe(1);
  await expect(action).toHaveText('Recalculate route');
  const saved=structuredClone(h.sheets.route_cache.rows);
  for(const dismiss of ['cancel','Escape']){
    await request();
    if(dismiss==='cancel') await page.locator('#app-confirmation-cancel').click();
    else await page.keyboard.press('Escape');
    await expect(overlay).toBeHidden();
    await expect(page.locator('.route-road-note')).toBeVisible();
    expect(h.searches).toBe(1);
  }
  expect(h.sheets.route_cache.rows).toEqual(saved);
  expect(await page.evaluate(()=>__gasMock.calls.filter(c=>c.method==='putRouteCache').length)).toBe(1);
  await expect(action).toBeEnabled();

  // Fail one retry locally. The next click must ask again and use the original mock.
  await page.route('https://router.project-osrm.org/**',route=>route.fulfill({status:503}),{times:1});
  await request();
  await confirm.click();
  await expect.poll(()=>page.evaluate(()=>__productionEdit.state.routeRoadStatus['tokyo-road'].reason)).toBe('http_error');
  expect(h.sheets.route_cache.rows).toEqual(saved);
  await request();
  await confirm.click();
  await expect(action).toHaveText('Recalculate route');
  await expect(action).toBeEnabled();
  expect(nativeDialogs).toEqual([]);
  expect(h.searches).toBe(2);
});

test('enabling roads from settings asks before sending, even across a pending route save',async({page,baseURL})=>{
  const h=await startExample(page,baseURL,{cold:true});
  await page.locator('#route-dock-toggle').click();
  await page.locator('.route-item .route-summary').first().click();
  await page.locator('.route-settings-action').first().click();
  const roads=page.locator('#route-edit-controls [data-target="routeModeRoad"]');
  await roads.click();
  await expect.poll(()=>h.api.getRouteGroups()[0].routeMode).toBe('straight');
  await roads.click();
  await expect(page.locator('#app-confirmation-overlay')).toBeVisible();
  await expect.poll(()=>h.api.getRouteGroups()[0].routeMode).toBe('road');
  expect(h.searches).toBe(0);
  await page.getByRole('button',{name:'送信して検索'}).click();
  await expect.poll(()=>h.sheets.route_cache.rows.length).toBe(2);
  expect(h.searches).toBe(1);
});

for(const mode of ['viewer','shared']) test(mode+' has no road search on cache miss',async({page,baseURL})=>{
  const prompts=[];
  page.on('dialog',dialog=>{ prompts.push(dialog.type()); return dialog.dismiss(); });
  const h=await startExample(page,baseURL,{mode,cold:true});
  await page.locator(mode==='shared'?'#shared-route-dock-toggle':'#route-dock-toggle').click();
  const calls=await page.evaluate(()=>__gasMock.calls.map(c=>c.method));
  expect(calls).toContain(mode==='shared'?'getSharedRoadRouteCache':'getRouteCache');
  if(mode==='shared') expect(calls).not.toContain('getRouteCache');
  expect(calls).not.toContain('putRouteCache');
  await expect(page.locator('.route-road-actions button')).toHaveCount(0);
  await expect(page.locator('#app-confirmation-overlay')).toBeHidden();
  expect(prompts).toHaveLength(0);
  expect(h.searches).toBe(0);
});

for(const language of ['en','ja']) test('walking and cycling retain straight lines with no driving fallback '+language,async({page,baseURL})=>{
  const h=await startExample(page,baseURL,{language});
  await page.locator('#route-dock-toggle').click();
  await page.locator('.route-item .route-summary').first().click();
  await page.locator('.route-settings-action').first().click();
  for(const profile of ['walking','cycling']){
    await page.locator('#route-profile').selectOption(profile);
    await expect.poll(()=>h.api.getRouteGroups()[0].profile).toBe(profile);
    await expect(page.locator('#route-edit-controls')).toContainText(language==='en'
      ? /driving only.*walking.*cycling.*straight lines.*GPX/i : /自動車のみ.*徒歩.*自転車.*直線.*GPX/);
    await expect(page.locator('#route-edit-controls .route-toggle-row').nth(2).locator('button')).toBeDisabled();
    expect(h.api.getRouteGroups()[0].routeMode).toBe('straight');
    await expect(page.locator('#app-confirmation-overlay')).toBeHidden();
    expect(h.searches).toBe(0);
  }
});

test('rail keeps settings, presets, help and data reachable with keyboard recovery',async({page,baseURL})=>{
  await page.setViewportSize({width:1024,height:650});
  await page.route('**/*',route=>new URL(route.request().url()).origin===baseURL?route.continue():route.abort());
  await page.goto('/production-edit?pack=none');
  await page.evaluate(()=>{
    const api=__productionEdit;
    api.state.initializing=false;
    api.renderAccessMode();
    for(let i=0;i<2;i++) __gasMock.enqueue('listInputPresets',{response:{ok:true,presets:[
      {presetId:'visit',name:'Visit',enabled:true,statusMode:'set',status:'done'}
    ]}});
  });
  const more=page.locator('#more-menu-toggle');
  const open=async id=>{
    await more.click();
    await page.locator('#'+id).click();
  };
  for(let i=0;i<2;i++){
    await open('settings-toggle');
    await page.locator('#input-presets-manage').click();
    const list=page.locator('.input-presets-list-pane');
    await expect(list).toContainText('Visit');
    expect(await list.evaluate(el=>el.clientWidth<=el.parentElement.clientWidth)).toBe(true);
    const remove=list.locator('.danger-btn');
    await remove.click();
    await expect(page.locator('#app-confirmation-message')).toContainText('Visit');
    await page.keyboard.press('Escape');
    await expect(remove).toBeFocused();
    const add=page.locator('#input-preset-add');
    await add.click();
    await expect(list).toBeHidden();
    await page.locator('#input-preset-name').fill('Draft');
    await page.locator('#input-preset-cancel').click();
    await expect(add).toBeFocused();
    await page.keyboard.press('Escape');
    await expect(more).toBeFocused();
  }
  expect(await page.evaluate(()=>__gasMock.calls.map(c=>c.method))).toEqual(['listInputPresets','listInputPresets']);
  const data=page.locator('#data-toggle');
  await data.click();
  const pins=await page.locator('#pin-data-title').boundingBox();
  const routes=await page.locator('#route-data-title').boundingBox();
  expect(routes.x).toBe(pins.x);
  expect(routes.y).toBeGreaterThan(pins.y);
  await page.keyboard.press('Escape');
  await expect(data).toBeFocused();
  await open('help-open-btn');
  await expect(page.locator('#help-overlay .dialog-scroll-content')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(more).toBeFocused();
});

test('rail route forms return to Add and expose the whole import summary',async({page,baseURL})=>{
  await page.setViewportSize({width:1024,height:650});
  await startExample(page,baseURL,{language:'en'});
  const by=id=>page.locator('#'+id);
  await by('route-dock-toggle').click();
  await by('route-add-btn').click();
  const menu=await by('route-add-menu').boundingBox();
  expect([menu.x,menu.width]).toEqual([20,338]);
  await by('route-add-pin-item').click();
  await expect(by('route-name-input')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(by('route-add-btn')).toBeFocused();
  await by('route-add-btn').click();
  await by('route-add-file-item').click();
  const chooser=page.waitForEvent('filechooser');
  await by('route-track-import-gpx').click();
  await (await chooser).setFiles({name:'Walk.gpx',mimeType:'application/gpx+xml',
    buffer:Buffer.from('<gpx version="1.1"><trk><trkseg><trkpt lat="35" lon="139"/><trkpt lat="36" lon="140"/></trkseg></trk></gpx>')});
  await expect(by('track-import-preview-name')).toBeVisible();
  const grid=page.locator('.route-preview-grid');
  expect(await grid.evaluate(el=>el.scrollWidth<=el.clientWidth+1)).toBe(true);
  await by('track-import-preview-points').scrollIntoViewIfNeeded();
  await expect(by('track-import-preview-points')).toBeInViewport();
  await expect(by('track-import-preview-save')).toBeInViewport();
  await by('track-import-preview-discard').click();
  await expect(by('route-add-btn')).toBeFocused();
  const card=page.locator('.imported-route-item').first();
  await card.locator('.route-summary').click();
  const settings=card.locator('.imported-route-icon-action').first();
  await settings.click();
  await expect(by('track-import-preview-title')).toHaveText('Edit route display settings');
  await page.keyboard.press('Escape');
  await expect(settings).toBeFocused();
  await by('data-toggle').click();
  const file=page.waitForEvent('filechooser');
  await by('geojson-track-import-button').click();
  await (await file).setFiles({name:'Line.geojson',mimeType:'application/geo+json',
    buffer:Buffer.from(JSON.stringify({type:'FeatureCollection',features:[{
      type:'Feature',properties:{name:'Line'},geometry:{type:'LineString',coordinates:[[139,35],[140,36]]}
    }]}))});
  await expect(by('track-import-preview-format')).toHaveText('GeoJSON');
  await by('track-import-preview-discard').click();
  await expect(by('data-toggle')).toBeFocused();
});

test('rail returns to the pin that opened sharing without changing the map',async({page,baseURL})=>{
  await page.emulateMedia({reducedMotion:'reduce'});
  await startExample(page,baseURL,{language:'en'});
  const pinId=await page.evaluate(()=>{
    // Flush Leaflet's initial pixel rounding before measuring the trip through Share.
    __productionEdit.map.invalidateSize();
    const pin=__productionEdit.state.pins[1];
    openPinDetail(pin);
    return pin.id;
  });
  const view=()=>page.evaluate(()=>{
    const map=__productionEdit.map;
    return [map.getCenter(),map.getZoom()];
  });
  const before=await view();
  await page.locator('#pin-detail-share').click();
  await expect(page.locator('#share-overlay')).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(page.locator('.pin-list-row[data-pin-id="'+pinId+'"] .list-item')).toBeFocused();
  expect(await view()).toEqual(before);
});
