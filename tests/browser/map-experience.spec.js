const {test, expect} = require('@playwright/test');

test.beforeEach(async ({ page }) => {
  await page.addInitScript(() => localStorage.setItem('dtp.language', 'ja'));
});

const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=';
const photo = {ok:true, mimeType:'image/png', base64:png, byteLength:Buffer.from(png,'base64').length};
const pin = {id:'map-a',title:'谷の写真',description:'説明 <img src=x onerror=alert(1)>',eventAt:'2025-07-20T09:16:45',lat:35,lng:139,color:'#22643d',icon:'default',status:'未対応',tags:['植物'],links:[],fileId:'photo-a',imageUrl:'data:image/png;base64,'+png,hasAudio:false};
async function setup(page,shared=false,pins=[pin]) {
  await page.route('https://**/*', route=>route.fulfill({contentType:'image/png',body:Buffer.from(png,'base64')}));
  await page.goto(shared?'/map-shared':'/map-edit');
  await page.evaluate(async ({pins,shared,photo})=>{
    const api=shared?window.__productionShared:window.__productionEdit;
    if(shared) {
      window.__gasMock.enqueue('getSharedViewData',{response:{ok:true,pins}});
      await api.initializeSharedView();
    } else {
      api.state.pins=pins;
      window.__gasMock.enqueue('getPinPhotoData',{response:photo});
      api.map.setView([35,139],15);
      api.renderPins();
    }
  },{pins,shared,photo});
  // The production panels finish their 240 ms opening/resize transition.
  await page.waitForTimeout(300);
}
for(const shared of [false,true]) {
  test(`many pins are added in one cluster batch (${shared?'shared':'edit'})`,async({page})=>{
    await setup(page,shared);
    const result=await page.evaluate(shared=>{
      const proto=L.MarkerClusterGroup.prototype;
      const addOne=proto.addLayer,addMany=proto.addLayers;
      let single=0,batch=0,total=0;
      proto.addLayer=function(...args){single++;return addOne.apply(this,args);};
      proto.addLayers=function(items,...args){batch++;total+=items.length;return addMany.call(this,items,...args);};
      const api=shared?window.__productionShared:window.__productionEdit;
      const base=api.state.pins[0];
      api.state.pins=Array.from({length:300},(_,i)=>({...base,id:'bulk-'+i,lat:35+(i%30)*0.001,lng:139+Math.floor(i/30)*0.001}));
      const started=performance.now();
      try {if(shared)api.renderSharedMap();else api.renderPins();}
      finally {proto.addLayer=addOne;proto.addLayers=addMany;}
      return {single,batch,total,elapsedMs:performance.now()-started};
    },shared);
    console.log('cluster batch '+(shared?'shared':'edit')+': '+JSON.stringify(result));
    expect(result.single).toBe(0);
    expect(result.batch).toBe(1);
    expect(result.total).toBe(300);
  });
  test(`standard map choices are limited to the standard and combined relief maps (${shared?'shared':'edit'})`,async({page})=>{
    await setup(page,shared);
    const toggle=page.locator('#glass-options .dtp-map-toggle');
    await expect(page.locator('#background-map-options, .dtp-map-control')).toHaveCount(0);
    await expect(page.locator('#glass-controls')).not.toContainText('地図を追加したい方へ');
    await expect(toggle).toHaveAttribute('value', 'osm');
    await toggle.click();
    await expect(toggle).toHaveAttribute('value', 'japan-terrain');
    await toggle.click();
    await expect(toggle).toHaveAttribute('value', 'osm');
    if(shared) await page.getByRole('button',{name:'使い方',exact:true}).click();
    else {
      await page.getByRole('button',{name:'その他の操作',exact:true}).click();
      await page.getByRole('menuitem',{name:'使い方',exact:true}).click();
    }
    const help=page.getByRole('dialog',{name:'使い方',exact:true});
    await expect(help.getByRole('heading',{name:'地図を追加したい方へ',exact:true})).toBeVisible();
    await expect(help).toContainText('ご自身のアプリをカスタマイズ');
    await expect(help).toContainText('利用条件・料金');
    const audioHelp=help.locator('section').filter({has:page.getByRole('heading',{name:'ピンの音声',exact:true})});
    await expect(audioHelp).toBeVisible();
    await expect(audioHelp).toContainText(shared?'有効な共有リンク':'編集画面とプレビュー');
    await expect(audioHelp).toContainText('地点パネルの「音声を再生」');
    await expect(audioHelp).toContainText('プレーヤーの再生ボタン');
    await expect(audioHelp).toContainText('「再試行」');
    await help.getByRole('button',{name:'閉じる',exact:true}).click();
    await expect(help).not.toBeVisible();
  });
  test(`basemap hint expires after the last switch despite hover and focus (${shared?'shared':'edit'})`,async({page})=>{
    await setup(page,shared);
    const toggle=page.locator('.dtp-map-toggle');
    const hint=page.locator('.dtp-basemap-status');
    // Clipping hides the bubble visually but keeps its description accessible.
    await expect(hint).toHaveCSS('clip-path','inset(50%)');
    await page.clock.install();
    await page.clock.pauseAt(new Date(Date.now()+1000));
    await toggle.click();
    await expect(toggle).toHaveAttribute('value','japan-terrain');
    await expect(hint).toHaveCSS('clip-path','none');
    await page.clock.fastForward(1200);
    await toggle.click();
    await expect(toggle).toHaveAttribute('value','osm');
    await page.clock.fastForward(1800);
    await expect(hint).toHaveCSS('clip-path','none');
    await page.clock.fastForward(300);
    await expect(toggle).toBeFocused();
    expect(await toggle.evaluate(el=>el.matches(':hover'))).toBe(true);
    await expect(toggle).not.toHaveAttribute('title');
    await expect(toggle).toHaveAccessibleName(/通常地図.*陰影起伏図/);
    await expect(hint).toHaveCSS('clip-path','inset(50%)');
    await expect(toggle).toHaveAccessibleDescription('通常地図');
    await page.mouse.move(0,0);
    await toggle.hover();
    await expect(hint).toHaveCSS('clip-path','none');
    await page.mouse.move(0,0);
    await expect(toggle).toBeFocused();
    await expect(hint).toHaveCSS('clip-path','inset(50%)');
    await toggle.press('Enter');
    await expect(toggle).toHaveAttribute('value','japan-terrain');
    await expect(toggle).not.toHaveAttribute('title');
    await expect(toggle).toHaveAccessibleName(/陰影起伏図.*通常地図/);
    await expect(hint).toHaveCSS('clip-path','none');
    await page.clock.fastForward(2100);
    await expect(hint).toHaveCSS('clip-path','inset(50%)');
    await expect(toggle).toHaveAccessibleDescription(/陰影起伏図.*日本の山/);
    await page.keyboard.press('Tab');
    await page.keyboard.press('Shift+Tab');
    await expect(toggle).toBeFocused();
    await expect(hint).toHaveCSS('clip-path','none');
  });
  test(`map pin opens photo popup, info is independent from enlargement (${shared?'shared':'edit'})`,async({page})=>{
    await setup(page,shared);
    await page.locator('.leaflet-marker-icon').first().click();
    const card=page.locator('.dtp-pin-card');
    await expect(card).toBeVisible();
    await expect(card.locator('.dtp-pin-title')).toHaveText(pin.title);
    await expect(card.locator('.dtp-pin-info')).toBeHidden();
    await card.getByRole('button',{name:'詳細情報',exact:true}).click();
    await expect(card.locator('.dtp-pin-info')).toBeVisible();
    await expect(card.locator('.dtp-pin-info')).toContainText(pin.description);
    await expect(card.locator('.dtp-pin-info img')).toHaveCount(0);
    await expect(page.locator(shared?'#shared-photo-viewer-overlay':'#photo-viewer-overlay')).not.toHaveClass(/open/);
    await card.getByRole('button',{name:'写真に戻る',exact:true}).click();
    await expect(card.getByRole('button',{name:'写真を拡大',exact:true})).toBeEnabled();
    await card.getByRole('button',{name:'写真を拡大',exact:true}).click();
    await expect(page.locator(shared?'#shared-photo-viewer-overlay':'#photo-viewer-overlay')).toHaveClass(/open/);
  });
}
test('clustering retains every pin and a list selection reveals a clustered pin',async({page})=>{
  await setup(page,false,[pin,{...pin,id:'map-b',title:'隣の写真',lng:139.00001}]);
  await expect(page.locator('.dtp-cluster')).toHaveCount(1);
  await expect(page.locator('.dtp-cluster')).toContainText('2');
  await page.evaluate(()=>window.__productionEdit.focusPin(window.__productionEdit.state.pins[1]));
  await expect(page.locator('.dtp-pin-title')).toHaveText('隣の写真');
  expect(await page.evaluate(()=>window.__productionEdit.state.pins.length)).toBe(2);
});
test('base maps preserve the center, zoom and pins in both directions',async({page})=>{
  await setup(page);
  const before=await page.evaluate(()=>{const m=window.__productionEdit.map; return [m.getCenter().lat,m.getCenter().lng,m.getZoom()];});
  await page.locator('.dtp-map-toggle').click();
  await expect(page.locator('.dtp-basemap-status')).toContainText('範囲外は世界版');
  expect(await page.evaluate(()=>{const m=window.__productionEdit.map; return [m.getCenter().lat,m.getCenter().lng,m.getZoom()];})).toEqual(before);
  await page.locator('.dtp-map-toggle').click();
  await expect(page.locator('.dtp-basemap-status')).toHaveText('通常地図');
  expect(await page.evaluate(()=>{const m=window.__productionEdit.map; return [m.getCenter().lat,m.getCenter().lng,m.getZoom()];})).toEqual(before);
  await expect(page.locator('.leaflet-marker-icon')).toHaveCount(1);
  await expect(page.locator('.leaflet-control-scale')).toBeVisible();
});

test('failed route load is visible and retries without discarding photos',async({page})=>{
  await setup(page);
  await page.evaluate(async pin=>{
    window.__gasMock.enqueue('getMapData',{response:[pin]});
    window.__gasMock.enqueue('getRouteGroups',{response:{ok:false,error:'network error'}});
    await window.__productionEdit.loadMapData();
    window.__gasMock.enqueue('getRouteGroups',{response:[]});
  },pin);
  await expect(page.locator('#route-load-error')).toBeVisible();
  await page.getByRole('button',{name:'ルートを再読み込み'}).click();
  await expect(page.locator('#route-load-error')).toBeHidden();
  expect(await page.evaluate(()=>window.__productionEdit.state.pins.length)).toBe(1);
});

for (const width of [375,1280]) test.describe('background failure at '+width, () => {
  test.use({viewport:{width,height:812},hasTouch:width===375});
  for(const viewer of [false,true]) test('retry without opening menu in '+(viewer?'view':'edit'),async({page,baseURL})=>{
    let blocked=true,release;
    const pending=new Promise(resolve=>{release=resolve;});
    await page.route('**/*',async route=>{
      if(new URL(route.request().url()).origin===baseURL) return route.continue();
      if(blocked) return route.abort();
      await pending;
      return route.fulfill({contentType:'image/png',body:Buffer.from(png,'base64')});
    });
    await page.route('**/map-edit',async route=>{
      const response=await route.fetch();
      let body=(await response.text()).replace('state.narrowView = false;', '');
      if(viewer) body=body.replace('"edit-token-browser-test"', '""')
        .replace(/<template data-dtp-audio-editor-boundary="start">[\s\S]*?<template data-dtp-audio-editor-boundary="end"><\/template>/, '');
      await route.fulfill({response,body});
    });
    await page.goto('/map-edit');
    await page.evaluate(()=>window.__productionEdit.renderAccessMode());
    expect(await page.evaluate(()=>canEdit())).toBe(!viewer && width>640);
    const toggle=page.locator('.dtp-map-toggle'), retry=page.locator('.dtp-map-retry');
    await expect(page.locator('.dtp-basemap-status')).toContainText('通常地図を読み込めません');
    await expect(toggle).not.toHaveAttribute('aria-expanded');
    await expect(retry).toBeInViewport({ratio:1});
    await expect(retry).toContainText(/地図.*失敗/);
    await expect(retry).not.toBeFocused();
    if(width===1280) {
      await page.setViewportSize({width:375,height:812});
      await expect(page.locator('body')).toHaveClass(/narrow-view/);
      await retry.click({trial:true});
      await page.setViewportSize({width,height:812});
    }
    await retry.evaluate(button=>{
      window.retryLayers=0;
      window.__productionEdit.map.on('layeradd',event=>{
        if(event.layer instanceof L.TileLayer) window.retryLayers++;
      });
      button.addEventListener('click',()=>button.click(),{once:true});
    });
    blocked=false;
    if(width===375) await retry.tap();
    else {await toggle.focus();await page.keyboard.press('Tab');await page.keyboard.press('Enter');}
    await expect(retry).toBeHidden();
    await expect(page.locator('.dtp-basemap-status')).toContainText('読み込み中');
    expect(await page.evaluate(()=>window.retryLayers)).toBe(1);
    if(width===1280) await expect(toggle).toBeFocused();
    release();
    await expect(page.locator('.dtp-basemap-status')).toHaveText('通常地図');
    await expect(retry).toBeHidden();
    await expect(page.locator('.leaflet-control-attribution')).toContainText('OpenStreetMap');
    expect(await page.pageErrors()).toEqual([]);
  });
});

for(const width of [375,1280]) for(const scenario of ['success','offline','offline then success']) {
  test(`blocked tiles retry independently of shared data (${scenario}, ${width})`,async({page})=>{
    await page.setViewportSize({width,height:800});
    let blocked=true;
    await page.route('https://**/*',route=>blocked?route.abort():route.fulfill({contentType:'image/png',body:Buffer.from(png,'base64')}));
    await page.goto('/map-shared');
    const load=item=>page.evaluate(item=>{
      window.__gasMock.enqueue('getSharedViewData',item);
      return window.__productionShared.initializeSharedView();
    },item);
    const success={response:{ok:true,pins:[pin]}};
    const note=page.locator('#shared-status-note');
    const marker=page.locator('.leaflet-marker-icon');
    await load(scenario==='success'?success:{failure:'offline'});
    const toggle=page.locator('.dtp-map-toggle');
    const status=page.locator('.dtp-basemap-status');
    const retry=page.locator('.dtp-map-retry');
    await expect(status).toContainText('通常地図を読み込めません');
    await expect(retry).toBeVisible();
    await expect(toggle).toHaveAttribute('value', '');
    expect.soft(await page.pageErrors()).toEqual([]);
    if(scenario==='offline then success') {
      await expect(note).toBeVisible();
      await expect(marker).toHaveCount(0);
      await load(success);
      await expect(retry).toBeVisible();
    }
    async function checkSharedData() {
      if(scenario==='offline') {
        await expect(note).toBeVisible();
        await expect(note).toContainText('通信に失敗しました');
        await expect(note.getByRole('button', { name: '再試行' })).toBeEnabled();
        await expect(marker).toHaveCount(0);
      } else {
        await expect(note).toBeHidden();
        await expect(marker).toHaveCount(1);
        await expect(marker).toHaveAttribute('title',pin.title);
      }
    }
    await checkSharedData();
    blocked=false;
    await retry.click();
    await expect(status).toHaveText('通常地図');
    await expect(retry).toBeHidden();
    await expect(toggle).toHaveAttribute('value', 'osm');
    await expect(page.locator('img.leaflet-tile-loaded[src*="tile.openstreetmap.org"]').first()).toBeVisible();
    await checkSharedData();
    expect(await page.pageErrors()).toEqual([]);
  });
}

test('failed basemap switch retains the previous map and permits retry',async({page})=>{
  await setup(page);
  await page.route('https://cyberjapandata.gsi.go.jp/**',route=>route.abort());
  await page.locator('.dtp-map-toggle').click();
  await expect(page.locator('.dtp-basemap-status')).toContainText('元の地図');
  await expect(page.locator('.dtp-map-retry')).toBeVisible();
  await expect(page.locator('.leaflet-tile-pane img[src*="tile.openstreetmap.org"]').first()).toBeVisible();
  await page.unroute('https://cyberjapandata.gsi.go.jp/**');
  await page.locator('.dtp-map-retry').click();
  await expect(page.locator('.dtp-basemap-status')).toContainText('範囲外は世界版');
  await expect(page.locator('.leaflet-tile-pane img[src*="/hillshademap/"]').first()).toBeVisible();
  await expect(page.locator('.dtp-map-retry')).toBeHidden();
  await expect(page.locator('.leaflet-marker-icon')).toHaveCount(1);
  expect(await page.pageErrors()).toEqual([]);
});

test('GPX failure retains existing tracks, partial failures warn, and retry clears the warning',async({page})=>{
  await setup(page);
  await page.evaluate(async()=>{
    const api=window.__productionEdit;
    api.state.tracks=[{trackId:'old-track',name:'既存のGPX'}];
    window.__gasMock.enqueue('getTracks',{response:{ok:false,error:'network error'}});
    await api.loadTracks().catch(()=>{});
  });
  await expect(page.locator('#track-load-error')).toBeVisible();
  expect(await page.evaluate(()=>window.__productionEdit.state.tracks[0].trackId)).toBe('old-track');
  await page.evaluate(()=>window.__gasMock.enqueue('getTracks',{response:{ok:true,tracks:[],warnings:[{code:'TRACK_SEGMENTS_CORRUPTED',trackId:'broken'}]}}));
  await page.getByRole('button',{name:'GPXを再読み込み'}).click();
  await expect(page.locator('#track-load-message')).toContainText('1件');
  await page.evaluate(()=>window.__gasMock.enqueue('getTracks',{response:{ok:true,tracks:[],warnings:[]}}));
  await page.getByRole('button',{name:'GPXを再読み込み'}).click();
  await expect(page.locator('#track-load-error')).toBeHidden();
});

test('closing a loading photo prevents late responses reopening or replacing it',async({page})=>{
  await setup(page);
  await page.evaluate(()=>{window.__gasMock.clear();window.__gasMock.enqueue('getPinPhotoData',{defer:'old-photo'});});
  await page.locator('.leaflet-marker-icon').first().click();
  await expect(page.locator('.dtp-photo-status')).toHaveText('写真を読み込み中…');
  await page.locator('.dtp-stop-close').click();
  await page.evaluate(photo=>window.__gasMock.resolve('old-photo',photo),photo);
  await expect(page.locator('.dtp-pin-card')).toHaveCount(0);
});

async function openTrackedPhoto(page, deferred = false) {
  await setup(page);
  await page.evaluate(({deferred, photo}) => {
    const gas = window.__gasMock;
    gas.clear();
    gas.enqueue('getPinPhotoData', deferred ? {defer:'popup'} : {response:photo});
    gas.enqueue('getPinDriveMeta', {response:{ok:true, folderUrl:''}});
    window.revokedPhotos = [];
    const revoke = URL.revokeObjectURL;
    URL.revokeObjectURL = url => { window.revokedPhotos.push(url); revoke.call(URL, url); };
  }, {deferred, photo});
  await page.locator('.leaflet-marker-icon').first().click();
  if (deferred) await expect(page.locator('.dtp-photo-status')).toHaveText('写真を読み込み中…');
  else await expect(page.locator('.dtp-pin-photo img')).toBeVisible();
}

for (const deferred of [false, true]) {
  test('photo handoff from popup to detail uses one request when ' + (deferred ? 'pending' : 'ready'), async ({page}) => {
    await openTrackedPhoto(page, deferred);
    const popupUrl = await page.locator('.dtp-pin-photo img').getAttribute('src');
    await page.locator('.dtp-info-toggle').click();
    await page.locator('.dtp-pin-more').click();
    await expect(page.locator('#pin-detail-overlay')).toHaveClass(/open/);
    expect(await page.evaluate(() => window.__gasMock.calls.filter(c => c.method === 'getPinPhotoData')))
      .toEqual([{method:'getPinPhotoData',payload:{pinId:pin.id,__editToken:'edit-token-browser-test'}}]);
    if (deferred) {
      await expect(page.locator('#pin-detail-photo-status')).toHaveText('写真を読み込み中…');
      await page.evaluate(photo => window.__gasMock.resolve('popup', photo), photo);
    }
    const image = page.locator('#pin-detail-image');
    await expect(image).toBeVisible();
    const url = await image.getAttribute('src');
    expect(url).toMatch(/^blob:/);
    if (!deferred) expect(url).toBe(popupUrl);
    expect(await page.evaluate(() => window.revokedPhotos)).toEqual([]);
    await page.locator('#pin-detail-close').click();
    expect(await image.getAttribute('src')).toBeNull();
    expect(await page.evaluate(() => window.revokedPhotos)).toEqual([url]);
  });
}

test('photo handoff ignores a replaced pin object and uses the current file', async ({page}) => {
  await openTrackedPhoto(page);
  const oldUrl = await page.locator('.dtp-pin-photo img').getAttribute('src');
  await page.evaluate(photo => {
    const state = window.__productionEdit.state;
    state.pins[0] = {...state.pins[0], title:'差し替え後', fileId:'new-photo'};
    window.__gasMock.enqueue('getPinPhotoData', {response:photo});
  }, photo);
  await page.locator('.dtp-info-toggle').click();
  await page.locator('.dtp-pin-more').click();
  await expect(page.locator('#pin-detail-title')).toHaveText('差し替え後');
  await expect(page.locator('#pin-detail-image')).toBeVisible();
  expect(await page.locator('#pin-detail-image').getAttribute('src')).not.toBe(oldUrl);
  expect(await page.evaluate(() => window.revokedPhotos)).toEqual([oldUrl]);
});

test('photo popup releases its image when its marker is deleted', async ({page}) => {
  await openTrackedPhoto(page);
  const url = await page.locator('.dtp-pin-photo img').getAttribute('src');
  await page.evaluate(() => {
    const state = window.__productionEdit.state;
    state.contextPinId = state.pins[0].id;
    window.__gasMock.enqueue('deletePin', {response:{ok:true}});
    document.getElementById('delete-confirm').click();
  });
  await expect(page.locator('.leaflet-marker-icon')).toHaveCount(0);
  expect(await page.evaluate(() => window.revokedPhotos)).toEqual([url]);
  await expect(page.locator('.dtp-pin-card')).toHaveCount(0);
});

test('deleting another pin does not release the visible popup photo', async ({page}) => {
  await openTrackedPhoto(page);
  const image = page.locator('.dtp-pin-photo img');
  const url = await image.getAttribute('src');
  await page.evaluate(() => {
    const state = window.__productionEdit.state;
    state.pins.push({...state.pins[0], id:'other', lat:null, lng:null, fileId:'', imageUrl:''});
    state.contextPinId = 'other';
    window.__gasMock.enqueue('deletePin', {response:{ok:true}});
    document.getElementById('delete-confirm').click();
  });
  await expect.poll(() => page.evaluate(() => window.__productionEdit.state.pins.map(p => p.id))).toEqual([pin.id]);
  expect(await image.getAttribute('src')).toBe(url);
  expect(await page.evaluate(() => window.revokedPhotos)).toEqual([]);
});

test('photo handoff also works when opening detail directly and discards bytes on close', async ({page}) => {
  await openTrackedPhoto(page, true);
  const calls = await page.evaluate(photo => {
    const api = window.__productionEdit;
    api.openPinDetail(api.state.pins[0]);
    api.closePinDetail();
    window.__gasMock.resolve('popup', photo);
    return window.__gasMock.calls.filter(c => c.method === 'getPinPhotoData').length;
  }, photo);
  expect(calls).toBe(1);
  expect(await page.locator('#pin-detail-image').getAttribute('src')).toBeNull();
  await expect(page.locator('#pin-detail-photo-state')).toBeHidden();
});

test('pagehide clears the popup source as well as revoking its object URL', async ({page}) => {
  await openTrackedPhoto(page);
  const image = page.locator('.dtp-pin-photo img');
  const url = await image.getAttribute('src');
  await page.evaluate(() => window.dispatchEvent(new Event('pagehide')));
  expect(await image.getAttribute('src')).toBeNull();
  expect(await page.evaluate(() => window.revokedPhotos)).toEqual([url]);
});

for (const action of ['preview', 'share', 'delete', 'replace']) {
  test('photo detail releases its image on ' + action, async ({page}) => {
    await openTrackedPhoto(page);
    await page.evaluate(() => window.__productionEdit.openPinDetail(window.__productionEdit.state.pins[0]));
    const image = page.locator('#pin-detail-image');
    await expect(image).toBeVisible();
    const url = await image.getAttribute('src');
    await page.evaluate(action => {
      const {state} = window.__productionEdit;
      if (action === 'preview') setPreviewMode(true);
      if (action === 'share') {
        window.__gasMock.enqueue('listShareLinks', {response:[]});
        document.getElementById('pin-detail-share').click();
      }
      if (action === 'delete') {
        state.selectedPinIds.add(state.pins[0].id);
        state.bulkDeletePending = true;
        window.__gasMock.enqueue('bulkDeletePins', {response:{ok:true,failedIds:[]}});
        document.getElementById('delete-confirm').click();
      }
      if (action === 'replace') upsertImportedPin({...state.pins[0],fileId:'replacement'});
    }, action);
    expect(await image.getAttribute('src')).toBeNull();
    expect(await page.evaluate(() => window.revokedPhotos)).toContain(url);
    await expect(page.locator('#pin-detail-overlay')).not.toHaveClass(/open/);
  });
}

test('mobile photo card and info controls stay inside the visible map',async({page})=>{
  await page.setViewportSize({width:375,height:812});
  await setup(page);
  await page.locator('.dtp-map-toggle').click();
  await page.keyboard.press('Escape');
  await page.locator('.leaflet-marker-icon').first().click();
  const card=page.locator('.dtp-pin-card');
  await expect(card).toBeVisible();
  await card.getByRole('button',{name:'詳細情報',exact:true}).click();
  const box=await card.boundingBox();
  expect(box.x).toBeGreaterThanOrEqual(0);
  expect(box.x+box.width).toBeLessThanOrEqual(375);
  expect(box.y).toBeGreaterThanOrEqual(0);
  expect(box.y+box.height).toBeLessThanOrEqual(812);
  await page.screenshot({path:'test-results/map-mobile.png'});
});

test('no-photo pin remains readable and exposes the existing operations',async({page})=>{
  await setup(page,false,[{...pin,fileId:'',imageUrl:''}]);
  await page.locator('.leaflet-marker-icon').first().click();
  await expect(page.locator('.dtp-photo-status')).toHaveText('写真なし');
  await page.getByRole('button',{name:'詳細情報',exact:true}).click();
  await page.locator('.dtp-pin-card').getByRole('button',{name:'その他の操作',exact:true}).click();
  await expect(page.locator('#pin-detail-overlay')).toHaveClass(/open/);
  await expect(page.locator('.dtp-pin-card')).toHaveCount(0);
});

for(const shared of [false,true]) for(const width of [375,1280]) {
  test(`Japan maps use topbar controls and bottom-right scale (${shared?'shared':'edit'}, ${width})`,async({page})=>{
    await page.setViewportSize({width,height:812});
    await setup(page,shared);
    if(!shared) await page.evaluate(()=>window.__productionEdit.renderAccessMode());
    const bar=page.locator(shared?'#shared-topbar':'#topbar');
    await expect(bar.locator('.dtp-map-toggle')).toBeVisible();
    const before=await page.evaluate(shared=>{
      const m=shared?window.__productionShared.ensureSharedMap():window.__productionEdit.map;
      return [m.getCenter().lat,m.getCenter().lng,m.getZoom()];
    },shared);
    const toggle=page.locator('.dtp-map-toggle');
    await toggle.click();
    await expect(page.locator('.leaflet-tile-pane img[src*="/xyz/hillshademap/"]').first()).toBeVisible();
    expect(await page.evaluate(shared=>{
      const m=shared?window.__productionShared.ensureSharedMap():window.__productionEdit.map;
      return [m.getCenter().lat,m.getCenter().lng,m.getZoom()];
    },shared)).toEqual(before);
    const scale=await page.locator('.leaflet-control-scale').boundingBox();
    const attribution=await page.locator('.leaflet-control-attribution').boundingBox();
    const bounds=await page.locator(shared?'#shared-map':'#map').boundingBox();
    expect(scale.x+scale.width).toBeGreaterThan(bounds.x+bounds.width-30);
    expect(scale.y+scale.height).toBeLessThanOrEqual(attribution.y+1);
    const picker=await page.locator('#glass-controls').boundingBox();
    expect(picker.x).toBeGreaterThanOrEqual(0);
    expect(picker.x+picker.width).toBeLessThanOrEqual(width);
    for(const button of await bar.getByRole('button').all()) {
      if(!await button.isVisible())continue;
      const box=await button.boundingBox();
      expect(box.x).toBeGreaterThanOrEqual(0);
      expect(box.x+box.width).toBeLessThanOrEqual(width);
    }
    await page.keyboard.press('Escape');
    await expect(toggle).toBeHidden();
    await expect(bar.locator('#glass-fold')).toBeFocused();
  });
}

for(const zoom of [1,12]) test(`Relief uses the world underlay overseas without domestic requests (zoom ${zoom})`,async({page})=>{
  await setup(page);
  const domesticRequests=[];
  page.on('request',request=>{if(request.url().includes('/xyz/hillshademap/'))domesticRequests.push(request.url());});
  await page.evaluate(zoom=>window.__productionEdit.map.setView([50,-100],zoom,{animate:false}),zoom);
  const toggle=page.locator('.dtp-map-toggle');
  await toggle.click();
  await expect(page.locator('.dtp-basemap-status')).toContainText('範囲外は世界版');
  await expect(page.locator('.leaflet-tile-pane img[src*="/earthhillshade/"]').first()).toBeVisible();
  expect(await page.locator('.leaflet-tile-pane img[src*="/earthhillshade/"]').first().getAttribute('src')).toContain('/earthhillshade/'+Math.min(zoom,8)+'/');
  expect(domesticRequests).toHaveLength(0);
  expect(await page.evaluate(()=>window.__productionEdit.map.getZoom())).toBe(zoom);
});

test('Relief overlays detailed Japan tiles on world relief at maximum zoom',async({page})=>{
  await setup(page);
  await page.evaluate(()=>window.__productionEdit.map.setView([35,139],19,{animate:false}));
  await page.locator('.dtp-map-toggle').click();
  await expect(page.locator('.dtp-basemap-status')).toContainText('範囲外は世界版');
  for(const [layer,zoom] of [['hillshademap',16],['earthhillshade',8]]) {
    const tile=page.locator('.leaflet-tile-pane img[src*="/'+layer+'/"]').first();
    await expect(tile).toBeVisible();
    expect(await tile.getAttribute('src')).toContain('/'+layer+'/'+zoom+'/');
  }
  expect(await page.evaluate(()=>window.__productionEdit.map.getZoom())).toBe(19);
});

test('failed Japan tiles preserve the preceding map and allow another selection',async({page})=>{
  await setup(page);
  const toggle=page.locator('.dtp-map-toggle');
  await page.route('https://cyberjapandata.gsi.go.jp/xyz/hillshademap/**',route=>route.abort());
  await toggle.click();
  await expect(page.locator('.dtp-basemap-status')).toContainText('元の地図');
  await expect(page.locator('.dtp-map-retry')).toBeVisible();
  await expect(page.locator('.leaflet-tile-pane img[src*="tile.openstreetmap.org"]').first()).toBeVisible();
  await expect(toggle).toHaveAttribute('value', 'osm');
  await page.unroute('https://cyberjapandata.gsi.go.jp/xyz/hillshademap/**');
  await toggle.click();
  await expect(toggle).toHaveAttribute('value', 'japan-terrain');
  await toggle.click();
  await expect(page.locator('.dtp-basemap-status')).toHaveText('通常地図');
  await expect(page.locator('.dtp-map-retry')).toBeHidden();
  expect(await page.pageErrors()).toEqual([]);
});

test('partial Japan tile loss retains the world underlay and loaded details',async({page})=>{
  await setup(page);
  await page.route('https://cyberjapandata.gsi.go.jp/xyz/hillshademap/**',route=>route.abort(),{times:1});
  await page.locator('.dtp-map-toggle').click();
  await expect(page.locator('.dtp-basemap-status')).toContainText('範囲外は世界版');
  for(const path of ['hillshademap','earthhillshade']) {
    await expect(page.locator('img.leaflet-tile-loaded[src*="/'+path+'/"]').first()).toBeVisible();
  }
  await expect(page.locator('.dtp-map-retry')).toBeHidden();
  expect(await page.pageErrors()).toEqual([]);
});

for(const unload of [false,true]) test(`cancel pending relief on ${unload?'map removal':'rapid switching and zoom'}`,async({page})=>{
  await setup(page);
  const toggle=page.locator('.dtp-map-toggle');
  await expect(page.locator('.dtp-basemap-status')).toHaveText('通常地図');
  const held=[];
  await page.route('https://cyberjapandata.gsi.go.jp/**',route=>held.push(route));
  await toggle.click();
  await expect.poll(()=>held.length).toBeGreaterThan(0);
  await toggle.evaluate((el,unload)=>{
    const map=window.__productionEdit.map;
    if(unload) return void map.remove();
    for(let i=0;i<3;i++) el.click();
    map.setZoom(14,{animate:false});
  },unload);
  await page.unroute('https://cyberjapandata.gsi.go.jp/**');
  await Promise.all(held.map(route=>route.abort()));
  if(unload) {
    await expect(toggle).toBeHidden();
    await expect(page.locator('.dtp-map-retry, .dtp-basemap-status')).toHaveCount(0);
  } else {
    await expect(toggle).toHaveAttribute('value', 'osm');
    await expect(page.locator('.dtp-basemap-status')).toHaveText('通常地図');
    await expect(page.locator('img.leaflet-tile-loaded[src*="tile.openstreetmap.org/14/"]').first()).toBeVisible();
    await expect(page.locator('.leaflet-marker-icon')).toHaveCount(1);
  }
  await expect(page.locator('.dtp-map-retry')).toBeHidden();
  await expect(page.locator('img[src*="cyberjapandata.gsi.go.jp"]')).toHaveCount(0);
  expect(await page.pageErrors()).toEqual([]);
});

for (const settingsReady of [true, false]) {
test('startup gates Leaflet interaction on visible and clustered markers, settings success: ' + settingsReady, async ({page}) => {
  await page.route('https://**/*', route => route.abort());
  await page.addInitScript(() => { window.__rawPermissions = true; });
  await page.goto('/map-edit');
  await page.evaluate(pin => {
    const {map,initializeApp} = __productionEdit;
    map.setView([35,139],15);
    __gasMock.clear();
    pin.permissions = { canEdit: true };
    __gasMock.enqueue('getMapData',{response:[pin,{...pin,id:'b',lng:139.01},
      {...pin,id:'c',lng:139.01001,permissions:{canEdit:false}}]});
    __gasMock.enqueue('getRouteGroups',{response:[]});
    __gasMock.enqueue('getTracks',{response:{ok:true,tracks:[]}});
    __gasMock.enqueue('getAppSettings',{defer:'last'});
    __gasMock.enqueue('ensureMediaDriveStructure',{response:{ok:true}});
    window.pending = initializeApp();
  },pin);
  await expect(page.locator('#side-placed .list-item')).toHaveCount(3);
  const icon = page.locator('.leaflet-marker-icon[data-pin-id="map-a"]');
  await expect(icon).toBeVisible();
  expect(await page.evaluate(() => {
    window.first = __productionEdit.state.markers['map-a'];
    return first.dragging.enabled();
  })).toBe(false);
  const box = await icon.boundingBox();
  await page.mouse.click(box.x+box.width/2, box.y+box.height/2);
  expect(await page.evaluate(() => __productionEdit.state.initializing)).toBe(true);
  await expect(page.locator('.dtp-pin-card')).toHaveCount(0);
  await page.evaluate(() => first.fire('click'));
  await expect(page.locator('.dtp-pin-card')).toHaveCount(0);
  await page.evaluate(async settingsReady => {
    __gasMock.resolve('last',settingsReady ? {ok:true,permissions:{canCreatePin:true}} : {ok:false});
    await window.pending;
  }, settingsReady);
  expect(await page.evaluate(() => {
    const {markers,initializing} = __productionEdit.state;
    return [initializing, markers['map-a'] === first, markers['map-a'].dragging.enabled(),
      markers.b.options.draggable, markers.c.options.draggable, canEdit()];
  })).toEqual([false,true,settingsReady,settingsReady,false,settingsReady]);
  await icon.click();
  await expect(page.locator('.dtp-pin-title')).toHaveText(pin.title);
  expect(await page.evaluate(() => __gasMock.calls.some(c => c.method === 'ensureMediaDriveStructure'))).toBe(false);
});
}

test('map and list share numbering, including updated visibility and share targets', async ({page}) => {
  await setup(page);
  const scans = await page.evaluate(async pin => {
    let scans = 0;
    const ids = getRoutePinIdsForDisplay;
    window.getRoutePinIdsForDisplay = (group,filter) => {
      if (!filter) scans++;
      return ids(group,filter);
    };
    __gasMock.enqueue('getMapData',{response:[pin,{...pin,id:'b',lat:null,lng:null}]});
    __gasMock.enqueue('getRouteGroups',{response:[
      {id:'one',color:'#2196f3',pinIds:['b',pin.id],showLine:false},
      {id:'two',color:'#4caf50',pinIds:[pin.id],showLine:false}
    ]});
    await __productionEdit.loadMapData();
    const initial = scans;
    setPreviewMode(true);
    const preview = scans - initial;
    setPreviewMode(false);
    return [initial,preview,scans - initial - preview];
  },pin);
  const badges = page.locator('.map-route-number-badge, #side-placed .list-route-number-badge');
  async function check(number,color) {
    await expect(badges).toHaveText([number,number]);
    expect(await badges.evaluateAll(nodes => nodes.map(n => n.style.getPropertyValue('--route-badge-color').trim()))).toEqual([color,color]);
  }
  await check('2','#2196f3');
  expect.soft(scans).toEqual([2,2,2]);
  await page.evaluate(() => {
    __productionEdit.state.shareManager.routeTargets = [{type:'pin-route',id:'two'}];
    updateShareFilterPreview();
  });
  await check('1','#4caf50');
  await page.evaluate(() => {
    __productionEdit.state.shareManager.routeTargets = [];
    updateShareFilterPreview();
  });
  await expect(badges).toHaveCount(0);
});

test('route display controls cannot replace the pending pin order within 500 ms', async ({page}) => {
  await setup(page);
  await page.clock.install();
  await page.clock.pauseAt(new Date(Date.now()+2000));
  await page.evaluate(async pin => {
    __gasMock.clear();
    __gasMock.enqueue('getMapData',{response:[pin,{...pin,id:'b',lng:139.02}]});
    __gasMock.enqueue('getRouteGroups',{response:[{id:'one',pinIds:[pin.id,'b']}]});
    __gasMock.enqueue('setRoutePins',{response:{ok:true,pinIds:['b',pin.id]}});
    await __productionEdit.loadMapData();
    openRouteEditOverlay('one');
    updateRoutePinsOptimistic('one',['b',pin.id]);
  },pin);
  await page.clock.fastForward(499);
  expect(await page.evaluate(() => {
    const visibility = document.querySelector('#route-list .route-visibility');
    const numbers = document.querySelector('#route-edit-controls [data-target="showNumbers"]');
    visibility.click();
    numbers.click();
    return [visibility.disabled,numbers.disabled,__productionEdit.state.routePendingSave.one.kind,__gasMock.calls.length];
  })).toEqual([true,true,'pins',2]);
  await page.clock.fastForward(1);
  expect(await page.evaluate(() => __gasMock.calls.slice(2).map(c=>[c.method,c.payload.pinIds]))).toEqual([['setRoutePins',['b',pin.id]]]);
  await expect(page.locator('#route-edit-controls [data-target="showNumbers"]')).toBeEnabled();
});

test('editing visibility updates both badges and restores both when saving fails', async ({page}) => {
  await setup(page);
  await page.evaluate(async pin => {
    __gasMock.enqueue('getMapData',{response:[pin]});
    __gasMock.enqueue('getRouteGroups',{response:[{id:'one',color:'#2196f3',pinIds:[pin.id]}]});
    __gasMock.enqueue('saveRouteGroup',{defer:'visibility'});
    await __productionEdit.loadMapData();
    document.querySelector('#route-list .route-visibility').click();
    window.savingVisibility = flushPendingRouteSave('one');
  },pin);
  const badges = page.locator('.map-route-number-badge, #side-placed .list-route-number-badge');
  expect(await badges.count()).toBe(0);
  await page.evaluate(async () => {
    __gasMock.reject('visibility','offline');
    await window.savingVisibility;
  });
  await expect(badges).toHaveText(['1','1']);
});

test('the last request times out at 12 seconds in the current language and retries',async({page})=>{
  await setup(page);
  const toggle=page.locator('.dtp-map-toggle');
  const retry=page.locator('.dtp-map-retry');
  await page.clock.install();
  await page.clock.pauseAt(new Date(Date.now()+1000));
  const held=[];
  await page.route('https://cyberjapandata.gsi.go.jp/**',route=>held.push(route));
  await toggle.evaluate(el=>{el.click();el.click();el.click();});
  await expect.poll(()=>held.length).toBeGreaterThan(0);
  const language=page.locator('#language-picker');
  await language.focus();
  await language.evaluate(el=>el.click());
  await expect(toggle).toHaveAccessibleName(/Standard map.*Cancel.*Shaded relief/);
  expect(await page.locator('.leaflet-tile-pane .leaflet-layer').evaluateAll(layers=>
    layers.map(layer=>getComputedStyle(layer).opacity))).toEqual(['1','0','0']);
  await page.clock.fastForward(11999);
  await expect(retry).toBeHidden();
  await page.clock.fastForward(1);
  await expect(retry).toBeVisible();
  await expect(language).toBeFocused();
  await expect(toggle).toHaveAttribute('value', 'osm');
  await expect(toggle).toHaveAccessibleName(/Standard map.*Shaded relief/);
  await expect(page.locator('.dtp-basemap-status')).toContainText('Showing the previous map');
  await expect(page.locator('.leaflet-control-attribution')).not.toContainText('地理院');
  await page.clock.resume();
  await page.unroute('https://cyberjapandata.gsi.go.jp/**');
  await Promise.all(held.map(route=>route.abort()));
  await retry.click();
  await expect(toggle).toBeFocused();
  await expect(toggle).toHaveAttribute('value', 'japan-terrain');
  await expect(page.locator('.dtp-basemap-status')).toContainText('global relief');
  expect(await page.pageErrors()).toEqual([]);
});
