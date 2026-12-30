const { test, expect } = require('@playwright/test');
const { glassRoute } = require('../fixtures/glass-route');

for (const mode of ['shared', 'edit', 'viewer', 'preview']) {
  test(mode + ' selects a route stop from the map and navigates without fetching audio', async ({page}) => {
    const mobile = ['viewer','shared'].includes(mode);
    await page.setViewportSize(mobile ? {width:390,height:844} : {width:1440,height:900});
    await page.route('https://**/*', route => route.abort());
    await page.goto(mode === 'shared' ? '/map-shared' : '/map-edit' + (mode === 'viewer' ? '?viewer' : ''));
    await page.evaluate(({ mode, data }) => {
      const api = window.__productionShared || window.__productionEdit;
      api.state.pins = data.pins.slice(0,6);
      api.state.routeGroups = [{id:'tour',routeId:'tour',name:data.journeys.tokyo.name,pinIds:data.sharedPinIds,color:'#2265cc'}];
      if (mode === 'shared') api.renderSharedMap();
      else {
        api.state.narrowView = matchMedia('(max-width:640px)').matches;
        api.state.previewMode = mode === 'preview';
        api.renderAccessMode();
        api.renderPins();
      }
      (api.map || api.ensureSharedMap()).setView([35.6586,139.7454],16,{animate:false});
    }, {mode,data:glassRoute()});
    await page.locator('.leaflet-marker-icon[title="東京タワー"]').click();
    await expect(page.locator('.dtp-pin-card')).toBeVisible();
    await expect(page.locator('.dtp-route-heading')).toHaveText('東京名所巡り',{timeout:1500});
    await expect(page.locator('.leaflet-popup')).toHaveCount(0);
    const box = await page.locator('.dtp-stop-panel').boundingBox();
    expect(Object.values(box).map(Math.round)).toEqual(mobile ? [0,490,390,354] : [20,20,389,846]);
    await expect(page.locator('.dtp-stop[aria-current=true] .dtp-number')).toHaveText('1');
    await expect(page.locator('.dtp-pin-edit')).toHaveCount(mode==='edit'?1:0);
    if (mobile) await page.locator('.dtp-next').click();
    else await page.locator('.dtp-stop').nth(1).click();
    await expect(page.locator('.dtp-pin-title')).toHaveText('港区役所');
    await expect(page.locator('.dtp-stop[aria-current=true] .dtp-number')).toHaveText('2');
    await expect(page.locator('.dtp-current-marker')).toHaveAttribute('title','港区役所');
    if (mode === 'edit') {
      await page.locator('.dtp-pin-edit').click();
      await expect(page.locator('#edit-route-name')).toHaveText('東京名所巡り',{timeout:1500});
      await expect(page.locator('#edit-number')).toHaveText('2');
      await page.setViewportSize({width:761,height:844});
      await page.locator('#edit-overlay .language-picker').click();
      expect(await page.locator('#edit-title-heading').evaluate(e=>e.scrollHeight<=e.clientHeight)).toBe(true);
      await page.locator('#edit-cancel').click();
      await expect(page.locator('.dtp-pin-title')).toHaveText('港区役所');
      await page.setViewportSize({width:390,height:844});
      await expect(page.locator('body')).toHaveClass(/narrow-view/);
      await expect(page.locator('.dtp-pin-edit')).toHaveCount(0);
      await expect(page.locator('.dtp-pin-title')).toHaveText('港区役所');
      await expect(page.locator('#edit-address-warning')).toBeInViewport({ratio:1});
    }
    expect(await page.evaluate(()=>__gasMock.calls.filter(c=>/PinAudioData$/.test(c.method)).length)).toBe(0);
  });
}

for (const width of [641,760,761]) test('draft survives preview and restricted width at '+width, async ({page}) => {
  await page.setViewportSize({width,height:844});
  await page.route('https://**/*', route=>route.abort());
  await page.goto('/map-edit');
  await page.evaluate(pin=>{
    const api=__productionEdit;
    api.state.pins=[pin];
    api.map.setView([pin.lat,pin.lng],15,{animate:false});
    api.renderAccessMode();
    api.renderPins();
    api.openPinEditor(pin);
  },glassRoute().pins[1]);
  await page.locator('#edit-title').fill('Draft');
  await expect(page.locator('#edit-overlay details')).toBeVisible({timeout:1500});
  const box=await page.locator('#edit-overlay .sheet-body').boundingBox();
  expect(Math.round(box.x)).toBe(width>760?20:0);
  if(width<=760) {
    const credit=page.locator('.leaflet-control-attribution');
    await expect.poll(async()=> {
      const rect=await credit.boundingBox();
      return rect.y+rect.height;
    },{timeout:1500}).toBeLessThanOrEqual(box.y);
  }
  await page.locator('#edit-preview').click();
  await expect(page.locator('#edit-title')).toBeHidden();
  await page.locator('#edit-toggle').click();
  await expect(page.locator('#edit-title')).toHaveValue('Draft');
  await page.setViewportSize({width:390,height:844});
  await expect(page.locator('#edit-save')).toBeHidden();
  expect(await page.evaluate(()=>canEdit())).toBe(false);
  await page.setViewportSize({width,height:844});
  await expect(page.locator('#edit-title')).toHaveValue('Draft');
  await page.evaluate(()=>__gasMock.enqueue('updatePinDetails',{response:{ok:true,updatedAt:'saved'}}));
  await page.locator('#edit-save').click();
  await expect(page.locator('#edit-title')).toBeHidden();
  expect(await page.evaluate(()=>__productionEdit.state.pins[0].title)).toBe('Draft');
});

test('editor trims local audio, replaces it on the same revision and plays the saved MP3', async ({ page }) => {
  const { wavFilePayload } = require('./audio-fixtures');
  await page.route('https://**/*', route=>route.abort());
  await page.goto('/map-edit?media=real');
  await page.evaluate(async pin=>{
    const api=__productionEdit;
    api.state.pins=[pin];
    api.renderAccessMode();
    api.openPinEditor(pin);
    const source=await (await fetch('/audio-vendor.js')).text();
    __gasMock.enqueue('getAudioVendorBundle',{response:{version:'1.50.8',source}});
    __gasMock.enqueue('saveImportAudioItem',{response:{ok:true,pin:{...pin,updatedAt:'saved'}}});
  },glassRoute().pins[0]);
  await page.locator('#edit-change-audio').click();
  await page.locator('#pin-audio-source-local').click();
  await page.locator('#pin-audio-attach-file-input').setInputFiles(wavFilePayload({name:'test.wav',channels:1,durationSeconds:3}));
  await expect(page.locator('[data-hae-editor]')).toBeVisible({timeout:12000});
  await page.evaluate(()=>HemisphereAudioEditor.setSelection(.5,2));
  await page.locator('[data-hae-confirm]').click();
  await page.locator('[data-hae-use-result]').click({timeout:12000});
  await page.locator('#upload-submit').click();
  await expect.poll(()=>page.evaluate(()=>__productionEdit.state.pins[0].updatedAt)).toBe('saved');
  const saved=await page.evaluate(()=>{
    const {operationMode,targetPinId,expectedUpdatedAt,audioBase64:base64}=__gasMock.calls.find(c=>c.method==='saveImportAudioItem').payload;
    __gasMock.enqueue('getPinAudioData',{response:{ok:true,mimeType:'audio/mpeg',byteLength:atob(base64).length,base64}});
    __productionEdit.openPinEditor(__productionEdit.state.pins[0]);
    return [operationMode,targetPinId,expectedUpdatedAt];
  });
  expect(saved).toEqual(['replace-existing-audio','tower',glassRoute().pins[0].updatedAt]);
  await page.locator('#edit-audio .dtp-audio-play').click();
  const player=page.locator('#edit-audio audio');
  await expect.poll(()=>player.evaluate(audio=>audio.currentTime)).toBeGreaterThan(.15);
  expect(await player.evaluate(audio=>audio.duration)).toBeCloseTo(1.5,0);
  await page.locator('#edit-cancel').click();
  await expect(page.locator('#pin-audio-runtime')).toHaveJSProperty('paused',true);
});
