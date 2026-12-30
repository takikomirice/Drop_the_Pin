const {test, expect} = require('@playwright/test');

const pin = {id:'point', title:'観察地点', description:'メモ', lat:35, lng:139, tags:[], links:[], color:'#22643d', icon:'default'};
const pins = [pin, {...pin,id:'other',title:'別の地点',lat:null,lng:null}];
test.use({viewport:{width:1280,height:800}});
test.beforeEach(async ({page,baseURL}) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
});
test.afterEach(async ({page}) => {
  expect(await page.evaluate(() => [__runtime.pageErrors,__runtime.unhandledRejections])).toEqual([[],[]]);
});

async function start(page, {shared=false,narrow=false,viewer=false}={}) {
  if (narrow) await page.setViewportSize({width:700,height:812});
  if (viewer) await page.route('**/map-edit', async route => {
    const response = await route.fetch();
    const body = (await response.text()).replace('"edit-token-browser-test"', '""')
      .replace(/<template data-dtp-audio-editor-boundary="start">[\s\S]*?<template data-dtp-audio-editor-boundary="end"><\/template>/, '');
    await route.fulfill({response,body});
  });
  await page.goto(shared ? '/map-shared' : '/map-edit');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  if (narrow) {
    await page.setViewportSize({width:375,height:812});
    await page.waitForFunction(() => (window.__productionEdit || window.__productionShared).state.narrowView);
  }
  await page.evaluate(async ({shared,pins}) => {
    if (shared) {
      __gasMock.enqueue('getSharedViewData',{response:{ok:true,pins}});
      await __productionShared.initializeSharedView();
      return;
    }
    __gasMock.enqueue('getMapData',{response:pins});
    __gasMock.enqueue('getAppSettings',{response:{ok:true}});
    __gasMock.enqueue('getRouteGroups',{response:[]});
    __gasMock.enqueue('getTracks',{response:{ok:true,tracks:[]}});
    __gasMock.enqueue('ensureMediaDriveStructure',{response:{ok:true}});
    __gasMock.enqueue('listInputPresets',{response:{ok:true,presets:[]}});
    __gasMock.enqueue('getRootFolderContents',{response:{folders:[]}});
    __productionEdit.map.setView([35,139],15);
    await __productionEdit.initializeApp();
  }, {shared,pins:narrow ? Array.from({length:12},(_,i)=>({...pin,id:'point'+i,lat:35+i*0.01})) : pins});
  if (narrow) expect(await page.evaluate(() => (window.__productionEdit || window.__productionShared).state.narrowView)).toBe(true);
}

async function resizeForm(page,narrow) {
  await page.setViewportSize({width:narrow ? 375 : 1280,height:812});
  await page.waitForFunction(narrow => __productionEdit.state.narrowView === narrow,narrow);
}

async function suspendDiscard(page,kind) {
  await start(page);
  await page.evaluate(kind => {
    if (kind === 'edit') openPinEditor(__productionEdit.state.pins[0]);
    else if (kind === 'upload') openUploadModal();
    else {
      // Start at the real preview with a synthetic audio draft, without encoding a file.
      __productionEdit.state.audioImport.operation = {operationMode:'create-pin'};
      openAudioImportPreview({title:'録音'});
    }
  },kind);
  const prefix = kind === 'edit' ? 'edit' : 'upload';
  await page.locator('#'+prefix+'-desc').fill('観察メモ');
  await page.locator('#'+prefix+'-cancel').click();
  await expect(page.locator('#app-confirmation-confirm')).toHaveText('破棄する');
  await resizeForm(page,true);
  return page.locator('#'+prefix+'-desc');
}

for (const kind of ['edit','upload','audio']) {
  for (const discard of [true,false]) {
    test(kind+' discard confirmation at 375px restores only retained input: discard='+discard, async ({page}) => {
      const field = await suspendDiscard(page,kind);
      await page.locator(discard ? '#app-confirmation-confirm' : '#app-confirmation-cancel').click();
      await resizeForm(page,false);
      expect(await field.isVisible()).toBe(!discard);
      if (!discard) await expect(field).toHaveValue('観察メモ');
      const state = await page.evaluate(() => {
        const {editingPinId,audioImport} = __productionEdit.state;
        return [editingPinId,audioImport.previewing,!!audioImport.operation];
      });
      expect(state).toEqual([!discard && kind === 'edit' ? pin.id : null,
        !discard && kind === 'audio',!discard && kind === 'audio']);
    });
  }

  test(kind+' stays behind the discard dialog if the desktop width returns first', async ({page}) => {
    const field = await suspendDiscard(page,kind);
    await resizeForm(page,false);
    expect(await page.locator('#app-confirmation-confirm').evaluate(el => !!el.closest('[inert]'))).toBe(false);
    await page.locator('#app-confirmation-cancel').click();
    await expect(field).toBeVisible();
    await expect(field).toHaveValue('観察メモ');
    await page.keyboard.press('Escape');
    await resizeForm(page,true);
    await resizeForm(page,false);
    await page.locator('#app-confirmation-confirm').click();
    await expect(field).toBeHidden();
  });
}

test('a delayed discard never restores or cancels a replacement editing session', async ({page}) => {
  const field = await suspendDiscard(page,'edit');
  // Simulate replacement while suspended, then resolve the previous session's confirmation.
  await page.evaluate(() => {
    const state = __productionEdit.state;
    state.editDraft = {values:'other'};
    state.editingPinId = 'other';
    document.getElementById('edit-desc').value = '次の下書き';
  });
  await page.locator('#app-confirmation-confirm').click();
  await resizeForm(page,false);
  expect(await page.evaluate(() => __productionEdit.state.editingPinId)).toBe('other');
  await expect(field).toHaveValue('次の下書き');
  await expect(field).toBeHidden();
});

async function tabTo(page, selector) {
  const target = page.locator(selector);
  await expect(target).toBeVisible();
  for (let n=0; n<50 && !await target.evaluate(el => document.activeElement === el); n++)
    await page.keyboard.press('Tab');
  await expect(target).toBeFocused();
}

async function beginNew(page) {
  await start(page);
  await tabTo(page,'#pin-add-btn');
  await page.keyboard.press('Enter');
  await tabTo(page,'#add-single-pin-button');
  await page.keyboard.press('Enter');
  await tabTo(page,'#upload-title');
  await page.keyboard.type('new');
  await tabTo(page,'#upload-submit');
  await page.keyboard.press('Enter');
  await expect(page.locator('#placement-bar')).toBeVisible();
}

async function overlap(page,a,b) {
  const [one,two] = await Promise.all([a,b].map(selector=>page.locator(selector).boundingBox()));
  return Math.max(0, Math.min(one.x+one.width,two.x+two.width)-Math.max(one.x,two.x))
    * Math.max(0, Math.min(one.y+one.height,two.y+two.height)-Math.max(one.y,two.y));
}

test('placement hint leaves the search toggle clickable', async ({page}) => {
  await start(page);
  await page.locator('#pin-add-btn').click();
  await page.locator('#add-single-pin-button').click();
  await page.locator('#upload-title').fill('新規');
  await page.locator('#upload-submit').click();
  await expect(page.locator('#hint-bar')).toBeVisible();
  expect(await overlap(page,'#hint-bar','#map-search-toggle')).toBe(0);
  const marker = await page.evaluate(() => {
    const box = __productionEdit.state.placement.marker.getElement().getBoundingClientRect();
    return {x:box.x+box.width/2,y:box.y+box.height/2,lng:__productionEdit.state.placement.marker.getLatLng().lng};
  });
  await page.mouse.move(marker.x,marker.y);
  await page.mouse.down();
  await page.mouse.move(marker.x+60,marker.y,{steps:10});
  await page.mouse.up();
  expect(await page.evaluate(()=>__productionEdit.state.placement.marker.getLatLng().lng)).toBeGreaterThan(marker.lng);
  await page.locator('#map-search-toggle').click();
});

test('keyboard places, backs out to the draft and saves once at the corrected point', async ({page}) => {
  await beginNew(page);
  const coords = () => page.evaluate(() => __productionEdit.state.placement.marker.getLatLng());
  const before = await coords();
  await page.keyboard.press('ArrowRight');
  expect((await coords()).lng).toBeGreaterThan(before.lng);
  await page.keyboard.press('Escape');
  await expect(page.locator('#upload-title')).toHaveValue('new');
  await tabTo(page,'#upload-submit');
  await page.keyboard.press('Enter');
  await expect(page.locator('#hint-bar')).toContainText('矢印');
  await page.keyboard.press('ArrowUp');
  const after = await coords();
  expect(after.lat).toBeGreaterThan(before.lat);
  await page.evaluate(()=>__gasMock.enqueue('saveMapData',{response:{ok:true,id:'new',permissions:{canEdit:true,canDelete:true,canDuplicate:true}}}));
  await page.keyboard.press('Enter');
  await expect(page.locator('#placement-bar')).toBeHidden();
  expect(await page.evaluate(() => __gasMock.calls.filter(c=>c.method==='saveMapData').map(c=>c.payload)))
    .toEqual([expect.objectContaining({lat:after.lat,lng:after.lng,title:'new'})]);
});

test('row selection stays on Enter, then Tab opens the menu and details', async ({page}) => {
  await start(page);
  await tabTo(page,'#side-placed .list-item');
  await page.keyboard.press('Enter');
  await expect(page.locator('#side-placed .list-item')).toHaveAttribute('aria-pressed','true');
  await page.keyboard.press('Tab');
  await page.keyboard.press('Enter');
  await tabTo(page,'#pin-menu-detail');
  await page.keyboard.press('Enter');
  await expect(page.locator('#pin-detail-overlay')).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(page.locator('#side-placed .list-item')).toHaveAttribute('aria-pressed','true');
});

test('menu allows keyboard correction from the saved position, cancel and save', async ({page}) => {
  await start(page);
  for (const cancel of [true,false]) {
    await tabTo(page,'#side-placed .pin-row-menu-btn');
    await page.keyboard.press('Enter');
    await expect(page.locator('#pin-menu-place')).toHaveText('位置を変更');
    await tabTo(page,'#pin-menu-place');
    await page.keyboard.press('Enter');
    expect(await page.evaluate(()=>__productionEdit.state.placement.marker.getLatLng())).toEqual({lat:35,lng:139});
    await page.keyboard.press('ArrowLeft');
    if (cancel) await page.keyboard.press('Escape');
    else {
      await page.evaluate(()=>__gasMock.enqueue('movePin',{response:{ok:true,updatedAt:'moved'}}));
      await page.keyboard.press('Enter');
    }
    await expect(page.locator('#placement-bar')).toBeHidden();
    expect(await page.evaluate(()=>__gasMock.calls.filter(c=>c.method==='movePin').length)).toBe(cancel?0:1);
  }
  expect(await page.evaluate(()=>__productionEdit.state.pins[0].lng)).toBeLessThan(139);
});

for (const bucket of ['placed','unplaced']) {
  for (const cancel of ['Escape','back']) {
    test(bucket+' placement returns focus to its menu on '+cancel, async ({page}) => {
      await start(page);
      if (bucket === 'unplaced') await page.locator('#pin-tab-unplaced').click();
      const menu = page.locator('#side-'+bucket+' .pin-row-menu-btn');
      await menu.press('Enter');
      await expect(page.locator('#pin-menu-place')).toHaveText(bucket === 'placed' ? '位置を変更' : '配置開始');
      await page.locator('#pin-menu-place').press('Enter');
      await expect(page.locator('#placement-confirm')).toBeFocused();
      if (cancel === 'Escape') await page.keyboard.press('Escape');
      else {
        // An intervening list refresh replaces the original button.
        await page.evaluate(() => renderSidePanel());
        await page.locator('#placement-cancel').click();
      }
      await expect(page.locator('#placement-bar')).toBeHidden();
      expect(await page.evaluate(() => document.activeElement.tagName)).toBe('BUTTON');
      await expect(menu).toBeFocused();
      expect(await page.evaluate(() => __gasMock.calls.some(c => c.method === 'movePin'))).toBe(false);
    });
  }
}

test('placement hints name the keyboard target and map arrows still pan the map', async ({page}) => {
  await beginNew(page);
  const read = () => page.evaluate(() => ({
    center:__productionEdit.map.getCenter().lng,
    point:__productionEdit.state.placement.marker.getLatLng()
  }));
  const before = await read();
  await page.locator('#map').focus();
  await page.keyboard.press('ArrowRight');
  await expect.poll(async () => (await read()).center).toBeGreaterThan(before.center);
  expect((await read()).point).toEqual(before.point);
  await expect(page.locator('#placement-confirm')).toHaveAccessibleDescription(/「配置」.*フォーカス.*矢印.*Enter/);
});

test('switching tabs excludes old selections from bulk actions', async ({page}) => {
  await start(page);
  await page.locator('#side-placed .list-item').click();
  await page.locator('#pin-tab-unplaced').click();
  await page.locator('#side-unplaced .list-item').click();
  expect(await page.evaluate(()=>Array.from(__productionEdit.state.selectedPinIds))).toEqual(['other']);
  await page.locator('#pin-tab-placed').click();
  await expect(page.locator('#side-placed .list-item')).toHaveAttribute('aria-pressed','false');
});

test('preview warns about the address while edit credentials are present', async ({page}) => {
  await start(page);
  await page.locator('#edit-toggle').click();
  await expect(page.locator('#edit-address-warning')).toBeInViewport({ratio:1});
  await expect(page.locator('#edit-address-warning')).toContainText(/アドレス.*渡さない/);
  await page.locator('#edit-toggle').click();
  await expect(page.locator('#edit-address-warning')).toBeHidden();
});

test('changing width while adding a pin does not leave an invisible modal or discard input', async ({page}) => {
  await start(page);
  await page.locator('#pin-add-btn').click();
  await page.locator('#add-single-pin-button').click();
  await page.locator('#upload-title').fill('観察日誌');
  await page.waitForFunction(() => !__productionEdit.hasPendingMutationWork());
  await page.setViewportSize({width:375,height:812});
  await expect(page.locator('body')).toHaveClass(/narrow-view/);
  await expect(page.locator('#app-confirmation-overlay')).toBeHidden();
  await page.locator('#map-search-input').focus();
  await expect(page.locator('#map-search-input')).toBeFocused();
  await page.setViewportSize({width:1280,height:800});
  await expect(page.locator('#upload-title')).toBeVisible();
  await expect(page.locator('#upload-title')).toHaveValue('観察日誌');
});

test.describe('touch', () => {
  test.use({hasTouch:true});
  test('direct 375px startup keeps the narrow layout before and after loading data', async ({page}) => {
    await page.setViewportSize({width:375,height:812});
    await page.route('**/map-edit', async route => {
      const response = await route.fetch();
      // Remove just the harness's desktop override, leaving the app's matchMedia result intact.
      await route.fulfill({response,body:(await response.text()).replace('state.narrowView = false;', '')});
    });
    await page.goto('/map-edit');
    await page.evaluate(() => DtpI18n.setLanguage('ja'));
    expect(await page.evaluate(() => __productionEdit.state.narrowView)).toBe(true);
    await page.evaluate(async () => {
      __gasMock.enqueue('getMapData',{response:[]});
      __gasMock.enqueue('getAppSettings',{response:{ok:true}});
      __gasMock.enqueue('getRouteGroups',{response:[]});
      __gasMock.enqueue('getTracks',{response:{ok:true,tracks:[]}});
      __gasMock.enqueue('ensureMediaDriveStructure',{response:{ok:true}});
      await __productionEdit.initializeApp();
    });
    await expect(page.locator('#pin-add-btn')).toBeHidden();
    await expect(page.locator('#edit-address-warning')).toBeVisible();
    expect(await page.evaluate(() => [__productionEdit.state.narrowView, canEdit()])).toEqual([true,false]);
  });
  test('a pin near the lower left edge leaves both zoom buttons usable', async ({page}) => {
    await start(page,{narrow:true});
    await page.evaluate(() => {
      const {state,map} = __productionEdit;
      map.setView([35,139],15,{animate:false});
      map.panBy([116,-150],{animate:false});
      focusPin(state.pins[0]);
    });
    await expect(page.locator('.dtp-stop-panel')).toBeVisible();
    await page.waitForFunction(() => !__productionEdit.map._panAnim?._inProgress);
    expect(await overlap(page,'.dtp-stop-panel','.leaflet-control-zoom')).toBe(0);
  });
  test('narrow edit link permits browsing only and warns about the address', async ({page}) => {
    await start(page,{narrow:true});
    expect(await page.evaluate(()=>canEdit())).toBe(false);
    await expect.soft(page.locator('#pin-add-btn')).toBeHidden();
    await expect(page.locator('#edit-address-warning')).toBeInViewport({ratio:1});
    await expect(page.locator('#edit-address-warning')).toContainText(/アドレス.*渡さない/);
  });
  for (const mode of ['viewer','edit','shared']) test('scrolled list opens popup away from sheet and zoom in '+mode, async ({page}) => {
    const shared = mode === 'shared';
    await start(page,{shared,narrow:true,viewer:mode==='viewer'});
    if (mode==='viewer') {
      expect(await page.evaluate(()=>hasEditToken)).toBe(false);
      await expect(page.locator('#audio-editor-overlay')).toHaveCount(0);
      await expect(page.locator('#edit-address-warning')).toBeHidden();
    }
    const list = shared ? '#shared-list' : '#mobile-pin-list';
    const sheet = shared ? '#shared-side-panel' : '#side-panel';
    await page.locator(shared?'#shared-mobile-pins-tab':'#mobile-sheet-pin-tab').tap();
    const last = page.locator(list+' .list-item').last();
    await last.scrollIntoViewIfNeeded();
    await last.tap();
    await expect(page.locator('.dtp-stop-panel')).toBeVisible();
    await expect(page.locator(sheet)).toBeHidden();
    await expect.poll(async () => ({
      zoom:await overlap(page,'.dtp-stop-panel','.leaflet-control-zoom'),
      credit:await overlap(page,'.dtp-stop-panel','.leaflet-control-attribution'),
      scale:await overlap(page,'.dtp-stop-panel','.leaflet-control-scale')
    })).toEqual({zoom:0,credit:0,scale:0});
    await expect(page.locator('.dtp-stop-panel')).toBeInViewport({ratio:1});
    await page.locator('.dtp-info-toggle').tap();
    await page.locator('.dtp-pin-more').tap();
    await expect(page.locator(shared?'#shared-detail-overlay':'#pin-detail-overlay')).toBeVisible();
  });
});
