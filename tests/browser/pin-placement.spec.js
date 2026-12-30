const { test, expect } = require('@playwright/test');

const pin = { permissions: { canEdit: true, canDelete: true, canDuplicate: true }, id: 'p', title: 'sample', description: 'draft', lat: 35, lng: 139,
  color: '#e53935', icon: 'default', links: [], tags: [], status: 'pending', updatedAt: 'before' };

test.beforeEach(async ({page}) => {
  await page.goto('/production-edit');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await page.evaluate(pin => {
    const {state} = window.__productionEdit;
    state.pins = [pin];
    state.contextPinId = pin.id;
    window.clickId = id => document.getElementById(id).dispatchEvent(new MouseEvent('click'));
    window.callsFor = method => window.__gasMock.calls.filter(call => call.method === method);
  }, pin);
});

test.afterEach(async ({page}) => {
  expect(await page.evaluate(() => [window.__runtime.pageErrors, window.__runtime.unhandledRejections])).toEqual([[], []]);
});

async function start(page, options = {}) {
  await page.evaluate(async ({photo, duplicate, existing}) => {
    const {state} = window.__productionEdit;
    if (existing) {
      state.pins[0].lat = state.pins[0].lng = null;
      clickId('pin-menu-place');
    } else {
      if (photo) {
        const canvas = document.createElement('canvas');
        const blob = await new Promise(resolve => canvas.toBlob(resolve, 'image/jpeg'));
        state.upload.uploadFile = new File([blob], 'test.jpg', {type:'image/jpeg'});
      }
      document.getElementById('upload-title').value = duplicate ? 'sample' : 'new';
      document.getElementById('upload-desc').value = 'keep draft';
      clickId('upload-submit');
    }
    state.placement.marker.getLatLng = () => ({lat: 35, lng: 139});
  }, options);
}

for (const [method, options] of [
  ['saveMapData', {}], ['saveMapData', {duplicate:true}],
  ['saveImportPhotoItem', {photo:true, duplicate:true}], ['movePin', {existing:true}]
]) {
  test(method + ' sends once and blocks back, switch and preview ' + JSON.stringify(options), async ({page}) => {
    await start(page, options);
    await page.evaluate(({method, options}) => {
      window.__gasMock.enqueue(method, {defer:'save'});
      clickId('placement-confirm');
      if (options.duplicate) {
        const proceed = document.getElementById('dup-save-anyway').onclick;
        proceed();
        proceed();
      }
      clickId('placement-confirm');
    }, {method,options});
    await page.waitForFunction(method => callsFor(method).length > 0, method);
    await page.evaluate(() => DtpI18n.setLanguage('en'));
    await expect(page.locator('#placement-confirm')).toHaveText('Saving…');
    await page.evaluate(() => DtpI18n.setLanguage('ja'));
    await expect(page.locator('#placement-confirm')).toHaveText('保存中…');
    expect(await page.evaluate(method => callsFor(method).length, method)).toBe(1);
    await expect(page.locator('#app-notification-overlay')).not.toHaveClass(/open/);
    await page.keyboard.press('Escape');
    expect(await page.evaluate(() => {
      const api = window.__productionEdit;
      clickId('placement-cancel');
      clickId('pin-menu-place');
      clickId('pin-menu-duplicate-point');
      clickId('edit-toggle');
      return [api.hasPendingMutationWork(), api.state.placement?.mode, !!api.state.duplicatePlacement, api.state.previewMode];
    })).toEqual([true, options.existing ? 'existing' : 'new', false, false]);
    await expect(page.locator('#placement-confirm')).toBeDisabled();
    await expect(page.locator('#placement-cancel')).toBeDisabled();
    await page.evaluate(pin => window.__gasMock.resolve('save', {
      ok:true, id:'added', updatedAt:'moved', pin:{...pin, id:'added'}
    }), pin);
    await expect(page.locator('#placement-bar')).not.toHaveClass(/open/);
    expect(await page.evaluate(() => {
      const {state, hasPendingMutationWork} = window.__productionEdit;
      return [state.pins.length, state.pins[0].updatedAt, hasPendingMutationWork()];
    })).toEqual(options.existing ? [1,'moved',false] : [2,'before',false]);
  });
}

for (const photo of [false, true]) {
  test('rejected save retains draft and retries at corrected coordinates, photo=' + photo, async ({page}) => {
    const method = photo ? 'saveImportPhotoItem' : 'saveMapData';
    await start(page, {photo});
    await page.evaluate(method => {
      window.__gasMock.enqueue(method, {response:{ok:false,error:'rejected',errorCode:'INVALID_IMPORT_PAYLOAD'}});
      clickId('placement-confirm');
    }, method);
    await expect(page.locator('#app-notification-message')).toContainText('再試行');
    await expect(page.locator('#app-notification-message')).not.toContainText('rejected');
    await page.locator('#app-notification-close').click();
    await expect(page.locator('#placement-bar')).toHaveClass(/open/);
    await expect(page.locator('#placement-cancel')).toBeEnabled();
    await page.evaluate(({method,pin}) => {
      window.__productionEdit.state.placement.marker.getLatLng = () => ({lat:37,lng:140});
      window.__gasMock.enqueue(method, {response:{ok:true,id:'added',pin:{...pin,id:'added',lat:37,lng:140}}});
      clickId('placement-confirm');
    }, {method,pin});
    await expect(page.locator('#placement-bar')).not.toHaveClass(/open/);
    expect(await page.evaluate(method => callsFor(method).map(({payload:p}) => [p.lat,p.lng,p.description]), method))
      .toEqual([[35,139,'keep draft'],[37,140,'keep draft']]);
  });
}

test('lost photo response retries the receipt and restores the saved pin once', async ({page}) => {
  await start(page, {photo:true});
  await page.evaluate(() => {
    window.__gasMock.enqueue('saveImportPhotoItem',{failure:'response lost'});
    clickId('placement-confirm');
  });
  await expect(page.locator('#app-notification-overlay')).toHaveClass(/open/);
  await page.locator('#app-notification-close').click();
  await page.evaluate(pin => {
    window.__gasMock.enqueue('saveImportPhotoItem',{response:{ok:true,deduplicated:true,pin:{...pin,id:'saved'}}});
    clickId('placement-confirm');
  }, pin);
  await expect(page.locator('#placement-bar')).not.toHaveClass(/open/);
  const requests = await page.evaluate(() => callsFor('saveImportPhotoItem').map(c => c.payload));
  expect(requests).toHaveLength(2);
  expect(requests[1]).toEqual(requests[0]);
  expect(await page.evaluate(() => window.__productionEdit.state.pins.map(pin => pin.id))).toEqual(['p','saved']);
});

for (const failed of [false,true]) {
  test('a replaced placement ignores the old response, failed=' + failed, async ({page}) => {
    await start(page);
    await page.evaluate(failed => {
      const {state} = window.__productionEdit;
      window.__gasMock.enqueue('saveMapData',{defer:'old'});
      clickId('placement-confirm');
      // Simulate a view replacement outside the blocked UI.
      state.placement = {...state.placement, draft:{title:'second'}, saving:false};
      state.upload.saveError = 'new session';
      document.getElementById('upload-event-at').value = '2026-01-02T12:00';
      if (failed) window.__gasMock.reject('old','old failure');
      else window.__gasMock.resolve('old',{ok:true,id:'old'});
    }, failed);
    expect(await page.evaluate(() => {
      const {state} = window.__productionEdit;
      return [state.placement?.draft.title, state.upload.saveError, document.getElementById('upload-event-at').value];
    })).toEqual(['second','new session','2026-01-02T12:00']);
    await expect(page.locator('#app-notification-overlay')).not.toHaveClass(/open/);
  });
}

test('dismissed confirmation cannot submit a different placement', async ({page}) => {
  await start(page, {duplicate:true});
  expect(await page.evaluate(() => {
    clickId('placement-confirm');
    const proceed = document.getElementById('dup-save-anyway').onclick;
    clickId('dup-cancel-btn');
    clickId('placement-cancel');
    clickId('pin-menu-place');
    proceed();
    return callsFor('saveMapData').length;
  })).toBe(0);
});

test('unplace failure hides internal details and the successful retry drops the hidden selection', async ({page}) => {
  await page.evaluate(() => {
    __productionEdit.state.selectedPinIds.add('p');
    __gasMock.enqueue('unplacePin',{failure:'private stack'});
    __gasMock.enqueue('unplacePin',{response:{ok:true,updatedAt:'after'}});
    clickId('pin-menu-unplace');
  });
  await expect(page.locator('#app-notification-message')).toContainText('再試行');
  await expect(page.locator('#app-notification-message')).not.toContainText('private');
  await page.keyboard.press('Escape');
  await page.evaluate(() => {
    __productionEdit.state.contextPinId = 'p';
    clickId('pin-menu-unplace');
  });
  await expect.poll(() => page.evaluate(() => __productionEdit.state.selectedPinIds.size)).toBe(0);
});

test('every move and unplace route publishes the saved version to the next operation', async ({page}) => {
  const history = await page.evaluate(async () => {
    const {state,map} = window.__productionEdit;
    const pin = state.pins[0];
    setupDndDropTargets();
    setupMapDropTarget();
    map.getContainer = () => document.getElementById('map');
    const events = {};
    bindMarkerInteractions({
      on(name, fn) { events[name] = fn; }, bindTooltip() {}, setLatLng() {},
      getLatLng: () => ({lat:38,lng:141})
    }, pin);
    const drop = id => {
      state.draggedPinId = pin.id;
      document.getElementById(id).dispatchEvent(new DragEvent('drop'));
    };
    const drag = overPanel => {
      const panel = document.getElementById('side-panel');
      panel.getBoundingClientRect = () => ({left:0,right:100,top:0,bottom:100,width:100});
      state.pointerX = state.pointerY = overPanel ? 50 : -50;
      events.dragstart();
      return events.dragend();
    };
    const history = [];
    for (const [method,action] of [
      ['movePin', () => drag(false)], ['unplacePin', () => drag(true)],
      ['movePin', () => drop('map')], ['unplacePin', () => clickId('pin-menu-unplace')],
      ['movePin', () => drop('pin-tab-placed')], ['unplacePin', () => drop('pin-tab-unplaced')],
      ['movePin', () => drop('side-placed')], ['unplacePin', () => drop('side-unplaced')],
      ['movePin', () => drop('map')], ['bulkUnplacePins', () => { state.selectedPinIds.add(pin.id); return bulkUnplaceSelectedPins(); }]
    ]) {
      const updatedAt = 'v' + history.length;
      window.__gasMock.enqueue(method, {response:method === 'bulkUnplacePins'
        ? {ok:true, updated:[{id:pin.id, updatedAt}], failedIds:[]} : {ok:true,updatedAt}});
      await action();
      await new Promise(resolve => setTimeout(resolve,0));
      const last = callsFor(method).at(-1);
      const request = method === 'bulkUnplacePins' ? last?.payload.pins[0] : last?.payload;
      history.push([request?.expectedUpdatedAt,pin.updatedAt,pin.lat === null]);
    }
    openPinPhotoSource(pin);
    return {history, photoVersion:state.pinPhotoAttach.expectedUpdatedAt};
  });
  expect(history.history).toEqual(Array.from({length:10},(_,i) => [
    i ? 'v' + (i-1) : 'before', 'v' + i, !!(i%2)
  ]));
  expect(history.photoVersion).toBe('v9');
});

test('a late move cannot replace a newer local version', async ({page}) => {
  await page.evaluate(() => {
    const {state} = window.__productionEdit;
    window.__gasMock.enqueue('unplacePin',{defer:'unplace'});
    clickId('pin-menu-unplace');
    Object.assign(state.pins[0], {updatedAt:'newer', lat:47});
    window.__gasMock.resolve('unplace',{ok:true,updatedAt:'older'});
  });
  expect(await page.evaluate(() => window.__productionEdit.state.pins[0])).toMatchObject({updatedAt:'newer',lat:47});
});

test('Escape on a failed placement dismisses the error before returning to the draft', async ({page}) => {
  await start(page);
  await page.evaluate(() => {
    window.__gasMock.enqueue('saveMapData',{failure:'lost'});
    clickId('placement-confirm');
  });
  await expect(page.locator('#app-notification-overlay')).toHaveClass(/open/);
  await page.keyboard.press('Escape');
  await expect(page.locator('#placement-bar')).toHaveClass(/open/);
  await expect(page.locator('#app-notification-overlay')).not.toHaveClass(/open/);
  await page.keyboard.press('Escape');
  await expect(page.locator('#upload-desc')).toHaveValue('keep draft');
  await expect(page.locator('#upload-overlay')).toHaveClass(/open/);
});

test('photo-less retry after a lost response reuses the creation ID and shows the saved coordinates', async ({page}) => {
  await start(page);
  await page.evaluate(() => {
    window.__gasMock.enqueue('saveMapData',{failure:'lost'});
    clickId('placement-confirm');
  });
  await page.locator('#app-notification-close').click();
  await page.evaluate(pin => {
    window.__productionEdit.state.placement.marker.getLatLng = () => ({lat:44,lng:140});
    window.__gasMock.enqueue('saveMapData',{response:{ok:true,id:'added',deduplicated:true,pin:{...pin,id:'added'}}});
    clickId('placement-confirm');
  },pin);
  await expect(page.locator('#placement-bar')).not.toHaveClass(/open/);
  const ids = await page.evaluate(() => callsFor('saveMapData').map(c => c.payload.requestId));
  expect(ids[0]).toBeTruthy();
  expect(ids).toEqual([ids[0],ids[0]]);
  expect(await page.evaluate(() => window.__productionEdit.state.pins[1].lat)).toBe(35);
});

test('after lost photo response, a changed position cannot silently replay old coordinates', async ({page}) => {
  await start(page, {photo:true});
  await page.evaluate(() => {
    window.__gasMock.enqueue('saveImportPhotoItem',{failure:'response lost'});
    clickId('placement-confirm');
  });
  await page.locator('#app-notification-close').click();
  await page.evaluate(() => {
    window.__productionEdit.state.placement.marker.getLatLng = () => ({lat:44,lng:140});
    clickId('placement-confirm');
  });
  await expect(page.locator('#app-confirmation-message')).toContainText('前回');
  await page.keyboard.press('Escape');
  await expect(page.locator('#placement-confirm')).toBeEnabled();
  expect(await page.evaluate(() => callsFor('saveImportPhotoItem').length)).toBe(1);
  await page.evaluate(pin => {
    window.__gasMock.enqueue('saveImportPhotoItem',{response:{ok:true,deduplicated:true,pin:{...pin,id:'original'}}});
    clickId('placement-confirm');
  },pin);
  await page.locator('#app-confirmation-confirm').click();
  await expect(page.locator('#placement-bar')).not.toHaveClass(/open/);
  const retries = await page.evaluate(() => callsFor('saveImportPhotoItem').map(c => c.payload));
  expect(retries).toHaveLength(2);
  expect(retries[1]).toEqual(retries[0]);
});

test('opening audio attachment after placement uses the returned pin version', async ({page}) => {
  await start(page, {existing:true});
  await page.evaluate(() => {
    window.__gasMock.enqueue('movePin',{response:{ok:true,updatedAt:'moved'}});
    clickId('placement-confirm');
  });
  await expect(page.locator('#placement-bar')).not.toHaveClass(/open/);
  expect(await page.evaluate(() => {
    const api = window.__productionEdit;
    api.openPinDetail(api.state.pins[0]);
    clickId('pin-detail-audio-add');
    return api.state.pinAudioAttach.expectedUpdatedAt;
  })).toBe('moved');
});

test('20 selected pins use one versioned call even on double submit', async ({page}) => {
  const result = await page.evaluate(async () => {
    const { state } = window.__productionEdit;
    state.pins = Array.from({length:20}, (_,i) => ({...state.pins[0], id:'pin-'+i, updatedAt:i ? 'v'+i : ''}));
    state.selectedPinIds = new Set(state.pins.map(pin => pin.id));
    const updated = state.pins.map((p,i) => ({id:p.id, updatedAt:'after'+i})).reverse();
    window.__gasMock.enqueue('bulkUnplacePins',{response:{ok:true, updated, failedIds:[]}});
    await Promise.all([bulkUnplaceSelectedPins(), bulkUnplaceSelectedPins()]);
    return {
      calls:callsFor('bulkUnplacePins'), single:callsFor('unplacePin').length,
      saved:state.pins.every((p,i) => p.lat === null && p.lng === null && p.updatedAt === 'after'+i),
      selected:Array.from(state.selectedPinIds), saving:state.bulkUnplaceSaving, tab:state.pinDockTab
    };
  });
  expect(result.single).toBe(0);
  expect(result.calls).toHaveLength(1);
  expect(result.calls[0].payload.__editToken).toBeTruthy();
  expect(result.calls[0].payload.pins).toEqual(Array.from({length:20}, (_,i) => ({id:'pin-'+i, expectedUpdatedAt:i ? 'v'+i : ''})));
  expect(result).toMatchObject({saved:true,selected:[],saving:false,tab:'unplaced'});
});

test('bulk unplace leaves failed, already unplaced and replaced pins selected', async ({page}) => {
  const result = await page.evaluate(async () => {
    const {state} = window.__productionEdit;
    const pin = state.pins[0];
    state.pins.push({...pin,id:'conflict'}, {...pin,id:'replaced'}, {...pin,id:'skip',lat:null,lng:null});
    state.selectedPinIds = new Set(state.pins.map(p => p.id));
    window.__gasMock.enqueue('bulkUnplacePins',{defer:'save'});
    const pending = bulkUnplaceSelectedPins();
    state.pins[2] = {...state.pins[2], lat:40};
    window.__gasMock.resolve('save',{ok:true, updated:[
      {id:'p',updatedAt:'saved'}, {id:'replaced',updatedAt:'stale'}
    ],failedIds:['conflict']});
    await pending;
    return {
      sent:callsFor('bulkUnplacePins')[0]?.payload.pins.map(p => p.id),
      pins:state.pins.map(p => [p.lat,p.updatedAt]), selected:Array.from(state.selectedPinIds)
    };
  });
  expect(result.sent).toEqual(['p','conflict','replaced']);
  expect(result.pins).toEqual([[null,'saved'],[35,'before'],[40,'before'],[null,'before']]);
  expect(result.selected).toEqual(['conflict','replaced','skip']);
  expect(await page.evaluate(() => __productionEdit.state.pinDockTab)).toBe('placed');
  await expect(page.locator('#app-notification-message')).toContainText('3件中2件');
});

test('a lost bulk response keeps pins and selection and releases the busy state', async ({page}) => {
  expect(await page.evaluate(async () => {
    const {state} = window.__productionEdit;
    state.selectedPinIds.add('p');
    window.__gasMock.enqueue('bulkUnplacePins',{failure:'lost'});
    await bulkUnplaceSelectedPins();
    return [callsFor('bulkUnplacePins').length,state.bulkUnplaceSaving,state.selectedPinIds.has('p'),state.pins[0].lat];
  })).toEqual([1,false,true,35]);
  await expect(page.locator('#app-notification-message')).toContainText('再読み込み');
});

test('a stale bulk response never clears the selection as a success', async ({page}) => {
  await page.evaluate(() => {
    const { state } = window.__productionEdit;
    state.selectedPinIds.add('p');
    window.__gasMock.enqueue('bulkUnplacePins',{defer:'bulk'});
    window.bulkResult = bulkUnplaceSelectedPins();
    state.pins[0].updatedAt = 'newer';
    window.__gasMock.resolve('bulk',{ok:true,updated:[{id:'p',updatedAt:'older'}],failedIds:[]});
  });
  expect(await page.evaluate(async () => {
    await window.bulkResult;
    const { state } = window.__productionEdit;
    return [state.selectedPinIds.has('p'), state.pins[0].lat, state.pins[0].updatedAt];
  })).toEqual([true,35,'newer']);
});

test('while a placement is saving an editor cannot replace the active view', async ({page}) => {
  await start(page, {existing:true});
  expect(await page.evaluate(() => {
    const api = window.__productionEdit;
    window.__gasMock.enqueue('movePin',{defer:'placement'});
    clickId('placement-confirm');
    api.openPinEditor(api.state.pins[0]);
    return api.state.editingPinId;
  })).toBeNull();
});

test('overlapping drags keep the marker at the position accepted by the server', async ({page}) => {
  const result = await page.evaluate(async () => {
    const {state} = window.__productionEdit;
    const pin = state.pins[0];
    const events = {};
    let lat = pin.lat;
    bindMarkerInteractions({
      on(name, fn) { events[name] = fn; }, bindTooltip() {},
      setLatLng(point) { lat = point[0]; },
      getLatLng: () => ({lat,lng:139})
    },pin);
    state.pointerX = state.pointerY = -50;
    window.__gasMock.enqueue('movePin',{defer:'first'});
    window.__gasMock.enqueue('movePin',{defer:'second'});
    events.dragstart();
    lat = 40;
    const first = events.dragend();
    events.dragstart();
    lat = 42;
    const second = events.dragend();
    window.__gasMock.resolve('first',{ok:true,updatedAt:'accepted'});
    await first;
    if (callsFor('movePin').length > 1) window.__gasMock.resolve('second',{ok:false,error:'conflict'});
    await second;
    return [lat,pin.lat,pin.updatedAt];
  });
  expect(result).toEqual([40,40,'accepted']);
});

test('a delayed response does not release a different upload session', async ({page}) => {
  await start(page);
  await page.evaluate(() => {
    const {state} = window.__productionEdit;
    window.__gasMock.enqueue('saveMapData',{defer:'old'});
    clickId('placement-confirm');
    state.placement = {...state.placement, draft:{title:'second'}};
    state.upload = {...state.upload, savePromise:new Promise(() => {}), saving:true};
    window.__gasMock.resolve('old',{ok:true,id:'old'});
  });
  expect(await page.evaluate(() => window.__productionEdit.state.upload.saving)).toBe(true);
  await expect(page.locator('#upload-submit')).toBeDisabled();
});

async function openBulkPlacement(page, count, includeUnplaced = false) {
  await page.evaluate(({count,includeUnplaced}) => {
    const {state} = window.__productionEdit;
    state.pins = Array.from({length:count},(_,i)=>({...state.pins[0],id:'p'+i,title:'pin '+i,updatedAt:'v'+i}));
    if (includeUnplaced) state.pins.push({...state.pins[0],id:'skip',lat:null,lng:null});
    state.selectedPinIds = new Set(state.pins.map(p=>p.id));
    updateBulkBar();
  },{count,includeUnplaced});
  await page.getByRole('button',{name:'まとめて編集'}).click({timeout:3000});
  await expect(page.locator('#bulk-unplace-btn')).toBeVisible({timeout:1500});
}

test('bulk dialog confirms only placed pins and unplaces 20 in one call',async ({page}) => {
  await openBulkPlacement(page,20,true);
  await page.locator('#bulk-unplace-btn').click();
  await expect(page.locator('#app-confirmation-message')).toContainText('20件');
  await page.locator('#app-confirmation-cancel').click();
  await expect(page.locator('#bulk-metadata-overlay')).toHaveClass(/open/);
  expect(await page.evaluate(()=>[callsFor('bulkUnplacePins').length,window.__productionEdit.state.selectedPinIds.size])).toEqual([0,21]);
  await page.evaluate(()=>window.__gasMock.enqueue('bulkUnplacePins',{defer:'unplace'}));
  await page.locator('#bulk-unplace-btn').click();
  await page.locator('#app-confirmation-confirm').click();
  await page.keyboard.press('Escape');
  expect(await page.evaluate(()=>{
    clickId('bulk-unplace-btn');
    clickId('app-confirmation-confirm');
    clickId('bulk-apply-btn');
    const updated = window.__productionEdit.state.pins.slice(0,20).map((p,i)=>({id:p.id,updatedAt:'saved'+i})).reverse();
    window.__gasMock.resolve('unplace',{ok:true,updated,failedIds:[]});
    return window.__gasMock.calls.filter(c=>/^(bulk|unplacePin)/.test(c.method)).map(c=>[c.method,c.payload.pins.length]);
  })).toEqual([['bulkUnplacePins',20]]);
  await expect(page.locator('#bulk-metadata-overlay')).not.toHaveClass(/open/);
  expect(await page.evaluate(()=>{
    const {state} = window.__productionEdit;
    return [state.pins.slice(0,20).every((p,i)=>p.lat===null && p.lng===null && p.updatedAt==='saved'+i),Array.from(state.selectedPinIds)];
  })).toEqual([true,['skip']]);
});

test('bulk dialog keeps drafts and failed selections without updating their versions',async ({page})=>{
  await openBulkPlacement(page,2);
  await page.locator('#bulk-tag-mode').selectOption('add');
  await page.locator('#bulk-tag-input').fill('#keep');
  await expect(page.locator('#bulk-unplace-btn')).toBeDisabled();
  await page.evaluate(()=>clickId('bulk-unplace-btn'));
  await expect(page.locator('#app-confirmation-overlay')).not.toHaveClass(/open/);
  await expect(page.locator('#bulk-tag-input')).toHaveValue('#keep');
  await page.locator('#bulk-tag-input').fill('');
  await page.locator('#bulk-tag-mode').selectOption('none');
  await page.locator('#bulk-status-select').selectOption('on_hold');
  await expect(page.locator('#bulk-unplace-btn')).toBeDisabled();
  await page.locator('#bulk-status-select').selectOption('');
  await page.evaluate(()=>window.__gasMock.enqueue('bulkUnplacePins',{response:{
    ok:true,updated:[{id:'p1',updatedAt:'saved'}],failedIds:['p0']
  }}));
  await page.locator('#bulk-unplace-btn').click();
  await page.locator('#app-confirmation-confirm').click();
  await expect(page.locator('#app-notification-message')).toContainText('2件中1件');
  expect(await page.evaluate(()=>{
    const {state} = window.__productionEdit;
    return [state.pins.map(p=>[p.lat,p.updatedAt]),Array.from(state.selectedPinIds)];
  })).toEqual([[[35,'v0'],[null,'saved']],['p0']]);
});

for (const mode of [{previewMode:true},{editMode:false}]) test('bulk dialog rechecks permissions at confirmation '+JSON.stringify(mode),async ({page})=>{
  await openBulkPlacement(page,2);
  await page.locator('#bulk-unplace-btn').click();
  await page.evaluate(mode=>Object.assign(window.__productionEdit.state,mode),mode);
  await page.locator('#app-confirmation-confirm').click();
  expect(await page.evaluate(()=>{
    clickId('bulk-unplace-btn');
    return [callsFor('bulkUnplacePins').length,window.__productionEdit.state.selectedPinIds.size];
  })).toEqual([0,2]);
  await expect(page.locator('#app-confirmation-overlay')).not.toHaveClass(/open/);
});

test('lost save then deletion in another session keeps the draft and cannot recreate the pin', async ({page}) => {
  const {makeHarness} = require('../audio-storage-harness');
  const {sheets,api} = makeHarness();
  const crypto = require('node:crypto');
  const save = require('node:vm').runInNewContext(
    require('node:fs').readFileSync(require.resolve('../../Code.js'),'utf8') + '\nsaveMapData',
    {
      PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
      SpreadsheetApp:{getActiveSpreadsheet:()=>({getSheetByName:name=>sheets.get(name)}),flush() {}},
      CacheService:{getScriptCache:()=>({get:key=>key==='EDIT_TOKEN_edit-token-browser-test'?'1':null})},
      LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock() {}})},
      Session:{getScriptTimeZone:()=>'Asia/Tokyo'},
      Utilities:{
        DigestAlgorithm:{SHA_256:'SHA_256'},Charset:{UTF_8:'UTF_8'},
        computeDigest:(_,value)=>Array.from(crypto.createHash('sha256').update(value).digest()),
        getUuid:()=>crypto.randomUUID(),formatDate:()=>'2026/12/28 11:20:00'
      }
    }
  );
  await start(page);
  const submit = async () => {
    await page.evaluate(() => {
      window.__gasMock.enqueue('saveMapData',{defer:'save'});
      clickId('placement-confirm');
    });
    return save(await page.evaluate(()=>callsFor('saveMapData').at(-1).payload));
  };
  const first = await submit();
  expect(first.ok).toBe(true);
  await page.evaluate(()=>window.__gasMock.reject('save','lost'));
  await page.locator('#app-notification-close').click();
  expect(api.deletePin({
    __editToken:'valid-token',id:first.id,expectedFileIds:{[first.id]:first.fileId}
  }).ok).toBe(true);
  expect(sheets.get('map_info').rows).toHaveLength(1);
  const result = await submit();
  await page.evaluate(result=>window.__gasMock.resolve('save',result),result);
  expect(sheets.get('map_info').rows).toHaveLength(1);
  await expect(page.locator('#app-notification-message')).toContainText('削除');
  await page.keyboard.press('Escape');
  await expect(page.locator('#placement-confirm')).toBeEnabled();
  await page.keyboard.press('Escape');
  await expect(page.locator('#upload-desc')).toHaveValue('keep draft');
  expect(await page.evaluate(()=>window.__productionEdit.state.pins.map(p=>p.id))).toEqual(['p']);
});
