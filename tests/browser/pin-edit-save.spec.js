const { test, expect } = require('@playwright/test');

const pin = {id:'edit-pin-a',title:'before',description:'keep input',eventAt:'2025-07-20T09:16:45',lat:null,lng:null,color:'#e53935',icon:'default',status:'pending',tags:[],links:[],fileId:'',hasAudio:false};
async function openEditor(page) {
  await page.goto('/production-edit');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await page.evaluate(pin => {
    window.__productionEdit.state.pins = [pin,{...pin,id:'edit-pin-b',title:'other'}];
    window.__productionEdit.openPinEditor(pin);
    window.__gasMock.enqueue('updatePinDetails',{defer:'edit-save'});
  },pin);
  await page.locator('#edit-title').fill('after');
}

test('pending edit blocks double submit, Escape, switching pins and preview; success releases it', async ({page}) => {
  await openEditor(page);
  await page.locator('#edit-save').click();
  await expect(page.locator('#edit-save')).toBeDisabled();
  await expect(page.locator('#edit-save')).toHaveText('保存中…');
  await page.evaluate(() => DtpI18n.setLanguage('en'));
  await expect(page.locator('#edit-save')).toHaveText('Saving…');
  await expect(page.locator('#edit-title')).toHaveValue('after');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await expect(page.locator('#edit-save')).toHaveText('保存中…');
  await expect(page.locator('#edit-cancel')).toBeDisabled();
  await expect(page.locator('#edit-title')).toBeDisabled();
  await page.keyboard.press('Escape');
  await expect(page.locator('#edit-overlay')).toHaveClass(/open/);
  expect(await page.evaluate(() => {
    const api=window.__productionEdit;
    document.getElementById('edit-save').dispatchEvent(new MouseEvent('click'));
    document.getElementById('edit-toggle').dispatchEvent(new MouseEvent('click'));
    api.openPinEditor(api.state.pins[1]);
    return {id:api.state.editingPinId,preview:api.state.previewMode,pending:api.hasPendingMutationWork(),calls:window.__gasMock.calls.filter(c=>c.method==='updatePinDetails').length};
  })).toEqual({id:pin.id,preview:false,pending:true,calls:1});
  await page.evaluate(()=>window.__gasMock.resolve('edit-save',{ok:true,updatedAt:'saved'}));
  await expect(page.locator('#edit-overlay')).not.toHaveClass(/open/);
  expect(await page.evaluate(()=>window.__productionEdit.hasPendingMutationWork())).toBe(false);
  expect(await page.evaluate(()=>window.__productionEdit.state.pins[0].title)).toBe('after');
});

for (const [language, message] of [['ja', /ピン.*保存.*写真.*ファイル名.*保存し直す必要はありません/], ['en', /pin.*saved.*photo.*name.*save the pin again/i]]) {
  test('saved pin with incomplete photo rename in ' + language, async ({page}) => {
    await openEditor(page);
    await page.evaluate(lang => DtpI18n.setLanguage(lang), language);
    await page.locator('#edit-save').click();
    await page.evaluate(() => __gasMock.resolve('edit-save', {
      ok:true, updatedAt:'saved', photoNameSyncIncomplete:true, accessExpired:true
    }));
    await expect(page.locator('#edit-overlay')).not.toHaveClass(/open/);
    await expect(page.locator('#app-notification-message')).toHaveText(message);
    expect(await page.evaluate(() => [__productionEdit.state.pins[0].updatedAt,
      __productionEdit.state.accessExpired, __gasMock.calls.filter(c => c.method === 'updatePinDetails').length]))
      .toEqual(['saved', true, 1]);
  });
}

for (const width of [641, 760, 1440]) {
  test('revoked edit keeps a selectable draft and cancel but disables save at ' + width, async ({page}) => {
    await page.setViewportSize({ width, height: 850 });
    await openEditor(page);
    const save = page.locator('#edit-save');
    const title = page.locator('#edit-title');
    await save.click();
    await page.evaluate(() => __gasMock.reject('edit-save', 'Error: EDIT_ACCESS_DENIED'));
    await expect(page.locator('#app-notification-message')).toBeVisible();
    await page.keyboard.press('Escape');
    await expect(save).toBeDisabled();
    await expect(title).toHaveValue('after');
    await title.selectText();
    expect(await title.evaluate(input => input.value.slice(input.selectionStart, input.selectionEnd))).toBe('after');
    await save.dispatchEvent('click');
    expect(await page.evaluate(() => __gasMock.calls.filter(c => c.method === 'updatePinDetails').length)).toBe(1);
    await page.locator('#edit-cancel').click();
    await expect(page.locator('#app-confirmation-confirm')).toBeVisible();
  });
}

test('failed edit keeps draft and restores controls for a single retry', async ({page}) => {
  await openEditor(page);
  await page.locator('#edit-save').click();
  await page.evaluate(()=>window.__gasMock.reject('edit-save','temporary test failure'));
  await expect(page.locator('#app-notification-message')).toContainText(/入力.*再試行/);
  await expect(page.locator('#app-notification-message')).not.toContainText('temporary');
  await expect(page.locator('#edit-save')).toBeEnabled();
  await expect(page.locator('#edit-title')).toHaveValue('after');
  await expect(page.locator('#edit-event-at')).toHaveValue('2025-07-20T09:16:45');
  expect(await page.evaluate(()=>window.__productionEdit.hasPendingMutationWork())).toBe(false);
  await page.keyboard.press('Escape');
  await page.evaluate(()=>window.__gasMock.enqueue('updatePinDetails',{defer:'retry'}));
  await page.locator('#edit-save').click();
  await page.evaluate(()=>window.__gasMock.resolve('retry',{ok:true,updatedAt:'retried'}));
  await expect(page.locator('#edit-overlay')).not.toHaveClass(/open/);
  expect(await page.evaluate(()=>window.__gasMock.calls.filter(c=>c.method==='updatePinDetails').length)).toBe(2);
});

for (const kind of ['edit', 'upload']) {
  test(kind + ' keeps changed fields on cancel and Escape until discard is confirmed', async ({page}) => {
    await page.goto('/production-edit');
    await page.evaluate(() => DtpI18n.setLanguage('ja'));
    await page.evaluate(({pin,kind}) => {
      __productionEdit.state.pins = [pin];
      if (kind === 'edit') openPinEditor(pin);
      else openUploadModal();
    }, {pin,kind});
    const field = page.locator('#' + kind + '-desc');
    await field.fill('観察メモ');
    await page.keyboard.press('Escape');
    await expect(page.locator('#app-confirmation-message')).toContainText('入力');
    await page.keyboard.press('Escape');
    await expect(field).toBeVisible();
    await expect(field).toHaveValue('観察メモ');
    await page.locator('#' + kind + '-cancel').click();
    await expect(page.locator('#app-confirmation-confirm')).toHaveText('破棄する');
    await page.locator('#app-confirmation-confirm').click();
    await expect(field).toBeHidden();
    expect(await page.evaluate(() => __productionEdit.state.pins[0].description)).toBe(pin.description);
  });
}

test('audio pin preview keeps changed input and replaces internal save failures with guidance', async ({page}) => {
  await page.goto('/production-edit');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await page.evaluate(() => {
    __productionEdit.state.audioImport.operation = {operationMode:'create-pin'};
    audioPinImportWorkflow.getDraft = () => ({title:'録音', audioImport:true});
    audioPinImportWorkflow.setLocationChoice = () => {};
    audioPinImportWorkflow.save = async () => { throw new Error('private stack'); };
    openAudioImportPreview({title:'録音'});
  });
  await page.locator('#upload-desc').fill('観察メモ');
  await page.locator('#upload-submit').click();
  await page.locator('#location-save-later').click();
  const status = page.locator('#upload-form-status');
  await expect.soft(status).toContainText(/入力.*再試行/);
  await expect.soft(status).not.toContainText('private');
  await page.keyboard.press('Escape');
  await expect(page.locator('#app-confirmation-confirm')).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(page.locator('#upload-desc')).toHaveValue('観察メモ');
});

test('an unplaced save retains input, hides internal details and handles missing history', async ({page}) => {
  await page.goto('/production-edit');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await page.evaluate(() => {
    openUploadModal();
    __gasMock.enqueue('saveMapData', {failure:'private stack'});
    __gasMock.enqueue('saveMapData', {response:{ok:false,errorCode:'IMPORT_RECEIPT_SHEET_MISSING',error:'private'}});
  });
  await page.locator('#upload-title').fill('観察メモ');
  await page.locator('#upload-save-unplaced').click();
  for (const guidance of [/入力.*再試行/, /管理者.*復元/]) {
    await page.locator('#upload-submit').click();
    for (const id of ['app-notification-message', 'upload-form-status']) {
      await expect(page.locator('#' + id)).toContainText(guidance);
      await expect(page.locator('#' + id)).not.toContainText(/private|import_receipts/);
    }
    await page.keyboard.press('Escape');
    await expect(page.locator('#upload-title')).toHaveValue('観察メモ');
  }
});

for (const samePin of [false,true]) test(`a stale response cannot close a newer session (same pin: ${samePin})`, async ({page}) => {
  await openEditor(page);
  await page.locator('#edit-save').click();
  await page.evaluate(samePin=> {
    // Simulate a replaced view/session while I/O is in flight; normal UI blocks it.
    window.__productionEdit.state.editingPinId=samePin ? 'edit-pin-a' : 'edit-pin-b';
    window.__productionEdit.state.pinEditSession += 1;
    window.__gasMock.resolve('edit-save',{ok:true,updatedAt:'old-response'});
  },samePin);
  await expect(page.locator('#edit-save')).toBeEnabled();
  expect(await page.evaluate(()=>window.__productionEdit.state.editingPinId)).toBe(samePin ? 'edit-pin-a' : 'edit-pin-b');
  await expect(page.locator('#edit-overlay')).toHaveClass(/open/);
});

for (const version of ['', 'first-version']) test('edit compares the opening version and keeps conflicting input: ' + version, async ({page}) => {
  await page.goto('/production-edit');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await page.evaluate(({pin, version}) => {
    const api = window.__productionEdit;
    api.state.pins = [{...pin, updatedAt:version}];
    api.openPinEditor(api.state.pins[0]);
    api.state.pins[0].updatedAt = 'later';
    window.__gasMock.enqueue('updatePinDetails',{response:{ok:false,errorCode:'PIN_UPDATE_CONFLICT',error:'private'}});
  }, {pin,version});
  await page.locator('#edit-details summary').click();
  await page.locator('#edit-tags').fill('#draft');
  await page.locator('#edit-save').click();
  await expect(page.locator('#app-notification-message')).toContainText('別の操作');
  await page.keyboard.press('Escape');
  await expect(page.locator('#edit-overlay')).toHaveClass(/open/);
  await expect(page.locator('#edit-tags')).toHaveValue('#draft');
  await expect(page.locator('#edit-save')).toBeEnabled();
  expect(await page.evaluate(() => window.__gasMock.calls.find(c => c.method === 'updatePinDetails').payload.expectedUpdatedAt)).toBe(version);
});

test('two tabs sharing one sheet keep the first description and the second unsaved tags', async ({page, context}) => {
  const { makeHarness, pinRow } = require('../audio-storage-harness');
  const { sheets } = makeHarness();
  const row = pinRow({id:pin.id,title:pin.title,description:pin.description,updatedAt:''});
  sheets.get('map_info').appendRow(row);
  const server = require('node:vm').runInNewContext(
    require('node:fs').readFileSync(require.resolve('../../Code.js'), 'utf8') + '\nupdatePinDetails',
    {
      PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
      SpreadsheetApp:{getActiveSpreadsheet:() => ({getSheetByName:name => sheets.get(name)}), flush() {}},
      CacheService:{getScriptCache:() => ({get:key => key === 'EDIT_TOKEN_edit-token-browser-test' ? '1' : null})},
      LockService:{getScriptLock:() => ({tryLock:()=>true, releaseLock() {}})}
    }
  );
  const other = await context.newPage();
  await Promise.all([openEditor(page), openEditor(other)]);
  await page.locator('#edit-desc').fill('first description');
  await other.locator('#edit-details summary').click();
  await other.locator('#edit-tags').fill('#second');
  for (const tab of [page,other]) {
    await tab.locator('#edit-save').click();
    const payload = await tab.evaluate(() => window.__gasMock.calls.find(c => c.method === 'updatePinDetails').payload);
    await tab.evaluate(result => window.__gasMock.resolve('edit-save',result),server(payload));
  }
  await expect(page.locator('#edit-overlay')).not.toHaveClass(/open/);
  await expect(other.locator('#edit-overlay')).toHaveClass(/open/);
  await expect(other.locator('#edit-tags')).toHaveValue('#second');
  await expect(other.locator('#app-notification-message')).toContainText('再読み込み');
  expect(sheets.get('map_info').rows[1][2]).toBe('first description');
  expect(sheets.get('map_info').rows[1][11]).toBe('');
});

async function openBulk(page) {
  await page.goto('/production-edit');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await page.evaluate(pin => {
    const {state} = window.__productionEdit;
    state.pins = [{...pin,updatedAt:''},{...pin,id:'edit-pin-b',title:'other',updatedAt:'second'}];
    state.selectedPinIds = new Set(state.pins.map(p => p.id));
    updateBulkBar();
  },pin);
  await page.locator('#bulk-metadata-btn').click({timeout:3000});
}

test('failed bulk save hides internal errors and keeps the chosen status', async ({page}) => {
  await openBulk(page);
  await page.locator('#bulk-status-select').selectOption('done');
  await page.evaluate(()=>__gasMock.enqueue('bulkUpdatePinStatus',{failure:'private failure'}));
  await page.locator('#bulk-apply-btn').click();
  await expect(page.locator('#bulk-metadata-error')).toContainText('再試行');
  await expect(page.locator('#bulk-metadata-error')).not.toContainText('private');
  await expect(page.locator('#bulk-status-select')).toHaveValue('done');
});

function bulkServer() {
  const {makeHarness,pinRow} = require('../audio-storage-harness');
  const {sheets} = makeHarness();
  const map = sheets.get('map_info');
  for (const [id,updatedAt] of [[pin.id,''],['edit-pin-b','second']]) {
    map.appendRow(pinRow({id,updatedAt,title:pin.title,description:pin.description,status:pin.status,tags:'',icon:'default'}));
  }
  const server = require('node:vm').runInNewContext(
    require('node:fs').readFileSync(require.resolve('../../Code.js'),'utf8') +
      '\n({updatePinDetails,bulkUpdatePinMetadata,bulkUpdatePinStatus,movePin,getMapData})',
    {
      PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
      SpreadsheetApp:{getActiveSpreadsheet:() => ({getSheetByName:name => sheets.get(name)}), flush() {}},
      CacheService:{getScriptCache:() => ({get:key => key === 'EDIT_TOKEN_edit-token-browser-test' ? '1' : null})},
      LockService:{getScriptLock:() => ({tryLock:()=>true,releaseLock() {}})}
    }
  );
  return {server,map};
}

async function resolveOnSheet(page,server,method,key) {
  const payload = await page.evaluate(method => window.__gasMock.calls.find(c => c.method === method).payload,method);
  const result = server[method](payload);
  await page.evaluate(({key,result}) => window.__gasMock.resolve(key,result),{key,result});
  return result;
}

for (const [stored, initial, changed, label] of [
  ['対応中', 'in_progress', 'done', '完了'],
  ['', '', '', '未設定'],
  ['legacy <b>value</b>', 'legacy <b>value</b>', undefined, 'legacy <b>value</b>'],
  ['legacy', 'legacy', 'on_hold', '保留']
]) {
  test('editing keeps status IDs separate from labels across reload: ' + ((changed ?? 'preserved') || 'blank'), async ({ page }) => {
    const { server, map } = bulkServer();
    map.rows[1][10] = stored;
    async function openFromSheet() {
      await page.evaluate(pins => {
        __productionEdit.state.pins = pins;
        __productionEdit.openPinEditor(pins[0]);
      }, server.getMapData());
    }
    await page.goto('/production-edit');
    await openFromSheet();
    await page.locator('#edit-details summary').click();
    const select = page.locator('#edit-status');
    await expect(select).toHaveValue(initial);
    if (initial.startsWith('legacy')) await expect(select.locator('option:checked')).toBeDisabled();
    if (changed) await select.selectOption(changed);
    await page.locator('#edit-title').fill('完了');
    await page.evaluate(() => {
      DtpI18n.setLanguage('ja');
      __gasMock.enqueue('updatePinDetails', { defer: 'edit' });
    });
    await expect(select.locator('option:checked')).toHaveText(label);
    await page.locator('#edit-save').click();
    const payload = await page.evaluate(() => __gasMock.calls.find(c => c.method === 'updatePinDetails').payload);
    if (changed === undefined) expect(payload).not.toHaveProperty('status');
    else expect(payload.status).toBe(changed);
    expect((await resolveOnSheet(page, server, 'updatePinDetails', 'edit')).ok).toBe(true);
    await expect(page.locator('#edit-overlay')).not.toHaveClass(/open/);
    expect(map.rows[1][10]).toBe(changed ?? stored);
    expect(await page.evaluate(() => __productionEdit.state.pins[0].status)).toBe(changed ?? initial);
    await page.reload();
    await openFromSheet();
    await expect(select).toHaveValue(changed ?? initial);
    await expect(select.locator('option:checked')).toHaveText(label);
    await expect(page.locator('#edit-title')).toHaveValue('完了');
  });
}

for (const [method,button,field,value] of [
  ['bulkUpdatePinMetadata','#bulk-metadata-apply','#bulk-tag-input','#draft'],
  ['bulkUpdatePinStatus','#bulk-apply-btn','#bulk-status-select','done']
]) {
  test(method + ' in stale tab preserves both the other description and the bulk draft',async ({page,context}) => {
    const {server,map} = bulkServer();
    const other = await context.newPage();
    await Promise.all([openEditor(page),openBulk(other)]);
    await page.locator('#edit-desc').fill('changed by A');
    await page.locator('#edit-save').click();
    await resolveOnSheet(page,server,'updatePinDetails','edit-save');
    const before = JSON.stringify(map.rows);
    if (field === '#bulk-tag-input') {
      await other.locator('#bulk-tag-mode').selectOption('add');
      await other.locator(field).fill(value);
    } else await other.locator(field).selectOption(value);
    await other.evaluate(method => window.__gasMock.enqueue(method,{defer:'bulk'}),method);
    await other.locator(button).click();
    const result = await resolveOnSheet(other,server,method,'bulk');
    if (!result.ok) {
      await expect(other.locator('#bulk-metadata-error')).toContainText('再読み込み');
      await expect(other.locator(field)).toHaveValue(value);
      await expect(other.locator(button)).toBeEnabled();
      expect(await other.evaluate(() => Array.from(window.__productionEdit.state.selectedPinIds))).toEqual([pin.id,'edit-pin-b']);
      await other.locator('#bulk-metadata-cancel').click();
    }
    await other.evaluate(() => {
      const api = window.__productionEdit;
      api.openPinEditor(api.state.pins[0]);
      window.__gasMock.enqueue('updatePinDetails',{defer:'edit-b'});
    });
    await other.locator('#edit-save').click();
    const edit = await resolveOnSheet(other,server,'updatePinDetails','edit-b');
    expect(map.rows[1][2]).toBe('changed by A');
    expect(edit.ok).toBe(false);
    expect(result.ok).toBe(false);
    expect(JSON.stringify(map.rows)).toBe(before);
  });

  test(method + ' ignores a late result and blocks duplicate actions while saving',async ({page}) => {
    await openBulk(page);
    if (field === '#bulk-tag-input') {
      await page.locator('#bulk-tag-mode').selectOption('add');
      await page.locator(field).fill(value);
    } else await page.locator(field).selectOption(value);
    await page.evaluate(method => window.__gasMock.enqueue(method,{defer:'bulk'}),method);
    await page.locator(button).click();
    await page.keyboard.press('Escape');
    await expect(page.locator('#bulk-metadata-overlay')).toHaveClass(/open/);
    await expect(page.locator('#bulk-apply-btn')).toBeDisabled();
    await expect(page.locator('#bulk-metadata-apply')).toBeDisabled();
    expect(await page.evaluate(() => {
      const {state} = window.__productionEdit;
      for (const id of ['bulk-apply-btn','bulk-metadata-apply','bulk-unplace-btn']) {
        document.getElementById(id).dispatchEvent(new MouseEvent('click'));
      }
      state.pins[0].updatedAt = 'newer';
      window.__gasMock.resolve('bulk',{ok:true,updates:state.pins.map(p => ({...p,updatedAt:'old'}))});
      return window.__gasMock.calls.filter(c=>c.method.startsWith('bulk')).length;
    })).toBe(1);
    await expect(page.locator('#bulk-metadata-error')).toContainText('再読み込み');
    await expect(page.locator(field)).toHaveValue(value);
    expect(await page.evaluate(()=>window.__productionEdit.state.pins.map(p=>p.updatedAt))).toEqual(['newer','second']);
  });
}

test('bulk status versions match the sheet for immediate edit and move even on unchanged rows',async ({page}) => {
  const {server,map} = bulkServer();
  map.rows[2][10] = '完了';
  await openBulk(page);
  await page.evaluate(() => {
    window.__productionEdit.state.pins[1].status = 'done';
    window.__gasMock.enqueue('bulkUpdatePinStatus',{defer:'bulk'});
  });
  await page.locator('#bulk-status-select').selectOption('done');
  await page.locator('#bulk-apply-btn').click();
  await resolveOnSheet(page,server,'bulkUpdatePinStatus','bulk');
  await expect(page.locator('#bulk-metadata-overlay')).not.toHaveClass(/open/);
  expect(await page.evaluate(()=>window.__productionEdit.state.pins.map(p=>[p.status,p.updatedAt]))).toEqual([['done',map.rows[1][13]],['done','second']]);
  await page.evaluate(() => {
    const api = window.__productionEdit;
    api.openPinEditor(api.state.pins[0]);
    window.__gasMock.enqueue('updatePinDetails',{defer:'edit'});
  });
  await page.locator('#edit-save').click();
  expect((await resolveOnSheet(page,server,'updatePinDetails','edit')).ok).toBe(true);
  await page.evaluate(() => {
    window.__gasMock.enqueue('movePin',{defer:'move'});
    window.moving = savePinPosition(window.__productionEdit.state.pins[1],{lat:36,lng:141});
  });
  expect((await resolveOnSheet(page,server,'movePin','move')).ok).toBe(true);
  expect(await page.evaluate(() => window.moving)).toBe(true);
});

test('combined bulk apply maps reversed IDs to the right rows and refuses incomplete replies', async ({page}) => {
  await openBulk(page);
  await page.locator('#bulk-status-select').selectOption('on_hold');
  await page.locator('#bulk-tag-mode').selectOption('add');
  await page.locator('#bulk-tag-input').fill('#new');
  await expect(page.locator('#bulk-apply-btn')).toBeDisabled();
  await page.evaluate(() => {
    const {state} = window.__productionEdit;
    const updates = state.pins.map((p,i)=>({...p,status:'on_hold',tags:['new'],updatedAt:'after'+i})).reverse();
    window.__gasMock.enqueue('bulkUpdatePinMetadata',{response:{ok:true,updates:updates.slice(0,1)}});
    window.__gasMock.enqueue('bulkUpdatePinMetadata',{response:{ok:true,updates,updatedCount:2}});
  });
  await page.locator('#bulk-metadata-apply').click();
  await expect(page.locator('#bulk-metadata-error')).toContainText('再読み込み');
  expect(await page.evaluate(()=>window.__productionEdit.state.pins.map(p=>p.updatedAt))).toEqual(['','second']);
  await page.locator('#bulk-metadata-apply').click();
  await expect(page.locator('#bulk-metadata-overlay')).not.toHaveClass(/open/);
  expect(await page.evaluate(()=>window.__productionEdit.state.pins.map(p=>[p.updatedAt,p.tags,p.status]))).toEqual([
    ['after0',['new'],'on_hold'],['after1',['new'],'on_hold']
  ]);
  expect(await page.evaluate(()=>window.__gasMock.calls.find(c=>c.method==='bulkUpdatePinMetadata').payload)).toMatchObject({
    tags:['new'],status:'on_hold',versions:[{id:pin.id,expectedUpdatedAt:''},{id:'edit-pin-b',expectedUpdatedAt:'second'}]
  });
});
