const { test, expect } = require('@playwright/test');
const { makeHarness, pinRow } = require('../audio-storage-harness');

const pins = ['first', 'second'].map((id, i) => ({
  id, title: id, lat: 35, lng: 139 + i, color: '#22643d', icon: 'default',
  status: 'in_progress', tags: [], links: [], updatedAt: 'before', hasAudio: true
}));

test.beforeEach(async ({ page, baseURL }) => {
  await page.route('**/*', route => new URL(route.request().url()).origin === baseURL
    ? route.continue() : route.abort());
});

test.afterEach(async ({ page }) => {
  expect(await page.evaluate(() => [__runtime.pageErrors, __runtime.unhandledRejections])).toEqual([[], []]);
});

async function startEditor(page) {
  await page.goto('/map-edit');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await page.evaluate(async pins => {
    __gasMock.enqueue('getMapData', { response: pins });
    __gasMock.enqueue('getRouteGroups', { response: [] });
    __gasMock.enqueue('getTracks', { response: { ok: true, tracks: [] } });
    __gasMock.enqueue('getAppSettings', { response: { ok: true } });
    __gasMock.enqueue('ensureMediaDriveStructure', { response: { ok: true } });
    __productionEdit.map.setView([35,139], 15);
    await __productionEdit.initializeApp();
    window.checkPending = () => {
      const event = new Event('beforeunload', { cancelable: true });
      window.dispatchEvent(event);
      return [__productionEdit.hasPendingMutationWork(), event.defaultPrevented];
    };
  }, pins);
}

async function expectBlocked(page) {
  expect(await page.evaluate(() => {
    setPreviewMode(true);
    return [...checkPending(), __productionEdit.state.previewMode];
  })).toEqual([true, true, false]);
}

async function expectReleased(page) {
  expect(await page.evaluate(() => {
    setPreviewMode(true);
    return [...checkPending(), __productionEdit.state.previewMode];
  })).toEqual([false, false, true]);
}

async function beginDelete(page, bulk) {
  await page.evaluate(bulk => {
    const { state } = __productionEdit;
    state.contextPinId = 'first';
    state.selectedPinIds = new Set(bulk ? ['first', 'second'] : []);
    __gasMock.enqueue(bulk ? 'bulkDeletePins' : 'deletePin', { defer: 'delete' });
    document.getElementById(bulk ? 'bulk-delete-btn' : 'pin-menu-delete').click();
  }, bulk);
  await page.locator('#delete-confirm').click();
}

for (const bulk of [false, true]) {
  const kind = bulk ? 'bulk' : 'single';
  test(kind + ' deletion protects the dialog, unload and preview through cleanup retry', async ({ page }) => {
    await startEditor(page);
    await page.evaluate(() => { __productionEdit.state.pins.find(pin => pin.id === 'first').fileId = 'managed-photo'; });
    await beginDelete(page, bulk);
    const expectedFiles = await page.evaluate(() => __gasMock.calls.find(call =>
      ['deletePin', 'bulkDeletePins'].includes(call.method)).payload.expectedFileIds);
    expect(expectedFiles).toEqual(bulk ? { first: 'managed-photo', second: '' } : { first: 'managed-photo' });
    await expectBlocked(page);
    await expect(page.locator('#delete-confirm')).toBeDisabled();
    await expect(page.locator('#delete-confirm')).toContainText('削除中');
    await expect(page.locator('#delete-cancel')).toBeDisabled();
    await page.locator('#delete-confirm').dispatchEvent('click');
    await page.locator('#delete-cancel').dispatchEvent('click');
    await page.keyboard.press('Escape');
    await page.setViewportSize({ width: 375, height: 812 });
    await page.waitForFunction(() => __productionEdit.state.narrowView);
    await expect(page.locator('#delete-overlay')).toHaveClass(/open/);
    await page.setViewportSize({ width: 1280, height: 800 });
    await page.waitForFunction(() => !__productionEdit.state.narrowView);
    await page.evaluate(bulk => {
      __gasMock.enqueue('resumePinCleanup', { defer: 'retry' });
      __gasMock.resolve('delete', {
        ok: true, failedIds: bulk ? ['second'] : [], cleanupRequired: true, cleanupPendingIds: ['first']
      });
    }, bulk);
    if (bulk) {
      await expect(page.locator('#app-notification-title')).toContainText('一部');
      await page.locator('#app-notification-close').click();
    }
    await expect(page.locator('#app-confirmation-confirm')).toHaveText('再試行');
    await page.locator('#app-confirmation-confirm').click();
    await expect(page.locator('#hint-bar')).toContainText('後処理中');
    expect(await page.locator('#pin-menu-delete').isDisabled()).toBe(true);
    expect(await page.locator('#bulk-delete-btn').isDisabled()).toBe(true);
    await expectBlocked(page);
    expect(await page.evaluate(() => __gasMock.calls.filter(c =>
      ['deletePin','bulkDeletePins','resumePinCleanup'].includes(c.method)).map(c => [c.method, c.payload.ids])))
      .toEqual([[bulk ? 'bulkDeletePins' : 'deletePin', bulk ? ['first','second'] : undefined],
        ['resumePinCleanup', ['first']]]);
    await page.evaluate(bulk => bulk ? __gasMock.reject('retry', 'lost')
      : __gasMock.resolve('retry', {ok:true, completedCount:1, pendingCount:0, skippedCount:0}), bulk);
    await expect(page.locator('#app-notification-message')).toContainText(bulk ? '設定' : '完了');
    await page.locator('#app-notification-close').click();
    await expect(page.locator('#delete-confirm')).toBeEnabled();
    await expect(page.locator('#delete-cancel')).toBeEnabled();
    await expectReleased(page);
  });

  test(kind + ' failed deletion retains audio and releases guards', async ({ page }) => {
    await startEditor(page);
    await page.evaluate(async () => {
      __gasMock.enqueue('getPinAudioData', {audioSeed:1});
      await __productionEdit.pinAudioPlayer.open('first');
    });
    const audio = page.locator('#pin-audio-runtime');
    const url = await audio.getAttribute('src');
    expect(url).toMatch(/^blob:/);
    await beginDelete(page, bulk);
    await expectBlocked(page);
    await page.evaluate(() => __gasMock.reject('delete', 'lost'));
    await expect(page.locator('#app-notification-message')).toContainText('再読み込み');
    await expect(page.locator('#app-notification-message')).not.toContainText('lost');
    await page.locator('#app-notification-close').click();
    await expect(page.locator('#delete-confirm')).toBeEnabled();
    await expect(page.locator('#delete-cancel')).toBeEnabled();
    await expect(audio).toHaveAttribute('src', url);
    await expectReleased(page);
  });

  test(kind + ' deletion evicts only successful audio and preserves current playback', async ({ page }) => {
    await startEditor(page);
    await page.evaluate(async () => {
      const api = __productionEdit;
      __gasMock.enqueue('getPinAudioData', {audioSeed:1});
      await api.pinAudioPlayer.open('first');
      __gasMock.enqueue('getPinAudioData', {audioSeed:2});
      api.openPinDetail(api.state.pins[1]);
    });
    const audio = page.locator('#pin-audio-runtime');
    await expect(audio).toHaveAttribute('src', /^blob:/);
    const url = await audio.getAttribute('src');
    await beginDelete(page, bulk);
    await page.evaluate(bulk => __gasMock.resolve('delete', {ok:true, failedIds:bulk ? ['second'] : []}), bulk);
    await page.waitForFunction(() => __productionEdit.state.pins.length === 1);
    expect(await audio.getAttribute('src')).toBe(url);
    expect(await page.evaluate(async () => {
      const player = __productionEdit.pinAudioPlayer;
      player.close();
      await player.open('second');
      __gasMock.enqueue('getPinAudioData', {audioSeed:3});
      await player.open('first');
      return __gasMock.calls.filter(c => c.method === 'getPinAudioData').map(c => c.payload.pinId);
    })).toEqual(['first','second','first']);
  });

  test(kind + ' deleted audio cannot return from an outstanding fetch', async ({ page }) => {
    await startEditor(page);
    await page.evaluate(() => {
      __gasMock.enqueue('getPinAudioData', {defer:'audio', audioSeed:1});
      window.audioResult = __productionEdit.pinAudioPlayer.open('first');
    });
    await beginDelete(page, bulk);
    await page.evaluate(() => __gasMock.resolve('delete', {ok:true, failedIds:[]}));
    await page.waitForFunction(() => !__productionEdit.state.pins.some(p => p.id === 'first'));
    expect(await page.evaluate(() => {
      __gasMock.resolve('audio');
      return window.audioResult;
    })).toBe(false);
    expect(await page.locator('#pin-audio-runtime').getAttribute('src')).toBeNull();
  });
}

async function openAudioDetail(page) {
  await startEditor(page);
  await page.evaluate(() => {
    __gasMock.enqueue('getPinAudioData', {audioSeed:1});
    __gasMock.enqueue('removePinAudio', {defer:'remove'});
    openPinDetail(__productionEdit.state.pins[0]);
    window.oldRemove = document.getElementById('pin-detail-audio-delete').onclick;
    window.removals = () => __gasMock.calls.filter(c => c.method === 'removePinAudio');
  });
  await expect(page.locator('#pin-audio-runtime')).toHaveAttribute('src', /^blob:/);
}

async function narrow(page) {
  await page.setViewportSize({width:375, height:812});
  await page.waitForFunction(() => __productionEdit.state.narrowView);
}

async function startAudioRemoval(page) {
  await openAudioDetail(page);
  await page.locator('#pin-detail-audio-delete').click();
  await page.locator('#app-confirmation-confirm').click();
  expect(await page.evaluate(() => removals().map(c => [c.payload.pinId,c.payload.expectedUpdatedAt])))
    .toEqual([['first','before']]);
}

const removed = {...pins[0], hasAudio:false, updatedAt:'after'};

async function resolveLegacyRemoval(page) {
  const h = makeHarness();
  const audioId = 'managed_remove_audio_123';
  h.sheets.get('map_info').rows.push(pinRow({ id: 'first', updatedAt: 'before', audioId }));
  h.addFile(audioId, 'remove.mp3', 'audio/mpeg', [73,68,51], [h.audioFolder.id]);
  const result = h.api.removePinAudio({ __editToken: 'valid-token', pinId: 'first', expectedUpdatedAt: 'before' });
  expect(result.ok).toBe(true);
  const version = result.pin.updatedAt;
  expect(version).not.toBe('before');
  const displayed = await page.evaluate(result => {
    __gasMock.resolve('remove', result);
    return new Date(result.pin.updatedAt).toLocaleString(DtpI18n.language);
  }, result);
  await expect(page.locator('#pin-detail-time')).toContainText(displayed);
  return version;
}

for (const mode of ['narrow','preview']) {
  test('audio removal rejects the old detail handler in ' + mode, async ({page}) => {
    await openAudioDetail(page);
    if (mode === 'narrow') await narrow(page);
    else await page.evaluate(() => setPreviewMode(true));
    expect(await page.evaluate(() => {
      oldRemove();
      return [__productionEdit.state.shownPinId, hasPendingAppConfirmation(),
        document.getElementById('pin-detail-audio-delete').onclick === null, removals().length];
    })).toEqual([null,false,true,0]);
    await expect(page.locator('#pin-detail-overlay')).not.toHaveClass(/open/);
  });
}

for (const change of ['resize','same ID reopened','version','replacement']) {
  test('audio removal checks the detail again after confirmation: ' + change, async ({page}) => {
    await openAudioDetail(page);
    await page.locator('#pin-detail-audio-delete').click();
    if (change === 'resize') await narrow(page);
    // Same-ID re-entry and concurrent edits are injected behind the modal.
    await page.evaluate(change => {
      const pins = __productionEdit.state.pins;
      if (change === 'same ID reopened') { closePinDetail(); openPinDetail(pins[0]); }
      if (change === 'version') pins[0].updatedAt = 'changed';
      if (change === 'replacement') pins[0] = {...pins[0]};
      document.getElementById('app-confirmation-confirm').click();
    }, change);
    expect(await page.evaluate(() => [removals().length,...checkPending()])).toEqual([0,false,false]);
  });
}

test('audio removal guards confirmation, cancellation and in-flight repeats, then advances the detail version', async ({page}) => {
  await openAudioDetail(page);
  const button = page.locator('#pin-detail-audio-delete');
  await button.click();
  await expectBlocked(page);
  await page.evaluate(() => { oldRemove(); });
  await page.locator('#app-confirmation-cancel').click();
  expect(await page.evaluate(() => [removals().length,...checkPending()])).toEqual([0,false,false]);
  await button.click();
  await page.locator('#app-confirmation-confirm').click();
  await expectBlocked(page);
  await expect(button).toBeDisabled();
  expect(await page.evaluate(() => {
    oldRemove();
    return [hasPendingAppConfirmation(), removals().length];
  })).toEqual([false,1]);
  const version = await resolveLegacyRemoval(page);
  await expect(page.locator('#pin-detail-audio-add')).toBeVisible();
  expect(await page.locator('#pin-audio-runtime').getAttribute('src')).toBeNull();
  await page.locator('#pin-detail-audio-add').click();
  expect(await page.evaluate(() => [__productionEdit.state.pinAudioAttach.expectedUpdatedAt,...checkPending()]))
    .toEqual([version,false,false]);
});

for (const change of ['close','other pin','resize','preview']) {
  test('late audio removal respects the current view after ' + change, async ({page}) => {
    await startAudioRemoval(page);
    if (change === 'resize') await narrow(page);
    else await page.locator('#pin-detail-close').click();
    if (change === 'other pin') await page.evaluate(() => {
      __gasMock.enqueue('getPinAudioData', {audioSeed:2});
      openPinDetail(__productionEdit.state.pins[1]);
    });
    // Force the mode transition that setPreviewMode normally blocks while sending.
    if (change === 'preview') await page.evaluate(() => { __productionEdit.state.previewMode = true; renderAccessMode(); });
    const audio = page.locator('#pin-audio-runtime');
    const src = await audio.getAttribute('src');
    if (change === 'other pin') expect(src).toMatch(/^blob:/);
    await page.evaluate(pin => __gasMock.resolve('remove', {ok:true,pin}), removed);
    expect(await page.evaluate(() => {
      const {shownPinId,pins} = __productionEdit.state;
      return [shownPinId,pins[0].hasAudio,pins[0].updatedAt,...checkPending()];
    })).toEqual([change === 'other pin' ? 'second' : null,false,'after',false,false]);
    expect(await audio.getAttribute('src')).toBe(change === 'other pin' ? src : null);
  });
}

test('audio removal refreshes a reopened detail without taking focus back', async ({page}) => {
  await startAudioRemoval(page);
  await page.locator('#pin-detail-close').click();
  await page.evaluate(() => { openPinDetail(__productionEdit.state.pins[0]); });
  await page.locator('#pin-detail-close').focus();
  await resolveLegacyRemoval(page);
  await expect(page.locator('#pin-detail-close')).toBeFocused();
  await expect(page.locator('#pin-detail-audio-add')).toBeVisible();
});

for (const mode of ['missing','denied','member','expired']) {
  test('audio removal uses only the current editing projection: ' + mode, async ({page}) => {
    await startAudioRemoval(page);
    expect(await page.evaluate(({mode,pin}) => {
      const {state} = __productionEdit;
      if (mode !== 'missing') pin.permissions = { canEdit: mode !== 'denied', canDelete: false };
      if (mode === 'expired') expireEditAccess();
      __gasMock.resolve('remove', {ok:true,pin});
      return Promise.resolve().then(() => {
        const current = state.pins[0];
        return [current.updatedAt, canEdit(current), canEdit(current,'canDelete'), removals().length];
      });
    }, {mode,pin:removed})).toEqual(['after',mode === 'member',false,1]);
    await expect(page.locator('#pin-detail-audio-add')).toBeVisible({ visible: mode === 'member' });
  });
}

for (const change of ['version','replacement','wrong ID','expired']) {
  test('late audio replacement never overwrites a changed pin: ' + change, async ({ page }) => {
    await startEditor(page);
    await page.evaluate(() => {
      const targetPin = __productionEdit.state.pins[0];
      const draft = audioPinImportWorkflow.start({
        targetPin, sourceFileName: 'replacement.mp3',
        operation: {
          mediaKind: 'audio', operationMode: 'replace-existing-audio', sourceKind: 'local',
          selectionLimit: 1, jobId: 'job', itemId: 'item', idempotencyKey: 'job:item',
          targetPinId: targetPin.id, expectedUpdatedAt: targetPin.updatedAt
        },
        editorResult: { blob: new Blob(['sample'], { type: 'audio/mpeg' }) }
      });
      __gasMock.enqueue('saveImportAudioItem', {defer:'replace'});
      window.replacing = audioPinImportWorkflow.save(draft).catch(error => error.code);
    });
    await page.waitForFunction(() => __gasMock.calls.some(c => c.method === 'saveImportAudioItem'));
    expect(await page.evaluate(async change => {
      const {pins} = __productionEdit.state;
      const saved = {...pins[0],updatedAt:'after'};
      if (change === 'version') pins[0].updatedAt = 'newer';
      if (change === 'replacement') pins[0] = {...pins[0],title:'new'};
      if (change === 'wrong ID') saved.id = 'second';
      if (change === 'expired') expireEditAccess();
      const before = JSON.stringify(pins);
      __gasMock.resolve('replace', {ok:true,pin:saved});
      await window.replacing;
      return JSON.stringify(pins) === before;
    }, change)).toBe(true);
  });
}

for (const change of ['deleted','replacement','version','wrong ID','reattached','missing version','unchanged version']) {
  test('audio removal never overwrites a conflicting pin: ' + change, async ({page}) => {
    await startAudioRemoval(page);
    // Simulate local state races or a contradictory GAS response.
    await page.evaluate(({change,pin}) => {
      const pins = __productionEdit.state.pins;
      if (change === 'deleted') pins.shift();
      if (change === 'replacement') pins[0] = {...pins[0],title:'new'};
      if (change === 'version') pins[0].updatedAt = 'newer';
      if (change === 'wrong ID') pin.id = 'second';
      if (change === 'reattached') pin.hasAudio = true;
      if (change === 'missing version') delete pin.updatedAt;
      if (change === 'unchanged version') pin.updatedAt = 'before';
      window.beforeReply = JSON.stringify(pins);
      __gasMock.resolve('remove', {ok:true,pin});
    }, {change,pin:removed});
    expect(await page.evaluate(() => [JSON.stringify(__productionEdit.state.pins) === beforeReply,...checkPending()]))
      .toEqual([true,false,false]);
    await expect(page.locator('#app-notification-message')).toContainText('再読み込み');
  });
}

for (const failure of ['transport','PIN_AUDIO_CONFLICT','PIN_AUDIO_MISSING','IMPORT_RECEIPT_CORRUPTED']) {
  test('audio removal hides private errors and releases guards: ' + failure, async ({page}) => {
    await startAudioRemoval(page);
    const audio = page.locator('#pin-audio-runtime');
    const src = await audio.getAttribute('src');
    await page.evaluate(failure => {
      const error = 'private stack https://invalid.example/?key=private';
      if (failure === 'transport') __gasMock.reject('remove',error);
      else __gasMock.resolve('remove',{ok:false,errorCode:failure,error});
    }, failure);
    await expect(page.locator('#app-notification-message')).toContainText(
      failure === 'IMPORT_RECEIPT_CORRUPTED' ? '復元' : '再読み込み');
    await expect(page.locator('#app-notification-message')).not.toContainText(/private|https:|key=/);
    await page.locator('#app-notification-close').click();
    await expect(page.locator('#pin-detail-audio-delete')).toBeEnabled();
    expect(await audio.getAttribute('src')).toBe(src);
    await expectReleased(page);
  });
}

for (const result of ['removed','failed','not selected']) {
  test('bulk deletion releases the visible photo and audio only on success: ' + result, async ({page}) => {
    await startEditor(page);
    // Inject the shown pin and selection, then use the real delete handlers.
    await page.evaluate(result => {
      const {pins} = __productionEdit.state;
      if (result === 'not selected') pins.push({...pins[0],id:'third'});
      const pin = pins.at(-1);
      pin.fileId = 'photo';
      const base64 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=';
      __gasMock.enqueue('getPinPhotoData',{response:{ok:true,mimeType:'image/png',base64,byteLength:atob(base64).length}});
      __gasMock.enqueue('getPinAudioData',{audioSeed:1});
      const revoke = URL.revokeObjectURL;
      window.revoked = [];
      URL.revokeObjectURL = url => { revoked.push(url); revoke.call(URL,url); };
      openPinDetail(pin);
    }, result);
    const photo = page.locator('#pin-detail-image');
    const audio = page.locator('#pin-audio-runtime');
    await expect(photo).toHaveAttribute('src', /^blob:/);
    await expect(audio).toHaveAttribute('src', /^blob:/);
    const urls = [await photo.getAttribute('src'), await audio.getAttribute('src')];
    await beginDelete(page,true);
    await page.evaluate(result => __gasMock.resolve('delete',{ok:true,failedIds:result === 'failed' ? ['second'] : []}), result);
    await page.waitForFunction(() => !__productionEdit.state.deleteMutationPending);
    const deleted = result === 'removed';
    expect(await page.evaluate(() => __productionEdit.state.shownPinId))
      .toBe(deleted ? null : result === 'failed' ? 'second' : 'third');
    expect(await page.locator('#pin-detail-overlay').evaluate(el => el.classList.contains('open'))).toBe(!deleted);
    expect(await page.evaluate(urls => urls.map(url => revoked.includes(url)),urls)).toEqual([deleted,deleted]);
    if (!deleted) expect([await photo.getAttribute('src'),await audio.getAttribute('src')]).toEqual(urls);
  });
}

test('settings cleanup protects against unload until the request ends', async ({ page }) => {
  await startEditor(page);
  await page.evaluate(() => {
    __gasMock.enqueue('resumePinCleanup', {defer:'settings'});
    document.getElementById('resume-pin-cleanup').click();
  });
  await page.locator('#app-confirmation-confirm').click();
  await expectBlocked(page);
  await page.evaluate(() => __gasMock.reject('settings','lost'));
  await expect(page.locator('#resume-pin-cleanup')).toBeEnabled();
  await expectReleased(page);
});

for (const action of ['delete', 'cleanup', 'bulk confirmation']) {
  test('narrow layout releases hidden modal after ' + action, async ({ page }) => {
    await startEditor(page);
    if (action === 'delete') {
      await beginDelete(page, false);
    } else if (action === 'cleanup') {
      await page.evaluate(() => {
        openSettingsModal();
        __gasMock.enqueue('resumePinCleanup', {defer:'cleanup'});
      });
      await page.locator('#resume-pin-cleanup').click();
      await page.locator('#app-confirmation-confirm').click();
    } else {
      await page.evaluate(() => {
        __productionEdit.state.selectedPinIds.add('first');
        requestBulkDelete();
      });
    }
    await page.setViewportSize({width:375, height:812});
    await page.waitForFunction(() => __productionEdit.state.narrowView);
    if (action !== 'bulk confirmation') {
      expect(await page.evaluate(() => checkPending())).toEqual([true,true]);
      await page.evaluate(action => __gasMock.reject(action,'lost'), action);
      await page.locator('#app-notification-close').click();
    }
    expect(await page.evaluate(() => [...checkPending(), !!document.getElementById('map').closest('[inert]')]))
      .toEqual([false,false,false]);
  });
}

test('duplicate keyboard commands send once while pending, recover, then accept another request', async ({ page }) => {
  await startEditor(page);
  await page.evaluate(() => {
    __productionEdit.state.activePinId = 'first';
    __gasMock.enqueue('duplicatePin', {defer:'copy'});
  });
  await page.mouse.move(100, 250);
  await page.keyboard.press('Control+c');
  await page.keyboard.press('Control+d');
  await page.keyboard.press('Control+d');
  await page.keyboard.press('Control+v');
  const requests = () => page.evaluate(() => __gasMock.calls.filter(c => c.method === 'duplicatePin').length);
  expect(await requests()).toBe(1);
  await expectBlocked(page);
  await page.evaluate(() => __gasMock.reject('copy','lost'));
  await page.locator('#app-notification-close').click();
  expect(await page.evaluate(() => checkPending())).toEqual([false,false]);
  await page.evaluate(() => __gasMock.enqueue('duplicatePin', {defer:'paste'}));
  await page.keyboard.press('Control+v');
  await page.keyboard.press('Control+v');
  expect(await requests()).toBe(2);
  await expectBlocked(page);
  await page.evaluate(pin => __gasMock.resolve('paste', {ok:true, pin:{...pin, id:'copy'}}), pins[0]);
  expect(await page.evaluate(() => __productionEdit.state.pins.map(p => p.id))).toEqual(['first','second','copy']);
  await expectReleased(page);
});

test('concurrent position requests block unload until the last settles and ignore a replaced pin', async ({ page }) => {
  await startEditor(page);
  await page.evaluate(() => {
    const { pins } = __productionEdit.state;
    __gasMock.enqueue('movePin', {defer:'move'});
    __gasMock.enqueue('unplacePin', {defer:'unplace'});
    window.move = savePinPosition(pins[0], {lat:36,lng:140});
    window.unplace = savePinPosition(pins[1], null).catch(error => error.message);
  });
  await expectBlocked(page);
  expect(await page.evaluate(() => {
    const { pins } = __productionEdit.state;
    pins[0] = {...pins[0], updatedAt:'replacement'};
    __gasMock.resolve('move', {ok:true,updatedAt:'stale'});
    return window.move;
  })).toBe(false);
  await expectBlocked(page);
  expect(await page.evaluate(() => {
    __gasMock.reject('unplace','lost');
    return window.unplace;
  })).toContain('lost');
  expect(await page.evaluate(() => __productionEdit.state.pins.map(p => p.updatedAt))).toEqual(['replacement','before']);
  await expectReleased(page);
});

test('a canceled delete cannot be submitted by a late confirmation', async ({ page }) => {
  await startEditor(page);
  await page.evaluate(() => {
    __productionEdit.state.contextPinId = 'first';
    document.getElementById('pin-menu-delete').click();
  });
  await page.locator('#delete-cancel').click();
  await page.locator('#delete-confirm').dispatchEvent('click');
  expect(await page.evaluate(() => __gasMock.calls.some(c => c.method === 'deletePin'))).toBe(false);
});

for (const mode of ['edit', 'view', 'preview', 'shared']) {
  test('popup shows management status only to editors in ' + mode, async ({ page }) => {
    await page.addInitScript(() => localStorage.setItem('dtp.language', 'ja'));
    if (mode === 'shared') {
      await page.goto('/map-shared');
      await page.evaluate(() => DtpI18n.setLanguage('ja'));
      await page.evaluate(pin => {
        __productionShared.state.pins = [pin];
        __productionShared.renderSharedMap();
      }, pins[0]);
    } else {
      await startEditor(page);
      await page.evaluate(mode => {
        if (mode === 'preview') setPreviewMode(true);
        if (mode === 'view') setEditMode(false);
      }, mode);
    }
    await page.locator('.leaflet-marker-icon').first().click();
    await page.locator('.dtp-info-toggle').click();
    const info = page.locator('.dtp-pin-info');
    await expect(info).toBeVisible();
    await expect(info).not.toContainText('in_progress');
    expect((await info.innerText()).includes('対応中')).toBe(mode === 'edit');
    if (mode !== 'shared') {
      await info.locator('button').click();
      await expect(page.locator('#pin-detail-overlay')).toHaveClass(/open/);
      expect(await page.locator('#pin-detail-status').isVisible()).toBe(mode === 'edit');
      if (mode === 'edit') {
        await expect(page.locator('#pin-detail-status')).toHaveText('対応中');
        await page.evaluate(() => DtpI18n.setLanguage('en'));
        await expect(page.locator('#pin-detail-status')).toHaveText('In progress');
      }
    }
  });
}

const issued = 'https://script.google.com/macros/s/example/exec?view=shared&token=sample-old';
const invalid = issued + '&editKey=synthetic';

async function openLinks(page) {
  await page.goto('/production-edit');
  await page.evaluate(() => DtpI18n.setLanguage('ja'));
  await page.evaluate(({ issued, invalid }) => {
    window.copies = [];
    Object.defineProperty(navigator, 'clipboard', {value:{writeText: async value => copies.push(value)}});
    __gasMock.enqueue('listShareLinks', {response:{ok:true,items:[
      {token:'sample-old', url:issued, enabled:true},
      {token:'sample-old', url:invalid},
      {token:'different', url:issued},
      {token:'bad&mode=synthetic', url:issued}
    ]}});
    openShareDialog();
  }, { issued, invalid });
  await expect(page.locator('.share-link-item').first()).toBeVisible();
}

test('copy feedback restores both icons and labels even after repeated clicks and failure', async ({page}) => {
  await openLinks(page);
  const item = page.locator('.share-link-item').first();
  const copy = item.locator('[data-action=copy]');
  await copy.click();
  await expect(copy).toContainText('コピーしました');
  await copy.press('Enter');
  await expect(copy).toHaveText('コピー');
  await expect(copy.locator('svg')).toBeVisible();
  await item.locator('[data-action=qr]').click();
  await page.evaluate(() => {
    navigator.clipboard.writeText = async () => { throw new Error('denied'); };
    document.execCommand = () => { throw new Error('disabled'); };
  });
  const qr = page.locator('#share-qr-copy');
  await qr.click();
  await expect(qr).toContainText('コピー失敗');
  await expect(qr).toHaveText('URLをコピー');
  await expect(qr.locator('svg')).toBeVisible();
  await expect(page.locator('body > textarea')).toHaveCount(0);
});

test('issued links validate before rendering and keyboard copy, including a changed data attribute', async ({ page }) => {
  await openLinks(page);
  const list = page.locator('#share-links-list');
  expect(await list.innerHTML()).not.toContain('synthetic');
  const valid = list.locator('.share-link-item').first();
  await expect(valid).toHaveAttribute('data-url', issued);
  await expect(valid.locator('.share-link-url')).toHaveText(issued);
  for (const n of [1,2]) {
    const item = list.locator('.share-link-item').nth(n);
    expect(await item.getAttribute('data-url')).toBeFalsy();
    await expect(item.locator('[data-action=copy]')).toBeDisabled();
    await expect(item.locator('[data-action=qr]')).toBeDisabled();
  }
  await valid.locator('[data-action=copy]').press('Enter');
  await valid.locator('[data-action=qr]').press('Enter');
  await expect(page.locator('#share-qr-url')).toHaveText(issued);
  await page.keyboard.press('Escape');
  await expect(valid.locator('[data-action=qr]')).toBeFocused();
  await valid.evaluate((el, url) => { el.dataset.url = url; }, invalid);
  await valid.locator('[data-action=copy]').click();
  await valid.locator('[data-action=qr]').click();
  await expect(page.locator('#share-qr-url')).toBeEmpty();
  await expect(page.locator('#share-qr-copy')).toBeDisabled();
  expect(await page.evaluate(() => copies)).toEqual([issued]);
});

test('QR rejection clears previous URL, code and handler, safe long URL remains copyable', async ({ page }) => {
  await openLinks(page);
  const render = url => page.evaluate(url => renderShareQr('リンク', url), url);
  const copy = page.locator('#share-qr-copy');
  const code = page.locator('#share-qr-code');
  await render(issued);
  await expect(code.locator('svg')).toHaveCount(1);
  for (const url of [invalid, '']) {
    await render(url);
    await expect(page.locator('#share-qr-url')).toBeEmpty();
    await expect(code.locator('svg')).toHaveCount(0);
    await expect(copy).toBeDisabled();
    expect(await copy.evaluate(btn => btn.onclick === null)).toBe(true);
  }
  const long = issued.replace('example/', 'a'.repeat(3500) + '/');
  await render(long);
  await expect(code).toContainText('生成できませんでした');
  await copy.click();
  await render(issued);
  await expect(code.locator('svg')).toHaveCount(1);
  await copy.press('Enter');
  expect(await page.evaluate(() => copies)).toEqual([long, issued]);
});

test('share warnings are readable before creation and above issued links at narrow width', async ({ page }) => {
  // At 640px and below the app intentionally hides all share management controls.
  await page.setViewportSize({width:641, height:812});
  await openLinks(page);
  const cards = page.locator('#share-overlay .section-card');
  for (const card of [cards.first(), cards.last()]) {
    await expect(card).toContainText('通常URL');
    await expect(card).toContainText('別の非公開');
    await expect(card).toContainText('すべてのピンの音声');
    await expect(card).toContainText('プレビュー');
    await expect(card).toContainText('編集画面');
    expect(await card.evaluate(el => el.scrollWidth <= el.clientWidth + 1)).toBe(true);
  }
  await page.locator('#share-close').press('Enter');
  await expect(page.locator('#share-overlay')).not.toHaveClass(/open/);
  await page.setViewportSize({width:375, height:812});
  await expect(page.locator('#share-open-btn')).toBeHidden();
});
