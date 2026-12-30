const { test, expect } = require('@playwright/test');

const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=', 'base64');
const pin = {
  id: 'a', title: '川の音', description: '説明', lat: 35, lng: 139,
  color: '#22643d', icon: 'default', status: 'pending', tags: [], links: [],
  updatedAt: '2026-07-22T10:00:00.000Z', hasAudio: true
};

// MPEG-1 Layer III, 128 kb/s, 48 kHz. Zero side information encodes silence.
function silence(frames = 400) {
  const bytes = Buffer.alloc(frames * 384);
  for (let i = 0; i < bytes.length; i += 384) bytes.writeUInt32BE(0xfffb9400, i);
  return { ok: true, mimeType: 'audio/mpeg', base64: bytes.toString('base64'), byteLength: bytes.length };
}

async function setup(page, { mode = 'edit', pins = [pin], theme = 'light', language = 'ja', withPack = true, withoutCredential = false } = {}) {
  if (language) await page.addInitScript(code => localStorage.setItem('dtp.language', code), language);
  await page.route('https://**/*', route => route.fulfill({ contentType: 'image/png', body: png }));
  await page.addInitScript(theme => localStorage.setItem('dtp-theme', theme), theme);
  await page.goto((mode === 'shared' ? '/map-shared' : '/map-edit') + '?media=real' + (withPack ? '' : '&pack=none') + (mode === 'viewer' ? '&viewer' : '') + (withoutCredential ? '&noAudioToken' : ''));
  await page.evaluate(async ({ mode, pins }) => {
    const api = window.__productionShared || window.__productionEdit;
    if (mode === 'shared') {
      __gasMock.enqueue('getSharedViewData', { response: { ok: true, pins, routes: [] } });
      await api.initializeSharedView();
    } else {
      api.state.pins = pins;
      api.state.narrowView = matchMedia('(max-width: 640px)').matches;
      api.state.previewMode = mode === 'preview';
      api.renderAccessMode();
      api.map.setView([35, 139], 15);
      api.renderPins();
    }
    window.starts = [];
    let pressed;
    document.addEventListener('click', event => {
      if (event.target.closest('.dtp-pin-card button')) pressed = performance.now();
    }, true);
    document.addEventListener('playing', event => {
      if (event.target.id === 'pin-audio-runtime') window.starts.push({
        ms: Math.round((performance.now() - pressed) * 10) / 10,
        requests: window.__gasMock.calls.filter(call => /PinAudioData$/.test(call.method)).length
      });
    }, true);
  }, { mode, pins });
  return popupControls(page, mode);
}

function audioRequest(mode, pinId = pin.id) {
  if (mode === 'shared') return { method: 'getSharedPinAudioData', payload: { shareToken: 'share-token-browser-test', pinId } };
  if (mode === 'viewer') return { method: 'getViewerPinAudioData', payload: { viewerAudioToken: 'viewer-audio-browser-test', pinId } };
  return { method: 'getPinAudioData', payload: { __editToken: 'edit-token-browser-test', pinId } };
}

function popupControls(page, mode) {
  const popup = page.locator('.dtp-pin-card');
  const { method } = audioRequest(mode);
  return {
    marker: page.locator('.leaflet-marker-icon').first(), popup,
    play: popup.getByRole('button', { name: '音声を再生', exact: true }),
    audio: popup.locator('audio'),
    enqueue: (item = { response: silence() }) => page.evaluate(({ item, method }) =>
      window.__gasMock.enqueue(method, item), { item, method }),
    calls: () => page.evaluate(() => window.__gasMock.calls.filter(call => /PinAudioData$/.test(call.method)))
  };
}

async function initializeKeyboardMap(page, mode) {
  await page.addInitScript(() => localStorage.setItem('dtp.language', 'ja'));
  // Leave room for Leaflet's full-height viewer popup without automatic panning.
  await page.setViewportSize({ width: 1280, height: 1024 });
  await page.route('https://**/*', route => route.fulfill({ contentType: 'image/png', body: png }));
  await page.goto((mode === 'shared' ? '/map-shared' : '/map-edit') + '?media=real' + (mode === 'viewer' ? '&viewer' : ''));
  await page.evaluate(async ({ pin, mode }) => {
    const mock = window.__gasMock;
    if (mode === 'shared') {
      mock.enqueue('getSharedViewData', { response: { ok: true, pins: [pin], routes: [] } });
      await window.__productionShared.initializeSharedView();
    } else {
      const api = window.__productionEdit;
      mock.enqueue('getAppSettings', { response: { ok: true } });
      mock.enqueue('getMapData', { response: [pin] });
      mock.enqueue('getRouteGroups', { response: [{ id: 'r', name: '観察路', pinIds: [], updatedAt: pin.updatedAt }] });
      mock.enqueue('getTracks', { response: { ok: true, tracks: [] } });
      mock.enqueue('ensureMediaDriveStructure', { response: { ok: true } });
      api.state.initializing = true;
      await api.initializeApp();
      api.map.setView([pin.lat, pin.lng], 14, { animate: false });
    }
    const map = window.__productionEdit?.map || window.__productionShared.ensureSharedMap();
    window.mapEvents = [];
    map.on('pinselect popupopen autopanstart click', event => window.mapEvents.push(event.type));
    window.markerKeys = [];
    document.addEventListener('keydown', event => {
      if (event.target.closest('.leaflet-marker-icon')) window.markerKeys.push(event);
    }, true);
  }, { pin, mode });
  if (mode === 'preview') {
    await page.locator('#edit-toggle').click();
    await expect(page.locator('body')).toHaveClass(/preview-mode/);
  }
  return popupControls(page, mode);
}

async function playing(audio) {
  await expect(audio).toBeVisible();
  await expect.poll(() => audio.evaluate(el => !el.paused && el.currentTime > 0.2)).toBe(true);
}

test('popup plays with one click', async ({ page }) => {
  const { marker, popup, play, audio, calls, enqueue } = await setup(page);
  await enqueue();
  await marker.click();
  await expect(popup).toBeVisible();
  expect(await calls()).toEqual([]);
  await expect(play).toBeVisible();
  await play.click();
  await playing(audio);
  expect(await calls()).toEqual([{ method: 'getPinAudioData', payload: { __editToken: 'edit-token-browser-test', pinId: pin.id } }]);
});

for (const mode of ['edit', 'preview', 'shared', 'viewer']) {
  for (const key of ['Enter', 'Space']) test(mode + ' marker keyboard ' + key + ' opens once without playing', async ({ page }) => {
    const { marker, popup, play, audio, calls, enqueue } = await initializeKeyboardMap(page, mode);
    const center = () => page.evaluate(() => {
      const map = window.__productionEdit?.map || window.__productionShared.ensureSharedMap();
      return map.project(map.getCenter()).round();
    });
    await marker.focus();
    await expect(marker).toBeFocused();
    const before = await center();
    await page.keyboard.down(key);
    await page.keyboard.down(key); // Holding the key must not activate the newly focused button.
    await page.keyboard.up(key);
    await expect(popup, key).toContainText(pin.title);
    await expect(play).toBeFocused();
    await expect(popup.locator('.dtp-info-toggle')).toHaveAttribute('aria-expanded', 'false');
    await expect(play).toHaveCount(1);
    await expect(popup).not.toContainText(pin.status);
    if (mode === 'edit') await expect(popup).toContainText('未対応');
    else await expect(popup).not.toContainText('未対応');
    expect(await calls()).toEqual([]);
    expect(await center()).toEqual(before);
    expect(await page.evaluate(() => window.mapEvents)).toEqual(['pinselect']);
    expect(await page.evaluate(() => window.markerKeys[0].defaultPrevented)).toBe(true);
    await enqueue();
    await page.keyboard.press(key);
    await playing(audio);
    expect(await calls()).toEqual([audioRequest(mode)]);
    await closePopup(page);
  });
}

test('marker keyboard respects click suppression and route addition instead of opening a popup', async ({ page }) => {
  const { marker, popup, calls } = await initializeKeyboardMap(page, 'edit');
  await marker.press('Control+Enter');
  await marker.dispatchEvent('keydown', { key: 'Enter', repeat: true });
  await page.evaluate(() => { window.__productionEdit.state.suppressClickUntil = Date.now() + 60000; });
  await marker.press('Enter');
  expect(await page.evaluate(() => {
    window.__productionEdit.state.suppressClickUntil = 0;
    return beginRouteMapAdd('r');
  })).toBe(true);
  await marker.press('Space');
  expect(await page.evaluate(() => window.__productionEdit.state.routeMapAdd.draftPinIds)).toEqual([pin.id]);
  expect(await page.evaluate(() => window.mapEvents)).toEqual([]);
  await expect(popup).toHaveCount(0);
  expect(await calls()).toEqual([]);
  await page.locator('#route-map-add-cancel').click();
  expect(await page.evaluate(() => window.__productionEdit.state.routeGroups[0].pinIds)).toEqual([]);
});

async function closePopup(page) {
  await page.locator('.dtp-stop-close').click();
  await expect(page.locator('.dtp-pin-card')).toHaveCount(0);
  await expect(page.locator('#pin-audio-runtime')).toHaveJSProperty('paused', true);
  await expect(page.locator('#pin-audio-runtime')).not.toHaveAttribute('src', /.+/);
}

async function toDetail(page) {
  await page.locator('.dtp-info-toggle').click();
  await page.locator('.dtp-pin-more').click();
  await expect(page.locator('.dtp-pin-card')).toHaveCount(0);
  await expect(page.locator('#pin-audio-runtime')).toHaveJSProperty('paused', true);
}

test.afterEach(async ({ page }) => {
  expect(await page.evaluate(() => [window.__runtime.pageErrors, window.__runtime.unhandledRejections])).toEqual([[], []]);
});

for (const mode of ['edit', 'shared']) {
  test(mode + ' first play and reopening measure click to playing', async ({ page }) => {
    const { marker, play, audio, calls, enqueue } = await setup(page, { mode });
    await enqueue();
    await marker.click();
    await expect(page.locator('.dtp-pin-media')).toHaveCount(0);
    expect(await calls()).toHaveLength(0);
    await play.click();
    await playing(audio);
    await closePopup(page);
    if (mode === 'shared') await enqueue();
    await marker.click();
    expect(await calls()).toHaveLength(1);
    await play.click();
    await playing(audio);
    const [first, reopened] = await page.evaluate(() => window.starts);
    expect(first.requests).toBe(1);
    const additional = reopened.requests - first.requests;
    expect(additional).toBe(mode === 'shared' ? 1 : 0);
    console.log('popup ' + mode, { first, reopened: { ms: reopened.ms, requests: additional } });
  });
}

for (const width of [375, 1280]) test.describe('controls at ' + width, () => {
  const touch = width === 375;
  test.use({ viewport: { width, height: 812 }, hasTouch: touch });
  for (const mode of ['edit', 'preview', 'viewer']) test(mode + ' play, pause and resume', async ({ page }) => {
    const theme = mode === 'preview' ? 'dark' : 'light';
    const { marker, popup, play, audio, calls, enqueue } = await setup(page, {
      mode, theme,
      pins: [theme === 'dark' ? { ...pin, fileId: 'bad-photo' } : pin]
    });
    await expect(page.locator('html')).toHaveAttribute('data-theme', theme);
    if (theme === 'dark') await page.evaluate(() =>
      window.__gasMock.enqueue('getPinPhotoData', { response: { ok: false } }));
    await enqueue();
    if (touch) await marker.tap();
    else await marker.click();
    if (theme === 'dark') await expect(popup).toContainText('写真を表示できませんでした');
    await expect(play).toBeFocused();
    await expect(play).toBeInViewport({ ratio: 1 });
    await play.click({ trial: true });
    const center = () => page.evaluate(() => window.__productionEdit.map.getCenter());
    const before = await center();
    if (touch) await play.tap();
    else await page.keyboard.press('Enter');
    await playing(audio);
    await expect(audio).toBeInViewport({ ratio: 1 });
    await expect(audio).toBeFocused();
    await expect(audio).toHaveAccessibleName('ピンの音声');
    const toggle = () => touch ? audio.tap({ position: { x: 23, y: 27 } }) : page.keyboard.press('Space');
    await toggle();
    await expect(audio).toHaveJSProperty('paused', true);
    await expect(audio).toHaveAccessibleName('ピンの音声');
    await toggle();
    await playing(audio);
    expect(await center()).toEqual(before);
    expect(await calls()).toHaveLength(1);
    // Click the unobstructed map beside the popup and outside the desktop rail.
    await page.locator('#map').click({ position: { x: touch ? 24 : width - 24, y: 280 } });
    await expect(popup).toHaveCount(0);
    await expect(page.locator('#pin-audio-runtime')).toHaveJSProperty('paused', true);
  });
});

for (const mode of ['viewer', 'empty', 'photo']) test(mode + ' pin without audio has no popup playback', async ({ page }) => {
  const { marker, play, calls } = await setup(page, {
    mode, pins: [{ ...pin, hasAudio: false, fileId: mode === 'photo' ? 'photo-a' : '' }]
  });
  await marker.click();
  await expect(page.locator('.dtp-pin-title')).toHaveText(pin.title);
  await expect(play).toHaveCount(0);
  await toDetail(page);
  await expect(page.locator('#pin-audio-player')).toBeHidden();
  expect(await calls()).toEqual([]);
});

for (const [mode, width] of [['viewer', 1280], ['viewer', 375], ['preview', 1280]]) test(mode + ' at ' + width + ' plays unplaced pins from details and blocks audio changes', async ({ page }) => {
  const unplaced = { ...pin, lat: null, lng: null, id: 'unplaced-audio' };
  const { calls, enqueue } = await setup(page, { mode, pins: [unplaced] });
  await page.evaluate(() => renderSidePanel(renderPins()));
  await enqueue();
  if (width === 375) {
    await page.setViewportSize({ width, height: 812 });
    await expect(page.locator('body')).toHaveClass(/narrow-view/);
    await page.locator('#mobile-sheet-pin-tab').click();
    await page.locator('#mobile-pin-list .list-item').click();
  } else {
    await page.locator('#pin-tab-unplaced').click();
    await page.locator('#side-unplaced .list-item').click();
  }
  const audio = page.locator('#pin-detail-overlay audio');
  await expect(audio).toBeVisible();
  await expect(audio).toHaveJSProperty('paused', true);
  await expect(audio).toHaveAccessibleName('ピンの音声');
  await audio.focus();
  await page.keyboard.press('Space');
  await playing(audio);
  await expect(page.locator('#pin-detail-audio-actions')).toBeHidden();
  for (const action of ['add', 'replace', 'delete']) {
    const button = page.locator('#pin-detail-audio-' + action);
    await expect(button).toBeHidden();
    await expect(button).toBeDisabled();
  }
  expect(await page.evaluate(async () => {
    const api = window.__productionEdit;
    const target = api.state.pins[0];
    const snapshot = api.state.pinDetailSnapshot;
    await api.handleLocalAudioImportSelected({ target: { files: [new File(['test'], 'sample.mp3')] } });
    await api.handleDriveAudioImportButtonClick();
    return [
      api.openPinAudioSource({ ...target, hasAudio: false }, 'attach-existing-pin', snapshot),
      api.openPinAudioSource(target, 'replace-existing-audio', snapshot),
      await api.removeAudioFromPinDetail(target, snapshot),
      !!api.state.audioImport.operation
    ];
  })).toEqual([false, false, false, false]);
  await expect(page.locator('#audio-editor-overlay.open, #pin-audio-source-overlay.open, #audio-drive-import-overlay.open')).toHaveCount(0);
  expect(await calls()).toEqual([audioRequest(mode, unplaced.id)]);
  expect(await page.evaluate(() => __gasMock.calls)).toEqual(await calls());
  await page.locator('#pin-detail-close').click();
  await expect(audio).toHaveJSProperty('paused', true);
});

test('viewer retries in English without exposing private errors or changing authorization', async ({ page }) => {
  const { marker, popup, audio, calls, enqueue } = await setup(page, { mode: 'viewer', withPack: false });
  await expect(page.locator('#language-picker')).toBeHidden();
  await marker.click();
  expect(await calls()).toEqual([]);
  await enqueue({ response: { ok: false, message: 'PRIVATE_EXCEPTION viewer-audio-browser-test', audioId: 'PRIVATE_FILE' } });
  await popup.getByRole('button', { name: 'Play audio' }).click();
  await expect(popup).toContainText('Could not play audio');
  await expect(page.locator('body')).not.toContainText(/PRIVATE_|viewer-audio-browser-test/, { useInnerText: true });
  await expect(audio).not.toHaveAttribute('src', /.+/);
  await enqueue();
  await popup.getByRole('button', { name: 'Retry' }).click();
  await playing(audio);
  await expect(audio).toHaveAccessibleName('Pin audio');
  expect(await calls()).toEqual(Array(2).fill({
    method: 'getViewerPinAudioData', payload: { viewerAudioToken: 'viewer-audio-browser-test', pinId: pin.id }
  }));
  expect(await page.evaluate(() => JSON.stringify([location.href, localStorage, sessionStorage]))).not.toContain('viewer-audio-browser-test');
});

test('photo stays loaded while playback stops and moves to detail', async ({ page }) => {
  const { marker, play, audio, calls, enqueue } = await setup(page, { pins: [{ ...pin, fileId: 'photo-a' }] });
  await page.evaluate(base64 => window.__gasMock.enqueue('getPinPhotoData', {
    response: { ok: true, mimeType: 'image/png', byteLength: atob(base64).length, base64 }
  }), png.toString('base64'));
  await enqueue();
  await marker.click();
  await expect(page.locator('.dtp-pin-photo')).toBeEnabled();
  const src = await page.locator('.dtp-pin-photo img').getAttribute('src');
  await play.click();
  await playing(audio);
  await expect(page.locator('#photo-viewer-overlay')).not.toHaveClass(/open/);
  await toDetail(page);
  await expect(page.locator('#pin-detail-image')).toHaveAttribute('src', src);
  await expect(page.locator('#pin-detail-overlay #pin-audio-runtime')).toBeVisible();
  for (const id of ['player', 'runtime', 'player-status', 'player-retry']) {
    await expect(page.locator('#pin-audio-' + id)).toHaveCount(1);
  }
  expect(await calls()).toHaveLength(1);
  expect(await page.evaluate(() => window.__gasMock.calls.filter(c => c.method === 'getPinPhotoData'))).toHaveLength(1);
});

for (const mode of ['edit', 'viewer']) test(mode + ' stale requests cannot play after A to B, map click or same pin reopening', async ({ page }) => {
  const { play, popup, audio, calls, enqueue } = await setup(page, {
    mode, pins: [pin, { ...pin, id: 'b', title: '山の音', lng: 139.01 }]
  });
  await enqueue({ defer: 'a', response: silence() });
  await page.locator('.leaflet-marker-icon[title="川の音"]').click();
  await play.dblclick();
  await expect(popup).toContainText('音声を準備中');
  expect(await calls()).toHaveLength(1);
  const b = page.locator('.leaflet-marker-icon[title="山の音"]');
  await b.click();
  await expect(popup).toHaveCount(1); // Leaflet briefly keeps the fading card in the DOM.
  await expect(popup).toContainText('山の音');
  await enqueue({ defer: 'b', response: silence() });
  await play.click();
  await page.evaluate(() => window.__gasMock.resolve('a'));
  await expect(popup).toContainText('音声を準備中');
  await page.locator('#map').click({ position: { x: page.viewportSize().width - 24, y: 250 } });
  await expect(popup).toHaveCount(0);
  await b.click();
  await enqueue({ defer: 'current', response: silence() });
  await play.click();
  await page.evaluate(() => window.__gasMock.resolve('b'));
  await expect(popup).toContainText('音声を準備中');
  expect(await page.evaluate(() => window.starts)).toHaveLength(0);
  await page.evaluate(() => window.__gasMock.resolve('current'));
  await playing(audio);
  expect((await calls()).map(c => c.payload.pinId)).toEqual(['a', 'b', 'b']);
  expect(await page.evaluate(() => window.starts)).toHaveLength(1);
});

for (const mode of ['edit', 'shared', 'viewer']) test(mode + ' detail rejects corrupt metadata before play and retries with playable audio', async ({ page }) => {
  const { marker, calls, enqueue } = await setup(page, { mode });
  const bytes = Buffer.alloc(2048);
  await enqueue({ response: { ok: true, mimeType: 'audio/mpeg', base64: bytes.toString('base64'), byteLength: bytes.length } });
  await marker.click();
  const audio = page.locator('#pin-audio-runtime');
  await audio.evaluate(element => {
    element.addEventListener('error', () => { window.failedSource = element.src; }, { once: true });
  });
  await toDetail(page);
  await expect(page.locator('#pin-audio-player-status')).toHaveText('音声を再生できませんでした');
  await expect(audio).toBeHidden();
  await expect(audio).not.toHaveAttribute('src', /.+/);
  expect(await page.evaluate(() => window.failedSource)).toMatch(/^blob:/);
  expect(await page.evaluate(() => fetch(window.failedSource).then(() => true, () => false))).toBe(false);
  expect(await page.evaluate(() => window.starts)).toHaveLength(0);
  expect(await calls()).toHaveLength(1);
  await enqueue({ audioSeed: 4 });
  await page.locator('#pin-audio-player-retry').click();
  await playing(audio);
  await expect(page.locator('#pin-audio-player-retry')).toBeHidden();
  expect(await calls()).toEqual(Array(2).fill(audioRequest(mode)));
});

test('shared detail and reopened popup reauthorize, denial cannot replay cached audio', async ({ page }) => {
  const { marker, play, audio, calls, enqueue } = await setup(page, { mode: 'shared' });
  await enqueue();
  await marker.click();
  await play.click();
  await playing(audio);
  await enqueue();
  await toDetail(page);
  await expect(page.locator('#shared-detail-overlay audio')).toBeVisible();
  await page.locator('#shared-detail-close').click();
  await enqueue({ failure: 'expired' });
  await marker.click();
  await play.click();
  await expect(page.locator('#pin-audio-player-retry')).toBeVisible();
  await expect(audio).not.toHaveAttribute('src', /.+/);
  expect(await calls()).toEqual(Array(3).fill({
    method: 'getSharedPinAudioData', payload: { shareToken: 'share-token-browser-test', pinId: pin.id }
  }));
  expect(await page.evaluate(() => window.starts)).toHaveLength(1);
});

test('shared marker that left the projection offers no playback', async ({ page }) => {
  const { marker, play, calls } = await setup(page, { mode: 'shared' });
  await page.evaluate(() => { window.__productionShared.state.pins = []; });
  await marker.click();
  await expect(page.locator('.dtp-pin-title')).toHaveText(pin.title);
  await expect(play).toHaveCount(0);
  expect(await calls()).toHaveLength(0);
});

test('shared reinitialization cancels a pending play', async ({ page }) => {
  const { marker, play, popup, enqueue } = await setup(page, { mode: 'shared' });
  await enqueue({ defer: 'old', response: silence() });
  await marker.click();
  await play.click();
  await page.evaluate(async () => {
    window.__gasMock.enqueue('getSharedViewData', { failure: 'expired' });
    await window.__productionShared.initializeSharedView();
    window.__gasMock.resolve('old');
  });
  await expect(popup).toHaveCount(0);
  await expect(page.locator('#pin-audio-runtime')).not.toHaveAttribute('src', /.+/);
  expect(await page.evaluate(() => window.starts)).toHaveLength(0);
});

test('replacement fetches new media and removal leaves no playable source', async ({ page }) => {
  const { marker, play, audio, calls, enqueue } = await setup(page);
  await enqueue();
  await marker.click();
  await play.click();
  await playing(audio);
  const original = await audio.getAttribute('src');
  await closePopup(page);
  const replacement = silence(200);
  await page.evaluate(async base64 => {
    const targetPin = window.__productionEdit.state.pins[0];
    const draft = audioPinImportWorkflow.start({
      targetPin, sourceFileName: 'replacement.mp3',
      operation: {
        mediaKind: 'audio', operationMode: 'replace-existing-audio', sourceKind: 'local',
        selectionLimit: 1, jobId: 'job', itemId: 'item', idempotencyKey: 'job:item',
        targetPinId: targetPin.id, expectedUpdatedAt: targetPin.updatedAt
      },
      editorResult: { blob: new Blob([Uint8Array.from(atob(base64), c => c.charCodeAt(0))], { type: 'audio/mpeg' }) }
    });
    window.__gasMock.enqueue('saveImportAudioItem', {
      response: { ok: true, pin: { ...targetPin, updatedAt: '2026-07-22T11:00:00.000Z' } }
    });
    await audioPinImportWorkflow.save(draft);
    closeOverlay('upload-overlay');
  }, replacement.base64);
  await enqueue({ response: replacement });
  await marker.click();
  await play.click();
  await playing(audio);
  expect(await audio.getAttribute('src')).not.toBe(original);
  expect(await audio.evaluate(el => el.duration)).toBeLessThan(5);
  await toDetail(page);
  await page.evaluate(() => window.__gasMock.enqueue('removePinAudio', { response: { ok: true, pin: {
    ...window.__productionEdit.state.pins[0], hasAudio: false, updatedAt: '2026-07-22T12:00:00.000Z'
  } } }));
  await page.locator('#pin-detail-audio-delete').click();
  await page.locator('#app-confirmation-confirm').click();
  await expect(page.locator('#pin-detail-audio-add')).toBeVisible();
  await page.locator('#pin-detail-close').click();
  await marker.click();
  await expect(page.locator('.dtp-pin-title')).toHaveText(pin.title);
  await expect(play).toHaveCount(0);
  await expect(page.locator('#pin-audio-runtime')).not.toHaveAttribute('src', /.+/);
  expect(await calls()).toHaveLength(2);
});

test('failed request offers one retry that plays without a second play click', async ({ page }) => {
  const { marker, play, audio, popup, calls, enqueue } = await setup(page);
  await enqueue({ response: { ok: false } });
  await enqueue();
  await marker.click();
  await play.click();
  const retry = popup.getByRole('button', { name: '再試行', exact: true });
  await expect(retry).toBeFocused();
  await retry.press('Enter');
  await playing(audio);
  await expect(audio).toBeFocused();
  expect(await calls()).toHaveLength(2);
});

for (const mode of ['shared', 'viewer']) test(mode + ' popup switches language during playback without restarting or refetching', async ({ page }) => {
  const { marker, popup, audio, calls, enqueue } = await setup(page, { mode, language: null });
  await marker.click();
  expect(await calls()).toEqual([]);
  const language = page.locator('#language-picker');
  await expect(popup.getByRole('button', { name: 'Play audio' })).toBeVisible();
  await language.click();
  await enqueue();
  await popup.getByRole('button', { name: '音声を再生' }).click();
  await playing(audio);
  const zoom = () => page.evaluate(() => (window.__productionEdit?.map || window.__productionShared.ensureSharedMap()).getZoom());
  const beforeZoom = await zoom();
  const before = await audio.evaluate(el => el.currentTime);
  await language.click();
  await expect(audio).toHaveAccessibleName('Pin audio');
  expect(await audio.evaluate(el => el.currentTime)).toBeGreaterThanOrEqual(before);
  expect(await zoom()).toBe(beforeZoom);
  expect(await calls()).toHaveLength(1);
  expect(await page.evaluate(() => window.starts)).toHaveLength(1);
});

test('shared English-only map plays on retry with no editor controls', async ({ page }) => {
  const { marker, popup, audio, calls, enqueue } = await setup(page, { mode: 'shared', withPack: false });
  await expect(page.locator('#language-picker')).toBeHidden();
  await marker.click();
  expect(await calls()).toHaveLength(0);
  await enqueue({ failure: 'offline' });
  await popup.getByRole('button', { name: 'Play audio' }).click();
  await expect(popup).toContainText('Could not play audio');
  await enqueue();
  await popup.getByRole('button', { name: 'Retry' }).click();
  await playing(audio);
  expect(await calls()).toHaveLength(2);
  await expect(page.locator('#audio-editor-overlay')).toHaveCount(0);
});

for (const mode of ['viewer', 'edit', 'preview']) test(mode + ' explains expired audio access immediately without a futile retry', async ({ page }) => {
  const { marker, popup, play, enqueue, calls } = await setup(page, { mode });
  await marker.click();
  const code = mode === 'viewer' ? 'VIEWER_AUDIO_ACCESS_DENIED' : 'EDIT_ACCESS_DENIED';
  await enqueue({ failure: 'Error: ' + code });
  await play.click();
  await expect(popup).toContainText('再読み込み');
  await expect(popup.locator('#pin-audio-player-retry')).toBeHidden();
  await expect(popup).not.toContainText(code);
  await page.locator('#language-picker').click();
  await expect(popup).toContainText('Reload');
  expect(await calls()).toEqual([audioRequest(mode)]);
});

test('a page without either audio credential never offers playback or fetches audio', async ({ page }) => {
  const { marker, popup, calls } = await setup(page, { mode: 'viewer', withoutCredential: true });
  await marker.click();
  await expect(popup).toBeVisible();
  await expect(popup.locator('.dtp-audio-play')).toHaveCount(0);
  await toDetail(page);
  await expect(page.locator('#pin-detail-overlay')).toHaveClass(/open/);
  await expect(page.locator('#pin-audio-player')).toBeHidden();
  expect(await calls()).toEqual([]);
});
