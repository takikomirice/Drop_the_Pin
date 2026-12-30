const { test, expect } = require('@playwright/test');

const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII=';
// MPEG-1 Layer III, 128 kb/s, 48 kHz, silent frames.
const mp3 = Buffer.alloc(400 * 384);
for (let i = 0; i < mp3.length; i += 384) mp3.writeUInt32BE(0xfffb9400, i);

test.beforeEach(async ({ page }) => {
  await page.addInitScript(() => localStorage.setItem('dtp.language', 'ja'));
});

test.afterEach(async ({ page }) => {
  expect(await page.evaluate(() => [window.__runtime.pageErrors, window.__runtime.unhandledRejections])).toEqual([[], []]);
});

async function openPin(page, mode, photo) {
  await page.route('https://**/*', route => route.fulfill({ contentType: 'image/png', body: Buffer.from(png, 'base64') }));
  await page.goto('/map-' + mode + '?media=real');
  await page.evaluate(({ mode, photo, png, sound }) => {
    const api = window.__productionShared || window.__productionEdit;
    const pin = {
      id: 'a', title: '川の音', description: '川辺の記録', lat: 35, lng: 139,
      color: '#22643d', icon: 'default', status: 'pending', tags: [], links: [], hasAudio: true
    };
    if (photo) {
      pin.fileId = 'photo-a';
      pin.imageUrl = 'data:image/png;base64,' + png;
      window.__gasMock.enqueue('getPinPhotoData', {
        response: { ok: true, mimeType: 'image/png', base64: png, byteLength: atob(png).length }
      });
    }
    window.__gasMock.enqueue(mode === 'shared' ? 'getSharedPinAudioData' : 'getPinAudioData', { response: sound });
    api.state.pins = [pin];
    if (mode === 'shared') {
      renderSharedPanelUi();
      api.renderSharedMap();
    } else {
      api.state.narrowView = matchMedia('(max-width: 640px)').matches;
      api.renderAccessMode();
      api.map.setView([35, 139], 15);
      api.renderPins();
    }
  }, { mode, photo, png, sound: { ok: true, mimeType: 'audio/mpeg', base64: mp3.toString('base64'), byteLength: mp3.length } });
  const touch = page.viewportSize().width === 375;
  const press = (el, options) => touch ? el.tap(options) : el.click(options);
  const sheet = page.locator('#side-panel,#shared-side-panel');
  const initialHeight = (await sheet.boundingBox()).height;
  await press(page.locator('.leaflet-marker-icon'));
  const popup = page.locator('.dtp-pin-card');
  const play = popup.getByRole('button', { name: '音声を再生', exact: true });
  const audio = popup.locator('audio');
  const requests = () => page.evaluate(() => window.__gasMock.calls.filter(c => /PinAudioData$/.test(c.method)).length);
  const view = async () => {
    // Let the popup ResizeObserver start Leaflet's auto-pan after expanding ⓘ.
    await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))));
    await expect(page.locator('.leaflet-pan-anim')).toHaveCount(0);
    return page.evaluate(() => {
      const map = window.__productionEdit?.map || window.__productionShared.ensureSharedMap();
      return [map.getCenter(), map.getZoom()];
    });
  };
  await expect(play).toBeVisible();
  await expect(popup.locator('.dtp-pin-info')).toBeHidden();
  if (photo) await expect(popup.locator('.dtp-pin-photo')).toBeEnabled();
  await view();
  await checkHit(play);
  if (photo) await checkHit(popup.locator('.dtp-pin-photo img'));
  expect(await requests()).toBe(0);
  return {
    popup, play, audio, requests, view, press,
    close: async () => {
      await press(page.locator('.dtp-stop-close'));
      await expect(popup).toHaveCount(0);
      await expect.poll(async () => (await sheet.boundingBox()).height).toBe(initialHeight);
    },
    start: () => press(play),
    // Chromium's native play/pause control, not the seek bar.
    toggle: () => press(audio, { position: { x: 23, y: 27 } })
  };
}

async function checkHit(control) {
  await expect(control).toBeInViewport({ ratio: 1 });
  expect(await control.evaluate(el => {
    const { x, y, width, height } = el.getBoundingClientRect();
    return [[width / 2, height / 2], [23, height / 2], [width - 23, height - 6]].every(
      ([dx, dy]) => el.contains(document.elementFromPoint(x + dx, y + dy))
    );
  })).toBe(true);
}

async function playing(audio, from = 0) {
  await expect.poll(() => audio.evaluate(el => el.paused ? 0 : el.currentTime)).toBeGreaterThan(from + 0.2);
  await checkHit(audio);
}

for (const [width, height] of [[375, 550], [375, 667], [375, 812], [1280, 812]]) {
  test.describe(width + 'x' + height, () => {
    test.use({ viewport: { width, height }, hasTouch: width === 375 });
    for (const mode of ['edit', 'shared']) {
      for (const photo of [true, false]) test(mode + (photo ? ' with photo' : ' audio only'), async ({ page }) => {
        const { popup, audio, requests, view, press, start, toggle, close } = await openPin(page, mode, photo);
        const before = await view();
        await start();
        await playing(audio);
        await toggle();
        await expect(audio).toHaveJSProperty('paused', true);
        expect(await view()).toEqual(before);
        const pausedAt = await audio.evaluate(el => el.currentTime);
        if (photo) await checkHit(popup.locator('.dtp-pin-photo img'));
        await press(popup.locator('.dtp-info-toggle'));
        await expect(popup.locator('.dtp-pin-info')).toBeVisible();
        const expanded = await view();
        await checkHit(audio);
        await toggle();
        await playing(audio, pausedAt);
        expect(await view()).toEqual(expanded);
        expect(await requests()).toBe(1);
        await close();
      });

      if (height !== 550) continue;
      test(mode + ' expanded audio-only info leaves play and the sheet tabs usable', async ({ page }) => {
        const { popup, play, audio, view, start } = await openPin(page, mode, false);
        await popup.locator('.dtp-info-toggle').tap();
        await expect(popup.locator('.dtp-pin-info')).toBeVisible();
        const expanded = await view();
        await checkHit(play);
        await start();
        await playing(audio);
        expect(await view()).toEqual(expanded);
        const tab = page.locator('#mobile-sheet-pin-tab,#shared-mobile-pins-tab');
        await page.locator('.dtp-stop-close').tap();
        await tab.tap();
        await expect(popup).toHaveCount(0);
        await expect(page.locator('#pin-audio-runtime')).toHaveJSProperty('paused', true);
        await expect(page.locator('body')).toHaveClass(/mobile-sheet-expanded/);
      });

      test(mode + ' manual play after NotAllowedError reuses the loaded MP3', async ({ page }) => {
        const { popup, audio, requests, view, start, toggle } = await openPin(page, mode, true);
        await page.locator('#pin-audio-runtime').evaluate(el => {
          el.play = function() {
            delete this.play;
            return Promise.reject(new DOMException('Gesture required', 'NotAllowedError'));
          };
        });
        const before = await view();
        await start();
        const status = popup.getByRole('status').filter({ hasText: '再生ボタンを押してください' });
        await expect(status).toBeVisible();
        await checkHit(status);
        await expect(audio).toHaveJSProperty('paused', true);
        await checkHit(audio);
        expect(await requests()).toBe(1);
        await toggle();
        await playing(audio);
        await expect(status).toHaveCount(0);
        expect(await requests()).toBe(1);
        expect(await view()).toEqual(before);
      });
    }
  });
}
