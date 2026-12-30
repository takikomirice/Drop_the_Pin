const { test, expect } = require('@playwright/test');

test.beforeEach(async ({ page }) => {
  await page.addInitScript(() => localStorage.setItem('dtp.language', 'ja'));
});

const { wavFilePayload } = require('./audio-fixtures');

function observeRuntimeErrors(page) {
  const pageErrors = [];
  page.on('pageerror', (error) => pageErrors.push(String(error && error.message || error)));
  return async function expectCleanRuntime() {
    expect(pageErrors).toEqual([]);
    const recorded = await page.evaluate(() => window.__runtime);
    expect(recorded.pageErrors).toEqual([]);
    expect(recorded.unhandledRejections).toEqual([]);
  };
}

test('production editor fragment opens and restores focus when closed', async ({ page }) => {
  const expectCleanRuntime = observeRuntimeErrors(page);
  await page.goto('/editor?mock=editing');
  await page.locator('#editor-trigger').click();

  await expect(page.locator('#audio-editor-overlay')).toHaveClass(/open/);
  await expect.poll(() => page.evaluate(() => typeof window.HemisphereAudioEditor)).toBe('object');
  await expect(page.locator('[data-hae-overlay-close]')).toBeFocused();
  await expect(page.locator('[data-hae-result-audio]')).toHaveAttribute('controlsList', 'nodownload');

  await page.locator('[data-hae-overlay-close]').click();
  await expect(page.locator('#audio-editor-overlay')).not.toHaveClass(/open/);
  await expect(page.locator('#editor-trigger')).toBeFocused();
  await expectCleanRuntime();
});

test('editor loads deterministic 48 kHz stereo PCM without changing channel count', async ({ page }) => {
  const expectCleanRuntime = observeRuntimeErrors(page);
  await page.goto('/editor');
  await page.locator('#editor-trigger').click();
  const fixture = wavFilePayload({
    name: 'stereo-fixture.wav', channels: 2, durationSeconds: 1.2
  });
  expect(fixture.buffer.readUInt16LE(22)).toBe(2);
  expect(fixture.buffer.readUInt32LE(24)).toBe(48000);
  await page.locator('#hae-audio-file').setInputFiles(fixture);

  await expect.poll(() => page.evaluate(() => window.HemisphereAudioEditor.getState().mode)).toBe('editing');
  await expect(page.locator('[data-hae-file-name]')).toHaveText('stereo-fixture.wav');
  await expect(page.locator('[data-hae-file-meta]')).toContainText('WAV');
  await expectCleanRuntime();
});

test('editor performs a real mono WAV to MP3 encode and browser decode', async ({ page }) => {
  test.setTimeout(120_000);
  const expectCleanRuntime = observeRuntimeErrors(page);
  await page.goto('/editor');
  await page.locator('#editor-trigger').click();
  await page.locator('#hae-audio-file').setInputFiles(wavFilePayload({
    name: 'forty-six-seconds.wav', channels: 1, durationSeconds: 46
  }));

  await expect.poll(() => page.evaluate(() => window.HemisphereAudioEditor.getState().mode), {
    timeout: 30_000
  }).toBe('editing');
  const encodeOutcome = await page.evaluate(async () => {
    window.HemisphereAudioEditor.setSelection(0, 46);
    const result = await window.HemisphereAudioEditor.encodeSelection();
    return {
      sizeBytes: result ? result.sizeBytes : 0,
      error: String(window.__lastEncodeError || '')
    };
  });
  expect(encodeOutcome.error).toBe('');
  expect(encodeOutcome.sizeBytes).toBeGreaterThanOrEqual(1024 * 1024);

  const result = await page.evaluate(async () => {
    const value = window.HemisphereAudioEditor.getResult();
    const bytes = await value.blob.arrayBuffer();
    const context = new AudioContext();
    const decoded = await context.decodeAudioData(bytes.slice(0));
    const output = {
      mimeType: value.mimeType,
      blobType: value.blob.type,
      sizeBytes: value.sizeBytes,
      sampleRate: value.sampleRate,
      bitrate: value.bitrate,
      channels: value.numberOfChannels,
      decodedChannels: decoded.numberOfChannels,
      decodedDuration: decoded.duration
    };
    await context.close();
    return output;
  });

  expect(result.mimeType).toBe('audio/mpeg');
  expect(result.blobType).toBe('audio/mpeg');
  expect(result.sizeBytes).toBeGreaterThanOrEqual(1024 * 1024);
  expect(result.sizeBytes).toBeLessThanOrEqual(4 * 1024 * 1024);
  expect(result.sampleRate).toBe(48000);
  expect(result.bitrate).toBe(192000);
  expect(result.channels).toBe(1);
  expect(result.decodedChannels).toBe(1);
  expect(result.decodedDuration).toBeGreaterThan(45);
  expect(result.decodedDuration).toBeLessThan(47);

  const saved = await page.evaluate(() => window.__saveRealEditorResult());
  expect(saved.method).toBe('saveImportAudioItem');
  expect(saved.mimeType).toBe('audio/mpeg');
  expect(saved.decodedBytes).toBe(result.sizeBytes);
  expect(saved.blobBytes).toBe(result.sizeBytes);
  expect(saved.decodedBytes).toBeGreaterThanOrEqual(1024 * 1024);
  expect(saved.decodedBytes).toBeLessThanOrEqual(4 * 1024 * 1024);
  expect(saved.base64Length).toBeGreaterThan(saved.decodedBytes);
  expect(saved.sourceKind).toBe('local');
  expect(saved.sourceFileName).toBe('real-source.wav');
  expect(saved.pin.lat).toBe(35);
  expect(saved.pin.lng).toBe(135);
  await expectCleanRuntime();
});

test('editor saves a real half-second MP3 without a one MiB minimum', async ({ page }) => {
  test.setTimeout(120_000);
  const expectCleanRuntime = observeRuntimeErrors(page);
  await page.goto('/editor');
  await page.locator('#editor-trigger').click();
  await page.locator('#hae-audio-file').setInputFiles(wavFilePayload({
    name: 'half-second-selection.wav', channels: 1, durationSeconds: 1
  }));

  await expect.poll(() => page.evaluate(() => window.HemisphereAudioEditor.getState().mode), {
    timeout: 30_000
  }).toBe('editing');
  const result = await page.evaluate(async () => {
    window.HemisphereAudioEditor.setSelection(0, 0.5);
    await window.HemisphereAudioEditor.encodeSelection();
    const value = window.HemisphereAudioEditor.getResult();
    const context = new AudioContext();
    const decoded = await context.decodeAudioData(await value.blob.arrayBuffer());
    const output = {
      sizeBytes: value.sizeBytes,
      decodedDuration: decoded.duration
    };
    await context.close();
    return output;
  });

  expect(result.sizeBytes).toBeGreaterThanOrEqual(1024);
  expect(result.sizeBytes).toBeLessThan(1024 * 1024);
  expect(result.decodedDuration).toBeGreaterThan(0.4);
  expect(result.decodedDuration).toBeLessThan(0.7);
  const saved = await page.evaluate(() => window.__saveRealEditorResult());
  expect(saved.decodedBytes).toBe(result.sizeBytes);
  expect(saved.decodedBytes).toBeLessThan(1024 * 1024);
  await expectCleanRuntime();
});

test('three-channel PCM is rejected in the UI without an unhandled error', async ({ page }) => {
  const expectCleanRuntime = observeRuntimeErrors(page);
  await page.goto('/editor');
  await page.locator('#editor-trigger').click();
  await page.locator('#hae-audio-file').setInputFiles(wavFilePayload({
    name: 'unsupported-3ch.wav', channels: 3, durationSeconds: 1
  }));

  await expect.poll(() => page.evaluate(() => window.HemisphereAudioEditor.getState().mode)).toBe('editing');
  await page.locator('[data-hae-confirm]').click();
  await expect(page.locator('[data-hae-encode-message]')).toContainText(/モノラル|ステレオ/);
  await expectCleanRuntime();
});

test('first edit and encode share one pending authenticated vendor request', async ({page}) => {
  const expectCleanRuntime = observeRuntimeErrors(page);
  await page.goto('/production-edit');
  await page.evaluate(() => {
    window.__gasMock.enqueue('getAudioVendorBundle', {defer:'first-use'});
    window.HemisphereAudioEditor.init();
  });
  await page.locator('#hae-audio-file').setInputFiles(wavFilePayload({channels:1, durationSeconds:1}));
  await expect.poll(() => page.evaluate(() => window.HemisphereAudioEditor.getState().mode)).toBe('editing');
  await page.evaluate(() => {
    window.pendingEncode = window.HemisphereAudioEditor.encodeSelection();
  });
  expect(await page.evaluate(() => window.HemisphereAudioEditor.getState().mode)).toBe('encoding');
  const result = await page.evaluate(async () => {
    const source = await fetch('/audio-vendor.js').then(response => response.text());
    window.__gasMock.resolve('first-use', {version:'1.50.8', source});
    const encoded = await window.pendingEncode;
    return {type:encoded.blob.type, size:encoded.blob.size, calls:window.__gasMock.calls};
  });
  expect(result.type).toBe('audio/mpeg');
  expect(result.size).toBeGreaterThan(1024);
  expect(result.calls).toEqual([{method:'getAudioVendorBundle',payload:{__editToken:'edit-token-browser-test'}}]);
  await expectCleanRuntime();
});

test('editor remains usable after background vendor failure and retries on reopen', async ({ page }) => {
  const expectCleanRuntime = observeRuntimeErrors(page);
  await page.goto('/editor?mock=editing&vendorFailures=1');
  await page.locator('#editor-trigger').click();
  await expect.poll(() => page.evaluate(() => window.__vendor.failures)).toBe(1);

  await expect(page.locator('[data-hae-editor]')).toBeVisible();

  await page.locator('[data-hae-overlay-close]').click();
  await page.locator('#map-action').click();
  await expect(page.locator('#map-action-count')).toHaveText('1');
  await page.locator('#editor-trigger').click();
  await expect.poll(() => page.evaluate(() => window.__vendor.loaded), { timeout: 30_000 }).toBe(true);
  await expectCleanRuntime();
});

test('editor geometry stays inside 375, 768 and 1280 pixel viewports', async ({ page }) => {
  const expectCleanRuntime = observeRuntimeErrors(page);
  await page.goto('/editor?mock=editing');
  await page.locator('#editor-trigger').click();

  for (const width of [375, 768, 1280]) {
    await page.setViewportSize({ width, height: width === 375 ? 720 : 820 });
    await expect.poll(() => page.evaluate(() => {
      const sheet = document.querySelector('.audio-editor-sheet');
      return sheet ? sheet.scrollWidth <= sheet.clientWidth + 1 : false;
    })).toBe(true);
    const closeBox = await page.locator('[data-hae-overlay-close]').boundingBox();
    const confirmBox = await page.locator('[data-hae-confirm]').boundingBox();
    expect(closeBox.width).toBeGreaterThanOrEqual(44);
    expect(closeBox.height).toBeGreaterThanOrEqual(44);
    expect(confirmBox.width).toBeGreaterThanOrEqual(44);
    expect(confirmBox.height).toBeGreaterThanOrEqual(44);
    expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1)).toBe(true);
  }
  await expectCleanRuntime();
});

test('N2a previews the entire 120 seconds and opens trimming only above the limit', async ({ page }) => {
  const clean = observeRuntimeErrors(page);
  await page.goto('/editor');
  await page.locator('#editor-trigger').click();
  const input = page.locator('#hae-audio-file');
  const time = page.locator('[data-hae-end-time]');
  for (const durationSeconds of [0.49, 0.5, 120, 120.1]) {
    await input.setInputFiles(wavFilePayload({ name: durationSeconds + '.wav', durationSeconds, sampleRate: 16000 }));
    if (durationSeconds < .5) {
      await expect(page.locator('[data-hae-error-message]')).toContainText('0.5');
      continue;
    }
    await expect(page.locator('[data-hae-file-name]')).toHaveText(durationSeconds + '.wav');
    if (durationSeconds <= 120) {
      await expect(time).toBeHidden();
      await expect(page.locator('[data-hae-trim]')).toHaveAttribute('aria-expanded', 'false');
      expect(await page.evaluate(() => HemisphereAudioEditor.getState().selectionEnd)).toBe(durationSeconds);
      if (durationSeconds === 120) {
        await page.locator('[data-hae-confirm]').click();
        await expect(page.locator('[data-hae-result]')).toBeVisible({timeout:30000});
        const output = await page.evaluate(() => {
          const {selectionStart,selectionEnd,durationSeconds,mimeType,sizeBytes} = HemisphereAudioEditor.getResult();
          return {selectionStart,selectionEnd,durationSeconds,mimeType,sizeBytes};
        });
        expect(output).toMatchObject({selectionStart:0,selectionEnd:120,mimeType:'audio/mpeg'});
        expect(output.durationSeconds).toBeCloseTo(120, 0);
        expect(output.sizeBytes).toBeLessThanOrEqual(4 * 1024 * 1024);
      }
    } else {
      await expect(time).toBeVisible();
      await expect(page.locator('[data-hae-limits]')).toContainText('120');
      await time.fill('120.1');
      await time.press('Enter');
      await expect(time).toHaveValue('02:00.0');
    }
  }
  await clean();
});

test('N2a real waveform, help, fine trim at 338px, undo and MP3 playback', async ({ page }) => {
  const clean = observeRuntimeErrors(page);
  await page.setViewportSize({width:1024, height:768});
  await page.route('https://**/*', route => route.abort());
  await page.goto('/map-edit?media=real');
  await page.evaluate(async () => {
    const source = await (await fetch('/audio-vendor.js')).text();
    __gasMock.enqueue('getAudioVendorBundle', {response:{version:'1.50.8', source}});
    HemisphereAudioEditor.init();
  });
  const file = wavFilePayload({durationSeconds:21});
  file.buffer.fill(0, 44, 44 + 48000 * 2 * 5);
  await page.locator('#hae-audio-file').setInputFiles(file);
  const sheet = page.locator('.audio-editor-sheet');
  await expect(page.locator('[data-hae-file-name]')).toHaveText(file.name);
  expect((await sheet.boundingBox()).width).toBeCloseTo(338, 0);
  const wave = page.locator('[data-hae-waveform=detail]');
  expect(await wave.evaluate(canvas => {
    const ctx = canvas.getContext('2d');
    const colors = x => new Set(new Uint32Array(ctx.getImageData(x, Math.floor(canvas.height * .43), 40, 1).data.buffer)).size;
    return colors(2) === 1 && colors(Math.floor(canvas.width / 2)) > 1;
  })).toBe(true);
  const help = page.locator('[data-hae-editor] [data-hae-help-open]');
  await help.click();
  const dialog = page.locator('[data-hae-help-dialog]');
  await expect(dialog).toBeVisible();
  expect(await dialog.evaluate(el => el.matches(':modal'))).toBe(true);
  expect((await dialog.boundingBox()).width).toBeCloseTo(338, 0);
  await page.keyboard.press('Escape');
  await expect(help).toBeFocused();
  await expect(sheet).toBeVisible();
  const play = page.locator('[data-hae-play=selection]');
  await play.click();
  await expect(play).toHaveAttribute('aria-pressed','true');
  await play.click();
  await page.locator('[data-hae-trim]').click();
  const end = page.locator('[data-hae-end-time]');
  await end.fill('16.8');
  await end.press('Enter');
  const plus = page.locator('[data-hae-step="end-plus"]');
  await plus.click();
  await expect(end).toHaveValue('00:16.9');
  await page.locator('[data-hae-undo]').click();
  await expect(end).toHaveValue('00:16.8');
  await page.locator('[data-hae-redo]').click();
  await expect(end).toHaveValue('00:16.9');
  await page.locator('[data-hae-manual-gain]').press('ArrowRight');
  await expect(page.locator('[data-hae-manual-gain-value]')).toHaveText('0.5 dB');
  await page.locator('[data-hae-undo]').click();
  await expect(page.locator('[data-hae-manual-gain-value]')).toHaveText('0.0 dB');
  await page.locator('[data-hae-redo]').click();
  await expect(page.locator('[data-hae-manual-gain-value]')).toHaveText('0.5 dB');
  await page.evaluate(() => DtpI18n.setLanguage('en'));
  await expect(end).toHaveValue('00:16.9');
  for (const width of [761, 1280, 1440, 1920, 1024]) {
    await page.setViewportSize({width, height:540});
    await plus.scrollIntoViewIfNeeded();
    const box = await sheet.boundingBox();
    expect(box.x).toBeCloseTo(20, 0);
    expect(box.width).toBeCloseTo(Math.min(396, Math.max(338, width * .27)), 0);
    expect(await plus.evaluate(el => {
      const b = el.getBoundingClientRect();
      return el.contains(document.elementFromPoint(b.right - 5, b.top + b.height / 2));
    })).toBe(true);
  }
  await page.locator('[data-hae-start-time]').fill('6');
  await page.locator('[data-hae-start-time]').press('Enter');
  await page.locator('[data-hae-duration]').fill('0.4');
  await page.locator('[data-hae-duration]').press('Enter');
  await expect(end).toHaveValue('00:06.5');
  await expect(page.locator('[data-hae-duration]')).toHaveValue('00:00.5');
  await page.locator('[data-hae-confirm]').click();
  const mp3 = page.locator('[data-hae-result-audio]');
  await expect(mp3).toBeVisible();
  await mp3.evaluate(audio => audio.play());
  await expect.poll(() => mp3.evaluate(audio => audio.currentTime)).toBeGreaterThan(.1);
  await page.locator('[data-hae-adjust]').click();
  await expect(mp3).not.toHaveAttribute('src', /blob:/);
  await page.locator('[data-hae-reset]').click();
  await expect(end).toHaveValue('00:21.0');
  await page.evaluate(() => HemisphereAudioEditor.seek(4.2));
  await page.locator('[data-hae-mark=start]').click();
  await expect(page.locator('[data-hae-start-time]')).toHaveValue('00:04.2');
  await page.evaluate(() => HemisphereAudioEditor.seek(7.8));
  await page.locator('[data-hae-mark=end]').click();
  await expect(end).toHaveValue('00:07.8');
  await clean();
});

test('N2a import destination survives language changes and short screen widths', async ({page}) => {
  await page.goto('/editor');
  await page.locator('#editor-trigger').click();
  await page.evaluate(() => HemisphereAudioEditor.setImportMode(true, {}));

  const target = page.locator('[data-hae-target]');
  await expect(target).toContainText('新しいピン');
  await page.evaluate(() => {
    HemisphereAudioEditor.setImportMode(true, {targetPinId:'a',targetTitle:'<b>Photo</b>',operationMode:'replace-existing-audio'});
    DtpI18n.setLanguage('en');
  });
  await expect(target).toContainText('Replace audio');
  await expect(target).toContainText('<b>Photo</b>');
  await expect(target.locator('b')).toHaveCount(0);
  await page.evaluate(() => HemisphereAudioEditor.setImportMode(false));
  await page.locator('#hae-audio-file').setInputFiles(wavFilePayload({durationSeconds:3}));
  await page.locator('[data-hae-trim]').click();
  for (const width of [320,338,390,760]) {
    await page.setViewportSize({width,height:460});
    const controls = page.locator('[data-hae-step="end-plus"]');
    await controls.scrollIntoViewIfNeeded();
    await controls.click();
    expect(await page.locator('.audio-editor-sheet-content').evaluate(el => el.scrollWidth <= el.clientWidth + 1)).toBe(true);
    await expect(page.locator('[data-hae-confirm]')).toBeInViewport();
  }
});
