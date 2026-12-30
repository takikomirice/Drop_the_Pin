const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.resolve(__dirname, '..');
const indexHtml = fs.readFileSync(path.join(root, 'index.html'), 'utf8');
const PLAYER_START = '<template data-dtp-audio-player-boundary="start"></template>';
const PLAYER_END = '<template data-dtp-audio-player-boundary="end"></template>';

function playerHtml() {
  const startIndex = indexHtml.indexOf(PLAYER_START);
  const endIndex = indexHtml.indexOf(PLAYER_END);
  assert.ok(startIndex >= 0 && endIndex > startIndex, 'inline player boundaries');
  return indexHtml.slice(startIndex + PLAYER_START.length, endIndex).replace(/^\r?\n/, '');
}

function scriptSource(html) {
  const matches = Array.from(html.matchAll(/<script(?:\s[^>]*)?>([\s\S]*?)<\/script>/gi));
  assert.equal(matches.length, 1, 'audio player fragment must have one script');
  return matches[0][1];
}

function deferred() {
  let resolve;
  let reject;
  const promise = new Promise((resolvePromise, rejectPromise) => {
    resolve = resolvePromise;
    reject = rejectPromise;
  });
  return { promise, resolve, reject };
}

const base64BySize = new Map();
function response(byteLength = 1024 * 1024) {
  if (!base64BySize.has(byteLength)) {
    base64BySize.set(byteLength, Buffer.alloc(byteLength).toString('base64'));
  }
  return { ok: true, mimeType: 'audio/mpeg', byteLength, base64: base64BySize.get(byteLength) };
}

function createAudioElement() {
  const listeners = new Map();
  const audio = {
    src: '', currentTime: 0, defaultPlaybackRate: 0.5, playbackRate: 1.5,
    playCalls: 0, pauseCalls: 0, loadCalls: 0,
    play() { audio.playCalls += 1; return Promise.resolve(); },
    pause() { audio.pauseCalls += 1; },
    load() { audio.loadCalls += 1; },
    removeAttribute(name) { if (name === 'src') audio.src = ''; },
    addEventListener(type, handler) {
      if (!listeners.has(type)) listeners.set(type, new Set());
      listeners.get(type).add(handler);
    },
    removeEventListener(type, handler) {
      if (listeners.has(type)) listeners.get(type).delete(handler);
    },
    listeners(type) { return Array.from(listeners.get(type) || []); },
    emit(type) {
      audio.listeners(type).forEach((handler) => handler());
    }
  };
  return audio;
}

function createElement() {
  const attributes = new Map();
  return {
    dataset: {}, hidden: false, disabled: false, textContent: '',
    setAttribute(name, value) { attributes.set(name, String(value)); },
    getAttribute(name) { return attributes.get(name) || null; }
  };
}

function loadPlayer() {
  const created = [];
  const revoked = [];
  const lifecycleListeners = new Map();
  let nextUrl = 0;
  class FakeBlob {
    constructor(parts, options) {
      this.parts = parts;
      this.type = options && options.type;
      this.size = parts.reduce((total, part) => total + Number(part && part.byteLength || 0), 0);
    }
  }
  const window = {
    addEventListener(type, handler) {
      if (!lifecycleListeners.has(type)) lifecycleListeners.set(type, new Set());
      lifecycleListeners.get(type).add(handler);
    },
    removeEventListener(type, handler) {
      if (lifecycleListeners.has(type)) lifecycleListeners.get(type).delete(handler);
    }
  };
  const context = { DtpI18n: require('./shared-i18n-harness')('edit'),
    window, Blob: FakeBlob, Uint8Array, Promise, Map, Set, Object, Number, String, Error,
    atob(value) { return Buffer.from(String(value), 'base64').toString('binary'); },
    URL: {
      createObjectURL(blob) {
        const url = `blob:audio-${++nextUrl}`;
        created.push({ url, blob });
        return url;
      },
      revokeObjectURL(url) { revoked.push(String(url)); }
    }
  };
  vm.createContext(context);
  vm.runInContext(scriptSource(playerHtml()), context);
  assert.ok(window.AudioPinPlayer);
  return {
    api: window.AudioPinPlayer,
    created,
    revoked,
    emitPagehide() {
      Array.from(lifecycleListeners.get('pagehide') || []).forEach((handler) => handler());
    }
  };
}

function playback(fetchAudio) {
  const loaded = loadPlayer();
  const audio = createAudioElement();
  const status = createElement();
  const retry = createElement();
  const container = createElement();
  const fetches = [];
  const controller = loaded.api.create({
    audioElement: audio,
    fetchAudio(pinId) {
      fetches.push(pinId);
      return fetchAudio ? fetchAudio(pinId) : response(1024);
    },
    renderState: loaded.api.createRenderer({
      container, audioElement: audio, statusElement: status, retryButton: retry
    })
  });
  return { ...loaded, controller, audio, status, retry, container, fetches };
}

test('playOnRequest coalesces repeated clicks during preparation and plays the cached clip on reopening', async () => {
  const gate = deferred();
  const { controller, audio, fetches, container } = playback(() => gate.promise);
  const first = controller.playOnRequest('a');
  const second = controller.playOnRequest('a');
  assert.deepEqual(fetches, ['a']);
  assert.equal(audio.playCalls, 0);
  assert.equal(container.getAttribute('aria-busy'), 'true');
  gate.resolve(response(1024));
  assert.deepEqual(await Promise.all([first, second]), [undefined, undefined]);
  assert.equal(audio.playCalls, 1);
  assert.equal(audio.src, 'blob:audio-1');
  const pauses = audio.pauseCalls;
  controller.close();
  assert.ok(audio.pauseCalls > pauses);
  assert.equal(audio.src, '');
  await controller.playOnRequest('a');
  assert.equal(audio.playCalls, 2);
  assert.deepEqual(fetches, ['a']);
  assert.equal(audio.src, 'blob:audio-1');
});

test('playOnRequest ignores responses after close, invalidate or destroy', async () => {
  for (const cancel of ['close', 'invalidate', 'destroy']) {
    const gate = deferred();
    const { controller, audio, created, container } = playback(() => gate.promise);
    const request = controller.playOnRequest('a');
    controller[cancel]('a');
    gate.resolve(response(1024));
    await request;
    assert.equal(audio.playCalls, 0, cancel);
    assert.equal(created.length, 0, cancel);
    assert.equal(container.hidden, true, cancel);
  }
});

test('an empty request cannot absorb a valid request for a prepared pin', async () => {
  const { controller, audio, fetches } = playback();
  await controller.open('a');
  await Promise.all([controller.playOnRequest(' '), controller.playOnRequest('a')]);
  assert.deepEqual(fetches, ['a']);
  assert.equal(audio.playCalls, 1);
});

test('playOnRequest discards old responses even when the same pin reopens', async () => {
  const first = deferred();
  const next = deferred();
  const gates = [first, next];
  const { controller, audio, fetches, created } = playback(() => gates.shift().promise);
  const old = controller.playOnRequest('a');
  controller.close();
  const fresh = controller.playOnRequest('a');
  first.resolve(response(1024));
  await old;
  assert.equal(audio.playCalls, 0);
  assert.equal(created.length, 0);
  next.resolve(response(2048));
  await fresh;
  assert.deepEqual(fetches, ['a', 'a']);
  assert.equal(created[0].blob.size, 2048);
  assert.equal(audio.playCalls, 1);
});

test('open alone never plays, even after switching away from a pending request or reopening a cached pin', async () => {
  const gate = deferred();
  const { controller, audio } = playback(id => id === 'a' ? gate.promise : response(1024));
  const old = controller.playOnRequest('a');
  await controller.open('b');
  gate.resolve(response(1024));
  await old;
  assert.equal(audio.playCalls, 0);
  const cached = controller.playOnRequest('b');
  controller.close();
  await controller.open('b');
  await cached;
  assert.equal(audio.playCalls, 0);
  assert.equal(audio.src, 'blob:audio-1');
});

test('NotAllowedError keeps native controls and the same URL until manual playback starts', async () => {
  const { controller, audio, status, retry, revoked, fetches } = playback();
  audio.play = () => Promise.reject(new DOMException('blocked', 'NotAllowedError'));
  await controller.playOnRequest('a');
  assert.equal(status.textContent, '再生ボタンを押してください');
  assert.equal(audio.hidden, false);
  assert.equal(retry.hidden, true);
  assert.equal(audio.src, 'blob:audio-1');
  audio.emit('playing');
  assert.equal(status.textContent, '');
  assert.deepEqual(fetches, ['a']);
  assert.deepEqual(revoked, []);
});

test('network, malformed audio and oversized responses offer a single retry that fetches and plays', async () => {
  for (const failure of [
    () => Promise.reject(new Error('network')),
    () => ({ ...response(1024), mimeType: 'audio/wav' }),
    () => response(4 * 1024 * 1024 + 1)
  ]) {
    let fail = true;
    const { controller, audio, status, retry, fetches, created } =
      playback(() => fail ? failure() : response(1024));
    await controller.playOnRequest('a');
    assert.equal(audio.playCalls, 0);
    assert.equal(created.length, 0);
    assert.equal(status.textContent, '音声を再生できませんでした');
    assert.equal(retry.hidden, false);
    assert.equal(retry.disabled, false);
    assert.equal(audio.hidden, true);
    fail = false;
    const pending = controller.retry();
    assert.equal(retry.disabled, true);
    assert.equal(await pending, true);
    assert.equal(audio.playCalls, 1);
    assert.equal(audio.hidden, false);
    assert.equal(retry.hidden, true);
    assert.deepEqual(fetches, ['a', 'a']);
  }
});

test('unsupported playback drops the bad URL and allows one-click recovery', async () => {
  const { controller, audio, retry, revoked, fetches } = playback();
  const play = audio.play;
  audio.play = () => Promise.reject(new DOMException('bad clip', 'NotSupportedError'));
  await controller.playOnRequest('a');
  assert.equal(audio.src, '');
  assert.deepEqual(revoked, ['blob:audio-1']);
  assert.equal(retry.hidden, false);
  audio.play = play;
  await controller.retry();
  assert.deepEqual(fetches, ['a', 'a']);
  assert.equal(audio.playCalls, 1);
  assert.equal(audio.src, 'blob:audio-2');
  assert.equal(retry.hidden, true);
});

test('metadata errors before playback clear the cached source and retry the detail request', async () => {
  const { controller, audio, status, retry, revoked, fetches } = playback();
  await controller.open('a');
  controller.close();
  await controller.open('a');
  assert.equal(audio.playCalls, 0);
  assert.deepEqual(fetches, ['a']);
  audio.error = { code: 4 };
  audio.emit('error');
  assert.equal(audio.src, '');
  assert.equal(audio.hidden, true);
  assert.equal(status.textContent, '音声を再生できませんでした');
  assert.equal(retry.hidden, false);
  assert.deepEqual(revoked, ['blob:audio-1']);
  audio.error = null;
  await controller.retry();
  assert.deepEqual(fetches, ['a', 'a']);
  assert.equal(audio.src, 'blob:audio-2');
  assert.equal(audio.playCalls, 1);
  assert.equal(retry.hidden, true);
});

test('late media errors cannot clear a different pin or a reopened copy of the same URL', async () => {
  for (const next of ['b', 'a']) {
    const { controller, audio, status, retry, revoked } = playback();
    await controller.open('a');
    const [lateError] = audio.listeners('error');
    assert.equal(typeof lateError, 'function');
    controller.close();
    assert.equal(audio.listeners('error').length, 0);
    await controller.open(next);
    const url = audio.src;
    audio.error = { code: 3 };
    lateError();
    audio.currentSrc = 'blob:old';
    audio.emit('error');
    audio.currentSrc = url;
    audio.error = null;
    audio.emit('error');
    assert.equal(audio.src, url);
    assert.equal(status.textContent, '');
    assert.equal(retry.hidden, true);
    assert.deepEqual(revoked, []);
    controller.destroy();
    assert.equal(audio.listeners('error').length, 0);
  }
});

test('media decode errors after starting playback release the URL and expose retry', async () => {
  const { controller, audio, retry, revoked } = playback();
  await controller.playOnRequest('a');
  audio.emit('playing');
  audio.error = { code: 3 };
  audio.emit('error');
  assert.equal(audio.src, '');
  assert.deepEqual(revoked, ['blob:audio-1']);
  assert.equal(retry.hidden, false);
});

test('a failed clip cannot leave a manual playback prompt on screen', async () => {
  const { controller, audio, status, retry } = playback();
  audio.play = () => {
    audio.error = { code: 4 };
    return Promise.reject(new DOMException('blocked', 'NotAllowedError'));
  };
  await controller.playOnRequest('a');
  assert.equal(retry.hidden, false);
  assert.equal(status.textContent, '音声を再生できませんでした');
  assert.equal(audio.src, '');
});

test('an interrupted play from the native pause control does not discard a usable clip', async () => {
  const { controller, audio, status, retry, revoked } = playback();
  audio.play = () => Promise.reject(new DOMException('paused', 'AbortError'));
  await controller.playOnRequest('a');
  assert.equal(audio.hidden, false);
  assert.equal(status.textContent, '');
  assert.equal(retry.hidden, true);
  assert.deepEqual(revoked, []);
});

test('a stale play rejection cannot replace the next pin or the same reopened pin with an error', async () => {
  for (const next of ['b', 'a']) {
    const { controller, audio, status, retry, revoked } = playback();
    const playing = deferred();
    const started = deferred();
    audio.play = () => { started.resolve(); return playing.promise; };
    const old = controller.playOnRequest('a');
    await started.promise;
    controller.close();
    await controller.open(next);
    const url = audio.src;
    playing.reject(new DOMException('stale', next === 'b' ? 'NotAllowedError' : 'NotSupportedError'));
    await old;
    assert.equal(status.textContent, '');
    assert.equal(retry.hidden, true);
    assert.equal(audio.src, url);
    assert.deepEqual(revoked, []);
  }
});

test('player fragment exposes the native accessible playback UI without a download action', () => {
  const html = playerHtml();
  assert.equal((html.match(/<audio\s+id="pin-audio-runtime"/g) || []).length, 1);
  assert.match(html, /<audio\s+id="pin-audio-runtime"[^>]*\bcontrols\b/);
  assert.match(html, /<audio\s+id="pin-audio-runtime"[^>]*\bcontrolsList="nodownload"/);
  assert.match(html, /<audio\s+id="pin-audio-runtime"[^>]*\bpreload="metadata"/);
  assert.doesNotMatch(html, /id="pin-audio-player-toggle"/);
  assert.match(html, /aria-live="polite"/);
  const messages = require('./shared-i18n-harness')();
  for (const [id, text] of [['common.audio.loading', '音声を準備中…'], ['common.audio.failed', '音声を再生できませんでした'], ['common.retry', '再試行']]) {
    assert.ok(html.includes(id));
    assert.equal(messages.t(id), text);
  }
});

test('shared renderer projects hidden loading ready and retry states to the native audio element', () => {
  const { api } = loadPlayer();
  const elements = {
    container: createElement(), statusElement: createElement(),
    audioElement: createElement(), retryButton: createElement()
  };
  const render = api.createRenderer(elements);

  render({ status: 'loading' });
  assert.equal(elements.container.hidden, false);
  assert.equal(elements.statusElement.textContent, '音声を準備中…');
  assert.equal(elements.audioElement.hidden, true);

  render({ status: 'ready' });
  assert.equal(elements.statusElement.textContent, '');
  assert.equal(elements.audioElement.hidden, false);
  assert.equal(elements.retryButton.hidden, true);

  render({ status: 'error' });
  assert.equal(elements.statusElement.textContent, '音声を再生できませんでした');
  assert.equal(elements.audioElement.hidden, true);
  assert.equal(elements.retryButton.hidden, false);
  assert.equal(elements.retryButton.textContent, '再試行');

  render({ status: 'hidden' });
  assert.equal(elements.container.hidden, true);
});

test('player coalesces same-pin fetches and rejects switched closed and retried stale responses', async () => {
  const { api, created } = loadPlayer();
  const audio = createAudioElement();
  const views = [];
  const gates = new Map();
  const fetches = [];
  function fetchAudio(pinId) {
    fetches.push(pinId);
    const gate = deferred();
    if (!gates.has(pinId)) gates.set(pinId, []);
    gates.get(pinId).push(gate);
    return gate.promise;
  }
  const controller = api.create({
    audioElement: audio,
    fetchAudio,
    renderState(view) { views.push(JSON.parse(JSON.stringify(view))); }
  });
  assert.deepEqual(fetches, [], 'construction must not fetch audio');

  const firstA = controller.open('pin-a');
  const secondA = controller.open('pin-a');
  assert.equal(secondA, firstA, 'same-pin in-flight work must share one Promise');
  assert.deepEqual(fetches, ['pin-a']);

  const firstB = controller.open('pin-b');
  gates.get('pin-a')[0].resolve(response());
  assert.equal(await firstA, false);
  assert.equal(created.length, 0, 'a switched stale response must not allocate an Object URL');
  gates.get('pin-b')[0].resolve(response());
  assert.equal(await firstB, true);
  assert.equal(views.at(-1).status, 'ready');
  assert.equal(views.at(-1).pinId, 'pin-b');

  const closed = controller.open('pin-closed');
  controller.close();
  gates.get('pin-closed')[0].resolve(response());
  assert.equal(await closed, false);
  assert.equal(views.at(-1).status, 'hidden');

  const oldRetry = controller.open('pin-retry');
  const freshRetry = controller.retry();
  assert.deepEqual(fetches.slice(-2), ['pin-retry', 'pin-retry']);
  gates.get('pin-retry')[0].resolve(response());
  assert.equal(await oldRetry, false);
  gates.get('pin-retry')[1].resolve(response());
  assert.equal(await freshRetry, true);
  assert.equal(views.at(-1).pinId, 'pin-retry');
});

test('Object URL cache is true three-entry LRU and destroy revokes every retained URL', async () => {
  const { api, revoked } = loadPlayer();
  const fetches = [];
  const controller = api.create({
    audioElement: createAudioElement(),
    fetchAudio(pinId) { fetches.push(pinId); return Promise.resolve(response(4 * 1024 * 1024)); },
    renderState() {}
  });

  await controller.open('a');
  await controller.open('b');
  await controller.open('c');
  await controller.open('a');
  await controller.open('d');

  assert.deepEqual(fetches, ['a', 'b', 'c', 'd'], 'cache hit must avoid a second fetch');
  assert.deepEqual(revoked, ['blob:audio-2'], 'touching a makes b the oldest entry');
  controller.destroy();
  assert.deepEqual(new Set(revoked), new Set([
    'blob:audio-1', 'blob:audio-2', 'blob:audio-3', 'blob:audio-4'
  ]));
});

test('invalidating a changed pin revokes its cache and forces a fresh fetch', async () => {
  const { api, revoked } = loadPlayer();
  let fetchCount = 0;
  const controller = api.create({
    audioElement: createAudioElement(),
    fetchAudio() { fetchCount += 1; return Promise.resolve(response()); },
    renderState() {}
  });

  await controller.open('changed-pin');
  controller.close();
  assert.equal(controller.invalidate('changed-pin'), true);
  assert.deepEqual(revoked, ['blob:audio-1']);
  await controller.open('changed-pin');
  assert.equal(fetchCount, 2);
});

test('a mismatched decoded length fails closed without allocating an Object URL', async () => {
  const { api, created } = loadPlayer();
  const views = [];
  const controller = api.create({
    audioElement: createAudioElement(),
    fetchAudio() {
      return Promise.resolve({
        ok: true,
        mimeType: 'audio/mpeg',
        byteLength: 1024 * 1024,
        base64: Buffer.alloc(1024 * 1024 - 1).toString('base64')
      });
    },
    renderState(view) { views.push(JSON.parse(JSON.stringify(view))); }
  });

  assert.equal(await controller.open('corrupt-pin'), false);
  assert.equal(created.length, 0);
  assert.equal(views.at(-1).status, 'error');
});

test('player accepts a 1 KiB short clip response and rejects anything smaller', async () => {
  const { api, created } = loadPlayer();
  const controller = api.create({
    audioElement: createAudioElement(),
    fetchAudio(pinId) {
      return Promise.resolve(response(pinId === 'short-valid' ? 1024 : 1023));
    },
    renderState() {}
  });

  assert.equal(await controller.open('short-valid'), true);
  assert.equal(created.length, 1);
  assert.equal(await controller.open('too-small'), false);
  assert.equal(created.length, 1);
});

test('player stops native playback on pin switch close and pagehide', async () => {
  const loaded = loadPlayer();
  const audio = createAudioElement();
  const controller = loaded.api.create({
    audioElement: audio,
    fetchAudio() { return Promise.resolve(response()); },
    renderState() {}
  });

  await controller.open('a');
  await audio.play();
  audio.currentTime = 8;
  await controller.open('b');
  assert.equal(audio.currentTime, 0);

  audio.currentTime = 4;
  controller.close();
  assert.equal(audio.currentTime, 0);

  await controller.open('c');
  loaded.emitPagehide();
  assert.equal(audio.src, '');
  assert.equal(audio.pauseCalls >= 3, true);
  assert.equal(loaded.revoked.length, 3);
  assert.equal(await controller.open('after-destroy'), false);
});
