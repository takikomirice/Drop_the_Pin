const { labelsIn, vm, markup } = require('./index-language').indexLanguage('ja');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');

const root = path.resolve(__dirname, '..');
const indexHtml = markup(fs.readFileSync(path.join(root, 'index.html'), 'utf8'));
const sharedHtml = fs.readFileSync(path.join(root, 'shared.html'), 'utf8');

function assertIncludes(source, needle, message) {
  assert.ok(source.includes(needle), message || `Expected source to include ${needle}`);
}

function sourceFunctionBody(source, name) {
  const index = source.indexOf(`function ${name}`);
  assert.notEqual(index, -1, `Expected function ${name} to exist`);
  const openIndex = source.indexOf('{', index);
  assert.notEqual(openIndex, -1, `Expected function ${name} to have a body`);
  let depth = 0;
  for (let i = openIndex; i < source.length; i += 1) {
    const char = source[i];
    if (char === '{') depth += 1;
    if (char === '}') depth -= 1;
    if (depth === 0) return source.slice(openIndex + 1, i);
  }
  assert.fail(`Could not parse function ${name}`);
}

test('index reads the injected edit token and exposes withEditToken', () => {
  assertIncludes(indexHtml, "const editToken = String(window.__EDIT_TOKEN__ || '');");
  assertIncludes(indexHtml, 'const hasEditToken = !!editToken;');

  const body = sourceFunctionBody(indexHtml, 'withEditToken');
  assertIncludes(body, 'Object.assign({}, payload || {})');
  assertIncludes(body, 'next.__editToken = editToken;');
  assertIncludes(body, 'return next;');
});

test('canEdit and edit mode entry require an edit token', () => {
  const canEditBody = sourceFunctionBody(indexHtml, 'canEdit');
  assertIncludes(canEditBody, 'hasEditToken');
  assertIncludes(canEditBody, 'state.editMode === true');
  assertIncludes(canEditBody, 'state.shareMode !== true');

  const setEditModeBody = sourceFunctionBody(indexHtml, 'setEditMode');
  assertIncludes(setEditModeBody, 'if (next && !hasEditToken)');
  assertIncludes(setEditModeBody, 'showEditAccessNotice();');
  assertIncludes(setEditModeBody, 'return;');
});

test('readonly and invalid edit URL guidance exists without exposing editKey', () => {
  assertIncludes(indexHtml, 'id="readonly-banner"');
  assertIncludes(labelsIn(indexHtml), '閲覧専用　編集するにはconfigシートの EDIT_URL から開いてください');
  assertIncludes(labelsIn(indexHtml), '編集URLとして開かれていますが、編集キーが確認できません。configシートの EDIT_KEY とURLの editKey を確認してください。');
  assertIncludes(indexHtml, 'function isEditUrlRequested()');
  assert.equal(indexHtml.includes('editKey='), false);
});

test('edit-only controls are hidden unless an edit token is available', () => {
  [
    'body:not(.has-edit-token) #edit-toggle',
    'body:not(.has-edit-token) #settings-toggle',
    'body:not(.has-edit-token) #share-open-btn',
    'body:not(.has-edit-token) #pin-add-btn',
    'body:not(.has-edit-token) #bulk-action-bar',
    'body:not(.has-edit-token) #route-add-btn',
    'body:not(.has-edit-token) #pin-detail-drive',
    'body:not(.has-edit-token) #pin-detail-route-add',
    'body:not(.has-edit-token) #multi-photo-button',
    'body:not(.edit-mode) #multi-photo-button'
  ].forEach((needle) => assertIncludes(indexHtml, needle));
  assertIncludes(indexHtml, "document.body.classList.toggle('has-edit-token', hasEditToken);");
});

test('initial data loading blocks edit entry and canEdit until the snapshot settles', () => {
  const canEdit = vm.runInNewContext(
    `(function() {${sourceFunctionBody(indexHtml, 'canEdit')}})`,
    { hasEditToken: true, state: { initializing: true, editMode: true, shareMode: false } }
  );
  assert.equal(canEdit(), false);

  const notices = [];
  const state = { initializing: true, editMode: false, shareMode: false };
  const setEditMode = vm.runInNewContext(
    `(function(next) {${sourceFunctionBody(indexHtml, 'setEditMode')}})`,
    {
      state,
      hasEditToken: true,
      showHint(message) { notices.push(message); },
      isProductionImportBusy: () => false,
      isInputPresetManagerBusy: () => false
    }
  );
  assert.doesNotThrow(() => setEditMode(true));
  assert.equal(state.editMode, false);
  assert.match(notices.at(-1), /読み込|初期/);
});

test('beforeunload protection is registered before initialization awaits external data', () => {
  const body = sourceFunctionBody(indexHtml, 'initializeApp');
  const listenerIndex = body.indexOf("window.addEventListener('beforeunload'");
  const firstAwaitIndex = body.indexOf('await Promise.all(');
  assert.notEqual(listenerIndex, -1);
  assert.notEqual(firstAwaitIndex, -1);
  assert.ok(listenerIndex < firstAwaitIndex);
  assert.match(indexHtml, /initializing:\s*true/);
  assert.match(body, /state\.initializing\s*=\s*false/);
});

test('multi-photo launch and edit-mode exit have all production-import runtime guards', () => {
  const launchBody = sourceFunctionBody(indexHtml, 'handleMultiPhotoButtonClick');
  assertIncludes(launchBody, 'canStartMultiPhotoImport()');
  const setEditModeBody = sourceFunctionBody(indexHtml, 'setEditMode');
  assertIncludes(labelsIn(setEditModeBody), '完了またはキャンセル');
  assertIncludes(setEditModeBody, 'isProductionImportBusy()');
  assertIncludes(labelsIn(setEditModeBody), '進行中の取込');
});

test('viewer playback credentials stay in memory and out of the shared page', () => {
  assertIncludes(indexHtml, "window.__VIEWER_AUDIO_TOKEN__ = <?!= JSON.stringify(viewerAudioToken || '') ?>;");
  assert.equal(indexHtml.match(/__VIEWER_AUDIO_TOKEN__/g).length, 2);
  assert.doesNotMatch(sharedHtml, /__VIEWER_AUDIO_TOKEN__|viewerAudioToken|getViewerPinAudioData/);
});

test('shared view remains read-only and independent from edit token injection', () => {
  assertIncludes(sharedHtml, 'data-i18n="shared.permissions"');
  const pageLanguage = require('./shared-i18n-harness');
  assert.equal(pageLanguage('shared', 'ja').t('shared.permissions'), 'ピンの追加・編集・削除はできません。');
  assert.equal(pageLanguage('shared', 'en').t('shared.permissions'), 'You cannot add, edit or delete pins.');
  assert.doesNotMatch(sharedHtml, /Sortable|draggable\s*=\s*["']?true|pin-add-btn|route-edit-overlay|edit-toggle/);
  const calls = Array.from(sharedHtml.matchAll(/\bwithGAS\s*\(\s*['"]([^'"]+)['"]/g), match => match[1]);
  assert.deepEqual(calls.sort(), ['getSharedPinAudioData', 'getSharedRoadRouteCache', 'getSharedViewData']);
  assert.equal(sharedHtml.match(/\bwithGAS\s*\(/g).length, calls.length + 1, 'one definition and only literal calls');
  assertIncludes(sharedHtml, "withGAS('getSharedViewData', state.token)");
  assert.equal(sharedHtml.includes('__EDIT_TOKEN__'), false);
  assert.equal(sharedHtml.includes('withEditToken'), false);
});
