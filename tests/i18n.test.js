const assert = require('node:assert/strict');
const fs = require('node:fs');
const test = require('node:test');
const vm = require('node:vm');

test('isolated page tests use the same audience and fallback as generated pages', () => {
  const { indexLanguage } = require('./index-language');
  const importLanguage = require('./import-i18n-harness');
  const shared = require('./shared-i18n-harness')();
  const edit = indexLanguage('ja').DtpI18n;
  assert.equal(edit.t('common.audio.failed'), '音声を再生できませんでした');
  assert.equal(edit.t('shared.loadingPhoto'), 'shared.loadingPhoto');
  assert.equal(shared.t('shared.loadingPhoto'), '写真を読み込み中...');
  assert.equal(shared.t('edit.startPlacement'), 'edit.startPlacement');
  assert.equal(importLanguage('ja').t('edit.startPlacement'), '配置開始');
  assert.equal(importLanguage('none').pack, null);
  assert.equal(importLanguage('none').t('audio.play'), 'Play audio');
});

function server(pack) {
  const api = {};
  if (pack === 'official') vm.runInNewContext(fs.readFileSync('Ja.js', 'utf8'), api);
  else if (pack) api.dtpLanguagePack_ = pack;
  vm.runInNewContext(fs.readFileSync('Code.js', 'utf8'), api);
  assert.equal(typeof api.getMessages_, 'function');
  return api;
}

function client(api, localStorage, document = { documentElement: {}, querySelectorAll: () => [] }) {
  const window = { localStorage };
  vm.runInNewContext(fs.readFileSync('src/client/i18n.js', 'utf8'), { window, document });
  const i18n = window.DtpI18n;
  i18n.init(JSON.parse(api.getI18nJson_('edit')));
  return i18n;
}

const partial = () => ({ language: 'ja', label: '日本語', messages: [['audio.play', '音声を再生']] });
const saved = code => ({ getItem: key => key === 'dtp.language' ? code : null });

test('Code.js alone serves English even after removing a previously selected pack', () => {
  const api = server();
  assert.equal(api.translate_('audio.play', {}, 'ja'), 'Play audio');
  assert.equal(api.getMessages_('view', 'ja')['common.retry'], 'Retry');
  const ui = client(api, saved('ja'));
  assert.equal(ui.language, 'en');
  assert.equal(ui.pack, null);
  ui.setLanguage('ja');
  assert.equal(ui.t('audio.play'), 'Play audio');
  for (const id of ['missing.id', 'constructor', '__proto__']) {
    assert.equal(api.translate_(id), id);
    assert.equal(ui.t(id), id);
  }
});

test('a one-entry external pack falls back to English for missing IDs only', () => {
  const api = server(partial);
  assert.equal(api.translate_('audio.play', {}, 'ja'), '音声を再生');
  assert.equal(api.translate_('audio.play', {}, 'de'), 'Play audio');
  assert.equal(api.getMessages_('shared', 'ja')['common.retry'], 'Retry');
  const ui = client(api, saved('ja'));
  assert.equal(ui.t('audio.play'), '音声を再生');
  assert.equal(ui.t('pins.count', { count: 1 }), '1 pin');
  assert.equal(ui.t('pins.count', { count: 2 }), '2 pins');
});

test('invalid metadata, messages or exceptions disable the entire pack', () => {
  for (const pack of [
    () => { throw new Error('fixture'); }, () => null, () => ({}), () => Object.assign([], partial()),
    () => ({ ...partial(), language: 'en' }), () => ({ ...partial(), language: 'ja!' }),
    () => ({ ...partial(), label: ' ' }), () => ({ ...partial(), messages: {} }),
    ...[null, ['common.retry'], ['unknown.id', 'A'], ['audio.play', 'B'],
      ['common.retry', ' '], ['common.retry', '{extra}'], ['pins.count', '{number}'],
      ['pins.count', '{count}{count}'], ['pins.count', { one: '{count}', other: 'many' }],
      ['pins.count', Object.assign([], { one: '{count}', other: '{count}' })]
    ].map(row => () => ({ ...partial(), messages: [...partial().messages, row] }))
  ]) {
    const api = server(pack);
    assert.equal(api.translate_('audio.play', {}, 'ja'), 'Play audio');
    assert.equal(JSON.parse(api.getI18nJson_('shared')).pack, null);
  }
});

test('the official pack preserves 0/1/2 counts and switching stores only the code', () => {
  const api = server('official');
  const writes = [];
  const ui = client(api, { setItem: (...args) => writes.push(args), getItem: () => null });
  assert.equal(ui.language, 'en');
  assert.equal(ui.pack.label, '日本語');
  for (const [code, want] of [['en', ['0 pins', '1 pin', '2 pins']], ['ja', ['ピン0件', 'ピン1件', 'ピン2件']]]) {
    ui.setLanguage(code);
    for (const [count, text] of want.entries()) {
      assert.equal(api.translate_('pins.count', { count }, code), text);
      assert.equal(ui.t('pins.count', { count }), text);
    }
  }
  assert.deepEqual(writes, [['dtp.language', 'en'], ['dtp.language', 'ja']]);
  assert.equal(ui.t('audio.play'), '音声を再生');
  assert.equal(client(api, saved('invalid')).language, 'en');
});

test('blocked storage permits a temporary choice and parameters are inserted once', () => {
  const api = server('official');
  const deny = () => { throw new Error('blocked'); };
  const ui = client(api, { getItem: deny, setItem: deny });
  assert.equal(ui.language, 'en');
  ui.setLanguage('ja');
  const params = { count: '$&{next}', next: 'unexpected' };
  assert.equal(ui.t('pins.count', params), 'ピン$&{next}件');
  assert.equal(api.translate_('pins.count', params, 'ja'), 'ピン$&{next}件');
});

test('script-safe JSON and leaf labels preserve nested controls and ignore unsafe attributes', () => {
  const literal = '</script><img onerror=fixture>\u2028&$1';
  const api = server(() => ({ language: 'fr', label: literal, messages: [['audio.play', literal]] }));
  assert.doesNotMatch(api.getI18nJson_('view'), /[<>&\u2028\u2029]/);
  const attributes = {};
  const label = { childElementCount: 0, dataset: { i18n: 'audio.play' } };
  const button = {
    childElementCount: 2, textContent: 'keep', value: 'draft',
    dataset: { i18n: 'audio.play', i18nTitle: 'audio.play', i18nAriaLabel: 'audio.play',
      i18nPlaceholder: 'audio.play', i18nHref: 'audio.play', i18nOnclick: 'audio.play' },
    setAttribute: (key, value) => { attributes[key] = value; },
    querySelectorAll: () => [label]
  };
  const document = { documentElement: {}, querySelectorAll: () => [button, label] };
  const ui = client(api, saved('fr'), document);
  ui.apply(button);
  assert.equal(document.documentElement.lang, 'fr');
  assert.equal(label.textContent, literal);
  assert.deepEqual(attributes, { title: literal, 'aria-label': literal, placeholder: literal });
  assert.equal(button.textContent, 'keep');
  assert.equal(button.value, 'draft');
  ui.setLanguage('en');
  assert.equal(label.textContent, 'Play audio');
  assert.equal(document.documentElement.lang, 'en');
});
