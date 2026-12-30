const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.resolve(__dirname, '..');
const read = file => fs.readFileSync(path.join(root, file), 'utf8').replaceAll('\r\n', '\n');

// Dictionary parity, duplicates and placeholder signatures are exercised by build-app.test.js.
test('the source guard catches missing references, markup and untranslated text', () => {
  const ids = new Set(['common.retry']);
  for (const fragment of [
    "DtpI18n.t('typo.id')", 'data-i18n-aria-label="typo.name"',
    "const errors = { INVALID: 'import.unknown' };", "translate_('server.missing')",
    "button.title = '再試行';", '// 説明', 'const prefix = "import.unknown." + code;',
    "DtpI18n.t('common.retry', { error: error.message })"
  ]) {
    assert.throws(() => checkSource('fixture.js', fragment, ids), /fixture.js:1/);
  }
  assert.throws(() => checkSource('fixture.js', "DtpI18n.t('view.status.' + status)", ids), /view\.status\.on_hold/);
  assert.throws(() => checkSource('fixture.js', "const id = 'import.palette.' + color", ids), /import\.palette\.deep_orange/);
  assert.throws(() => checkSource('fixture.js', "const id = 'server.notes.' + name", ids), /server\.notes\.audioId/);
  assert.throws(() => checkSource('fixture.js', "return serverFailure_('UNKNOWN_CODE');", ids), /server\.error\.UNKNOWN_CODE/);
  assert.throws(() => checkSource('src/server/import-receipts.js', "return '権限';", ids), /untranslated Japanese/);
  assert.throws(() => checkMessage('sample', { one: 'One', other: '<img onerror=fixture>' }), /sample/);
  assert.doesNotThrow(() => checkSource('fixture.js', "DtpI18n.t('common.retry')", ids));
});

const japanese = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u;
const index = read('src/pages/index.html');

// Derive every suffix from the same finite lists as the controls, not from dictionary keys.
function values(name, property) {
  const body = index.match(new RegExp('const ' + name + ' = \\[([^\\]]+)\\]'))[1];
  const field = new RegExp((property ? property + ':\\s*' : '') + "'([\\w-]+)'", 'g');
  const options = Array.from(body.matchAll(field), match => match[1].replace('-', '_'));
  assert.ok(options.length, name);
  return options;
}
const suffixes = new Map([
  ['view.status.', [...values('PIN_STATUSES'), 'unset']],
  ['import.palette.', [...values('PIN_COLORS', 'csvName'), ...values('PIN_ICONS', 'id')]]
]);

function checkMessage(id, message) {
  for (const text of typeof message === 'string' ? [message] : Object.values(message)) {
    assert.doesNotMatch(text, /<\/?[a-z!]/i, id + ' must be plain text');
  }
}

function checkSource(file, source, ids) {
  // Legacy persisted values, provider error patterns, and original map credits.
  if (file === 'src/client/import-job.js' || file === 'src/server/main.js') {
    source = source.replace("const LEGACY_STATUSES = ['未対応', '対応中', '完了', '保留'];", '');
  }
  if (file === 'src/server/main.js') {
    source = source.replace("const LEGACY_CONFIG_HEADERS_ = ['設定項目', '値', '説明'];", '')
      .replace(/const LEGACY_CONFIG_DESCRIPTIONS_ = \{\n(?:  [A-Z_]+: '[^'\n]+',?\n){5}\};/, '\n'.repeat(6));
    source = source.replace(`const LEGACY_MAP_INFO_HEADERS = [
  'タイムスタンプ', 'タイトル', '説明',
  '緯度', '経度', 'ピンの色',
  'ファイルID', '画像URL', 'ID', '参考URL一覧',
  '状態', 'タグ', 'イベント時刻', '更新時刻', 'アイコン', '音声ID'
];`, '\n'.repeat(5));
  }
  if (file === 'src/server/media-drive.js') {
    source = source.replace("const MEDIA_GUIDE_NAMES_ = [MEDIA_DRIVE_NAMES.guide, 'ここに直接ファイルを入れてください.txt'];", '');
  }
  if (file === 'src/server/import-receipts.js') {
    // Drive can report the same failure in English or Japanese, independently of the UI.
    source = source.replace(/\/(?:access denied|quota|timeout|not found)\|[^/\n]+\/i\.test\((?:detail|message)\)/g, '');
  }
  if (file === 'src/server/i18n.js') {
    // Each concrete argument to this helper is checked at its call site below.
    source = source.replace("translate_('server.error.' + code, params)", '');
  }
  if (file === 'src/map-experience.js') {
    source = source.replace(/attribution:'<a href="https:\/\/maps\.gsi\.go\.jp\/development\/ichiran\.html"[^>]*>地理院タイル<\/a>（陰影起伏図(?:・全球版)?）'/g, '');
  }

  const errors = [];
  source.split('\n').forEach((line, i) => {
    const at = file + ':' + (i + 1);
    if (japanese.test(line)) errors.push(at + ' untranslated Japanese');
    const raw = line.match(/DtpI18n\.t\(['"]([\w.-]+)['"],\s*\{[^}]*\b(?:error|err)\.message\b/);
    if (raw) errors.push(at + ' raw exception in ' + raw[1]);
    for (const match of line.matchAll(/(?:serverFailure_\(|normalizeInputPresetMode_\([^)]*,\s*)['"]([\w-]+)['"]/g)) {
      const key = 'server.error.' + match[1];
      if (!ids.has(key)) errors.push(at + ' unknown ID ' + key);
    }
    // Include lookup tables, ternaries and callbacks as well as direct calls and attributes.
    const references = /(?:DtpI18n\.t\(\s*|translate_\(\s*|data-i18n(?:-aria-label|-title|-alt|-placeholder)?=|\.dataset\.i18n\s*=\s*)['"`]([\w.-]+)['"`]|['"`]((?:audio|pins|common|edit|shared|view|import|server)\.[\w.-]*)['"`]/g;
    for (const match of line.matchAll(references)) {
      const id = match[1] || match[2];
      const keys = suffixes.has(id) ? suffixes.get(id).map(value => id + value) : [id];
      for (const key of keys) if (!ids.has(key)) errors.push(at + ' unknown ID ' + key);
    }
  });
  if (errors.length) assert.fail(errors.join('\n'));
}

const server = vm.createContext({});
vm.runInContext(read('Code.js'), server);
suffixes.set('server.notes.', vm.runInContext('MAP_INFO_HEADERS', server));
const all = new Set(vm.runInContext('Object.keys(DTP_ENGLISH_)', server));
const edit = new Set(Object.keys(server.getMessages_('edit')));
const shared = new Set(Object.keys(server.getMessages_('shared')));

test('official messages are plain text and English needs no Japanese pack', () => {
  for (const file of fs.globSync('src/i18n/*.json', { cwd: root })) {
    for (const [id, message] of JSON.parse(read(file))) {
      checkMessage(file + ' ' + id, message);
      if (file.endsWith('.en.json')) assert.doesNotMatch(JSON.stringify(message), japanese, id);
    }
  }
});

for (const name of fs.globSync('src/**/*.{js,html,css}', { cwd: root })) {
  const file = name.replaceAll('\\', '/');
  test('source language and references in ' + file, () => {
    const source = read(file);
    const ids = file.startsWith('src/server/') ? all : file === 'src/pages/shared.html' ? shared : edit;
    checkSource(file, source, ids);
    if (file === 'src/map-experience.js' || file === 'src/client/audio-player.html') {
      checkSource(file, source, shared);
    }
  });
}
