const assert = require('node:assert/strict');
const { execFileSync, spawnSync } = require('node:child_process');
const { createHash } = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.resolve(__dirname, '..');
const script = 'scripts/build-app.js';
const files = ['Code.js', 'Ja.js', 'index.html', 'shared.html', 'style.html'];
const lf = text => text.replaceAll('\r\n', '\n');
const read = (dir, file) => fs.readFileSync(path.join(dir, file), 'utf8');
const sha = text => createHash('sha256').update(text).digest('hex');

test('buildApp reproduces every byte and the original order after LF normalization', () => {
  assert.ok(fs.existsSync(path.join(root, script)), 'missing app builder');
  const { buildApp } = require('../scripts/build-app');
  const built = buildApp();
  assert.deepEqual(Object.keys(built).sort(), files);
  for (const file of files) {
    assert.equal(sha(built[file]), sha(lf(read(root, file))), file);
    assert.ok(!built[file].includes('@dtp'), file);
  }
});

function fixture(t) {
  // Keep the parent's installed packages available via Node resolution.
  const dir = fs.mkdtempSync(path.join(__dirname, '.tmp-build-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  for (const file of [script, 'scripts/sync-audio-vendor.js', 'scripts/sync-map-experience.js', 'src']) {
    fs.cpSync(path.join(root, file), path.join(dir, file), { recursive: true });
  }
  return dir;
}

function run(dir, args = [], expected = 0) {
  const result = spawnSync(process.execPath, [script, ...args], { cwd: dir, encoding: 'utf8' });
  assert.equal(result.status, expected, result.stderr);
  return result.stderr;
}

function snapshot(dir) {
  return fs.readdirSync(dir, { recursive: true }).map(name => {
    const stat = fs.statSync(path.join(dir, name), { bigint: true });
    return [name, stat.mtimeNs, stat.size];
  });
}

test('dictionary order is deterministic and only the requested audience receives each message', t => {
  const dir = fixture(t);
  const groups = ['common', 'edit', 'shared', 'import', 'server'];
  for (const group of groups) {
    for (const lang of ['en', 'ja']) {
      const file = 'src/i18n/' + group + '.' + lang + '.json';
      const entries = JSON.parse(read(dir, file));
      entries.push([group + '.fixture', lang + ' ' + group]);
      if (group === 'common') entries.push(['view.fixture', lang + ' view']);
      fs.writeFileSync(path.join(dir, file), JSON.stringify(entries));
    }
  }
  run(dir);
  const code = read(dir, 'Code.js');
  const pack = read(dir, 'Ja.js');
  for (const group of [...groups, 'view']) {
    assert.ok(!code.includes('"ja ' + group + '"'));
    assert.ok(!pack.includes('"en ' + group + '"'));
  }
  const api = {};
  vm.runInNewContext(code, api);
  vm.runInNewContext(pack, api);
  const ordered = api.dtpLanguagePack_().messages.map(([id]) => id).filter(id => id.endsWith('.fixture'));
  assert.deepEqual([...ordered], ['common.fixture', 'view.fixture', 'edit.fixture', 'shared.fixture',
    'import.fixture', 'server.fixture']);
  assert.equal(api.translate_('server.fixture', {}, 'ja'), 'ja server');
  for (const [scope, allowed] of [
    ['edit', ['common', 'view', 'edit', 'import']], ['view', ['common', 'view']], ['shared', ['common', 'shared']]
  ]) {
    const bundle = JSON.parse(api.getI18nJson_(scope));
    for (const group of [...groups, 'view']) {
      const id = group + '.fixture';
      for (const lang of ['en', 'ja']) {
        const want = allowed.includes(group) ? lang + ' ' + group : undefined;
        assert.equal(api.getMessages_(scope, lang)[id], want);
        assert.equal((lang === 'en' ? bundle.en : bundle.pack.messages)[id], want);
      }
    }
  }
  assert.throws(() => api.getI18nJson_('server'), /scope/i);
});

test('media and route translations reach only the pages that use them', t => {
  const dir = fixture(t);
  const groups = {
    shared: ['common.map.fixture', 'common.audio.fixture', 'edit.audio.fixture', 'shared.fixture'],
    import: ['view.route.fixture', 'import.fixture']
  };
  for (const [group, keys] of Object.entries(groups)) {
    for (const lang of ['en', 'ja']) {
      const file = 'src/i18n/' + group + '.' + lang + '.json';
      const rows = JSON.parse(read(dir, file));
      fs.writeFileSync(path.join(dir, file), JSON.stringify(rows.concat(keys.map(key => [key, lang]))));
    }
  }
  const built = require(path.join(dir, script)).buildApp();
  const api = {};
  vm.runInNewContext(built['Code.js'], api);
  vm.runInNewContext(built['Ja.js'], api);
  for (const [scope, prefixes] of [
    ['edit', ['common', 'edit', 'view', 'import']], ['view', ['common', 'view']], ['shared', ['common', 'shared']]
  ]) {
    const { en, pack } = JSON.parse(api.getI18nJson_(scope));
    for (const key of Object.values(groups).flat()) {
      const visible = prefixes.includes(key.split('.')[0]);
      assert.equal(en[key], visible ? 'en' : undefined, scope + ' ' + key);
      assert.equal(pack.messages[key], visible ? 'ja' : undefined, scope + ' ' + key);
    }
  }
});

test('official dictionaries reject duplicates, missing or extra IDs, empty values and variable mismatches', t => {
  const dir = fixture(t);
  const { buildApp } = require(path.join(dir, script));
  const common = 'src/i18n/common.';
  const count = ['pins.count', { one: '{count} pin', other: '{count} pins' }];
  for (const [en, ja] of [
    [[count, count], [['pins.count', '{count}']]],
    [[count], [['pins.count', '{count}'], ['pins.count', '{count}']]],
    [[count], []], [[], [['extra.id', 'extra']]],
    [[['bad.id', '  ']], [['bad.id', 'text']]],
    [[count], [['pins.count', '']]],
    [[count], [['pins.count', '{number}']]],
    [[count], [['pins.count', '{count} {count}']]],
    [[['pins.count', { one: '{count}', other: 'pins' }]], [['pins.count', '{count}']]],
    [[['pins.count', { one: '{count}' }]], [['pins.count', '{count}']]],
    [[['pins.count', '{count']], [['pins.count', '{count']]]
  ]) {
    for (const [lang, rows] of [['en', en], ['ja', ja]]) {
      fs.writeFileSync(path.join(dir, common + lang + '.json'), JSON.stringify(rows));
    }
    assert.throws(() => buildApp(), /i18n|message|dictionary/i);
  }
  for (const lang of ['en', 'ja']) {
    for (const group of ['common', 'edit']) {
      fs.writeFileSync(path.join(dir, 'src/i18n/' + group + '.' + lang + '.json'), '[["repeat.id","A"]]');
    }
  }
  assert.throws(() => buildApp(), /duplicate/i);
});

test('check detects stale dictionaries and the builder preserves a hand-edited Ja.js', t => {
  const dir = fixture(t);
  run(dir);
  for (const [lang, file] of [['en', 'Code.js'], ['ja', 'Ja.js']]) {
    const source = 'src/i18n/common.' + lang + '.json';
    const entries = JSON.parse(read(dir, source));
    entries.find(([id]) => id === 'audio.play')[1] += ' $&';
    fs.writeFileSync(path.join(dir, source), JSON.stringify(entries));
    const before = snapshot(dir);
    assert.ok(run(dir, ['--check'], 1).includes(file));
    assert.deepEqual(snapshot(dir), before);
    run(dir);
    run(dir, ['--check']);
  }
  fs.appendFileSync(path.join(dir, 'Ja.js'), 'function broken(');
  const before = snapshot(dir);
  assert.match(run(dir, ['--check'], 1), /Ja\.js/);
  assert.match(run(dir, [], 1), /Ja\.js/);
  assert.deepEqual(snapshot(dir), before);
});

test('both pages require a single translator before audio and map initialization', t => {
  const dir = fixture(t);
  const { buildApp } = require(path.join(dir, script));
  const marker = '// @dtp i18n.js';
  for (const name of ['index.html', 'shared.html']) {
    const file = 'src/pages/' + name;
    const page = lf(read(dir, file));
    const slot = name === 'index.html' ? '// @dtp audio-loader.js' : '<!-- @dtp map-experience -->';
    assert.ok(/^\/\/ @dtp i18n\.js\n *DtpI18n\.init\(<\?!= i18nJson \?>\);/m.test(page), name);
    assert.ok(page.indexOf(marker) < page.indexOf(slot));
    const built = buildApp()[name];
    assert.equal(built.split(lf(read(dir, 'src/client/i18n.js')).trim()).length, 2);
    const missing = page.replace(marker, '');
    fs.writeFileSync(path.join(dir, file), missing);
    assert.throws(() => buildApp(), /marker/);
    fs.writeFileSync(path.join(dir, file), missing.replace(slot, slot + '\n' + marker));
    assert.throws(() => buildApp(), /marker/);
    fs.writeFileSync(path.join(dir, file), page.replace(marker, marker + '\n' + marker));
    assert.throws(() => buildApp(), /marker/);
    fs.writeFileSync(path.join(dir, file), page);
  }
});

test('clean build needs no distribution files, uses one player, and check never writes', t => {
  const dir = fixture(t);
  const player = 'src/client/audio-player.html';
  const probe = '<!-- identical player $& -->';
  const source = read(dir, player).replace('<style>', () => '<style>\n' + probe);
  fs.writeFileSync(path.join(dir, player), lf(source).replaceAll('\n', '\r\n'));
  const literal = '/* <?!= token ?> $& $$ $1 */';
  fs.appendFileSync(path.join(dir, 'src/map-experience.css'), literal);
  const before = snapshot(dir);
  assert.match(run(dir, ['--check'], 1), /index\.html/);
  assert.deepEqual(snapshot(dir), before);
  run(dir);
  for (const file of files) {
    assert.ok(!read(dir, file).includes('\r'), file);
    if (['index.html', 'shared.html'].includes(file)) assert.equal(read(dir, file).split(probe).length, 2, file);
  }
  assert.equal(read(dir, 'style.html').split(literal).length, 2);
  assert.ok(!read(dir, 'shared.html').includes(literal));
  assert.ok(!read(dir, 'index.html').includes(literal));
  for (const file of fs.readdirSync(path.join(root, 'vendor'))) {
    assert.equal(read(dir, 'vendor/' + file), read(root, 'vendor/' + file));
  }
  const after = snapshot(dir);
  run(dir, ['--check']);
  run(dir);
  assert.deepEqual(snapshot(dir), after);
  fs.appendFileSync(path.join(dir, 'style.html'), '<!-- manual -->');
  const manual = snapshot(dir);
  assert.match(run(dir, [], 1), /style\.html/);
  assert.deepEqual(snapshot(dir), manual);
  fs.appendFileSync(path.join(dir, 'vendor/mediabunny-LICENSE.txt'), 'changed');
  const stale = snapshot(dir);
  assert.match(run(dir, ['--check'], 1), /mediabunny-LICENSE/);
  assert.deepEqual(snapshot(dir), stale);
});

test('source edits work on a fresh checkout and successive builds, manual edits stop all writes', t => {
  const dir = fixture(t);
  const env = Object.fromEntries(Object.entries(process.env).filter(([key]) => !/^GIT_/i.test(key)));
  const git = (...args) => execFileSync('git', args, { cwd: dir, stdio: 'pipe', env });
  git('init', '--quiet');
  for (const file of files) fs.copyFileSync(path.join(root, file), path.join(dir, file));
  git('add', ...files);
  git('-c', 'user.name=Fixture', '-c', 'user.email=test@example.invalid', '-c', 'commit.gpgsign=false',
    '-c', 'core.hooksPath=disabled', 'commit', '-qm', 'checkout');
  for (const value of ['first', 'second']) {
    fs.appendFileSync(path.join(dir, 'src/server/main.js'), '// ' + value + '\r\n');
    run(dir);
    assert.ok(read(dir, 'Code.js').includes('// ' + value + '\n'));
  }
  fs.appendFileSync(path.join(dir, 'src/server/main.js'), '// third\n');
  fs.appendFileSync(path.join(dir, 'shared.html'), '<!-- manual -->');
  const before = snapshot(dir);
  assert.match(run(dir, [], 1), /shared\.html/);
  assert.deepEqual(snapshot(dir), before);
  assert.ok(read(dir, 'shared.html').endsWith('<!-- manual -->'));
});

test('missing, duplicate, misordered and unexpanded boundaries stop generation', t => {
  const dir = fixture(t);
  const { buildApp } = require(path.join(dir, script));
  const page = 'src/pages/index.html';
  const player = 'src/client/audio-player.html';
  const slot = '<!-- @dtp audio-player.html -->';
  const map = '<!-- @dtp map-experience -->';
  const start = '<template data-dtp-audio-player-boundary="start"></template>';
  const end = start.replace('start', 'end');
  const swap = (text, a, b) => text.replace(a, 'TEMP_SLOT').replace(b, a).replace('TEMP_SLOT', b);
  for (const [name, change] of [
    [page, text => text.replace('<?!= commonStyle ?>', '')],
    [page, text => text.replace('</head>', '<?!= commonStyle ?></head>')],
    ['src/pages/shared.html', text => swap(text, '<?!= commonStyle ?>', '<body>')],
    ['src/pages/style.html', text => text.replace('/* @dtp map-experience.css */', '')],
    [page, text => text.replace(slot, '')],
    [page, text => text.replace(slot, slot + '\n' + slot)],
    [page, text => swap(text, slot, map)],
    [page, text => text.replace('<? if (editToken) { ?>', '')],
    [page, text => text.replace('<? } ?>', '<script></script>\n  <? } ?>')],
    [page, text => '\n' + text],
    [page, text => text.replace('</head>', '<!-- MAP_EXPERIENCE_END -->\n</head>')],
    [page, text => text.replace('<!DOCTYPE html>', '\n<!DOCTYPE html>')],
    [player, text => text.replace(end, '')],
    [player, text => text.replace(start, start + start)],
    [player, text => swap(text, start, end)],
    [player, text => text + '<!-- @dtp stray -->\n'],
    ['src/client/pin-placement.js', text => text.replace('// @dtp bulk', '// @dtp menu')],
    ['src/server/pin-write.js', text => text + '// @dtp unknown\n'],
    ['src/server/tracks.js', () => '']
  ]) {
    const original = read(dir, name);
    const invalid = change(original);
    assert.ok(original !== invalid, name);
    fs.writeFileSync(path.join(dir, name), invalid);
    assert.throws(() => buildApp(), /boundary|marker|order|doctype|@dtp|empty/i, name);
    fs.writeFileSync(path.join(dir, name), original);
  }
});
test('journey readers, editor tools and playback have separate audiences',()=>{
  const built=require('../scripts/build-app').buildApp();
  assert.ok(built['Code.js'].includes('function saveJourney('));
  for(const file of ['index.html','shared.html']){
    const page=built[file];
    assert.ok(page.indexOf('const TrackGeometryCore')>=0 && page.indexOf('const TrackGeometryCore')<page.indexOf('const RoutePlayback'));
    for(const method of ['function downloadRoutePath(', 'function compareJourney(', 'function matchStops('])
      assert.equal(page.includes(method),file==='index.html',method);
  }
});
