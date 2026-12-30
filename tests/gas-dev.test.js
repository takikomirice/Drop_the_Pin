const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const micromatch = require('micromatch');
const { validateTarget, compareFiles, assertUnchanged, preparePush } = require('../scripts/gas-dev');

const manifest = '{"timeZone":"Asia/Tokyo","webapp":{"access":"MYSELF"}}';
const fourFiles = { 'Code.js': 'old code', 'index.html': 'old index', 'shared.html': 'old shared', 'appsscript.json': manifest };
const previous = { ...fourFiles, 'style.html': 'previous style' };
const current = { 'Code.js': 'new code', 'index.html': 'new index', 'shared.html': 'new shared', 'style.html': '<style>body{color:red}</style>', 'appsscript.json': manifest };
const local = { ...current, 'appsscript.json': '{"webapp":{"access":"ANYONE"}}', 'secret.json': 'private' };
const pack = 'function dtpLanguagePack_() { return { language: "ja", label: "日本語", messages: {} }; }';
const packed = { ...current, 'Ja.js': pack };

test('rejects a clasp project pointing at another script or source directory', () => {
  assert.throws(() => validateTarget({ scriptId: 'other', rootDir: '.' }, { scriptId: 'target' }), /scriptId/);
  assert.throws(() => validateTarget({ scriptId: 'target', rootDir: 'elsewhere' }, { scriptId: 'target' }), /rootDir/);
  assert.throws(() => validateTarget({ scriptId: 'target', rootDir: '.', srcDir: 'elsewhere' }, { scriptId: 'target' }), /rootDir/);
  assert.doesNotThrow(() => validateTarget({ scriptId: 'target', rootDir: '.' }, { scriptId: 'target' }));
});

test('comparison ignores line endings but detects changed, added and removed files', () => {
  assert.deepEqual(compareFiles({ 'Code.js': 'a\r\n', 'old.html': 'x' }, { 'Code.js': 'a\n', 'new.html': 'x' }), ['new.html', 'old.html']);
  assert.deepEqual(compareFiles({ 'Code.js': 'a' }, { 'Code.js': 'b' }), ['Code.js']);
});

test('a changed remote blocks push even if only one file changed', () => {
  assert.throws(() => assertUnchanged({ 'Code.js': 'old' }, { 'Code.js': 'new' }), /Remote changed/);
  assert.doesNotThrow(() => assertUnchanged({ 'Code.js': 'same' }, { 'Code.js': 'same' }));
});

test('push keeps the remote manifest and excludes local tooling', () => {
  assert.deepEqual(preparePush(local, { ...current, 'Code.js': 'previous' }), current);
  assert.throws(() => preparePush(local, { ...current, 'extra.gs': 'keep me' }), /Unexpected remote files/);
  assert.throws(() => preparePush({ ...local, 'index.html': '' }, current), /Missing local source/);
});

test('no mode can add or remove style from a four-file project', () => {
  assert.throws(() => preparePush(local, fourFiles), /Unexpected remote files/);
  assert.throws(() => preparePush(fourFiles, current), /style.html/);
  assert.throws(() => preparePush(local, fourFiles, 'migrate'), /mode/);
  assert.throws(() => preparePush(fourFiles, current, 'restore'), /mode/);
  assert.throws(() => preparePush(fourFiles, current, 'rollback'), /backup/);
});

test('missing, blank or extra files cannot pass any transition', () => {
  for (const [mode, sources, remote] of [['normal', local, current], ['rollback', previous, current]]) {
    for (const name of Object.keys(remote)) {
      const missing = { ...remote };
      delete missing[name];
      assert.throws(() => preparePush(sources, missing, mode), /Unexpected remote files/);
      assert.throws(() => preparePush(sources, { ...remote, [name]: ' \r\n ' }, mode), /Missing/);
    }
    for (const name of Object.keys(current)) {
      if (name !== 'appsscript.json' || mode === 'rollback') {
        assert.throws(() => preparePush({ ...sources, [name]: '  \t' }, remote, mode), /Missing/);
      }
    }
    assert.throws(() => preparePush(sources, { ...remote, 'extra.html': 'another editor' }, mode), /Unexpected remote files/);
    assert.throws(() => preparePush(sources, { ...remote, 'appsscript.json': local['appsscript.json'] }, mode), /MYSELF/);
  }
  assert.throws(() => preparePush({ ...previous, 'other.js': 'extra' }, current, 'rollback'), /backup/);
  assert.throws(() => preparePush({ ...previous, 'appsscript.json': local['appsscript.json'] }, current, 'rollback'), /MYSELF/);
});

// Use the same pattern semantics as pinned clasp, including decoys.
function included(ignore) {
  const candidates = [...Object.keys(local), 'Ja.js', 'ja.js', 'Ja.gs', 'Fr.js', 'src/Ja.js',
    'docs/Code.js', 'src/pages/style.html', '.clasp.json', '.hidden.html', 'extra.gs'];
  return micromatch.not(candidates, fs.readFileSync(ignore, 'utf8').split(/\r?\n/).filter(Boolean), { dot: true }).sort();
}

test('root allowlist permits only the five required files and the optional Ja.js', () => {
  assert.deepEqual(included(path.resolve(__dirname, '../.claspignore')), Object.keys(packed).sort());
});

test('only rollback can remove Ja.js and every transition preserves the live manifest', () => {
  const withPack = { ...local, 'Ja.js': pack };
  assert.deepEqual(preparePush(withPack, previous), packed);
  assert.deepEqual(preparePush(withPack, packed), packed);
  assert.throws(() => preparePush(local, packed), /Ja\.js/);
  assert.deepEqual(preparePush(previous, packed, 'rollback'), previous);
  for (const invalid of [{ 'Fr.js': 'unknown' }, { 'Ja.js': '  ' }, { 'appsscript.json': local['appsscript.json'] }]) {
    const files = { ...packed, ...invalid };
    assert.throws(() => preparePush(withPack, files), /Unexpected|Missing|MYSELF/);
    assert.throws(() => preparePush(files, packed, 'rollback'), /Unexpected|Missing|MYSELF/);
  }
  assert.throws(() => preparePush({ ...local, 'Ja.js': '' }, previous), /Missing.*Ja\.js/);
});

test('validation preserves a failing exit code and never executes the next check', () => {
  const { runChecks } = require('../scripts/validate');
  assert.equal(runChecks([['-e', 'process.exit(7)'], ['-e', 'process.exit(9)']]), 7);
  assert.equal(runChecks([['-e', 'process.exit(0)']]), 0);
});

// Execute the CLI against a temporary checkout. All subprocesses are replaced
// at the spawn boundary, including npm, so no credentials or network are used.
function fixture(t, remote = previous) {
  const root = fs.mkdtempSync(path.join(__dirname, '.tmp-gas-'));
  t.after(() => fs.rmSync(root, { recursive: true, force: true }));
  const script = fs.readFileSync(require.resolve('../scripts/gas-dev'), 'utf8');
  const target = { scriptId: 'test-only' };
  const state = { root, remote: { ...remote }, calls: [], stages: [] };
  function write(dir, files) {
    for (const [name, text] of Object.entries(files)) fs.writeFileSync(path.join(dir, name), text);
  }
  write(root, { ...local, '.clasp.json': JSON.stringify({ ...target, rootDir: '.' }) });
  fs.copyFileSync(path.resolve(__dirname, '../.claspignore'), path.join(root, '.claspignore'));
  function spawnSync(exe, [file, ...args], opts) {
    assert.equal(opts.cwd, root);
    if (path.basename(file) === 'npm-cli.js') {
      assert.deepEqual(args, ['run', 'validate']);
      state.calls.push('validate');
      state.validationTimeout = opts.timeout;
      if (state.validationError) return { status: null, error: state.validationError };
      state.duringValidation?.();
      return { status: state.validationExit || 0 };
    }
    assert.equal(path.basename(file), 'index.js');
    assert.equal(opts.timeout, 180000);
    const command = args.at(-1);
    state.calls.push(command);
    if (command === 'show-authorized-user' || args.includes('list-deployments')) return { status: 0 };
    assert.ok(args.includes('-P'));
    const config = args[args.indexOf('-P') + 1];
    const dir = path.dirname(config);
    assert.deepEqual(JSON.parse(fs.readFileSync(config)), { ...target, rootDir: dir });
    if (command === 'pull') {
      assert.deepEqual(args, ['-P', config, '--json', 'pull']);
      state.last = dir;
      // clasp reports empty files in JSON but skips writing them.
      const pulledFiles = Object.keys(state.remote).map(name => path.relative(root, path.join(dir, name)));
      write(dir, Object.fromEntries(Object.entries(state.remote).filter(([, text]) => text)));
      state.duringPull?.();
      return { status: 0, stdout: JSON.stringify({ pulledFiles, deletedFiles: [] }) };
    }
    const ignore = path.join(dir, '.claspignore');
    assert.deepEqual(args, ['-P', config, '-I', ignore, 'push']);
    state.sent = dir;
    state.prePush = state.last;
    const files = fs.readdirSync(dir).filter(name => !['.clasp.json', '.claspignore'].includes(name));
    assert.deepEqual(included(ignore), files.sort());
    state.remote = Object.fromEntries(files.map(name => [name, fs.readFileSync(path.join(dir, name), 'utf8')]));
    state.stages.push({ ...state.remote });
    state.afterPush?.();
    return { status: 0 };
  }
  state.run = (...args) => {
    const module = {};
    const processStub = { argv: ['node', 'gas-dev.js', ...args], execPath: process.execPath, version: process.version };
    const messages = [];
    function load(name) {
      if (name === '../gas-project.json') return target;
      if (name === 'node:child_process') return { spawnSync };
      assert.match(name, /^node:/);
      return require(name);
    }
    load.main = module;
    vm.runInNewContext(script, {
      __dirname: path.join(root, 'scripts'), require: load, module, process: processStub,
      console: { log: text => messages.push(text), error: text => messages.push(text) }
    });
    if (processStub.exitCode) throw new Error(messages.at(-1));
    return messages.join('\n');
  };
  state.review = () => {
    state.run('snapshot');
    return state.last;
  };
  state.push = (...args) => state.run('push', '--reviewed', ...args);
  return state;
}

test('CLI adds and updates Ja.js, then restores each reviewed set with the latest manifest', t => {
  const gas = fixture(t);
  const file = path.join(gas.root, 'Ja.js');
  fs.writeFileSync(file, pack);
  assert.match(gas.run('snapshot'), /differences: .*Ja\.js/);
  const english = gas.last;
  gas.push(english);
  const japanese = gas.review();
  const revised = pack + '\n// Revision two';
  fs.writeFileSync(file, revised);
  gas.push(japanese);
  const latest = '{"webapp":{"access":"MYSELF"},"timeZone":"Etc/UTC"}';
  gas.remote['appsscript.json'] = latest;
  gas.push(gas.review(), '--rollback', japanese);
  gas.push(gas.review(), '--rollback', english);
  assert.deepEqual(gas.stages, [packed, { ...packed, 'Ja.js': revised },
    { ...packed, 'appsscript.json': latest }, { ...previous, 'appsscript.json': latest }]);
});

test('CLI rejects missing, blank or changed local packs and incomplete remote pulls before writing', t => {
  const gas = fixture(t, packed);
  const reviewed = gas.review();
  const file = path.join(gas.root, 'Ja.js');
  assert.throws(() => gas.push(reviewed), /Ja\.js/);
  fs.writeFileSync(file, ' ');
  assert.throws(() => gas.run('doctor'), /Missing.*Ja\.js/);
  fs.writeFileSync(file, pack);
  gas.duringValidation = () => fs.unlinkSync(file);
  assert.throws(() => gas.push(reviewed), /Local files changed.*Ja\.js/);
  gas.remote['Ja.js'] = '';
  assert.throws(() => gas.review(), /Incomplete pull/);
  gas.remote = { ...current, 'Ja.gs': pack };
  assert.throws(() => gas.review(), /Unexpected GAS file/);
  assert.deepEqual(gas.stages, []);
});

test('pack presence and content must match review, pre-push backup and applied files', t => {
  const gas = fixture(t, packed);
  fs.writeFileSync(path.join(gas.root, 'Ja.js'), pack);
  const stale = gas.review();
  delete gas.remote['Ja.js'];
  assert.throws(() => gas.push(stale), /Remote changed.*Ja\.js/);
  gas.remote = { ...packed };
  const backup = gas.review();
  gas.push(backup);
  const reviewed = gas.review();
  fs.unlinkSync(path.join(backup, 'Ja.js'));
  assert.throws(() => gas.push(reviewed, '--rollback', backup), /Backup differs.*Ja\.js/);
  fs.writeFileSync(path.join(backup, 'Ja.js'), pack);
  fs.writeFileSync(path.join(gas.sent, 'Ja.js'), 'modified');
  assert.throws(() => gas.push(reviewed, '--rollback', backup), /Applied files differ.*Ja\.js/);
  assert.deepEqual(gas.stages, [packed]);
});

test('CLI detects missing Ja.js on readback even though an English bundle is valid', t => {
  const gas = fixture(t);
  fs.writeFileSync(path.join(gas.root, 'Ja.js'), pack);
  gas.afterPush = () => { delete gas.remote['Ja.js']; };
  assert.throws(() => gas.push(gas.review()), /readback mismatch.*Ja\.js/);
  assert.deepEqual(gas.stages, [packed]);
});

test('CLI rejects --migrate even for a four-file target before invoking subprocesses', t => {
  const gas = fixture(t);
  const legacy = gas.review();
  fs.unlinkSync(path.join(legacy, 'style.html'));
  gas.remote = { ...fourFiles };
  assert.throws(() => gas.push(legacy, '--migrate'), /Usage/);
  assert.deepEqual(gas.calls, ['pull']);
  assert.deepEqual(gas.stages, []);
});

test('CLI rejects --restore before invoking subprocesses', t => {
  const gas = fixture(t);
  const backup = gas.review();
  const reviewed = gas.review();
  assert.throws(() => gas.push(reviewed, '--restore', backup), /Usage/);
  assert.deepEqual(gas.calls, ['pull', 'pull']);
});

test('CLI updates and rolls back four sources including style using the latest reviewed manifest', t => {
  const gas = fixture(t);
  const backup = gas.review();
  gas.push(backup);
  assert.deepEqual(gas.remote, current);
  const updated = '{"webapp":{"access":"MYSELF"},"timeZone":"Etc/UTC"}';
  gas.remote['appsscript.json'] = updated;
  const reviewed = gas.review();
  gas.push(reviewed, '--rollback', backup);
  assert.deepEqual(gas.stages, [current, { ...previous, 'appsscript.json': updated }]);
  assert.deepEqual(gas.remote, { ...previous, 'appsscript.json': updated });
  assert.deepEqual(gas.calls, ['pull', 'validate', 'pull', 'push', 'pull', 'pull', 'validate', 'pull', 'push', 'pull']);
});

test('recovery remains possible after a failed update readback once a fresh review matches the sent sources', t => {
  const gas = fixture(t);
  const backup = gas.review();
  gas.afterPush = () => { gas.remote['shared.html'] = 'unexpected'; };
  assert.throws(() => gas.push(backup), /readback mismatch/i);
  assert.throws(() => gas.push(gas.review(), '--rollback', backup), /applied/i);
  gas.remote = { ...current };
  gas.afterPush = null;
  gas.push(gas.review(), '--rollback', backup);
  assert.deepEqual(gas.remote, previous);
});

test('a backup changed during validation stops recovery before writing', t => {
  const gas = fixture(t);
  const backup = gas.review();
  gas.push(backup);
  const reviewed = gas.review();
  gas.duringValidation = () => fs.writeFileSync(path.join(backup, 'index.html'), 'modified');
  assert.throws(() => gas.push(reviewed, '--rollback', backup), /changed/i);
  assert.deepEqual(gas.stages, [current]);
});

test('a target changed during validation stops the update before writing', t => {
  const gas = fixture(t);
  const backup = gas.review();
  gas.duringValidation = () => fs.writeFileSync(path.join(gas.root, '.clasp.json'), '{"scriptId":"foreign","rootDir":"."}');
  assert.throws(() => gas.push(backup), /scriptId/);
  assert.deepEqual(gas.stages, []);
});

test('CLI updates five files normally and fails verification on readback drift', t => {
  const gas = fixture(t, { ...current, 'style.html': 'previous' });
  gas.push(gas.review());
  assert.deepEqual(gas.remote, current);
  gas.afterPush = () => { gas.remote['appsscript.json'] = '{"timeZone":"Etc/UTC"}'; };
  assert.throws(() => gas.push(gas.review()), /readback mismatch/);
  assert.deepEqual(gas.calls, ['pull', 'validate', 'pull', 'push', 'pull', 'pull', 'validate', 'pull', 'push', 'pull']);
});

test('doctor checks style, snapshot reports it, and empty pulls stop the update', t => {
  const gas = fixture(t);
  assert.match(gas.run('snapshot'), /differences: .*style\.html/);
  const backup = gas.last;
  gas.remote['style.html'] = '';
  assert.throws(() => gas.push(backup), /Incomplete pull/);
  gas.remote = { ...previous };
  fs.writeFileSync(path.join(gas.root, 'style.html'), '  ');
  assert.throws(() => gas.run('doctor'), /style.html/);
  assert.throws(() => gas.push(backup), /style.html/);
  assert.equal(gas.stages.length, 0);
});

test('CLI rejects four-file snapshots and a remote that loses style after review', t => {
  const gas = fixture(t);
  const reviewed = gas.review();
  gas.remote = { ...fourFiles };
  assert.throws(() => gas.run('snapshot'), /Unexpected remote files/);
  assert.throws(() => gas.push(gas.last), /Unexpected remote files/);
  assert.throws(() => gas.push(reviewed), /Unexpected remote files|Remote changed/);
  assert.deepEqual(gas.stages, []);
});

test('CLI rejects invalid arguments and wrong snapshot paths before invoking subprocesses', t => {
  const gas = fixture(t);
  const backup = gas.review();
  for (const args of [[], ['--reviewed'], ['--reviewed', backup, '--rollback'], ['--reviewed', backup, '--unknown'],
    ['--reviewed', backup, '--migrate', '--rollback', backup], ['--reviewed', backup, '--rollback', '--migrate'],
    ['--reviewed', backup, '--rollback', backup, '--restore'], ['--reviewed', ''], ['--migrate', backup]]) {
    assert.throws(() => gas.run('push', ...args), /Usage/);
  }
  assert.throws(() => gas.push(backup, '--rollback', backup), /distinct/);
  assert.throws(() => gas.push(gas.root), /snapshot/i);
  assert.throws(() => gas.push(backup, '--rollback', gas.root), /snapshot/i);
  assert.deepEqual(gas.calls, ['pull']);
});

test('review checks reject extra, hidden, nested, foreign and missing snapshot files', t => {
  const gas = fixture(t, current);
  const reviewed = gas.review();
  for (const name of ['.hidden.html', 'extra.gs', 'notes.txt']) {
    const extra = path.join(reviewed, name);
    fs.writeFileSync(extra, 'extra');
    assert.throws(() => gas.push(reviewed), /Unexpected/);
    fs.unlinkSync(extra);
  }
  fs.mkdirSync(path.join(reviewed, 'nested'));
  assert.throws(() => gas.push(reviewed), /Unexpected/);
  fs.rmdirSync(path.join(reviewed, 'nested'));
  const project = path.join(reviewed, '.clasp.json');
  const config = JSON.parse(fs.readFileSync(project));
  for (const change of [{ scriptId: 'foreign' }, { rootDir: gas.root }]) {
    fs.writeFileSync(project, JSON.stringify({ ...config, ...change }));
    assert.throws(() => gas.push(reviewed), /scriptId|rootDir/);
  }
  fs.writeFileSync(project, JSON.stringify(config));
  fs.unlinkSync(path.join(reviewed, 'shared.html'));
  assert.throws(() => gas.push(reviewed), /Unexpected/);
  assert.deepEqual(gas.calls, ['pull']);
});

test('validation gets twenty minutes and a timeout blocks update and rollback', t => {
  const gas = fixture(t);
  const backup = gas.review();
  gas.push(backup);
  const reviewed = gas.review();
  gas.validationError = new Error('ETIMEDOUT');
  assert.throws(() => gas.push(reviewed), /ETIMEDOUT/);
  assert.throws(() => gas.push(reviewed, '--rollback', backup), /ETIMEDOUT/);
  assert.equal(gas.validationTimeout, 1200000);
  assert.deepEqual(gas.calls.slice(-2), ['validate', 'validate']);
  assert.equal(gas.stages.length, 1);
});

test('failed validation, local edits during validation and changed HEAD stop the write', t => {
  const gas = fixture(t);
  const backup = gas.review();
  gas.validationExit = 7;
  assert.throws(() => gas.push(backup), /exit 7/);
  assert.deepEqual(gas.calls, ['pull', 'validate']);
  gas.validationExit = 0;
  gas.duringValidation = () => fs.writeFileSync(path.join(gas.root, 'style.html'), 'modified');
  assert.throws(() => gas.push(backup), /changed/i);
  gas.duringValidation = () => { gas.remote['index.html'] = 'another editor'; };
  assert.throws(() => gas.push(backup), /Remote changed/);
  assert.equal(gas.stages.length, 0);
});

test('rollback rejects an unrelated or modified backup and edits before or after the new review', t => {
  const gas = fixture(t);
  const unrelated = gas.review();
  const backup = gas.review();
  gas.push(backup);
  const reviewed = gas.review();
  assert.throws(() => gas.push(reviewed, '--rollback', unrelated), /missing|ENOENT/i);
  assert.throws(() => gas.push(reviewed, '--rollback', reviewed), /distinct/);
  const config = path.join(backup, '.clasp.json');
  const original = fs.readFileSync(config);
  fs.writeFileSync(config, JSON.stringify({ scriptId: 'elsewhere', rootDir: backup }));
  assert.throws(() => gas.push(reviewed, '--rollback', backup), /scriptId/);
  fs.writeFileSync(config, original);
  fs.writeFileSync(path.join(backup, 'Code.js'), 'different');
  assert.throws(() => gas.push(reviewed, '--rollback', backup), /backup/i);
  fs.writeFileSync(path.join(backup, 'Code.js'), previous['Code.js']);
  fs.writeFileSync(path.join(backup, 'appsscript.json'), '{"webapp":{"access":"MYSELF"}}');
  assert.throws(() => gas.push(reviewed, '--rollback', backup), /backup/i);
  fs.writeFileSync(path.join(backup, 'appsscript.json'), manifest);
  gas.remote['style.html'] = 'another editor';
  assert.throws(() => gas.push(reviewed, '--rollback', backup), /Remote changed/);
  assert.throws(() => gas.push(gas.review(), '--rollback', backup), /applied/i);
  assert.equal(gas.stages.length, 1);
});

test('rollback refuses changed pre-push or staged files, including edits during validation', t => {
  const gas = fixture(t);
  const backup = gas.review();
  gas.push(backup);
  const reviewed = gas.review();
  const before = path.join(gas.prePush, 'shared.html');
  fs.writeFileSync(before, 'different');
  assert.throws(() => gas.push(reviewed, '--rollback', backup), /backup/i);
  fs.writeFileSync(before, previous['shared.html']);
  gas.duringValidation = () => fs.writeFileSync(path.join(gas.sent, 'Code.js'), 'edited');
  assert.throws(() => gas.push(reviewed, '--rollback', backup), /applied/i);
  assert.deepEqual(gas.stages, [current]);
});

test('edits to the backup during the final pull stop rollback', t => {
  const gas = fixture(t);
  const backup = gas.review();
  gas.push(backup);
  const reviewed = gas.review();
  gas.duringPull = () => fs.writeFileSync(path.join(backup, 'Code.js'), 'edited');
  assert.throws(() => gas.push(reviewed, '--rollback', backup), /Backup changed/);
  assert.deepEqual(gas.stages, [current]);
});

test('edits to the review during the final pull stop the update', t => {
  const gas = fixture(t);
  const reviewed = gas.review();
  gas.duringPull = () => fs.writeFileSync(path.join(reviewed, 'index.html'), 'edited');
  assert.throws(() => gas.push(reviewed), /Review changed/);
  assert.deepEqual(gas.stages, []);
});

test('rollback checks review after validation and catches drift on readback', t => {
  const gas = fixture(t);
  const backup = gas.review();
  gas.push(backup);
  const reviewed = gas.review();
  gas.duringValidation = () => fs.writeFileSync(path.join(reviewed, 'style.html'), 'edited');
  assert.throws(() => gas.push(reviewed, '--rollback', backup), /Review changed/);
  const fresh = gas.review();
  gas.duringValidation = () => { gas.remote['appsscript.json'] = '{"webapp":{"access":"MYSELF"}}'; };
  assert.throws(() => gas.push(fresh, '--rollback', backup), /Remote changed/);
  assert.deepEqual(gas.stages, [current]);
  gas.duringValidation = null;
  gas.afterPush = () => { gas.remote['style.html'] = 'unexpected'; };
  assert.throws(() => gas.push(gas.review(), '--rollback', backup), /readback mismatch/);
  assert.equal(gas.stages.length, 2);
});
