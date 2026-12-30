const fs = require('node:fs');
const path = require('node:path');
const { spawnSync } = require('node:child_process');

const root = path.resolve(__dirname, '..');
const target = require('../gas-project.json');
const sourceFiles = ['Code.js', 'index.html', 'shared.html', 'style.html'];
const pack = 'Ja.js';
const manifest = 'appsscript.json';
const bundleFiles = [...sourceFiles, manifest];
const allowedFiles = [...bundleFiles, pack];
const pushUsage = '--reviewed <snapshot> [--rollback <previous-reviewed-snapshot>]';
const remoteRoot = path.join(root, '.codex-remote');
const configPath = path.join(root, '.clasp.json');

function validateTarget(config, expected) {
  if (config.scriptId !== expected.scriptId) throw new Error('scriptId mismatch. Run gas:setup before continuing.');
  if (!['', '.'].includes(config.rootDir) || config.srcDir) throw new Error('rootDir must be the repository root.');
}

function compareFiles(before, after) {
  return [...new Set([...Object.keys(before), ...Object.keys(after)])].sort().filter(name =>
    before[name]?.replace(/\r\n/g, '\n') !== after[name]?.replace(/\r\n/g, '\n'));
}

function assertUnchanged(before, after, message = 'Remote changed since review') {
  const changes = compareFiles(before, after);
  if (changes.length) throw new Error(`${message}: ${changes.join(', ')}. Take and review a new snapshot.`);
}

function requireContent(files, names, label) {
  for (const name of names) {
    if (typeof files[name] !== 'string' || !files[name].trim()) throw new Error(`Missing ${label} source: ${name}`);
  }
}

function checkBundle(files, label) {
  const names = Object.keys(files);
  if (names.some(name => !allowedFiles.includes(name)) || !bundleFiles.every(name => Object.hasOwn(files, name))) {
    throw new Error(`Unexpected ${label} files. Expected: ${bundleFiles.join(', ')} with optional ${pack}.`);
  }
  requireContent(files, names, label);
  const settings = JSON.parse(files[manifest]);
  if (!settings || typeof settings !== 'object' || Array.isArray(settings) ||
      (settings.webapp !== undefined && settings.webapp?.access !== 'MYSELF')) {
    throw new Error(`Check ${label} manifest and MYSELF access before continuing.`);
  }
}

function preparePush(local, remote, mode = 'normal') {
  if (!['normal', 'rollback'].includes(mode)) throw new Error('Unknown push mode.');
  checkBundle(remote, 'remote');
  const sources = Object.hasOwn(local, pack) ? [...sourceFiles, pack] : sourceFiles;
  if (mode === 'rollback') checkBundle(local, 'backup');
  else {
    if (Object.hasOwn(remote, pack) && !Object.hasOwn(local, pack)) {
      throw new Error(`Normal updates cannot remove ${pack}. Restore the local file or use a reviewed rollback.`);
    }
    requireContent(local, sources, 'local');
  }
  return Object.fromEntries([...sources.map(name => [name, local[name]]), [manifest, remote[manifest]]]);
}

function writeJson(file, value) {
  fs.writeFileSync(file, JSON.stringify(value, null, 2) + '\n');
}

function runNode(script, args, { capture = false, timeout = 180000 } = {}) {
  const result = spawnSync(process.execPath, [script, ...args], {
    cwd: root, stdio: capture ? ['inherit', 'pipe', 'inherit'] : 'inherit', encoding: 'utf8', timeout,
    env: { ...process.env, NODE_USE_SYSTEM_CA: '1' }
  });
  if (result.error) throw result.error;
  if (result.status !== 0) throw new Error(`Command failed (exit ${result.status}).`);
  return result.stdout;
}

function clasp(args) {
  return runNode(path.join(root, 'node_modules/@google/clasp/build/src/index.js'), args, { capture: args.includes('--json') });
}

function localFiles() {
  const files = {};
  for (const entry of fs.readdirSync(root, { withFileTypes: true })) {
    if (!allowedFiles.includes(entry.name)) continue;
    if (!entry.isFile()) throw new Error(`Expected a regular local file: ${entry.name}`);
    files[entry.name] = fs.readFileSync(path.join(root, entry.name), 'utf8');
  }
  requireContent(files, Object.hasOwn(files, pack) ? allowedFiles : bundleFiles, 'local');
  return files;
}

function readSources(directory, staging = false) {
  if (!fs.lstatSync(directory).isDirectory()) throw new Error('Expected a GAS directory, not a link.');
  const entries = fs.readdirSync(directory, { withFileTypes: true });
  if (entries.some(entry => !entry.isFile())) throw new Error('Unexpected folder or link in GAS files.');
  const config = JSON.parse(fs.readFileSync(path.join(directory, '.clasp.json'), 'utf8'));
  if (config.scriptId !== target.scriptId) throw new Error('Snapshot scriptId mismatch.');
  if (config.rootDir !== directory || config.srcDir) throw new Error('Snapshot rootDir mismatch.');
  const files = {};
  for (const { name } of entries) {
    if (name === '.clasp.json' || (staging && name === '.claspignore')) continue;
    if (!allowedFiles.includes(name)) throw new Error(`Unexpected GAS file: ${name}`);
    files[name] = fs.readFileSync(path.join(directory, name), 'utf8');
  }
  return files;
}

function snapshot(directory) {
  fs.mkdirSync(remoteRoot, { recursive: true });
  if (directory) fs.mkdirSync(directory);
  else directory = fs.mkdtempSync(path.join(remoteRoot, 'snapshot-'));
  const project = path.join(directory, '.clasp.json');
  writeJson(project, { scriptId: target.scriptId, rootDir: directory });
  const { pulledFiles } = JSON.parse(clasp(['-P', project, '--json', 'pull']));
  const files = readSources(directory);
  // clasp can list an empty source without writing it.
  const paths = Object.keys(files).map(name => path.relative(root, path.join(directory, name)));
  if (!Array.isArray(pulledFiles) || JSON.stringify(pulledFiles.sort()) !== JSON.stringify(paths.sort())) {
    throw new Error('Incomplete pull. Remote files do not match the snapshot.');
  }
  console.log(`Snapshot: ${path.relative(root, directory)}`);
  checkBundle(files, 'remote');
  return files;
}

function reviewedSnapshot(argument) {
  const directory = fs.realpathSync(path.resolve(root, argument));
  const relative = path.relative(fs.realpathSync(remoteRoot), directory);
  if (path.dirname(relative) !== '.' || !relative.startsWith('snapshot-')) throw new Error('Expected .codex-remote/snapshot-...');
  return directory;
}

function parsePush(args) {
  const [, flag, reviewed, option, backup] = args;
  const isPath = value => value?.trim() && !value.startsWith('-');
  if (flag === '--reviewed' && isPath(reviewed)) {
    if (args.length === 3) return { mode: 'normal', reviewed };
    if (args.length === 5 && option === '--rollback' && isPath(backup)) return { mode: 'rollback', reviewed, backup };
  }
  throw new Error(`Usage: gas:push -- ${pushUsage}`);
}

// Keep the final pull and actual staging directory paired with the review.
function pushDirectory(directory) {
  return path.join(remoteRoot, 'push-' + path.basename(directory));
}

function checkRollback(directory, backup, reviewed) {
  const prior = pushDirectory(directory);
  assertUnchanged(backup, readSources(path.join(prior, 'before')), 'Backup differs from pre-push snapshot');
  // The original push used the then-live manifest. A newly reviewed manifest
  // can differ, but every source must still match what that push sent.
  assertUnchanged({ ...reviewed, [manifest]: backup[manifest] },
    readSources(path.join(prior, 'applied'), true), 'Applied files differ from review');
}

function push({ mode, reviewed, backup }) {
  const directory = reviewedSnapshot(reviewed);
  const before = readSources(directory);
  const backupDirectory = backup && reviewedSnapshot(backup);
  if (backupDirectory === directory) throw new Error('Review and backup must be distinct snapshots.');
  const local = localFiles();
  const sources = backupDirectory ? readSources(backupDirectory) : local;
  preparePush(sources, before, mode);
  if (backupDirectory) checkRollback(backupDirectory, sources, before);

  // Validate before the last remote fetch to minimize the race window.
  runNode(path.join(root, 'node_modules/npm/bin/npm-cli.js'), ['run', 'validate'], { timeout: 1200000 });
  validateTarget(JSON.parse(fs.readFileSync(configPath, 'utf8')), target);
  assertUnchanged(local, localFiles(), 'Local files changed during validation');
  const update = pushDirectory(directory);
  fs.mkdirSync(update); // Never overwrite the evidence for a previous push.
  const latest = snapshot(path.join(update, 'before'));
  assertUnchanged(before, readSources(directory), 'Review changed before push');
  assertUnchanged(before, latest);
  if (backupDirectory) {
    assertUnchanged(sources, readSources(backupDirectory), 'Backup changed before push');
    checkRollback(backupDirectory, sources, latest);
  }
  const files = preparePush(sources, latest, mode);
  const staging = path.join(update, 'applied');
  fs.mkdirSync(staging);
  for (const [name, content] of Object.entries(files)) fs.writeFileSync(path.join(staging, name), content);
  const project = path.join(staging, '.clasp.json');
  writeJson(project, { scriptId: target.scriptId, rootDir: staging });
  const ignore = path.join(staging, '.claspignore');
  fs.writeFileSync(ignore, ['**/**', ...Object.keys(files).map(name => '!' + name), ''].join('\n'));
  assertUnchanged(files, readSources(staging, true), 'Staged files changed');
  console.log(`Rollback source: ${path.relative(root, directory)}. Keep ${path.relative(root, update)} with it.`);
  clasp(['-P', project, '-I', ignore, 'push']);
  const verified = snapshot();
  assertUnchanged(files, verified, 'GAS HEAD readback mismatch after push');
  console.log('GAS HEAD updated and verified. Versioned web app deployments were not changed.');
}

function main(args) {
  const command = args[0];
  if (command === 'setup') {
    fs.mkdirSync(remoteRoot, { recursive: true });
    if (fs.existsSync(configPath)) {
      const backup = fs.mkdtempSync(path.join(remoteRoot, 'previous-config-'));
      fs.copyFileSync(configPath, path.join(backup, '.clasp.json'));
      console.log(`Previous config saved: ${path.relative(root, backup)}`);
    }
    writeJson(configPath, { scriptId: target.scriptId, rootDir: '.' });
    console.log(`Connected to ${target.name} (${target.scriptId}).`);
    return;
  }
  if (command === 'links') {
    console.log(`GAS: https://script.google.com/home/projects/${target.scriptId}/edit`);
    console.log(`Sheet: https://docs.google.com/spreadsheets/d/${target.spreadsheetId}/edit`);
    console.log(`Project: https://drive.google.com/drive/folders/${target.projectFolderId}`);
    console.log(`Media: https://drive.google.com/drive/folders/${target.mediaFolderId}`);
    if (target.devUrl) console.log(`Development HEAD: ${target.devUrl}`);
    if (target.webAppUrl) console.log(`Versioned web app: ${target.webAppUrl}`);
    return;
  }
  validateTarget(JSON.parse(fs.readFileSync(configPath, 'utf8')), target);
  if (command === 'status') {
    clasp(['-P', configPath, 'show-file-status']);
  } else if (command === 'doctor') {
    console.log(`Node ${process.version}; target: ${target.name}`);
    localFiles();
    clasp(['show-authorized-user']);
    clasp(['-P', configPath, 'list-deployments', target.scriptId]);
  } else if (command === 'snapshot') {
    const remote = snapshot();
    const local = localFiles();
    console.log(`Local/remote differences: ${compareFiles(remote, local).join(', ') || 'none'}`);
  } else if (command === 'deployments') {
    clasp(['-P', configPath, 'list-deployments', target.scriptId]);
  } else if (command === 'push') {
    push(parsePush(args));
  } else {
    throw new Error(`Commands: setup, links, status, doctor, snapshot, deployments, push ${pushUsage}`);
  }
}

module.exports = { validateTarget, compareFiles, assertUnchanged, preparePush };
if (require.main === module) {
  try { main(process.argv.slice(2)); }
  catch (error) { console.error(error.message); process.exitCode = 1; }
}
