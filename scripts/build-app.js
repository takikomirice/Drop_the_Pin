const { execFileSync } = require('node:child_process');
const { createHash } = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { buildVendorRegion, locateVendorRegion, audioLicenses } = require('./sync-audio-vendor');
const { buildMapRegion, mapLicenses } = require('./sync-map-experience');

const root = path.resolve(__dirname, '..');
const lf = text => text.replaceAll('\r\n', '\n');
const digest = text => createHash('sha256').update(text).digest('hex');

// A suffix after # selects a named section while preserving initialization order.
const serverOrder = [
  'main.js#boot', 'i18n.js', 'access.js', 'members.js', 'pin-access.js', 'web-setup.js', 'access-migration.js', 'input-presets.js', 'share-links.js', 'pin-write.js#row',
  'drive-photo.js', 'pin-read.js', 'routes.js', 'tracks.js', 'share.js', 'journeys.js',
  'import-receipts.js', 'audio-import.js', 'audio-cleanup.js', 'pin-write.js#write',
  'pin-delete.js', 'main.js#settings', 'drive-helpers.js', 'media-drive.js'
];

const indexOrder = [
  'audio-vendor', 'i18n.js', 'audio-loader.js', 'map-experience', 'glass-controls.html', 'audio-player.html', 'member-controls.html', 'audio-editor.html', 'glass-controls.js',
  'pin-order-presets.js', 'import-job.js', 'pin-interchange.js', 'import-preview.js',
  'media-import.js', 'audio-import.js', 'drive-photo-import.js', 'multi-photo-import.js',
  'pin-interchange-ui.js', 'track-geometry.js', 'photo-track-match.js', 'journey.js', 'route-export.js', 'route-playback.js', 'track-import.js',
  'pin-placement.js#confirmation', 'photo-loader.js#popup', 'pin-placement.js#bulk',
  'photo-loader.js#viewer', 'photo-loader.js#loader', 'pin-placement.js#duplicate', 'route-display.js#layers',
  'route-display.js#ordering', 'startup.js#settings', 'member-controls.js', 'route-display.js#item',
  'photo-loader.js#controller', 'photo-loader.js#retry', 'photo-loader.js#detail',
  'pin-edit.js#open', 'pin-placement.js#menu', 'pin-edit.js#save', 'pin-delete.js',
  'pin-placement.js#marker', 'route-display.js#markers', 'route-display.js#panel',
  'photo-resize.js', 'pin-placement.js#placement', 'pin-edit.js#validation',
  'pin-placement.js#submit', 'startup.js#data', 'pin-placement.js#drop', 'playback-ui.js', 'journey-ui.js', 'startup.js#initialize'
];
const sharedOrder = ['i18n.js', 'map-experience', 'glass-controls.html', 'audio-player.html', 'photo-loader.js#viewer', 'glass-controls.js', 'track-geometry.js', 'route-playback.js', 'playback-ui.js'];

function source(file) {
  const text = lf(fs.readFileSync(path.join(root, 'src', file), 'utf8'));
  if (!text.trim()) throw new Error(`Empty source: ${file}`);
  return text;
}

function readParts(folder, order) {
  if (new Set(order).size !== order.length) throw new Error(`Duplicate marker in ${folder} order`);
  const parts = new Map();
  for (const id of order) {
    if (parts.has(id)) continue;
    const [file, section] = id.split('#');
    if (!section) {
      parts.set(id, source(`${folder}/${file}`));
      continue;
    }
    const text = source(`${folder}/${file}`);
    const chunks = text.split(/^\/\/ @dtp ([\w-]+)\n/m);
    const expected = order.filter(key => key.startsWith(file + '#'));
    if (chunks[0] || chunks.length !== 1 + expected.length * 2) {
      throw new Error(`Missing or duplicate @dtp marker in ${file}`);
    }
    for (const [i, key] of expected.entries()) {
      const body = chunks[i * 2 + 2];
      if (key !== file + '#' + chunks[i * 2 + 1] || !body.trim()) {
        throw new Error(`Empty or out of order @dtp marker: ${key}`);
      }
      parts.set(key, body);
    }
  }
  return parts;
}

function buildPage(file, order, parts) {
  let next = 0;
  const template = source('pages/' + file);
  const page = template.replace(/^(?:<!--|\/\/) @dtp .*$/gm, marker => {
    const id = order[next++];
    if (!id || marker !== (id.includes('.js') ? '// @dtp ' + id : `<!-- @dtp ${id} -->`)) {
      throw new Error(`${file}: unexpected or out of order marker ${marker}, expected ${id}`);
    }
    return parts.get(id).replace(/\n$/, '');
  });
  if (next !== order.length) throw new Error(`${file}: missing marker ${order[next]}`);
  return page;
}

function checkBoundaries(page, edit) {
  const expected = [
    '<head>', '<?!= commonStyle ?>', '<!-- MAP_EXPERIENCE_START -->', '<!-- MAP_EXPERIENCE_END -->',
    '</head>', '<template data-dtp-audio-player-boundary="start"></template>',
    '<template data-dtp-audio-player-boundary="end"></template>'
  ];
  if (edit) {
    if (locateVendorRegion(page).startIndex !== 0) throw new Error('Vendor boundary must be first');
    if (!/<\? if \(editToken\) \{ \?>\s*<template data-dtp-audio-editor-boundary="start">/.test(page)
        || !/<template data-dtp-audio-editor-boundary="end"><\/template>\s*<\? \} \?>/.test(page)) {
      throw new Error('Audio editor boundary must be inside the editToken condition');
    }
    expected.push('<? if (editToken) { ?>',
      '<template data-dtp-audio-editor-boundary="start"></template>',
      '<template data-dtp-audio-editor-boundary="end"></template>', '<? } ?>');
  }
  let previous = -1;
  for (const marker of expected) {
    const at = page.indexOf(marker);
    if (at <= previous || page.lastIndexOf(marker) !== at) {
      throw new Error(`Missing, duplicate or out of order boundary: ${marker}`);
    }
    previous = at;
  }
  if (!edit && /AUDIO_VENDOR_BUNDLE_|data-dtp-audio-editor-boundary|<\? if \(editToken\)/.test(page)) {
    throw new Error('Unexpected editor boundary in shared.html');
  }
}

// A feature can be used on more than one page. Keep its translations together
// without sending editor-only audio or import controls to shared links.
function messageAudience(group, id) {
  if (group === 'common' && id.startsWith('view.')) return 'view';
  if (group === 'import' && id.startsWith('view.route.')) return 'view';
  if (group === 'shared') {
    if (id.startsWith('edit.audio.')) return 'edit';
    if (id.startsWith('common.map.') || id.startsWith('common.audio.')) return 'common';
  }
  return group;
}

function buildDictionaries(runtime) {
  const { dtpMessageTable_ } = vm.runInNewContext(runtime + '\n({ dtpMessageTable_ })');
  const en = Object.create(null);
  const ids = { view: [] };
  const messages = [];
  for (const group of ['common', 'edit', 'shared', 'import', 'server']) {
    const rows = lang => JSON.parse(source(`i18n/${group}.${lang}.json`));
    const english = dtpMessageTable_(rows('en'));
    const japanese = dtpMessageTable_(rows('ja'), english);
    ids[group] = [];
    for (const [id, value] of Object.entries(english)) {
      if (id in en) throw new Error('Duplicate i18n ID: ' + id);
      if (!(id in japanese)) throw new Error('Missing Japanese i18n ID: ' + id);
      en[id] = value;
      ids[messageAudience(group, id)].push(id);
      messages.push([id, japanese[id]]);
    }
  }
  const pack = JSON.stringify({ language: 'ja', label: '日本語', messages }, null, 2);
  const ja = `function dtpLanguagePack_() {\n  return ${pack.replaceAll('\n', '\n  ')};\n}\n`;
  new vm.Script(ja, { filename: 'Ja.js' });
  return {
    server: `const DTP_ENGLISH_ = ${JSON.stringify(en, null, 2)};\n`
      + `const DTP_MESSAGE_IDS_ = ${JSON.stringify(ids, null, 2)};\n\n${runtime}`,
    ja
  };
}

function buildApp() {
  const server = readParts('server', serverOrder);
  const dictionaries = buildDictionaries(server.get('i18n.js'));
  server.set('i18n.js', dictionaries.server);
  const client = readParts('client', indexOrder.filter(key => key.includes('.')));
  client.set('audio-vendor', buildVendorRegion());
  client.set('map-experience', buildMapRegion());
  const style = source('pages/style.html');
  const mapSlot = '/* @dtp map-experience.css */';
  if (style.split(mapSlot).length !== 2) throw new Error('Missing or duplicate map CSS marker');
  const app = {
    'Code.js': serverOrder.map(key => server.get(key).replace(/\n?$/, '\n')).join('\n'),
    'Ja.js': dictionaries.ja,
    'index.html': buildPage('index.html', indexOrder, client),
    'shared.html': buildPage('shared.html', sharedOrder, client),
    'style.html': style.replace(mapSlot, () => source('map-experience.css').trimEnd())
  };
  for (const [file, text] of Object.entries(app)) {
    if (text.includes('@dtp')) throw new Error(`Unexpanded @dtp marker in ${file}`);
  }
  checkBoundaries(app['index.html'], true);
  checkBoundaries(app['shared.html'], false);
  return app;
}

// Compare with HEAD on fresh checkouts and with the last build on subsequent edits.
function safeToReplace(file, current, stamp) {
  if (fs.existsSync(stamp) && fs.readFileSync(stamp, 'utf8') === digest(current)) return true;
  try {
    const head = execFileSync('git', ['show', 'HEAD:./' + file], {
      cwd: root, encoding: 'utf8', stdio: 'pipe', maxBuffer: 16 * 1024 * 1024
    });
    return current === lf(head);
  } catch {
    return false;
  }
}

function syncApp(check) {
  const artifacts = { ...buildApp(), ...audioLicenses(), ...mapLicenses() };
  const changes = [];
  for (const [file, text] of Object.entries(artifacts)) {
    const target = path.join(root, file);
    const stamp = path.join(root, 'node_modules/.cache/drop-the-pin', file + '.sha256');
    const current = fs.existsSync(target) ? fs.readFileSync(target, 'utf8') : null;
    const content = lf(text);
    if (current === content) continue;
    if (!check && current !== null && lf(current) !== content && !safeToReplace(file, lf(current), stamp)) {
      throw new Error(`手修正の可能性があります。差分を確認し、原本へ反映してください: ${file}`);
    }
    changes.push({ file, target, stamp, content });
  }
  if (check && changes.length) {
    throw new Error('Out of date: ' + changes.map(item => item.file).join(', '));
  }
  for (const { target, stamp, content } of changes) {
    fs.mkdirSync(path.dirname(target), { recursive: true });
    fs.mkdirSync(path.dirname(stamp), { recursive: true });
    fs.writeFileSync(target, content);
    fs.writeFileSync(stamp, digest(content));
  }
}

function main() {
  try {
    syncApp(process.argv.includes('--check'));
  } catch (error) {
    console.error(error.message);
    process.exitCode = 1;
  }
}

module.exports = { buildApp, main };
if (require.main === module) main();
