const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');
const { buildVendorRegion } = require('../scripts/sync-audio-vendor');
const { buildMapRegion } = require('../scripts/sync-map-experience');
const { packages } = require('../package-lock.json');

const root = path.resolve(__dirname, '..');
const read = file => fs.readFileSync(path.join(root, file), 'utf8').replaceAll('\r\n', '\n');
const archive = name => packages['node_modules/' + name].resolved;

function once(text, fragment) {
  assert.equal(text.split(fragment).length - 1, 1, fragment);
}

test('both map scripts carry the complete installed MIT notice and fixed source archive once', () => {
  const license = read('node_modules/leaflet.markercluster/MIT-LICENCE.txt');
  assert.equal(read('vendor/leaflet.markercluster-LICENSE.txt'), license);
  const region = buildMapRegion();
  for (const file of ['index.html', 'shared.html']) {
    const html = read(file);
    assert.ok(html.includes(region), file);
    once(html, license.trim());
    once(html, archive('leaflet.markercluster'));
  }
  const script = region.split('<script>\n')[1].split('\n</script>')[0];
  const notice = script.match(/^\/\*![\s\S]*?\*\//)?.[0] || '';
  once(notice, 'leaflet.markercluster 1.5.3');
  once(notice, archive('leaflet.markercluster'));
  once(notice, license.trim());
  new vm.Script(script);
});

test('the extracted encoder retains the shared upstream copyright and adds source and LAME notices', () => {
  const index = read('index.html');
  const api = {};
  vm.runInNewContext(read('Code.js'), api);
  const { source } = api.locateAudioVendorBundleInIndex_(index);
  const notice = source.match(/^\/\*![\s\S]*?\*\//)?.[0] || '';
  for (const name of ['mediabunny', '@mediabunny/mp3-encoder']) {
    once(notice, name + ' 1.50.8');
    once(notice, archive(name));
    assert.ok(source.includes(name + '/dist/'));
  }
  once(notice, 'MPL-2.0');
  once(notice, 'https://www.mozilla.org/en-US/MPL/2.0/');
  once(notice, 'LAME MP3 Encoder 3.100');
  once(notice, 'WASM');
  once(notice, 'LGPL');
  once(notice, 'https://lame.sourceforge.io/license.txt');
  once(notice, 'https://sourceforge.net/projects/lame/files/lame/3.100/');
  assert.match(notice, /https:\/\/lame\.sourceforge\.io\/\s/);
  const upstream = read('node_modules/mediabunny/src/index.ts').split('*/')[0];
  for (const line of upstream.split('\n').slice(1).map(s => s.trim()).filter(s => s.length > 1)) {
    once(source, line);
  }
  assert.ok(!/<\/script|<\?/i.test(source));
  new vm.Script(source);
  for (const html of [api.stripAudioVendorBundleFromIndex_(index), read('shared.html')]) {
    assert.ok(!/Vanilagy|lame\.sourceforge\.io|registry\.npmjs\.org\/@?mediabunny/.test(html));
  }
});

function substituteFile(t, file, content) {
  const readFile = fs.readFileSync;
  t.mock.method(fs, 'readFileSync', (name, ...args) =>
    name === path.join(root, file) ? content : readFile(name, ...args));
}

for (const name of ['mediabunny', '@mediabunny/mp3-encoder', 'leaflet.markercluster']) {
  test('generation refuses mismatched installed version of ' + name, t => {
    const file = 'node_modules/' + name + '/package.json';
    substituteFile(t, file, JSON.stringify({ ...JSON.parse(read(file)), version: '9.9.9' }));
    assert.throws(name === 'leaflet.markercluster' ? buildMapRegion : buildVendorRegion, /version/i);
  });
}

test('license text cannot close the JS comment or inject HTML or GAS directives', t => {
  substituteFile(t, 'node_modules/leaflet.markercluster/MIT-LICENCE.txt',
    'probe */ throw 1; </ScRiPt><script><?!= value ?> <!--');
  const region = buildMapRegion();
  const comment = region.split('<script>\n')[1].split('*/')[0];
  assert.ok(comment.includes('probe') && comment.includes('value'));
  assert.ok(!comment.includes('<'));
  once(region.toLowerCase(), '</script>');
});
