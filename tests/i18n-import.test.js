const assert = require('node:assert/strict');
const fs = require('node:fs');
const test = require('node:test');
const vm = require('node:vm');
const importLanguage = require('./import-i18n-harness');

function load(language) {
  const context = {
    DtpI18n: importLanguage(language), URL, crypto: require('node:crypto'),
    PIN_COLORS: [{ hex: '#e53935', csvName: 'red', label: '赤' }],
    PIN_ICONS: [{ id: 'default', label: '標準' }]
  };
  const source = ['import-job', 'pin-interchange'].map(name =>
    fs.readFileSync(require.resolve('../src/client/' + name + '.js'), 'utf8')).join('\n');
  return vm.runInNewContext(source + '\n[CsvPinInterchangeCore, GeoJsonPinInterchangeCore]', context);
}

test('CSV and GeoJSON keep user data and canonical status across packs and reject unknown status', () => {
  const pin = { id: 'a', title: '写真 <b>', lat: 35.25, lng: 139.5, status: '対応中',
    tags: ['保留'], eventAt: '2026-01-02T03:04:05', color: '#e53935', icon: 'default' };
  const baseline = load('none').map(core => core.serializePins([pin]));
  for (const language of ['en', 'ja', 'none']) {
    load(language).forEach((core, index) => {
      const output = core.serializePins([pin]);
      assert.equal(output, baseline[index]);
      assert.match(output, /in_progress/);
      const read = status => core.buildImportJob(output.replace('in_progress', status)).items[0];
      const item = read('対応中');
      assert.equal(item.uploadStatus, 'queued', item.error);
      assert.equal(item.status, 'in_progress');
      assert.equal(item.title, pin.title);
      assert.equal(item.tags[0], pin.tags[0]);
      assert.equal(item.capturedAt, pin.eventAt);
      assert.equal(item.lat, pin.lat);
      assert.equal(item.lng, pin.lng);
      const invalid = read('unknown');
      assert.equal(invalid.uploadStatus, 'failed');
      assert.match(invalid.error, language === 'ja' ? /状態/ : /status/);
    });
  }
});

test('completion messages use item kind and cover zero, one and many', () => {
  for (const language of ['en', 'ja', 'none']) {
    const i18n = importLanguage(language);
    for (const count of [0, 1, 2]) {
      for (const kind of ['pin', 'photo']) {
        const noun = kind === 'pin' ? 'ピン' : '写真';
        assert.equal(i18n.t('import.preview.' + kind + 's', { count }), language === 'ja'
          ? count + '件の' + noun + 'を登録しました'
          : 'Saved ' + count + ' ' + kind + (count === 1 ? '' : 's'));
      }
    }
  }
});
