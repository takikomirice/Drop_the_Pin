const {test}=require('node:test');
const assert=require('node:assert/strict');
const vm=require('node:vm');
const fs=require('node:fs');
function render(token, debug=false) {
  const ctx={};vm.createContext(ctx);
  vm.runInContext(fs.readFileSync('Code.js','utf8'),ctx);
  return vm.runInContext('typeof prepareIndexTemplate_ === "function" ? prepareIndexTemplate_(source, token, debug) : source',Object.assign(ctx,{
    source:'<script>window.__STARTUP_DEBUG__ = false;</script><main>map</main>\n  <? if (editToken) { ?>\n<template data-dtp-audio-editor-boundary="start"></template><div>editor</div><template data-dtp-audio-editor-boundary="end"></template>\n  <? } ?>',token,debug
  }));
}
test('index HTML never emits literal editor directives to an authorized viewer',()=>{
  const html=render('valid-issued-token');assert.ok(html.includes('<div>editor</div>'));assert.ok(!html.includes('<?'));
});
test('startup diagnostics honors the outer URL only with an issued edit token',()=>{
  assert.ok(render('valid',true).includes('window.__STARTUP_DEBUG__ = true;'));
  assert.ok(render('',true).includes('window.__STARTUP_DEBUG__ = false;'));
  assert.ok(render('valid',false).includes('window.__STARTUP_DEBUG__ = false;'));
});
test('index HTML excludes editor code for a viewer without an issued edit token',()=>{
  const html=render('');assert.ok(html.includes('<main>map</main>'));assert.ok(!html.includes('<div>editor</div>'));assert.ok(!html.includes('<?'));
});

function loadServer(index) {
  const api = {
    ...require('./legacy-access-fixture').legacyServices,
    HtmlService: {
      createTemplateFromFile: name => ({ getRawContent: () => name === 'index' ? index : '' }),
      createHtmlOutputFromFile: () => ({ getContent: () => index }),
      createTemplate: source => ({
        evaluate: () => ({
          setTitle() { return this; },
          addMetaTag() { return this; },
          setXFrameOptionsMode() { return source; }
        })
      }),
      XFrameOptionsMode: { ALLOWALL: 1 }
    },
    CacheService: { getScriptCache: () => ({ get: key => key === 'EDIT_TOKEN_test' ? '1' : null }) }
  };
  vm.runInNewContext(fs.readFileSync('Code.js', 'utf8'), api);
  api.getConfiguredWebAppUrl_ = () => '';
  return api;
}

test('doGet selects the dictionary from the issued token and the actual page only', () => {
  const index = fs.readFileSync('index.html', 'utf8');
  for (const [view, token, expected] of [
    ['index', '', 'view'], ['index', 'issued', 'edit'], ['shared', 'issued', 'shared']
  ]) {
    const api = loadServer(index);
    const template = api.HtmlService.createTemplate('');
    const read = api.HtmlService.createTemplateFromFile;
    api.HtmlService.createTemplateFromFile = name => name === 'shared' ? template : read(name);
    api.HtmlService.createTemplate = () => template;
    api.issueEditTokenFromRequest_ = () => token;
    api.dtpLanguagePack_ = () => ({
      language: 'ja', label: '日本語', messages: [['audio.play', '</script><script>alert(1)</script>']]
    });
    const getJson = api.getI18nJson_;
    const scopes = [];
    api.getI18nJson_ = scope => { scopes.push(scope); return getJson(scope); };
    api.doGet({ parameter: { view, mode: 'edit', scope: 'edit', i18nJson: 'untrusted' } });
    assert.deepEqual(scopes, [expected]);
    assert.equal(template.editToken, expected === 'edit' ? token : '');
    assert.doesNotMatch(template.i18nJson, /[<>&]/);
    const bundle = JSON.parse(template.i18nJson);
    assert.equal(bundle.en['audio.play'], 'Play audio');
    assert.equal(bundle.pack.messages['audio.play'], '</script><script>alert(1)</script>');
  }
});

for (const [label, newline] of [['LF', '\n'], ['CRLF', '\r\n']]) {
  const index = fs.readFileSync('index.html', 'utf8').replace(/\r?\n/g, newline);
  test(label + ' generated index opens at the doctype without the private audio prefix', () => {
    const api = loadServer(index);
    const page = api.doGet({ parameter: {} });
    assert.ok(page.startsWith('<!DOCTYPE html>'));
    assert.ok(!/AUDIO_VENDOR_BUNDLE_|globalThis\.Mediabunny=|data-dtp-audio-editor-boundary/.test(page));
    const location = api.locateAudioVendorBundleInIndex_(index);
    assert.equal(location.startIndex, 0);
    assert.equal(location.endIndex, index.indexOf('AUDIO_VENDOR_BUNDLE_END'));
    assert.equal(location.documentStartIndex, index.indexOf('<!DOCTYPE html>'));
    assert.ok(api.stripAudioVendorBundleFromIndex_(index) === index.slice(index.indexOf('<!DOCTYPE html>')));
  });

  test(label + ' authenticated audio fetch preserves and loads the generated script verbatim', () => {
    const api = loadServer(index);
    assert.throws(() => api.getAudioVendorBundle({}), /EDIT_ACCESS_DENIED/);
    const { source, version } = api.getAudioVendorBundle({ __editToken: 'test' });
    assert.equal(version, '1.50.8');
    const start = index.indexOf('<script>') + '<script>'.length + newline.length;
    assert.ok(source === index.slice(start, index.indexOf('</script>') - newline.length));
    const client = { TextEncoder, TextDecoder };
    vm.runInNewContext(source, client);
    assert.equal(typeof client.Mediabunny.canEncodeAudio, 'function');
    assert.equal(typeof client.MediabunnyMp3Encoder.registerMp3Encoder, 'function');
  });
}

test('CRLF support keeps malformed boundaries and invalid vendor APIs out of both routes', () => {
  const start = 'AUDIO_VENDOR_BUNDLE_START';
  const end = 'AUDIO_VENDOR_BUNDLE_END';
  const source = 'globalThis.Mediabunny={};globalThis.MediabunnyMp3Encoder={};';
  const index = [start, '<script>', source, '</script>', end, '<!DOCTYPE html>'].join('\r\n');
  const invalid = [
    index.replace(start, ''), index.replace(end, ''), index + start, index + end,
    index.replace('<script>', '<script defer>'), index.replace('</script>', '</script >'),
    index.replace('\r\n', '\r'), index.replace('<script>\r\n', '<script>\u2028'),
    index.replace('\r\n</script>', '\r\r\n</script>'), index.replace('</script>\r\n', '</script>\r'),
    index.replace('\r\n<!DOCTYPE', '\r\n\r\n<!DOCTYPE'), index.replace('\r\n<!DOCTYPE', '\r<!DOCTYPE'),
    index.replace(source, ''), index.replace(source, source + '</ScRiPt>'),
    index.replace(source, source + source), index.replace(source, 'globalThis.Mediabunny={};')
  ];
  for (const malformed of invalid) {
    const api = loadServer(malformed);
    assert.throws(() => api.doGet({ parameter: {} }), /vendor/i);
    assert.throws(() => api.getAudioVendorBundle({ __editToken: 'test' }), /vendor/i);
  }
});

test('only normal viewer pages receive a capability for general journey reads', () => {
  const index = fs.readFileSync('index.html', 'utf8');
  for (const view of ['index', 'share', 'shared']) {
    const api = loadServer(index);
    const template = api.HtmlService.createTemplate('');
    const read = api.HtmlService.createTemplateFromFile;
    api.HtmlService.createTemplateFromFile = name => name === 'shared' ? template : read(name);
    api.HtmlService.createTemplate = () => template;
    api.issueEditTokenFromRequest_ = () => '';
    let issued = 0;
    api.issueJourneyToken_ = () => { issued++; return 'synthetic'; };
    api.doGet({ parameter: { view } });
    assert.equal(issued, view === 'index' ? 1 : 0);
    assert.equal(!!template.journeyToken, view === 'index');
  }
});
