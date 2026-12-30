const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const { indexLanguage } = require('./index-language');

const root = path.resolve(__dirname, '..');
const indexHtml = fs.readFileSync(path.join(root, 'index.html'), 'utf8');

function countId(id) {
  return (indexHtml.match(new RegExp(`id=["']${id}["']`, 'g')) || []).length;
}

test('Drive photo import has one Inbox photo list and a persistent archive notice', () => {
  assert.equal(/drive-photo-import-(?:folder-|parent|current-|root-|location)/.test(indexHtml), false);
  assert.match(indexHtml, /class="drive-photo-import-workbench"/);
  for (const [language, heading, source, limits, hide, notice] of [
    ['ja', '取込待ちの写真', '取込元', '1〜20枚 • 1枚15MBまで • 合計100MBまで', '取込済みの写真を表示しない',
      '登録成功後、表示用の管理JPEGを作成し、元写真はoriginalフォルダへ移動します。元写真自体は削除・変換しません。'],
    ['en', 'Photos awaiting import', 'Source', '1–20 photos • 15 MB each • 100 MB total', 'Hide imported photos',
      'After registration, a JPEG is created for display and the original moves to the original folder without deletion or conversion.']
  ]) {
    const html = indexLanguage(language).markup(indexHtml);
    const overlay = html.match(/<div id="drive-photo-import-overlay"[\s\S]*?<div id="settings-overlay"/)[0];
    assert.equal(overlay.match(/id="drive-photo-import-photo-heading"[^>]*>([^<]+)/)[1], heading);
    assert.ok(overlay.includes('<span>' + source + '</span>'));
    assert.doesNotMatch(overlay, /管理用コピーの保存先|managed copy destination/i);
    assert.equal(overlay.match(/id="drive-photo-import-storage-note"[^>]*>([^<]+)/)[1], notice);
    assert.match(overlay, /id="drive-photo-import-confirm"[^>]*aria-describedby="[^"]*\bdrive-photo-import-storage-note\b/);
    assert.ok(overlay.includes('>' + limits + '<'));
    assert.equal(overlay.match(/id="drive-photo-import-hide-imported"[^>]*>\s*<span>([^<]+)/)[1], hide);
  }
  assert.doesNotMatch(indexHtml, /drive-photo-import-consent/);

  [
    'drive-photo-import-source-name', 'drive-photo-import-photo-empty',
    'drive-photo-import-photo-list', 'drive-photo-import-photo-count',
    'drive-photo-import-hide-imported', 'drive-photo-import-selection-count',
    'drive-photo-import-selection-size', 'drive-photo-import-status',
    'drive-photo-import-error', 'drive-photo-import-confirm'
  ].forEach((id) => assert.equal(countId(id), 1, id));
  assert.match(indexHtml, /id="drive-photo-import-photo-count"[^>]*aria-live="polite"/);
  assert.match(indexHtml, /id="drive-photo-import-hide-imported"[^>]*type="checkbox"/);
  assert.match(indexHtml, /drive-photo-import-badge/);
});

test('Drive dialog keeps its footer fixed while the photo list scrolls at desktop and mobile sizes', () => {
  assert.match(indexHtml, /\.drive-photo-import-workbench\s*\{[^}]*min-height:\s*0[^}]*overflow:\s*hidden/s);
  assert.match(indexHtml, /#drive-photo-import-photo-list\s*\{[^}]*overflow-y:\s*auto/);
  assert.match(indexHtml, /\.drive-photo-import-footer-actions\s*\{[^}]*flex-wrap:\s*nowrap/s);
  assert.match(indexHtml, /@media \(max-width:\s*900px\)[\s\S]*?\.drive-photo-import-footer-actions\s*\{[^}]*flex-wrap:\s*wrap/);
  assert.match(indexHtml, /@media \(max-width:\s*900px\) and \(max-height:\s*600px\)[\s\S]*?\.drive-photo-import-workbench\s*\{[^}]*minmax\(0,\s*1fr\)/);
});

test('Drive workbench keeps Inbox loading, empty, limit and independent destination controls', () => {
  assert.match(indexHtml, /id="drive-photo-import-status"[^>]*aria-live="polite"/);
  assert.match(indexHtml, /drive-photo-import-limit-status/);
  assert.match(indexHtml, /id="folder-back-btn"/);
  assert.match(indexHtml, /withGAS\('getRootFolderContents', withEditToken\(/);
  assert.match(indexHtml, /withGAS\('navigateToFolder', withEditToken\(\{ folderId: folderId \}\)/);
  assert.match(indexHtml, /sourceState\.rootFolderId\s*=\s*validated\.folder\.id/);
  assert.doesNotMatch(indexHtml, /getTargetFolderLabel/);
  assert.match(indexHtml, /resolvedTargetFolderId[\s\S]*?driveSourceState\.rootFolderId/);
  assert.doesNotMatch(indexHtml, /if\s*\(\s*!driveSourceImport\s*&&/);
  assert.doesNotMatch(
    indexHtml.match(/<div id="drive-photo-import-overlay"[\s\S]*?<div id="settings-overlay"/)[0],
    /マイドライブ|Drive ID|owner|permission|完全path/
  );
});
