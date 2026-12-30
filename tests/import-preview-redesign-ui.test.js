const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const { indexLanguage } = require('./index-language');

const root = path.resolve(__dirname, '..');
const indexHtml = fs.readFileSync(path.join(root, 'index.html'), 'utf8');

test('common Import Preview provides Pencil 09 photo workbench and variant separation', () => {
  assert.match(indexHtml, /class="import-preview-layout"/);
  assert.match(indexHtml, /id="import-preview-photo-pane"/);
  assert.match(indexHtml, /data-import-variant/);
  assert.match(indexHtml, /\.import-preview-sheet\[data-import-variant="photo"\][\s\S]*grid-template-columns:\s*270px\s+minmax\(0,\s*1fr\)\s+430px/);
  assert.match(indexHtml, /\.import-preview-sheet\[data-import-variant="(?:csv|geojson)"\][^}]*#import-preview-photo-pane[^}]*display:\s*none/);
  assert.match(indexHtml, /sourceType === 'multi-photo'[\s\S]*'photo'/);
  assert.match(indexHtml, /sourceType === 'csv'[\s\S]*'csv'/);
  assert.match(indexHtml, /sourceType === 'geojson'[\s\S]*'geojson'/);
});

test('Import Preview has five status filters and required common actions', () => {
  for (const [language, column] of [['ja', 1], ['en', 2]]) {
    const html = indexLanguage(language).markup(indexHtml);
    for (const row of [
      ['all', '全件', 'All'],
      ['needs-review', '要確認', 'Needs review'],
      ['processing', '登録中', 'Registering'],
      ['succeeded', '登録済み', 'Registered'],
      ['failed', '失敗', 'Failed']
    ]) {
      const button = html.match(new RegExp('data-import-filter="' + row[0] + '"[^>]*>.*?</button>'))[0];
      assert.ok(button.includes('aria-pressed="' + (row[0] === 'all') + '"'));
      assert.ok(button.includes('<span>' + row[column] + '</span>'), row[0]);
    }
    for (const row of [
      ['preset-apply-selected', '選択項目へ適用', 'Apply to selected'],
      ['preset-apply-all', 'すべてへ適用', 'Apply to all'],
      ['discard', '取込を破棄', 'Discard import'],
      ['retry', '再試行', 'Retry'],
      ['resume', '残りを再開', 'Resume remaining items']
    ]) {
      const button = html.match(new RegExp('id="import-preview-' + row[0] + '"[^>]*>([^<]+)</button>'));
      assert.equal(button[1], row[column], row[0]);
    }
    const primary = html.match(/id="import-preview-primary"[\s\S]*?<\/button>/)[0];
    const action = language === 'ja' ? '取込' : 'Import';
    assert.ok(primary.endsWith('<span class="action-label">' + action + '</span></button>'));
  }
});

test('photo editor and explicit route-time matching use product language', () => {
  for (const [language, column] of [['ja', 1], ['en', 2]]) {
    const { markup, DtpI18n } = indexLanguage(language);
    const preview = markup(indexHtml).match(/<div id="import-preview-overlay"[\s\S]*?<div id="track-import-preview-overlay"/)[0];
    for (const row of [
      ['import-preview-edit-title', 'タイトル', 'Title'],
      ['import-preview-edit-description', '説明', 'Description'],
      ['import-preview-edit-captured-at', '撮影日時', 'Time taken'],
      ['import-preview-edit-tags', 'タグ', 'Tags'],
      ['import-preview-color-label', '色', 'Color'],
      ['import-preview-icon-label', 'アイコン', 'Icon'],
      ['import-preview-edit-status', '状態', 'Status'],
      ['import-preview-edit-lat', '緯度', 'Latitude'],
      ['import-preview-edit-lng', '経度', 'Longitude'],
      ['multi-photo-track-match-title', '保存済みルートから写真の位置を推定', 'Estimate photo locations from saved routes'],
      ['multi-photo-track-select', '保存済みルート', 'Saved routes'],
      ['multi-photo-track-utc-offset', '写真のタイムゾーン（+09:00形式）', 'Photo time zone (e.g. +09:00)'],
      ['multi-photo-track-clock-correction', 'カメラ時計補正（秒）', 'Camera clock correction (seconds)'],
      ['multi-photo-track-max-gap', '最大補間間隔', 'Maximum interpolation gap'],
      ['multi-photo-track-endpoint-tolerance', '端点許容時間', 'Endpoint tolerance'],
      ['multi-photo-track-run', '照合する', 'Match'],
      ['multi-photo-track-apply', '選択した写真へ位置を適用', 'Apply locations to selected photos'],
      ['multi-photo-track-clear', '照合結果をクリア', 'Clear matches']
    ]) {
      const label = preview.match(new RegExp('(?:for|id)="' + row[0] + '"[^>]*>([^<]+)<'));
      assert.equal(label[1], row[column], row[0]);
    }
    assert.match(preview, /for="import-preview-edit-links">URL /);
    assert.equal(DtpI18n.t('import.preview.unknown'), language === 'ja'
      ? '保存結果を確認できませんでした。「再試行」で保存状況を確認してください。'
      : 'Could not confirm the save. Select Retry to check the save status.');
    assert.doesNotMatch(preview, /response loss|idempotency|ジョブ状態|current revision/);
  }
});

test('Pencil 10 preparation and result states remain available without changing ImportJob statuses', () => {
  const start = indexHtml.indexOf('function renderMultiPhotoPreparationProgress(');
  const end = indexHtml.indexOf('function resetMultiPhotoPreparationView(', start);
  assert.ok(start >= 0 && end > start);
  for (const [language, column] of [['ja', 1], ['en', 2]]) {
    const { markup, DtpI18n, vm } = indexLanguage(language);
    const html = markup(indexHtml);
    assert.match(html, /id="import-preview-retry"[^>]*disabled[^>]*>[^<]+<\/button>/);
    assert.match(html, /id="import-preview-resume"[^>]*disabled[^>]*>[^<]+<\/button>/);
    const title = html.match(/id="multi-photo-preparation-title"[^>]*>([^<]+)/)[1];
    assert.equal(title, language === 'ja' ? '写真準備中' : 'Preparing photos');
    const elements = {};
    const context = {
      state: { multiPhotoImport: {}, pinPhotoAttach: {} },
      document: { getElementById(id) { return elements[id] ??= {}; } }
    };
    vm.runInNewContext(indexHtml.slice(start, end), context);
    context.renderMultiPhotoPreparationProgress({ total: 1, processing: 1, filename: 'photo.heic' });
    assert.equal(elements['multi-photo-preparation-status'].textContent, language === 'ja' ? 'HEIC変換中' : 'Converting HEIC');
    for (const row of [
      ['cancelling', 'キャンセル中', 'Canceling'],
      ['partial', '一部失敗', 'Some items failed'],
      ['complete', '完了', 'Complete'],
      ['review', '要確認', 'Needs review', 'queued'],
      ['saving', '登録中', 'Saving', 'processing'],
      ['saved', '登録済み', 'Saved', 'succeeded'],
      ['failed', '失敗', 'Failed', 'failed']
    ]) {
      if (row[3]) assert.match(indexHtml, new RegExp(row[3] + ":\\s*'import\\.preview\\." + row[0] + "'"));
      assert.equal(DtpI18n.t('import.preview.' + row[0]), row[column]);
    }
  }
});
