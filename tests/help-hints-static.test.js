const { DtpI18n, labelsIn, markup } = require('./index-language').indexLanguage('ja');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');

const root = path.resolve(__dirname, '..');
const indexHtml = markup(fs.readFileSync(path.join(root, 'index.html'), 'utf8'));
const sharedHtml = fs.readFileSync(path.join(root, 'shared.html'), 'utf8');
const pageLanguage = require('./shared-i18n-harness');
const sharedJa = pageLanguage('shared', 'ja');
const sharedEn = pageLanguage('shared', 'en');
const sharedHelp = sharedHtml.match(/<div class="help-content">([\s\S]*?)<\/div>/)[1];

function sharedHelpText(language) {
  return sharedHelp.replace(/ data-i18n="([^"]+)">[^<]*/g, (_, id) => '>' + language.t(id));
}

function assertIncludes(source, needle, message) {
  assert.ok(source.includes(needle), message || `Expected source to include ${needle}`);
}

function sourceFunctionBody(source, name) {
  const index = source.indexOf(`function ${name}`);
  assert.notEqual(index, -1, `Expected function ${name} to exist`);
  const openIndex = source.indexOf('{', index);
  assert.notEqual(openIndex, -1, `Expected function ${name} to have a body`);
  let depth = 0;
  for (let i = openIndex; i < source.length; i += 1) {
    const char = source[i];
    if (char === '{') depth += 1;
    if (char === '}') depth -= 1;
    if (depth === 0) return source.slice(openIndex + 1, i);
  }
  assert.fail(`Could not parse function ${name}`);
}

test('index help panel is available from the topbar and explains core concepts', () => {
  assertIncludes(indexHtml, '<button id="help-open-btn"');
  assertIncludes(indexHtml, '<div id="help-overlay" class="sheet-overlay"');
  assertIncludes(indexHtml, '<button id="help-close" class="ghost-btn" type="button">閉じる</button>');
  assertIncludes(indexHtml, 'dtp-help-seen-v112');

  ['基本', '編集モード', '未配置ピン', 'ルート', '共有リンク'].forEach((heading) => {
    assertIncludes(indexHtml, `<h3>${heading}</h3>`);
  });
  assertIncludes(indexHtml, '地図上のピンを押すと詳細を確認できます。');
  assertIncludes(indexHtml, '閲覧モードでは編集操作はできません。');
  assertIncludes(indexHtml, 'ピンを挿さずに説明用データとして残す用途もあります。');
  assertIncludes(indexHtml, '道路表示と直線表示を切り替えできます。');
  assertIncludes(indexHtml, 'ピンそのものをルート所属ピンだけに限定する設定ではありません。');

  const openBody = sourceFunctionBody(indexHtml, 'openHelpPanel');
  assertIncludes(openBody, "openOverlay('help-overlay');");
  assertIncludes(openBody, 'rememberHelpSeen();');
  assertIncludes(indexHtml, "document.getElementById('help-open-btn').addEventListener('click', openHelpPanel);");
  assertIncludes(indexHtml, "document.getElementById('help-close').addEventListener('click', closeHelpPanel);");
});

for (const [page, help] of [
  ['index', indexHtml.match(/<div class="help-content">([\s\S]*?)<\/div>/)[1]],
  ['shared', sharedHelpText(sharedJa)]
]) {
  test(page + ' help explains pin audio access, manual playback and retry', () => {
    assertIncludes(help, 'Enterまたはスペースキー');
    assertIncludes(help, '地点パネルの「音声を再生」');
    assertIncludes(help, '「再生ボタンを押してください」');
    assertIncludes(help, 'プレーヤーの再生ボタン');
    assertIncludes(help, '「音声を再生できませんでした」');
    assertIncludes(help, '「再試行」');
    if (page === 'shared') {
      assertIncludes(help, '有効な共有リンク');
      assert.equal(help.includes('EDIT_URL'), false);
      const english = sharedHelpText(sharedEn);
      assertIncludes(english, 'Enter or Space');
      assertIncludes(english, '“Play audio” in the pin panel');
      assertIncludes(english, 'use the play button on the player');
      assertIncludes(english, 'If playback fails, select “Retry”');
      assert.doesNotMatch(sharedHelp + english, /EDIT_URL/);
    } else {
      assertIncludes(help, '編集画面とプレビュー');
      assertIncludes(help, '通常URL');
      assertIncludes(help, 'トリミングや変更は編集画面だけ');
      assert.doesNotMatch(help, /通常URLでは音声を再生できません/);
      const english = require('./index-language').indexLanguage('en').DtpI18n.t('view.helpPinAudio');
      assert.match(english, /regular URL.*preview.*Play audio.*edit mode only/i);
    }
  });
}

test('both share warnings disclose regular access to all pin audio', () => {
  const english = require('./index-language').indexLanguage('en').DtpI18n;
  for (const id of ['edit.shareAccessWarning', 'edit.shareLinkWarning']) {
    assert.match(english.t(id), /entire map.*all pin audio.*regular URL/);
    assert.match(DtpI18n.t(id), /通常URL.*地図全体.*すべてのピンの音声/);
  }
});

test('index share route wording describes visible routes without changing filtering behavior', () => {
  assertIncludes(indexHtml, '<div class="form-label">表示するルート</div>');
  assertIncludes(indexHtml, 'ルート選択は線の表示対象。ピンの絞り込みはタグと色');
  const routes = sourceFunctionBody(indexHtml, 'formatShareLinkRouteTargets');
  assertIncludes(labelsIn(routes), 'なし');
  assertIncludes(labelsIn(routes), '削除済みルート');
  assertIncludes(sourceFunctionBody(indexHtml, 'renderShareLinks'), 'edit.restoredRoutes');
  assertIncludes(DtpI18n.t('edit.restoredRoutes'), '再び有効にすると表示されるルート');
  assert.equal(indexHtml.includes('表示するルート: すべて'), false);
  assert.equal(indexHtml.includes('<div class="form-label">対象ルート</div>'), false);
});

test('shared help panel is read-only focused and available from the topbar', () => {
  assertIncludes(sharedHtml, '<button id="shared-help-open-btn"');
  assertIncludes(sharedHtml, '<div id="shared-help-overlay" class="sheet-overlay"');
  const close = sharedHtml.match(/<button id="shared-help-close"[^>]*>[^<]*<\/button>/)[0];
  assertIncludes(close, 'class="ghost-btn" type="button"');
  assertIncludes(close, 'data-shared-initial-focus');
  assertIncludes(close, 'data-i18n-title="shared.close"');
  assertIncludes(close, 'title="Close"');
  assertIncludes(close, 'data-i18n="shared.close">Close</button>');
  assert.equal(sharedJa.t('shared.close'), '閉じる');
  assert.equal(sharedEn.t('shared.close'), 'Close');
  assertIncludes(sharedHtml, 'dtp-shared-help-seen-v112');

  const help = sharedHelpText(sharedJa);
  const english = sharedHelpText(sharedEn);
  ['このページは閲覧専用', 'ピン', '検索・絞り込み', 'ルート', 'キーボード操作', '注意'].forEach((heading) => {
    assertIncludes(help, `<h3>${heading}</h3>`);
  });
  assertIncludes(help, 'ピンの追加・編集・削除はできません。');
  assertIncludes(help, '地図上のピンや一覧のピンを押すと詳細を表示できます。');
  assertIncludes(help, 'ルートカードの表示ボタンで「道路 / 直線 / 非表示」を切り替えできます。');
  assertIncludes(help, '説明用の未所属ピンが表示されることがあります。');
  assertIncludes(english, '<h3>This map is read-only</h3>');
  assertIncludes(english, 'You cannot add, edit or delete pins.');
  assertIncludes(english, 'Select a pin on the map or in the list to view details.');
  assertIncludes(english, 'switch between Road, Straight and Hidden');
  assertIncludes(english, 'Pins outside the shared routes may appear for context.');

  const openBody = sourceFunctionBody(sharedHtml, 'openSharedHelpPanel');
  assertIncludes(openBody, "openSharedHelpOverlay();");
  assertIncludes(openBody, 'rememberSharedHelpSeen();');
  assertIncludes(sharedHtml, "document.getElementById('shared-help-open-btn').addEventListener('click', openSharedHelpPanel);");
  assertIncludes(sharedHtml, "document.getElementById('shared-help-close').addEventListener('click', closeSharedHelpPanel);");
});

test('help panels and lightweight hints support non-intrusive dismissal', () => {
  assertIncludes(indexHtml, "'help-overlay'");
  const mainEscapeBody = sourceFunctionBody(indexHtml, 'dispatchEscape');
  assertIncludes(mainEscapeBody, "document.getElementById('help-overlay')");
  assertIncludes(mainEscapeBody, "dismissOverlayById('help-overlay');");
  assertIncludes(sourceFunctionBody(indexHtml, 'dismissOverlayById'), "return closeHelpPanel();");
  const mainKeydownBody = sourceFunctionBody(indexHtml, 'handleGlobalKeydown');
  assertIncludes(mainKeydownBody, 'dispatchEscape()');
  assertIncludes(mainKeydownBody, 'event.stopPropagation();');
  assertIncludes(indexHtml, 'ルートの表示/非表示は閲覧中でも切り替えできます。');

  const sharedEscapeBody = sourceFunctionBody(sharedHtml, 'dispatchSharedEscape');
  assertIncludes(sharedEscapeBody, "record.id === 'shared-help-overlay'");
  assertIncludes(sharedEscapeBody, 'closeSharedHelpPanel();');
  const sharedKeydownBody = sourceFunctionBody(sharedHtml, 'handleSharedGlobalKeydown');
  assertIncludes(sharedKeydownBody, 'dispatchSharedEscape()');
  assertIncludes(sharedKeydownBody, 'event.stopPropagation();');
  assertIncludes(sharedHelpText(sharedJa), 'ピンは検索・タグ・色で絞り込めます。');
  assertIncludes(sharedHelpText(sharedEn), 'filter by tag or color');
  assertIncludes(sharedHtml, 'class="shared-inline-help" data-i18n="shared.routeHint"');
  assert.equal(sharedJa.t('shared.routeHint'), 'ルートのボタンで 道路 / 直線 / 非表示 を切り替えできます。');
  assert.equal(sharedEn.t('shared.routeHint'), 'Use a route button to switch between Road, Straight and Hidden.');
});
