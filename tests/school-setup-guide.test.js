const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');

const read = file => fs.readFileSync(path.join(__dirname, '..', file), 'utf8');
const sources = ['Code.js', 'index.html', 'shared.html', 'style.html'];
for (const [lang, suffix, anchor, legacy] of [
  ['ja', '.ja', 'メンバー方式', '新しい地図を作る'],
  ['en', '', 'member-access', 'Create a map']
]) {
  test(lang + ' separates member setup, classroom controls and migration from legacy setup', () => {
    const file = 'docs/guide' + suffix + '.md';
    const page = read(file).replaceAll('\r\n', '\n');
    const heading = lang === 'ja' ? anchor : 'Member access';
    assert.ok(read('README' + suffix + '.md').includes('(' + file + '#' + anchor + ')'));
    const section = page.split('## ' + heading + '\n')[1]?.split(/^## /m)[0];
    assert.ok(section && page.indexOf('## ' + heading) < page.indexOf('### ' + legacy));
    const labels = new Map(JSON.parse(read('src/i18n/edit.' + lang + '.json')));
    for (const id of ['setup', 'start', 'manage', 'newGroup', 'batch', 'review', 'register',
      'preview', 'self', 'group', 'all', 'pause', 'resume', 'migrationConfirm']) {
      const label = labels.get('edit.members.' + id).replace('{count}', '35');
      assert.ok(section.includes(label), label);
    }
    for (const item of ['bindContainer_()', '/exec', '○', 'DEVELOPMENT.md#', '35']) assert.ok(section.includes(item), item);
    assert.match(section, lang === 'ja' ? /本人.*確認でき.*閲覧のみ/ : /identity.*unavailable.*view.only/i);
    assert.match(section, lang === 'ja' ? /6時間以上.*失効/ : /at least 6 hours.*expir/i);
    assert.match(section, lang === 'ja' ? /photos.*直下.*原本.*共有/ : /directly.*photos.*originals.*shared/i);
    assert.match(section, lang === 'ja' ? /\| オーナー \| 管理者 \| 編集者 \| 閲覧者 \|/ : /\| Owner \| Administrator \| Editor \| Viewer \|/);
    assert.doesNotMatch(section, /@|editKey=|EDIT_URL|EDIT_KEY/);
  });
}

test('installer guide distinguishes recovery checkpoints and private migration steps', () => {
  const guide = read('docs/DEVELOPMENT.md');
  for (const stage of ['creating', 'folder', 'sheets', 'verified', 'retiring', 'preparing', 'review', 'confirmed', 'waiting', 'finishing', 'complete']) {
    assert.ok(guide.includes('`' + stage + '`'), stage);
  }
  for (const name of ['bindContainer_', 'recoverWebSetup_', 'startAccessMigration_', 'recordLegacyShutdown_', 'finishAccessMigration_', 'resumeAccessMigration_']) {
    assert.ok(guide.includes(name + '()'), name);
  }
  assert.match(guide, /photos.*直下/);
  assert.match(guide, /名簿.*手編集/);
  assert.match(guide, /設置者.*変更.*停止/);
  assert.match(guide, /\| 完了側 \| 完了側 \| `finishing` \|/);
  assert.match(guide, /\| 完了側 \| 移行中 \| `complete` \|/);
});

for (const guide of ['docs/guide.md', 'docs/guide.ja.md']) {
  const readme = read(guide);
  test(guide + ' names the actual spreadsheet commands and the media guide', () => {
    const lang = guide === 'docs/guide.md' ? 'en' : 'ja';
    const messages = new Map(JSON.parse(read('src/i18n/server.' + lang + '.json')));
    for (const command of ['setup', 'language', 'notes', 'url', 'key']) {
      const label = messages.get('server.menu.' + command);
      assert.ok(readme.includes(messages.get('server.menu.settings') + ' → ' + label), label);
    }
    assert.ok(readme.includes(messages.get('server.menu.settings') + ' → ' + messages.get('server.migration.review')));
    assert.ok(readme.includes('Place files directly here.txt'));
    assert.match(readme, lang === 'en' ? /owner.*Update sheet notes.*column C.*A1:P1/i : /所有者.*シートの説明を更新.*C列.*A1:P1/);
  });
  const copyRow = file => readme.split('\n').find(line => line.startsWith('|') && line.includes('`' + file + '`'));

  test(guide + ' school copy table matches the beginning and end of each distributed source', () => {
    for (const file of [...sources, 'Ja.js']) {
      const row = copyRow(file);
      assert.ok(row, file + ' missing from copy table');
      const [start, end] = row.split('|').slice(-3, -1).map(cell => cell.trim().replaceAll('`', ''));
      const source = read(file).trim().replace(/\s+/g, ' ');
      assert.ok(start && source.startsWith(start), file + ' start marker: ' + start);
      assert.ok(end && source.endsWith(end), file + ' end marker: ' + end);
    }
  });

  test(guide + ' school guide shows the actual light text declaration and omits direct clasp push', () => {
    const declaration = read('style.html').match(/:root, \[data-theme="light"\] \{[^}]*?(--color-text: #[\da-f]+;)/i)[1];
    assert.ok(readme.includes('`' + declaration + '`'), declaration);
    assert.ok(!/\bclasp\s+push\b/.test(readme));
  });

  test(guide + ' school copy table includes a searchable interior marker from each distribution file', () => {
    for (const file of [...sources, 'Ja.js']) {
      const marker = copyRow(file).split('|')[4].trim().replaceAll('`', '');
      const lines = read(file).split(/\r?\n/);
      const position = lines.findIndex(line => line.includes(marker));
      assert.ok(position > lines.length / 4 && position < lines.length * 3 / 4, file + ': ' + marker);
    }
  });
}

const readme = read('docs/guide.ja.md');
const school = readme.split('## 主な機能')[0];
const intro = school.split('### 新しい地図を作る')[0];
const update = school.split('### 既存の地図を更新する')[1].split('### 色を変えて戻す')[0];

test('release and installation guides agree on the current kit and optional Japanese file', () => {
  const release = read('docs/RELEASE_NOTES.md').match(/^## (v[\d.]+)/m)[1];
  assert.equal(release, 'v' + JSON.parse(read('package.json')).version);
  const lock = JSON.parse(read('package-lock.json'));
  assert.equal(release, 'v' + lock.version);
  assert.equal(release, 'v' + lock.packages[''].version);
  for (const file of ['README.md', 'README.ja.md', 'docs/guide.md', 'docs/guide.ja.md']) {
    const page = read(file);
    assert.ok(page.includes(release), file);
    assert.doesNotMatch(page, /unreleased|未公開の候補版|未リリース|版番号は未確定/i);
    assert.ok(page.includes('Ja.js'), file);
  }
  assert.ok(intro.includes(release));
  assert.match(intro, /v2\.2\.0.*3本.*v3\.0\.0.*4本/);
  for (const file of sources) {
    assert.ok(intro.includes(file), file);
  }
  assert.match(school, /style\.html\.html.*両方.*削除/);
});

test('school updates require the complete current kit and restore all four sources together', () => {
  assert.match(update, /style\.html.*ない場合.*更新を止め/);
  assert.match(update, /退避.*4本.*貼り戻し.*マニフェスト.*保持.*\/dev/);
  assert.doesNotMatch(update, /足りない .*style\.html.*追加|旧版で参照しない/);
});

test('the development guide pairs a fresh review with the previous five-file backup', () => {
  const guide = read('docs/DEVELOPMENT.md');
  assert.doesNotMatch(guide, /--migrate|--restore/);
  assert.match(guide, /gas:push -- --reviewed \.codex-remote\/snapshot-OLDOLD\r?\n/);
  assert.match(guide, /gas:push -- --reviewed \.codex-remote\/snapshot-NEWNEW --rollback \.codex-remote\/snapshot-OLDOLD/);
  assert.match(guide, /push-snapshot-OLDOLD.*before.*applied/);
});

test('recipients know the limits of sharing and which failures can be retried', () => {
  const japanese = require('./shared-i18n-harness')('edit');
  for (const [id, label] of [['edit.disabledSharingStopped', '無効（共有停止中）'], ['edit.restoredRoutes', '再び有効にすると表示されるルート']]) {
    assert.ok(school.includes(label) && read('index.html').includes(id), label);
    assert.ok(japanese.t(id, { routes: 'A' }).includes(label), id);
  }
  assert.match(school, /タグ.*色.*指定しない.*未配置.*全ピン/);
  assert.match(school, /未配置.*一覧.*詳細を見る.*共有画面.*プレーヤー/);
  assert.match(intro, /生徒.*自分のみ/);
  assert.match(intro, /共有URL.*通常URL.*地図全体/);
  assert.match(intro, /失効.*アクセス.*別の地図/);
  assert.match(intro, /元のシート.*編集URL.*編集キー/);
  assert.match(school, /通常閲覧.*詳細画面.*音声.*写真を読み込みません/);
  assert.match(intro, /地図全体.*音声/);
  assert.match(school, /通信に失敗しました.*だけ.*再試行.*無効.*発行者/);
});

test('the school guide covers pin panel audio access and the two distinct playback recovery steps', () => {
  assert.match(school, /編集画面.*プレビュー.*共有画面.*「音声を再生」/);
  assert.match(school, /通常閲覧.*地点パネル.*「音声を再生」/);
  assert.match(school, /トリミング.*編集画面だけ/);
  assert.match(school, /通常閲覧.*6時間.*再読み込み/);
  const english = read('docs/guide.md');
  assert.match(english, /entire map.*audio/);
  assert.match(english, /regular view.*edit mode.*preview.*shared view.*Play audio.*pin panel/i);
  assert.match(english, /trim.*edit mode only/i);
  assert.match(english, /regular view.*6 hours.*reload/i);
  assert.doesNotMatch(english, /Regular viewing has no play button/);
  assert.match(school, /再生ボタンを押してください.*プレーヤー.*再生/);
  assert.match(school, /音声を再生できませんでした.*再試行/);
  assert.doesNotMatch(readme, /音声はピン詳細を開いたときだけ取得/);
  for (const [file, scope] of [['index.html', 'edit'], ['shared.html', 'shared']]) {
    const html = read(file);
    const japanese = require('./shared-i18n-harness')(scope);
    for (const [id, label] of [
      ['audio.play', '音声を再生'],
      ['common.audio.manual', '再生ボタンを押してください'],
      ['common.audio.failed', '音声を再生できませんでした'],
      ['common.retry', '再試行']
    ]) {
      assert.ok(html.includes(id), file + ': ' + id);
      assert.equal(japanese.t(id), label, file + ': ' + label);
    }
  }
});

test('only verified absence allows setup, lost receipts are rehearsed on private copies', () => {
  assert.match(update, /旧16・17列.*自動補完.*止め/);
  const development = read('docs/DEVELOPMENT.md');
  for (const key of ['expectedUpdatedAt', 'versions', 'expectedFileIds']) {
    assert.match(development, new RegExp(key + '.*必須'));
  }
  assert.doesNotMatch(development, /旧16・17列.*(不足列を補う|末尾を補完し、)/);
  assert.match(update, /共有フォルダ.*コピーを作成.*使いません/);
  assert.match(update, /バックアップ.*未導入.*初期設定.*「はい」/);
  assert.match(update, /空.*破損.*初期設定.*「いいえ」/);
  assert.match(update, /変更履歴.*以前の版.*コピーを作成.*非公開/);
  assert.match(update, /作業用コピー.*import_receipts.*だけ/);
  assert.match(update, /追加.*削除.*map_info.*pinId.*Drive.*重複.*追加列.*未処理/);
  assert.match(update, /復元も再送も.*止め/);
  for (const id of ['190843', '1218656']) {
    assert.ok(update.includes('https://support.google.com/docs/answer/' + id + '?hl=ja'));
  }
});

test('new school projects need an owner-only deployment before the first web app test', () => {
  const steps = school.split('#### 自分だけで開いて確かめる')[1].split('[Googleのウェブアプリ')[0];
  assert.match(steps, /1\. .*新しいデプロイ.*自分のみ.*中止/);
  assert.match(steps, /2\. .*デプロイをテスト.*\/dev/);
  assert.ok(steps.indexOf('新しいデプロイ') < steps.indexOf('デプロイをテスト'));
});

test('testing preserves the fixed deployment and a separate switch can be reversed', () => {
  assert.match(update, /デプロイをテスト.*\/dev.*\/exec.*変えません/);
  assert.match(update, /デプロイを管理.*同じデプロイ.*編集.*新バージョン/);
  assert.match(update, /同じデプロイ.*元のバージョン番号/);
  assert.ok(update.includes('https://developers.google.com/apps-script/concepts/deployments?hl=ja'));
});

test('lost save responses can be checked against the shipped draft receipt fields', () => {
  const code = read('Code.js');
  for (const term of ['map_info', 'import_receipts', 'save-map-pin', 'pinId', 'state', 'reserved', 'failed']) {
    assert.ok(code.includes(term) && school.includes(term), term);
  }
  assert.match(school, /保存.*仮のピン.*ドラッグ.*「配置」/);
  assert.match(school, /I列.*pinId.*UTC.*タイムゾーン/);
  assert.match(school, /旧画面.*記録.*残らない/);
});

test('bundled notice locations and client dependency versions match the distribution', () => {
  assert.ok(readme.includes('(THIRD_PARTY_NOTICES.md)'));
  for (const file of ['index.html', 'shared.html']) {
    const html = read(file);
    for (const term of ['MAP_EXPERIENCE_START', 'leaflet@1.9.4']) {
      assert.ok(html.includes(term) && readme.includes(term), file + ': ' + term);
    }
  }
  assert.ok(read('index.html').includes('LAME MP3 Encoder 3.100'));
  assert.match(readme, /AUDIO_VENDOR_BUNDLE_START.*LAME/);
});

test('school update checks the saved version before switching and resumes only after review', () => {
  const beforeSwitch = update.split('#### 4')[0];
  const switchStep = update.split('#### 4')[1];
  assert.match(beforeSwitch, /\/dev.*ピン.*ルート.*共有.*照合/);
  assert.doesNotMatch(beforeSwitch, /再開します/);
  assert.match(switchStep, /全タブ.*再開します/);
  assert.match(beforeSwitch, /見出しだけ.*件数.*最古/);
  assert.match(beforeSwitch, /消失後.*受付キー.*差し替えません/);
});

test('school guide separates a new map from backups and covers uncertain writes', () => {
  assert.match(school, /コピーから作りません.*空のシート.*専用フォルダ/);
  assert.match(school, /ドメイン.*クラス/);
  assert.match(school, /未配置に戻す.*緯度.*経度.*控え/);
  assert.match(school, /ピンも履歴もない.*処理.*同じ下書き/);
});

test('interrupted first setup is distinct from lost history and unknown photo ownership', () => {
  const fresh = school.split('### 新しい地図を作る')[1].split('### 見せる前に確かめる')[0];
  assert.match(fresh, /初期設定が中断.*import_receipts.*削除せず.*新しい空のシート/);
  assert.match(update, /21列.*独自列.*写真取込.*削除.*後処理/);
  assert.match(school, /管理用.*原本.*リンク共有.*確認/);
});

test('keyboard, selection and discard instructions use the shipped controls', () => {
  assert.match(school, /Tab.*地図上のピン.*Enter.*スペースキー/);
  assert.match(school, /「配置」.*フォーカス.*矢印キー/);
  assert.match(school, /2件以上.*まとめて編集.*未配置に戻す/);
  const html = read('index.html');
  const japanese = require('./shared-i18n-harness')('edit');
  for (const [id, label] of [
    ['view.viewDetails', '詳細を見る'], ['edit.startPlacement', '配置開始'],
    ['edit.changeLocation', '位置を変更'], ['edit.backToEditing', '編集に戻る'], ['edit.discard', '破棄する']
  ]) {
    assert.ok(html.includes(id) && school.includes('「' + label + '」'), label);
    assert.equal(japanese.t(id), label);
  }
  assert.match(school, /ピン名.*Enter.*選択.*Tab.*︙/);
  assert.match(school, /矢印キー.*Shift.*Enter.*Esc/);
  assert.match(school, /配置済み.*未配置.*切り替えると選択が解除/);
});

test('both guides distinguish optional packs, menu preferences and data migration', () => {
  const english = read('docs/guide.md');
  assert.ok(english.includes('(guide.ja.md)') && readme.includes('(guide.md)'));
  assert.match(english, /Optional.*`Ja\.js`.*`Ja\.gs`/);
  assert.match(readme, /任意.*`Ja\.js`.*`Ja\.gs`/);
  for (const guide of [english, readme]) {
    for (const term of ['(localization/README.md)', 'appsscript.json', 'Settings → Initial setup',
      'Settings → Language', 'Update sheet notes', 'English', '日本語', 'migratePinSchema_',
      'input_presets', 'A1:P1', 'pending', 'in_progress', 'done', 'on_hold']) {
      assert.ok(guide.includes(term), term);
    }
  }
  assert.match(english, /first.*English.*globe/i);
  assert.match(readme, /初回.*英語.*地球儀/);
  assert.match(english, /15-column.*Initial setup.*P\b/);
  assert.match(readme, /15列.*初期設定.*P列/);
  assert.match(english, /owner.*copy.*migratePinSchema_/i);
  assert.match(english, /Google.*OK.*いいえ/);
  assert.match(readme, /Google.*「OK」.*「いいえ」/);
  assert.match(readme, /所有者.*コピー.*migratePinSchema_/);
  assert.match(english, /remove only .*Ja\.gs.*\/dev/i);
  assert.match(readme, /Ja\.gs.*だけを削除.*\/dev/);
});

test('English instructions protect access, the current bundle and receipt history', () => {
  const english = read('docs/guide.md');
  assert.ok(english.includes(read('docs/RELEASE_NOTES.md').match(/^## (v[\d.]+)/m)[1]));
  assert.match(english, /regular URL.*entire map/i);
  assert.match(english, /New deployment.*Only myself.*stop/i);
  const update = english.split('### Update an existing map')[1];
  assert.match(update, /style\.html.*missing.*stop/i);
  assert.match(update, /16.*17.*stop/i);
  assert.match(update, /version history.*private copy/i);
  assert.match(update, /import_receipts.*pinId.*Drive/);
  assert.match(update, /restore all four.*pack.*manifest.*\/dev/i);
  assert.match(update, /Manage deployments.*same deployment.*New version/);
  assert.match(update, /previous version number.*\/exec/);
  assert.match(update, /all tabs.*resume/i);
  for (const scope of ['edit', 'shared']) {
    const en = require('./shared-i18n-harness')(scope, 'none');
    for (const id of ['audio.play', 'common.audio.manual', 'common.audio.failed', 'common.retry']) {
      assert.ok(english.includes(en.t(id)), id);
    }
  }
});

test('the alternate pack example runs against the shipped dictionary with fallback', () => {
  const guide = read('docs/localization/README.md');
  const example = guide.match(/```js\r?\n([\s\S]+?)\r?\n```/)[1];
  const server = {};
  require('node:vm').runInNewContext(read('Code.js') + '\n' + example, server);
  const pack = server.getLanguagePack_();
  assert.ok(pack && pack.language !== 'ja');
  for (const count of [0, 1, 2]) {
    const text = server.translate_('pins.count', { count }, pack.language);
    assert.ok(text.includes(String(count)));
    assert.notEqual(text, server.translate_('pins.count', { count }));
  }
  assert.equal(server.translate_('common.retry', {}, pack.language), 'Retry');
  const development = read('docs/DEVELOPMENT.md');
  assert.match(development, /通常更新.*Ja\.js.*削除.*拒否/);
  assert.match(development, /6本.*5本.*復旧/);
});

test('guides preserve the physical pin schema and distinguish source edits from manual CSS', () => {
  const headers = require('node:vm').runInNewContext(read('Code.js') + '\nMAP_INFO_HEADERS');
  for (const guide of [read('docs/guide.md'), readme]) {
    assert.ok(guide.includes(headers.join(', ')));
    assert.ok(guide.includes('src/pages/style.html') && guide.includes('npm run build:app'));
    assert.ok(guide.includes('--color-text: #17365D;'));
  }
});

test('legacy school links still land beside the corresponding Japanese instructions', () => {
  const english = read('docs/guide.md');
  for (const heading of ['学校で使うには', 'シートと保存先を準備する', '既存の地図を更新する']) {
    assert.ok(english.includes('<a name="' + heading + '"></a>'), heading);
    assert.ok(english.includes('(guide.ja.md#' + heading + ')'), heading);
    assert.ok(readme.includes('# ' + heading));
  }
});

for (const lang of ['en', 'ja']) {
  test(lang + ' explains recovery without overwriting ambiguous cells or Drive files', () => {
    const guide = read(lang === 'en' ? 'docs/guide.md' : 'docs/guide.ja.md');
    assert.match(guide, lang === 'en' ? /P1.*private working copy.*音声ID/ : /P1.*非公開の作業用コピー.*音声ID/);
    assert.match(guide, lang === 'en' ? /Place files directly here.txt.*older version.*ここに直接ファイルを入れてください.txt/ : /Place files directly here.txt.*旧版.*ここに直接ファイルを入れてください.txt/);
  });
  test(lang + ' distinguishes private media, edit tokens and legacy headers', () => {
    const t = new Map(JSON.parse(read('src/i18n/server.' + lang + '.json')));
    assert.match(t.get('server.config.folder'), lang === 'en' ? /photos.*audio.*private/ : /写真.*音声.*非公開/);
    assert.match(t.get('server.url.confirm'), lang === 'en' ? /tokens.*6 hours/ : /トークン.*6時間/);
    assert.match(t.get('server.migration.audio'), lang === 'en' ? /Initial setup.*P1/ : /初期設定.*P1.*音声ID/);
  });
}

for (const lang of ['en', 'ja']) {
  test(lang + ' warns about media, cleanup and key changes using available actions', () => {
    const t = new Map(['edit', 'shared', 'common', 'server', 'import'].flatMap(name =>
      JSON.parse(read('src/i18n/' + name + '.' + lang + '.json'))));
    for (const id of ['edit.audioCleanupPending', 'edit.audioSavedCleanupPending', 'edit.audio.import.cleanup']) {
      assert.match(t.get(id), lang === 'en' ? /administrator/ : /管理者/);
      assert.doesNotMatch(t.get(id), /retry|retried|再試行/i);
    }
    assert.match(t.get('edit.bulkDeleteConfirm'), lang === 'en' ? /photos.*audio.*trash/i : /写真.*音声.*ゴミ箱/);
    for (const id of ['edit.checkYourPhotoAndAudioFolders', 'edit.aPinWithTheSameId']) {
      assert.ok(t.get(id).startsWith('\n'), id);
    }
    for (const command of ['url', 'key']) {
      assert.ok(t.get('view.helpEditAccess').includes(t.get('server.menu.' + command)));
    }
    assert.match(t.get('import.history.help'), lang === 'en' ? /never had a save history/ : /元々未導入/);
  });
}

test('each README switches languages and links directly to setup, recovery and sharing', () => {
  for (const [file, other, manual, sections] of [
    ['README.md', 'README.ja.md', 'docs/guide.md', ['create-a-map', 'update-an-existing-map', 'check-sharing']],
    ['README.ja.md', 'README.md', 'docs/guide.ja.md', ['新しい地図を作る', '既存の地図を更新する', '見せる前に確かめる']]
  ]) {
    const page = read(file);
    assert.ok(page.split('\n', 3).join('\n').includes('(' + other + ')'), file);
    for (const section of sections) {
      assert.ok(page.includes('(' + manual + '#' + section + ')'), section);
    }
    assert.ok(page.includes('(docs/THIRD_PARTY_NOTICES.md)'));
    assert.ok(page.includes('(docs/localization/README.md)'));
  }
  for (const heading of ['学校で使うには', 'シートと保存先を準備する', '既存の地図を更新する']) {
    assert.ok(read('README.md').includes('<a name="' + heading + '"></a>'));
    assert.ok(read('README.md').includes('(README.ja.md#' + heading + ')'));
    assert.ok(read('README.ja.md').includes('# ' + heading));
  }
});

test('the screenshot gallery covers both languages, viewport sizes and all four actions', () => {
  const gallery = read('docs/screenshots/README.md');
  for (const lang of ['en', 'ja']) {
    const page = read(lang === 'en' ? 'README.md' : 'README.ja.md');
    assert.ok(page.includes('(docs/screenshots/README.md#' + (lang === 'en' ? 'english' : '日本語') + ')'));
    for (const view of ['desktop', 'mobile']) {
      for (const action of ['map', 'photo', 'audio', 'route']) {
        const file = [lang, view, action].join('-') + '.png';
        const image = fs.readFileSync(path.join(__dirname, '..', 'docs', 'screenshots', file));
        assert.deepEqual([image.readUInt32BE(16), image.readUInt32BE(20)],
          view === 'desktop' ? [1280, 800] : [390, 844], file);
        const alt = [...gallery.matchAll(/!\[([^\]]+)\]\(([^)]+)\)/g)].find(m => m[2] === file);
        assert.ok(alt && alt[1].trim(), file);
      }
    }
  }
});
