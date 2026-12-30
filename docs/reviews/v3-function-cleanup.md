# v3 関数と旧形式の棚卸し（B1・2026-12-28）

対象は `37b9a11247d9e47271897a8ff71846da4eae80a4`。以下の SHA はこの原本を指す。主計画のAと同じ出発点で、別紙のB2に渡す**判定**を記録した。B1で廃止・配布・実データの検査は行っていない。削除後の実数、適用SHA、独立監査と採否はB3・Dで追記する。

## 結果と優先順

|判定単位|候補計|削除|統合|維持|保留|
|---|---:|---:|---:|---:|---:|
|関数|112|56|16|24|16|
|分岐|34|23|4|6|1|

1. 最初に `updatePin` とテスト補助4本を配布対象から外せる。編集の現役経路と単体の配置解除は別に残る。次に大きな独立群は旧Drive写真探索で、現行の取込先・原本検査を削らずに切り離せる。
2. **共有の空指定に注意。** 作成時に型付き対象が欠けると旧IDから全ピンルートを選び得る。読取・道路キャッシュ・一覧表示にも別の旧分岐がある。全経路で不明な選択から許可を増やさない。ピンの可視性はタグ・色で別に決まる。
3. 旧形式に見えても、保存中断の復旧、履歴喪失の検出、原本保護、再取得時の共有認可は現役。既存データの形式・外部登録はソースだけでは分からない。未確認を利用ゼロに数えない。

### B1の確認結果

- 基準HEADとクリーンな子作業ツリーを確認。初回の生成物照合はesbuild未導入で失敗。固定依存を導入後、`node scripts/build-app.js --check` が終了コード0。変更前の測定は親の記録を照合した。
- 台帳作成前は集計・動的経路・候補・維持対象の4区分が未記載。作成中の照合で履歴シート名の欠落を検出し、B22を補った。作成後に以下の集計、候補の原本位置と判定数、検査先のファイル、計画へのリンクを確認した。
- 基準版の次の既存試験は209件合格、失敗・スキップ0。旧契約がまだ存在する状態の結果。B2で廃止を検出する試験は未追加。

```powershell
node --test tests/edit-token-guard.test.js tests/spreadsheet-write-batching.test.js tests/gas-retry-policy.test.js tests/v3-compatibility.test.js tests/audio-lifecycle.test.js tests/gas-dev.test.js
```

## 母集団と再現

原本のJSとHTML内のインラインscriptだけを対象にした。関数宣言・式・矢印・短縮メソッドを排他的に数え、無名、入れ子、即時実行、コールバックも各1件。オブジェクトの `key: function() {}` は式。パス、script開始オフセット、外側の関数列、LF換算の定義行・列（1始まり）で識別する。同じ原本を2画面へ同梱しても1回。同じ名前でも原本・スコープが違えば別。HTML属性やGASテンプレートの式は呼出し調査に含め、関数定義はない。外部script、CSS、vendor、生成物、テスト、文字列内のコード、依存パッケージは除外。計測スクリプト本体の関数は開発ツールに含めた。

|原本|宣言|式|矢印|メソッド|合計|
|---|---:|---:|---:|---:|---:|
|src/server|494|335|1|0|830|
|src/client|948|702|49|0|1699|
|src/pages（index 1102、shared 339、style 0）|765|637|39|0|1441|
|src/map-experience.js|20|0|20|1|41|
|アプリ計|2227|1674|109|1|4011|
|scripts|55|1|85|0|141|
|合計|2282|1675|194|1|4152|

### 再実行手順

リポジトリ直下、Node v24.22.1（同梱Acorn 8.18.0を読取専用で利用。内部モジュールなので版をそろえる）、PowerShell 7。比較する各版で次を実行する。原本位置の台帳照合部分は基準版専用で、B2以降の再集計では省く。既存の依存がなければ最初に `npm ci --prefer-offline --no-audit --no-fund`。下のコードはこの文書からコピーして使える。全定義の配列をメモリ上に保持し、領域別集計とGAS入口との差を表示する。別版で新しいタグやテンプレート式が増えた場合は抽出対象を点検する。

```powershell
git rev-parse HEAD
$env:DTP_BROWSER_PORT='4293'
node scripts/build-app.js --check
@'
const fs = require('node:fs')
const acorn = require('internal/deps/acorn/acorn/dist/acorn')
const files = ['src/server','src/client','src/pages','scripts']
  .flatMap(d => fs.readdirSync(d,{recursive:true}).map(f => d+'/'+f.replaceAll('\\','/')))
  .filter(f => /\.(js|html)$/.test(f)).concat('src/map-experience.js').sort()
const rows = []
const named = n => n?.name ?? n?.value
for (const f of files) {
  const text = fs.readFileSync(f,'utf8').replaceAll('\r\n','\n')
  const parts = f.endsWith('.js') ? [[0,text]] :
    Array.from(text.matchAll(/<script\b[^>]*>([\s\S]*?)<\/script>/gi),
      m => [m.index + m[0].indexOf('>')+1,m[1].replace(/<\?!=.*?\?>/g,s=>'0'.padEnd(s.length))])
  for (const [offset,code] of parts) {
    const point = n => {
      const i = offset+n.start
      return (text.slice(0,i).split('\n').length)+':'+(i-text.lastIndexOf('\n',i-1))
    }
    function walk(n,p,scope) {
      if (!n?.type) return
      if (['FunctionDeclaration','FunctionExpression','ArrowFunctionExpression'].includes(n.type)) {
        const method = p.method || p.type==='MethodDefinition' || ['get','set'].includes(p.kind)
        const kind = method ? 'method' : n.type
        const name = named(n.id) ?? named(p.id) ?? named(p.key) ??
          named(p.left?.property ?? p.left) ?? '<anon>'
        const at = point(method ? p : n)
        rows.push([f,scope,at,kind,name])
        scope += '/'+name+'@'+at
      }
      for (const child of Object.values(n))
        if (Array.isArray(child)) child.forEach(x=>walk(x,n,scope))
        else if (child?.type) walk(child,n,scope)
    }
    try { walk(acorn.parse(code,{ecmaVersion:'latest',sourceType:f==='src/map-experience.js'?'module':'script'}),null,'top@'+offset) }
    catch (e) { console.error(f,offset); throw e }
  }
}
for (const [region,items] of Object.entries(Object.groupBy(rows, r =>
    r[0].startsWith('scripts/')?'scripts':r[0].split('/')[1])))
  console.log(region,items.length,Object.fromEntries(
    Object.entries(Object.groupBy(items,r=>r[3])).map(([k,v])=>[k,v.length])))
const gas = rows.filter(([f,s,,k,name]) => f.startsWith('src/server/') &&
  s==='top@0' && k==='FunctionDeclaration' && !name.endsWith('_'))
const read = f => fs.readFileSync(f,'utf8')
const ui = files.filter(f=>/^src\/(pages|client)\//.test(f)).map(read).join('\n')
const calls = new Set(Array.from(ui.matchAll(/(?:withGAS(?:NoArg)?|callGAS|gasCall)\('(\w+)'/g), m=>m[1]))
if (ui.includes('.getAudioVendorBundle(')) calls.add('getAudioVendorBundle')
const menu = Array.from(read('src/server/main.js').matchAll(/\.addItem\('[^']+', '(\w+)'/g),m=>m[1])
const entry = new Set([...calls,...menu,'onOpen','doGet'])
console.log(rows.length,gas.length,calls.size,entry.size)
console.log('No entry',gas.filter(r=>!entry.has(r[4])).map(r=>r[4]))
console.log('Unknown', [...entry].filter(n=>!gas.some(r=>r[4]===n)))
// 台帳も同じ作業ツリーにあれば、基準版で原本の位置と件数を検査
const doc = 'docs/reviews/v3-function-cleanup.md'
if (fs.existsSync(doc)) {
  const seen = new Set(), counts = {F:{},B:{}}
  const baseline = read(doc).split(/^## 実施結果\r?$/m)[0]
  for (const line of baseline.split(/\r?\n/).filter(x=>/^\|[FB]\d+\|/.test(x))) {
    const [,id,pos,name,,result] = line.split('|')
    const [file,l] = pos.split(':')
    const found = id[0]==='F' ? rows.some(r=>r[0]+':'+r[2]===pos && r[4]===name)
      : read(file).split('\n')[Number(l)-1]?.trim()
    if (!found || seen.has(id) || seen.has(pos)) throw Error(id+' '+pos)
    seen.add(id)
    seen.add(pos)
    const group = counts[id[0]]
    group[result]=(group[result]||0)+1
  }
  for (const [prefix,total] of [['F',112],['B',34]]) {
    for (let i=1;i<=total;i++) {
      const id = prefix + String(i).padStart(2,'0')
      if (!seen.has(id)) throw Error('Missing candidate: '+id)
    }
  }
  console.log(counts)
}
// 全定義の照合用に必要なら次行を有効化
// console.log(JSON.stringify(rows))
'@ | node --expose-internals -
```

### 参照の確認

```powershell
rg -n 'serverOrder|indexOrder|sharedOrder|readParts|buildPage|checkBoundaries|syncApp' scripts/build-app.js
rg -n 'withGAS|callGAS|gasCall|google\.script\.run|addItem\(|newTrigger|getProjectTriggers|createTemplate|\son\w+\s*=|\.on\(|addEventListener|window\.|global\.|module\.exports|require\.main' src scripts
rg -n 'legacy|LEGACY|旧|互換|migrate|restore|expectedUpdatedAt|versions|expectedFileIds|routeTargets|routeIds|requestId' src scripts
# 候補名を1個ずつ置き換える。実装・手順と、試験の抽出境界や過去の記録を分ける
$name='updatePin'
rg -n -w --fixed-strings -- $name src scripts package.json README.md docs/DEVELOPMENT.md
rg -n -w --fixed-strings --max-columns 160 -- $name tests Code.js index.html shared.html
```

- 静的には関数の識別子参照（定義・仮引数・非計算キーを除く）、メンバー参照、オブジェクトの公開名と値を照合。関数内は外側へさかのぼり、別ファイルは結合されるトップレベル、GAS、編集、共有、個別CLIの境界で追った。共有と編集で同名の `withGAS`、`getReadableTextColor` 等を横断して数えない。単独の出現回数を削除条件にしない。
- 入口から到達する参照を追い、逆向きにも呼び元を確認。テストのVM抽出、自己参照、テスト専用export、廃止候補だけが使う辺を外し、残った専用依存を再帰的に展開した。独立した相互再帰だけの孤立群は検出せず、片方向の専用群を下記に併記。計算キー・別名・戻り値・イベントは手作業で確認する。例として `track-import.js:1035` の代入は1041の `parser(text)`、1929–32は1935の `messages[warning.code]`、`index.html:5834` の代入は5852の後片付け。計測で未実行でも不要の根拠にはしない。以下の台帳は静的な調査結果で、上の集計コードだけで動的な使用有無までは判定しない。

### 生成順と入口

- `scripts/build-app.js:13–37,113–132` の配列とセクション、ページ側のマーカー、生成内容とライセンスを `--check` で照合。Code.js は18区間。main#boot → input-presets → share-links → pin-write#row → drive-photo → pin-read → routes → tracks → share → import-receipts → audio-import → audio-cleanup → pin-write#write → pin-delete → main#settings → pin-write#legacy → drive-helpers → media-drive の順。生成先で onOpen 353、setupSheet 366、doGet 501、旧写真一覧2080、unplacePin 8845、updatePin 9843、テスト補助9883・9897・9914・9939行を照合した。
- index の43枠はvendor、音声ローダー、地図、共通プレーヤー、編集器、取込・配置・表示等を経てstartup#initializeへ続く。生成後はsavePinPosition 18994、openPinDetail 23436、initializeApp 30562行。起動はstartup.js:226から。shared は地図とプレーヤーの2枠、initializeSharedView 3983行（原本:3931で起動、:2798で再試行）。地図は `sync-map-experience.js` がmarkerclusterとIIFEを組にし `DtpMapExperience` を公開。style は地図CSSを挿入。main.js:502–532 でshared/indexを選びstyleを渡す。indexはvendorを除外し、編集器は編集トークンありの時だけ残す。
- 末尾が `_` でないGASのトップレベル宣言67件中、画面由来52件（index系49、共有3）、doGet・onOpen・メニュー3件で計57件。差10件をF01–10に全記載。index.html:6617–47は `google.script.run` の `runner[methodName]`。起動4本はstartup.js:4,20,72,107。取込では `callGAS: withGAS` を注入し、multi-photo-import.js:788,948 は `gasCall` 経由。audio-loader.js:9–12は直接メソッド。共有はshared.html:1340–44の `[name]` 経由。再試行許可表そのものは呼出しに数えない。
- HTML属性にインラインの `on…=` は検出なし。DOMの `.onclick` 代入、addEventListener、SortableのonStart/onMove/onEnd、LeafletのiconCreateFunction・イベント表、window上の編集器やプレーヤー、GASのaddItem文字列を追った。ソースにScriptAppのトリガー作成・一覧取得なし。外部のインストール型トリガー、シート図形の割当、他プロジェクトからの実行は未確認。F01–05は旧契約廃止・開発補助撤去という明示目的に基づく判定で、外部設定不存在の証明ではない。
- CLIはpackage.jsonのbuild:app、vendor:sync/check、validate、gas:* と `require.main` を照合。syncの2入口もbuild-app.mainへ委譲。開発手順の手動初期設定とREADMEの直接実行非推奨を区別。measure-shared-routesはmeasure-rebuildのfixtureを使用。計測のVM・ブラウザ注入（getScriptProperties、getContent等）は実行先のコードが参照する。GASの `drive-helpers.js:112` のmodule.exportsはNode用。テストからの参照だけでGASや画面を現役にしない。

## 台帳の読み方

Fは独立して判断する関数、Bは旧形式・条件ごとの分岐。1行1判定。親と一緒に消える無名関数・ローカル関数は原則親の理由欄に含める。F13・F76は専用処理として別掲。Bは同じ方針を実装する複数行をまとめ、関数件数に足さない。候補数と実削減数は異なる。原本列は関数がファイル・行・列、分岐がファイル・代表行。行番号は基準版のもの。同一行の複数定義は再実行コードのscopeと列で区別できる。

「削除」「統合」は記載の現行経路から不要と判断したもの。試験・旧経路のみ、または記載した関連撤去後に限る。特記のない行は追加の動的参照・現行利用を検出せず。「維持」は現行経路や検証手段あり。「保留」は利用実態や代替検査が未確定。統合先に権限チェックを引き継ぐ。文字列・登録・exportの除去は定義と同時に行う。

### 検査記号

次は**B2以降の検査先**で、合格実績を示す欄ではない。`tests/<名前>.test.js` を `node --test` で、`browser/` は `tests/browser/<名前>.spec.js` をPlaywrightで実行する。廃止対象は変更前の存在・受理で失敗、変更後に不在・安全停止で合格する検査を先に用意する。現行保護の陽性試験も残す。

|記号|対象の例|
|---|---|
|P|edit-token-guard、spreadsheet-write-batching、gas-retry-policy、safety-baseline、bulk-pin-metadata、pin-storage-roundtrip、browser/pin-placement、browser/pin-delete-recovery|
|K|edit-key-config、school-setup-guide、index-template-access、pin-storage-roundtrip|
|S|share-route-targets、share-route-ids、share-link-mutations、share-manager-wiring、shared-audio-access、shared-payload-budget、shared-road-route-request-runtime、shared-route-list-static、help-hints-static、v3-compatibility、browser/shared-retry|
|R|route-card-visibility-static、route-map-add-ui、route-add-menu、shared-marker-contrast、spreadsheet-write-batching、edit-token-guard|
|D|drive-photo-import-root-boundary、drive-photo-import-server、drive-photo-import-integration、drive-photo-import-ui、media-drive-structure、audio-lifecycle|
|H|v3-compatibility、audio-import-receipt、audio-lifecycle、spreadsheet-write-batching、pin-storage-roundtrip、pin-photo-attach|
|T|track-storage、track-geometry-core、gpx-track-import-workflow、geojson-track-import-ui、gpx-track-interchange-core、track-file-import-common|
|A|audio-editor-integration、audio-editor-review-regressions、audio-player-core、audio-import-processor、audio-import-workflow、audio-import-production-lifecycle、browser/audio-editor|
|I|import-job-core、import-preview-ui、import-queue-runner、import-flow-controller、media-import-shell、heic-upload、multi-photo-import-builder、drive-photo-import-integration、photo-track-match-core、photo-track-match-apply|
|U|startup-diagnostics、startup-readiness、index-template-access、browser/map-experience、browser/production-template-integration|
|G|gas-dev（全て模擬。5本の通常更新・前の5本への復旧、現行マニフェスト、退避・再取得後差異、旧引数拒否）、school-setup-guide|
|V|build-app、audio-vendor、生成物の照合|

## 関数台帳

### 公開関数のうち入口を確認できなかった10件

|ID|原本位置|関数名|目的・呼出し元・動的経路・現行利用と理由|判定|検査|SHA|
|---|---|---|---|---|---|---|
|F01|src/server/pin-write.js:742:1|updatePin|旧詳細＋移動。画面・登録なし。pin-edit.js:138とpin-placement.js:79は別API。旧2ロック・認可試験の対象|削除|P|37b9a11|
|F02|src/server/drive-helpers.js:33:1|testSaveMapData|テスト画像登録。README:359の非推奨手動呼出しのみ。認可情報を渡さず保存不可|削除|P|37b9a11|
|F03|src/server/drive-helpers.js:47:1|testUpdatePin|先頭ピン更新。同上。getMapDataの後に編集認可なしで更新を試みる|削除|P|37b9a11|
|F04|src/server/drive-helpers.js:64:1|testRouteCRUD|ルート試験。同上。編集認可なし。Node export:144と内部map:80も撤去|削除|P|37b9a11|
|F05|src/server/drive-helpers.js:89:1|debugSpreadsheet|シート・行のログ出力。登録・手順なし。DATA_SPREADSHEET_ID_KEYとresolveDataSpreadsheet_は原本に定義なし。実行せず模擬検査|削除|P|37b9a11|
|F06|src/server/main.js:819:1|promptWebAppUrl|URL手入力。現メニューは更新のみ。エディタから設定を手動変更する独自用途・図形割当が未確認|保留|K|37b9a11|
|F07|src/server/main.js:845:1|showEditUrlDialog|旧名で更新を呼ぶだけ。現メニューはrefreshAndOpenEditUrl。試験をそちらへ移し、外部割当は切替前に確認|統合|K|37b9a11|
|F08|src/server/routes.js:532:1|invalidateRouteCacheForPin|単体キャッシュ破棄。Node export:142と認可試験のみ。外部の明示破棄利用未確認。内部複数形は現役|保留|R|37b9a11|
|F09|src/server/routes.js:541:1|invalidateRouteCacheForRoute|ルート単位の破棄。export:143と書込試験のみ。外部の保守用途未確認。内部複数形は現役|保留|R|37b9a11|
|F10|src/server/share.js:220:1|revokeShareLink|旧失効API。export:130と委譲試験のみ。index:8369はsetShareLinkEnabled。認可、無効化、失効日時を維持|統合|S|37b9a11|

### 旧Drive取込と専用依存

|ID|原本位置|関数名|目的・呼出し元・動的経路・現行利用と理由|判定|検査|SHA|
|---|---|---|---|---|---|---|
|F11|src/server/drive-photo.js:423:1|legacyListDrivePhotoImportFolder_|旧サブフォルダ一覧。外部入口なし。現行listDrivePhotoImportFolder:640はInbox固定|削除|D|37b9a11|
|F12|src/server/drive-photo.js:539:1|legacyReadDrivePhotoImportFile_|旧階層ファイル取得。入口なし。現行readDrivePhotoImportFile:694はreadDriveMediaImportFile_へ|削除|D|37b9a11|
|F13|src/server/drive-photo.js:452:24|countEntry|F11内だけの走査数制限。現行media-drive.js:414の上限は維持|削除|D|37b9a11|
|F14|src/server/drive-photo.js:329:1|getDrivePhotoImportParent_|親情報。F11のみ。現行応答はparentがnull|削除|D|37b9a11|
|F15|src/server/drive-photo.js:347:1|isDriveOriginalArchiveFolder_|originalを一覧から除外。F11のみ。現行はInbox外を拒否|削除|D|37b9a11|
|F16|src/server/drive-photo.js:357:1|resolveDrivePhotoImportFolderId_|旧任意フォルダの解決。F11のみ。現行:650付近は継承キーや非ルート拒否|削除|D|37b9a11|
|F17|src/server/drive-photo.js:375:1|getDrivePhotoImportAssociations_|旧取込済み判定。F11のみ。内側392・408も従属。現行media-driveの参照検査は残す|削除|D|37b9a11|
|F18|src/server/drive-photo.js:288:1|drivePhotoImportFolderName_|フォルダ名整形。F11・F14のみ。ファイル名検査:300は別|削除|D|37b9a11|
|F19|src/server/drive-photo.js:220:1|isDriveFolderWithinRoot_|F11・14の旧祖先判定。Node export:117と旧境界試験を現行Inbox拒否試験へ|削除|D|37b9a11|
|F20|src/server/drive-photo.js:224:1|isDriveFileWithinRoot_|F12の旧ファイル祖先判定。export:118と同試験のみ。現行の直親・ショートカット拒否を残す|削除|D|37b9a11|
|F21|src/server/drive-photo.js:164:1|isDriveItemWithinRoot_|祖先探索本体。F19・20のみ。循環・探索不能の拒否は現行境界で確認|削除|D|37b9a11|
|F22|src/server/drive-photo.js:146:1|drivePhotoImportTrashState_|ゴミ箱分類。旧探索・一覧・読込群だけ。現行のisTrashed検査は別|削除|D|37b9a11|
|F23|src/server/drive-photo.js:155:1|drivePhotoImportItemId_|旧探索のID抽出。旧探索群内だけ。現行isValidDrivePhotoImportId_は残す|削除|D|37b9a11|
|F24|src/server/import-receipts.js:1395:1|isDriveItemWithinRootForImport_|別の祖先探索。呼出しなし。直親検査:1440と現在の取込検証:1462を残す|削除|D|37b9a11|
|F25|src/server/import-receipts.js:1549:1|resolveDriveOriginalFolder_|直下originalの探索・作成。呼出しなし。現行:1634の専用原本先と親照合:1536は残す|削除|D|37b9a11|

### シート・ルート・共有の補助

|ID|原本位置|関数名|目的・呼出し元・動的経路・現行利用と理由|判定|検査|SHA|
|---|---|---|---|---|---|---|
|F26|src/server/main.js:122:3|normalizeSearchText|PinDataの小文字化。返却:234だけで読取なし。画面側検索は独立|削除|K|37b9a11|
|F27|src/server/main.js:146:3|chooseSpreadsheetId|PinDataのID選択。返却:236のみ。現行openDataSpreadsheet_を残す|削除|K|37b9a11|
|F28|src/server/main.js:776:1|buildEditUrl_|URL取得の例外付きラッパー。VM試験のみ。実運用のrefreshEditUrlConfig_で空欄・数式保護を検査|統合|K|37b9a11|
|F29|src/server/main.js:954:1|openTracksSheet_|単独シート取得。参照なし。tracks.js:429の両シート検証を維持|削除|T|37b9a11|
|F30|src/server/main.js:958:1|openTrackSegmentsSheet_|セグメント単独取得。同じく参照なし。検証付き読取は残す|削除|T|37b9a11|
|F31|src/server/routes.js:328:1|deleteRoutePinsForPinIds_|複数ピンの関係削除。書込試験のみ。現行:378でprepareとcommitを確認。内側332も従属|統合|R|37b9a11|
|F32|src/server/routes.js:560:1|readLatestRouteCacheEntryForRoute_|ルートIDだけで取得。参照なし。現行:583は完全なキャッシュキーで照合|削除|R|37b9a11|
|F33|src/server/share-links.js:142:1|serializeShareRouteIds_|旧ID直列化。試験のみ。現行share.js:127は選択済みIDを結合|削除|S|37b9a11|
|F34|src/server/share-links.js:232:1|serializeShareRouteTargets_|型付き対象の再正規化。試験のみ。書込:128の正規化済み対象で往復検査。再読込を増やさない|統合|S|37b9a11|
|F35|src/server/share-links.js:138:1|normalizeShareRouteIds_|F33と旧作成分岐B01のみ。B01停止後に削除。読取側WithSet_は別|削除|S|37b9a11|
|F36|src/server/share-links.js:97:1|getExistingRouteIdSetForShare_|F35専用の旧ID集合。現行の型別許可集合は別|削除|S|37b9a11|

### 音声・取込・画面・開発ツール

|ID|原本位置|関数名|目的・呼出し元・動的経路・現行利用と理由|判定|検査|SHA|
|---|---|---|---|---|---|---|
|F37|src/client/audio-editor.html:324:3|selectionText|編集器内の選択秒数文字列。参照・公開なし|削除|A|37b9a11|
|F38|src/client/audio-editor.html:654:3|setViewportStart|表示開始位置変更。参照・公開なし。実際のスクロールを確認|削除|A|37b9a11|
|F39|src/client/audio-editor.html:1021:3|clearFullPointer|全域ポインタ解放。登録なし。現行finishSeekPointerの解放を検査|削除|A|37b9a11|
|F40|src/client/audio-editor.html:519:3|createStateController|Node限定の別状態実装。export:1172のみ。内部updateSelection:521と522のgetState・setSelection・moveSelection・loadMock・isWarningの5式も従属|削除|A|37b9a11|
|F41|src/client/audio-editor.html:653:3|setSelection|編集器グローバル:1171の選択変更。画面経由なし。結果無効化の回帰試験が直接使用し、外部利用未確認|保留|A|37b9a11|
|F42|src/client/audio-editor.html:723:3|playFullFromStart|グローバル:1171の先頭再生。画面呼出しなし。外部の編集器制御契約が未確認|保留|A|37b9a11|
|F43|src/client/audio-editor.html:792:3|getResult|グローバル:1171の結果取得。ブラウザハーネスと結果破棄検査のみ。置換検査と外部利用を要確認|保留|A|37b9a11|
|F44|src/client/audio-import.js:209:22|getResult|ImportAudioItemProcessorの処理結果。実画面なし。解放検査を観測する代替手段が未確定|保留|A|37b9a11|
|F45|src/client/audio-import.js:490:28|hasPendingDraft|AudioPinImportWorkflowの再送下書き。画面なし。試験の再送保証を置換してから判断|保留|A|37b9a11|
|F46|src/client/audio-import.js:492:30|getLocationChoice|同workflowの位置選択コピー。返却のみで読取なし。選択処理は残す|削除|A|37b9a11|
|F47|src/client/import-job.js:78:7|toPersistableItem|永続化用写し。画面なし。機密情報を含めない試験の置換先未確定|保留|I|37b9a11|
|F48|src/client/import-job.js:160:7|addItem|単件追加。返却:626と試験のみ。実際のcreateJobや上限・重複検査へ置換|削除|I|37b9a11|
|F49|src/client/import-job.js:326:7|getCounts|件数取得。返却:631と試験のみ。現行ジョブのcountsを検証|統合|I|37b9a11|
|F50|src/client/import-preview.js:135:9|getJob|ImportQueueRunner内。画面なし。取消・再送の観測用試験を置き換えるまで保持|保留|I|37b9a11|
|F51|src/client/import-preview.js:338:7|metadataOption|ImportPreviewUI内で選択肢生成。参照なし。現行フォームの表示名を確認|削除|I|37b9a11|
|F52|src/client/import-preview.js:1405:7|getJob|ImportPreviewUI内。編集反映の試験のみ。表示と内部状態の照合を失わない代替が必要|保留|I|37b9a11|
|F53|src/client/import-preview.js:1815:9|getJob|ImportFlowController内。結合試験のみ。UIとの同一ジョブ保証の代替が必要|保留|I|37b9a11|
|F54|src/client/import-preview.js:1950:5|openMultiPhotoImportPreview|表示専用の旧入口。試験のみ。内側1961・1965も従属。実画面はindex:11911のmultiPhotoWorkflow.start|削除|I|37b9a11|
|F55|src/client/media-import.js:231:28|getReturnTarget|戻り先取得。画面なし。shell試験のフォーカス復帰確認を置き換えるまで保持|保留|I|37b9a11|
|F56|src/client/photo-resize.js:232:5|locationMessageForMetadataStatus|GPS失敗文生成。試験とVM切出し境界だけ。:240等へ境界を移し実表示を確認|削除|I|37b9a11|
|F57|src/client/photo-track-match.js:493:7|toItemPatches|写真時刻照合の旧パッチ変換。返却:514と試験のみ。497・499も従属。現行適用経路を検査|削除|I|37b9a11|
|F58|src/client/photo-track-match.js:480:7|copyMatch|F57だけが使う一致情報コピー。487の列挙も従属|削除|I|37b9a11|
|F59|src/client/photo-track-match.js:1241:27|safeErrorMessage|PreviewCoreの安全な文面取得。返却のみ。ImportFlowControllerの同名:1543とエラー文辞書は残す|削除|I|37b9a11|
|F60|src/client/route-display.js:655:5|isPinInAnyVisibleRoute|表示中の所属判定。静的試験のみ。658も従属。現行番号・表示条件で検査|削除|R|37b9a11|
|F61|src/client/track-geometry.js:137:7|computeSummary|集計の外部窓口。試験のみ。normalizeTrack内のsummarizeNormalizedを通す|統合|T|37b9a11|
|F62|src/client/track-import.js:2503:25|importFile|forKind戻り値の試験用入口。実画面は:2290から:2212を呼ぶ。両形式の実ファイル試験への置換が必要|保留|T|37b9a11|
|F63|src/client/track-import.js:2505:32|syncDraftFromForm|forKindの試験用同期。実画面は:2455から:2293。保存前の検査を維持|保留|T|37b9a11|
|F64|src/pages/index.html:3247:18|success|起動診断の成功通知。返却だけ。measureSync・measurePromiseからの完了記録は残す|削除|U|37b9a11|
|F65|src/pages/index.html:3248:18|failure|起動診断の失敗通知。返却だけ。例外記録・再送・情報遮断を維持|削除|U|37b9a11|
|F66|src/pages/index.html:3991:5|matchesRouteFilter|旧ルート一致判定。登録・参照なし。現行の型別表示とピン条件を残す|削除|R|37b9a11|
|F67|src/pages/index.html:3973:5|getSelectedRoutePinIdSet|F66専用の所属集合。3976・3982・3984も従属|削除|R|37b9a11|
|F68|src/pages/index.html:5297:5|openBulkRouteAdd|旧一括ルート追加を開く。静的・VM試験以外の呼出しなし。唯一の非空bulkRouteAdd設定者|削除|R|37b9a11|
|F69|src/pages/index.html:5276:5|renderBulkRouteAddTargets|F68だけの選択肢生成。5281・5289も従属。実際の地図追加・並べ替えを検査|削除|R|37b9a11|
|F70|src/pages/index.html:5318:5|applyBulkRouteAdd|applyクリック:10909は登録済みだがF68なしではpinIdsが空で即終了。旧ダイアログと一緒に撤去|削除|R|37b9a11|
|F71|src/pages/index.html:5312:5|closeBulkRouteAdd|cancel:10910・Escape・モード切替の呼出しあり。閉じる専用。F68–70と同時に登録・DOM・状態・参照を整理|削除|R|37b9a11|
|F72|src/pages/index.html:9629:5|getRouteModeLabel|道路・直線のラベル生成。参照なし。現行の経路編集表示を検査|削除|R|37b9a11|
|F73|src/pages/index.html:10568:5|openRouteAddMenu|開く専用の別名。参照なし。現行:10708がsetRouteAddMenuOpenを直接呼ぶ|統合|R|37b9a11|
|F74|src/pages/shared.html:1129:5|getSharedContrastForeground|共有の文字色ラッパー。試験のみ。現行:1176のgetReadableTextColorと実バッジを検査|統合|R|37b9a11|
|F75|scripts/gas-dev.js:134:1|migrationRecord|4本移行時の照合記録。push内の移行・旧復元だけ。既存の退避物は消さない|削除|G|37b9a11|
|F76|scripts/gas-dev.js:135:3|digest|F75内だけの照合値。136のmapも従属。build-app.js:10の同名は現役|削除|G|37b9a11|
|F77|scripts/sync-audio-vendor.js:100:1|replaceVendorRegion|export:114とaudio-vendor試験のみ。実生成のbuildAppと境界検査に置換。locateVendorRegionは残す|統合|V|37b9a11|

### 動的参照などを再確認した候補

|ID|原本位置|関数名|目的・呼出し元・動的経路・現行利用と理由|判定|検査|SHA|
|---|---|---|---|---|---|---|
|F78|src/server/main.js:502:1|doGet|Webアプリ入口。テンプレート・権限別処理を選択|維持|U|37b9a11|
|F79|src/server/main.js:354:1|onOpen|シートの単純トリガー。設定メニューを構築|維持|K|37b9a11|
|F80|src/server/main.js:367:1|setupSheet|addItem:357の文字列。空環境の初期設定と履歴異常時停止|維持|K|37b9a11|
|F81|src/server/main.js:834:1|refreshAndOpenEditUrl|addItem:358の文字列。URL更新とセル選択|維持|K|37b9a11|
|F82|src/server/main.js:849:1|regenerateEditKeyFromMenu|addItem:359の文字列。確認後にキー更新|維持|K|37b9a11|
|F83|src/server/pin-write.js:368:1|unplacePin|pin-placement.js:278,353,892→savePinPosition(pin,null)→:80の単体配置解除。編集認可と版照合|維持|P|37b9a11|
|F84|src/server/pin-write.js:381:1|bulkUnplacePins|pin-placement.js:134の一括専用。単体と要求も結果も異なる|維持|P|37b9a11|
|F85|src/server/share.js:638:1|getSharedViewData|shared:3643の初期取得・再試行。共有条件と容量を検査|維持|S|37b9a11|
|F86|src/server/share.js:617:1|getSharedPinAudioData|shared:1354のfetchAudio。取得ごとに共有投影と対象を検査|維持|S|37b9a11|
|F87|src/server/routes.js:780:1|getSharedRoadRouteCache|shared:2493の道路経路取得。許可・ピン・完全キー照合|維持|S|37b9a11|
|F88|src/client/audio-loader.js:50:5|loadAudioVendorBundle|window経由。編集器:755,1145のglobal参照。計測だけの呼出しではない|維持|A|37b9a11|
|F89|src/client/audio-editor.html:639:3|loadMock|編集器:1143のmockクエリから動的に呼ぶ。ブラウザの試験表示用。F40内の同名とは別|維持|A|37b9a11|
|F90|src/client/audio-player.html:53:14|render|createRendererの戻り値。index:8115・shared:1359のrenderStateに代入。create内:118とは別|維持|A|37b9a11|
|F91|src/client/pin-placement.js:53:60|confirmDuplicate|重複確認のonclickに代入。関数名の内側参照は自身の登録照合|維持|P|37b9a11|
|F92|src/pages/index.html:7169:6|initTheme|テーマ初期化の即時実行式。別の呼出し名は不要|維持|U|37b9a11|
|F93|src/map-experience.js:21:8|attach|ES moduleの公開関数。photo-loader.js:2・shared:1964から同梱名で接続|維持|U|37b9a11|
|F94|src/map-experience.js:132:5|onTileLoad|switchBackground内。:111のtileload別名を:133でLeafletに登録|維持|U|37b9a11|
|F95|src/map-experience.js:143:3|openPin|attachの戻り値。index:8486・shared:1957から表示。A合流後に再走査|維持|U|37b9a11|
|F96|src/server/drive-photo.js:640:1|listDrivePhotoImportFolder|drive-photo-import.js:1159。旧名に似るが現在のInbox写真一覧を返す|維持|D|37b9a11|
|F97|src/server/drive-photo.js:694:1|readDrivePhotoImportFile|drive-photo-import.js:592。編集認可後に現行メディア読取を呼ぶ|維持|D|37b9a11|
|F98|src/server/drive-photo.js:47:1|navigateToFolder|index:12105のアップロード先選択。写真取込元の旧階層とは別|維持|D|37b9a11|
|F99|src/server/drive-photo.js:53:1|getRootFolderContents|index:12104のアップロード先ルート取得。設定と認可を検査|維持|D|37b9a11|
|F100|src/client/drive-photo-import.js:1210:9|navigate|取込元の親・子フォルダ選択。:875,1352で登録されるが現行応答に親子なし。B17と一緒に撤去|削除|D|37b9a11|
|F101|src/client/track-import.js:2212:9|importFile|選択イベントから:2290で直接実行。F62は別の関数式|維持|T|37b9a11|
|F102|src/client/track-import.js:2293:9|syncDraftFromForm|保存時:2455のフォーム反映。F63は別の関数式|維持|T|37b9a11|
|F103|src/pages/index.html:3967:5|isShareRouteSelectionNone|index用の番兵判定。F66・67とB06撤去後に残る呼出しなし。サーバーの同種判定は別|削除|S|37b9a11|
|F104|src/pages/shared.html:2264:5|normalizeSharedAllowedRouteIds|:3669の状態代入だけ。読取なし。2267・2269の変換も従属。現行の型付きroutes表示とサーバー認可は維持|削除|S|37b9a11|
|F105|src/pages/shared.html:2258:5|isSharedRouteSelectionNone|F104専用の表示用番兵判定。静的試験を許可済み表示の検査へ変更|削除|S|37b9a11|
|F106|src/client/track-import.js:2531:15|create|GeoJsonTrackImportUIの旧単独アダプター。試験・抽出境界のみ。内側2534のbuildDraftも従属。index:3694の共通UIへ|統合|T|37b9a11|
|F107|src/client/track-import.js:2506:19|save|forKindの保存ラッパー。試験用。index:7832の共通saveへ。形式別のhandleFileSelectedは残す|統合|T|37b9a11|
|F108|src/client/track-import.js:2507:20|retry|forKindの再試行。試験経路のみ。index:7837の共通retryへ|統合|T|37b9a11|
|F109|src/client/track-import.js:2508:22|discard|forKindの破棄。試験経路のみ。index:7842の共通discardへ|統合|T|37b9a11|
|F110|src/client/track-import.js:2509:20|close|forKindの閉じる処理。画面はindex:7847の共通closeを使う|統合|T|37b9a11|
|F111|src/client/track-import.js:2510:25|invalidate|forKindの失効処理。画面はindex:6201,7733の共通invalidateを使う|統合|T|37b9a11|
|F112|src/client/track-import.js:2511:21|isBusy|forKindの処理中判定。画面利用なし。形式別の所有・排他を検証する代替が必要|保留|T|37b9a11|

## 分岐台帳

### 共有と旧引数

|ID|原本位置|関数名|目的・呼出し元・動的経路・現行利用と理由|判定|検査|SHA|
|---|---|---|---|---|---|---|
|B01|src/server/share.js:70|createShareLink|routeTargets省略時の旧routeIds・全件化。index:8309は配列を送る。不正・欠落は書込前に拒否、空配列はルートなし|削除|S|37b9a11|
|B02|src/server/share-links.js:238|parseShareRouteTargetsJson_|空欄をlegacy扱い。現行share.js:128はv1 JSON。空・不明・壊れた選択を許可なしに統一し、保存値は変更しない|統合|S|37b9a11|
|B03|src/server/routes.js:686|getSharePinRouteIds_|旧routeIdsへのフォールバック。:674,696の空なら全許可に流さない。:736–737の二重照合で許可を広げない|削除|S|37b9a11|
|B04|src/server/share.js:518|buildSharedTypedRoutes_|未型付けをpinRouteMap全件に変換。現行は型＋IDの明示集合に限定。不明は空にする|削除|S|37b9a11|
|B05|src/server/share.js:564|buildSharedViewDataForLink_|legacyと番兵を使うnoRoutes判定。:575–580の返却・許可IDと整合させ、未知の形式から全件にしない|統合|S|37b9a11|
|B06|src/pages/index.html:13162|formatShareLinkRouteTargets|一覧:13353の旧ID表示。空で「すべて」と表示するため無効・不明時は許可なしにそろえる|削除|S|37b9a11|
|B07|src/pages/shared.html:3664|initializeSharedView|routes欠落時のrouteGroups代用。現行share.js:582–583は両方返す。不明型:2109も勝手にピンルートへ変換しない|削除|S|37b9a11|
|B08|src/server/share-links.js:9|ensureShareLinksSheet_|旧9列補完と:162の位置代用。現行も先頭9列を記録する。既存ヘッダー利用・並び未確認。列の削除・書換えはしない|保留|S|37b9a11|
|B09|src/server/routes.js:781|getSharedRoadRouteCache|2引数版は互換試験で使用。shared:2493はオブジェクト。旧引数は拒否して認可試験を現行形式へ|削除|S|37b9a11|
|B10|src/server/share.js:192|setShareLinkEnabled|非オブジェクトの旧引数。index:8369は認可付きオブジェクト。assertEditToken_で既に拒否|削除|S|37b9a11|
|B11|src/server/share.js:208|deleteShareLink|同じ旧引数。index:8401は認可付きオブジェクト。重複トークン拒否を維持|削除|S|37b9a11|
|B12|src/server/drive-photo.js:49|navigateToFolder|単純文字列の指定。現行index:12105は認可付きオブジェクトのみ。文字列は既に拒否|削除|D|37b9a11|
|B13|src/server/routes.js:796|deleteRouteGroup|生ID・別名。index:9602は認可付きrouteId。未知の指定は削除しない|削除|R|37b9a11|

### 書込・取込・既存行

|ID|原本位置|関数名|目的・呼出し元・動的経路・現行利用と理由|判定|検査|SHA|
|---|---|---|---|---|---|---|
|B14|src/server/pin-write.js:20|pinVersionConflict_|expectedUpdatedAt省略で通す分岐。pin-edit:115、pin-placement:79–80は送信済み。空文字の完全一致は残す|削除|P|37b9a11|
|B15|src/server/pin-write.js:566|updateBulkPinMetadata_|versionsなしの重複スキップ・版検査省略。index:5197,5252は全件送信。書込前に欠落・競合を拒否|削除|P|37b9a11|
|B16|src/server/pin-write.js:709|bulkUpdatePinStatus|旧件数応答とRangeList書込を廃止。index:5383は版付き。共通更新・updatesへ。専用定数main:348も確認|統合|P|37b9a11|
|B17|src/client/drive-photo-import.js:859|renderFolders|取込元一覧の子・親選択。:971,1351とindex:2345付近を同期。現行サーバーはfolders空、parentなし。読込・失敗・戻る操作を保護|削除|D|37b9a11|
|B18|src/server/pin-write.js:54|saveMapData|base64から直接Drive保存。現行写真はpin-placement:614のsaveImportPhotoItem。:646はnull。旧画像要求は写真なしに化けないよう受付前に拒否|削除|P|37b9a11|
|B19|src/server/pin-write.js:94|saveMapData|requestIdなしの新規登録。pin-placement:628付近でrandomUUID非対応時は今もnull。キー付き予約・再送・履歴照合も残す|維持|P|37b9a11|
|B20|src/server/pin-delete.js:230|pinDeletePhotoMatches_|expectedFileIds省略のIDのみ再送。pin-deleteクライアント:125,175は送信。欠落・写真相違は削除前に拒否、完了履歴・後処理は保持|削除|P|37b9a11|
|B21|src/server/pin-delete.js:179|readPinDeleteReferences_|短いシートの幅制限。行・写真・音声の再照合に必要。列欠落から削除許可を広げない|維持|P|37b9a11|
|B22|src/server/import-receipts.js:667|inspectImportReceiptSchemaForSave_|import_receipts旧16・17列の受入。現行main:303–311は21列。旧幅は安全停止へ。実環境の列構成は未確認、既存行の補完・再作成禁止|削除|H|37b9a11|
|B23|src/server/import-receipts.js:725|ensureImportReceiptSchemaForSave_|旧幅の末尾補完。B22と同時に撤去。:4–25の新規初期化、:702の欠落・破損拒否、削除前の原本検査を残す|削除|H|37b9a11|
|B24|src/server/pin-write.js:104|saveMapData|再送キー付き保存時の旧見出し追加。B22と同時に停止へ。予約だけ残った場合に再追加しない|削除|H|37b9a11|
|B25|src/server/main.js:376|setupSheet|記入済み環境の履歴欠落時はユーザー確認。空環境の初期作成と喪失・破損を分離。通常操作では復元しない|維持|H|37b9a11|
|B26|src/server/main.js:13|readStoredPinEventAt_|日時セル読取。既存行の型は未確認。:24–44の文字列保護・復号も保存と再表示に必要|維持|H|37b9a11|
|B27|src/server/tracks.js:575|writeTrackSegmentsRevision_|中断した同一版の再送・確定版の保持。:664の保存、:606の後処理に必要。移行用ではない|維持|T|37b9a11|
|B28|src/server/tracks.js:1167|removeTrackShareRouteTargets_|空・不明の列を勝手に書き直さない。現在の削除も型付き共有参照を除去する|維持|S|37b9a11|

### 配布ツール

|ID|原本位置|関数名|目的・呼出し元・動的経路・現行利用と理由|判定|検査|SHA|
|---|---|---|---|---|---|---|
|B29|scripts/gas-dev.js:126|parsePush|--migrate受理。旧4本宛ての書込を停止。ヘルプ:129,227も同期|削除|G|37b9a11|
|B30|scripts/gas-dev.js:127|parsePush|--restoreによる旧4本復元受理。旧オプションは書込なしで拒否。5本→前の5本の手段を先に確保|削除|G|37b9a11|
|B31|scripts/gas-dev.js:50|preparePush|移行元・旧復元先だけ3ソース許可。ローカルと退避・現行の5本を検証し現行マニフェストのみ採用|削除|G|37b9a11|
|B32|scripts/gas-dev.js:154|push|旧復元時のmigration記録照合。新しい復旧元の照合・別退避・検査後の変更検出は保持|削除|G|37b9a11|
|B33|scripts/gas-dev.js:178|push|移行前の記録新設。F75・76とcreateHash依存を撤去。既存控え、読み戻し、通常更新を保持|削除|G|37b9a11|
|B34|scripts/gas-dev.js:219|main|snapshotのstyle欠落時に旧形式許可。5本固定、取得不足・空・余分・対象違いで停止。現行の退避機能は残す|統合|G|37b9a11|

## 測定記録と次工程

親が同一基準で保存した `before.txt`（measure-rebuild）と `routes-before.json`（measure-shared-routes）を読み取り、数値を照合した。保存先は統合作業ツリーの `.superpowers/sdd/2026-12-28-pin-popup-audio/`（Git管理外）。再測定なし。Windows、Node v24.22.1、Chromium 149.0.7827.55、合成入力各13回。B3で同環境・他の重い検査なしで `node scripts/measure-rebuild.js`、`node scripts/measure-shared-routes.js` を順に実行する。下表は中央値／最遅（ms）。実GAS、実音源、学校端末、音声の押下から再生までの検査は含まない。

|起動 startup.ms|起動 totalMs|audioCold.ms（変換用）|共有ルート300・1000・2000件（小数1桁）|
|---|---|---|---|
|87.5／94.4|235.3／246.9|0.5／0.6|0.2／0.3、0.3／0.4、0.7／0.8|

起動GAS要求4、背景1（vendor 0）、audioCold 1、写真操作2（写真取得1）、unplace 1。基準のLFバイト数はCode.js 427495、index.html 1919383、shared.html 233257、style.html 13227、appsscript.json 208。scripts 7本計49385（build-app 8034、gas-dev 11575、sync-audio-vendor 4806）。集計は各ファイルに `Buffer.byteLength(fs.readFileSync(file,'utf8').replaceAll('\r\n','\n'))` を適用。変更後の差と速度の評価はB3へ。

### 分担案

- B2aはF01–05、`pin-write.js#legacy` とbuild-appの組込順、drive-helpersの該当export、認可・書込・安全試験。生成順は親と担当を一本化する。README:359は親が更新。試験に実データを使わない。
- B2cはgas-devと模擬試験を独立に進められる。旧4本宛てを拒否し、現行5本を退避・復旧できることを先に確認。旧記録を削除しない。運用手順と学校向け説明は親へ。
- B2bはB2a後にdrive-helpers・pin-writeと共通試験を引き継ぐ。旧Drive群と履歴保護、版照合・再送、共有（routes・share・share-links・tracks・2画面を一組）、画面・開発用の順に小分けする。F21・F24の両方を撤去してから旧探索専用の祖先数・深さ定数を撤去可能。drive-photo.js:66,68の未参照定数とクライアント側の同名上限は区別する。ファイル容量、Inboxの走査上限、ショートカット判定は現役。F68–71の撤去は旧ダイアログ単位に限り、現役のaddPinsToRouteAtomicallyは残す。Aと重なる画面・地図・プレーヤーは合流後に再走査する。
- 旧幅や不明な共有対象は自動変換しない。実環境の参照形式と外部割当は親が反映前に確認する。主計画で確認した音声1件から他の行やトリガー構成は推定できない。B2の変更、全体validate、監査、反映・実機確認はこの基準調査の範囲外。

## 実施結果

### 配布ツール（B2c）

`eda31c9` で F75・F76 と専用の createHash 依存を削除。B29–33 の旧移行・旧復元分岐を削除し、B34 の取得検査を5本に統一。旧引数は送信前に拒否。現在の5本を確認した上で、前回のレビュー・直前取得・送信内容が揃う場合に限り、現行マニフェストを残して4ソースを戻せる。既存の退避物は変更していない。

`node --test tests/gas-dev.test.js tests/school-setup-guide.test.js` で42件合格。模擬環境で旧引数拒否、通常更新、復旧、レビュー後・取得中の変更検出、読み戻し相違を検査。実環境での復旧操作は行っていない。

### 旧APIと手動テスト（B2a）

`e792dc7` で F01–05 を削除。組み込み順の legacy 区間、Nodeの旧exportも撤去。旧APIの二段階更新を固定した試験を、現行の詳細編集と移動の両方向の競合・ロック解放を検査する試験に変更。READMEは検証環境とローカル試験を案内。リポジトリ外の独自割当は未確認。

親で再生成し、`node --test tests/edit-token-guard.test.js tests/spreadsheet-write-batching.test.js tests/gas-retry-policy.test.js tests/safety-baseline.test.js` 139件合格。配布GASの旧5関数とNodeの旧exportがなく、編集トークンなしの変更が拒否されることを確認。

### 画面とトラック取込（B2b）

親で `dc89aab` に統合。対象45件の内訳は削除24、統合15、保留6。保留行のSHAは調査基準。共通プレーヤーの再試行・手動操作、写真保持、共有の再認可は現役で、A合流後に音声変更で新たに未使用となった関数は見つからなかった。

|ID|結果|SHA|根拠と現行の検査|
|---|---|---|---|
|F37|削除|6e7ee8a|selectionTextは未参照。現在の選択範囲表示を維持。|
|F38|削除|6e7ee8a|setViewportStartは未参照。現行スクロール・波形操作を維持。|
|F39|削除|6e7ee8a|clearFullPointerは登録なし。pointerup・cancel・lostpointercaptureのfinishSeekPointerを維持。|
|F40|削除|6e7ee8a|createStateControllerとNode専用の別状態・従属処理・exportを除去。F89の実エディターloadMockを維持。|
|F41|保留|02851bb|window.HemisphereAudioEditor.setSelectionは変換結果の無効化と実変換試験が利用。外部利用の有無は未確認。|
|F42|保留|02851bb|playFullFromStartは同グローバルの公開操作。内部呼出しなしでも外部制御契約は未確認。|
|F43|保留|02851bb|同グローバルのgetResultはブラウザハーネス・実変換・破棄確認で利用。外部契約と同等の代替検査が未確定。|
|F44|削除|6e7ee8a|取込専用getResultを撤去。activeResultの有無で解放を判定し、非同期取消後のrelease失敗と成功時1回のみの解放を実測。|
|F45|統合|6e7ee8a|hasPendingDraftを現行getDraftに統合。保存失敗時の同一下書き、成功時null、同じ要求での再送を検査。|
|F46|削除|6e7ee8a|getLocationChoiceは読み手なし。位置選択と保存時の必須検査は維持。|
|F47|保留|02851bb|toPersistableItemの許可項目とruntime・Drive ID・URL・エラー情報の非混入を直接検査中。各保存形式すべてに対する同等の代替検査が未確定。|
|F48|削除|e96e947|addItemは試験だけ。現行createJobで20件、21件拒否、重複IDと空ID拒否を検査。単件追加の状態遷移試験のみ廃止。|
|F49|統合|e96e947|getCountsをjob.countsに統合。処理中、待ち、成功、失敗の実数を検査。|
|F50|削除|e96e947|キューのgetJobだけを削除。再使用後の完了結果と完了後cancelの戻り値の同一性、再試行・取消を検査。|
|F51|削除|e96e947|metadataOptionは未参照。現行フォームの選択肢と表示名を検査。|
|F52|保留|02851bb|ImportPreviewUI.getJobは表示・編集反映・失敗時解放を照合する観測点。コールバックだけでは保持状態を確認できない。|
|F53|保留|02851bb|ImportFlowController.getJobはphase3統合試験でUI・コントローラ・ワークフローの同じジョブ参照を照合。|
|F54|削除|e96e947|openMultiPhotoImportPreviewと専用hidePrimaryActionを撤去。現行MultiPhotoImportWorkflow.startで登録可能、編集反映、共有URLの1回解放、破棄を検査。|
|F55|統合|6e7ee8a|getReturnTargetを廃止し再試行後の操作スナップショットのreturnOverlayIdで確認。|
|F56|削除|e96e947|locationMessageForMetadataStatusを撤去。抽出境界はreadExifGps、表示はrefreshUploadPhotoStatusでGPSなし・非対応・不正値・読取失敗の文言と状態を検査。|
|F57|削除|e96e947|toItemPatchesは旧変換のみ。現行の照合結果検証、選択した項目だけの反映、安全な値の検査を維持。|
|F58|削除|e96e947|copyMatchはF57専用。照合結果の隔離と非公開情報の除外を維持。|
|F59|削除|e96e947|PhotoTrackMatchPreviewCoreの未参照safeErrorMessageだけを除去。エラー辞書とImportFlowControllerの同名関数を維持。|
|F60|削除|f945b8c|isPinInAnyVisibleRouteは静的試験のみ。実際の番号・線・フィルターと表示切替の検査に変更。|
|F61|統合|8568b95|computeSummaryをnormalizeTrackの集計へ統合。極値、空配列、標高・時刻なしを確認。|
|F62|統合|8568b95|形式別importFile入口を廃止。両形式の選択イベントと入力リセット、5 MiB境界、未選択・異常を検査。F101は維持。|
|F63|統合|8568b95|形式別syncDraftFromForm入口を廃止。共通saveで分割ルート2件の保存結果と部品表示を確認。F102は維持。|
|F64|削除|f945b8c|診断successの直接完了入口は呼出しなし。同期計測の戻り値と成功記録を検査。|
|F65|削除|f945b8c|診断failureの直接完了入口は呼出しなし。同期・非同期例外の伝播と失敗記録を確認。|
|F66|削除|f945b8c|matchesRouteFilterは未参照。現行のピン条件と型別ルート表示を維持。|
|F67|削除|f945b8c|getSelectedRoutePinIdSetはF66専用。B06のisShareRouteSelectionNoneは残した。|
|F68|削除|f945b8c|openBulkRouteAddへの画面入口なし。旧ダイアログのDOM・CSS・状態を撤去。|
|F69|削除|f945b8c|renderBulkRouteAddTargetsはF68専用。地図追加・D&D・並べ替えを維持。|
|F70|削除|f945b8c|applyBulkRouteAddはF68なしでは空のまま。登録ごと撤去し現行addPinsToRouteAtomicallyの重複・未配置・失敗時復元は維持。|
|F71|削除|f945b8c|closeBulkRouteAddと関連Escape・背景・モード切替・キャンセル登録を撤去。一括編集、削除、未配置化、解除を維持。|
|F72|削除|f945b8c|getRouteModeLabelは未参照。現行の道路・直線の編集を維持。|
|F73|統合|f945b8c|openRouteAddMenuは別名のみ。現行setRouteAddMenuOpenへの直接呼出しを維持。|
|F74|統合|f945b8c|getSharedContrastForegroundをgetReadableTextColorへ統合。実バッジと白黒コントラストを確認。|
|F106|統合|7313451|GeoJsonTrackImportUI.createと旧アダプター専用の返却項目・単件buildDraft経由の試験診断を撤去。TrackFileImportUI.createで両アダプターを使用。未参照の2 MiB表示用定数を除き各形式の5 MiB検査は維持。|
|F107|統合|7313451|形式別saveを共通saveへ。送信内容固定と保存中のロックを検査。|
|F108|統合|7313451|形式別retryを共通retryへ。応答喪失と分割保存の同一ペイロード再試行を維持。|
|F109|統合|7313451|形式別discardを共通discardへ。保存中は拒否、破棄後の次ファイル選択を確認。|
|F110|統合|7313451|形式別closeを共通closeへ。保存中の拒否、成功後の解放を検査。|
|F111|統合|7313451|形式別invalidateを共通invalidateへ。設定を閉じた後の旧応答が他形式に反映されないことを確認。|
|F112|統合|7313451|形式別isBusyを共通判定へ。GPX読込中のGeoJSON読取0回とGeoJSON下書き中のGPX拒否、破棄後の解除を検査。|

子の最終版でNode 1784件・Chromium 260件が合格。親で再生成後に別紙指定3本、GPX・GeoJSON・トラック共通取込、学校手順、プレーヤー統合の計8本240件合格。統合後の全体検証はIで行う。

### 共有とルート（B2b、サーバー）

Orcaの構成・実行受付値は `gpt-6.3-astra xhigh`。親で生成照合と指定3本・共有・認可・トラック保存の394件合格。各変更前に1・2・2・8件の失敗を確認。

|SHA|対象と結果|廃止した試験と現行の保証|
|---|---|---|
|224a04d|F10統合、B10・11削除|旧失効名の委譲試験を、認可付き有効・無効切替と旧名のGAS・Node不在検査に変更。|
|512900c|F31統合、F32・B13削除|単独の関係削除からキャッシュを先に処理する現行経路へ。文字列routeIdを持つ要求に限定。|
|1d2c75f|F33・35・36とB01削除、F34統合|旧ID直列化から型付き対象の作成と読取へ。空配列・明示全件・未知型拒否を区別。|
|e2710c4|B02・05統合、B03・04・09削除|旧IDや欠落から全件を許可する経路と道路の2引数を廃止。道路の二重照合と共有失効後の音声拒否を確認。|

F08・09は外部の保守用割当が不明のため保留。B08は他の設置先の列状態を確認できず、安全な見出し検査を維持。B27・28の保存中断復旧と不明な共有対象の保護は維持。指定テスト環境では2026-12-28にシートを読み取り、共有の型付き対象列あり、作成日時と型付き対象の2～1000行に値なし。履歴の見出しは現行21列と順序を含め一致。データ変更なし。

### Drive取込（B2b、サーバー）

`efbf9ec` でF11–25を削除。旧階層の一覧・読取とその専用処理、Nodeの専用export 2件を撤去。子孫を許可する旧ヘルパーの試験を、現行Inboxで直親以外・複数親・循環・親照会不能のときファイル取得や書き込みをしない試験に置換。`eb359cc` でB12の文字列分岐を削除。文字列を拒否し認可済みオブジェクトで動くことを維持。

Orcaの構成・実行受付値は `gpt-6.3-astra xhigh`。子で旧exportと15名の残存・旧分岐を検出後に修正。親で再生成・照合し、別紙指定3本とDrive・編集認可の284件合格。

### Drive取込画面（B2b）

`efe93e6` で F100 と B17 を削除。取込元は設定ルート直下に固定し、親子フォルダを含む旧応答を拒否する。保存先選択は別機能として維持。既存ピンに写真を付けるとき、権限エラーが元画面の裏に隠れる問題も修正。Orcaの構成・実行受付値は `gpt-6.3-astra xhigh`。

親で失敗を再現した共通試験2件から、廃止した一覧のスクロールと子フォルダボタンの検査だけを除いた。写真一覧のスクロール、保存先のアイコンと読み上げ名を維持。生成照合と別紙指定3本・Drive・共通2本の289件、Chromiumで失敗後の再表示と狭い画面から元のピンへ戻る2件が合格。

### 補助関数と配布物の境界（B2b）

Orcaの構成・実行受付値は `gpt-6.3-astra xhigh`。各変更で先行失敗1件を確認し、統合後に親で `vendor:check` と別紙指定3本・音声ライブラリ・編集キー・地図読取・トラック保存の253件合格。

|SHA|対象|判断と検査|
|---|---|---|
|99b42f2|F28統合|VMでだけ使う例外ラッパーを撤去。メニューと refreshEditUrlConfig_ で空欄、数式保護、秘密非表示を確認。|
|bd959f0|F26・27削除|PinDataで読み手のない2件を公開箇所ごと撤去し、地図読取を検査。|
|1299304|F29・30削除|単独シート取得を撤去。トラックと区間の見出し不正時に書き込まないことを確認。|
|9624569|F77統合|試験専用の置換処理とexportを撤去。実際のbuildAppとlocateVendorRegionで生成境界、古い配布物の無書込拒否を検査。|

F06・07は保留。現行メニューは refreshAndOpenEditUrl。手入力の独自利用やシート図形・外部からの旧名呼出しは、原本とシートのセル情報だけでは否定できないため、F07の当初の統合案を見送った。

### 保存・削除・履歴（B2b）

Orcaの構成・実行受付値は `gpt-6.3-astra xhigh`。担当の先行失敗は順に6・1・2・27件。親で旧見出しとRangeListの定数3件を撤去し、生成照合とNode全1819件合格。

|SHA|判定と旧試験の置換理由|
|---|---|
|042975c|B14・15削除、B16統合。版省略の成功と件数だけの分割更新を廃止。現行の単体・一括の版照合、競合時の無書込を検査。|
|e815111|B18削除、B19維持。写真直送を拒否し、UUID非対応環境の写真なし保存とキー付き再送の重複防止を維持。|
|555ba1d|B20削除、B21維持。IDだけの削除を拒否。写真なしも明示し、短いシートの再読取と原本保護を維持。|
|23aa62f|B22–24削除、B25・26維持。旧16・17列への補完成功を無書込停止に変更。空環境、未導入確認、喪失、破損、独自列、日時と文字列の保持を区別。|
|b8b2d4f|旧削除要求とRangeListの模擬処理を現行の送信・拒否経路に合わせた。|

### 共有画面（B2b）

`f5c61d1` でB06・F103を削除。旧IDや失効済みの対象を全件やルート名で表示する経路を「なし」に統一。`c1e09bd` でB07・F104・105を削除。型付き routes の欠落を旧一覧で補わず、不明型を除外し、読み手のない allowedRouteIds 状態を撤去した。Orcaの構成・実行受付値は `gpt-6.3-astra xhigh`。変更前の静的4件・Chromium 3件の失敗から、型別の表示、同じIDの異種ルート、道路と音声の再認可を確認。親で `eec7eaa` に統合し再生成、別紙3本と対象4本の226件合格。

## B3　整理と音声操作の差分

変更前は `37b9a11`、音声込みは `eec7eaa` の原本を再生成したもの。整理だけの版は同じ統合原本の src・scripts・tests・appsscript.json・package.json を別の空フォルダに展開し、`git diff 37b9a11 fbcbfa9 -- src tests/browser/harness-server.js` の差分を逆適用した。地図試験用のLeafletは同じインストールから用意し、各版で生成一致を確認。計測用の独立生成であり、配布版の復旧元には使わない。

### 変更の内訳

|対象|変更前|整理だけ|音声込み|
|---|---:|---:|---:|
|関数定義（入れ子を含む）|4152|4016|4034|
|サーバー|830|778|778|
|クライアント|1699|1642|1649|
|ページ|1441|1416|1420|
|地図|41|41|48|
|開発ツール|141|139|139|
|GAS公開関数|67|61|61|
|Code.js（以下LF換算バイト）|427495|393655|393655|
|index.html|1919383|1895464|1899163|
|shared.html|233257|232198|236413|
|style.html|13227|13227|14363|
|appsscript.json|208|208|208|
|scripts/build-app.js|8034|8011|8011|
|scripts/gas-dev.js|11575|11213|11213|
|scripts/sync-audio-vendor.js|4806|4550|4550|

関数定義は整理で136件減り、音声対応で18件増えた。入口57件は全て解決し、GASの公開関数で入口未確定なのはF06〜09の4件。関数候補112件の実績は削除58、統合20、維持24、保留10。分岐34件は削除23、統合4、維持6、保留1。候補数には従属する無名関数などを重複計上しない。位置と同名の区別は上の各IDを参照。

削除　F01 updatePin、F02 testSaveMapData、F03 testUpdatePin、F04 testRouteCRUD、F05 debugSpreadsheet、F11 legacyListDrivePhotoImportFolder_、F12 legacyReadDrivePhotoImportFile_、F13 countEntry、F14 getDrivePhotoImportParent_、F15 isDriveOriginalArchiveFolder_、F16 resolveDrivePhotoImportFolderId_、F17 getDrivePhotoImportAssociations_、F18 drivePhotoImportFolderName_、F19 isDriveFolderWithinRoot_、F20 isDriveFileWithinRoot_、F21 isDriveItemWithinRoot_、F22 drivePhotoImportTrashState_、F23 drivePhotoImportItemId_、F24 isDriveItemWithinRootForImport_、F25 resolveDriveOriginalFolder_、F26 normalizeSearchText、F27 chooseSpreadsheetId、F29 openTracksSheet_、F30 openTrackSegmentsSheet_、F32 readLatestRouteCacheEntryForRoute_、F33 serializeShareRouteIds_、F35 normalizeShareRouteIds_、F36 getExistingRouteIdSetForShare_、F37 selectionText、F38 setViewportStart、F39 clearFullPointer、F40 createStateController、F44 getResult、F46 getLocationChoice、F48 addItem、F50 getJob、F51 metadataOption、F54 openMultiPhotoImportPreview、F56 locationMessageForMetadataStatus、F57 toItemPatches、F58 copyMatch、F59 safeErrorMessage、F60 isPinInAnyVisibleRoute、F64 success、F65 failure、F66 matchesRouteFilter、F67 getSelectedRoutePinIdSet、F68 openBulkRouteAdd、F69 renderBulkRouteAddTargets、F70 applyBulkRouteAdd、F71 closeBulkRouteAdd、F72 getRouteModeLabel、F75 migrationRecord、F76 digest、F100 navigate、F103 isShareRouteSelectionNone、F104 normalizeSharedAllowedRouteIds、F105 isSharedRouteSelectionNone

統合　F10 revokeShareLink、F28 buildEditUrl_、F31 deleteRoutePinsForPinIds_、F34 serializeShareRouteTargets_、F45 hasPendingDraft、F49 getCounts、F55 getReturnTarget、F61 computeSummary、F62 importFile、F63 syncDraftFromForm、F73 openRouteAddMenu、F74 getSharedContrastForeground、F77 replaceVendorRegion、F106 create、F107 save、F108 retry、F109 discard、F110 close、F111 invalidate、F112 isBusy

保留　F06 promptWebAppUrl、F07 showEditUrlDialog、F08 invalidateRouteCacheForPin、F09 invalidateRouteCacheForRoute、F41 setSelection、F42 playFullFromStart、F43 getResult、F47 toPersistableItem、F52 getJob、F53 getJob

### 合成入力によるローカル測定

Windows 10.0.26300、Core i7-9700、Node 24.22.1、Chromium 149.0.7827.55。B1と同じ2スクリプトを他の重い検査と重ねず直列実行。各1回の予熱後13回、値は中央値／最遅（ms）。共有経路の単独測定は小数第1位に丸めた。

|測定項目|変更前|整理だけ|音声込み|
|---|---:|---:|---:|
|audioAfterInit.ms|0.4／0.5|0.4／0.6|0.4／0.6|
|audioCold.ms|0.5／0.6|0.5／0.7|0.5／0.8|
|photo.detailMs|5.2／7.4|3.6／5.6|3.8／6.3|
|photo.ms|0.096／0.124|0.106／0.164|0.1／0.136|
|photo.popupMs|6.3／11.8|6.5／7.2|6.8／12.7|
|read.ms|0.827／0.985|0.841／0.934|0.797／1.264|
|routes1000.ms|0.3／0.4|0.4／0.5|0.5／0.7|
|routes2000.ms|0.7／0.9|0.7／0.9|0.7／1|
|routes300.ms|0.3／0.4|0.2／0.3|0.2／0.3|
|save.ms|4.396／4.981|4.236／4.75|4.209／4.993|
|shared.ms|1.526／1.695|1.55／1.638|1.494／1.604|
|startup.earlyMs|68／72.8|63.9／67.8|66.2／72.1|
|startup.loadMs|100.3／105.1|99.1／114.2|98.9／105.4|
|startup.ms|87.5／94.4|83.5／87.7|85.5／94.4|
|startup.totalMs|235.3／246.9|228.8／242.5|231.3／255|
|unplace.clientMs|2.8／3.2|2.6／3|2.6／3|
|unplace.ms|0.267／0.363|0.271／0.447|0.262／0.314|
|view.ms|1.949／2.256|1.942／2.371|1.88／2.062|
|単独 1000|0.3／0.4|0.3／0.4|0.3／0.4|
|単独 2000|0.7／0.8|0.6／0.9|0.6／0.9|
|単独 300|0.2／0.3|0.1／0.4|0.1／0.4|

3版とも全回で要求数は同じ。起動4回（別途HTTP 3回）、背景1回（変換ライブラリ0回）、読取・通常閲覧・共有・一括未配置化は各1回、保存20回、写真2回（うち写真本体1回）、音声変換ライブラリは初回・初期化後の試験で各1回。audioColdは変換ライブラリの読込。吹き出しは変更前に再生機能がなく、速度比は算出しない。起動全体の中央値の差は小さく最遅値も変動し、高速化は断定できない。

統合原本 `eec7eaa` での吹き出し再生（Chromium、実Leaflet、合成無音MP3、GAS模擬）。押下から playing までの単回値は編集初回24.5 ms・1要求、再表示21.8 ms・追加0要求。共有初回20.2 ms・1要求、再表示20.1 ms・追加1要求。初回のピン表示だけでは両方とも取得0回。実GASでの待ち時間・聴取結果は含まない。

## 独立監査と採否（対象 cb827f0）

### D2　Opus 5.6 high

- D2-1 採用。共有リンクの途中に空行があり、指定トークンが空の場合に有効行と一致し得る。既存の問題だが共有音声に影響するため、照合前に空の指定を拒否する。
- D2-2 採用。型付きルートを持つ無効リンクを再び有効にすると、管理画面で「なし」と見えたルートが公開される。保存した対象と現在の停止状態を分けて表示する。
- D2-3 採用。区切り文字が手順内のコード自身と一致して照合を省略した。見出し行だけを区切り、全IDを検査するよう修正。`37b9a11` の原本で空集計を再現後、修正版で112関数・34分岐を照合。複製からB34を外すと検査が失敗した。
- D2-4 説明を採用。手元の検査に失敗すると復旧も止まる。直前の検査を維持するため迂回操作は追加せず、開発手順に失敗時の再検証と再取得を明記。

### C1　Hydrogen high（生徒の操作）

- 個別ピンにフォーカスしてEnter・Spaceを押しても吹き出しが開かない。クリックなら開くため、同じ操作に到達できるようキー対応を採用。再生中も「音声を再生」と読み上げるプレーヤーには状態を限定しない名前を採用。
- 一覧が読み込み中で0件のままになる指摘は製品修正を見送り。評価用にマーカーだけ追加した場合に再現し、親が同じ2件を通常の起動経路で渡すと一覧に表示された。
- 小さい標準操作部は375×812でもタップで停止・再開できたのでブラウザ標準を維持。写真上の情報ボタン等の視認性は背景ごとに異なるため実機での確認を保留。「未対応」は編集画面のピンの状態を表す既存表示であり、音声のエラーとは分けて維持。

### C2　Sonnet 5.6 high（初見のREADME）

全6件を採用。画面・原本と照合し、学校向け手順を次のように修正した。

1. 条件を付けずに発行すると地図にない未配置の添付まで渡る。条件に一致する未配置も含めて確認するよう明記。
2. 未配置には吹き出しがないため、一覧から詳細のプレーヤーを開く方法を画面別に追記。
3. 吹き出しの「その他の操作」は初期表示で見えないためⓘの中と明記。
4. 1件では一括編集が使えないため、単体メニューと2件以上の一括操作を分けた。
5. 「配置」にマウスを重ねても矢印キーで移動できないため、Tabでのフォーカス移動を明記。
6. 公開済みの旧版から4本を入手できないため、配布担当者から受け取った一式を開く手順に統一。

### D1　Neon high（配布物・画面）

1. 採用。375×667・375×550で写真付き音声ピンを開くと下部シートに操作部が隠れる。表示判定だけでなく実際のタップで再検査する。
2. 採用。短画面と初回の再生拒否を実ブラウザで検査し、手動再生で追加取得がないことを確かめる。
3. 採用。詳細で形式上は音声でも中身が破損したデータを開くと失敗が表示されない。同じプレーヤーで再試行できるようにする。
4. 採用。アプリ内の使い方から直接再生を見つけられないため案内を追加する。
5. 採用。手入力などで有効フラグと失効日時が両方ある行は、サーバーでは失効済みとなる。管理画面でも失効日時を優先する。

### E　修正後の検査

- 共有の空トークンは `88b179f` で読取前に拒否。統合・再生成後に共有の変更・対象・音声30件が合格。配布ツールの更新・復旧と学校向け手順を含む合成データ検査は212件合格。
- `4c95b47` でC1・D2-2・D1-3〜5を統合。親で関連Node 54件、Chromium 89件合格。マーカーのEnter・Spaceとルート追加、停止中の対象表示と再有効化、破損時のURL解放と再取得、旧エラーの無視を確認。プレーヤーの名前を「ピンの音声」に変更した。READMEの共有停止とキー操作も画面に照合し、手順・ヘルプ23件合格。

- `8fef161` でD1-1・2を統合。幅640px以下かつ高さ780px以下の音声吹き出しで下部パネルと写真の高さを調整。閉じると元に戻す。375×550・667・812、1280×812でタップまたはクリックが実際に届くことを検査。拒否試験は初回だけブラウザの再生拒否を模擬し、以降は標準操作で再生する。

### Eの再測定（原本 8fef161）

関数定義4037件（基準比115件減）。サーバー778、クライアント1649、ページ1420、地図51、開発ツール139。Iから増えた3件はキー操作。GAS公開61件、入口57件の未解決0、外部利用未確認の4件は維持。候補の採否と開発ツールのサイズはB3と同じ。配布物はLF換算で Code.js 393692、index.html 1900792、shared.html 237852、style.html 14957、配布用マニフェスト208バイト。

B3と同じ環境・入力で予熱後13回、中央値／最遅（ms）。全要求数はB3と一致。起動4回で、所要時間には環境差があるため速度改善は断定しない。

|項目|中央値／最遅|項目|中央値／最遅|
|---|---:|---|---:|
|startup.totalMs|223.6／237.1|startup.ms|83／90.3|
|startup.earlyMs|64.2／70|startup.loadMs|95.4／100.6|
|audioAfterInit.ms|0.4／0.6|audioCold.ms|0.5／0.5|
|photo.popupMs|6.5／7.5|photo.detailMs|4／11.9|
|photo.ms|0.103／0.156|read.ms|0.798／1.029|
|save.ms|4.134／4.795|shared.ms|1.504／1.711|
|unplace.clientMs|2.7／3|unplace.ms|0.264／0.36|
|view.ms|1.816／2.052|routes300.ms|0.2／0.3|
|routes1000.ms|0.3／0.4|routes2000.ms|0.7／0.9|
|単独 300|0.1／0.3|単独 1000|0.3／0.4|
|単独 2000|0.6／0.9| | |

吹き出しの押下から playing まで（単回、合成無音MP3）。編集は初回27.9 ms・取得1回、再表示22.4 ms・追加0回。共有は初回21.5 ms・取得1回、再表示21.6 ms・追加1回。共有は再認可のため再取得する。Node 1825件、Chromium 297件、生成照合・構文・差分検査に合格。
