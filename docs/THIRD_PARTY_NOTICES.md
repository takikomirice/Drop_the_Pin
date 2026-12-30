# 配布ファイルに同梱したライブラリ

学校で使う4本（`Code.js`、`index.html`、`shared.html`、`style.html`）には、同梱コードと一緒に通知と入手先を収めています。学校での導入に追加ファイルやビルドは不要です。コピーするときはコメントも含めてください。

## 地図のピンをまとめて表示する処理

`index.html` と `shared.html` の `MAP_EXPERIENCE_START` 直後に **leaflet.markercluster 1.5.3** の著作権表示（Copyright 2012 David Leaver）と MIT 許諾全文があります。[配布元のソースとライセンス](https://registry.npmjs.org/leaflet.markercluster/-/leaflet.markercluster-1.5.3.tgz) の `dist/leaflet.markercluster.js` と `MIT-LICENCE.txt` を使用しています。[同梱した許諾全文](../vendor/leaflet.markercluster-LICENSE.txt)も参照できます。

## 編集画面の音声変換

`index.html` 先頭の `AUDIO_VENDOR_BUNDLE_START` から `AUDIO_VENDOR_BUNDLE_END` までに音声変換コードがあります。起動時にこの部分を取り除き、編集権限を確認した後、必要になった時点でコメントごと読み込みます。`shared.html` には含まれません。

次の2つは **Copyright (c) 2026-present, Vanilagy and contributors**、[Mozilla Public License 2.0（MPL-2.0）](https://www.mozilla.org/en-US/MPL/2.0/) です。先頭のコメントに入手先、末尾に両者共通の著作権表示と原文の通知があります。各アーカイブを展開すると `package/src/` にソース、`package/LICENSE` に許諾全文があります。

| 用途 | 固定版のソースと配布コード | 許諾全文 |
| --- | --- | --- |
| 音声の変換と出力 | [mediabunny 1.50.8](https://registry.npmjs.org/mediabunny/-/mediabunny-1.50.8.tgz) | [LICENSE](../vendor/mediabunny-LICENSE.txt) |
| MP3 エンコーダの登録と処理 | [@mediabunny/mp3-encoder 1.50.8](https://registry.npmjs.org/@mediabunny/mp3-encoder/-/mp3-encoder-1.50.8.tgz) | [LICENSE](../vendor/mediabunny-mp3-encoder-LICENSE.txt) |

MP3 エンコーダは [The LAME Project](https://lame.sourceforge.io/) の **LAME MP3 Encoder 3.100** を WebAssembly（WASM）として組み込んでいます。[LAME のライセンス案内（LGPL）](https://lame.sourceforge.io/license.txt) と [3.100 のソース配布先](https://sourceforge.net/projects/lame/files/lame/3.100/) を参照してください。LAME の利用条件は上記2パッケージの MPL とは別です。

## 開発者が再生成・差し替えを行う場合

通常は本アプリの開発用一式と Node.js・npm を使います。[package-lock.json](../package-lock.json) の `resolved` と `integrity` で取得元と内容を照合できます。`npm ci` で固定版を導入し、`.\npm.cmd run build:app` を実行します。地図は [地図の生成処理](../scripts/sync-map-experience.js)、音声は [音声の生成処理](../scripts/sync-audio-vendor.js) がパッケージの配布コードを使います。この操作では LAME 自体をコンパイルしません。

LAME を変更して組み込み直す場合は、上記の音声2パッケージと同じ版の Mediabunny 開発用一式も必要です。配布パッケージの `package.json` の `repository` を参照し、対応する版を確認してください。npm のアーカイブには `src/` が入っていますが、共通の `shared/` やビルド用の `scripts/` などは揃いません。

1. エンコーダの `README.md` の「Building and development」を開き、Emscripten を利用できる環境で LAME 3.100 を用意します。同節の SIMD などの設定で `emconfigure ./configure`、`emmake make clean`、`emmake make` を実行します。
2. Mediabunny の `packages/mp3-encoder/` に移り、作成した `libmp3lame/.libs/libmp3lame.a` を `build/libmp3lame.a` に置きます。C ブリッジ `src/lame-bridge.c` が参照する `lib/lame.h` も使用版と合わせます。README の `emcc` コマンドでこのブリッジとライブラリをリンクし、WASM を含む `build/lame.js` を生成します。
3. Mediabunny の開発用ルートで依存を準備し、`npm run build` でワーカーを含むパッケージを作ります。本アプリの開発用コピーで `npm ci` の後に対象のパッケージをビルドしたものと差し替えます。先に差し替えると `npm ci` で元に戻ります。
4. 変更したソースとビルド条件を保存し、通知・入手先も実際の配布内容に合わせます。異なる版やライセンスでは生成処理が停止するため、固定依存、生成処理、音声の版を照合するサーバーとクライアントを一緒に見直してください。本アプリで `.\npm.cmd run build:app`、`.\npm.cmd run validate` を実行し、[開発手順](DEVELOPMENT.md)に従って編集・再生を確認します。

ここで示した再構築方法は配布パッケージの資料とソースに基づきます。LAME からの再ビルド、配布バイナリとの一致、差し替え後の動作は未検証です。再配布時には対応ソースの提供や再リンクの条件を含め、各ライセンスを確認してください。この文書は法務上の適合判定を行うものではありません。
