# Six stops in Tokyo / 東京の6地点

[English](#english) · [日本語](#日本語)

## English

### Edit a stop

Use the [desktop editor](../guide.md#attach-audio-to-a-pin) to add a clip to Tokyo Tower. Select an image to enlarge it.

| 8 seconds · Play selection | 2 min 30 sec · Set the start and end |
| --- | --- |
| [![All eight seconds are selected. Edit audio range is optional.](en-listen.png)](en-listen.png) | [![The waveform highlights 50 seconds from 00:15 to 01:05. The buttons below adjust each end.](en-trim.png)](en-trim.png) |

| [Review a CSV](../guide.md#import-pins-and-photos) | [Inspect a photo](../guide.md#zoom-in-on-a-photo) |
| --- | --- |
| [![Six rows need review before Start import. Scroll for the remaining stops.](en-import.png)](en-import.png) | [![Tokyo Tower centered at 150% with View full photo below and Close at the top](en-zoom.png)](en-zoom.png) |

### Viewing and playback

Follow a walking plan from Tokyo Tower through Minato City Hall, Tsukiji Hongwanji, Kabukiza Theatre and Hibiya Public Hall to the National Diet Building. Straight lines show the order of visits. The separate GPS example is synthetic. Neither line gives walking directions.

Use **○** at the top right to show or hide the controls. The map button switches between the standard map and shaded relief. The globe switches between English and Japanese in this example. Pin names stay as entered.

Select an image for the full view. During playback, zoom in to follow the first two stops. The desktop example runs at 1×. On the phone, tap **1×** to play at 1.5×.

| Desktop (1280 × 800) | Simulated phone (390 × 844) |
| --- | --- |
| **1. Find pin 1.** [![Six numbered pins connected by straight lines beside the Tokyo pin list](en-desktop-map.png)](en-desktop-map.png) | [![The six stops above the Pins and Routes tabs](en-mobile-map.png)](en-mobile-map.png) |
| **2. Select Tokyo Tower.** [![The left panel shows the illuminated tower at night and the next stops](en-desktop-photo.png)](en-desktop-photo.png) | [![Tokyo Tower photo and Play audio below the map](en-mobile-photo.png)](en-mobile-photo.png) |
| **3. Select Play audio.** [![Pause button and elapsed time beneath the photo](en-desktop-audio.png)](en-desktop-audio.png) | [![The silent test clip playing in the stop panel](en-mobile-audio.png)](en-mobile-audio.png) |
| **4. Use ☰ to return to the list, then expand Tokyo plan under Routes.** [![Expanded straight-line plan showing the first five of six stops](en-desktop-route.png)](en-desktop-route.png) | [![The ordered list from Tokyo Tower to the National Diet Building in Routes](en-mobile-route.png)](en-mobile-route.png) |
| **5. Open Journeys, choose Tokyo visit and select Compare.** [![Dashed plan and solid recording with a gap between stops 3 and 4](en-desktop-compare.png)](en-desktop-compare.png) | [![Compare shows a 5.41 km plan, a 5.29 km sample recording and six matched stops](en-mobile-compare.png)](en-mobile-compare.png) |
| **6. Change Compare to Recording, then select Play route.** [![Playback from Tokyo Tower towards Minato City Hall with the photo at upper left](en-desktop-playback.png)](en-desktop-playback.png) | [![Position marker and playback controls at 1.5×](en-mobile-playback.png)](en-mobile-playback.png) |

### Watch the first two stops

![Silent playback at 1.5× from Tokyo Tower to Minato City Hall, where the stop card changes](en-playback.gif)

[Try the six-stop example](../guide.md#six-stops-in-tokyo) · [Back to the overview](../../README.md)

### Sources

- We captured the editor panels and read-only map in Drop the Pin! v3.0.0 using Playwright and Chromium in the [local harness](../../tests/browser/harness-server.js). The editor viewport was 1440 × 1080 (1024 × 768 for the photo). Google services and the phone viewport were simulated. These captures do not verify a live deployment, a physical phone or sound quality.
- The [six stops](../../tests/fixtures/glass-route.js), CSV and test tones use sample data. We entered names separately in each language and used no personal data or real tracks.
- Map [© OpenStreetMap contributors](https://www.openstreetmap.org/copyright) (ODbL), displayed with [Leaflet](https://leafletjs.com/). The plan and two recording segments are sample data. The gap is excluded from the recorded time.
- [Tokyo tower (50778843556)](https://commons.wikimedia.org/wiki/File:Tokyo_tower_%2850778843556%29.jpg) by 9bic, via Wikimedia Commons, [CC0 1.0](https://creativecommons.org/publicdomain/zero/1.0/). The stop panel fits the photo to its frame.
- The read-only audio player uses [synthetic silence](../../tests/browser/pin-popup-audio.spec.js). The silent GIF is a continuous capture of playback in the app.

## 日本語

### 地点を編集する

[PCの編集画面](../guide.ja.md#ピンに音声を付ける)で東京タワーに音声を付ける例です。画像を押すと拡大できます。

| 8秒の音声をそのまま試聴 | 2分30秒の音声から範囲を選択 |
| --- | --- |
| [![8秒全体を選択。必要なときだけ「音声範囲の編集」を開く](ja-listen.png)](ja-listen.png) | [![波形の15秒から1分5秒までの50秒間を選択。下のボタンで開始・終了を調整できる](ja-trim.png)](ja-trim.png) |

| [CSVの取込確認](../guide.ja.md#ピンと写真を取り込む) | [写真の拡大と移動](../guide.ja.md#写真を拡大する) |
| --- | --- |
| [![登録開始前の要確認は6件。スクロールして残りの地点を確認する](ja-import.png)](ja-import.png) | [![東京タワーを150%に拡大して中央に移動。下に「写真を全体表示」、上に「閉じる」がある](ja-zoom.png)](ja-zoom.png) |

### 閲覧と再生

東京タワーから港区役所、築地本願寺、歌舞伎座、日比谷公会堂を経て、国会議事堂へ向かう徒歩の計画です。直線は訪問順を示します。比較用のGPS記録は別に作った合成例です。どちらの線も道案内には使えません。

右上の **○** で表示操作を開閉します。地図ボタンで通常地図と陰影起伏図を切り替えます。この例では地球儀を押すと英語と日本語が切り替わります。入力したピンの名前は変わりません。

画像を選ぶと原寸で開けます。再生中に地図を拡大すると、最初の2地点を追えます。PCの例は等速です。スマホでは「1×」を押して1.5倍速にしています。

| PC幅（1280 × 800） | スマホ相当（390 × 844） |
| --- | --- |
| **1. 1番のピンを探す。** [![東京の6地点を直線で結んだ地図と左側のピン一覧](ja-desktop-map.png)](ja-desktop-map.png) | [![6地点の地図と下部の「ピン」「ルート」タブ](ja-mobile-map.png)](ja-mobile-map.png) |
| **2. 東京タワーを選ぶ。** [![左の地点パネルにライトアップされた夜の東京タワーと次の地点を表示](ja-desktop-photo.png)](ja-desktop-photo.png) | [![地図の下に東京タワーの写真と「音声を再生」ボタンを表示](ja-mobile-photo.png)](ja-mobile-photo.png) |
| **3. 「音声を再生」を押す。** [![写真の下の一時停止ボタンと再生経過時間](ja-desktop-audio.png)](ja-desktop-audio.png) | [![地点パネルで無音の試験データを再生中の画面](ja-mobile-audio.png)](ja-mobile-audio.png) |
| **4. ☰ で一覧に戻り、「ルート」の「東京の計画」を開く。** [![直線の計画を開き、6件のうち5番まで見えているルート欄](ja-desktop-route.png)](ja-desktop-route.png) | [![東京タワーから国会議事堂までの6地点を訪問順に並べた一覧](ja-mobile-route.png)](ja-mobile-route.png) |
| **5. 「旅行」で「東京巡り」を開き、「比較」を選ぶ。** [![計画の破線と記録の実線。3番と4番の間で記録が途切れている](ja-desktop-compare.png)](ja-desktop-compare.png) | [![計画5.41 km、合成記録5.29 km、確定した立ち寄り6件の比較画面](ja-mobile-compare.png)](ja-mobile-compare.png) |
| **6. 「比較」を「実際」に切り替え、「ルートを再生」を押す。** [![左上に東京タワーの写真を表示し、港区役所へ向かう再生画面](ja-desktop-playback.png)](ja-desktop-playback.png) | [![現在位置のマークと1.5倍速の再生操作](ja-mobile-playback.png)](ja-mobile-playback.png) |

### 最初の2地点を再生

![東京タワーから港区役所まで1.5倍速で進み、到着すると地点表示が切り替わる無音GIF](ja-playback.gif)

[東京の6地点を試す](../guide.ja.md#東京の6地点を巡る) · [概要に戻る](../../README.ja.md)

### 撮影方法と出典

- Drop the Pin! v3.0.0 の編集パネルと通常閲覧画面を[ローカルのテスト環境](../../tests/browser/harness-server.js)で開き、Playwright と Chromium で撮影しました。編集パネル撮影時の表示領域は1440 × 1080、写真のみ1024 × 768です。Google サービスとスマホの表示幅は模擬環境です。実際の Apps Script、スマホ実機、音質は確認していません。
- [6地点](../../tests/fixtures/glass-route.js)とCSV、試験音は撮影用のサンプルです。名称は日英別に用意し、個人情報や実際の移動記録は使っていません。
- 地図は [© OpenStreetMap contributors](https://www.openstreetmap.org/copyright)（ODbL）、表示は [Leaflet](https://leafletjs.com/) です。計画と2区間の記録は撮影用の例です。記録の経過時間からは中断を除いています。
- 夜の写真は 9bic 撮影の [Tokyo tower (50778843556)](https://commons.wikimedia.org/wiki/File:Tokyo_tower_%2850778843556%29.jpg)（Wikimedia Commons、[CC0 1.0](https://creativecommons.org/publicdomain/zero/1.0/)）です。アプリが地点パネルの枠に合わせて表示しています。
- 通常閲覧の音声には[合成した無音データ](../../tests/browser/pin-popup-audio.spec.js)を使いました。無音GIFはアプリの再生画面を連続収録したものです。
