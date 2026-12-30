# Drop the Pin!

**English** · [日本語](README.ja.md)

Map a field trip with photos and sound clips, then compare the route you planned with the one you took. Drop the Pin! runs in Google Apps Script. It stores pins in a Google Sheet and media in Drive.

[Download v3.0.0](https://github.com/takikomirice/Drop_the_Pin/releases/tag/v3.0.0) · [Member access](docs/guide.md#member-access) · [Legacy setup](docs/guide.md#create-a-map) · [Try six stops in Tokyo](docs/guide.md#six-stops-in-tokyo) · [Update or recover](docs/guide.md#update-an-existing-map) · [Check sharing](docs/guide.md#check-sharing)

![Silent playback at 1.5× from Tokyo Tower to Minato City Hall. The stop card changes on arrival.](docs/screenshots/en-playback.gif)

The v3.0.0 demo follows six stops from Tokyo Tower to the National Diet Building. The dashed line connects the planned stops. The solid line follows a simulated GPS recording. [Desktop and mobile screenshots and credits](docs/screenshots/README.md#english)

## Explore a trip

1. **Open a stop.** Select pin 1, then select the photo to see Tokyo Tower lit up at night. At a stop with a recording, choose **Play audio**. The playback example uses a silent test clip.
2. **Compare routes.** Open **Routes → Journeys**. In the top list, pick a trip with both a plan and a recording. Choose **Compare** in the display menu to see the dashed plan and the solid recording.
3. **Follow the track.** Choose **Recording** for playback, then select **Play route**. Select **Back to map** to return. On a shared link, open **Routes** to play a route the owner included.

![A dashed walking plan and a solid simulated GPS track overlaid on a map of six Tokyo stops](docs/screenshots/en-desktop-compare.png)

**[Add audio to a photo pin on desktop](docs/guide.md#attach-audio-to-a-pin)**. Preview clips from 0.5 to 120 seconds in full. Longer recordings open the range editor. Check the MP3 and save to keep both photo and sound.

[Zoom, audio and CSV screenshots](docs/screenshots/README.md#edit-a-stop) · [Import photos and pins](docs/guide.md#import-pins-and-photos) · [Check an uncertain save](docs/guide.md#check-an-uncertain-save)

On your own map, place photos by GPS, match them to a track by time or set pins by hand. [Import GPX or GeoJSON](docs/guide.md#import-and-match-a-recording) to compare a track from another device with your plan.

For walking or cycling, connect stops with straight lines or import a GPX route you prepared in advance. Keep the original GPX file separately. Road routing is available only for driving. The app can reuse a matching route saved in the spreadsheet. It asks for confirmation each time it sends stop coordinates to OSRM.

At widths of 640 CSS pixels or less, you cannot edit pins, save or export journeys, or manage sharing. Testing on physical phones and school networks is still pending.

<a name="学校で使うには"></a>

## Get started

**[Member access and a class of 35](docs/guide.md#member-access)** For a new map, the installer links a blank sheet before deployment and opens **Start your map** at the regular URL. No URL copying is needed. Use **More → Management · Members** to set group editing limits or pause editing. Paused members and unidentified visitors can still view the map if the deployment admits them. Test privately with sample data. Multi-account access has not been verified for school use.

Only the installer can [import from Google Classroom](docs/guide.md#classroom). Choose a class you teach and select **Review entries** to check students by name. Email addresses stay hidden until you select **Show email** for one student. You can also paste addresses without enabling Classroom.

Use ○ at the top right for the map, language, theme and full screen. For existing maps, first check [migration and recovery in Japanese](docs/DEVELOPMENT.md#メンバー方式の設置と復旧). The setup and update steps below cover legacy access.

**Visiting a map?** Open the link or scan the QR code from your teacher. A map set to **Only myself** is visible only to its owner.

**Creating a map?** Use a new private spreadsheet on a computer. Follow the [copy table](docs/guide.md#copy-table) for the four matching files in v3.0.0, `Code.js`, `index.html`, `shared.html` and `style.html`. English is the default. For Japanese, add `Ja.js` from the same kit and press the globe to switch to **日本語**. Keep the project's own manifest. The repository copy allows anonymous access. The older [v2.2.0 release](docs/RELEASE_NOTES.md#v220) uses three files. Avoid mixing versions.

<a name="シートと保存先を準備する"></a>

[Prepare private storage and test as the owner](docs/guide.md#prepare-storage-and-test-privately) before sharing. **Anyone with app access can open the regular URL to see the entire map and hear all pin audio**, even if you revoke a filtered link. Check photo permissions before uploading. The app enables link sharing on display copies, even for owner-only maps. Keep private material on a separate map. Keep the sheet, backups, edit link and key private.

<a name="既存の地図を更新する"></a>

**Already have a map?** [Back up and check the save history](docs/guide.md#update-an-existing-map) before changing any files. Restoring code alone cannot restore data.

[学校で使うには](README.ja.md#学校で使うには) · [シートと保存先を準備する](README.ja.md#シートと保存先を準備する) · [既存の地図を更新する](README.ja.md#既存の地図を更新する)

## Documentation

[User guide](docs/guide.md) · [Data and limits](docs/guide.md#data-and-limits) · [Language packs](docs/localization/README.md) · [Development (Japanese)](docs/DEVELOPMENT.md) · [Release notes (Japanese)](docs/RELEASE_NOTES.md)

[MIT license](LICENSE) · [Third-party notices](docs/THIRD_PARTY_NOTICES.md)
