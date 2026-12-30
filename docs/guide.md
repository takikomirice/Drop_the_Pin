# Drop the Pin! setup and user guide

[Overview](../README.md) · English · [日本語](guide.ja.md) · [Translate the app](localization/README.md)

Build a map with photos, audio and routes in Google Sheets and Apps Script. Place pins from photo GPS data or by hand, import tracks and share a read-only view.

**Students and viewers** — Open the link or QR code your teacher gave you. Only the owner can open a map deployed for **Only myself**. If access fails, ask your teacher. To build your own map, use a new private project approved by your school.

**Teachers** — Anyone who can access the app can remove the query starting at `?` and use the regular URL to see the **entire map** and play audio on all pins. Filters and revoking a link do not block that access. If some content is private, [make a separate map](#create-a-map) with approved content only. Keep the original sheet, its copies, the edit URL and the edit key private.

**Check your kit.** The older [v2.2.0](RELEASE_NOTES.md#v220) has three source files. [v3.0.0](RELEASE_NOTES.md#v300) uses the following four files. Copy `Code.js`, `index.html`, `shared.html` and `style.html`. English needs just those four and the project's own manifest. Add `Ja.js` from the same kit for Japanese. Ask for a complete matching set if anything is missing.

[Member access](#member-access) · [Legacy setup](#create-a-map) · [Choose a language](#choose-a-language) · [Check sharing](#check-sharing) · [Play audio](#play-audio) · [Update or recover a map](#update-an-existing-map) · [Place a pin](#place-a-pin) · [Check an uncertain save](#check-an-uncertain-save)

<a name="学校で使うには"></a>

**Screens in v3.0.0** · [Edit a stop](screenshots/README.md#edit-a-stop) or [plan six stops in Tokyo, compare a GPS recording and play the route](#six-stops-in-tokyo). The screenshots use simulated data in a local browser. See the [test coverage and limitations](RELEASE_NOTES.md#v300).

## Member access

**Keep school rollout on hold.** Use test data for these steps. We verified initial setup and the Classroom preview in an owner-only Apps Script deployment. We have not tested registration with a real roster, identification across accounts, physical phones or school acceptance.

### Set up a new map

1. If visitor identity is unavailable, access is view-only, even within one school domain. The account running the app cannot identify a visitor. Keep the roster disabled until you can distinguish the installer, students and unregistered visitors in the target environment.
2. On a computer, create a blank private spreadsheet. Open **Extensions → Apps Script**, save the matching files from the [copy table](#copy-table) and keep the project's own manifest. The installer runs `bindContainer_()` once in that editor to link the sheet and script before deployment. If the function is missing from the list, follow the [first-time binding steps](DEVELOPMENT.md#first-binding) and remove the temporary file before deploying. Skip this step for existing maps.
3. The same installer deploys the web app to run as themselves with access set to **Only myself**. Open the regular URL ending in `/exec`. No need to paste the URL into the sheet or generate a management link. In **Start your map**, enter a map name. Create a private folder or supply an existing folder ID. Existing permissions stay in place. Inspect sharing, check **I checked the sharing settings**, select **Create map** and reload.
4. The installer is the sole owner. A first visitor, sheet owner or different deployer cannot take over automatically. If setup is missing or a save is uncertain, avoid resubmitting. Follow the [installer recovery procedure in Japanese](DEVELOPMENT.md#メンバー方式の設置と復旧).

<a id="classroom"></a>

### Import from Google Classroom (optional)

Only the original installer of a member map can import students. Check school policy and [configure Classroom](DEVELOPMENT.md#classroom) first. Without the integration, use **Add in bulk** to paste addresses.

1. Open **More → Management · Members → Import from Classroom**. Choose an active class you teach by name and section. Numbers beside identical labels distinguish them within this list.
2. Choose the role (Editor by default) and group, then choose **Review entries**. The preview shows names and hides email addresses by default. For missing or identical names, reveal an individual address privately. Deselect anyone you cannot identify. Close now to leave the roster unchanged.
3. Check your selection and the count before registering. Names are used only for this preview. The map saves registered addresses, which the installer and administrators can see in the app. Spreadsheet readers can see them too. Keep the sheet private. The app sends no invitations and makes no changes to Classroom.

Importing again preserves existing roles, groups and pauses. Pause departing students in the map separately. If the import fails, check the setup, permissions and availability of email addresses. The app discards incomplete results.

### Register a class of 35

1. On the regular map, open **More → Management · Members → Create group**. Name it “Practice group” and start with **Themselves only**. Save, reload and check the list.
2. Choose **Add in bulk**, select **Editor** and the practice group. Paste just the email column for 35 fictional students, without names or headings. Separate entries with line breaks, tabs or commas. Select **Review entries**. Check additions, existing registrations, duplicates, invalid or reserved addresses and entries requiring separate role or group changes.
3. Only new entries can be selected. If all 35 are new, choose **Register selected (35)**. No invitations are sent. To add multiple administrators, the owner runs a separate batch and confirms the privileges and count.
4. Reload and choose **Preview as viewer** on a computer. Also test permissions with separate accounts. Only after verification and approval, limit deployment access to the intended audience and give them the same regular URL. Students cannot open an owner-only deployment.

| Action | Owner | Administrator | Editor | Viewer |
|---|---|---|---|---|
| View the regular map if admitted by the deployment | Entire map | Entire map | Entire map | Entire map |
| Create, change, duplicate or delete pins and change photos or audio | All | All | Within scope, with limits | No |
| Bulk import, manage routes, tracks, journeys, presets and share links | Yes | Yes | No | No |
| Register, change or pause editors and viewers, manage groups | Yes | No scope expansion | No | No |
| Add, change or remove administrators, expand access, manage storage and settings, import Drive photos or audio or migrate | Yes | No | No | No |

- Each person can belong to one group. **Themselves only** covers their own pins. **Their group** adds pins whose group at creation matches the editor's current group. Moving a person leaves old pins in their original group. Ungrouped people do not form a group. **Everyone** covers all pins with verified authorship. Only owners and administrators can change legacy pins of unknown authorship.
- Editors cannot delete pins used in routes or journeys or pins sharing media with another pin. Shared audio also has replacement and removal restrictions. If the pin saved but the attachment failed, reload and attach it to that same pin.
- Open the group and choose **Pause** after class. Its editors become viewers. Administrators are unaffected. **Resume** preserves individual pauses. Only the owner can grant or restore access beyond personal pins. Reload after roster changes before continuing.
- **Pausing or removing a member does not block viewing.** Even with a filtered link, anyone admitted by the deployment can use the regular URL to see the entire map and hear all pin audio. Separate sensitive content into another map. Display photos may be shared individually by link. Keep the sheet, copies, script and storage folder private from students. Sheet viewers can read the roster. Never distribute the roster or screenshots of it.

### Top-right controls and migration

Use ○ to show or hide the controls. Each press of the map button switches between the standard map and shaded relief. The globe switches between English and the installed language, such as Japanese. It disappears with English alone. Theme cycles from system to light to dark and back to system. Use full screen to expand or restore the view.

The map name disappears about two seconds after the map switches. To see it again, move the pointer back over the map button or use Tab to return to it.

Preserve the existing map and follow the [installer migration procedure in Japanese](DEVELOPMENT.md#メンバー方式の設置と復旧). Before starting, check the import records to verify that each pin photo is a managed copy directly inside the storage folder’s `photos` folder. Leave originals and shared photos in place. Stop if the location or permissions are unclear. Migration does not move photos.

After migration starts, the installer chooses **Record my review** at the regular URL. Editing stays paused. Verify and record shutdown of all old deployments separately, wait at least 6 hours from that record and check actual session expiry before the installer completes migration. If interrupted, preserve the current state for the original installer to check privately. Never reissue the old edit URL.

## School setup

**The spreadsheet initialization, edit URL, update and recovery instructions below are for legacy access only.** For [member access](#member-access), use only the copy table from these instructions.

[学校で使うには（日本語）](guide.ja.md#学校で使うには)

### Create a map

Legacy setup only. For [member access](#member-access), skip spreadsheet initialization.

Use a desktop browser. No build or command line is needed. **If you have a map already, start with [the update procedure](#update-an-existing-map).**

1. With an approved school account, make a blank Google spreadsheet. Set sharing to **Restricted**, with only yourself listed. It will hold the edit key. Never use a backup as a new map. Its settings and file references can still point to the original map.
2. Choose **Extensions → Apps Script** in that spreadsheet to open its [bound project](https://developers.google.com/apps-script/guides/bound).
3. Copy the four required files below. In Project Settings show [the manifest](https://developers.google.com/apps-script/concepts/manifests) and leave the automatically created `appsscript.json` intact. **Never copy the repository manifest. It includes anonymous access settings.**

#### Copy table

Open the top-level files in a text editor, outside `src` and `vendor`. Wait for each file to load fully. Copy **all the code** with Ctrl+A then Ctrl+C, including comments and notices. Copying a rendered web page loses the code. In Apps Script replace the entire sample text, check the beginning and save each file individually. Wait for saving to finish before continuing.

| Order | File | Type and name → editor file | Find inside | Beginning | End (line breaks shown as spaces) |
| --- | --- | --- | --- | --- | --- |
| 1 | `Code.js` | Script, use existing `Code` → `Code.gs` | `function sha256Hex_` | `// ============` | `'pin audio is unavailable.', false); } }` |
| 2 | `index.html` | HTML, `index` → `index.html` | `function hasParserError` | `AUDIO_VENDOR_BUNDLE_START` | `initializeApp(); </script> </body> </html>` |
| 3 | `shared.html` | HTML, `shared` → `shared.html` | `function setSharedPhotoViewerStatus` | `<!DOCTYPE html> <html lang="en" data-theme="light">` | `initializeSharedView(); </script> </body> </html>` |
| 4 | `style.html` | HTML, `style` → `style.html` | `--chip-border: #568164` | `<style id="common-style">` | `.dtp-basemap-status{max-width:140px}} </style>` |
| Optional | `Ja.js` | Script, `Ja` → `Ja.gs` | `edit.restoredRoutes` | `function dtpLanguagePack_() {` | `] ] }; }` |

- Keep the initial script's local name. Use **+ → HTML** for each HTML file and **+ → Script** for Japanese. Type only the name without the extension. Reuse existing files when updating.
- If you see only `style.html.html`, rename it to `style`. The same applies to `index` and `shared`. If both names exist, back up both and stop for any custom changes. Put the full code in the correct file. Delete only a duplicate you know you just created.
- Reopen each file. Check its name, type, beginning and end. Use Ctrl+F to find the interior marker. If you see a sample again, paste, save and reopen. Keep all the audio code through `AUDIO_VENDOR_BUNDLE_END` before the doctype in `index.html`.
- Markers can miss gaps in long lines. Before restoring custom colors, compare each saved file with its original locally, including any pack. In VS Code, copy the saved text, open the matching original and use [Compare with Clipboard](https://code.visualstudio.com/docs/editing/codebasics) (Ctrl+K then C on Windows). Repaste if anything except line endings differs. Ask the distributor for local help if needed. Never paste files into an online comparison tool. **For updates, [return to step 3](#3-save-and-test) now.**

### Choose a language

The first visit starts in English even on Japanese devices. With a valid pack, press the top-right globe to switch between **English** and **日本語**. You can also Tab to the globe and press Enter. This works in edit, preview, regular and shared views.

While **Add pin** or **Edit pin** is open, use the language selector next to the dialog heading. Your input and any selected photo stay in place. The browser remembers your choice when local storage is available. Shared links carry no language preference. If the selector is missing, check the pack and which version you opened.

Reload the spreadsheet after saving. Choose **Settings → Language → 日本語** or **設定 → 言語 → English**. Reopen the spreadsheet to see the new menu. Each user has a separate preference.

Only the spreadsheet owner can update shared notes. After setup, pause edits, make a backup copy and choose **Settings → Update sheet notes** in the desired language. Check the locations and counts before confirming. This updates descriptions for up to five settings in column C of `config` and header notes in `map_info` A1:P1 for everyone. Only blank or standard entries qualify. Custom notes, formulas and settings stay intact.

Switching language alone leaves notes, headers, names, descriptions, tags, attachments and sharing rules unchanged. Map tile labels, external services and device controls may use other languages.

<a name="シートと保存先を準備する"></a>

### Prepare storage and test privately

[シートと保存先を準備する（日本語）](guide.ja.md#シートと保存先を準備する)

1. Reload the sheet and choose **Settings → Initial setup**. If the menu is missing, check the bound sheet and saved files. The owner should verify the account, app and permissions for Sheets and Drive. Stop for unfamiliar permissions or missing school approval.
2. Create a separate private Drive folder for photos and audio. Copy its link into column B beside `IMAGE_DRIVE_URL` in column A of `config`. Keep the folder private.
3. Before testing a new project, choose **Deploy → New deployment → Web app**. Run as yourself and set access to **Only myself**. If unavailable, stop. Deploy and keep the fixed `/exec` URL private.
4. Choose **Deploy → Test deployments → Web app** and open `/dev`. Check that the map opens without editing controls. This runs the latest saved code for script editors. Writes to Sheets and Drive are real.
5. Check that the ordinary `/exec` URL is read-only. Put it in column B beside `WEB_APP_URL` in `config`. In the spreadsheet choose **Settings → Refresh and open edit URL**. This keeps the current edit key. Open the selected `EDIT_URL` link yourself and check for **+** after loading. Keep keys and edit addresses out of teaching materials, chat and logs.

[Google's web app and test deployment guide](https://developers.google.com/apps-script/guides/web)

**Interrupted first setup.** An empty `import_receipts` tab without headers can block another attempt. Keep it. Only if this was a brand-new, unused and undistributed map may you keep the failed one private and start over in a new blank sheet. Otherwise choose **No** and [check the history](#2-check-the-save-history).

**Before adding photos**, confirm school policy allows link sharing. The app enables it for newly created display copies. Anyone with a photo link may see it even on an owner-only map and after the map link is revoked. Original Drive photos retain their permissions. Skip photos if link sharing is prohibited.

### Check sharing

Keep homes, school routes and identifying locations private. Check photos, GPS, descriptions, tags, links, audio and routes. For a separate map use a blank sheet, a new private media folder and new links.

| Purpose | What to check |
| --- | --- |
| Regular URL | Read-only access to the whole map. Pin panels can show photos. Audio plays in pin panels and details. Details omit photos. Unplaced pins have no marker on the map. |
| `EDIT_URL` | Anyone with app access and this shared key can edit. Preview stays inside the editor. Never send the address bar URL. |
| Shared view | On desktop open **Share**, filter pins by tags and colors, choose routes and select **Create**. Copy the link or show the locally generated QR code under **Existing links**. Neither grants editing. |

With no tag or color filter, **all pins including unplaced pins** qualify. Routes do not limit pins. Matching unplaced pins, including attachments, can be opened from the list.

As the owner, test the shared link in another browser. Check pins, attachments, routes and read-only access. Check what the regular URL reveals too. Students cannot open an owner-only deployment. Never widen access to fix a loading error. If distribution is separately approved, check the [audience](https://developers.google.com/apps-script/manifest/web-app-api-executable) under **Manage deployments**. Domain access can include people outside the class. Signed-in or anonymous public access is broader still. Keep access owner-only if the approved audience cannot be enforced.

- For **Connection failed**, check the connection and select **Retry**. For an invalid or missing link, contact the issuer. Clear search and filters if nothing matches.
- Check pin and route counts separately before **Create**. In **Existing links**, turn off the switch beside **QR** to pause sharing. **Disabled (sharing stopped)** retains the settings. Check **Routes shown if re-enabled** and pin filters before turning it back on. Leave uncertain links disabled. Deleting a link is permanent. If the result is unclear, reopen **Share** and check the list without repeating the action.
- If no routes appear, check the original selection. Unverifiable older selections stay hidden. Create and verify a replacement link if needed.
- Sent the wrong link? Disable it in **Share → Existing links**, notify the administrator and check app access and Drive photo permissions separately. Copies already received cannot be recalled.
- An edit URL contains `mode=edit&editKey=`. If leaked, the administrator should choose **Settings → Regenerate edit key** in the spreadsheet and inspect access and version history. This replaces `EDIT_URL` and invalidates the old address. Existing temporary edit tokens may survive. The six-hour limit applies to the token, not `EDIT_KEY`. If editing expires, record unsaved work and reopen the current edit URL.

### Play audio

In regular view, edit mode, preview or an authorized shared view, open a pin with audio and press **Play audio** once in the pin panel, below the photo if present. Select ⓘ for the description, time, tags and links, then **More actions** for details. Opening the panel alone does not fetch audio. You can trim, add, replace or remove audio in edit mode only.

- Tab to a marker and press Enter or Space. Tab to **Play audio** and activate it. Pause or resume in the player. Closing the panel, changing pins or opening details stops panel playback.
- For an unplaced pin, select its name under **Unplaced** in regular view or preview, or in the shared list. In the editor, choose **Unplaced → ︙ → View details**. Use the player in details.
- **Press the play button** means the clip is ready. Use the player's own play button. For **Could not play audio**, check your connection and select **Retry**. A reopened shared panel checks access on playback. Contact the issuer if access was revoked.

Edit mode and preview use the editor’s permission. Shared playback checks the link and the selected pin. In regular view, the temporary playback permission lasts up to 6 hours and can expire sooner. If playback access expires, copy any unsaved text and reload the map. If an old edit URL shows no play button, open the regular URL. Browser controls vary. Hiding the download command cannot prevent saving delivered audio.

### Zoom in on a photo

Open the photo in a pin panel and press **+** to [zoom in](screenshots/en-zoom.png). Drag the image or use the arrow keys to move it. Press **−** to zoom out. **View full photo** or the **0** key resets the view. **Close** or Esc returns to the pin or draft. If loading fails, choose **Reload photo** when offered. Shared links show only authorized photos.

### Attach audio to a pin

1. In the desktop editor, open **︙ → View details → Add audio** in the pin list. Choose **Replace audio** if the pin already has a clip. Check the **target pin name** and choose one M4A, MP3 or WAV file from your device or Drive.
2. **[0.5 to 120 seconds](screenshots/en-listen.png)** — Select **Play selection** to hear the whole clip. Open **Edit audio range** only if you want a shorter clip.
3. **[Over 120 seconds](screenshots/en-trim.png)** — The range editor opens automatically. Drag the middle of the selection to move it and either edge to select 0.5 to 120 seconds. Type the start and end times or use + and − for small changes. The example keeps 50 seconds from 00:15 to 01:05. Adjust the volume if needed. Use ↶ to undo a change and **Play selection** to check the clip.
4. Select **Create MP3 from selection** and play the resulting MP3. Use the sliders icon (**Adjust selection**) to go back. When ready, select **Use this audio**, check the target and press **Save**. Reopen the pin to check both photo and sound. The photo and location stay in place.

If prompted when closing before saving, choose **Back to editing** to continue. **Discard** loses the edits to this clip and keeps the original file and any saved audio.

**For a new pin**, start with **+ → Import audio from device** or **Import audio from Drive**. Audio supplies no location. After conversion, check the title and choose a location on the map or save unplaced.

**To remove just the clip**, choose **View details → Remove audio** and check the pin name. Removal is permanent. The photo and pin stay. If the result of a save or removal is unclear, record your input and reload to check the audio before taking further action. Ask the administrator to check any unfinished Drive cleanup.

### Import pins and photos

- **Attach one photo to an existing pin.** Choose **︙ → View details → Add photo** on a pin without a photo. Check the target and choose a photo from your device or Drive.
- **Create pins from photos.** Choose **+ → Import photos from device** or **Import photos from Drive** and select 1–20 photos. You can leave photos without GPS unplaced. Under **Match photo locations to route times**, check the timestamped route, time zone and camera clock offset. Press **Match**. Matching alone leaves positions unchanged. Select only the photos whose matches you verified and press **Apply locations to selected photos**.
- **[Review six CSV rows](screenshots/en-import.png).** Open **Data → Pin data** and select **Import** for CSV or GeoJSON Point. Choose the file. Each row creates a new pin, so skip registration if you already entered these stops. Use [Routes for lines](#import-and-match-a-recording).

**Before importing new pins**, scroll through the list. Select each item to check or correct its title and location. Use **Remove this item** to exclude an unwanted entry. Check the count and select **Start import**. If processing stops, check the registered and failed counts. Saved items stay. Retry only confirmed failures marked for retry. Do not resubmit the whole file. [Check uncertain results](#check-an-uncertain-save) first.

<a name="既存の地図を更新する"></a>

### Update an existing map

Use these steps only to retain legacy access. Stop using them once [member migration](#member-access) starts.

[既存の地図を更新する（日本語）](guide.ja.md#既存の地図を更新する)

**Record unsaved work and stop editing, importing, deleting, retrying and cleanup for everyone.** Check the current project. If any of the four sources including `style.html` or the project manifest is missing, stop. This procedure does not upgrade the three-file release. Record whether a pack exists. Resolve unfamiliar files or custom changes with their author first.

#### 1. Make private backups

If you have saved journeys, review [journey recovery](#recover-a-journey) first. Record the saved versions, plans, recordings, stop matches and disabled links so you can check them in step 3.

1. Create a dated copy of the spreadsheet in a restricted folder only you can open. Do not retain collaborators. Never run the app from the backup. It can still reference live storage.
2. Open the copy's bound project and verify all scripts, HTML, optional pack and manifest against the original. Record custom colors, deployment version number, execution identity, audience, pins, routes and sharing settings privately.
3. Recreate the media folder structure privately. For owner-private folders copy photos, audio and originals and move only those copies into the backup. Never create copies in a shared folder. Ask your administrator for a private backup method instead. Leave originals in place. Copies have new IDs. Record original IDs, permissions and counts. Stop if the backup is incomplete.

#### 2. Check the save history

Check all tabs including hidden ones for `import_receipts`. Compare backups and version history. A header alone can pass a format check. Compare row counts, oldest `createdAt` and prior receipt keys. Recent entries cannot rule out deletion and recreation.

- For a legacy 16- or 17-column history, **stop** updates and setup. Preserve it and consult the administrator. Never construct missing columns. Extra columns after the current 21 can block media import, deletion or cleanup even if setup succeeds. Preserve custom columns and formulas and examine a private copy.
- If complete, leave history intact. Only if backups and version history prove it was **never installed** may the owner run **Initial setup** after saving in step 3 and answer **Yes** to create it.
- If missing after use, empty, damaged or uncertain, answer **No**. Stop setup and all writes. Recreating headers cannot prevent duplicate saves or lost cleanup.

**Recover lost history before continuing.**

1. In **File → Version history**, make a private copy of the version just before loss. Do not restore the whole version. That can undo others' work.
2. Duplicate the current backup as a private working copy. Copy only the earlier receipt tab into it. Preserve any surviving history under a separate name.
3. Trace later additions, changes and deletions. Compare `import_receipts` field `pinId` with `map_info` IDs and Drive original and attachment IDs. Keep deleted-pin records. Check duplicate `idempotencyKey` values, all 21 headers in order, extensions, formulas and pending states such as `reserved` or `cleanup_pending`.
4. If anything is unexplained, stop recovery and retries. If keys or processing states changed after the loss, never replace newer records with an old tab. Preserve both and reconcile every key, file, pin and pending operation with the administrator on the working copy before any write.
5. Only with no newer records and a full match, rename the recovered tab to `import_receipts` on the working copy and verify again. Stop if formula references or version differences are uncertain. If the original is unchanged, copy back the verified tab, preserve the damaged one under a separate name, name the recovered one `import_receipts` and repeat all checks, including other tabs.

[Copy an earlier version](https://support.google.com/docs/answer/190843?hl=en) · [Copy a sheet to another spreadsheet](https://support.google.com/docs/answer/1218656?hl=en)

**Check the pin columns separately.** New `map_info` headers are fixed in English, in this order in A1:P1.

```text
timestamp, title, description, latitude, longitude, pinColor, fileId, imageUrl, id, referenceUrls, status, tags, eventAt, updatedAt, icon, audioId
```

Known Japanese headers remain readable. Stop for shifted or unfamiliar headers, formulas in target cells or duplicate IDs. Never insert a new first row or erase extensions. For the recognized 15-column Japanese layout ending in アイコン at O, after verifying history and saving the new code, use **Settings → Initial setup** to add 音声ID in P before optional migration.

**If P1 is blank but P or later columns contain data**, setup stops to protect custom columns. Pause editing and back up the sheet. On a private working copy, verify that A–O match the legacy headers exactly, the headers contain no formulas, P1 is truly empty and records confirm that P contains only audio IDs or blanks. Only then may the owner enter `音声ID` in P1 alone. Leave Q onward untouched. Check that pins load and audio links are correct without changing files. Recheck the original for later edits before repeating. If uncertain, stop and ask the administrator.

#### 3. Save and test

1. Replace all four sources together using the [copy table](#copy-table). Include the same version of the pack if using Japanese. If switching to English only, follow the removal instructions below before testing. Compare all files before restoring custom colors. Preserve the current manifest, settings and URLs. Reload the sheet. Use setup only for the verified exceptions above.
2. In **Deploy → Test deployments**, check `/dev` without changing fixed `/exec`. For edit and shared tests, privately replace just the part before `?` with the same project's test URL. Use a separate test environment for writes.
3. Compare pin counts and locations, media associations, route counts and order, journey versions, plans, recordings, stop matches, shared selections and revocations, settings and colors against the backup. Check the existing regular, edit and shared URLs, version, execution identity and audience. Stop for discrepancies. Keep editing paused.

**Removing a manually installed pack.** After backup, remove only `Ja.gs` from the bound project, save, reopen the sheet and check English and unchanged data on `/dev`. Leave data and settings alone. Step 4 is separate. The development sync rejects ordinary pack removal. See [sync restrictions](localization/README.md#remove-or-recover-a-pack).

**If testing fails**, preserve the current state privately. Once you have ruled out intervening edits, restore all four sources together, restore the previous pack or its absence, retain the current manifest and repeat the `/dev` checks. Check data compatibility before returning to older code.

#### 4. Switch the fixed version only with approval

Under **Deploy → Manage deployments**, edit the **same deployment** and select **New version**. Verify identity and access before deploying. To reverse the switch, select the previous version number on that same deployment and check `/exec`. [Deployment management](https://developers.google.com/apps-script/concepts/deployments) is separate from restoring saved sources in step 3.

#### Optional data migration

Language switching requires no conversion. Retire incompatible clients first. Older code may not understand English headers or status IDs.

1. With edits still paused, the spreadsheet owner must make a fresh private copy and choose **Settings → Review pin migration** in the spreadsheet. Reopen the sheet if the menu is missing. This opens a preview through the private function `migratePinSchema_`. Viewing and setup never run it.
2. Review proposed counts and excluded cells in the sheet before answering **Yes**. Choose **No** for surprises. Google localizes these buttons separately from the app. For example, **OK** applies the migration and **いいえ** cancels it. Only `map_info` A1:P1, pin status K and `input_presets` status L (mode `set`) qualify. For rows with IDs, 未対応, 対応中, 完了 and 保留 map respectively to `pending`, `in_progress`, `done` and `on_hold`. Blank, unknown and free-text values stay intact.
3. The app rechecks under a lock. After interruption or conflict, preserve the current state and compare it with the copy for partial writes. Only after accounting for all differences, run the review again for remaining changes. Recheck for zero changes and verify the data.
4. To undo, keep a second backup and rehearse on a private working copy. Match row IDs and columns, rule out later edits and restore only converted headers and status cells from the pre-migration copy. Verify before repeating on the original. For later edits or reversal of the added audio column, stop and consult the administrator. Never delete columns to force a rollback.

**Before restarting**, repeat the URL and data checks whether or not the fixed version changed. Restoring code cannot restore data. Reconcile sheet history, Drive and pending operations. Everyone must reopen all tabs and wait for administrator clearance to resume. Never retry, delete again or run cleanup from an older version.

Check the import folder for `Place files directly here.txt` before opening an older version. It only recognizes `ここに直接ファイルを入れてください.txt`. Back up the folder first. If the only guide is the empty English file created by this app, the owner can rename it to the Japanese name, which both versions accept. Two guides block imports. If both exist, keep the original Japanese guide in place and move only the verified empty English guide to a private backup outside the import folder. Never delete or overwrite files. Stop if a guide has contents or its origin is unclear.

### Change a color and undo it

For a manual installation, back up first. In the bound project's `style.html` find `--color-text: #172019;` under `:root, [data-theme="light"]`. Record the original and try `--color-text: #17365D;`. Save and reopen both regular and shared test views on `/dev` as in step 3. Choose light mode under **More → Theme** or the shared theme button. Body text and the map button text should both turn navy. Restore the saved value and reload both views. Changing `/exec` requires the separate approved switch.

### Place a pin

1. In the desktop editor, choose **+ → Add pin**, enter a title, choose **Choose on map → Save**. Drag the provisional pin and press **Place**. Clicking the map does not move it. Once placed, dragging and releasing saves the new location immediately.
2. For keyboard placement, Tab to **Place**, use arrows to move, Shift+arrows for fine adjustments and Enter to confirm. Use **Back** or Esc before confirming. For unsaved form edits, choose **Back to editing** to keep working or **Discard** to close without saving.
3. Enter on a list name selects it for bulk actions. Tab to **︙**, press Enter and choose **View details**, **Change location** or **Start placement**. Switching between Placed and Unplaced clears the selection.
4. **Unplace** clears latitude and longitude without a bulk undo. First record pin IDs (`map_info` I) and coordinates (D and E) privately. Use **︙ → Unplace** or select two or more pins and use **Bulk edit → Unplace**. Verify the count. Only placed pins lose coordinates. After partial failure, reload, compare each pin and restore positions individually.

Check names and counts in duplicate, deletion and discard prompts. Press Esc before confirming to return to the previous control. If pins fail to load at startup, **Retry** reloads pins and any missing settings. If settings alone fail, use **More → Settings → Retry**. Wait for the saved values before editing. If a settings save is uncertain, record your changes and reload the page to check the values.

### Check an uncertain save

For a new pin, avoid repeated clicks, Cancel, Esc or reloading the draft. Record the input, position and time privately. Check the list in another window. Ask the administrator to reconcile uncertain results.

- For a new pin without a photo, find the title and position in `map_info`. Match column I against `pinId` for `save-map-pin` in `import_receipts`. A trailing Z in `createdAt` indicates UTC. Check the script time zone for pin timestamps.
- Check `state`. For `completed`, verify the single saved pin and edit it directly. Changes made during a retry do not replace it. For `failed`, retry the same draft only after confirming the insert failed and the pin is absent. Stop for `reserved`, duplicates or mismatches.
- If neither pin nor receipt appears, older screens and some browsers can leave no receipt. Only retry once in the still-open draft if the administrator verified current client and server, restored connectivity, finished processing, intact history and no insertion or deletion in the sheet or its history. Verify exactly one save. Otherwise stop and request review.
- For a photo placement error, also check that the file opens locally. Return to the form and replace an unreadable photo only after confirming no save.
- If a pin edit conflicts or the save response is missing, do not resubmit. Choose **Check latest pin** when offered to compare the saved version with your draft. Closing the comparison keeps the draft. Record your input and reload before applying only the changes still needed.
- If editing access expires, dismiss the notice and copy your title and description. Widen the window if the fields are hidden. Saving stays disabled. Reopen the regular URL for member access or the same edit URL for legacy access.
- If you cannot tell whether a deletion succeeded, record the targets, reload the list and ask the administrator to check the history. Do not repeat the deletion.
- Deletion cannot be undone. Never delete again to fix pending media cleanup. Check storage and receipts first. For partial deletion, note the failed items and compare with the current list. Use the immediate cleanup **Retry** only for confirmed deletions or **More → Settings → Resume cleanup** after reload. The latter covers **all pending deletions on this sheet**. Confirm with **Resume**. Review completed, pending and skipped counts. Check existing references and Drive sharing for retained files. Leave originals, other pins' files and photos of uncertain ownership in place.

## Six stops in Tokyo

A route is one line. A journey keeps a plan, a recording or both together with the stops you choose. For practice, use an empty private map and public landmarks. You can try the plan and playback without a GPS file. For comparison, prepare a separate GPX or GeoJSON recording you have permission to use. The app does not record your movements.

The [v3.0.0 screenshots](screenshots/README.md#viewing-and-playback) show a straight-line walking plan and a separate simulated GPS track. We used a local browser at desktop (1280 × 800) and mobile (390 × 844) sizes. A new map starts empty.

![A mobile pin panel with a photo of Tokyo Tower lit up in several colors at night](screenshots/en-mobile-photo.png)

**Viewing a map?** Open Tokyo Tower on the map. The pin panel appears on the left on a computer or below the map on a phone. Select the photo to enlarge it or [play the audio](#play-audio). For a saved trip, open **Journeys** under **Routes**, select the name and version under **Saved journeys** and continue to [Compare and play](#compare-and-play). **Standalone routes** play without arrivals. If a name is unreadable, ask the owner to check the backup. If access expires, reopen the map. On a shared link, open **Routes** and play an allowed line.

### Build the plan

1. After [private setup](#prepare-storage-and-test-privately), open the edit URL on a computer. [Place a pin](#place-a-pin) at each stop in this order. **Tokyo Tower → Minato City Hall → Tsukiji Hongwanji → Kabukiza Theatre → Hibiya Public Hall → National Diet Building**. Open Tokyo Tower and select the pencil to edit its title, photo or audio. Save and reopen the pin to check it.
2. Under **Routes**, select **+ (Add route) → Create a route from pins**. Name it “Tokyo plan” and press **Add**. For each pin in order, open **︙ → View details** in the pin list, choose “Tokyo plan” under **Add to route** and press **Add**. Expand the route and drag the stop rows into order if needed. Turn on **Loop route** under **Route settings** only for a return to the first stop.
3. Open **Route settings → Travel mode**. For this exercise choose **Walking** and leave **Follow roads** off. Road routing is available only for **Driving**. For **Walking** or **Cycling**, use straight lines or import a planned GPX route. Straight lines show visit order and may cross buildings.
4. Wait for the route to finish saving. Open **Journeys**, select the individual “Tokyo plan” route, enter “Tokyo visit” as **Journey name** and choose **Confirm and save**. Check that the saved version appears. To use an imported line as a plan, choose it under **Plan** in **New journey**.

**To plan without sending coordinates to an external routing service**, leave **Follow roads** off and connect the stops with straight lines. To follow a more detailed path, prepare a GPX file locally on your computer, then import and save it using [the first import step](#import-and-match-a-recording). Keep the original GPX file separately. Open **Journeys**, select the track under **Standalone routes** and choose **Play route**. It can stay **Unclassified**. Leave **I confirm this is a GPS recording** unchecked for a planned route. [Check what map display, search and saving send to other services](#data-and-limits).

**Optional driving directions.** Check with the owner before using **Follow roads**. Selecting **Driving** alone does not start a search. The app can reuse a matching road route saved in the spreadsheet. Each time it needs to send the ordered stop coordinates to the external OSRM public demo server, it asks you first. Cancel to skip that request and see straight lines. Straight lines shown after a failed search cannot guide you along roads. If you cancel a recalculation, reload the map to restore a matching saved line, even if the message says no saved route is available. If several routes need confirmation at once, use **Retry** for each remaining route. Viewers rely on saved results. If no usable road line appears, the editor can choose **Retry** or **Recalculate route** when offered. Check the line before saving.

Moving or reordering pins can leave an earlier confirmed plan on screen. Older cached lines are for display only. To replace the plan, recalculate the road route if needed, open the saved journey, choose **Use latest plan**, check the shape and **Confirm and save**. Stop if a missing source warning would remove routes or stops you still need.

### Import and match a recording

1. Close the journey. Under **Add route → Create a route from GPX / GeoJSON**, select the format and file. Check segments, distance, times and warnings in the preview. Name the track “Tokyo GPS” and select **Import**. If processing stops, compare the saved count with the list. Avoid importing saved lines again. A timestamp or a reimported plan GPX cannot establish that someone travelled the route.
2. Reopen “Tokyo visit” in **Journeys**. Choose “Tokyo GPS” under **Recording**. Check **I confirm this is a GPS recording** only for an actual recording. Otherwise leave it **Unclassified**. After adding or replacing a line, **Confirm and save** and wait for the saved version to reload before matching stops.
3. In **Stops**, select Tokyo Tower. If absent, select its pin and choose **Add a stop**. Repeat for the other five. Repeated visits count separately. Placed pins have location suggestions within 50 m. Unplaced pins have no location suggestions. For either kind, if the pin has a local event time and you know its original UTC offset, enter it under **Original UTC offset for this stop (optional)**. Use ±HH:MM, for example +00:00 for UTC. Leave it blank if unknown. This only adds **By time** suggestions for the selected visit. It does not change the pin or save the offset. Missing times or gaps can leave you without a time suggestion.
4. Verify the suggested passage and press **Use suggestion**. For a correction, enter **Segment** and **Point** on the saved line, counting each from 1, then **Set manually**. Use the recording when present. A point number on the plan may refer to a different place. If unsure, **Clear match**. Save again and check the matched count.

### Compare and play

![The dashed walking plan and solid simulated recording for six stops in Tokyo](screenshots/en-desktop-compare.png)

[Watch the silent playback example](screenshots/en-playback.gif) · [View a still of mobile playback](screenshots/en-mobile-playback.png)

Select **Compare** when both a plan and a confirmed GPS recording are present. The dashed line is the plan and the solid line is the recording. Dots mark an unclassified import in its own view. Distance and time differences are recording minus plan. Compare estimated and recorded times only when available. Gaps between segments add no connecting distance or travel time. Unknown time does not mean zero.

In **Compare**, choose one line beside **Play route**. Press **Play route**. Pause, drag the playback position or change speed (1×, 1.5×, 2×). The clock shows playback time, which can differ from the time spent travelling. Breaks may be shortened and playback can use distance when times are missing. Previous and next stops require confirmed matches. Enlarging a photo or selecting **Play audio** pauses playback. Audio never starts automatically. **Back to map**, Esc or the end of playback restores the map view.

### Export one route

In the desktop editor, finish saving and wait for the confirmed version. In **Compare**, select **Plan** or **Recording** beside the play button. Under **Export the confirmed route**, choose **GPX** or **GeoJSON**. Rename `route.gpx` or `route.geojson` before repeating for the other line. Both preserve segments and available timestamps and elevations. Use GPX if a segment has only one point. GeoJSON needs at least two per line. Files can reveal precise locations and times.

Unsaved edits and pending retries block export. Regular view, preview and shared links do not offer journey export. At widths of 640 CSS pixels or less, pin editing, journey saving and export, and sharing management are unavailable. Route controls have separate restrictions. Use a wider window on a computer for editing.

### Share the Tokyo journey

Select **Share**. In **Manage sharing**, press **Include one saved journey** and select the saved version. Include both routes and make sure every member pin and stop passes the tag and color filters. Select **Create** and [check sharing](#check-sharing) before sending the link or QR code. With no filters all pins qualify.

Existing links do not gain a journey automatically. A changed version or incomplete scope can hide the journey while separately allowed routes remain visible. To share a revised journey, select the latest version, check all routes and pins and create a new link. Shared playback omits stop matches and time estimates. Open allowed photos and audio from the pins. Disable obsolete links under **Existing links**. This cannot recall loaded content or block regular access.

If **Existing links** warns that a link’s sharing settings could not be verified, the link cannot be opened, copied or shown as a QR code. For example, the spreadsheet may have converted a tag such as `02026` to a number or `FALSE` to a Boolean. Select **Disable** if available. Confirm the original filters and routes with the owner, create a new link and check its pins, attachments and routes before sharing it. Leave the spreadsheet cells unchanged.

### Recover a journey

For a lost save response or a conflict, do not resend. Record the draft and select **Reload** to compare the saved version and contents. If a change to route display settings or a deletion is uncertain, reload and check the route list too. Stop and ask the administrator if you cannot establish the result.

Before an update, follow the [backup steps](#update-an-existing-map). Keep the whole private spreadsheet including routes, imported tracks, sharing rules and any `journeys`, `journey_stops` and `journey_plans` sheets together. No advance conversion is needed. If errors persist, stop editing and preserve a separate copy. Restore related sheets and sources from the same known good backup in a private copy. Verify the six pins, lines, matches, media and disabled links before resuming. Restoring code alone cannot restore a journey.

## Data and limits

- Photos support JPEG, PNG, WebP and HEIC/HEIF, plus GIF for a single photo. Import 1–20 photos per batch up to 100 MB total. HEIC/HEIF is converted to JPEG after reading EXIF GPS and time. Without GPS, place manually, leave unplaced or match a track by time. Check the browser time zone and camera offset.
- Trim M4A, MP3 or WAV to 0.5–120 seconds. Device input is limited to 200 MB and 10 minutes. Output is MP3 at 48 kHz and 192 kbps, up to 4 MB. Each pin can keep one clip alongside its photo. Replacing audio does not move a pin.
- Put Drive imports directly inside the `IMAGE_DRIVE_URL` folder (15 MB per file). The editor creates `photos`, `audio`, `original/photos` and `original/audio` as needed. Successful imports move Drive originals into the corresponding original folder. Device originals stay on the device. The empty file `Place files directly here.txt` marks the import inbox. Older folders may still use `ここに直接ファイルを入れてください.txt`.
- CSV (UTF-8) and GeoJSON Point (FeatureCollection, including null geometry) imports accept up to 2 MB and 20 rows or features. Imports create new pins even if `sourceId` matches. Exports exclude photos, Drive IDs, tokens, routes and receipt data. Keep headers and status IDs unchanged across languages.
- Import GPX 1.0/1.1 tracks or routes and GeoJSON LineString/MultiLineString tracks up to 5 MB and 100,000 source points. GeoJSON allows 20 features and 200 source segments. The app preserves segment breaks, removes exact duplicates, simplifies where needed and splits gaps of four hours or more. Save up to 20 routes per import, 200 segments and 20,000 points per route, 100 stored tracks.
- You can switch between OpenStreetMap and shaded relief from Japan’s GSI. Even with road routing off, map tile requests tell the selected provider which area and zoom level you are viewing. Address and place searches send your query to Nominatim. Keep sensitive information out of searches. Avoid frequent queries and check provider terms. The OSRM demo server is unsuitable for production or large-scale use.
- When you save pins or imported tracks through Apps Script, their coordinates remain in the Google Sheet. Photos and audio are stored in Drive. The app enables link sharing for display copies of photos. It checks access for the current view before fetching audio.

## Development and licenses

Edit sources under `src/`, including `src/pages/style.html` for colors and `src/i18n/` for messages. Run `npm run build:app` and `npm run validate`. Never hand-edit generated distribution files in a checkout. See [development and recovery](DEVELOPMENT.md) and the [language pack guide](localization/README.md). In a private test editor, `&debugStartup=1` shows startup timings through `pin-add-ready`. Keep the full address private. Local tests use simulated Google services. Verify saved code, access, media and target devices separately with approved test data.

The app uses [MIT](../LICENSE). Keep [third-party notices and source information](THIRD_PARTY_NOTICES.md) with the distribution. These documents stay outside Apps Script.

- Both pages use `leaflet@1.9.4` and include the leaflet.markercluster license after `MAP_EXPERIENCE_START`.
- In `index.html`, `AUDIO_VENDOR_BUNDLE_START` includes Mediabunny and MP3 encoder notices (MPL-2.0) and LAME 3.100 information (LGPL).
