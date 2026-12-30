# Translate Drop the Pin!

[English setup](../guide.md) · [日本語の設置手順](../guide.ja.md) · [Development](../DEVELOPMENT.md)

The four core files include English. The bound project keeps its own manifest. Install at most **one** extra script. For Japanese, copy the complete top-level `Ja.js` into a script named `Ja` (shown as `Ja.gs`). Use the same build as the core. Leave the script out for English only.

## Replace Japanese with another language

In a private manual installation, [back up the project and data](../guide.md#update-an-existing-map) first. Use a separate test project with fictional data. Replace the optional script's contents with the entire example below, or create one script if none is installed. Keep just one definition of `dtpLanguagePack_`. Keep your custom source separately from generated files. A language script runs with app privileges. Review it as code and use only a trusted function returning plain data.

```js
function dtpLanguagePack_() {
  return {
    language: "es",
    label: "Español",
    messages: [
      ["audio.play", "Reproducir audio"],
      ["pins.count", { "one": "{count} marcador", "other": "{count} marcadores" }]
    ]
  };
}
```

This intentionally partial example translates the audio button and a count. Select **Español** beside the globe. Missing entries such as `common.retry` still read **Retry**. A complete pack also translates the spreadsheet menu and server messages. The browser and spreadsheet save preferences independently.

- `language` is a code other than `en`. Start with two or three lowercase ASCII letters. Optional hyphen-separated subtags have 2–8 alphanumeric characters each. Use a nonblank native name for `label`.
- `messages` is a nonempty **array of pairs**. Each pair has exactly two elements, an existing English ID and its translation. Use each ID once. For a partial translation omit the pair entirely. Never use an empty value.
- Translate only message **values**. Use plain text. Preserve every placeholder exactly, including case and repetition. Reordering is fine. For example, `{count}` must still occur once in each form of `pins.count`. Names start with an ASCII letter or underscore and continue with letters, digits or underscores. Stray braces are invalid. Substitution happens once.
- Use a single nonblank string for invariant wording or exactly two nonblank forms, `one` and `other`. Both require `{count}` and the same variables with the same multiplicities as the English message. The app uses `one` for numeric 1 and `other` for 0, 2 and all other counts. It has no additional plural categories. Japanese can use one string such as `ピン{count}件`.
- A malformed return value, exception, unknown or duplicate ID, blank message or variable mismatch disables the **whole pack**. A syntax error can prevent the project from loading at all. Check syntax before installation.

## Work from the dictionaries

Compare matching IDs in [src/i18n](../../src/i18n) directly. The source files use JSON arrays of pairs without the function wrapper. Each of `common`, `edit`, `shared`, `import` and `server` has an `.en.json` and `.ja.json` file. For example, compare [common.en.json](../../src/i18n/common.en.json) with [common.ja.json](../../src/i18n/common.ja.json). Keep each ID in its original group. The builder determines which messages each page receives. No separate translation table is required.

Official Japanese must cover every English ID. Change the JSON sources, then run `npm run build:app`. The builder embeds English in `Code.js` and writes `Ja.js` separately. Do not edit generated files or replace the official Japanese sources with a partial custom pack. The standard build produces only English and Japanese.

**Keep data intact.** Never translate sheet names, physical headers, configuration keys, status IDs (`pending`, `in_progress`, `done`, `on_hold`), CSV fields, GeoJSON properties, identifiers, file references, tokens or protocol values. Preserve names, tags, descriptions, presets, routes, coordinates, dates and attachments. Leave external attribution, license text, tile labels and browser controls alone. Changing language does not require schema migration.

**Using a translation assistant.** If permitted, provide only reviewed, public dictionary pairs with fictional examples. Ask for translated values with unchanged IDs, placeholders and JSON structure. Review every change locally. Never submit a live spreadsheet, rows, photos, recordings, student details, coordinates, links, keys, credentials, logs, snapshots, generated scripts or project configuration. Never install executable code supplied as a translation.

## Verify before distribution

1. For official builds run `node --check Ja.js`, `node --test tests/i18n.test.js tests/school-setup-guide.test.js` and `npm run validate` after rebuilding. For a custom script check its separate local JavaScript copy with `node --check` and review every pair against this build's English IDs. The official test suite does not validate your custom deployment.
2. With test data, check English alone, then the extra pack. Start in a clean browser. Check the first screen in English, switch in edit, preview, regular and shared views, reload and try another browser. Verify 0, 1 and 2, fallback text, labels, keyboard focus, unsaved input and ongoing audio.
3. Check **Settings → Language** separately. Changing a personal preference must leave shared notes and data untouched. On a test copy only, review targets and counts under **Settings → Update sheet notes** before applying. Verify custom notes, formulas and settings remain unchanged.
4. Open the saved test version at `/dev` and verify access, data and sharing. Check that fixed `/exec` and deployment permissions have not changed. Switching the fixed version requires a separate approved action.

## Remove or recover a pack

**Manual installation.** Pause edits and keep a private backup first. Remove only the optional script (usually `Ja.gs`), or restore its last known good version. Save, reopen the sheet and reload `/dev` in a browser that previously selected the removed language. Expect English with no selector when the pack is absent. Verify pins, media and access. Existing notes remain until explicitly updated. Never delete sheets, preferences or history to uninstall a pack. For a core rollback, restore all four matching sources and the previous pack state together, keeping the current manifest. [Check data separately before resuming](../guide.md#update-an-existing-map).

**Development sync.** The repository's reviewed `gas:push` workflow allows only `Ja.js` as the extra file. A normal build includes it. A normal update cannot remove a remote pack. An independently named script is outside the allowed set, and a custom script named `Ja` could be overwritten by the official build. Keep custom projects separate. Returning from six files to five requires a [reviewed rollback](../DEVELOPMENT.md#前回の更新直前に戻す) to the matching five-file backup. This restores the earlier core too. Never delete a local generated file or bypass review to force a removal.
