const { test, expect } = require('@playwright/test');

const pin = { id: 'sample', title: 'Original', tags: [], links: [], fileId: '', icon: 'default', color: '#e53935' };
const failure = errorCode => ({ response: { ok: false, errorCode, error: 'private diagnostic' } });

for (const language of ['en', 'ja']) {
  const messages = Object.fromEntries([
    ...require('../../src/i18n/edit.' + language + '.json'),
    ...require('../../src/i18n/import.' + language + '.json')
  ]);

  test.describe('Edit failures in ' + language, () => {
    test.beforeEach(async ({ page }) => {
      await page.goto('/production-edit');
      await page.evaluate(language => DtpI18n.setLanguage(language), language);
    });

    for (const method of ['saveMapData', 'updatePinDetails']) {
      test(method + ' keeps the draft after a denial or a busy response', async ({ page }) => {
        const creating = method === 'saveMapData';
        await page.evaluate(({ pin, creating }) => {
          __productionEdit.state.pins = [pin];
          if (creating) openUploadModal();
          else openPinEditor(pin);
        }, { pin, creating });
        const title = page.locator(creating ? '#upload-title' : '#edit-title');
        await title.fill('Draft');
        if (creating) await page.locator('#upload-save-unplaced').click();
        for (const [outcome, id] of [
          [failure('SPREADSHEET_MUTATION_BUSY'), 'edit.updateBusy'],
          [{ failure: 'private EDIT_ACCESS_DENIED' }, 'edit.draftSaveRetry'],
          [{ failure: 'Error: EDIT_ACCESS_DENIED' }, 'edit.reopenEditor']
        ]) {
          await page.evaluate(({ method, outcome }) => __gasMock.enqueue(method, outcome), { method, outcome });
          await page.locator(creating ? '#upload-submit' : '#edit-save').click();
          await expect(page.locator('#app-notification-message')).toHaveText(messages[id]);
          await page.keyboard.press('Escape');
          await expect(title).toHaveValue('Draft');
        }
        await page.locator(creating ? '#upload-submit' : '#edit-save').dispatchEvent('click');
        await expect(title).toHaveValue('Draft');
        expect(await page.evaluate(method => [__productionEdit.state.accessExpired,
          __gasMock.calls.filter(c => c.method === method).length], method)).toEqual([true, 3]);
      });
    }

    test('delete conflicts and busy responses leave the pin intact', async ({ page }) => {
      await page.evaluate(pin => {
        __productionEdit.state.pins = [pin];
        __productionEdit.state.contextPinId = pin.id;
        openOverlay('delete-overlay');
      }, pin);
      for (const [code, id] of [
        ['PIN_DELETE_CONFLICT', 'edit.concurrentUpdate'],
        ['PIN_DELETE_PHOTO_CONFLICT', 'edit.concurrentUpdate'],
        ['SPREADSHEET_MUTATION_BUSY', 'edit.updateBusy'],
        ['IMPORT_RECEIPT_CORRUPTED', 'import.history.help'],
        ['UNKNOWN', 'edit.cleanupRecovery']
      ]) {
        await page.evaluate(outcome => __gasMock.enqueue('deletePin', outcome), failure(code));
        await page.locator('#delete-confirm').click();
        await expect(page.locator('#app-notification-message')).toHaveText(messages[id]);
        await page.keyboard.press('Escape');
        await expect(page.locator('#delete-confirm')).toBeEnabled();
        expect(await page.evaluate(() => __productionEdit.state.pins.map(p => p.id))).toEqual([pin.id]);
      }
    });

    test('cleanup explains lock contention without attempting another deletion', async ({ page }) => {
      await page.evaluate(async outcome => {
        __gasMock.enqueue('resumePinCleanup', outcome);
        await resumeDeletedPinCleanup({ ids: ['sample'] });
      }, failure('SPREADSHEET_MUTATION_BUSY'));
      await expect(page.locator('#app-notification-message')).toHaveText(messages['edit.updateBusy']);
      expect(await page.evaluate(() => __gasMock.calls.map(c => c.method))).toEqual(['resumePinCleanup']);
    });

    for (const [action, method, fallback, code, guidance] of [
      ['save', 'saveInputPreset', 'edit.couldNotSaveThePreset', 'PRESET_NAME_TOO_LONG', 'edit.presetNameLimit'],
      ['delete', 'deleteInputPreset', 'edit.couldNotDeleteThePreset', 'PRESET_NOT_FOUND', 'edit.presetListRetry'],
      ['toggle', 'saveInputPreset', 'edit.couldNotSaveTheEnabledState', 'SPREADSHEET_MUTATION_BUSY', 'edit.updateBusy'],
      ['order', 'updateInputPresetOrder', 'edit.couldNotSaveTheOrder', 'PRESET_ORDER_MISMATCH', 'edit.presetListRetry']
    ]) {
      test(action + ' localizes preset failures and restores the list and draft', async ({ page }) => {
        const cases = [
          [failure(code), guidance],
          [failure('UNKNOWN'), fallback],
          [{ failure: 'private stack' }, fallback],
          [{ response: { ok: true } }, fallback]
        ];
        if (action === 'save') cases.push(
          [failure('PRESET_LIMIT'), 'edit.youCanHaveUpTo100'],
          [failure('PRESET_ICON_INVALID'), 'import.field.chooseIcon'],
          [{ failure: 'Error: PRESET_STATUS_REQUIRED' }, 'import.field.chooseStatus'],
          [{ response: { ok: true, preset: { presetId: 'wrong' } } }, fallback]
        );
        if (action === 'order') cases.push([{ response: { ok: true, presets: [{ presetId: 'b' }] } }, fallback]);
        cases.push([{ failure: 'EDIT_ACCESS_DENIED' }, 'edit.reopenEditor']);
        const results = await page.evaluate(async ({ action, method, cases }) => {
          const catalog = __productionEdit.state.inputPresets;
          catalog.items = ['a', 'b'].map((presetId, orderIndex) =>
            cloneInputPreset({ presetId, name: presetId, orderIndex, tagsMode: 'clear' }));
          catalog.loaded = true;
          editInputPreset('a');
          document.getElementById('input-preset-name').value = 'Draft';
          const results = [];
          async function submit() {
            if (action === 'save') await saveInputPresetEditor();
            if (action === 'toggle') await toggleInputPresetEnabled('a');
            if (action === 'order') await persistInputPresetOrder(['b', 'a']);
            if (action === 'delete') {
              const pending = deleteInputPresetFromUi('a');
              document.getElementById('app-confirmation-confirm').click();
              await pending;
            }
          }
          for (const [outcome] of cases) {
            __gasMock.enqueue(method, outcome);
            await submit();
            results.push({
              message: document.getElementById('input-presets-error').textContent,
              draft: document.getElementById('input-preset-name').value,
              items: catalog.items.map(item => [item.presetId, item.enabled, item.orderIndex]),
              saving: catalog.saving
            });
          }
          await submit();
          return results;
        }, { action, method, cases });
        expect(results).toEqual(cases.map(([, id]) => ({
          message: messages[id], draft: 'Draft', items: [['a', true, 0], ['b', true, 1]], saving: false
        })));
        expect(await page.evaluate(method => [__productionEdit.state.accessExpired,
          __gasMock.calls.filter(c => c.method === method).length], method)).toEqual([true, cases.length]);
      });
    }
  });
}
