const { vm, DtpI18n } = require('./index-language').indexLanguage('ja');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');

const source = fs.readFileSync(path.join(__dirname, '..', 'src/client/pin-delete.js'), 'utf8');
for (const errorCode of ['IMPORT_RECEIPT_SHEET_MISSING', 'IMPORT_RECEIPT_CORRUPTED']) {
  test('cleanup stops and uses recovery guidance for ' + errorCode, async () => {
    const notices = [];
    const noop = () => {};
    const context = {
      hasEditToken: false, document: { getElementById: () => ({ addEventListener: noop }) },
      setActionButtonLabel: noop, showHint: noop,
      withEditToken: scope => scope, withGAS: async () => ({ok:false, errorCode, error:'private'}),
      showAppNotification: notice => notices.push(notice)
    };
    vm.runInNewContext(source, context);
    await context.resumeDeletedPinCleanup({ids:['removed']});
    assert.deepEqual(notices.map(n => n.message), [DtpI18n.t('import.history.help')]);
  });
}

for (const bulk of [false, true]) {
  test((bulk ? 'bulk' : 'single') + ' delete preserves history recovery guidance without exposing errors', async () => {
    const handlers = {};
    const notices = [];
    const noop = () => {};
    vm.runInNewContext(source, {
      state: {bulkDeletePending:bulk, selectedPinIds:new Set(['a']), pins:[{id:'a'}]},
      hasEditToken:false, canEdit:() => true, getPinById:() => ({id:'a'}),
      document:{getElementById:id => ({addEventListener:(_,fn) => { handlers[id] = fn; }})},
      withEditToken:data => data,
      withGAS:async () => ({ok:false, errorCode:'IMPORT_RECEIPT_SHEET_MISSING', error:'private'}),
      showAppNotification:notice => notices.push(notice), setActionButtonLabel:noop,
      updateBulkBar:noop, closeOverlay:noop
    });
    await handlers['delete-confirm']();
    assert.deepEqual(notices.map(n => n.message), [DtpI18n.t('import.history.help')]);
  });
  test((bulk ? 'bulk' : 'single') + ' deletion distinguishes retained pins and retries only media cleanup', async () => {
    const state = {
      bulkDeletePending: bulk, contextPinId: 'removed', shownPinId: 'removed', markers: {},
      selectedPinIds: new Set(['removed', 'failed']), pins: [{ id: 'removed', fileId: 'photo-a' }, { id: 'failed' }]
    };
    const handlers = {};
    const calls = [];
    const invalidated = [];
    const notifications = [];
    const confirmations = [];
    const noop = () => {};
    vm.runInNewContext(source, {
      state, hasEditToken: true, canManageMap: () => true, canEdit: () => true, getPinById: id => state.pins.find(pin => pin.id === id),
      document: { getElementById: (id) => ({
        parentElement: { insertAdjacentHTML: noop }, addEventListener: (_, fn) => { handlers[id] = fn; },
        querySelector: () => ({})
      }) },
      pinAudioPlayer: { invalidate: id => invalidated.push(id) },
      withEditToken: (data) => ({ ...data, authorized: true }),
      withGAS: async (method, data) => {
        calls.push([method, JSON.parse(JSON.stringify(data))]);
        if (calls.length > 1) return { ok: true, completedCount: 1, pendingCount: 0, skippedCount: 0 };
        return {
          ok: true, failedIds: bulk ? ['failed'] : [], cleanupRequired: true,
          cleanupPendingIds: ['removed']
        };
      },
      showAppNotification: (message) => notifications.push(message),
      requestAppConfirmation: async (message) => { confirmations.push(message); return true; },
      setActionButtonLabel: noop, showHint: noop, hideHint: noop, updateBulkBar: noop,
      closeOverlay: noop, closePinDetail: () => { state.shownPinId = null; },
      clearSelection: noop, renderSidePanel: noop,
      renderColorFilterUI: noop, renderIconFilterUI: noop, renderTagFilterUI: noop
    });
    await handlers['delete-confirm']();
    assert.deepEqual(Array.from(state.pins, (pin) => pin.id), ['failed']);
    assert.deepEqual(invalidated, ['removed']);
    assert.equal(state.shownPinId, null);
    assert.equal(state.deleteMutationPending, false);
    if (bulk) assert.match(JSON.stringify(notifications), /1件.*失敗/);
    assert.match(JSON.stringify(confirmations), /後処理/);
    assert.deepEqual(calls[1], ['resumePinCleanup', { ids: ['removed'], authorized: true }]);
    assert.deepEqual(calls[0][1].expectedFileIds, bulk ? { removed: 'photo-a', failed: '' } : { removed: 'photo-a' });
    assert.equal(calls.length, 2);
  });
}
