const { test, expect } = require('@playwright/test');
const { startExample } = require('./journey-example');

test.use({ trace: 'off', serviceWorkers: 'block' });

test('pending journey save or retry protects unload independently of a pin save', async ({ page, baseURL }) => {
  await startExample(page, baseURL, { language: 'en' });
  const check = patch => page.evaluate(patch => {
    const { state, hasPendingMutationWork } = window.__productionEdit;
    Object.assign(state, patch);
    const event = new Event('beforeunload', { cancelable: true });
    window.dispatchEvent(event);
    return [hasPendingMutationWork(), event.defaultPrevented];
  }, patch);

  expect(await check({})).toEqual([false, false]);
  expect(await check({ journeySavePending: true })).toEqual([true, true]);
  expect(await check({})).toEqual([true, true]);
  expect(await check({ journeySavePending: false })).toEqual([false, false]);
  expect(await check({ pinEditSaving: true, journeySavePending: true })).toEqual([true, true]);
  expect(await check({ journeySavePending: false })).toEqual([true, true]);
  expect(await check({ pinEditSaving: false })).toEqual([false, false]);
});
