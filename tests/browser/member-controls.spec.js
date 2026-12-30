const { test, expect } = require('@playwright/test');

async function start(page, permissions, setup = false, language = 'en') {
  await page.addInitScript(() => { window.__rawPermissions = true; });
  await page.goto('/production-edit');
  await page.evaluate(async ({ permissions, setup, language }) => {
    DtpI18n.setLanguage(language);
    window.__DTP_SETUP__ = setup;
    const api = window.__productionEdit;
    api.state.initializing = true;
    api.state.narrowView = innerWidth < 900;
    document.body.classList.toggle('narrow-view', api.state.narrowView);
    __gasMock.clear();
    __gasMock.enqueue('getAppSettings', { response: { ok: true, permissions } });
    __gasMock.enqueue('getMapData', { response: [{ id: 'restricted', title: 'Restricted', lat: 1, lng: 2 }] });
    __gasMock.enqueue('getRouteGroups', { response: [] });
    __gasMock.enqueue('getTracks', { response: { ok: true, tracks: [] } });
    __gasMock.enqueue('ensureMediaDriveStructure', { response: { ok: true } });
    await api.initializeApp();
  }, { permissions, setup, language });
}

test('first run avoids map and drive bootstrap', async ({ page }) => {
  await start(page, { canInitialize: true }, true);
  expect(await page.evaluate(() => __gasMock.calls.map(c => c.method))).toEqual(['getAppSettings']);
  await expect(page.locator('#member-dialog')).toBeVisible();
});

test('missing permissions never enable editing', async ({ page }) => {
  await start(page, null);
  await expect(page.locator('#pin-add-btn')).toBeDisabled();
});

test('editor cannot manage map or edit an unclassified pin', async ({ page }) => {
  await start(page, { canCreatePin: true });
  await expect(page.locator('#pin-add-btn')).toBeEnabled();
  await expect(page.locator('#data-toggle')).toBeHidden();
  await page.evaluate(() => __productionEdit.openPinEditor(__productionEdit.state.pins[0]));
  expect(await page.evaluate(() => __productionEdit.state.editingPinId)).toBeFalsy();
});
const owner = { canCreatePin: true, canManageMap: true, canChangeSettings: true,
  canManageMembers: true, canManageAdmins: true, canExpandScope: true };
async function open(page, flags = owner, language = 'en') {
  await start(page, flags);
  await page.evaluate(lang => {
    DtpI18n.setLanguage(lang);
    const email = 'sample' + '@' + 'example.invalid';
    __gasMock.enqueue('listMembers', { response: { revision: 2,
      groups: [{ groupId: 'g', name: 'Atlas', enabled: true, scope: 'self' },
        { groupId: 'g2', name: 'Delta', enabled: false, scope: 'all' }],
      members: [{ memberId: 'm', email, role: 'editor', groupId: 'g', enabled: true },
        { memberId: 'a', email: 'a' + email, role: 'admin', groupId: '', enabled: true }]
    } });
  }, language);
  await page.locator('#more-menu-toggle').click();
  await page.locator('#member-open').press('Enter');
  await expect(page.locator('[name=search]')).toBeVisible();
}

async function expectCopyable(page, name) {
  const input = page.locator('#member-content [name=' + name + ']');
  await page.locator('#member-status').focus();
  await page.keyboard.press('Tab');
  await expect(input).toBeFocused();
  await expect(input).toHaveJSProperty('readOnly', true);
  await page.keyboard.press('Control+a');
  expect(await input.evaluate(el => el.selectionStart === 0 && el.selectionEnd === el.value.length && el.value.length > 0)).toBe(true);
  // Observe the keyboard copy event without writing a roster to the clipboard.
  await input.evaluate(el => el.addEventListener('copy', event => {
    event.preventDefault();
    el.dataset.copied = 'true';
  }, { once: true }));
  await page.keyboard.press('Control+c');
  await expect(input).toHaveAttribute('data-copied', 'true');
  await expect(page.locator('#member-content :is(button,select,input[type=checkbox]):enabled')).toHaveCount(0);
}

test('membership: select only confirmed rows, confirm admin count and stop on conflict', async ({ page }) => {
  await open(page);
  await page.getByRole('button', { name: 'Add in bulk' }).click();
  await page.locator('[name=role]').selectOption('admin');
  await page.evaluate(() => {
    const rows = Array.from({ length: 35 }, (_, n) => ({
      line: n + 1, status: 'add', email: 'sample' + n + '@' + 'example.invalid'
    }));
    rows.push({ ...rows[0], line: 36, status: 'duplicate' }, { ...rows[1], line: 37, status: 'duplicate' },
      { line: 38, status: 'invalid', email: '<bad>' });
    __gasMock.enqueue('previewMembers', { response: { revision: 2, rows,
      counts: { add: 35, existing: 0, duplicate: 2, invalid: 1, changeRequired: 0 } } });
    __gasMock.enqueue('applyMemberChanges', { response: { ok: false, errorCode: 'MEMBER_REVISION_CONFLICT' } });
    const text = document.querySelector('[name=paste]');
    text.value = rows.map(item => item.email).join('\n');
    text.dispatchEvent(new Event('input'));
  });
  await page.getByRole('button', { name: 'Review entries' }).click();
  await expect(page.locator('.member-results')).toContainText('Line 38 · <bad> · Invalid');
  const save = page.getByRole('button', { name: /Register selected/ });
  await expect(save).toBeDisabled();
  await page.getByRole('checkbox', { name: /Grant 35/ }).check();
  await page.locator('.member-results input').first().uncheck();
  await expect(save).toBeDisabled();
  await page.getByRole('checkbox', { name: /Grant 34/ }).check();
  await save.click();
  await expect(page.locator('#member-status')).toContainText('roster changed');
  await expectCopyable(page, 'paste');
  await expect(save).toBeDisabled();
  expect(await page.evaluate(() => {
    const writes = __gasMock.calls.filter(c => c.method === 'applyMemberChanges');
    const p = writes[0].payload;
    return writes.length === 1 && !!p.__editToken && !!p.requestId && p.revision === 2
      && p.changes.length === 34 && p.changes.every(c => c.type === 'add' && c.role === 'admin'
        && c.groupId === '' && Object.keys(c).length === 4) && !!document.querySelector('[name=paste]').value
      && !JSON.stringify(localStorage).includes('example.invalid');
  })).toBe(true);
});

test('lost roster reply preserves a selectable draft and prevents another request', async ({ page }) => {
  await open(page);
  await page.getByRole('button', { name: 'Add in bulk' }).click();
  await page.locator('[name=paste]').fill('Draft');
  await page.evaluate(() => __gasMock.enqueue('previewMembers', { failure: 'unknown' }));
  const review = page.getByRole('button', { name: 'Review entries' });
  await review.click();
  await expect(page.locator('#member-status')).toContainText('Result unknown');
  await expectCopyable(page, 'paste');
  await review.dispatchEvent('click');
  await expect(review).toBeDisabled();
  expect(await page.evaluate(() => __gasMock.calls.filter(c => c.method === 'previewMembers').length)).toBe(1);
});

test('administrator cannot grant admin or expanded editor access', async ({ page }) => {
  await open(page, { canManageMap: true, canManageMembers: true, canCreatePin: true });
  await expect(page.getByRole('button', { name: /Classroom/ })).toHaveCount(0);
  await expect(page.locator('#member-dialog section button').last()).toBeDisabled();
  await page.getByRole('button', { name: 'Add in bulk' }).click();
  await expect(page.locator('[name=role] option[value=admin]')).toHaveCount(0);
  await expect(page.locator('[name=affiliation] option[value=g2]')).toHaveJSProperty('disabled', true);
  await page.keyboard.press('Escape');
  await expect(page.locator('#more-menu-toggle')).toBeFocused();
});

async function classroom(page, lang = 'en', courses = [
  { id: '101', name: '<b>Earth</b>', section: 'A' },
  { id: '202', name: '<b>Earth</b>', section: 'A' }
]) {
  await open(page, owner, lang);
  await page.evaluate(courses => {
    __gasMock.clear();
    __gasMock.enqueue('listClassroomCourses', { response: courses ? { courses }
      : { ok: false, errorCode: 'CLASSROOM_UNAVAILABLE' } });
  }, courses);
  const entry = page.getByRole('button', { name: /Classroom/ });
  await expect(entry).toBeVisible();
  await entry.press('Enter');
  return page.locator('#member-dialog');
}

for (const [width, lang, theme] of [[1280,'ja','light'],[390,'ja','light'],[1280,'en','dark'],[320,'en','dark']]) {
  test('Classroom layout ' + width + ' ' + lang, async ({ page, baseURL }) => {
    await page.setViewportSize({ width, height: width === 320 ? 568 : 844 });
    await page.emulateMedia({ colorScheme: theme });
    await page.route('**/*', route => new URL(route.request().url()).origin === baseURL ? route.continue() : route.abort());
    const capture = async name => {
      if (process.env.DTP_MEMBER_SHOTS) await page.screenshot({
        path: process.env.DTP_MEMBER_SHOTS + '/' + width + '-' + lang + '-' + name + '.png'
      });
    };
    await open(page, owner, lang);
    const dialog = page.locator('#member-dialog');
    const checkWidth = () => dialog.evaluate(el => el.scrollWidth <= el.clientWidth &&
      [...el.querySelectorAll('button,select,input')].every(node => node.getBoundingClientRect().right <= innerWidth));
    await capture('list');
    expect(await checkWidth()).toBe(true);
    await page.evaluate(() => {
      const emails = ['first','second','first','sample'].map(n => n + '@' + 'example.invalid');
      const rows = ['add','add','duplicate','existing'].map((status, i) => ({ line: i + 1, status, email: emails[i] }));
      __gasMock.enqueue('listClassroomCourses', { response: { courses: [{ id: '9328307241', name: '地理探究', section: '2年 A組' }] } });
      __gasMock.enqueue('listClassroomStudents', { response: { emails, names: ['青山 空','森 あかり','青山 空','山川 海'] } });
      __gasMock.enqueue('previewMembers', { response: { revision: 2, rows,
        counts: { add: 2, duplicate: 1, existing: 1, invalid: 0, changeRequired: 0 } } });
    });
    await dialog.getByRole('button', { name: /Classroom/ }).click();
    await dialog.locator('[name=course]').selectOption('9328307241');
    await dialog.locator('[name=affiliation]').selectOption('g');
    await capture('class');
    await dialog.locator('.btn-primary').click();
    await expect(dialog.locator('.member-results input')).toHaveCount(2);
    expect(await checkWidth()).toBe(true);
    await capture('preview');
    if (width === 320) {
      const body = dialog.locator('#member-content .workbench-content');
      await expect(body).toHaveCSS('overflow-y', 'auto');
      const scrollTop = await body.evaluate(el => {
        el.scrollTop = el.scrollHeight;
        return el.scrollTop;
      });
      expect(scrollTop).toBeGreaterThan(0);
      await expect(dialog.locator('.member-student').last()).toBeInViewport();
    }
    expect(await dialog.evaluate(el => {
      const sheet = el.querySelector('.sheet-body').getBoundingClientRect();
      const back = el.querySelector('#member-back').getBoundingClientRect();
      const primary = el.querySelector('footer button').getBoundingClientRect();
      return back.top >= sheet.top && primary.bottom <= sheet.bottom && primary.top > back.bottom;
    })).toBe(true);
    await expect(dialog.locator('.member-results')).toContainText('森 あかり');
    expect(await dialog.evaluate(el => !el.outerHTML.includes('@'))).toBe(true);
    await dialog.locator('.member-results button').first().press('Enter');
    await expect(dialog.locator('.member-results')).toContainText('first' + '@' + 'example.invalid');
    await dialog.locator('#member-back').press('Enter');
    await expect(dialog.locator('[name=search]')).toBeVisible();
    await expect(dialog).not.toContainText('森 あかり');
    await dialog.locator('.btn-primary').press('Enter');
    await expect(dialog.locator('[name=paste]')).toBeVisible();
    await capture('manual');
    await page.keyboard.press('Escape');
    await expect(dialog).toHaveCount(0);
    await page.locator('#more-menu-toggle').click();
    await capture('menu');
    if (await page.locator('#settings-toggle').isVisible()) {
      await page.locator('#settings-toggle').click();
      await expect(page.locator('#settings-overlay')).toBeVisible();
      await capture('settings');
      await page.locator('#settings-cancel').click();
      await page.evaluate(() => __gasMock.enqueue('listShareLinks', { response: { ok: true, items: [] } }));
      await page.locator('#share-open-btn').click();
      await expect(page.locator('#share-overlay')).toBeVisible();
      await capture('sharing');
    }
  });
}

test('Classroom reviews only the chosen class and registers selected additions once', async ({ page }) => {
  const dialog = await classroom(page);
  const course = dialog.locator('[name=course]');
  const review = dialog.locator('.btn-primary');
  await expect(course).toHaveValue('');
  await expect(course.locator('option').nth(1)).toContainText('<b>Earth</b> · A (1)');
  await expect(course.locator('option').nth(2)).toContainText('<b>Earth</b> · A (2)');
  await expect(dialog).not.toContainText(/101|202/);
  await expect(review).toBeDisabled();
  await expect(dialog.locator('[name=role]')).toHaveValue('editor');
  await expect(dialog.locator('option[value=admin]')).toHaveCount(0);
  await course.selectOption('202');
  await dialog.locator('[name=affiliation]').selectOption('g');
  await page.evaluate(() => {
    const emails = ['one','two','one','sample','asample'].map(n => n + '@' + 'example.invalid');
    const rows = ['add','add','duplicate','existing','changeRequired'].map((status, i) =>
      ({ line: i + 1, status, email: emails[i] }));
    __gasMock.enqueue('listClassroomStudents', { defer: 'students' });
    __gasMock.enqueue('previewMembers', { response: { revision: 2, rows,
      counts: { add: 2, duplicate: 1, existing: 1, invalid: 0, changeRequired: 1 } } });
    __gasMock.enqueue('applyMemberChanges', { response: { revision: 3, counts: { add: 1 } } });
  });
  const methods = () => page.evaluate(() => __gasMock.calls.map(c => c.method));
  expect(await methods()).toEqual(['listClassroomCourses']);
  await review.press('Enter');
  await expect(course).toBeDisabled();
  await review.dispatchEvent('click');
  await page.keyboard.press('Escape');
  await expect(dialog).toBeVisible();
  await page.evaluate(() => __gasMock.resolve('students', {
    emails: ['one','two','one','sample','asample'].map(n => n + '@' + 'example.invalid'),
    names: ['Alex','Alex','<b>Chris</b>','','Sam']
  }));
  await expect(dialog.locator('.member-results input')).toHaveCount(2);
  const rows = dialog.locator('.member-results');
  await expect(rows).toContainText('<b>Chris</b>');
  await expect(rows.locator('b')).toHaveCount(0);
  await expect(rows).toContainText('Name unavailable');
  await expect(rows.getByText('Alex', { exact: true })).toHaveCount(2);
  const show = rows.locator('button');
  const exposed = () => dialog.evaluate(el => (el.outerHTML.match(/\w+(?=@example\.invalid)/g) || []));
  expect(await exposed()).toEqual([]);
  await show.nth(1).press('Enter');
  expect(await exposed()).toEqual(['two']);
  await show.nth(2).press('Enter');
  expect(await exposed()).toEqual(['one']);
  await show.nth(2).press('Enter');
  expect(await exposed()).toEqual([]);
  await show.nth(3).press('Space');
  expect(await exposed()).toEqual(['sample']);
  await expect(dialog).toContainText('Duplicate entry 1');
  await expect(dialog).toContainText('Already registered 1');
  await expect(dialog).toContainText('Change role or group separately 1');
  const save = dialog.getByRole('button', { name: /Register selected/ });
  await dialog.getByRole('checkbox', { name: 'Select all new members' }).press('Space');
  await expect(save).toBeDisabled();
  await dialog.locator('.member-results input').last().press('Space');
  await expect(save).toHaveText('Register selected (1)');
  expect(await methods()).toEqual(['listClassroomCourses','listClassroomStudents','previewMembers']);
  await save.press('Enter');
  await expect(page.locator('#member-status')).toContainText('session has ended');
  expect(await exposed()).toEqual([]);
  expect(await page.evaluate(() => {
    const args = __gasMock.calls.map(c => c.payload);
    const suffix = '@' + 'example.invalid';
    return args.length === 4 && args.every(p => p.__editToken) && Object.keys(args[0]).length === 1
      && args[1].courseId === '202' && Object.keys(args[1]).length === 2
      && args[2].text === ['one','two','one','sample','asample'].map(n => n + suffix).join('\n')
      && args[2].role === 'editor' && args[2].groupId === 'g'
      && args[3].revision === 2 && !!args[3].requestId && args[3].changes.length === 1
      && args[3].changes[0].type === 'add' && args[3].changes[0].role === 'editor'
      && args[3].changes[0].groupId === 'g' && args[3].changes[0].email === 'two' + suffix
      && !/Alex|Chris|Sam/.test(JSON.stringify(args))
      && !/Alex|Chris|Sam|example\.invalid/.test(JSON.stringify([localStorage,sessionStorage,location.href]));
  })).toBe(true);
  await page.keyboard.press('Escape');
  await expect(dialog).toHaveCount(0);
});

test('Classroom rejects mismatched rows, matches by line and clears disclosed data on expiry', async ({ page }) => {
  const dialog = await classroom(page);
  await dialog.locator('[name=course]').selectOption('101');
  await page.evaluate(() => {
    const emails = ['first','second'].map(n => n + '@' + 'example.invalid');
    for (const mismatch of [true,false]) {
      __gasMock.enqueue('listClassroomStudents', { response: { emails, names: ['Taylor',emails[1]] } });
      const rows = [{ line: 2, email: emails[1], status: 'invalid' },
        { line: 1, email: emails[mismatch ? 1 : 0], status: 'add' }];
      __gasMock.enqueue('previewMembers', { response: { revision: 2, rows,
        counts: { add: 1, invalid: 1, duplicate: 0, existing: 0, changeRequired: 0 } } });
    }
  });
  const review = dialog.getByRole('button', { name: 'Review entries' });
  await review.click();
  await expect(dialog.locator('#member-status')).toContainText('Could not load');
  await expect(dialog.locator('.member-results')).toHaveCount(0);
  await review.click();
  const students = dialog.locator('.member-student');
  await expect(students.first()).toContainText('Name unavailable');
  await expect(students.last()).toContainText('Taylor');
  expect(await dialog.evaluate(el => !el.outerHTML.includes('@'))).toBe(true);
  await students.last().getByRole('button').press('Enter');
  await expect(students.last()).toContainText('first' + '@' + 'example.invalid');
  await page.evaluate(() => expireEditAccess());
  await expect(dialog.locator('#member-status')).toContainText('Access could not');
  expect(await dialog.evaluate(el => !/Taylor|@/.test(el.outerHTML))).toBe(true);
  expect(await page.evaluate(() => __gasMock.calls.some(c => c.method === 'applyMemberChanges'))).toBe(false);
});

for (const lang of ['ja','en']) test('Classroom clears stale reviews and locks on expiry at 320px ' + lang, async ({ page }) => {
  await page.setViewportSize({ width: 320, height: 568 });
  const dialog = await classroom(page, lang, [
    { id: '101', name: 'Geography'.repeat(12), section: 'A' },
    { id: '202', name: 'Science', section: 'B' }
  ]);
  const course = dialog.locator('[name=course]');
  const review = dialog.locator('.btn-primary').first();
  const status = page.locator('#member-status');
  const fits = () => dialog.evaluate(el => el.scrollWidth <= el.clientWidth && el.getBoundingClientRect().right <= innerWidth);
  await page.evaluate(() => {
    const email = 'long'.repeat(13) + '@' + 'example.invalid';
    __gasMock.enqueue('listClassroomStudents', { response: { emails: [email], names: ['Test'] } });
    __gasMock.enqueue('previewMembers', { response: { revision: 2, rows: [{ line: 1, status: 'add', email }],
      counts: { add: 1, duplicate: 0, existing: 0, invalid: 0, changeRequired: 0 } } });
    __gasMock.enqueue('listClassroomStudents', { response: { emails: [], names: [] } });
    __gasMock.enqueue('listClassroomStudents', { response: { ok: false, errorCode: 'CLASSROOM_UNAVAILABLE' } });
    __gasMock.enqueue('listClassroomStudents', { failure: 'Error: EDIT_ACCESS_DENIED' });
  });
  await course.press('ArrowDown');
  await expect(course).toHaveValue('101');
  await expect(dialog.locator('#member-close svg')).toBeVisible();
  await expect(dialog.locator('.member-course-name')).toHaveText('Geography'.repeat(12) + ' · A');
  await expect(dialog).not.toContainText('101');
  expect(await fits()).toBe(true);
  if (process.env.DTP_F_SHOTS) await page.screenshot({ path: process.env.DTP_F_SHOTS + '/course-' + lang + '.png' });
  await review.press('Enter');
  await expect(dialog.locator('.member-results input')).toHaveCount(1);
  await dialog.locator('.member-results button').click();
  await expect(dialog).toContainText('example.invalid');
  expect(await fits()).toBe(true);
  await course.selectOption('202');
  await expect(dialog).not.toContainText('example.invalid');
  await expect(dialog.locator('.member-results')).toHaveCount(0);
  await review.press('Enter');
  await expect(status).toContainText(lang === 'ja' ? '生徒がいません' : 'no students');
  await review.press('Enter');
  await expect(status).toContainText(lang === 'ja' ? '連携設定' : 'permissions');
  await expect(dialog.getByRole('button', { name: lang === 'ja' ? /貼り付け/ : /Paste/ })).toBeEnabled();
  await review.press('Enter');
  await expect(status).toContainText(lang === 'ja' ? '権限を確認' : 'Access could not');
  await expect(review).toBeDisabled();
  await expect(course).toBeDisabled();
  expect(await page.evaluate(() => __gasMock.calls.filter(c => c.method === 'applyMemberChanges').length)).toBe(0);
});

for (const courses of [null, []]) test('Classroom offers paste after ' + (courses ? 'empty list' : 'failure'), async ({ page }) => {
  const dialog = await classroom(page, 'en', courses);
  await expect(dialog).toContainText(courses ? 'No active classes' : 'Could not load');
  await dialog.getByRole('button', { name: 'Paste email addresses' }).press('Enter');
  await dialog.locator('[name=paste]').fill('Draft');
  await expect(dialog.getByRole('button', { name: 'Review entries' })).toBeEnabled();
  expect(await page.evaluate(() => __gasMock.calls.map(c => c.method))).toEqual(['listClassroomCourses']);
});

for (const kind of ['group','member','create','lost']) {
  test('roster write and session expiry: ' + kind, async ({ page }) => {
    await open(page);
    await page.evaluate(lost => __gasMock.enqueue('applyMemberChanges', lost
      ? { failure: 'MEMBER_SAVE_FAILED' } : { response: { revision: 3, counts: { update: 1 } } }), kind === 'lost');
    if (kind === 'create') {
      await page.getByRole('button', { name: 'Create group' }).click();
      await page.locator('[name=groupName]').fill('New group');
      await page.locator('[name=scope]').selectOption('group');
      await page.getByRole('button', { name: 'Create group' }).click();
    } else {
      await page.locator('[name=search]').fill('Atlas');
      await page.locator('#member-dialog section button').nth(kind === 'group' ? 0 : 1).click();
      await page.getByRole('button', { name: 'Pause', exact: true }).click();
    }
    await expect(page.locator('#member-status')).toContainText(kind === 'lost' ? 'Result unknown' : 'session has ended');
    expect(await page.evaluate(() => __gasMock.calls.filter(c => c.method === 'applyMemberChanges')
      .map(c => c.payload.changes))).toEqual([[kind === 'create' ? { type: 'createGroup', name: 'New group', scope: 'group' }
        : kind === 'group' ? { type: 'updateGroup', groupId: 'g', enabled: false }
          : { type: 'update', memberId: 'm', enabled: false }]]);
  });
}

for (const width of [1440, 390, 320]) for (const lang of ['ja','en']) {
  test('management layout ' + width + ' ' + lang, async ({ page }) => {
    await page.setViewportSize({ width, height: width === 320 ? 568 : 844 });
    await open(page, owner, lang);
    await page.evaluate(lang => {
      document.documentElement.dataset.theme = lang === 'en' ? 'dark' : 'light';
    }, lang);
    await page.locator('#member-content button.btn-primary').click();
    const dialog = page.locator('#member-dialog');
    expect(await dialog.evaluate(el => el.scrollWidth <= el.clientWidth && el.getBoundingClientRect().right <= innerWidth)).toBe(true);
    if (process.env.DTP_F_SHOTS) await page.screenshot({ path: process.env.DTP_F_SHOTS + '/batch-' + width + '-' + lang + '.png' });
    await page.keyboard.press('Escape');
    await expect(dialog).toHaveCount(0);
  });
}


test('member pin creation preserves returned permissions and duplicate sends version and UUID', async ({ page }) => {
  await start(page, owner);
  const result = await page.evaluate(async () => {
    const api = __productionEdit;
    api.state.appSettings.rootFolderId = 'synthetic_destination';
    const permissions = { canEdit: true, canDuplicate: true, canDelete: false };
    const pin = { id: 'created', title: 'Atlas', updatedAt: 'v1', permissions };
    __gasMock.enqueue('saveMapData', { response: { ok: true, id: pin.id, pin } });
    await saveNewPin({ title: 'Atlas', tags: [], links: [] }, null);
    __gasMock.enqueue('duplicatePin', { response: { ok: true, pin: { ...pin, id: 'copy' } } });
    await duplicatePinFromSource(pin.id, 'unplaced', null);
    const writes = __gasMock.calls.filter(c => ['saveMapData','duplicatePin'].includes(c.method));
    return { ids: writes.map(c => /^[a-f0-9]{8}-(?:[a-f0-9]{4}-)4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/.test(c.payload.requestId)),
      folder: !!writes[0].payload.targetFolderId, version: writes[1]?.payload.expectedUpdatedAt,
      permissions: getPinById(pin.id)?.permissions };
  });
  expect(result).toEqual({ ids: [true, true], folder: false, version: 'v1',
    permissions: { canEdit: true, canDuplicate: true, canDelete: false } });
});

for (const medium of ['photo','audio']) test('student creates once and preserves partial save: ' + medium, async ({page}) => {
  await start(page, { canCreatePin: true });
  const result = await page.evaluate(async medium => {
    const method = medium === 'photo' ? 'saveImportPhotoItem' : 'saveImportAudioItem';
    const pin = { id: 'saved', title: 'Saved', updatedAt: 'v2', permissions: { canEdit: true } };
    __gasMock.clear();
    __gasMock.enqueue('saveMapData', { response: { ok: true, id: pin.id, pin } });
    __gasMock.enqueue(method, { failure: 'unknown' });
    if (medium === 'audio') {
      const operation = createAudioImportOperation('local');
      audioPinImportWorkflow.start({ operation, sourceFileName: 'sample.mp3',
        editorResult: { blob: new Blob(['sample'], { type: 'audio/mpeg' }) } });
    }
    const draft = medium === 'photo' ? { title: pin.title, file: {} } : getAudioImportDraftFromForm();
    if (medium === 'photo') {
      __productionEdit.state.upload.submittedPhotoPayload = createSinglePhotoSavePayload(draft, null, 'AA==');
    }
    for (let i = 0; i < 2; i++) {
      try { await saveNewPin(draft, null); } catch (_) {}
    }
    const writes = __gasMock.calls.filter(c => [method,'saveMapData'].includes(c.method));
    const attach = writes[1]?.payload;
    return [writes.map(c => c.method), !!getPinById(pin.id), attach?.targetPinId,
      attach?.expectedUpdatedAt, attach?.operationMode, !!attach?.targetFolderId];
  }, medium);
  expect(result).toEqual([['saveMapData', medium === 'photo' ? 'saveImportPhotoItem' : 'saveImportAudioItem'],
    true, 'saved', 'v2', 'attach-existing-pin', false]);
});

test('single and bulk deletion send current version and exact photo identity', async ({page}) => {
  await start(page, { canCreatePin: true });
  const result = await page.evaluate(async () => {
    const api = __productionEdit;
    const pin = { id: 'mine', title: 'Sample', fileId: 'photo', updatedAt: 'v2', permissions: { canEdit: true, canDelete: true } };
    api.state.pins = [pin, { ...pin, id: 'other', fileId: '', updatedAt: 'v3' }];
    api.state.selectedPinIds = new Set(['mine','other']);
    __gasMock.enqueue('bulkDeletePins', { response: { ok: true, failedIds: [] } });
    requestBulkDelete();
    document.getElementById('delete-confirm').click();
    await new Promise(resolve => setTimeout(resolve, 0));
    api.state.pins = [pin];
    __gasMock.enqueue('deletePin', { response: { ok: true } });
    confirmSinglePinDeletion(pin);
    document.getElementById('delete-confirm').click();
    const bulk = __gasMock.calls.find(c => c.method === 'bulkDeletePins')?.payload;
    const single = __gasMock.calls.find(c => c.method === 'deletePin')?.payload;
    return [bulk?.versions, bulk?.expectedFileIds, single?.expectedUpdatedAt, single?.expectedFileIds];
  });
  expect(result).toEqual([[{ id: 'mine', expectedUpdatedAt: 'v2' }, { id: 'other', expectedUpdatedAt: 'v3' }],
    { mine: 'photo', other: '' }, 'v2', { mine: 'photo' }]);
});

test('unverified settings are not retried or sent without the edit credential', async ({page}) => {
  await page.addInitScript(() => { window.__rawPermissions = true; });
  await page.goto('/production-edit');
  const counts = await page.evaluate(async () => {
    const api = __productionEdit;
    api.state.initializing = true;
    __gasMock.enqueue('getAppSettings', { failure: 'Error: EDIT_ACCESS_DENIED' });
    __gasMock.enqueue('getMapData', { response: [] });
    __gasMock.enqueue('getRouteGroups', { response: [] });
    __gasMock.enqueue('getTracks', { response: { ok: true, tracks: [] } });
    await api.initializeApp();
    return __gasMock.calls.filter(c => ['getMapData','getAppSettings'].includes(c.method))
      .map(c => !!c.payload?.__editToken);
  });
  expect(counts).toEqual([true,true]);
  await expect(page.locator('#pin-add-btn')).toBeDisabled();
  await expect(page.locator('#member-access-error')).toBeVisible();
});

test('setup double submit and unknown result keep input and never repeat creation', async ({page}) => {
  await start(page, { canInitialize: true }, true);
  await page.locator('[name=mapName]').fill('Atlas');
  await page.getByRole('checkbox').check();
  await page.evaluate(() => __gasMock.enqueue('initializeMap', { defer: 'setup' }));
  const save = page.locator('#member-dialog .btn-primary');
  await save.click();
  await expect(save).toBeDisabled();
  await save.dispatchEvent('click');
  await page.evaluate(() => __gasMock.reject('setup','unknown'));
  await expect(page.locator('#member-status')).toContainText('Result unknown');
  await expect(page.locator('[name=mapName]')).toHaveValue('Atlas');
  await expectCopyable(page, 'mapName');
  await expect(save).toBeDisabled();
  expect(await page.evaluate(() => __gasMock.calls.map(c => c.method))).toEqual(['getAppSettings','initializeMap']);
});

test('interrupted setup keeps both text fields selectable without resubmission', async ({ page }) => {
  await start(page, { canInitialize: true }, true);
  await page.locator('[name=mapName]').fill('Atlas');
  await page.locator('[name=storage]').selectOption('existing');
  await page.locator('[name=folder]').fill('synthetic-folder');
  await page.getByRole('checkbox').check();
  await page.evaluate(() => __gasMock.enqueue('initializeMap', { response: { ok: false } }));
  await page.locator('#member-dialog .btn-primary').click();
  await expect(page.locator('#member-status')).not.toBeEmpty();
  await expectCopyable(page, 'mapName');
  await page.keyboard.press('Tab');
  await expect(page.locator('[name=folder]')).toBeFocused();
  await expect(page.locator('[name=folder]')).toHaveJSProperty('readOnly', true);
  await expect(page.locator('[name=folder]')).toHaveValue('synthetic-folder');
});

test('viewer preview removes management and restores it on exit', async ({page}) => {
  await open(page);
  await page.getByRole('button', { name: 'Preview as viewer' }).click();
  await expect(page.locator('#member-open')).toBeHidden();
  await expect(page.locator('body')).toHaveClass(/preview-mode/);
  await page.locator('#edit-toggle').click();
  await page.locator('#more-menu-toggle').click();
  await expect(page.locator('#member-open')).toBeVisible();
});

test('lost privilege retains the unsaved pin draft and blocks repeat writes', async ({page}) => {
  await start(page, { canCreatePin: true });
  await page.evaluate(() => {
    const pin = __productionEdit.state.pins[0];
    pin.permissions = { canEdit: true, canDelete: false, canDuplicate: false };
    __productionEdit.openPinEditor(pin);
    __gasMock.enqueue('updatePinDetails', { failure: 'EDIT_ACCESS_DENIED' });
  });
  await page.locator('#edit-title').fill('Keep this');
  await page.locator('#edit-save').click();
  await expect(page.locator('#member-access-error')).toBeVisible();
  await expect(page.locator('#edit-title')).toHaveValue('Keep this');
  await page.locator('#edit-save').dispatchEvent('click');
  expect(await page.evaluate(() => __gasMock.calls.filter(c => c.method === 'updatePinDetails').length)).toBe(1);
});

test('legacy save without permissions refreshes the authorized map before editing', async ({page}) => {
  await start(page, { canCreatePin: true, canManageMap: true, canChangeSettings: true });
  expect(await page.evaluate(async () => {
    __gasMock.clear();
    const pin = { id: 'legacy', title: 'Legacy', updatedAt: 'saved' };
    __gasMock.enqueue('saveMapData', { response: { ok: true, id: pin.id, pin } });
    __gasMock.enqueue('getMapData', { response: [{ ...pin, permissions: { canEdit: true } }] });
    __gasMock.enqueue('getRouteGroups', { response: [] });
    await saveNewPin({ title: pin.title, tags: [], links: [] }, null);
    const reads = __gasMock.calls.filter(c => c.method === 'getMapData');
    return [reads.length, !!reads[0]?.payload.__editToken, canEdit(getPinById(pin.id))];
  })).toEqual([1,true,true]);
});

test('editor may edit their own pin but cannot delete or duplicate it without permission', async ({page}) => {
  await start(page, { canCreatePin: true });
  await page.evaluate(() => {
    const pin = __productionEdit.state.pins[0];
    pin.permissions = { canEdit: true, canDuplicate: false, canDelete: false };
    openPinMenu(pin);
  });
  await expect(page.locator('#pin-menu-edit')).toBeEnabled();
  await expect(page.locator('#pin-menu-delete')).toBeDisabled();
  await expect(page.locator('#pin-menu-duplicate-unplaced')).toBeDisabled();
  await page.locator('#pin-menu-edit').click();
  await expect(page.locator('#edit-title')).toHaveValue('Restricted');
  expect(await page.evaluate(() => __gasMock.calls.filter(c =>
    ['getPinDriveMeta','getRootFolderContents','ensureMediaDriveStructure'].includes(c.method)).length)).toBe(0);
});

for (const reason of ['PIN_SAVE_UNCERTAIN', 'IMPORT_RECEIPT_CORRUPTED', 'lost']) {
  test('member creation stops for reconciliation after ' + reason, async ({ page }) => {
    await start(page, owner);
    const result = await page.evaluate(async reason => {
      __gasMock.clear();
      __gasMock.enqueue('saveMapData', reason === 'lost'
        ? { failure: 'unknown' } : { response: { ok: false, errorCode: reason } });
      const draft = { title: 'Keep this', links: [], tags: [] };
      for (let i = 0; i < 2; i++) {
        try { await saveNewPin(draft, null); } catch (_) {}
      }
      return { calls: __gasMock.calls.filter(c => c.method === 'saveMapData').length,
        editable: canEdit(), title: draft.title };
    }, reason);
    expect(result).toEqual({ calls: 1, editable: false, title: 'Keep this' });
    await expect(page.locator('#member-access-error')).toBeVisible();
  });
}

for (const lang of ['en','ja']) {
  test('migration review only confirms once and resumes without a second write ' + lang, async ({ page }) => {
    const ja = lang === 'ja';
    await page.setViewportSize({ width: ja ? 320 : 1280, height: 680 });
    const startAt = stage => start(page, { migration: stage }, true, lang);
    await startAt('review');
    const dialog = page.locator('#member-dialog');
    await expect(dialog).toContainText(ja ? '旧編集URL' : 'old edit links');
    expect(await dialog.evaluate(el => el.scrollWidth <= el.clientWidth)).toBe(true);
    await expect(dialog.locator('h2')).toBeFocused();
    const confirm = dialog.locator('.btn-primary');
    await expect(confirm).toBeDisabled();
    await dialog.getByRole('checkbox').check();
    await page.evaluate(() => __gasMock.enqueue('confirmAccessMigration', { response: { ok: true } }));
    await confirm.press('Enter');
    await expect(page.locator('#member-status')).toContainText(ja ? '旧版' : 'old deployments');
    await expect(confirm).toBeDisabled();
    expect(await page.evaluate(() => __gasMock.calls.map(c => c.method))).toEqual(['getAppSettings','confirmAccessMigration']);
    expect(await page.evaluate(() => {
      const p = __gasMock.calls[1].payload;
      return !!p.__editToken && p.confirmed === true && Object.keys(p).length === 2;
    })).toBe(true);
    for (const stage of ['confirmed','waiting']) {
      await startAt(stage);
      await expect(dialog).toContainText(stage === 'confirmed' ? (ja ? '旧版' : 'old deployments') : (ja ? '6時間' : '6 hours'));
      await expect(dialog.getByRole('checkbox')).toHaveCount(0);
      expect(await page.evaluate(() => __gasMock.calls.map(c => c.method))).toEqual(['getAppSettings']);
    }
  });
}

test('migration interruption or lost reply requires reload and never retries confirmation', async ({ page }) => {
  for (const lost of [true,false]) {
    await start(page, { migration: 'review' }, true);
    const dialog = page.locator('#member-dialog');
    await dialog.getByRole('checkbox').check({ timeout: 3000 });
    await page.evaluate(lost => __gasMock.enqueue('confirmAccessMigration', lost
      ? { failure: 'lost' } : { response: { ok: false, errorCode: 'MIGRATION_INTERRUPTED' } }), lost);
    const confirm = dialog.locator('.btn-primary');
    await confirm.click();
    await expect(page.locator('#member-status')).toContainText('Reload');
    await expect(confirm).toBeDisabled();
    await confirm.dispatchEvent('click');
    expect(await page.evaluate(() => __gasMock.calls.map(c => c.method))).toEqual(['getAppSettings','confirmAccessMigration']);
  }
});
