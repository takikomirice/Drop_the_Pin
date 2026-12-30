    function renderMemberAccess() {
      const settings = canChangeSettings();
      const mapManager = canManageMap();
      const members = hasEditToken && state.editMode && !state.initializing && !state.viewLoadError && !state.previewMode && !state.shareMode
        && state.permissions?.canManageMembers === true;
      document.getElementById('member-open').hidden = !members;
      document.body.classList.toggle('settings-recovery', canRetrySettings());
      document.body.classList.toggle('storage-access', settings);
      document.body.classList.toggle('map-manager', mapManager);
      document.body.classList.toggle('route-manager', canEditRouteControls());
      document.body.classList.toggle('member-session', state.memberMode === true);
      const routes = document.getElementById('edit-routes');
      routes.dataset.i18n = mapManager ? 'view.journey.routes' : 'view.routeList';
      DtpI18n.apply(routes);
    }

    function expireEditAccess(message = 'expired') {
      state.accessExpired = true;
      state.permissions = null;
      document.getElementById('member-dialog')?.dispatchEvent(new Event('access-expired'));
      if (state.editDraft) lockPinDraft('edit');
      if (state.uploadDraft) lockPinDraft('upload');
      renderMemberAccess();
      refreshPinAddButtonState();
      const banner = document.getElementById('member-access-error');
      // Full-width sheets need the wrapped alert height after language and viewport changes.
      if (banner.hidden && typeof ResizeObserver !== 'undefined') {
        new ResizeObserver(() => {
          document.body.style.setProperty('--access-alert-height', banner.offsetHeight + 'px');
        }).observe(banner);
      }
      banner.hidden = false;
      DtpI18n.bind(banner, () => { banner.textContent = DtpI18n.t(`edit.members.${message}`); });
    }

    function openMapSetup() {
      if (state.permissions?.canInitialize !== true
          && !['review', 'confirmed', 'waiting'].includes(state.permissions?.migration)) throw Error();
      openMemberDialog(true);
    }

    document.getElementById('member-open').onclick = () => {
      if (document.getElementById('member-open').hidden || state.permissions?.canManageMembers !== true) return;
      closeMoreMenu();
      openMemberDialog(false);
    };

    function openMemberDialog(setup) {
      if (document.getElementById('member-dialog')) return;
      const dialog = document.getElementById('member-template').content.firstElementChild.cloneNode(true);
      document.body.append(dialog);
      const heading = dialog.querySelector('h2');
      const status = dialog.querySelector('p');
      const controls = dialog.querySelector('fieldset');
      const content = dialog.querySelector('.workbench-content');
      const footer = dialog.querySelector('footer');
      const previous = dialog.querySelector('#member-back');
      const close = dialog.querySelector('#member-close');
      const permissions = state.permissions;
      const t = (key, params) => DtpI18n.t(`edit.members.${key}`, params);
      let roster;
      let pending = false;
      let finished = false;
      let hideEmail;

      function element(parent, tag, text) {
        const node = document.createElement(tag);
        if (text != null) node.textContent = text;
        parent.append(node);
        return node;
      }
      function button(parent, key, action, primary = false) {
        const node = element(parent, 'button', t(key));
        node.type = 'button';
        node.className = primary ? 'btn-primary' : 'ghost-btn';
        node.onclick = () => { if (!pending && !finished && !node.disabled) action(); };
        return node;
      }
      function row(parent) {
        const node = element(parent, 'div');
        node.className = 'member-row';
        return node;
      }
      function field(parent, key, tag = 'input', choices) {
        const label = element(parent, 'label');
        element(label, 'span', t(key)).className = 'form-label';
        const input = element(label, tag);
        input.className = 'form-' + tag;
        input.name = key;
        input.autocomplete = 'off';
        if (choices) for (const [value, name] of choices) input.add(new Option(name, value));
        return input;
      }
      function check(parent, text) {
        const label = element(parent, 'label');
        label.className = 'member-choice';
        const box = element(label, 'input');
        box.type = 'checkbox';
        element(label, 'span', text);
        return box;
      }
      function page(key) {
        hideEmail?.();
        previous.hidden = true;
        heading.textContent = t(key);
        status.textContent = '';
        content.replaceChildren();
        footer.replaceChildren();
        content.scrollTop = 0;
        heading.focus();
      }
      function finish(key) {
        if (finished) return;
        finished = true;
        hideEmail?.();
        previous.disabled = true;
        if (content.querySelector('.member-student')) {
          content.querySelector('section').replaceChildren();
          footer.replaceChildren();
        }
        // Keep drafts keyboard-selectable while locking every action and choice.
        for (const control of controls.elements) {
          if (control.type === 'text' || control.type === 'textarea') control.readOnly = true;
          else control.disabled = true;
        }
        status.textContent = t(key);
        status.focus();
        if (!setup && !state.accessExpired) expireEditAccess(key);
      }
      function notice(key) {
        status.textContent = t(key);
        status.focus();
      }
      async function request(method, payload, success) {
        if (pending || finished || !dialog.open) return;
        const classroomRead = method === 'listClassroomCourses' || method === 'listClassroomStudents';
        hideEmail?.();
        pending = close.disabled = previous.disabled = controls.disabled = true;
        status.textContent = t('loading');
        try {
          const result = await withGAS(method, withEditToken(payload));
          if (!dialog.open) return;
          if (state.accessExpired) return finish('expired');
          status.textContent = '';
          if (result?.ok === false) {
            if (result.errorCode === 'MEMBER_REVISION_CONFLICT') return finish('conflict');
            if (permissions.migration) return finish('migrationInterrupted');
            if (setup) return finish('interrupted');
            if (classroomRead) return notice('classroomUnavailable');
            if (result.errorCode === 'MEMBER_INVALID_REQUEST' || result.errorCode === 'SPREADSHEET_MUTATION_BUSY') {
              return notice('invalid');
            }
            return finish('unknown');
          }
          success(result);
        } catch (error) {
          if (!dialog.open) return;
          if (permissions.migration) return finish('migrationInterrupted');
          if (classroomRead && error?.errorCode !== 'EDIT_ACCESS_DENIED' && !state.accessExpired) {
            return notice('classroomUnavailable');
          }
          finish(error?.errorCode === 'EDIT_ACCESS_DENIED' ? 'expired' : 'unknown');
        } finally {
          pending = close.disabled = false;
          previous.disabled = finished;
          controls.disabled = false;
        }
      }
      function apply(changes) {
        if (!changes.length) return;
        request('applyMemberChanges', { revision: roster.revision, requestId: crypto.randomUUID(), changes },
          result => finish(result?.revision === roster.revision + 1 && result.counts ? 'reload' : 'unknown'));
      }
      function migrationPage() {
        page('migration');
        element(content, 'p', t('migrationPaused'));
        if (permissions.migration !== 'review') {
          return finish(permissions.migration === 'waiting' ? 'migrationWait' : 'migrationRelease');
        }
        element(content, 'p', t('migrationCheck'));
        const box = check(content, t('migrationChecked'));
        const confirm = button(content, 'migrationConfirm', () => {
          if (!box.checked) return;
          request('confirmAccessMigration', { confirmed: true },
            result => finish(result?.ok === true ? 'migrationRelease' : 'migrationInterrupted'));
        }, true);
        confirm.disabled = true;
        box.oninput = () => { confirm.disabled = !box.checked; };
      }
      function setupPage() {
        page('setup');
        const name = field(content, 'mapName');
        name.maxLength = 100;
        const mode = field(content, 'storage', 'select', [['auto', t('auto')], ['existing', t('existingFolder')]]);
        const folder = field(content, 'folder');
        element(content, 'p', t('privacy'));
        const acknowledgment = check(content, t('checked'));
        const save = button(content, 'start', () => {
          request('initializeMap', {
            name: name.value.trim(), requestId: crypto.randomUUID(), folderMode: mode.value,
            folderId: mode.value === 'existing' ? folder.value.trim() : ''
          }, result => finish(result?.ok === true ? 'reload' : 'unknown'));
        }, true);
        function validate() {
          folder.parentNode.hidden = mode.value !== 'existing';
          save.disabled = !name.value.trim() || !acknowledgment.checked || (!folder.parentNode.hidden && !folder.value.trim());
        }
        for (const input of [name, mode, folder, acknowledgment]) input.oninput = validate;
        validate();
        name.focus();
      }
      function roles(parent, member, allowAdmin = true) {
        const keys = ['viewer', 'editor'];
        if (allowAdmin && permissions.canManageAdmins === true) keys.push('admin');
        const role = field(parent, 'role', 'select', keys.map(key => [key, t(key)]));
        role.value = member?.role || 'editor';
        const group = field(parent, 'affiliation', 'select',
          [['', t('none')], ...roster.groups.map(g => [g.groupId, g.name])]);
        group.value = member?.groupId || '';
        function limit() {
          roster.groups.forEach((g, i) => {
            group.options[i + 1].disabled = role.value === 'editor' && g.scope !== 'self'
              && !permissions.canExpandScope && !(member?.role === 'editor' && member.groupId === g.groupId);
          });
          if (group.selectedOptions[0]?.disabled) group.value = '';
        }
        role.addEventListener('change', limit);
        limit();
        return { role, group };
      }
      function back() {
        previous.hidden = false;
        previous.onclick = () => { if (!pending && !finished) list(); };
      }
      function classroom() {
        if (permissions.canManageAdmins !== true) return;
        page('classroom');
        back();
        const manual = button(content, 'manual', batch);
        manual.classList.add('member-link');
        request('listClassroomCourses', {}, ({ courses }) => {
          if (!Array.isArray(courses) || courses.some(c => !c?.id || !c.name)) return notice('classroomUnavailable');
          if (!courses.length) return notice('noCourses');
          element(content, 'p', t('classroomHelp'));
          const form = element(content, 'div');
          form.className = 'section-card';
          const labels = courses.map(c => [c.name, c.section].filter(Boolean).join(' · '));
          const totals = new Map();
          const seen = new Map();
          for (const label of labels) totals.set(label, (totals.get(label) || 0) + 1);
          const choices = courses.map(({ id }, i) => {
            const label = labels[i];
            seen.set(label, (seen.get(label) || 0) + 1);
            return [id, totals.get(label) > 1 ? label + ' (' + seen.get(label) + ')' : label];
          });
          const course = field(form, 'course', 'select', [['', t('chooseCourse')], ...choices]);
          // Keep the native picker and wrap its selected text in the same control.
          const picker = element(course.parentNode, 'span');
          picker.className = 'member-course';
          picker.append(course);
          const selected = element(picker, 'span', course.selectedOptions[0].text);
          selected.className = 'member-course-name';
          selected.setAttribute('aria-hidden', 'true');
          course.addEventListener('change', () => { selected.textContent = course.selectedOptions[0]?.text || ''; });
          form.after(manual);
          batch(course, form);
        });
      }
      function batch(course, form) {
        if (!course) {
          page('batch');
          back();
          form = element(content, 'div');
          form.className = 'section-card';
        }
        const { role, group } = roles(row(form), null, !course);
        const text = course ? null : field(form, 'paste', 'textarea');
        if (text) {
          text.rows = 5;
          text.spellcheck = false;
          text.oninput = reset;
        } else course.onchange = reset;
        const review = button(footer, 'review', preview, true);
        const output = element(content, 'section');
        function reset() {
          hideEmail?.();
          footer.replaceChildren(review);
          status.textContent = '';
          review.disabled = course ? !course.value : !text.value.trim();
          output.replaceChildren();
        }
        group.onchange = role.onchange = reset;
        reset();
        async function preview() {
          reset();
          const input = { text: text?.value, role: role.value, groupId: group.value };
          const courseId = course?.value;
          let students;
          const current = () => role.value === input.role && group.value === input.groupId
            && (course ? course.value === courseId : text.value === input.text);
          if (course) {
            if (!courseId || !['editor','viewer'].includes(input.role)) return;
            await request('listClassroomStudents', { courseId }, ({ emails, names }) => {
              if (!Array.isArray(emails) || !Array.isArray(names) || emails.length !== names.length
                  || emails.some(email => typeof email !== 'string' || !email.trim()
                  || /[\r\n\t,]/.test(email))) return notice('classroomUnavailable');
              if (!emails.length) return notice('noStudents');
              students = { emails, names };
              input.text = emails.join('\n');
            });
            if (!input.text || !current()) return;
          }
          request('previewMembers', input, result => {
            if (result.revision !== roster.revision) return finish('conflict');
            if (!current()) return;
            if (course && (!Array.isArray(result.rows) || result.rows.length !== students.emails.length
                || new Set(result.rows.map(item => item.line)).size !== result.rows.length
                || result.rows.some(item => !Number.isInteger(item.line) || typeof item.email !== 'string'
                  || students.emails[item.line - 1] !== item.email))) return notice('classroomUnavailable');
            const label = key => t(key === 'invalid' ? 'invalidRow' : key);
            element(output, 'h3', t('reviewTitle'));
            const summary = element(output, 'p', ['add','existing','duplicate','invalid','changeRequired']
              .filter(k => !course || k === 'add' || result.counts[k])
              .map(k => label(k) + ' ' + result.counts[k]).join(' · '));
            summary.tabIndex = -1;
            const entries = [];
            const all = course && result.counts.add ? check(output, t('selectAll')) : null;
            const rows = element(output, 'div');
            rows.className = 'member-results';
            for (const item of result.rows) {
              if (course) {
                const box = studentRow(rows, item, students.names[item.line - 1], label(item.status));
                if (box) entries.push({ box, email: item.email });
                continue;
              }
              const message = [t('line', { count: item.line }), item.email, label(item.status)].join(' · ');
              if (item.status !== 'add') {
                element(rows, 'p', message);
                continue;
              }
              const box = check(rows, message);
              box.checked = true;
              entries.push({ box, email: item.email });
            }
            const grant = input.role === 'admin' ? check(output, '') : null;
            const selected = () => entries.filter(entry => entry.box.checked);
            footer.replaceChildren();
            const save = button(footer, 'register', () => {
              if (!save.isConnected || !current() || (grant && !grant.checked)) return;
              apply(selected().map(({ email }) => ({ type: 'add', email, role: input.role, groupId: input.groupId })));
            }, true);
            function update() {
              const count = selected().length;
              if (all) {
                all.checked = count === entries.length;
                all.indeterminate = count > 0 && count < entries.length;
              }
              if (grant) grant.nextElementSibling.textContent = t('grant', { count });
              save.textContent = t('register', { count });
              save.disabled = !count || !!(grant && !grant.checked);
            }
            rows.onchange = () => { if (grant) grant.checked = false; update(); };
            if (all) all.onchange = () => {
              for (const entry of entries) entry.box.checked = all.checked;
              update();
            };
            if (grant) grant.onchange = update;
            update();
            summary.focus({ preventScroll: true });
            output.scrollIntoView({ block: 'start' });
          });
        }
      }
      function studentRow(rows, item, rawName, statusLabel) {
        const name = typeof rawName === 'string' && !/[@＠﹫]/.test(rawName) && rawName.trim() || t('noName');
        const line = t('line', { count: item.line });
        const student = element(rows, 'div');
        student.className = 'member-student';
        const box = item.status === 'add' ? check(student, '') : null;
        if (box) box.checked = true;
        const info = box ? box.nextElementSibling : element(student, 'div');
        element(info, 'strong', name);
        element(info, 'span', line + ' · ' + statusLabel).className = 'muted';
        const toggle = button(student, 'showEmail', () => {
          const open = toggle.getAttribute('aria-expanded') === 'true';
          hideEmail?.();
          if (open || !student.isConnected || state.permissions?.canManageAdmins !== true || state.accessExpired) return;
          const address = element(student, 'p', item.email);
          setExpanded(true);
          hideEmail = () => {
            address.remove();
            setExpanded(false);
            hideEmail = null;
          };
        });
        toggle.classList.add('member-link');
        function setExpanded(open) {
          toggle.textContent = t(open ? 'hideEmail' : 'showEmail');
          toggle.setAttribute('aria-label', toggle.textContent + ' · ' + line);
          toggle.setAttribute('aria-expanded', String(open));
        }
        setExpanded(false);
        return box;
      }
      function editMember(member) {
        page('members');
        back();
        element(content, 'strong', member.email);
        const { role, group } = roles(content, member);
        const grant = check(content, t('grant', { count: 1 }));
        const update = button(footer, 'update', () => {
          const change = { type: 'update', memberId: member.memberId };
          if (role.value !== member.role) change.role = role.value;
          if (group.value !== member.groupId) change.groupId = group.value;
          apply([change]);
        }, true);
        function validate() {
          grant.parentNode.hidden = role.value !== 'admin' || member.role === 'admin';
          update.disabled = (role.value === member.role && group.value === member.groupId)
            || (!grant.parentNode.hidden && !grant.checked);
        }
        role.onchange = group.onchange = () => { grant.checked = false; validate(); };
        grant.onchange = validate;
        validate();
        const actions = row(content);
        const toggle = button(actions, member.enabled ? 'pause' : 'resume', () =>
          apply([{ type: 'update', memberId: member.memberId, enabled: !member.enabled }]));
        toggle.disabled = !member.enabled && member.role === 'editor' && !permissions.canExpandScope
          && roster.groups.some(g => g.groupId === member.groupId && g.scope !== 'self');
        const remove = button(actions, 'remove', () => {
          remove.hidden = true;
          const confirm = check(content, t('confirmDelete'));
          const submit = button(content, 'remove', () => apply([{ type: 'delete', memberId: member.memberId }]));
          submit.disabled = true;
          confirm.onchange = () => { submit.disabled = !confirm.checked; };
          confirm.focus();
        });
        remove.className = 'danger-btn';
      }
      function editGroup(group) {
        page(group ? 'groups' : 'newGroup');
        back();
        const name = field(content, 'groupName');
        name.value = group?.name || '';
        const keys = ['self','group','all'];
        const scope = field(content, 'scope', 'select', keys.map(key => [key, t(key)]));
        scope.value = group?.scope || 'self';
        if (!permissions.canExpandScope) {
          for (const option of scope.options) option.disabled = option.index > scope.selectedIndex;
        }
        const save = button(footer, group ? 'update' : 'newGroup', () => {
          const change = group ? { type: 'updateGroup', groupId: group.groupId } : { type: 'createGroup' };
          if (name.value.trim() !== group?.name) change.name = name.value.trim();
          if (scope.value !== group?.scope) change.scope = scope.value;
          apply([change]);
        }, true);
        function validate() {
          save.disabled = !name.value.trim() || (name.value.trim() === group?.name && scope.value === group?.scope);
        }
        name.oninput = scope.onchange = validate;
        validate();
        if (group) {
          element(content, 'p', t('groupHelp'));
          const toggle = button(content, group.enabled ? 'pause' : 'resume', () =>
            apply([{ type: 'updateGroup', groupId: group.groupId, enabled: !group.enabled }]));
          toggle.disabled = !group.enabled && group.scope !== 'self' && !permissions.canExpandScope;
        }
      }
      function list() {
        page('members');
        const actions = row(content);
        button(actions, 'batch', batch, true);
        if (permissions.canManageAdmins === true) button(actions, 'classroom', classroom).classList.add('member-import');
        button(actions, 'newGroup', () => editGroup());
        if (!state.narrowView) button(actions, 'preview', () => { dialog.close(); setPreviewMode(true); });
        if (!permissions.canExpandScope) element(content, 'p', t('ownerOnly'));
        const search = field(content, 'search');
        search.type = 'search';
        const results = element(content, 'section');
        const groups = new Map(roster.groups.map(g => [g.groupId, g]));
        function render() {
          results.replaceChildren();
          const query = search.value.trim().toLowerCase();
          for (const kind of ['groups','members']) {
            const title = element(results, 'h3', t(kind));
            let count = 0;
            for (const item of roster[kind]) {
              const group = groups.get(item.groupId);
              const member = kind === 'members';
              const name = member ? item.email : item.name;
              if (![name, group?.name || ''].some(value => value.toLowerCase().includes(query))) continue;
              count++;
              const node = button(results, kind, () => member ? editMember(item) : editGroup(item));
              node.disabled = member && item.role === 'admin' && !permissions.canManageAdmins;
              node.replaceChildren();
              element(node, 'strong', name);
              const info = member ? [t(item.role), group?.name || t('none')] : [t(item.scope)];
              info.push(t(item.enabled ? 'enabled' : 'paused'));
              if (member && item.role === 'editor' && group?.enabled === false) info.push(t('group') + ' · ' + t('paused'));
              element(node, 'span', info.join(' · '));
            }
            title.textContent += ' · ' + count;
            if (!count) element(results, 'p', t('empty'));
          }
        }
        search.oninput = render;
        render();
      }

      close.hidden = setup;
      if (!setup) dialog.addEventListener('access-expired', () => finish('expired'));
      close.onclick = () => dialog.close();
      dialog.addEventListener('cancel', event => { if (setup || pending) event.preventDefault(); });
      dialog.addEventListener('keydown', event => event.stopPropagation());
      dialog.addEventListener('close', () => {
        hideEmail?.();
        controls.replaceChildren();
        roster = null;
        dialog.remove();
        document.getElementById('more-menu-toggle').focus();
      });
      DtpI18n.apply(dialog);
      dialog.showModal();
      if (setup && permissions.migration) return migrationPage();
      if (setup) return setupPage();
      page('members');
      request('listMembers', {}, result => {
        if (!Number.isSafeInteger(result.revision) || !Array.isArray(result.members) || !Array.isArray(result.groups)) {
          return finish('unknown');
        }
        roster = result;
        list();
      });
    }
