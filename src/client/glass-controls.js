    (function setupDisplayControls() {
      const root = document.documentElement;
      const options = document.getElementById('glass-options');
      const fold = document.getElementById('glass-fold');
      const restore = document.getElementById('glass-restore');
      const pack = DtpI18n.pack;
      if (pack) document.getElementById('language-picker').hidden = false;
      // The toolbar is inert while a modal owns focus. Keep the same actions inside it.
      document.querySelectorAll('#upload-overlay .single-pin-header, #edit-overlay .single-pin-header').forEach(header => {
        const copy = options.cloneNode(true);
        copy.removeAttribute('id');
        copy.className = 'glass-form-options';
        copy.querySelectorAll('[id]').forEach(el => el.removeAttribute('id'));
        copy.querySelectorAll('.dtp-map-toggle, .dtp-map-retry, .dtp-basemap-status').forEach(el => el.remove());
        if (!pack) copy.querySelector('.language-picker').remove();
        const editor = header.closest('#edit-overlay');
        if (!editor) return header.appendChild(copy);
        const bar = document.createElement('div');
        bar.id = 'edit-display';
        const toggle = fold.cloneNode(true);
        toggle.id = 'edit-fold';
        copy.id = 'edit-options';
        toggle.setAttribute('aria-controls',copy.id);
        function display(open) {
          copy.hidden = !open;
          toggle.setAttribute('aria-expanded',String(open));
          name(toggle,open ? 'common.display.collapse' : 'common.display.expand');
        }
        display(true);
        toggle.onclick = () => {
          display(copy.hidden);
          if (!copy.hidden) copy.querySelector('button').focus({preventScroll:true});
        };
        bar.append(copy,toggle);
        editor.append(bar);
        header.querySelector('#edit-brand').prepend(document.querySelector('.topbar-title svg').cloneNode(true));
      });
      if (pack) document.querySelectorAll('.language-picker').forEach(picker => {
        DtpI18n.bind(picker, () => {
          const english = DtpI18n.language === 'en';
          picker.value = DtpI18n.language;
          picker.querySelector('span').textContent = picker.value.split('-')[0].toUpperCase();
          picker.title = DtpI18n.t('common.map.cycleLanguage', {
            current: english ? 'English' : pack.label, next: english ? pack.label : 'English'
          });
          picker.setAttribute('aria-label', picker.title);
        });
        picker.addEventListener('click', () => {
          DtpI18n.setLanguage(DtpI18n.language === 'en' ? pack.language : 'en');
          picker.focus({preventScroll:true});
        });
      });

      function name(button, id) {
        button.dataset.i18nTitle = button.dataset.i18nAriaLabel = id;
        button.title = DtpI18n.t(id);
        button.setAttribute('aria-label', button.title);
      }
      function showOptions(open) {
        options.hidden = !open;
        fold.setAttribute('aria-expanded', String(open));
        name(fold, open ? 'common.display.collapse' : 'common.display.expand');
      }
      showOptions(true);
      fold.addEventListener('click', () => {
        showOptions(options.hidden);
        if (!options.hidden) options.querySelector('button:not([hidden])').focus({preventScroll:true});
      });

      const scheme = window.matchMedia('(prefers-color-scheme: dark)');
      const next = {system:'light', light:'dark', dark:'system'};
      let mode = 'system';
      try {
        const saved = localStorage.getItem('dtp-theme');
        if (saved === 'light' || saved === 'dark') mode = saved;
      } catch { /* Storage may be blocked by the embedding page. */ }
      function setTheme() {
        root.dataset.theme = mode === 'system' ? (scheme.matches ? 'dark' : 'light') : mode;
        root.dataset.appearance = mode;
        const id = {system:'common.display.system', light:'common.display.light', dark:'common.display.dark'}[mode];
        document.querySelectorAll('.glass-theme').forEach(button => name(button, id));
      }
      setTheme();
      const follow = () => { if (mode === 'system') setTheme(); };
      if (scheme.addEventListener) scheme.addEventListener('change', follow);
      else scheme.addListener?.(follow);
      document.querySelectorAll('.glass-theme').forEach(button => button.addEventListener('click', () => {
        mode = next[mode];
        try { localStorage.setItem('dtp-theme', mode); } catch { /* Session only. */ }
        setTheme();
      }));

      let expanded = false;
      let changing = false;
      function renderScreen() {
        const active = expanded || document.fullscreenElement === root;
        document.body.classList.toggle('glass-wide', active);
        restore.hidden = !active;
        document.querySelectorAll('.glass-full').forEach(button => {
          button.setAttribute('aria-pressed', String(active));
          name(button, active ? 'common.display.exit' : 'common.display.fullscreen');
        });
        document.dispatchEvent(new Event('dtp:displaychange'));
      }
      async function toggleScreen() {
        if (changing) return;
        changing = true;
        try {
          if (expanded) expanded = false;
          else if (document.fullscreenElement === root) await document.exitFullscreen();
          else await root.requestFullscreen();
        } catch {
          // A denied or unsupported request still leaves a reversible in-app view.
          expanded = !document.fullscreenElement;
        } finally {
          changing = false;
          renderScreen();
        }
      }
      renderScreen();
      document.addEventListener('fullscreenchange', renderScreen);
      document.querySelectorAll('.glass-full').forEach(button => button.addEventListener('click', toggleScreen));
      function restoreScreen() {
        const bar = document.querySelector('#edit-overlay.open #edit-display, #upload-overlay.open .glass-form-options')
          || document.getElementById('glass-controls');
        const button = bar.querySelector('.glass-full');
        toggleScreen();
        (button.closest('[hidden]') ? bar.querySelector('[aria-expanded]') : button).focus({preventScroll:true});
      }
      restore.addEventListener('click', restoreScreen);
      function handleDisplayKey(event) {
        if (event.key !== 'Escape' || event.isComposing) return;
        if (document.querySelector('.sheet-overlay.open:not(#edit-overlay,#upload-overlay),#photo-viewer.open,#shared-photo-viewer.open')) return;
        const controls = event.target.closest('#glass-controls,#edit-display');
        if (expanded || document.fullscreenElement === root) {
          restoreScreen();
        } else if (controls?.id === 'edit-display' && !controls.querySelector('#edit-options').hidden) {
          const button = controls.querySelector('#edit-fold');
          button.click();
          button.focus({preventScroll:true});
        } else if (controls?.id === 'glass-controls' && !options.hidden) {
          showOptions(false);
          fold.focus();
        } else return;
        event.preventDefault();
        event.stopImmediatePropagation();
      }
      // Handle layout before the player capture listener and the editor's dialog handler.
      window.addEventListener('keydown', handleDisplayKey, true);
    })();
