window.DtpI18n = (() => {
  const storageKey = 'dtp.language';
  const attributes = { i18nAlt: 'alt', i18nTitle: 'title', i18nPlaceholder: 'placeholder', i18nAriaLabel: 'aria-label' };
  const selector = '[data-i18n-live],[data-i18n-alt],[data-i18n],[data-i18n-title],[data-i18n-placeholder],[data-i18n-aria-label]';
  let en = {};
  let pack = null;
  let language = 'en';

  function init(bundle) {
    en = bundle.en;
    pack = bundle.pack;
    let saved;
    try {
      saved = window.localStorage.getItem(storageKey);
    } catch {
      // Storage may be blocked in an embedded page.
    }
    language = pack && saved === pack.language ? saved : 'en';
    apply();
  }

  function t(id, params = {}) {
    if (!Object.prototype.hasOwnProperty.call(en, id)) return id;
    const message = pack && language === pack.language && Object.prototype.hasOwnProperty.call(pack.messages, id)
      ? pack.messages[id] : en[id];
    const text = typeof message === 'string' ? message : Number(params.count) === 1 ? message.one : message.other;
    return text.replace(/\{([A-Za-z_]\w*)\}/g, (token, name) =>
      Object.prototype.hasOwnProperty.call(params, name) ? String(params[name]) : token);
  }

  // Only bind presentation work. Never rerun fetches, form setup or map rendering.
  const bindings = new WeakMap();

  function bind(element, render, property = 'text') {
    if (element.dataset) {
      element.dataset.i18nLive = '';
      if (!bindings.has(element)) bindings.set(element, new Map());
      bindings.get(element).set(property, render);
    }
    render();
  }

  function update(element) {
    const data = element.dataset;
    if (data.i18n && !element.childElementCount && data.i18n in en) element.textContent = t(data.i18n, data);
    for (const [key, attribute] of Object.entries(attributes)) {
      if (data[key] && data[key] in en) element.setAttribute(attribute, t(data[key]));
    }
    bindings.get(element)?.forEach(render => render());
  }

  function apply(root = document) {
    if (root === document) document.documentElement.lang = language;
    if (root.dataset) update(root);
    root.querySelectorAll?.(selector).forEach(update);
  }

  function setLanguage(code) {
    const previous = language;
    language = pack && code === pack.language ? code : 'en';
    try {
      window.localStorage.setItem(storageKey, language);
    } catch {
      // Keep the selection for this page even if it cannot be persisted.
    }
    if (previous === language) return;
    apply();
    if (typeof document.dispatchEvent === 'function') {
      document.dispatchEvent(new Event('dtp:languagechange'));
    }
  }

  return { init, t, apply, bind, setLanguage, get language() { return language; }, get pack() { return pack; } };
})();
