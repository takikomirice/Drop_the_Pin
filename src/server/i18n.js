// The builder also runs these checks on the source dictionaries.
function dtpVariables_(id, message) {
  function signature(text) {
    if (typeof text !== 'string' || !text.trim()) throw new Error('Invalid i18n text: ' + id);
    const variable = /\{[A-Za-z_]\w*\}/g;
    if (/[{}]/.test(text.replace(variable, ''))) throw new Error('Invalid i18n variable: ' + id);
    return (text.match(variable) || []).sort().join('');
  }
  if (typeof message === 'string') return signature(message);
  if (!message || typeof message !== 'object' || Array.isArray(message)
      || Object.keys(message).length !== 2 || !Object.prototype.hasOwnProperty.call(message, 'one')
      || !Object.prototype.hasOwnProperty.call(message, 'other')) {
    throw new Error('Invalid i18n plural: ' + id);
  }
  const variables = signature(message.one);
  if (!variables.includes('{count}') || variables !== signature(message.other)) {
    throw new Error('Inconsistent i18n plural variables: ' + id);
  }
  return variables;
}

function dtpMessageTable_(rows, english) {
  if (!Array.isArray(rows)) throw new Error('Expected an i18n entry list');
  const table = Object.create(null);
  for (const row of rows) {
    if (!Array.isArray(row) || row.length !== 2) throw new Error('Invalid i18n entry');
    const [id, message] = row;
    if (typeof id !== 'string' || !/^[A-Za-z][\w-]*(?:\.[A-Za-z][\w-]*)*$/.test(id)) {
      throw new Error('Invalid i18n ID');
    }
    if (id in table) throw new Error('Duplicate i18n ID: ' + id);
    const variables = dtpVariables_(id, message);
    if (english) {
      if (!Object.prototype.hasOwnProperty.call(english, id)) throw new Error('Unknown i18n ID: ' + id);
      if (variables !== dtpVariables_(id, english[id])) throw new Error('Different i18n variables: ' + id);
    }
    table[id] = message;
  }
  return table;
}

// Apps Script globals live for one execution. Validate the optional pack only once.
let dtpPack_;
function getLanguagePack_() {
  if (dtpPack_ !== undefined) return dtpPack_;
  dtpPack_ = null;
  try {
    if (typeof dtpLanguagePack_ !== 'function') return null;
    const pack = dtpLanguagePack_();
    if (!pack || typeof pack !== 'object' || Array.isArray(pack)) return null;
    const { language, label, messages } = pack;
    if (typeof language !== 'string' || !/^[a-z]{2,3}(?:-[A-Za-z0-9]{2,8})*$/.test(language)
        || language === 'en' || typeof label !== 'string' || !label.trim()) return null;
    const table = dtpMessageTable_(messages, DTP_ENGLISH_);
    if (messages.length) dtpPack_ = { language, label, messages: table };
  } catch (error) {
    // A missing or malformed optional pack must never prevent English startup.
    return null;
  }
  return dtpPack_;
}

function getMessages_(scope, language) {
  const groups = scope === 'edit' ? ['common', 'view', 'edit', 'import']
    : scope === 'view' ? ['common', 'view']
    : scope === 'shared' ? ['common', 'shared'] : null;
  if (!groups) throw new Error('Invalid i18n scope');
  const pack = language && language !== 'en' ? getLanguagePack_() : null;
  const messages = Object.create(null);
  for (const group of groups) {
    for (const id of DTP_MESSAGE_IDS_[group]) {
      messages[id] = pack && language === pack.language && pack.messages[id] || DTP_ENGLISH_[id];
    }
  }
  return messages;
}

// Safe for direct insertion as a JSON expression in a template script.
function getI18nJson_(scope) {
  const en = getMessages_(scope, 'en');
  const pack = getLanguagePack_();
  const bundle = { en, pack: null };
  if (pack) {
    const messages = Object.create(null);
    for (const id of Object.keys(en)) {
      if (id in pack.messages) messages[id] = pack.messages[id];
    }
    bundle.pack = { language: pack.language, label: pack.label, messages };
  }
  return JSON.stringify(bundle).replace(/[<>&\u2028\u2029]/g,
    character => '\\u' + character.charCodeAt(0).toString(16).padStart(4, '0'));
}

function translate_(id, params = {}, language = 'en') {
  if (!Object.prototype.hasOwnProperty.call(DTP_ENGLISH_, id)) return id;
  const pack = language === 'en' ? null : getLanguagePack_();
  const message = pack && language === pack.language && pack.messages[id] || DTP_ENGLISH_[id];
  const text = typeof message === 'string' ? message : Number(params.count) === 1 ? message.one : message.other;
  return text.replace(/\{([A-Za-z_]\w*)\}/g, (token, name) =>
    Object.prototype.hasOwnProperty.call(params, name) ? String(params[name]) : token);
}

// Web callers localize stable codes at display time. Keep a safe English
// fallback for older clients, independent of the spreadsheet user's settings.
function serverFailure_(code, params) {
  return { ok: false, errorCode: code, error: translate_('server.error.' + code, params) };
}
