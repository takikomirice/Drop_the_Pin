const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const read = name => fs.readFileSync(path.resolve(__dirname, '..', name), 'utf8');
const serverCode = new vm.Script(read('Code.js'));
const pack = new vm.Script(read('Ja.js'));
const client = new vm.Script(read('src/client/i18n.js'));
const bundles = new Map();

module.exports = function pageLanguage(scope = 'shared', language = 'ja') {
  const key = scope + (language === 'none' ? '-english-only' : '-with-pack');
  if (!bundles.has(key)) {
    const server = vm.createContext({});
    serverCode.runInContext(server);
    if (language !== 'none') pack.runInContext(server);
    bundles.set(key, server.getI18nJson_(scope));
  }
  const window = {};
  const document = Object.assign(new EventTarget(), { documentElement: {}, querySelectorAll: () => [] });
  client.runInNewContext({ window, document, Event, CustomEvent });
  window.DtpI18n.init(JSON.parse(bundles.get(key)));
  window.DtpI18n.setLanguage(language);
  return window.DtpI18n;
};
