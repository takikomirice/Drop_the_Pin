const vm = require('node:vm');

// Run isolated index functions with the same translator and dictionaries as the page.
function indexLanguage(language) {
  const DtpI18n = require('./shared-i18n-harness')('edit', language);

  // Static markup checks inspect the localized leaf text and accessible attributes.
  function markup(source) {
    const boundary = source.indexOf('<div id="topbar">');
    const end = source.indexOf('DtpI18n.apply();', boundary);
    const html = source.slice(boundary, end)
      .replace(/ data-i18n="([^"]+)">[^<]*/g, (_, id) => '>' + DtpI18n.t(id))
      .replace(/(aria-label|title|placeholder|alt)="[^"]*" data-i18n-\1="([^"]+)"/g,
        (_, attr, id) => attr + '="' + DtpI18n.t(id) + '"');
    return source.slice(0, boundary) + html + source.slice(end);
  }

  // Inspect literal message calls in static assertions only. VM tests always execute the original JS.
  function labelsIn(source) {
    return source.replace(/DtpI18n\.t\('([\w.]+)'\)/g, (_, id) => "'" + DtpI18n.t(id) + "'");
  }

  function inject(context = {}) {
    context.DtpI18n ??= DtpI18n;
    return context;
  }
  return {
    markup, labelsIn, DtpI18n,
    vm: {
      ...vm,
      runInNewContext: (code, context, options) => vm.runInNewContext(code, inject(context), options),
      createContext: context => vm.createContext(inject(context))
    }
  };
}

module.exports = { indexLanguage };
