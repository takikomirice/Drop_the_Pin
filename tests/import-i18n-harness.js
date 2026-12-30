const pageLanguage = require('./shared-i18n-harness');

module.exports = function importLanguage(language = 'ja') {
  return pageLanguage('edit', language);
};
