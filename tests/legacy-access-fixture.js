// For isolated RPC tests whose workbooks omit setup. Exercise the actual
// legacy read path, including the absence of formulas and member markers.
function legacyConfig(...rows) {
  const data = [['EDIT_KEY', 'synthetic'], ...rows];
  return {
    getLastRow: () => data.length + 1,
    getRange(...args) {
      require('node:assert/strict').deepEqual(args, [2, 1, data.length, 2]);
      return {
        getValues: () => data.map(row => row.slice()),
        getFormulas: () => data.map(() => ['', ''])
      };
    }
  };
}

const legacyServices = {
  PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
  SpreadsheetApp: { getActiveSpreadsheet: () => ({
    getSheetByName: name => name === 'config' ? legacyConfig() : null
  }) }
};

function mutationLocks() {
  let held = false;
  return { getScriptLock: () => ({
    tryLock() {
      if (held) throw new Error('nested script lock');
      held = true;
      return true;
    },
    releaseLock() {
      if (!held) throw new Error('unbalanced script lock');
      held = false;
    }
  }) };
}

module.exports = { legacyConfig, legacyServices, mutationLocks };
