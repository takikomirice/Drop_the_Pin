const test = require('node:test');
const assert = require('node:assert/strict');

test('Playwright checks and visits the same local port as the harness', t => {
  const file = require.resolve('../playwright.config.js');
  const saved = process.env.DTP_BROWSER_PORT;
  t.after(() => {
    delete require.cache[file];
    if (saved === undefined) delete process.env.DTP_BROWSER_PORT;
    else process.env.DTP_BROWSER_PORT = saved;
  });
  for (const [value, port] of [['', 4173], ['4194', 4194]]) {
    process.env.DTP_BROWSER_PORT = value;
    delete require.cache[file];
    const config = require(file);
    assert.equal(config.webServer.reuseExistingServer, false);
    assert.equal(config.use.baseURL, 'http://127.0.0.1:' + port);
    assert.equal(config.webServer.url, config.use.baseURL + '/__health');
  }
});
