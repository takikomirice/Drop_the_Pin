const { defineConfig, devices } = require('@playwright/test');
const port = Number(process.env.DTP_BROWSER_PORT || 4173);
const baseURL = 'http://127.0.0.1:' + port;

module.exports = defineConfig({
  testDir: './tests/browser',
  timeout: 60_000,
  fullyParallel: false,
  workers: 1,
  reporter: 'line',
  webServer: {
    command: 'node tests/browser/harness-server.js',
    url: baseURL + '/__health',
    reuseExistingServer: false,
    timeout: 30_000
  },
  use: {
    baseURL,
    trace: 'retain-on-failure',
    screenshot: 'only-on-failure'
  },
  projects: [
    {
      name: 'chromium',
      use: { ...devices['Desktop Chrome'], browserName: 'chromium' }
    }
  ]
});
