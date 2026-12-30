// Run after build:app. Use the same script on both distributions, with DTP_BROWSER_PORT set to a free port.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { once } = require('node:events');

function summarize(samples) {
  assert.equal(samples.length, 13);
  assert.ok(samples.every(value => Number.isFinite(value) && value >= 0));
  const sorted = samples.slice().sort((a, b) => a - b);
  return { samples, median: sorted[6], max: sorted[12] };
}

// Runs in Chromium. Mirror renderSharedPins followed by renderSharedMap, excluding DOM and Leaflet.
function measureLookup({ pins, groups }) {
  const { state } = window.__productionShared;
  state.pins = pins;
  state.routeGroups = groups;
  const start = performance.now();
  const numbers = typeof buildSharedRouteNumbers === 'function' ? buildSharedRouteNumbers() : undefined;
  const list = pins.map(pin => getSharedRouteNumberDisplayForPin(pin.id, numbers));
  const map = pins.map(pin => getSharedRouteNumberDisplayForPin(pin.id, numbers));
  const ms = performance.now() - start;
  for (const values of [list, map]) {
    if (!values.every((v, i) => v?.number === i % 100 + 1 && v.color === groups[Math.floor(i / 100)].color)) {
      throw new Error('Shared route numbering mismatch');
    }
  }
  return ms;
}

async function main() {
  const { chromium } = require('@playwright/test');
  const { fixture } = require('./measure-rebuild');
  // As in measure-rebuild, use the local harness without starting its default listener.
  const file = require.resolve('../tests/browser/harness-server');
  const source = fs.readFileSync(file, 'utf8').split('server.listen(');
  assert.equal(source.length, 2);
  const server = vm.compileFunction(source[0] + '\nreturn server;', ['require', '__dirname', 'process'])(
    require, path.dirname(file), { env: { DTP_BROWSER_PORT: '0' } });
  server.listen(Number(process.env.DTP_BROWSER_PORT || 0), '127.0.0.1');
  await once(server, 'listening');
  const origin = 'http://127.0.0.1:' + server.address().port;
  let browser;
  try {
    browser = await chromium.launch({ args: ['--disable-background-networking', '--host-resolver-rules=MAP * ~NOTFOUND, EXCLUDE 127.0.0.1'] });
    const page = await browser.newPage({ serviceWorkers: 'block' });
    await page.route('**/*', route => new URL(route.request().url()).origin === origin ? route.continue() : route.abort());
    await page.goto(origin + '/map-shared');
    const html = fs.readFileSync(path.join(__dirname, '../shared.html'), 'utf8').replaceAll('\r\n', '\n');
    const report = {
      chromium: browser.version(), node: process.version, sharedBytesLF: Buffer.byteLength(html),
      aggregated: await page.evaluate(() => typeof buildSharedRouteNumbers === 'function'),
      warmups: 1, pinsPerRoute: 100, passes: 2, milliseconds: {}
    };
    for (const count of [300, 1000, 2000]) {
      const input = fixture(count);
      for (const group of input.groups) group.routeId = group.id;
      await page.evaluate(measureLookup, input);
      const samples = [];
      for (let i = 0; i < 13; i++) samples.push(await page.evaluate(measureLookup, input));
      report.milliseconds[count] = summarize(samples);
    }
    console.log(JSON.stringify(report, null, 2));
  } finally {
    server.close();
    await browser?.close();
  }
}

module.exports = { summarize, measureLookup };
if (require.main === module) main().catch(error => { console.error(error); process.exitCode = 1; });
