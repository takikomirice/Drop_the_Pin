const assert = require('node:assert/strict');
const test = require('node:test');
const { summarize, measureLookup } = require('../scripts/measure-shared-routes');

test('shared route samples retain raw order and exclude warmup from median and maximum', () => {
  const samples = [13, 5, 9, 1, 2, 8, 6, 7, 3, 12, 10, 4, 11];
  assert.deepEqual(summarize(samples), { samples, median: 7, max: 13 });
  assert.equal(samples[0], 13);
  assert.throws(() => summarize(samples.slice(1)));
  assert.throws(() => summarize([...samples.slice(1), NaN]));
});

test('benchmark includes a fresh aggregation in each timed list and map pair', () => {
  const calls = [];
  const context = {
    performance: { now() { calls.push('clock'); return calls.length; } },
    buildSharedRouteNumbers() { calls.push('build'); return new Map(); },
    getSharedRouteNumberDisplayForPin(id, numbers) {
      calls.push(numbers);
      return { number: 1, color: '#abcd12' };
    },
    window: { __productionShared: { state: {} } }
  };
  const run = require('node:vm').runInNewContext('(' + measureLookup + ')', context);
  const input = { pins: [{ id: 'p' }], groups: [{ color: '#abcd12' }] };
  run(input);
  assert.ok(calls[2] instanceof Map);
  assert.deepEqual(calls, ['clock', 'build', calls[2], calls[2], 'clock']);
  delete context.buildSharedRouteNumbers;
  calls.length = 0;
  run(input);
  assert.deepEqual(calls, ['clock', undefined, undefined, 'clock']);
  context.getSharedRouteNumberDisplayForPin = () => null;
  assert.throws(() => run(input), /mismatch/);
});
