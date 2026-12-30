const test = require('node:test');
const assert = require('node:assert/strict');
const { sample, fixture, measureServer, traffic } = require('../scripts/measure-rebuild');

test('discard warmup and use 13 observations with numeric median and worst', async () => {
  let n = 0;
  const results = await sample(() => ({ ms: n++ ? 14 - n : 999 }));
  assert.equal(n, 14);
  assert.deepEqual(results.ms, { median: 6, max: 12 });
  await assert.rejects(sample(() => ({ ms: null })));
  await assert.rejects(sample(() => ({ ms: NaN })));
  await assert.rejects(sample(() => ({ ms: -1 })));
  await assert.rejects(sample(i => i === 5 ? {} : { ms: 1 }));
});

test('RPC traffic counts UTF-8 bodies, repeated calls and no-argument requests', () => {
  assert.deepEqual(traffic([{ method: 'a' }, { method: 'a', payload: 'あ' }], { a: true }),
    { calls: 2, sent: 5, received: 8 });
  assert.throws(() => traffic([{ method: 'unknown' }], {}));
  assert.throws(() => traffic([{ method: 'missing' }], { missing: undefined }));
});

test('route groups cover all IDs once, 100 per group', () => {
  for (const count of [300, 1000, 2000]) {
    const { pins, groups } = fixture(count);
    assert.equal(new Set(pins.map(pin => pin.id)).size, count);
    assert.equal(groups.length, count / 100);
    assert.ok(groups.every(group => group.pinIds.length === 100));
    assert.deepEqual(groups.flatMap(group => group.pinIds), pins.map(pin => pin.id));
  }
});

test('measure actual GPX storage, readback and shared audio on fresh sheets', () => {
  const { save, read, view, shared } = measureServer();
  assert.equal(save.calls, 20);
  assert.equal(save.segmentWrites, 20);
  assert.equal(save.writes, 40);
  assert.equal(read.writes, 0);
  assert.equal(read.calls, 1);
  assert.ok(read.segmentReads >= 20);
  assert.equal(view.restores, 20);
  assert.equal(shared.calls, 1);
  assert.equal(shared.restores, 20);
  assert.equal(shared.writes, 0);
  assert.ok(shared.received > 4096);
});
