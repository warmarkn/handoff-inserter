import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  b45encode, b45decode, makeFrames, FrameCollector, randomCode, normalizeCode, codeOk, CODE_LENGTH,
  seal, open, WrongCode, changedEntries, mergeData, pruneStamps,
} from '../src/sync.js';

test('base45 round trip, RFC 9285 examples', () => {
  const t = new TextEncoder();
  assert.equal(b45encode(t.encode('AB')), 'BB8');
  assert.equal(b45encode(t.encode('Hello!!')), '%69 VD92EX0');
  assert.equal(b45encode(t.encode('ietf!')), 'QED8WEX0');
  for (let n = 0; n < 40; n++) {
    const b = Uint8Array.from({ length: n }, (_, i) => (i * 97 + n) & 0xff);
    assert.deepEqual(b45decode(b45encode(b)), b);
  }
  assert.throws(() => b45decode('abc'));
  assert.throws(() => b45decode('GGW'));
});

test('frames come back in any order, repeats and stray codes ignored', () => {
  const text = 'X'.repeat(1500) + 'END';
  const frames = makeFrames(text, 'AB12', 600);
  assert.equal(frames.length, 3);
  assert.match(frames[0], /^HX1\/AB12\/1\/3\//);
  const c = new FrameCollector();
  assert.equal(c.add('https://example.com'), false);
  assert.equal(c.add(frames[2]), true);
  assert.equal(c.add(frames[2]), false);
  assert.deepEqual(c.missing(), [1, 2]);
  c.add(frames[0]);
  assert.equal(c.done, false);
  c.add(frames[1]);
  assert.equal(c.done, true);
  assert.equal(c.text(), text);
  // A new send (different id) starts again.
  c.add(makeFrames('abc', 'ZZ99')[0]);
  assert.equal(c.id, 'ZZ99');
  assert.equal(c.text(), 'abc');
});

test('random code: right length and alphabet, typed loosely still matches', () => {
  for (let i = 0; i < 50; i++) {
    const c = randomCode();
    assert.equal(c.length, CODE_LENGTH);
    assert.ok(codeOk(c), c);
  }
  assert.equal(normalizeCode(' abcd-2345 '), 'ABCD2345');
  assert.ok(!codeOk('ABCD0345'));
});

test('seal and open: right code opens, wrong code is refused', async () => {
  const obj = { v: 1, ops: [{ kind: 'add', bed: 40, line: '12/21D Extubated.' }], ls: { 'handoff.seen': { 40: '12/21D' } } };
  const code = randomCode();
  const text = await seal(obj, code);
  assert.match(text, /^[0-9A-Z $%*+\-./:]+$/);
  assert.deepEqual(await open(text, code), obj);
  await assert.rejects(open(text, code === 'AAAAAAAA' ? 'BBBBBBBB' : 'AAAAAAAA'), WrongCode);
  // A big shift's worth of notes still fits in a few codes.
  const big = { ops: Array.from({ length: 80 }, (_, i) => ({ kind: 'add', bed: 31 + (i % 40), line: `12/21D Note ${i}: stable overnight, no acute events, continue plan.`, bedLine: `${31 + (i % 40)} Doe, J 70M SAH` })) };
  const frames = makeFrames(await seal(big, code), 'AAAA');
  assert.ok(frames.length <= 6, `${frames.length} codes`);
});

test('changed entries per bed, per reminder and whole values', () => {
  assert.deepEqual(changedEntries('handoff.seen', { 40: '12/21D', 41: '12/21D' }, { 40: '12/21D', 42: '12/21D' }), ['41', '42']);
  assert.deepEqual(changedEntries('handoff.reminders', [{ id: 'a', at: 1 }], [{ id: 'a', at: 2 }, { id: 'b' }]), ['a', 'b']);
  assert.deepEqual(changedEntries('handoff.round', [40, 41], [41, 40]), ['*']);
  assert.deepEqual(changedEntries('handoff.view', 'side1', 'side2'), []);
});

test('merge: newer change wins per bed, deletions carry over, old data fills gaps', () => {
  const mine = {
    'handoff.seen': { 40: '12/21D', 41: '12/21D', 45: '12/21D' },
    'handoff.exam': { 40: { who: 'x', exam: 'old exam' } },
    'handoff.reminders': [{ id: 'r1', bed: 40, text: 'call family', at: 5 }],
    'handoff.round': [40, 41],
    'handoff.extraBeds': [80],
  };
  const mineStamps = { 'handoff.seen|41': 100, 'handoff.exam|40': 100, 'handoff.round|*': 300 };
  const theirs = {
    'handoff.seen': { 40: '12/21D', 42: '12/21D' }, // 41 cleared there (later), 45 never stamped
    'handoff.exam': { 40: { who: 'x', exam: 'new exam' } },
    'handoff.reminders': [],
    'handoff.round': [41, 40],
    'handoff.extraBeds': [81],
  };
  const theirStamps = { 'handoff.seen|41': 200, 'handoff.seen|42': 150, 'handoff.exam|40': 200, 'handoff.reminders|r1': 50, 'handoff.round|*': 250 };
  const r = mergeData(mine, mineStamps, theirs, theirStamps);
  assert.deepEqual(r.values['handoff.seen'], { 40: '12/21D', 42: '12/21D', 45: '12/21D' });
  assert.equal(r.values['handoff.exam'][40].exam, 'new exam');
  // The reminder was deleted there at 50, but ours has no stamp (older): theirs is newer, so it goes.
  assert.deepEqual(r.values['handoff.reminders'], []);
  // Our rounding order is newer: kept.
  assert.equal(r.values['handoff.round'], undefined);
  assert.deepEqual(r.values['handoff.extraBeds'], [80, 81]);
  assert.equal(r.stamps['handoff.seen|41'], 200);
  assert.equal(r.stamps['handoff.round|*'], 300);
});

test('merge: ours newer is kept, nothing taken when equal', () => {
  const v = { 'handoff.seen': { 40: '12/21D' } };
  const r = mergeData(v, { 'handoff.seen|40': 500 }, { 'handoff.seen': {} }, { 'handoff.seen|40': 400 });
  assert.equal(r.changed, 0);
  assert.deepEqual(r.values, {});
  const same = mergeData(v, {}, v, {});
  assert.equal(same.changed, 0);
});

test('old stamps are pruned', () => {
  const now = 10 * 86400e3;
  assert.deepEqual(pruneStamps({ a: now - 1000, b: now - 5 * 86400e3 }, now), { a: now - 1000 });
});
