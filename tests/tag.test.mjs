import { test } from 'node:test';
import assert from 'node:assert/strict';
import { makeTag, formatTag, fromISODate, toISODate, liveMarkTags, saveExam } from '../src/tag.js';

const at = (y, mo, d, h, mi = 0) => new Date(y, mo - 1, d, h, mi);

test('day shift boundaries', () => {
  assert.equal(makeTag(at(2026, 10, 16, 6, 0)), '10/16D');
  assert.equal(makeTag(at(2026, 10, 16, 17, 59)), '10/16D');
});

test('night shift boundaries', () => {
  assert.equal(makeTag(at(2026, 10, 16, 18, 0)), '10/16N');
  assert.equal(makeTag(at(2026, 10, 16, 23, 59)), '10/16N');
  assert.equal(makeTag(at(2026, 10, 17, 0, 0)), '10/16N');
  assert.equal(makeTag(at(2026, 10, 17, 5, 59)), '10/16N');
});

test('month and year rollover after midnight', () => {
  assert.equal(makeTag(at(2026, 11, 1, 3)), '10/31N');
  assert.equal(makeTag(at(2027, 1, 1, 3)), '12/31N');
  assert.equal(makeTag(at(2028, 3, 1, 3)), '2/29N');
});

test('no leading zeros', () => {
  assert.equal(makeTag(at(2026, 3, 6, 9)), '3/6D');
  assert.equal(formatTag(fromISODate('2026-01-05'), 'N'), '1/5N');
});

test('ISO date round trip', () => {
  assert.equal(toISODate(fromISODate('2026-02-09')), '2026-02-09');
});

test('previous shift', async () => {
  const { prevShift } = await import('../src/tag.js');
  const tagOf = (s) => formatTag(s.date, s.letter);
  assert.equal(tagOf(prevShift({ date: fromISODate('2026-10-16'), letter: 'D' })), '10/15N');
  assert.equal(tagOf(prevShift({ date: fromISODate('2026-10-16'), letter: 'N' })), '10/16D');
  assert.equal(tagOf(prevShift({ date: fromISODate('2026-03-01'), letter: 'D' })), '2/28N');
  assert.equal(tagOf(prevShift({ date: fromISODate('2027-01-01'), letter: 'D' })), '12/31N');
});

test('recent lines: tagged lines and their untagged continuations, not the summary', async () => {
  const { recentLines, lineTag } = await import('../src/tag.js');
  assert.equal(lineTag('10/16D Extubated.'), '10/16D');
  assert.equal(lineTag('10/16N: febrile'), '10/16N');
  assert.equal(lineTag('10/16 mg'), null);
  assert.equal(lineTag('40 mg IV'), null);
  const lines = ['Summary: 60M septic shock', '10/14D old', 'old more', '10/15N fever', 'cultures sent', '10/16D on RA', 'plan']
    .map((text) => ({ text }));
  assert.deepEqual(recentLines(lines, ['10/16D', '10/15N']).map((l) => l.text), ['10/15N fever', 'cultures sent', '10/16D on RA', 'plan']);
  assert.deepEqual(recentLines(lines, ['10/20D']), []);
});

test('marks stay live for 6 hours after their shift ends', () => {
  assert.deepEqual(liveMarkTags(at(2026, 12, 13, 17, 59)), ['12/13D']);
  assert.deepEqual(liveMarkTags(at(2026, 12, 13, 12, 0)), ['12/13D']);
  // Day shift ends 18:00: its marks last until midnight.
  assert.deepEqual(liveMarkTags(at(2026, 12, 13, 18, 0)), ['12/13N', '12/13D']);
  assert.deepEqual(liveMarkTags(at(2026, 12, 13, 23, 59)), ['12/13N', '12/13D']);
  assert.deepEqual(liveMarkTags(at(2026, 12, 14, 0, 0)), ['12/13N']);
  // Night shift ends 06:00: its marks last until noon.
  assert.deepEqual(liveMarkTags(at(2026, 12, 14, 6, 0)), ['12/14D', '12/13N']);
  assert.deepEqual(liveMarkTags(at(2026, 12, 14, 11, 59)), ['12/14D', '12/13N']);
  assert.deepEqual(liveMarkTags(at(2027, 1, 1, 7)), ['1/1D', '12/31N']);
});

test('imagingLines picks CT / MRI / MRA sentences with the tag of their entry', async () => {
  const { imagingLines } = await import('../src/tag.js');
  const lines = [
    'HPI: 60M fall, CT head 12/18 with small SDH. Admitted to NSICU.',
    '12/19D Stable. MRI brain: no new infarct; EEG negative.',
    'Plan repeat CTA tomorrow.',
    '12/20N Extubated. Octreotide started. // Mra neck pending',
    '12/21D No imaging today.',
  ].map((text) => ({ text }));
  assert.deepEqual(imagingLines(lines), [
    { tag: null, text: 'HPI: 60M fall, CT head 12/18 with small SDH.' },
    { tag: '12/19D', text: 'MRI brain: no new infarct;' },
    { tag: '12/19D', text: 'Plan repeat CTA tomorrow.' },
    { tag: '12/20N', text: 'Mra neck pending' },
  ]);
});

test('saveExam keeps one earlier exam per shift, newest first', () => {
  let e = { ...saveExam(null, 'GCS 14', at(2026, 12, 19, 9)) };
  assert.deepEqual(e.examHist, []);
  e = { ...e, ...saveExam(e, 'GCS 14, drift L', at(2026, 12, 19, 15)) }; // same day shift: correction
  assert.equal(e.exam, 'GCS 14, drift L');
  assert.deepEqual(e.examHist, []);
  e = { ...e, ...saveExam(e, 'GCS 15', at(2026, 12, 20, 2)) }; // night shift of 12/19
  assert.deepEqual(e.examHist, [{ at: at(2026, 12, 19, 15).getTime(), exam: 'GCS 14, drift L' }]);
  e = { ...e, ...saveExam(e, 'GCS 15, no drift', at(2026, 12, 20, 9)) };
  assert.deepEqual(e.examHist.map((h) => h.exam), ['GCS 15', 'GCS 14, drift L']);
  e = { ...e, ...saveExam(e, '', at(2026, 12, 21, 9)) }; // cleared next day: old one still kept
  assert.equal(e.exam, '');
  assert.equal(e.examAt, null);
  assert.equal(e.examHist.length, 3);
});
