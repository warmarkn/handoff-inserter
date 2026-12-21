import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFile, writeFile, mkdir } from 'node:fs/promises';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import {
  openDocx, buildDocx, detectBeds, anchorFor, insertEntry, removeEntry, paraText,
  blockLines, replaceEntry, revertReplace, deleteEntry, restoreEntry, parseDocxPayload, removeBed, resolveOp, insertBed,
  dischargeBed, restoreBed, docModified, moveBed, unmoveBed,
  parseProblem, problemLines, problemText, insertProblem, editEntry,
} from '../src/core.js';

const env = { DOMParser, XMLSerializer };
// On Windows "python3" is usually the Microsoft Store stub; PYTHON overrides either default.
const PY = process.env.PYTHON || (process.platform === 'win32' ? 'python' : 'python3');
const FIXTURE = new URL('../fixtures/synthetic-handoff.docx', import.meta.url);
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

async function load() {
  return openDocx(JSZip, await readFile(FIXTURE), env);
}

test('detects beds, ignores stray numbers, reports missing', async () => {
  const { doc } = await load();
  const scan = detectBeds(doc);
  const beds = scan.beds.map((b) => b.bed);
  const expected = [];
  for (let n = 31; n <= 72; n++) if (n !== 44) expected.push(n);
  assert.deepEqual(beds, expected);
  assert.deepEqual(scan.missing, [44]);
  // Bed 40 is the real bold line, not "40 mg" inside bed 35.
  assert.match(paraText(scan.beds.find((b) => b.bed === 40).para), /^40 \w+, Test/);
  // Tie case: bed 38 is the real line, not "38 hr NPO".
  assert.match(paraText(scan.beds.find((b) => b.bed === 38).para), /^38 \w+, Test/);
});

test('beds 32, 33, 35, 49, 51, 55, 65, 67, 69 and 71 do not exist on the unit, so they are never reported missing', async () => {
  const { doc } = await load();
  for (const n of [32, 33, 35, 49, 51, 55, 65, 67, 69, 71]) {
    const p = detectBeds(doc).beds.find((b) => b.bed === n).para;
    p.parentNode.removeChild(p);
  }
  const scan = detectBeds(doc);
  assert.ok(!scan.beds.some((b) => [32, 33, 35, 49, 51, 55, 65, 67, 69, 71].includes(b.bed)));
  assert.deepEqual(scan.missing, [44]);
});

// Puts `prefix` in front of the first text of a paragraph, as when someone types it in Word.
function prefixPara(p, prefix) {
  const t = p.getElementsByTagNameNS(W, 't')[0];
  t.textContent = prefix + t.textContent;
}

test('a bed line with a word typed before the number ("NEW 45") is still found', async () => {
  const { doc } = await load();
  let scan = detectBeds(doc);
  prefixPara(scan.beds.find((b) => b.bed === 45).para, 'NEW ');
  prefixPara(scan.beds.find((b) => b.bed === 50).para, '*NEW* ');
  prefixPara(scan.beds.find((b) => b.bed === 61).para, 'New admit: ');
  prefixPara(scan.beds.find((b) => b.bed === 31).para, 'NEW');
  scan = detectBeds(doc);
  assert.deepEqual(scan.missing, [44]);
  assert.match(paraText(scan.beds.find((b) => b.bed === 45).para), /^NEW 45 /);
  assert.match(paraText(scan.beds.find((b) => b.bed === 50).para), /^\*NEW\* 50 /);
  assert.match(paraText(scan.beds.find((b) => b.bed === 61).para), /^New admit: 61 /);
  assert.match(paraText(scan.beds.find((b) => b.bed === 31).para), /^NEW31 /);
  // Blocks still end at the next bed line, so lines go to the right patient.
  assert.equal(scan.beds.find((b) => b.bed === 45).end, scan.beds.find((b) => b.bed === 46).index);
});

test('note lines like "BP 40 ..." or "Hgb 44 ..." are never read as bed lines', async () => {
  const { doc } = await load();
  const scan0 = detectBeds(doc);
  prefixPara(blockLines(scan0, 39)[0].para, 'BP 40 ');
  // Bed 44 has no line in the fixture; a lab value in bed 43's notes must not become it.
  prefixPara(blockLines(scan0, 43)[0].para, 'Hgb 44 ');
  const scan = detectBeds(doc);
  assert.match(paraText(scan.beds.find((b) => b.bed === 40).para), /^40 \w+, Test/);
  assert.deepEqual(scan.beds.map((b) => b.bed), scan0.beds.map((b) => b.bed));
  assert.deepEqual(scan.missing, [44]);
});

test('anchor skips trailing blanks; falls back to bed line when no body', async () => {
  const { doc } = await load();
  const scan = detectBeds(doc);
  assert.equal(anchorFor(scan, 33).text, 'HPI: fake history for bed 33.');
  assert.equal(anchorFor(scan, 35).text, '40 mg IV furosemide BID');
  assert.equal(anchorFor(scan, 41).text, 'Plan item two');
  assert.ok(anchorFor(scan, 47).isBedLine);
  assert.ok(anchorFor(scan, 72).isBedLine);
  assert.match(anchorFor(scan, 60).text, /text box/);
  assert.match(anchorFor(scan, 52).text, /table/);
});

test('insert places text after anchor, copies formatting, stacks in order', async () => {
  const { doc } = await load();
  let scan = detectBeds(doc);
  const a = insertEntry(doc, scan, 33, '10/16D First.');
  scan = detectBeds(doc);
  const b = insertEntry(doc, scan, 33, '10/16D Second.');
  scan = detectBeds(doc);

  const anchor = anchorFor(scan, 33);
  assert.equal(anchor.para, b);
  assert.equal(paraText(a.previousSibling), 'HPI: fake history for bed 33.');
  assert.equal(a.nextSibling, b);

  // Bed list unchanged by insertion.
  assert.equal(scan.beds.length, 41);

  // Copied indent and font size from the body paragraph.
  const ser = new XMLSerializer().serializeToString(a);
  assert.match(ser, /w:ind w:left="360"/);
  assert.match(ser, /w:sz w:val="20"/);
  assert.match(ser, /xml:space="preserve"/);

  // Bulleted body keeps its list style.
  const c = insertEntry(doc, detectBeds(doc), 41, '10/16D Bullet.');
  assert.match(new XMLSerializer().serializeToString(c), /ListBullet/);

  // Bed-line fallback copies bold.
  const d = insertEntry(doc, detectBeds(doc), 47, '10/16D No body.');
  assert.match(new XMLSerializer().serializeToString(d), /<w:b\/>/);
});

test('insert inside table cell and text box stays in that container', async () => {
  const { doc } = await load();
  const t = insertEntry(doc, detectBeds(doc), 52, '10/16D Table entry.');
  assert.equal(t.parentNode.localName, 'tc');
  const x = insertEntry(doc, detectBeds(doc), 60, '10/16D Box entry.');
  assert.equal(x.parentNode.localName, 'txbxContent');
});

test('last bed appends before body sectPr, never copies sectPr', async () => {
  const { doc } = await load();
  const p = insertEntry(doc, detectBeds(doc), 72, '10/16N Last.');
  assert.equal(p.nextSibling.localName, 'sectPr');
  assert.equal(p.getElementsByTagNameNS(W, 'sectPr').length, 0);
});

test('multi-line text becomes line breaks', async () => {
  const { doc } = await load();
  const p = insertEntry(doc, detectBeds(doc), 31, '10/16D a\nb');
  assert.equal(paraText(p), '10/16D a\nb');
});

test('undo removes the inserted paragraph', async () => {
  const { doc } = await load();
  const before = detectBeds(doc).paras.length;
  const p = insertEntry(doc, detectBeds(doc), 45, '10/16D x');
  removeEntry(p);
  assert.equal(detectBeds(doc).paras.length, before);
});

test('mc:Fallback text box copies are not double counted', () => {
  const xml = `<w:document xmlns:w="${W}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><w:body>
    <w:p><w:r><w:t>31 Bed</w:t></w:r></w:p>
    <w:p><w:r><mc:AlternateContent>
      <mc:Choice Requires="wps"><w:txbxContent><w:p><w:r><w:t>32 Boxed</w:t></w:r></w:p></w:txbxContent></mc:Choice>
      <mc:Fallback><w:txbxContent><w:p><w:r><w:t>32 Boxed</w:t></w:r></w:p></w:txbxContent></mc:Fallback>
    </mc:AlternateContent></w:r></w:p>
    <w:p><w:r><w:t>33 Bed</w:t></w:r></w:p>
  </w:body></w:document>`;
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const scan = detectBeds(doc);
  assert.deepEqual(scan.beds.map((b) => b.bed), [31, 32, 33]);
  assert.equal(scan.paras.length, 4);
});

test('round trip: exported docx opens in python-docx with entries in place', async () => {
  const { zip, doc } = await load();
  insertEntry(doc, detectBeds(doc), 33, '10/16D Round trip 33.');
  insertEntry(doc, detectBeds(doc), 72, '10/16N Round trip 72.');
  const buf = await buildDocx(zip, doc, env, 'nodebuffer');
  const outDir = new URL('../fixtures/out/', import.meta.url);
  await mkdir(outDir, { recursive: true });
  const out = new URL('roundtrip.docx', outDir);
  await writeFile(out, buf);
  const py = `
import sys, docx
d = docx.Document(sys.argv[1])
t = [p.text for p in d.paragraphs]
i = t.index('10/16D Round trip 33.')
assert t[i-1] == 'HPI: fake history for bed 33.', t[i-1]
assert t[-1] == '10/16N Round trip 72.', t[-1]
assert t[-2].startswith('72 '), t[-2]
print('ok')`;
  const res = execFileSync(PY, ['-c', py, fileURLToPath(out)]).toString().trim();
  assert.equal(res, 'ok');
});

test('blockLines lists every non-empty body line of the block, bed line excluded', async () => {
  const { doc } = await load();
  const scan = detectBeds(doc);
  const lines = blockLines(scan, 41);
  assert.ok(lines.length >= 2);
  assert.equal(lines.at(-1).text, 'Plan item two');
  assert.ok(lines.every((l) => l.text.trim() && scan.paras[l.index] === l.para));
  assert.ok(!lines.some((l) => /^41 /.test(l.text)));
  assert.deepEqual(blockLines(scan, 47), []);
  assert.match(blockLines(scan, 52).at(-1).text, /table/);
});

test('replaceEntry swaps text in place, keeps formatting, and reverts exactly', async () => {
  const { doc } = await load();
  const a = insertEntry(doc, detectBeds(doc), 33, '10/16D Before.');
  const before = new XMLSerializer().serializeToString(doc);
  const rec = replaceEntry(doc, a, '10/16D After,\ntwo lines.');
  const scan = detectBeds(doc);
  assert.equal(anchorFor(scan, 33).para, rec.node);
  assert.equal(paraText(rec.node), '10/16D After,\ntwo lines.');
  assert.equal(paraText(rec.node.previousSibling), 'HPI: fake history for bed 33.');
  assert.match(new XMLSerializer().serializeToString(rec.node), /w:ind w:left="360"/);
  revertReplace(rec);
  assert.equal(new XMLSerializer().serializeToString(doc), before);
});

test('deleteEntry removes a line and restoreEntry puts it back in place', async () => {
  const { doc } = await load();
  insertEntry(doc, detectBeds(doc), 52, '10/16D One.');
  const two = insertEntry(doc, detectBeds(doc), 52, '10/16D Two.');
  const one = two.previousSibling;
  const before = new XMLSerializer().serializeToString(doc);
  const rec = deleteEntry(one);
  assert.equal(blockLines(detectBeds(doc), 52).at(-1).text, '10/16D Two.');
  assert.ok(!blockLines(detectBeds(doc), 52).some((l) => l.text === '10/16D One.'));
  restoreEntry(rec);
  assert.equal(new XMLSerializer().serializeToString(doc), before);
});

test('clipboard payload from the Send to Handoff shortcut', async () => {
  const bytes = await readFile(FIXTURE);
  const b64 = bytes.toString('base64');
  // Name line, then base64 wrapped at 76 like Shortcuts' "Every 76 Characters" option.
  const wrapped = b64.match(/.{1,76}/g).join('\r\n');
  const a = parseDocxPayload(`Handoff 12-9N\n${wrapped}\n`);
  assert.equal(a.name, 'Handoff 12-9N.docx');
  assert.deepEqual(Buffer.from(a.bytes), bytes);
  const { doc } = await openDocx(JSZip, a.bytes, env);
  assert.ok(detectBeds(doc).beds.length > 0);
  // No name line, name already has .docx, no line breaks.
  assert.equal(parseDocxPayload(b64).name, 'Handoff.docx');
  assert.equal(parseDocxPayload(`Unit 7.docx\n${b64}`).name, 'Unit 7.docx');
  // Name and base64 on one line (Text action without a line break), and a trailing space.
  const one = parseDocxPayload(`Handoff 12-9N ${b64} `);
  assert.equal(one.name, 'Handoff 12-9N.docx');
  assert.deepEqual(Buffer.from(one.bytes), bytes);
  // Each wrong shortcut gets an error that says what is on the clipboard instead.
  assert.throws(() => parseDocxPayload(''), /clipboard is empty/);
  assert.throws(() => parseDocxPayload('   \n'), /clipboard is empty/);
  assert.throws(() => parseDocxPayload('just some copied text'), /ordinary text \(21 characters\)/);
  assert.throws(() => parseDocxPayload('https://onedrive.live.com/x'), /a link/);
  assert.throws(() => parseDocxPayload(`Handoff\n${Buffer.from('%PDF-1.7 fake pdf body here').toString('base64')}`), /a PDF/);
  assert.throws(() => parseDocxPayload(`Handoff\n${Buffer.from('Bed 31 plain text of the document, longer than forty').toString('base64')}`), /encoded data, but it is not a Word document/);
});

test('resolveOp carries changes onto a newer copy, skipping ones it already has', async () => {
  // "Newer copy": a colleague added a line to bed 33 and the user's earlier export is in it.
  const { doc } = await load();
  let scan = detectBeds(doc);
  insertEntry(doc, scan, 33, '10/16D Colleague note.');
  scan = detectBeds(doc);
  insertEntry(doc, scan, 34, '10/16D Already exported.');
  scan = detectBeds(doc);
  const hpi = blockLines(scan, 33).find((l) => l.text === 'HPI: fake history for bed 33.');

  const used = new Set();
  // Already exported: found, not applied again.
  const a = resolveOp(scan, { kind: 'add', bed: 34, line: '10/16D Already exported.' }, used);
  assert.equal(a.status, 'present');
  // A second identical add is a new line, because the existing copy is claimed.
  assert.equal(resolveOp(scan, { kind: 'add', bed: 34, line: '10/16D Already exported.' }, used).status, 'apply');
  // New add applies unchanged.
  assert.equal(resolveOp(scan, { kind: 'add', bed: 36, line: '10/16D New.' }, used).status, 'apply');
  // Edit with a stale index finds the line by its text, and gets the new index.
  const e = resolveOp(scan, { kind: 'edit', bed: 33, index: 3, prev: 'HPI: fake history for bed 33.', line: 'x' }, used);
  assert.equal(e.status, 'apply');
  assert.equal(e.op.index, hpi.index);
  // Edit whose result is already there is present; one whose line vanished fails.
  assert.equal(resolveOp(scan, { kind: 'edit', bed: 33, index: 0, prev: 'gone', line: '10/16D Colleague note.' }, used).status, 'present');
  assert.equal(resolveOp(scan, { kind: 'edit', bed: 33, index: 0, prev: 'gone', line: 'other' }, used).status, 'failed');
  // Delete of a line that is already gone is nothing to do.
  assert.equal(resolveOp(scan, { kind: 'delete', bed: 33, index: 0, prev: 'gone' }, used).status, 'present');
  // Bed missing from the newer copy.
  assert.equal(resolveOp(scan, { kind: 'add', bed: 44, line: 'x' }, used).status, 'failed');
  // New bed: applies when absent, present when the same line is there.
  assert.equal(resolveOp(scan, { kind: 'bed', bed: 44, line: '44 New, Pt' }, used).status, 'apply');
  assert.equal(resolveOp(scan, { kind: 'bed', bed: 33, line: 'nope' }, used).status, 'failed');
});

test('admitting a patient adds a dividing line below it, and undo removes it', async () => {
  const { doc } = await load();
  const scan = detectBeds(doc);
  const before = scan.paras.length;
  const p = insertBed(doc, scan, 44, '44 Newpatient, Test 50M');
  // Paragraph layout (no divider in the fixture): a ruled empty line between 44 and 45.
  const rule = p.nextSibling;
  assert.equal(rule.localName, 'p');
  assert.equal(paraText(rule), '');
  assert.ok(rule.getElementsByTagNameNS(W, 'bottom').length === 1);
  assert.equal(paraText(rule.nextSibling).split(' ')[0], '45');
  removeBed(p);
  assert.equal(detectBeds(doc).paras.length, before);

  // Table layout (beds 50-55 are one row each): the new patient gets a row of its own.
  let s2 = detectBeds(doc);
  const tr = (para) => { let a = para.parentNode; while (a.localName !== 'tr') a = a.parentNode; return a; };
  const row53 = tr(s2.beds.find((b) => b.bed === 53).para);
  dischargeBed(doc, s2, 52);
  s2 = detectBeds(doc);
  const rows = row53.parentNode.getElementsByTagNameNS(W, 'tr').length;
  const p52 = insertBed(doc, s2, 52, '52 Newpatient, Test 60F');
  assert.notEqual(tr(p52), row53);
  assert.equal(tr(p52).nextSibling, row53);
  assert.equal(row53.parentNode.getElementsByTagNameNS(W, 'tr').length, rows + 1);
  assert.equal(detectBeds(doc).beds.find((b) => b.bed === 52).para, p52);
  removeBed(p52);
  assert.equal(row53.parentNode.getElementsByTagNameNS(W, 'tr').length, rows);
});

test('insertBed places a new bed in order with bed-line formatting; extra beds are detected', async () => {
  const { doc, zip } = await load();
  let scan = detectBeds(doc);
  const b44 = insertBed(doc, scan, 44, '44 Newpatient, Test 50M');
  scan = detectBeds(doc);
  assert.deepEqual(scan.missing, []);
  const bed44 = scan.beds.find((b) => b.bed === 44);
  assert.equal(bed44.para, b44);
  assert.equal(scan.beds[scan.beds.indexOf(bed44) + 1].bed, 45);
  // Same run formatting as the neighbouring bed line (bold in the fixture).
  const rPr = (p) => new XMLSerializer().serializeToString(p.getElementsByTagNameNS(W, 'rPr')[0] || doc.createElement('x'));
  assert.equal(rPr(b44), rPr(scan.beds.find((b) => b.bed === 45).para));

  // A bed above 72 goes after the last block and is only found when listed as extra.
  const b80 = insertBed(doc, scan, 80, '80 Overflow, Test 70F');
  assert.ok(!detectBeds(doc).beds.some((b) => b.bed === 80));
  scan = detectBeds(doc, new Set([80]));
  assert.equal(scan.beds.at(-1).bed, 80);
  assert.equal(scan.beds.at(-1).para, b80);
  assert.ok(anchorFor(scan, 80).isBedLine);
  insertEntry(doc, scan, 80, '10/16D Admitted.');
  scan = detectBeds(doc, new Set([80]));
  assert.equal(anchorFor(scan, 80).text, '10/16D Admitted.');
  assert.throws(() => insertBed(doc, scan, 33, '33 dup'), /already/);

  // Round trip through python-docx: bed 80 is last, after bed 72's line, sectPr still last.
  const out = await buildDocx(zip, doc, env, 'nodebuffer');
  const dir = new URL('../fixtures/out/', import.meta.url);
  await mkdir(dir, { recursive: true });
  const f = new URL('newbed.docx', dir);
  await writeFile(f, out);
  const py = `
import sys, docx
d = docx.Document(sys.argv[1])
t = [p.text for p in d.paragraphs]
i = t.index('80 Overflow, Test 70F')
assert t[i+1] == '10/16D Admitted.', t[i+1:]
assert t.index('44 Newpatient, Test 50M') < next(j for j, x in enumerate(t) if x.startswith('45 '))
print('ok')`;
  assert.equal(execFileSync(PY, ['-c', py, fileURLToPath(f)]).toString().trim(), 'ok');
});

// Word refuses a table cell or text box with no paragraph, and a table with no row.
const arr = (list) => Array.from({ length: list.length }, (_, i) => list[i]);
function assertValid(doc) {
  const all = (local) => arr(doc.getElementsByTagNameNS(W, local));
  const kids = (el, local) => arr(el.childNodes).filter((c) => c.nodeType === 1 && c.namespaceURI === W && c.localName === local);
  for (const tc of all('tc')) assert.ok(kids(tc, 'p').length || kids(tc, 'tbl').length, 'empty table cell');
  for (const tx of all('txbxContent')) assert.ok(kids(tx, 'p').length, 'empty text box');
  for (const tbl of all('tbl')) assert.ok(kids(tbl, 'tr').length, 'table with no rows');
  const body = all('body')[0];
  const last = arr(body.childNodes).filter((c) => c.nodeType === 1).at(-1);
  assert.equal(last.localName, 'sectPr');
}

const xmlOf = (doc) => new XMLSerializer().serializeToString(doc);
const bedNums = (scan) => scan.beds.map((b) => b.bed);

test('dischargeBed removes the whole block, keeps the neighbours, and undoes exactly', async () => {
  const { doc } = await load();
  const before = xmlOf(doc);
  const scan0 = detectBeds(doc);
  // Every awkward shape in the fixture: first bed, trailing blanks (33), bed with no body (47),
  // table rows (50, 52, 55), text box (60), the bed before the text box (59), last bed (72).
  for (const bed of [31, 33, 35, 41, 47, 50, 52, 55, 59, 60, 72]) {
    const scan = detectBeds(doc);
    const neighbours = scan.beds.filter((b) => b.bed !== bed).map((b) => [b.bed, paraText(b.para)]);
    const others = scan.beds.filter((b) => b.bed !== bed && b.bed !== bed - 1).map((b) => [b.bed, blockLines(scan, b.bed).map((l) => l.text)]);
    const rec = dischargeBed(doc, scan, bed);
    const after = detectBeds(doc);
    assert.deepEqual(bedNums(after), bedNums(scan0).filter((n) => n !== bed), `bed ${bed}`);
    assert.deepEqual(after.beds.map((b) => [b.bed, paraText(b.para)]), neighbours);
    // No other bed loses or gains a line (the bed before may gain the blank gap only).
    assert.deepEqual(others.map(([n]) => [n, blockLines(after, n).map((l) => l.text)]), others);
    // None of the discharged patient's text is left anywhere.
    const gone = blockLines(scan, bed).map((l) => l.text).filter((t) => !after.texts.includes(t));
    assert.equal(gone.length, blockLines(scan, bed).length, `bed ${bed} text left behind`);
    assertValid(doc);
    restoreBed(rec);
    assert.equal(xmlOf(doc), before, `undo of bed ${bed}`);
  }
});

test('discharging a table bed removes its row; the text box goes whole; bed 60 survives bed 59', async () => {
  const { doc } = await load();
  const rows = () => doc.getElementsByTagNameNS(W, 'tr').length;
  const boxes = () => doc.getElementsByTagNameNS(W, 'txbxContent').length;
  const r0 = rows(), b0 = boxes();
  dischargeBed(doc, detectBeds(doc), 52);
  assert.equal(rows(), r0 - 1);
  dischargeBed(doc, detectBeds(doc), 59);
  assert.equal(boxes(), b0);
  assert.ok(detectBeds(doc).beds.some((b) => b.bed === 60));
  dischargeBed(doc, detectBeds(doc), 60);
  assert.equal(boxes(), b0 - 1);
  // The whole table: one row at a time, then the table itself goes with the last row.
  for (const bed of [50, 51, 53, 54, 55]) dischargeBed(doc, detectBeds(doc), bed);
  assert.equal(doc.getElementsByTagNameNS(W, 'tbl').length, 0);
  assertValid(doc);
  assert.throws(() => dischargeBed(doc, detectBeds(doc), 52), /not found/);
});

test('discharge then admit puts the new patient in the same bed, in order', async () => {
  const { doc } = await load();
  dischargeBed(doc, detectBeds(doc), 36);
  let scan = detectBeds(doc);
  assert.ok(scan.missing.includes(36));
  insertBed(doc, scan, 36, '36 Newadmit, Test 61F');
  scan = detectBeds(doc);
  assert.deepEqual(scan.missing, [44]);
  const i = scan.beds.findIndex((b) => b.bed === 36);
  assert.equal(paraText(scan.beds[i].para), '36 Newadmit, Test 61F');
  assert.equal(scan.beds[i + 1].bed, 37);
  assert.deepEqual(blockLines(scan, 36), []);
  assertValid(doc);
});

test('moveBed moves the patient and every line to the new bed, in order, and undoes exactly', async () => {
  const { doc } = await load();
  const before = xmlOf(doc);
  // Into the gap (44) from: the bed above, bulleted lines, no body, the table, the text box,
  // the bed below; the first bed to a new first bed; the last bed to a new last bed.
  for (const [from, to] of [[43, 44], [41, 44], [47, 44], [50, 44], [60, 44], [45, 44], [31, 30], [72, 73], [36, 73]]) {
    const scan = detectBeds(doc, new Set([30, 73]));
    const lines = blockLines(scan, from).map((l) => l.text);
    const line = paraText(scan.beds.find((b) => b.bed === from).para).replace(/\d+/, String(to));
    const others = scan.beds.filter((b) => b.bed !== from).map((b) => [b.bed, paraText(b.para)]);
    const rec = moveBed(doc, scan, from, to, line);
    const after = detectBeds(doc, new Set([30, 73]));
    const nums = bedNums(after);
    assert.deepEqual(nums, [...nums].sort((a, b) => a - b), `${from}->${to} in order`);
    assert.deepEqual(nums, bedNums(scan).filter((n) => n !== from).concat(to).sort((a, b) => a - b), `${from}->${to}`);
    assert.equal(paraText(after.beds.find((b) => b.bed === to).para), line);
    assert.deepEqual(blockLines(after, to).map((l) => l.text), lines, `${from}->${to} lines`);
    assert.deepEqual(after.beds.filter((b) => b.bed !== to).map((b) => [b.bed, paraText(b.para)]), others);
    for (const t of lines) assert.equal(after.texts.filter((x) => x === t).length, scan.texts.filter((x) => x === t).length, `${from}->${to} copied once: ${t}`);
    assertValid(doc);
    unmoveBed(rec);
    assert.equal(xmlOf(doc), before, `undo of ${from}->${to}`);
  }
});

test('resolveOp: a move onto a newer copy', async () => {
  const { doc } = await load();
  const scan = detectBeds(doc);
  const prev = paraText(scan.beds.find((b) => b.bed === 43).para);
  const op = { kind: 'move', bed: 43, to: 44, prev, line: prev.replace('43', '44') };
  assert.equal(resolveOp(scan, op).status, 'apply');
  moveBed(doc, scan, 43, 44, op.line);
  assert.equal(resolveOp(detectBeds(doc), op).status, 'present');
  const { doc: d2 } = await load();
  insertBed(d2, detectBeds(d2), 44, '44 Someone, Else 50M');
  assert.equal(resolveOp(detectBeds(d2), op).status, 'failed');
});

test('resolveOp: a line change never lands under a different patient', async () => {
  // The newer copy: bed 34's patient was discharged and someone else admitted to bed 34.
  const { doc } = await load();
  let scan = detectBeds(doc);
  const bedLine = paraText(scan.beds.find((b) => b.bed === 34).para);
  const mine = blockLines(scan, 34)[0];
  dischargeBed(doc, scan, 34);
  scan = detectBeds(doc);
  insertBed(doc, scan, 34, '34 Different, Patient 70M');
  scan = detectBeds(doc);
  insertEntry(doc, scan, 34, mine ? mine.text : '10/16D Same text.');
  scan = detectBeds(doc);
  const text = mine ? mine.text : '10/16D Same text.';

  const add = resolveOp(scan, { kind: 'add', bed: 34, line: '10/16D Extubated, on RA.', bedLine });
  assert.equal(add.status, 'failed');
  assert.match(add.reason, /different patient line.*34 Different, Patient 70M/);
  // An edit or delete whose text also appears under the new patient must not touch it.
  assert.equal(resolveOp(scan, { kind: 'edit', bed: 34, index: 0, prev: text, line: 'x', bedLine }).status, 'failed');
  assert.equal(resolveOp(scan, { kind: 'delete', bed: 34, index: 0, prev: text, bedLine }).status, 'failed');
  // Same patient: applies as before. Ops saved before bedLine existed match by bed alone.
  const now = paraText(scan.beds.find((b) => b.bed === 34).para);
  assert.equal(resolveOp(scan, { kind: 'add', bed: 34, line: '10/16D Ok.', bedLine: now }).status, 'apply');
  assert.equal(resolveOp(scan, { kind: 'add', bed: 34, line: '10/16D Ok.' }).status, 'apply');
});

test('resolveOp: discharge counts the lines it removes in the newer copy', async () => {
  const { doc } = await load();
  let scan = detectBeds(doc);
  const line = paraText(scan.beds.find((b) => b.bed === 36).para);
  const before = blockLines(scan, 36).length;
  insertEntry(doc, scan, 36, '10/16D Colleague line.');
  scan = detectBeds(doc);
  const r = resolveOp(scan, { kind: 'discharge', bed: 36, line, count: before });
  assert.equal(r.status, 'apply');
  assert.equal(r.op.count, before + 1);
});

test('docModified reads the saved time; buildDocx stamps a new one', async () => {
  const { zip, doc } = await load();
  const was = await docModified(zip);
  assert.ok(was instanceof Date);
  const at = new Date('2026-12-10T05:30:00Z');
  const out = await buildDocx(zip, doc, env, 'nodebuffer', at);
  const again = await openDocx(JSZip, out, env);
  assert.equal((await docModified(again.zip)).toISOString(), at.toISOString());
  assert.equal(await docModified(await JSZip.loadAsync(await new JSZip().file('a', 'b').generateAsync({ type: 'nodebuffer' }))), null);
});

test('resolveOp: discharge onto a newer copy', async () => {
  const { doc } = await load();
  const scan = detectBeds(doc);
  const line = paraText(scan.beds.find((b) => b.bed === 36).para);
  const op = { kind: 'discharge', bed: 36, line, count: 1 };
  assert.equal(resolveOp(scan, op).status, 'apply');
  // Someone else already discharged it.
  assert.equal(resolveOp(scan, { ...op, bed: 44 }).status, 'present');
  // A different patient is in the bed now.
  assert.equal(resolveOp(scan, { ...op, line: '36 Someone, Else' }).status, 'failed');
  // ...unless that is the patient this session admitted there (an earlier export).
  assert.equal(resolveOp(scan, { ...op, line: '36 Old, Patient' }, new Set(), [{ kind: 'bed', bed: 36, line }]).status, 'present');
});

test('round trip: discharged and admitted beds open in python-docx', async () => {
  const { doc, zip } = await load();
  for (const bed of [33, 52, 60]) dischargeBed(doc, detectBeds(doc), bed);
  insertBed(doc, detectBeds(doc), 33, '33 Newadmit, Test 61F');
  const out = await buildDocx(zip, doc, env, 'nodebuffer');
  const dir = new URL('../fixtures/out/', import.meta.url);
  await mkdir(dir, { recursive: true });
  const f = new URL('discharge.docx', dir);
  await writeFile(f, out);
  const py = `
import sys, docx
d = docx.Document(sys.argv[1])
t = [p.text for p in d.paragraphs]
cells = [p.text for tb in d.tables for r in tb.rows for c in r.cells for p in c.paragraphs]
assert '33 Newadmit, Test 61F' in t
assert 'HPI: fake history for bed 33.' not in t
assert not any(x.startswith('52 ') for x in cells), cells
assert len(d.tables[0].rows) == 5
assert not any('bed 60' in x for x in t)
print('ok')`;
  assert.equal(execFileSync(PY, ['-c', py, fileURLToPath(f)]).toString().trim(), 'ok');
});

test('OneDrive sign-in uses the built-in app and the exact registered redirect URI', async () => {
  const OD = await import('../src/onedrive.js');
  assert.equal(OD.DEFAULT_CLIENT_ID, 'f0a3db64-fae5-4c57-a52f-ae7377c319bd');
  const pages = { origin: 'https://warmarkn.github.io', pathname: '/handoff-inserter/' };
  assert.equal(OD.redirectUri(pages), OD.DEFAULT_REDIRECT);
  assert.equal(OD.redirectUri({ ...pages, pathname: '/handoff-inserter/index.html' }), OD.DEFAULT_REDIRECT);
  const url = new URL(OD.authorizeUrl({ client: OD.DEFAULT_CLIENT_ID, redirect: OD.DEFAULT_REDIRECT, state: 's', challenge: 'c' }));
  assert.equal(url.origin + url.pathname, 'https://login.microsoftonline.com/organizations/oauth2/v2.0/authorize');
  assert.equal(url.searchParams.get('redirect_uri'), 'https://warmarkn.github.io/handoff-inserter/');
  assert.match(url.searchParams.get('scope'), /Files\.ReadWrite/);
  assert.match(url.searchParams.get('scope'), /User\.Read/);
});

// Lines typed under a bed in Word, in order. `[text, bold]` pairs make runs.
function typeLines(doc, bed, lines) {
  for (const runs of lines) {
    const p = insertEntry(doc, detectBeds(doc), bed, 'x');
    const r = p.getElementsByTagNameNS(W, 'r')[0];
    for (const [text, bold] of typeof runs === 'string' ? [[runs, false]] : runs) {
      const c = r.cloneNode(true);
      c.getElementsByTagNameNS(W, 't')[0].textContent = text;
      if (bold) c.getElementsByTagNameNS(W, 'rPr')[0].appendChild(doc.createElementNS(W, 'w:b'));
      p.insertBefore(c, r);
    }
    p.removeChild(r);
  }
}
const texts = (doc, bed) => blockLines(detectBeds(doc), bed).map((l) => l.text);
const runsOf = (p) => Array.from(p.getElementsByTagNameNS(W, 'r'))
  .map((r) => [r.getElementsByTagNameNS(W, 't')[0].textContent, r.getElementsByTagNameNS(W, 'b').length > 0]).filter(([t]) => t);

test('parseProblem keeps the slashes and tag as written', () => {
  assert.deepEqual(parseProblem('// SAH'), { prefix: '// ', body: 'SAH' });
  assert.deepEqual(parseProblem('//SAH HH3'), { prefix: '//', body: 'SAH HH3' });
  assert.deepEqual(parseProblem('12/21D // Low Na'), { prefix: '12/21D // ', body: 'Low Na' });
  assert.equal(parseProblem('see http://x'), null);
});

test('a new problem goes under the other problems, before dated notes, and looks like them', async () => {
  const { doc } = await load();
  typeLines(doc, 36, [[['//', false], ['SAH', true]], '- nimodipine', '12/20D Stable.']);
  const scan = detectBeds(doc);
  const line = problemText(scan, 36, 'Low Na');
  assert.equal(line, '//Low Na');
  const node = insertProblem(doc, scan, 36, line);
  assert.deepEqual(texts(doc, 36), ['HPI: fake history for bed 36.', '//SAH', '- nimodipine', '//Low Na', '12/20D Stable.']);
  removeEntry(node);
  assert.deepEqual(texts(doc, 36), ['HPI: fake history for bed 36.', '//SAH', '- nimodipine', '12/20D Stable.']);
});

test('the first problem of a bed goes after the summary, or under the bed line, and is not bold', async () => {
  const { doc } = await load();
  typeLines(doc, 36, ['12/20D Stable.']);
  assert.equal(problemText(detectBeds(doc), 36, 'SAH'), '// SAH');
  insertProblem(doc, detectBeds(doc), 36, '// SAH');
  assert.deepEqual(texts(doc, 36), ['HPI: fake history for bed 36.', '// SAH', '12/20D Stable.']);
  // Bed 47 has no lines: the look comes from the nearest bed with a problem, not the bold bed line.
  const p = insertProblem(doc, detectBeds(doc), 47, '// TBI');
  assert.deepEqual(texts(doc, 47), ['// TBI']);
  assert.deepEqual(runsOf(p), [['// TBI', false]]);
  // Table row and text box beds too.
  for (const b of [52, 60, 72]) {
    insertProblem(doc, detectBeds(doc), b, '// ICH');
    assert.deepEqual(problemLines(detectBeds(doc), b).map((l) => l.body), ['ICH']);
  }
});

test('editEntry changes only the edited words and keeps formatting inside the line', async () => {
  const { doc } = await load();
  typeLines(doc, 36, [[['// ', false], ['SAH', true], [': HH3, coiled', false]]]);
  const edit = (line) => {
    const scan = detectBeds(doc);
    const rec = editEntry(doc, problemLines(scan, 36)[0].para, line);
    assert.equal(paraText(rec.node), line);
    const runs = runsOf(rec.node);
    revertReplace(rec);
    assert.equal(texts(doc, 36).at(-1), '// SAH: HH3, coiled');
    return runs;
  };
  assert.deepEqual(edit('// SAH: HH3, clipped'), [['// ', false], ['SAH', true], [': HH3, clipped', false]]);
  assert.deepEqual(edit('// aSAH: HH3, coiled'), [['// ', false], ['aSAH', true], [': HH3, coiled', false]]);
  assert.deepEqual(edit('// SAHs: HH3, coiled'), [['// ', false], ['SAHs', true], [': HH3, coiled', false]]);
  assert.deepEqual(edit('// SAH'), [['// ', false], ['SAH', true]]);
  assert.deepEqual(edit('// ICH'), [['// ', false], ['ICH', true]]);
  assert.equal(edit('// SAH: HH3,\ncoiled').length > 0, true);
});

test('deleting the only paragraph of a table cell leaves the empty one Word needs', async () => {
  const { doc } = await load();
  const p = doc.createElementNS(W, 'w:p');
  const tc = doc.createElementNS(W, 'w:tc');
  tc.appendChild(p);
  const rec = deleteEntry(p);
  assert.equal(tc.childNodes.length, 1);
  assert.notEqual(tc.firstChild, p);
  restoreEntry(rec);
  assert.equal(tc.childNodes.length, 1);
  assert.equal(tc.firstChild, p);
});

test('resolveOp: a line added and then edited is not added again to a copy that has it', async () => {
  const { doc } = await load();
  const ops = [
    { kind: 'add', problem: true, bed: 36, line: '// Low Na' },
    { kind: 'edit', problem: true, bed: 36, index: 0, prev: '// Low Na', line: '// Hyponatremia' },
    { kind: 'edit', problem: true, bed: 36, index: 0, prev: '// Hyponatremia', line: '// Hyponatremia, on 3%' },
  ];
  const run = () => {
    const used = new Set();
    return ops.map((op, i) => {
      const r = resolveOp(detectBeds(doc), op, used, ops.slice(i + 1));
      if (r.status === 'apply') {
        if (op.kind === 'add') used.add(insertProblem(doc, detectBeds(doc), op.bed, op.line));
        else { const s = detectBeds(doc); used.add(editEntry(doc, s.paras[r.op.index], op.line).node); }
      }
      return r.status;
    });
  };
  assert.deepEqual(run(), ['apply', 'apply', 'apply']);
  assert.deepEqual(run(), ['present', 'present', 'present']);
  assert.deepEqual(problemLines(detectBeds(doc), 36).map((l) => l.body), ['Hyponatremia, on 3%']);
});
