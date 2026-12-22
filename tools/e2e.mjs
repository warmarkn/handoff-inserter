// End-to-end check of docs/index.html in headless Chrome with iPhone emulation.
// Loads the synthetic fixture, inserts entries, undoes, exports, resumes after reload,
// then verifies the exported .docx with python-docx.
import http from 'node:http';
import { readFile, writeFile, mkdir, readdir, rm } from 'node:fs/promises';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import puppeteer, { KnownDevices } from 'puppeteer-core';

const root = fileURLToPath(new URL('../', import.meta.url));
const docs = path.join(root, 'docs');
const fixture = path.join(root, 'fixtures/synthetic-handoff.docx');
const dl = path.join(root, 'fixtures/out/e2e');
const CHROME = process.env.CHROME_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';
const types = { '.html': 'text/html', '.js': 'text/javascript', '.png': 'image/png', '.webmanifest': 'application/manifest+json' };

const server = http.createServer(async (req, res) => {
  const p = path.join(docs, req.url === '/' ? 'index.html' : decodeURIComponent(req.url.split('?')[0]));
  try {
    const body = await readFile(p);
    res.writeHead(200, { 'content-type': types[path.extname(p)] || 'application/octet-stream' });
    res.end(body);
  } catch { res.writeHead(404); res.end(); }
}).listen(0);
const url = `http://localhost:${server.address().port}/`;

await rm(dl, { recursive: true, force: true });
await mkdir(dl, { recursive: true });

const browser = await puppeteer.launch({ executablePath: CHROME, headless: true, args: process.env.CHROME_PATH ? ['--no-sandbox'] : [] });
const problems = [];
const PY = process.env.PYTHON || (process.platform === 'win32' ? 'python' : 'python3');
const check = (cond, msg) => { if (!cond) throw new Error(`FAIL: ${msg}`); console.log(`ok - ${msg}`); };

try {
  const page = await browser.newPage();
  await page.emulate(KnownDevices['iPhone 15 Pro']);
  page.on('console', (m) => { if (m.type() === 'error') problems.push(m.text()); });
  page.on('pageerror', (e) => problems.push(e.message));
  page.on('dialog', (d) => d.accept());
  // Desktop Chrome has no file share sheet; force the download fallback.
  await page.evaluateOnNewDocument(() => { delete Navigator.prototype.canShare; delete window.showSaveFilePicker; });
  const cdp = await page.createCDPSession();
  await cdp.send('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: dl });

  await page.goto(url);
  const input = await page.$('#file');
  await input.uploadFile(fixture);
  await page.waitForSelector('#grid .bed');

  const beds = await page.$$eval('#grid .bed', (els) => els.map((e) => e.firstChild.textContent));
  check(beds.length === 41 && beds[0] === '31' && beds.at(-1) === '72', `41 beds 31..72 detected (${beds.length})`);
  check(await page.$eval('#missingChips', (e) => e.textContent) === '44', 'bed 44 flagged missing');

  const tapBed = async (n) => {
    const sel = `#grid .bed[data-bed="${n}"]`;
    await page.$eval(sel, (e) => e.scrollIntoView({ block: 'center' }));
    await page.tap(sel);
    await page.waitForSelector('#bed:not([hidden])');
    // Opening a bed holds the page at the top while the keyboard animates in (holdTop).
    await new Promise((r) => setTimeout(r, 900));
  };

  // Insert is below the fold, so wait out that hold (a real touch ends it) before tapping.
  const tapInsert = async () => {
    await new Promise((r) => setTimeout(r, 900));
    await page.tap('#insert');
  };

  await tapBed(33);
  await new Promise((r) => setTimeout(r, 300));
  check(await page.evaluate(() => window.scrollY === 0 && document.getElementById('bedTitle').getBoundingClientRect().top >= 0),
    'opening a bed keeps the bed title in view');
  await page.waitForSelector('#bed:not([hidden])');
  check(await page.$eval('#prevLine', (e) => e.textContent) === 'HPI: fake history for bed 33.', 'preview shows last body line');
  check(await page.$eval('#summaryText', (e) => e.textContent) === 'HPI: fake history for bed 33.', 'summary shows the first paragraph');
  check(await page.$eval('#sinceEmpty', (e) => !e.hidden), 'since last shift is empty before any entry');
  check(await page.$$eval('#problems li', (e) => e.length) === 0, 'Problems box is empty without // lines');
  // The checklist is folded by default; tapping its title unfolds it (and the phone remembers).
  check(await page.$eval('#checkBody', (e) => e.hidden), 'checklist folded by default');
  await page.$eval('#checkLabel', (e) => e.click());
  check(!(await page.$eval('#checkBody', (e) => e.hidden)), 'checklist unfolds');
  // Daily checklist: tick two items; the grid shows 2/8 (checked after Insert below).
  await page.$$eval('#checks .check', (bs) => { bs[0].click(); bs[3].click(); });
  check(await page.$eval('#checkLabel', (e) => e.textContent) === 'Daily checklist 2/8', 'checklist ticks counted');
  await page.type('#text', 'Extubated, tolerating RA.');
  const preview = await page.$eval('#newLine', (e) => e.textContent);
  check(/^\d{1,2}\/\d{1,2}[DN] Extubated, tolerating RA\.$/.test(preview), `preview line "${preview}"`);
  await tapInsert();
  await page.waitForSelector('#home:not([hidden])');
  check(await page.$eval('#grid .bed[data-bed="33"] .checkmark', (e) => e.textContent) === '2/8', 'grid shows checklist progress');
  check(await page.$$eval('#grid .bed.done', (e) => e.length) === 1, 'bed 33 marked updated');

  // Reopen bed 33: the whole block is listed and only this session's line is editable.
  const blockText = () => page.$$eval('#block .line .text', (els) => els.map((e) => e.textContent));
  await tapBed(33);
  const lines = await blockText();
  check(lines.length >= 2 && lines.at(-2) === 'HPI: fake history for bed 33.' && lines.at(-1).endsWith(' Extubated, tolerating RA.'), `full block shown (${lines.length} lines)`);
  check(await page.$$eval('#block .line .edit', (e) => e.length) === 1, 'only the new line has Edit');
  const since = await page.$$eval('#since .line .text', (els) => els.map((e) => e.textContent));
  check(since.length === 1 && since[0].endsWith(' Extubated, tolerating RA.'), 'since last shift lists the new line');
  await page.screenshot({ path: path.join(dl, 'bed33.png'), fullPage: true });
  await page.tap('#block .line.mine .edit');
  await page.$eval('#block .editText', (e) => { e.value = ''; });
  await page.type('#block .editText', 'Extubated, on 2L NC.');
  await page.$$eval('#block .editRow button', (bs) => bs.find((b) => b.textContent === 'Save').click());
  check((await blockText()).at(-1).endsWith(' Extubated, on 2L NC.'), 'edited line shown in block');
  check(!(await blockText()).some((t) => t.includes('tolerating RA')), 'old text replaced, not duplicated');
  await page.tap('#back');

  // Override tag for a backfill on bed 72 (last paragraph).
  await tapBed(72);
  await page.tap('#tagEdit');
  await page.$eval('#ovDate', (e) => { e.value = '2026-10-06'; e.dispatchEvent(new Event('change')); });
  await page.tap('#ovN');
  check(await page.$eval('#tag', (e) => e.textContent) === '10/6N', 'tag override 10/6N');
  await page.type('#text', 'Backfilled note.');
  await tapInsert();
  await page.waitForSelector('#home:not([hidden])');

  // Insert then undo on bed 52 (table).
  await tapBed(52);
  await page.type('#text', 'Will be undone');
  await tapInsert();
  await page.waitForSelector('#home:not([hidden])');
  check((await page.$eval('#undo', (e) => e.textContent)) === 'Undo (bed 52)', 'undo labelled with bed');
  await page.tap('#undo');
  check(await page.$$eval('#grid .bed.done', (e) => e.length) === 2, 'undo removed bed 52 entry');

  // Draft persists, then reload and resume.
  await tapBed(45);
  await page.type('#text', 'draft text');
  await new Promise((r) => setTimeout(r, 600));
  await page.reload();
  await page.waitForSelector('#resume:not([hidden])');
  check(/Resume synthetic-handoff\.docx \(3 changes/.test(await page.$eval('#resume', (e) => e.textContent)), 'resume offered with 3 changes');
  await page.tap('#resume');
  await page.waitForSelector('#grid .bed');
  check(await page.$$eval('#grid .bed.done', (e) => e.length) === 2, 'resume restored 2 updated beds');
  await tapBed(33);
  check((await blockText()).at(-1).endsWith(' Extubated, on 2L NC.'), 'resume replayed the edit');
  await page.tap('#back');
  await tapBed(45);
  check(await page.$eval('#text', (e) => e.value) === 'draft text', 'draft restored');
  await page.tap('#back');

  // Export goes through the review screen.
  await new Promise((r) => setTimeout(r, 300));
  await page.tap('#export');
  await page.waitForSelector('#review:not([hidden])');
  const review = await page.$$eval('#reviewList .review-bed', (els) => els.map((e) => e.textContent));
  check(review.length === 2 && /Bed 33/.test(review[0]) && /Added/.test(review[0]) && /Edited/.test(review[0]) && /Bed 72/.test(review[1]),
    'review lists the changes bed by bed');
  check(/Not updated yet: 31, 32, 34/.test(await page.$eval('#reviewTodo', (e) => e.textContent)), 'review lists beds not updated');
  await page.tap('#reviewExport');
  let file;
  for (let i = 0; i < 50 && !file; i++) {
    await new Promise((r) => setTimeout(r, 100));
    file = (await readdir(dl)).find((f) => f.endsWith('.docx'));
  }
  check(file === 'synthetic-handoff.docx', `export keeps the opened file's name "${file}"`);

  const py = `
import sys, docx
d = docx.Document(sys.argv[1])
t = [p.text for p in d.paragraphs]
assert not any('tolerating RA' in x for x in t)
i = next(i for i, x in enumerate(t) if x.endswith(' Extubated, on 2L NC.'))
assert t[i-1] == 'HPI: fake history for bed 33.', t[i-1]
assert t[-1] == '10/6N Backfilled note.', t[-1]
cells = [p.text for tb in d.tables for r in tb.rows for c in r.cells for p in c.paragraphs]
assert not any('Will be undone' in x for x in cells)
print('ok')`;
  check(execFileSync(PY, ['-c', py, path.join(dl, file)]).toString().trim() === 'ok', 'exported docx verified with python-docx');

  await page.tap('#export');
  await page.tap('#reviewExport');
  await page.waitForFunction((n) => document.getElementById('toast').textContent.includes(`separate copy of ${n}.`), {}, file);
  check(true, 're-export reuses the file name');

  await page.tap('#clearAll');
  await page.waitForSelector('#start:not([hidden])');
  check(await page.$eval('#resume', (e) => e.hidden), 'clear all removes saved session');

  // Later in the shift: the export comes back from Word through the Send to Handoff shortcut
  // (name line + base64 on the clipboard). Lines tagged with this shift are editable;
  // the backfilled 10/6N line (not this shift, not this session) is read-only.
  const b64 = (await readFile(path.join(dl, file))).toString('base64').match(/.{1,76}/g).join('\n');
  await page.evaluate((t) => { navigator.clipboard.readText = async () => t; }, `synthetic-handoff\n${b64}`);
  await page.tap('#paste');
  await page.waitForSelector('#loaded:not([hidden]) #grid .bed');
  check(/^synthetic-handoff\.docx · last saved /.test(await page.$eval('#filename', (e) => e.textContent)), 'Paste from Word opens the shared document and shows when it was last saved');
  check(await page.$eval('#grid .bed[data-bed="33"]', (e) => e.classList.contains('done')), 'reopened export: bed 33 shows updated');
  check(!(await page.$eval('#grid .bed[data-bed="72"]', (e) => e.classList.contains('done'))), 'reopened export: older-tag bed 72 not counted');
  await tapBed(72);
  check(await page.$$eval('#block .line .edit', (e) => e.length) === 0, 'older-shift line is read-only');
  await page.tap('#back');
  await tapBed(33);
  await page.tap('#block .line.mine .edit');
  await page.$eval('#block .editText', (e) => { e.value = ''; });
  await page.type('#block .editText', 'Extubated, on RA.');
  await page.$$eval('#block .editRow button', (bs) => bs.find((b) => b.textContent === 'Save').click());
  await page.tap('#back');
  await rm(path.join(dl, file));
  await new Promise((r) => setTimeout(r, 300));
  await page.tap('#export');
  await page.tap('#reviewExport');
  let file2;
  for (let i = 0; i < 50 && !file2; i++) {
    await new Promise((r) => setTimeout(r, 100));
    file2 = (await readdir(dl)).find((f) => f.endsWith('.docx'));
  }
  check(file2 === file, `re-export of pasted document keeps its name "${file2}"`);
  const py2 = `
import sys, docx
d = docx.Document(sys.argv[1])
t = [p.text for p in d.paragraphs]
assert not any('2L NC' in x for x in t)
i = next(i for i, x in enumerate(t) if x.endswith(' Extubated, on RA.'))
assert t[i-1] == 'HPI: fake history for bed 33.', t[i-1]
assert t[-1] == '10/6N Backfilled note.', t[-1]
print('ok')`;
  check(execFileSync(PY, ['-c', py2, path.join(dl, file2)]).toString().trim() === 'ok', 'edit of earlier export verified with python-docx');

  // ---------- workflow features ----------
  const isDone = (n) => page.$eval(`#grid .bed[data-bed="${n}"]`, (e) => e.classList.contains('done'));
  const backHome = async () => { await page.tap('#back'); await page.waitForSelector('#home:not([hidden])'); };

  // Insert & next jumps to the next bed that still needs an entry.
  await tapBed(31);
  await page.type('#text', 'Seen');
  // Quick phrase appends after a period.
  await page.$$eval('#phrases .phrase', (bs) => bs.find((b) => b.textContent === 'No acute events.').click());
  check(await page.$eval('#text', (e) => e.value) === 'Seen. No acute events.', 'quick phrase appended');
  await page.tap('#insertNext');
  check(await page.$eval('#bedTitle', (e) => e.textContent) === 'Bed 32', 'Insert & next opens bed 32');
  // Edit phrases.
  // The bed screen holds the page at the top for 800 ms after opening (iOS keyboard); a
  // real touch ends that early, a synthetic tap doesn't.
  await new Promise((r) => setTimeout(r, 900));
  await page.tap('#phraseEdit');
  await page.$eval('#phraseList', (e) => { e.value = 'Afebrile.\nPlan unchanged.'; });
  await page.tap('#phraseSave');
  check((await page.$$eval('#phrases .phrase', (bs) => bs.map((b) => b.textContent))).join('|') === 'Afebrile.|Plan unchanged.', 'phrases edited');
  // Mark bed 32 empty: goes on to 34 (33 is done).
  await page.tap('#emptyToggle');
  check(await page.$eval('#bedTitle', (e) => e.textContent) === 'Bed 34', 'marking empty moves on to bed 34');
  // Next/previous buttons.
  await page.tap('#bedPrev');
  check(await page.$eval('#bedTitle', (e) => e.textContent) === 'Bed 33', 'previous bed button');
  await backHome();
  check(await page.$eval('#grid .bed[data-bed="32"]', (e) => e.classList.contains('empty')), 'bed 32 shown empty');
  check(/1 empty/.test(await page.$eval('#summary', (e) => e.textContent)), 'empty counted in summary');

  // Hold a bed: menu with Seen, Note pended/signed.
  const hold = async (n) => {
    await page.$eval(`#grid .bed[data-bed="${n}"]`, (e) => e.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true })));
    await page.waitForSelector('#bedMenu:not([hidden])');
  };
  await hold(40);
  await page.tap('#menuSeen');
  await hold(40);
  await page.tap('#menuPended');
  await hold(41);
  await page.tap('#menuSigned');
  check(await page.$eval('#grid .bed[data-bed="40"]', (e) => e.classList.contains('seen') && e.querySelector('.notemark.pended') !== null && !e.classList.contains('done')),
    'bed 40 seen + note pended, still not updated');
  check(await page.$eval('#grid .bed[data-bed="41"] .notemark', (e) => e.classList.contains('signed')), 'bed 41 note signed');
  await hold(40);
  await page.tap('#menuSigned');
  check(await page.$eval('#grid .bed[data-bed="40"] .notemark', (e) => e.classList.contains('signed')), 'signed replaces pended');
  await hold(40);
  await page.tap('#menuCancel');

  // Add a patient in missing bed 44 (via its chip) and in new bed 80.
  await page.$eval('#missingChips .chip', (e) => e.scrollIntoView());
  await page.tap('#missingChips .chip');
  await page.type('#addBedText', 'Newpatient, Test 50M');
  await page.tap('#addBedSave');
  check(await page.$eval('#bedTitle', (e) => e.textContent) === 'Bed 44', 'new bed 44 opens');
  await page.type('#text', 'Admitted.');
  await tapInsert();
  await page.waitForSelector('#home:not([hidden])');
  check(await page.$eval('#missing', (e) => e.hidden), 'bed 44 no longer missing');
  await page.tap('#addBedBtn');
  await page.type('#addBedNum', '80');
  await page.type('#addBedText', 'Overflow, Test 70F');
  await page.tap('#addBedSave');
  await page.type('#text', 'Boarding in ED.');
  await tapInsert();
  await page.waitForSelector('#home:not([hidden])');
  check(await isDone(80), 'bed 80 added and updated');

  // A note starting with "//" shows in the Problems box under the summary.
  await tapBed(38);
  await page.type('#text', '// Hyponatremia, on fluid restriction');
  await tapInsert();
  await page.waitForSelector('#home:not([hidden])');
  await tapBed(38);
  const probs = () => page.$$eval('#problems .text', (es) => es.map((e) => e.textContent).join('|'));
  check(await probs() === 'Hyponatremia, on fluid restriction', 'Problems box lists // lines');
  // Add two, edit one, delete one and undo: the document keeps them as "//" lines.
  const blockTexts = () => page.$$eval('#block .text', (es) => es.map((e) => e.textContent));
  const editProb = async (i, v) => {
    await page.$$eval('#problems li', (ls, n) => ls[n].querySelector('button').click(), i);
    if (v !== undefined) await page.$eval('#problems textarea', (e, t) => { e.value = t; e.dispatchEvent(new Event('input')); }, v);
  };
  const probBtn = (t) => page.$$eval('#problems .editRow button', (bs, x) => bs.find((b) => b.textContent === x).click(), t);
  await page.$eval('#probNew', (e) => e.click());
  await page.type('#probText', 'SAH, HH3');
  await page.keyboard.press('Enter');
  await page.type('#probText', '// Fever');
  await page.$eval('#probAdd', (e) => e.click());
  check((await blockTexts()).slice(0, 3).join('|') === 'HPI: fake history for bed 38.|// SAH, HH3|// Fever', 'added problems are // lines under the summary');
  await editProb(0, 'SAH, HH3, coiled 12/20');
  await page.screenshot({ path: path.join(dl, 'problems38-edit.png') });
  await probBtn('Save');
  check((await blockTexts())[1] === '// SAH, HH3, coiled 12/20', 'edited problem keeps its slashes');
  await editProb(2, 'Hyponatremia, resolved');
  await probBtn('Save');
  check(/^\d+\/\d+[DN] \/\/ Hyponatremia, resolved$/.test((await blockTexts())[3]), 'edited problem keeps its shift tag');
  await editProb(1);
  await probBtn('Delete');
  check(await probs() === 'SAH, HH3, coiled 12/20|Hyponatremia, resolved', 'problem deleted');
  await page.screenshot({ path: path.join(dl, 'problems38.png') });
  await page.tap('#back');
  await page.waitForSelector('#home:not([hidden])');

  // Exam and drains on bed 39: phone only, shown on the grid, kept through discharge + undo,
  // dropped when a new patient is admitted.
  await tapBed(39);
  check(await page.$eval('#drainNote', (e) => e.hidden), 'drain details hidden without a drain');
  await page.$eval('#evdToggle', (e) => e.click());
  check(await page.$eval('#evdToggle', (e) => e.getAttribute('aria-pressed')) === 'true', 'EVD marked');
  check(!(await page.$eval('#drainNote', (e) => e.hidden)), 'drain details shown with a drain');
  await page.$eval('#drainNote', (e) => { e.value = 'Open at 10, 8 mL/h'; e.dispatchEvent(new Event('change')); });
  await page.$eval('#examEdit', (e) => e.click());
  await page.type('#examInput', 'GCS 14, PERRL, follows commands x4.');
  await page.$eval('#examSave', (e) => e.click());
  check(await page.$eval('#examText', (e) => e.textContent) === 'GCS 14, PERRL, follows commands x4.', 'exam saved and shown');
  check(/^Physical exam · \d{1,2}\/\d{1,2} \d\d:\d\d$/.test(await page.$eval('#examLabel', (e) => e.textContent)), 'exam shows when it was saved');
  await page.$eval('#examToNote', (e) => e.click());
  check(await page.$eval('#text', (e) => e.value) === 'Exam: GCS 14, PERRL, follows commands x4.', 'exam added to the note box');
  await page.$eval('#text', (e) => { e.value = ''; e.dispatchEvent(new Event('input')); });
  check(await page.$eval('#examHist', (e) => e.hidden), 'no earlier exams yet');
  // Make the saved exam a day old, then save today's: yesterday's goes into the history.
  await page.evaluate(() => {
    const all = JSON.parse(localStorage.getItem('handoff.exam'));
    all['39'].examAt -= 24 * 3600 * 1000;
    localStorage.setItem('handoff.exam', JSON.stringify(all));
  });
  const saveExamText = async (t) => {
    await page.$eval('#examEdit', (e) => e.click());
    await page.$eval('#examInput', (e, v) => { e.value = v; }, t);
    await page.$eval('#examSave', (e) => e.click());
  };
  await saveExamText('GCS 15, PERRL, full strength x4.');
  check(await page.$eval('#examText', (e) => e.textContent) === 'GCS 15, PERRL, full strength x4.', 'new exam shown');
  check(!(await page.$eval('#examHist', (e) => e.hidden)) && await page.$eval('#examHistCount', (e) => e.textContent) === 'Earlier exams (1)', 'earlier exam kept');
  check(await page.$eval('#examHistList li p', (e) => e.textContent) === 'GCS 14, PERRL, follows commands x4.', 'earlier exam text shown');
  check(/^\d{1,2}\/\d{1,2}[DN] · \d{1,2}\/\d{1,2} \d\d:\d\d$/.test(await page.$eval('#examHistList li .label', (e) => e.textContent)), 'earlier exam dated with its shift');
  await saveExamText('GCS 15, PERRL, full strength x4, no drift.');
  check(await page.$eval('#examHistCount', (e) => e.textContent) === 'Earlier exams (1)', 'a second save in the same shift replaces, not adds');
  await page.$eval('#examHist', (e) => { e.open = true; });
  check(await page.$eval('#admText', (e) => e.textContent) === 'Admit day' && await page.$eval('#teamText', (e) => e.textContent) === 'Downgrade team', 'admit day and team unset');
  await page.$eval('#admDate', (e) => {
    const d = new Date(); d.setDate(d.getDate() - 2);
    e.value = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
    e.dispatchEvent(new Event('change'));
  });
  check(/^Adm \d{1,2}\/\d{1,2} · HD3$/.test(await page.$eval('#admText', (e) => e.textContent)), 'admission day shows hospital day 3');
  await page.select('#teamSel', 'ISG');
  check(await page.$eval('#teamText', (e) => e.textContent) === 'Down: ISG', 'downgrade team picked');
  await page.screenshot({ path: path.join(dl, 'exam39.png'), fullPage: true });
  await page.tap('#back');
  await page.waitForSelector('#home:not([hidden])');
  const drainMark = (n) => page.$eval(`#grid .bed[data-bed="${n}"]`, (e) => e.querySelector('.drainmark')?.textContent || '');
  check(await drainMark(39) === 'EVD', 'grid shows EVD on bed 39');
  check(/1 with a drain/.test(await page.$eval('#summary', (e) => e.textContent)), 'drains counted in summary');
  await tapBed(39);
  await page.$eval('#ldToggle', (e) => e.click());
  await page.tap('#back');
  await page.waitForSelector('#home:not([hidden])');
  check(await drainMark(39) === 'EVD+LD', 'grid shows EVD+LD');
  await page.screenshot({ path: path.join(dl, 'grid-drain.png') });

  // Discharge bed 39 from the hold menu: its tile turns open. Undo brings the patient back.
  const isOpen = (n) => page.$eval(`#grid .bed[data-bed="${n}"]`, (e) => e.classList.contains('open'));
  await hold(39);
  await page.tap('#menuDischarge');
  await page.waitForSelector('#home:not([hidden])');
  check(await isOpen(39), 'discharged bed 39 shows open');
  check(/1 open/.test(await page.$eval('#summary', (e) => e.textContent)), 'open bed counted in summary');
  check(await page.$eval('#missing', (e) => e.hidden), 'open bed not listed as missing');
  await page.tap('#undo');
  check(!(await isOpen(39)), 'undo puts bed 39 back');
  check(await drainMark(39) === 'EVD+LD', 'drains kept through discharge and undo');
  // Discharge from the bed screen, then tap the open bed to admit a new patient there.
  await tapBed(39);
  await page.$eval('#discharge', (e) => e.scrollIntoView());
  await page.tap('#discharge');
  await page.waitForSelector('#home:not([hidden])');
  check(await isOpen(39), 'discharge from the bed screen');
  await page.$eval('#grid .bed[data-bed="39"]', (e) => e.scrollIntoView({ block: 'center' }));
  await page.tap('#grid .bed[data-bed="39"]');
  await page.waitForSelector('#addBed:not([hidden])');
  check(await page.$eval('#addBedNum', (e) => e.value) === '39', 'open bed prefills the admit form');
  await page.type('#addBedText', 'Newadmit, Test 61F');
  await page.tap('#addBedSave');
  check(await page.$eval('#bedLine', (e) => e.textContent) === '39 Newadmit, Test 61F', 'admitted patient opens in bed 39');
  check((await blockText()).length === 0, 'the old patient\'s lines are gone');
  check(await page.$eval('#examText', (e) => e.textContent) === 'No exam saved yet.' && await page.$eval('#evdToggle', (e) => e.getAttribute('aria-pressed')) === 'false', 'new patient starts with no exam or drains');
  check(await page.$eval('#examHist', (e) => e.hidden), 'new patient starts with no earlier exams');
  check(/^Adm \d{1,2}\/\d{1,2} · HD1$/.test(await page.$eval('#admText', (e) => e.textContent)) && await page.$eval('#teamText', (e) => e.textContent) === 'Downgrade team', 'admitting sets today as admission day and clears the team');
  await page.type('#text', 'Admitted to ICU.');
  await tapInsert();
  await page.waitForSelector('#home:not([hidden])');
  check(await isDone(39) && !(await isOpen(39)), 'bed 39 occupied and updated');

  // Imaging box: every sentence with CT, MRI or MRA, with the shift it was written in.
  await tapBed(40);
  check(await page.$eval('#imagingCard', (e) => e.hidden), 'no Imaging box without CT or MR');
  await page.type('#text', 'CT head stable. Off pressors. MRI brain ordered.');
  await tapInsert();
  await page.waitForSelector('#home:not([hidden])');
  await tapBed(40);
  const imgs = await page.$$eval('#imaging li', (els) => els.map((e) => e.textContent));
  check(imgs.length === 2 && /^\d{1,2}\/\d{1,2}[DN] CT head stable\.$/.test(imgs[0]) && imgs[1].endsWith(' MRI brain ordered.'), `Imaging box lists the CT and MRI sentences (${imgs.join(' | ')})`);
  // Acuity on the bed screen, and a task that carries over.
  await page.select('#acuSel', '1');
  check(await page.$eval('#acuText', (e) => e.textContent) === '● High', 'acuity set on the bed screen');
  await page.type('#taskText', 'Follow up MRI read');
  await page.$eval('#taskAdd', (e) => e.click());
  check(await page.$eval('#taskLabel', (e) => e.textContent) === 'Tasks (1 open)', 'task added');
  await page.screenshot({ path: path.join(dl, 'imaging-tasks40.png'), fullPage: true });
  await backHome();
  const acuMark = (n) => page.$eval(`#grid .bed[data-bed="${n}"]`, (e) => e.querySelector('.acumark')?.className || '');
  check(/acu1/.test(await acuMark(40)), 'grid shows high acuity on bed 40');
  check(await page.$eval('#grid .bed[data-bed="40"] .taskmark', (e) => e.textContent) === '☐1', 'grid shows the open task');
  check(/1 open task/.test(await page.$eval('#summary', (e) => e.textContent)), 'open tasks counted in summary');
  await hold(41);
  await page.tap('#menuAcu2');
  await page.waitForSelector('#home:not([hidden])');
  check(/acu2/.test(await acuMark(41)), 'acuity set from the hold menu');
  const order = () => page.$$eval('#grid .bed', (els) => els.map((e) => Number(e.dataset.bed)));
  await page.tap('#sort-acuity');
  let o = await order();
  check(o[0] === 40 && o[1] === 41, `acuity order puts 40 then 41 first (${o.slice(0, 4).join(',')})`);
  await page.screenshot({ path: path.join(dl, 'grid-acuity.png') });
  // Rounding order: first time opens the editor; move the first bed down one place.
  await page.tap('#sort-round');
  await page.waitForSelector('#roundSheet:not([hidden])');
  const first = await page.$$eval('#roundList li', (els) => els.slice(0, 2).map((e) => Number(e.dataset.bed)));
  await page.$eval('#roundList li button[aria-label^="Move bed"][aria-label$="down"]', (e) => e.click());
  await page.screenshot({ path: path.join(dl, 'round-order.png') });
  await page.$eval('#roundSave', (e) => e.click());
  o = await order();
  check(o[0] === first[1] && o[1] === first[0], `rounding order saved (${o.slice(0, 3).join(',')})`);
  await tapBed(o[0]);
  check(await page.$eval('#bedPrev', (e) => e.disabled), '‹ › follow the rounding order');
  await backHome();
  await page.tap('#sort-bed');
  o = await order();
  check(o[0] === 31, 'bed order again');
  // Tick the task: it stays struck through this shift and leaves the grid.
  await tapBed(40);
  await page.$eval('#taskList input', (e) => e.click());
  check(await page.$eval('#taskList li', (e) => e.classList.contains('done')) && await page.$eval('#taskLabel', (e) => e.textContent) === 'Tasks', 'ticked task struck through');
  await backHome();
  check(await page.$$eval('#grid .bed[data-bed="40"] .taskmark', (e) => e.length) === 0, 'ticked task leaves the grid');

  // Move bed 46 to bed 82: its lines and acuity go with it, 46 is left open; undo moves it back.
  await hold(46);
  await page.tap('#menuAcu3');
  await page.waitForSelector('#home:not([hidden])');
  await page.evaluate(() => { window.__prompt = window.prompt; window.prompt = () => '82'; });
  await tapBed(46);
  await page.$eval('#moveBed', (e) => e.click());
  await page.waitForFunction(() => document.getElementById('bedTitle').textContent === 'Bed 82');
  check(await page.$eval('#bedLine', (e) => e.textContent) === '82 Zoe, Test  46M  synthetic dx 46', 'bed line renumbered to 82');
  check((await blockText()).includes('HPI: fake history for bed 46.'), 'the patient\'s lines moved with them');
  check(await page.$eval('#acuText', (e) => e.textContent) === '● Low', 'acuity moved with the patient');
  await backHome();
  check(await isOpen(46), 'bed 46 left open');
  check(await page.$eval('#undo', (e) => e.textContent) === 'Undo (bed 46→82)', 'undo names the move');
  await page.tap('#undo');
  check(!(await isOpen(46)) && await page.$$eval('#grid .bed[data-bed="82"]', (e) => e.length) === 0, 'undo moves the patient back');
  check(/acu3/.test(await acuMark(46)), 'acuity back on bed 46');
  await hold(46);
  await page.tap('#menuMove');
  await page.waitForSelector('#home:not([hidden])');
  check(await isOpen(46) && /acu3/.test(await acuMark(82)), 'moved again from the hold menu');
  await page.evaluate(() => { window.prompt = window.__prompt; });

  // A colleague edits the shared file meanwhile: the newest copy comes back from Word.
  // Refresh puts this session's changes back on top without losing theirs.
  const colleague = await page.evaluate(async (b64) => {
    const bin = atob(b64.replace(/\n/g, ''));
    const bytes = Uint8Array.from(bin, (c) => c.charCodeAt(0));
    const zip = await JSZip.loadAsync(bytes);
    let xml = await zip.file('word/document.xml').async('string');
    xml = xml.replace('HPI: fake history for bed 36.', 'HPI: fake history for bed 36. Colleague was here.');
    zip.file('word/document.xml', xml);
    const out = await zip.generateAsync({ type: 'base64' });
    return out;
  }, b64).catch(() => null);
  check(colleague !== null, 'built the colleague copy');
  await page.evaluate((t) => { navigator.clipboard.readText = async () => t; }, `synthetic-handoff\n${colleague}`);
  await page.tap('#refresh');
  await page.waitForFunction(() => /Put back/.test(document.getElementById('toast').textContent));
  check(await isDone(31) && await isDone(44) && await isDone(80) && await isDone(33) && await isDone(39), 'refresh kept this session\'s entries');
  await tapBed(36);
  check((await blockText()).some((t) => t.endsWith('Colleague was here.')), 'refresh kept the colleague\'s edit');
  await backHome();
  check(await page.$eval('#notice', (e) => e.hidden), 'nothing failed to carry over');

  await rm(path.join(dl, file));
  await page.tap('#export');
  await page.tap('#reviewExport');
  let file3;
  for (let i = 0; i < 50 && !file3; i++) {
    await new Promise((r) => setTimeout(r, 100));
    file3 = (await readdir(dl)).find((f) => f.endsWith('.docx'));
  }
  const py3 = `
import sys, docx
d = docx.Document(sys.argv[1])
t = [p.text for p in d.paragraphs]
assert any(x.endswith('Colleague was here.') for x in t)
assert sum(1 for x in t if x.endswith(' Extubated, on RA.')) == 1
assert any(x.endswith(' Seen. No acute events.') for x in t)
i = t.index('44 Newpatient, Test 50M'); assert t[i+1].endswith(' Admitted.'), t[i+1]
i = t.index('80 Overflow, Test 70F'); assert t[i+1].endswith(' Boarding in ED.'), t[i+1]
i = t.index('39 Newadmit, Test 61F'); assert t[i+1].endswith(' Admitted to ICU.'), t[i+1]
assert 'HPI: fake history for bed 39.' not in t
i = t.index('82 Zoe, Test  46M  synthetic dx 46'); assert t[i+1] == 'HPI: fake history for bed 46.', t[i+1]
assert not any(x.startswith('46 ') for x in t)
i = next(i for i, x in enumerate(t) if x.startswith('38 ') and 'Test' in x)
assert t[i+2] == '// SAH, HH3, coiled 12/20' and t[i+3].endswith(' // Hyponatremia, resolved') and '// Fever' not in t, t[i:i+5]
r = lambda p: (p.runs[0].font.size, p.runs[0].bold, p.paragraph_format.left_indent)
assert r(d.paragraphs[i+2]) == r(d.paragraphs[i+1]), 'problem line looks like the text around it'
print('ok')`;
  check(execFileSync(PY, ['-c', py3, path.join(dl, file3)]).toString().trim() === 'ok', 'refreshed export verified with python-docx');

  // A colleague discharged bed 33 and admitted someone else there. Refresh must not put this
  // session's bed 33 line under the new patient; it lists it to redo instead.
  await tapBed(33);
  const bed33 = await page.$eval('#bedLine', (e) => e.textContent);
  await backHome();
  const swapped = await page.evaluate(async (b64, oldLine) => {
    const zip = await JSZip.loadAsync(Uint8Array.from(atob(b64.replace(/\n/g, '')), (c) => c.charCodeAt(0)));
    const xml = await zip.file('word/document.xml').async('string');
    const esc = (t) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    if (!xml.includes(esc(oldLine))) return null;
    zip.file('word/document.xml', xml.replace(esc(oldLine), '33 Swapped, Patient 80F'));
    return zip.generateAsync({ type: 'base64' });
  }, colleague, bed33);
  check(swapped !== null, 'built a copy with a different patient in bed 33');
  await page.evaluate((t) => { navigator.clipboard.readText = async () => t; }, `synthetic-handoff\n${swapped}`);
  await page.tap('#refresh');
  await page.waitForSelector('#notice:not([hidden])');
  check(/bed 33 has a different patient line/.test(await page.$eval('#noticeItems', (e) => e.textContent)), 'refresh lists the bed 33 line instead of adding it to the new patient');
  await tapBed(33);
  check(await page.$eval('#bedLine', (e) => e.textContent) === '33 Swapped, Patient 80F', 'bed 33 shows the new patient');
  // The session's edit of bed 33 ("... on RA.") was for the old patient: not applied.
  const b33 = await blockText();
  check(!b33.some((t) => t.endsWith(' Extubated, on RA.')) && b33.some((t) => t.endsWith(' Extubated, on 2L NC.')), 'the edit for the old patient was not applied to bed 33');
  await backHome();

  // Bed views: Side 1 (31-52), Side 2 (53-72), Consults (outside 31-72), Nights (all).
  const gridBeds = () => page.$$eval('#grid .bed', (els) => els.map((e) => Number(e.dataset.bed)));
  await page.tap('#view-side2');
  let gb = await gridBeds();
  check(gb.length > 0 && gb.every((b) => b >= 53 && b <= 72), `Side 2 shows only beds 53-72 (${gb.length})`);
  await page.tap('#view-side1');
  gb = await gridBeds();
  check(gb.length > 0 && gb.every((b) => b >= 31 && b <= 52), `Side 1 shows only beds 31-52 (${gb.length})`);
  await page.tap('#view-consults');
  gb = await gridBeds();
  check(gb.every((b) => b < 31 || b > 72), `Consults shows only beds outside 31-72 (${gb.join(',') || 'none'})`);
  await page.tap('#view-nights');
  gb = await gridBeds();
  check(gb.some((b) => b <= 52) && gb.some((b) => b >= 53), 'Nights shows all beds');

  // OneDrive, with Microsoft's sign-in and Graph faked in the page.
  const od = await browser.newPage();
  await od.emulate(KnownDevices['iPhone 15 Pro']);
  od.on('pageerror', (e) => problems.push(`od: ${e.message}`));
  od.on('dialog', (d) => d.accept());
  const fixtureB64 = (await readFile(fixture)).toString('base64');
  await od.evaluateOnNewDocument((b64) => {
    localStorage.setItem('handoff.od.cfg2', JSON.stringify({ clientId: '00000000-0000-0000-0000-000000000001' }));
    localStorage.setItem('handoff.od.tok', JSON.stringify({ access: 'tok', exp: Date.now() + 3600e3, refresh: 'r' }));
    const fileBytes = () => Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
    const srv = window.__od = { cTag: 'c1', eTag: 'e1', puts: [], content: fileBytes() };
    const json = (o, status = 200) => new Response(JSON.stringify(o), { status, headers: { 'content-type': 'application/json' } });
    const meta = () => ({ id: 'I1', name: 'sign out.docx', cTag: srv.cTag, eTag: srv.eTag, lastModifiedDateTime: '2026-12-10T22:00:00Z', lastModifiedBy: { user: { displayName: 'Dr Other' } }, parentReference: { id: 'P1', driveId: 'D1' } });
    window.fetch = async (url, opts = {}) => {
      const u = String(url);
      if (u === 'https://dl.test/I1') return new Response(srv.content);
      if (u.includes('/me/drive/root/children')) return json({ value: [{ id: 'F1', name: 'Handoff Updates', folder: {}, parentReference: { driveId: 'D1' } }, { id: 'X', name: 'notes.txt', file: {}, parentReference: { driveId: 'D1' } }] });
      if (u.includes('/me/drive/sharedWithMe')) return json({ value: [] });
      if (u.includes('/drives/D1/items/F1/children')) return json({ value: [{ id: 'I1', name: 'sign out.docx', file: {}, parentReference: { driveId: 'D1' } }] });
      if (u.includes('/drives/D1/items/P1:/') && opts.method === 'PUT') {
        srv.copies = (srv.copies || []).concat(decodeURIComponent(u.split('/items/P1:/')[1].split(':')[0]));
        return json({ id: 'C1', name: srv.copies.at(-1) }, 201);
      }
      if (u.includes('/drives/D1/items/I1/content') && opts.method === 'PUT') {
        if (srv.locked) return json({ error: { code: 'resourceLocked', message: 'locked' } }, 423);
        if (opts.headers['if-match'] !== srv.eTag) return json({}, 412);
        srv.content = new Uint8Array(await opts.body.arrayBuffer());
        srv.puts.push(srv.content.length);
        srv.cTag = `c${srv.puts.length + 1}`; srv.eTag = `e${srv.puts.length + 1}`;
        return json(meta(), 200);
      }
      if (u.includes('/drives/D1/items/I1?')) return json({ ...meta(), '@microsoft.graph.downloadUrl': 'https://dl.test/I1' });
      return json({ error: { message: `unexpected ${u}` } }, 500);
    };
  }, fixtureB64);
  await od.goto(url);
  await od.waitForSelector('#odOpen');
  check(await od.$eval('#odOpen', (e) => e.textContent) === 'Open from OneDrive', 'OneDrive button on start screen');
  await od.tap('#odOpen');
  await od.waitForFunction(() => [...document.querySelectorAll('#odList button')].some((b) => b.textContent.includes('Handoff Updates')));
  check(await od.$$eval('#odList button', (bs) => bs.length) === 1, 'browser lists folders and .docx only');
  await od.tap('#odList button');
  await od.waitForFunction(() => [...document.querySelectorAll('#odList button')].some((b) => b.textContent.includes('sign out.docx')));
  await od.tap('#odList button');
  await od.waitForSelector('#loaded:not([hidden]) #grid .bed');
  check((await od.$eval('#filename', (e) => e.textContent)).startsWith('☁︎ OneDrive · sign out.docx'), 'opened sign out.docx from OneDrive');
  const odTap = async (sel) => { await od.$eval(sel, (e) => e.scrollIntoView({ block: 'center' })); await od.tap(sel); };
  await odTap('#grid .bed[data-bed="31"]');
  await od.waitForSelector('#bed:not([hidden])');
  await od.type('#text', 'Saved straight to OneDrive.');
  await od.$eval('#insert', (e) => e.click());
  await od.waitForSelector('#home:not([hidden])');
  // A second entry this shift goes onto the end of the same line.
  await odTap('#grid .bed[data-bed="31"]');
  await od.waitForSelector('#bed:not([hidden])');
  await od.type('#text', 'Afebrile');
  check((await od.$eval('#newLine', (e) => e.textContent)).endsWith('Saved straight to OneDrive. Afebrile'), 'preview shows the addition on this shift\'s line');
  await od.$eval('#insert', (e) => e.click());
  await od.waitForSelector('#home:not([hidden])');
  await odTap('#grid .bed[data-bed="31"]');
  const b31 = await od.$$eval('#block .line .text', (els) => els.map((e) => e.textContent));
  check(b31.filter((t) => /^\d{1,2}\/\d{1,2}[DN] /.test(t)).length === 1 && b31.at(-1).endsWith('Saved straight to OneDrive. Afebrile'), 'second entry appended to the same line');
  await od.$eval('#back', (e) => e.click());
  await od.waitForSelector('#home:not([hidden])');
  await new Promise((r) => setTimeout(r, 300));
  await odTap('#export');
  await od.waitForSelector('#review:not([hidden])');
  check(!(await od.$eval('#reviewSave', (e) => e.hidden)), 'review offers Save to OneDrive');
  await odTap('#reviewSave');
  await od.waitForFunction(() => document.getElementById('toast').textContent.startsWith('Saved.'));
  const saved = await od.evaluate(() => btoa(String.fromCharCode(...window.__od.content)));
  const savedPath = path.join(dl, 'od-saved.docx');
  await writeFile(savedPath, Buffer.from(saved, 'base64'));
  check(execFileSync('python3', ['-c', `import sys, docx
t = [p.text for p in docx.Document(sys.argv[1]).paragraphs]
assert any(x.endswith(' Saved straight to OneDrive. Afebrile') for x in t)
print('ok')`, savedPath]).toString().trim() === 'ok', 'OneDrive file replaced with the new entry (python-docx)');

  // Someone else saves the file in OneDrive: Save stops, loads theirs and keeps ours on top.
  await od.evaluate(() => { window.__od.cTag = 'other'; window.__od.eTag = 'eOther'; });
  await odTap('#grid .bed[data-bed="32"]');
  await od.waitForSelector('#bed:not([hidden])');
  await od.type('#text', 'Second entry.');
  await od.$eval('#insert', (e) => e.click());
  await od.waitForSelector('#home:not([hidden])');
  await new Promise((r) => setTimeout(r, 300));
  await odTap('#export');
  await od.waitForSelector('#review:not([hidden])');
  await odTap('#reviewSave');
  await od.waitForFunction(() => /Loaded the newest/.test(document.getElementById('toast').textContent));
  check(await od.evaluate(() => window.__od.puts.length) === 1, 'conflict: nothing overwritten');
  await odTap('#export');
  await od.waitForSelector('#review:not([hidden])');
  await odTap('#reviewSave');
  await od.waitForFunction(() => window.__od.puts.length === 2);
  check(true, 'after refresh, Save replaces the newer version');

  // Someone has the file open: the original can't be replaced, so a copy is saved beside it.
  await od.evaluate(() => { window.__od.locked = true; });
  await odTap('#grid .bed[data-bed="36"]');
  await od.waitForSelector('#bed:not([hidden])');
  await od.type('#text', 'Third entry.');
  await od.$eval('#insert', (e) => e.click());
  await od.waitForSelector('#home:not([hidden])');
  await new Promise((r) => setTimeout(r, 300));
  await odTap('#export');
  await od.waitForSelector('#review:not([hidden])');
  await odTap('#reviewSave');
  await od.waitForSelector('#notice:not([hidden])');
  const copies = await od.evaluate(() => window.__od.copies);
  check(copies.length === 1 && /^sign out \(Handoff \d{1,2}-\d{1,2}[DN]\)\.docx$/.test(copies[0]), `locked: copy saved beside it as "${copies[0]}"`);
  check(await od.evaluate(() => window.__od.puts.length) === 2, 'locked: original untouched');
  check((await od.$eval('#noticeText', (e) => e.textContent)).includes('open somewhere else'), 'locked: notice explains');
  await od.close();

  // Summary edit and shift change, in a fresh profile with the clock set by the test.
  const ctx2 = await browser.createBrowserContext();
  const sp = await ctx2.newPage();
  await sp.emulate(KnownDevices['iPhone 15 Pro']);
  sp.on('pageerror', (e) => problems.push(`shift: ${e.message}`));
  sp.on('dialog', (d) => d.accept());
  await sp.evaluateOnNewDocument(() => {
    const RD = Date;
    const now = () => Number(localStorage.getItem('e2e.now')) || RD.now();
    window.Date = class extends RD {
      constructor(...a) { if (a.length) super(...a); else super(now()); }
      static now() { return now(); }
    };
  });
  const setClock = (iso) => sp.evaluate((t) => localStorage.setItem('e2e.now', String(new Date(t).getTime())), iso);
  await sp.goto(url);
  await setClock('2026-12-14T17:30:00');
  await sp.reload();
  await (await sp.$('#file')).uploadFile(fixture);
  await sp.waitForSelector('#grid .bed');
  const spBed = async (n) => {
    await sp.$eval(`#grid .bed[data-bed="${n}"]`, (e) => e.click());
    await sp.waitForSelector('#bed:not([hidden])');
  };
  const spBack = async () => { await sp.$eval('#back', (e) => e.click()); await sp.waitForSelector('#home:not([hidden])'); };

  // Summary: edit after a confirm; not counted as this shift's note; undo puts it back.
  await spBed(34);
  check(await sp.$eval('#summaryText', (e) => e.textContent) === 'HPI: fake history for bed 34.', 'summary shown');
  await sp.$eval('#summaryEdit', (e) => e.click());
  check(await sp.$eval('#summaryInput', (e) => e.value) === 'HPI: fake history for bed 34.', 'summary editor holds the text');
  await sp.$eval('#summaryInput', (e) => { e.value = 'HPI: fake history, now trached.'; });
  await sp.$eval('#summarySave', (e) => e.click());
  check(await sp.$eval('#summaryText', (e) => e.textContent) === 'HPI: fake history, now trached.', 'summary updated');
  check(await sp.$$eval('#block .line .edit', (e) => e.length) === 0, 'summary not editable as a shift line');
  await spBack();
  check(await sp.$$eval('#grid .bed.done', (e) => e.length) === 0, 'summary edit does not mark the bed updated');
  // Problems too, and undo takes an added one back.
  await spBed(34);
  await sp.$eval('#probNew', (e) => e.click());
  await sp.type('#probText', 'TBI');
  await sp.$eval('#probAdd', (e) => e.click());
  check(await sp.$eval('#problems .text', (e) => e.textContent) === 'TBI', 'problem added to a bed with none');
  await spBack();
  check(await sp.$$eval('#grid .bed.done', (e) => e.length) === 0, 'a new problem does not mark the bed updated');
  await sp.$eval('#undo', (e) => e.click());
  await spBed(34);
  check(await sp.$$eval('#problems li', (e) => e.length) === 0, 'undo removes the new problem');
  await spBack();
  check(await sp.$eval('#undo', (e) => e.textContent) === 'Undo (bed 34)', 'summary edit can be undone');
  await sp.$eval('#export', (e) => e.click());
  await sp.waitForSelector('#review:not([hidden])');
  check((await sp.$eval('#reviewList', (e) => e.textContent)).includes('Edited summary'), 'review lists the summary edit');
  await sp.$eval('#reviewBack', (e) => e.click());
  await new Promise((r) => setTimeout(r, 600));
  await sp.goto(url);
  await sp.waitForSelector('#resume:not([hidden])');
  await sp.$eval('#resume', (e) => e.click());
  await sp.waitForSelector('#grid .bed');
  await spBed(34);
  check(await sp.$eval('#summaryText', (e) => e.textContent) === 'HPI: fake history, now trached.', 'summary edit survives resume');
  await spBack();
  await sp.$eval('#undo', (e) => e.click());
  await spBed(34);
  check(await sp.$eval('#summaryText', (e) => e.textContent) === 'HPI: fake history for bed 34.', 'undo restores the summary');

  // Shift change: a note at 17:30 is 12/14D. At 18:20 the app keeps 12/14D and asks.
  await sp.type('#text', 'Day note.');
  await sp.$eval('#insert', (e) => e.click());
  await sp.waitForSelector('#home:not([hidden])');
  check(await sp.$eval('#shiftAskHome', (e) => e.hidden), 'no shift question during the shift');
  await new Promise((r) => setTimeout(r, 600));
  await setClock('2026-12-14T18:20:00');
  await sp.goto(url);
  await sp.waitForSelector('#resume:not([hidden])');
  await sp.$eval('#resume', (e) => e.click());
  await sp.waitForSelector('#grid .bed');
  check(!(await sp.$eval('#shiftAskHome', (e) => e.hidden)), 'after 18:00 the home screen asks about the shift');
  check((await sp.$eval('#shiftAskHome', (e) => e.textContent)).includes('12/14D shift ended at 18:00'), 'question names the ended shift');
  check(await sp.$$eval('#grid .bed.done', (e) => e.length) === 1, 'day note still counts as this shift');
  await spBed(36);
  check(await sp.$eval('#tag', (e) => e.textContent) === '12/14D', 'late note keeps the day tag until you answer');
  await sp.$$eval('#shiftAskBed button', (bs) => bs.find((b) => b.textContent === 'Keep 12/14D').click());
  check(await sp.$eval('#shiftAskBed', (e) => e.hidden), 'question gone after Keep');
  await sp.type('#text', 'Late day note.');
  await sp.$eval('#insert', (e) => e.click());
  await sp.waitForSelector('#home:not([hidden])');
  await spBed(36);
  check((await sp.$$eval('#block .line .text', (els) => els.map((e) => e.textContent))).at(-1) === '12/14D Late day note.', 'late note tagged 12/14D');
  await spBack();
  // Next morning (more than 6 h after the day shift ended): the clock's tag, no question.
  await setClock('2026-12-15T07:00:00');
  await spBed(38);
  check(await sp.$eval('#tag', (e) => e.textContent) === '12/15D', 'next shift uses the clock');
  check(await sp.$eval('#shiftAskBed', (e) => e.hidden), 'no question once the grace period is over');
  await spBack();
  // Switch: a night note at 06:30 after choosing the new shift is tagged with the day.
  await setClock('2026-12-15T05:00:00');
  await spBed(38);
  await sp.type('#text', 'Night note.');
  await sp.$eval('#insert', (e) => e.click());
  await sp.waitForSelector('#home:not([hidden])');
  await setClock('2026-12-15T06:30:00');
  await spBed(40);
  check(await sp.$eval('#tag', (e) => e.textContent) === '12/14N', 'after 06:00 the night tag is kept');
  await sp.$$eval('#shiftAskBed button', (bs) => bs.find((b) => b.textContent === 'Switch to 12/15D').click());
  check(await sp.$eval('#tag', (e) => e.textContent) === '12/15D', 'Switch uses the new shift');

  // Reminders: add one for 07:00 on bed 40; it shows on the grid, then comes due.
  await sp.type('#remText', 'Recheck lactate');
  await sp.$eval('#remTime', (e) => { e.value = '07:00'; });
  await sp.$eval('#remAdd', (e) => e.click());
  check((await sp.$$eval('#remList li', (els) => els.map((e) => e.textContent))).join('|') === '07:00Recheck lactateDone', 'reminder listed on the bed');
  await spBack();
  check(await sp.$eval('#grid .bed[data-bed="40"] .remmark', (e) => !e.classList.contains('due')), 'grid shows a pending reminder');
  check(await sp.$eval('#dueCard', (e) => e.hidden), 'nothing due yet');
  check(!(await sp.$eval('#unsavedBar', (e) => e.hidden)), 'unsaved changes shown on the home screen');
  check(await sp.$eval('#unsavedSave', (e) => e.textContent) === 'Review & export', 'unsaved bar offers export');
  await setClock('2026-12-15T07:05:00');
  await spBed(40);
  await spBack();
  check((await sp.$eval('#dueCard', (e) => e.textContent)).includes('Bed 40: Recheck lactate'), 'due reminder listed at the top');
  check(await sp.$eval('#grid .bed[data-bed="40"] .remmark', (e) => e.classList.contains('due')), 'grid flags the due reminder');
  await sp.$$eval('#dueCard button', (bs) => bs.find((b) => b.textContent === 'Done').click());
  check(await sp.$eval('#dueCard', (e) => e.hidden), 'Done clears the reminder');
  check(await sp.$$eval('#grid .bed[data-bed="40"] .remmark', (e) => e.length) === 0, 'grid badge gone');
  // A time already past today means tomorrow.
  await spBed(40);
  await sp.type('#remText', 'Family meeting');
  await sp.$eval('#remTime', (e) => { e.value = '06:00'; });
  await sp.$eval('#remAdd', (e) => e.click());
  check((await sp.$eval('#remList', (e) => e.textContent)).startsWith('06:00 tomorrow'), 'past time goes to tomorrow');
  await spBack();
  await sp.$eval('#unsavedSave', (e) => e.click());
  await sp.waitForSelector('#review:not([hidden])');
  check(true, 'unsaved bar opens the review');

  // Candy: one per bed seen, one per note signed, out of 16.
  await sp.$eval('#reviewBack', (e) => e.click());
  await sp.waitForSelector('#home:not([hidden])');
  check((await sp.$eval('#candyText', (e) => e.textContent)).startsWith('🍬 0/16'), 'candy starts at 0/16');
  await spBed(41);
  await sp.$eval('#seenToggle', (e) => e.click());
  await spBack();
  const spHold = async (n) => sp.$eval(`#grid .bed[data-bed="${n}"]`, (e) => e.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true })));
  await spHold(41);
  await sp.waitForSelector('#bedMenu:not([hidden])');
  await sp.$eval('#menuSigned', (e) => e.click());
  await sp.waitForSelector('#home:not([hidden])');
  check(await sp.$eval('#candyText', (e) => e.textContent) === '🍬 2/16 (1 seen, 1 signed)', 'seen and signed earn 2 candies');
  check(await sp.$eval('#candyFill', (e) => e.style.width) === '12.5%', 'candy bar fills 2/16');

  // Floor orders (per patient) and night team note (day shift only), on the bed screen,
  // in the hold menu and on the grid. It is 12/15 07:05, a day shift.
  const spText = (sel) => sp.$eval(sel, (e) => e.textContent);
  const spTags = (n) => sp.$$eval(`#grid .bed[data-bed="${n}"] .tags > *`, (els) => els.map((e) => e.textContent).join(' '));
  await spBed(42);
  await sp.$eval('#floorToggle', (e) => e.click());
  await sp.$eval('#nightToggle', (e) => e.click());
  check(await spText('#floorToggle') === '✓ Floor orders' && await spText('#nightToggle') === '✓ Night team note', 'bed screen shows both marks on');
  await spBack();
  check(await spTags(42) === 'FLOOR 🌙', 'grid shows floor orders and night note');
  check(await sp.$eval('#grid .bed[data-bed="42"]', (e) => !e.classList.contains('done') && /floor orders, note written by the night team/.test(e.getAttribute('aria-label'))), 'marks are read out and do not count as an update');
  check(/1 night note(?!s)/.test(await spText('#summary')) && /1 with floor orders/.test(await spText('#summary')), 'summary counts both');
  check((await spText('#candyText')).startsWith('🍬 2/16'), 'a night note earns no candy');
  await spHold(43);
  await sp.$eval('#menuFloor', (e) => e.click());
  await spHold(43);
  await sp.$eval('#menuNight', (e) => e.click());
  check(await spTags(43) === 'FLOOR 🌙', 'both can be set from the hold menu');
  await spHold(43);
  await sp.$eval('#menuFloor', (e) => e.click());
  check(await spTags(43) === '🌙', 'floor orders cleared from the hold menu');
  // On nights the night note is neither shown nor offered; floor orders stay.
  await setClock('2026-12-15T19:00:00');
  await spBed(42);
  check(!(await sp.$eval('#nightToggle', (e) => e.hidden)), 'a day doctor staying late keeps the night note mark');
  await sp.$$eval('#shiftAskBed button', (bs) => bs.find((b) => b.textContent.startsWith('Switch')).click());
  check(await sp.$eval('#nightToggle', (e) => e.hidden), 'no night note button on a night shift');
  await spBack();
  check(await spTags(42) === 'FLOOR' && await spTags(43) === '', 'on nights only floor orders show');
  await spHold(42);
  check(await sp.$eval('#menuNight', (e) => e.hidden), 'no night note in the hold menu on a night shift');
  await sp.$eval('#menuCancel', (e) => e.click());
  await setClock('2026-12-16T13:00:00');
  await spBed(41);
  await spBack();
  check(await spTags(42) === 'FLOOR', 'next day: floor orders carry over, the night note has lapsed');
  // A new patient in the bed starts without either mark.
  await spHold(42);
  await sp.$eval('#menuNight', (e) => e.click());
  await spHold(42);
  await sp.$eval('#menuDischarge', (e) => e.click());
  await sp.$eval('#grid .bed.open[data-bed="42"]', (e) => e.click());
  await sp.$eval('#addBedText', (e) => { e.value = 'Nextpatient, Test 61F'; });
  await sp.$eval('#addBedSave', (e) => e.click());
  await sp.waitForSelector('#bed:not([hidden])');
  await spBack();
  check(await spTags(42) === '', 'a new admit clears both marks');
  await ctx2.close();

  // A note typed but never inserted is flagged before export and can be put in from the review.
  // On a computer Export writes over the file picked in the Save window.
  const ctx3 = await browser.createBrowserContext();
  const dp = await ctx3.newPage();
  dp.on('pageerror', (e) => problems.push(e.message));
  let asked = [], answer = true;
  dp.on('dialog', (d) => { asked.push(d.message()); return answer ? d.accept() : d.dismiss(); });
  await dp.evaluateOnNewDocument(() => {
    window.__saved = null; window.__fail = false;
    // As in Chrome and Edge on Windows: canShare says yes, share() refuses a .docx.
    Navigator.prototype.canShare = () => true;
    Navigator.prototype.share = async () => { throw new DOMException('Permission denied', 'NotAllowedError'); };
    window.showSaveFilePicker = async (o) => ({ name: o.suggestedName, createWritable: async () => {
      if (window.__fail) throw new DOMException('locked', 'NoModificationAllowedError');
      return { write: async (b) => { window.__saved = b; }, close: async () => {} };
    } });
  });
  await dp.goto(url);
  await (await dp.$('#file')).uploadFile(fixture);
  await dp.waitForSelector('#grid .bed');
  const click = (sel) => dp.$eval(sel, (e) => e.click());
  await click('#grid .bed[data-bed="38"]');
  await dp.type('#text', 'Typed never inserted.');
  await click('#back');
  check(await dp.$eval('#grid .bed[data-bed="38"] .mark', (e) => e.textContent) === '✎', 'grid flags a typed note');
  await click('#export');
  check((await dp.$eval('#reviewDrafts', (e) => (e.hidden ? '' : e.textContent))).includes('Typed never inserted.'), 'review lists the typed note');
  check(await dp.$eval('#reviewExport', (e) => e.hidden), 'nothing to export until it is inserted');
  await click('#reviewInsertAll');
  check(await dp.$eval('#reviewDrafts', (e) => e.hidden), 'typed note inserted from the review');
  await dp.evaluate(() => { window.__fail = true; });
  await click('#reviewExport');
  await new Promise((r) => setTimeout(r, 300));
  check(asked.some((m) => m.includes('was not saved')), 'a locked file is reported');
  await click('#reviewBack');
  check(!(await dp.$eval('#unsavedBar', (e) => e.hidden)), 'still unsaved after a failed save');
  await dp.evaluate(() => { window.__fail = false; });
  await click('#export');
  await click('#reviewExport');
  await dp.waitForSelector('#home:not([hidden])');
  check(await dp.evaluate(async () => (await (await JSZip.loadAsync(window.__saved)).file('word/document.xml').async('string')).includes('Typed never inserted.')), 'note is in the saved Word file');
  check(await dp.$eval('#unsavedBar', (e) => e.hidden), 'saved');
  // Where the Save window is blocked, Export downloads a copy and says so.
  await dp.evaluate(() => { window.showSaveFilePicker = async () => { throw new DOMException('blocked', 'SecurityError'); }; HTMLAnchorElement.prototype.click = function () { window.__dl = this.download; }; });
  await click('#export');
  await click('#reviewExport');
  await dp.waitForSelector('#home:not([hidden])');
  check(await dp.evaluate(() => window.__dl) === 'synthetic-handoff.docx' && (await dp.$eval('#toast', (e) => e.textContent)).includes('separate copy'), 'a blocked Save window falls back to a download');
  // Leaving a bed with an unsaved problem asks first.
  await click('#grid .bed[data-bed="38"]');
  await click('#probNew');
  await dp.type('#probText', 'Hyponatremia');
  asked = []; answer = false;
  await click('#back');
  check(asked.length === 1 && !(await dp.$eval('#bed', (e) => e.hidden)), 'leaving with an unsaved problem asks, and Cancel stays');
  await click('#probAdd');
  await click('#back');
  check(asked.length === 1 && !(await dp.$eval('#home', (e) => e.hidden)), 'no question once it is added');
  await ctx3.close();

  check(problems.length === 0, `no console errors${problems.length ? ': ' + problems.join(' | ') : ''}`);
} finally {
  await browser.close();
  server.close();
}
