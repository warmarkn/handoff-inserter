// End-to-end check of docs/index.html in headless Chrome with iPhone emulation.
// Loads the synthetic fixture, inserts entries, undoes, exports, resumes after reload,
// then verifies the exported .docx with python-docx.
import http from 'node:http';
import { readFile, mkdir, readdir, rm } from 'node:fs/promises';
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
const check = (cond, msg) => { if (!cond) throw new Error(`FAIL: ${msg}`); console.log(`ok - ${msg}`); };

try {
  const page = await browser.newPage();
  await page.emulate(KnownDevices['iPhone 15 Pro']);
  page.on('console', (m) => { if (m.type() === 'error') problems.push(m.text()); });
  page.on('pageerror', (e) => problems.push(e.message));
  page.on('dialog', (d) => d.accept());
  // Desktop Chrome has no file share sheet; force the download fallback.
  await page.evaluateOnNewDocument(() => { delete Navigator.prototype.canShare; });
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
  };

  await tapBed(33);
  await new Promise((r) => setTimeout(r, 300));
  check(await page.evaluate(() => window.scrollY === 0 && document.getElementById('bedTitle').getBoundingClientRect().top >= 0),
    'opening a bed keeps the bed title in view');
  await page.waitForSelector('#bed:not([hidden])');
  check(await page.$eval('#prevLine', (e) => e.textContent) === 'HPI: fake history for bed 33.', 'preview shows last body line');
  await page.type('#text', 'Extubated, tolerating RA.');
  const preview = await page.$eval('#newLine', (e) => e.textContent);
  check(/^\d{1,2}\/\d{1,2}[DN] Extubated, tolerating RA\.$/.test(preview), `preview line "${preview}"`);
  await page.tap('#insert');
  await page.waitForSelector('#home:not([hidden])');
  check(await page.$$eval('#grid .bed.done', (e) => e.length) === 1, 'bed 33 marked updated');

  // Reopen bed 33: the whole block is listed and only this session's line is editable.
  const blockText = () => page.$$eval('#block .line .text', (els) => els.map((e) => e.textContent));
  await tapBed(33);
  const lines = await blockText();
  check(lines.length >= 2 && lines.at(-2) === 'HPI: fake history for bed 33.' && lines.at(-1).endsWith(' Extubated, tolerating RA.'), `full block shown (${lines.length} lines)`);
  check(await page.$$eval('#block .line .edit', (e) => e.length) === 1, 'only the new line has Edit');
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
  await page.tap('#insert');
  await page.waitForSelector('#home:not([hidden])');

  // Insert then undo on bed 52 (table).
  await tapBed(52);
  await page.type('#text', 'Will be undone');
  await page.tap('#insert');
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

  await new Promise((r) => setTimeout(r, 300));
  await page.tap('#export');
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
  check(execFileSync('python3', ['-c', py, path.join(dl, file)]).toString().trim() === 'ok', 'exported docx verified with python-docx');

  await page.tap('#export');
  await page.waitForFunction((n) => document.getElementById('toast').textContent.includes(`Exported ${n}.`), {}, file);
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
  check(await page.$eval('#filename', (e) => e.textContent) === 'synthetic-handoff.docx', 'Paste from Word opens the shared document');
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
  check(execFileSync('python3', ['-c', py2, path.join(dl, file2)]).toString().trim() === 'ok', 'edit of earlier export verified with python-docx');

  check(problems.length === 0, `no console errors${problems.length ? ': ' + problems.join(' | ') : ''}`);
} finally {
  await browser.close();
  server.close();
}
