// End-to-end check of Sync by QR code: device A shows the codes, device B reads them through
// a (fake) camera that plays a video of A's codes, then merges with the typed code.
// Needs Chrome/Chromium (CHROME_PATH) and python3 with Pillow to make the camera video.
import http from 'node:http';
import { readFile, writeFile, mkdir, rm } from 'node:fs/promises';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import puppeteer, { KnownDevices } from 'puppeteer-core';

const root = fileURLToPath(new URL('../', import.meta.url));
const docs = path.join(root, 'docs');
const fixture = path.join(root, 'fixtures/synthetic-handoff.docx');
const out = path.join(root, 'fixtures/out/e2e-sync');
const CHROME = process.env.CHROME_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';
const PY = process.env.PYTHON || (process.platform === 'win32' ? 'python' : 'python3');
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
const check = (cond, msg) => { if (!cond) throw new Error(`FAIL: ${msg}`); console.log(`ok - ${msg}`); };
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const problems = [];

await rm(out, { recursive: true, force: true });
await mkdir(out, { recursive: true });

async function device(browser, emulate) {
  const page = await browser.newPage();
  if (emulate) await page.emulate(KnownDevices['iPhone 15 Pro']);
  else await page.setViewport({ width: 1200, height: 900 });
  page.on('console', (m) => { if (m.type() === 'error') problems.push(m.text()); });
  page.on('pageerror', (e) => problems.push(e.message));
  page.on('dialog', (d) => d.accept());
  await page.goto(url);
  await (await page.$('#file')).uploadFile(fixture);
  await page.waitForSelector('#grid .bed');
  return page;
}
async function addNote(page, bed, text) {
  await page.$eval(`#grid .bed[data-bed="${bed}"]`, (e) => e.click());
  await page.waitForSelector('#bed:not([hidden])');
  await page.type('#text', text);
  await page.$eval('#insert', (e) => e.click());
  await page.waitForSelector('#home:not([hidden])');
}
const blockText = (page, bed) => page.evaluate(async (b) => {
  document.querySelector(`#grid .bed[data-bed="${b}"]`).click();
  await new Promise((r) => setTimeout(r, 300));
  const t = document.getElementById('block').textContent;
  document.getElementById('back').click();
  return t;
}, bed);
const ls = (page, key) => page.evaluate((k) => JSON.parse(localStorage.getItem(k)), key);

// ---------- device A (phone): notes, marks, then show the codes ----------
const a = await puppeteer.launch({ executablePath: CHROME, headless: true, args: ['--no-sandbox'] });
let code, framePngs;
try {
  const pa = await device(a, true);
  await addNote(pa, 40, 'Synced from phone.');
  // A problem added and then edited in the Problems box.
  await pa.$eval('#grid .bed[data-bed="43"]', (e) => e.click());
  await pa.$eval('#probNew', (e) => e.click());
  await pa.type('#probText', 'Low Na');
  await pa.$eval('#probAdd', (e) => e.click());
  await pa.$eval('#problems li button', (e) => e.click());
  await pa.$eval('#problems textarea', (e) => { e.value = 'Hyponatremia'; e.dispatchEvent(new Event('input')); });
  await pa.$eval('#problems .editRow button', (e) => e.click());
  await pa.$eval('#back', (e) => e.click());
  // Phone-only marks, as the app writes them (stamps included): seen 41 and 42, then 42 cleared.
  await pa.evaluate(() => {
    const now = Date.now();
    localStorage.setItem('handoff.seen', JSON.stringify({ 41: '12/21D' }));
    // Enough exam text (made hard to compress) that it takes several QR codes.
    const exam = {}, stamps = { 'handoff.seen|41': now, 'handoff.seen|42': now };
    for (let b = 31; b <= 60; b++) {
      exam[b] = { who: 'x', exam: Array.from({ length: 40 }, (_, i) => ((b * 7919 + i * 104729) % 9973).toString(36)).join(' '), examAt: now, examHist: [{ at: now - 3600e3, exam: `earlier exam ${b}` }] };
      stamps[`handoff.exam|${b}`] = now;
    }
    localStorage.setItem('handoff.exam', JSON.stringify(exam));
    localStorage.setItem('handoff.syncStamps', JSON.stringify(stamps));
  });
  await pa.$eval('#syncOpen', (e) => e.click());
  await pa.waitForSelector('#syncScreen:not([hidden])');
  await pa.$eval('#syncSend', (e) => e.click());
  await pa.waitForSelector('#syncSendPanel:not([hidden])');
  await pa.waitForFunction(() => document.getElementById('syncCode').textContent.length === 9);
  code = await pa.$eval('#syncCode', (e) => e.textContent);
  check(/^[A-Z2-9]{4}-[A-Z2-9]{4}$/.test(code), `sender shows a code (${code})`);
  // Each QR code as a picture, by stepping through them while paused.
  await pa.$eval('#syncPause', (e) => e.click());
  const n = await pa.evaluate(() => window.__handoffSync.frames().length);
  check(n >= 3, `payload split into ${n} QR codes`);
  framePngs = [];
  for (let i = 0; i < n; i++) {
    const shown = await pa.$eval('#syncFrameNo', (e) => e.textContent);
    const idx = Number(/QR code (\d+)/.exec(shown)[1]);
    const png = await pa.$eval('#syncQr', (c) => c.toDataURL('image/png'));
    const f = path.join(out, `frame${idx}.png`);
    await writeFile(f, Buffer.from(png.split(',')[1], 'base64'));
    framePngs.push(f);
    await pa.$eval('#syncStep', (e) => e.click());
  }
  check(!(await pa.evaluate(() => JSON.stringify(window.__handoffSync.frames()).includes('Synced'))), 'note text is not readable in the QR codes');
} finally {
  await a.close();
}

// The fake camera plays the codes one after another, as the sender's screen does.
const y4m = path.join(out, 'camera.y4m');
execFileSync(PY, ['-c', `
import sys
from PIL import Image
out, frames = sys.argv[1], sys.argv[2:]
W, H = 1280, 720
with open(out, 'wb') as f:
    f.write(b'YUV4MPEG2 W%d H%d F10:1 Ip A1:1 C420jpeg\\n' % (W, H))
    for p in frames:
        im = Image.new('RGB', (W, H), (40, 40, 40))
        q = Image.open(p).convert('RGB').resize((600, 600), Image.NEAREST)
        im.paste(q, ((W - 600) // 2, (H - 600) // 2))
        y, u, v = im.convert('YCbCr').split()
        u = u.resize((W // 2, H // 2)); v = v.resize((W // 2, H // 2))
        for _ in range(7):
            f.write(b'FRAME\\n'); f.write(y.tobytes()); f.write(u.tobytes()); f.write(v.tobytes())
`, y4m, ...framePngs]);

// ---------- device B (laptop): its own note and marks, then receive ----------
const b = await puppeteer.launch({
  executablePath: CHROME, headless: true,
  args: ['--no-sandbox', '--use-fake-ui-for-media-stream', '--use-fake-device-for-media-stream', `--use-file-for-fake-video-capture=${y4m}`],
});
try {
  const pb = await device(b, false);
  await addNote(pb, 50, 'Laptop note stays.');
  await pb.evaluate(() => {
    const old = Date.now() - 3600e3;
    // 42 was marked seen here an hour ago (the phone cleared it since); 45 only here.
    localStorage.setItem('handoff.seen', JSON.stringify({ 42: '12/21D', 45: '12/21D' }));
    localStorage.setItem('handoff.syncStamps', JSON.stringify({ 'handoff.seen|42': old, 'handoff.seen|45': old }));
  });
  await pb.$eval('#syncOpen', (e) => e.click());
  await pb.$eval('#syncRecv', (e) => e.click());
  await pb.waitForSelector('#syncRecvPanel:not([hidden])');
  await pb.waitForFunction(() => /^All \d+ QR code/.test(document.getElementById('syncStatus').textContent), { timeout: 60000 });
  check(true, `receiver read every code through the camera: ${await pb.$eval('#syncStatus', (e) => e.textContent)}`);
  check(await pb.$eval('#syncMerge', (e) => e.disabled), 'merge waits for the code');
  const wrong = code.startsWith('A') ? 'BBBB-BBBB' : 'AAAA-AAAA';
  await pb.type('#syncCodeIn', wrong);
  await pb.$eval('#syncMerge', (e) => e.click());
  await pb.waitForSelector('#syncError:not([hidden])');
  check((await pb.$eval('#syncError', (e) => e.textContent)).includes('does not match'), 'wrong code is refused');
  await pb.$eval('#syncCodeIn', (e) => { e.value = ''; });
  await pb.type('#syncCodeIn', code.toLowerCase());
  await pb.$eval('#syncMerge', (e) => e.click());
  await pb.waitForSelector('#home:not([hidden])');
  check((await blockText(pb, 40)).includes('Synced from phone.'), "phone's note is in the laptop's document");
  check((await blockText(pb, 43)).includes('// Hyponatremia'), "phone's problem is in the laptop's document");
  check((await blockText(pb, 50)).includes('Laptop note stays.'), "laptop's own note is kept");
  const seen = await ls(pb, 'handoff.seen');
  check(seen[41] && !seen[42] && seen[45], `seen marks merged by newest change (${JSON.stringify(seen)})`);
  const ex = await ls(pb, 'handoff.exam');
  check(Object.keys(ex).length === 30, 'exam data for 30 beds came across');
  check(ex[31].examHist && ex[31].examHist[0].exam === 'earlier exam 31', 'exam history came across');
  check(await pb.evaluate(() => !document.getElementById('undo').disabled), 'merge can be undone');

  // Receiving the same codes again adds nothing twice.
  await pb.$eval('#syncOpen', (e) => e.click());
  await pb.$eval('#syncRecv', (e) => e.click());
  await pb.waitForFunction(() => /^All \d+ QR code/.test(document.getElementById('syncStatus').textContent), { timeout: 60000 });
  await pb.type('#syncCodeIn', code);
  await pb.$eval('#syncMerge', (e) => e.click());
  await pb.waitForSelector('#home:not([hidden])');
  const t40 = await blockText(pb, 40);
  check(t40.split('Synced from phone.').length === 2, 'a second sync does not duplicate the note');
  const t43 = await blockText(pb, 43);
  check(t43.split('// ').length === 2 && !t43.includes('Low Na'), `a second sync does not duplicate an edited problem (${t43})`);
} finally {
  await b.close();
  server.close();
}
check(problems.length === 0, `no console errors${problems.length ? ': ' + problems.join(' | ') : ''}`);
