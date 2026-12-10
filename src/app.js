import {
  openDocx, buildDocx, detectBeds, anchorFor, insertEntry, removeEntry, paraText, blockLines,
  replaceEntry, revertReplace, deleteEntry, restoreEntry, parseDocxPayload, DOCX_MIME,
} from './core.js';
import { shiftFor, formatTag, toISODate, fromISODate } from './tag.js';
/* global JSZip */

const env = { DOMParser, XMLSerializer };
const $ = (id) => document.getElementById(id);

// Session: original bytes + the ops replayed onto them, oldest first. An op is
//   { kind: 'add', bed, line }                 new paragraph at the end of the block
//   { kind: 'edit', bed, index, prev, line }   replace paragraph `index` (in scan.paras)
//   { kind: 'delete', bed, index, prev }       remove paragraph `index`
// Replay is deterministic, so `index` finds the same paragraph again on resume.
// `undos` parallels `ops`. `mine` holds paragraphs added or edited this session.
let S = null;
let currentBed = null;
let editing = null; // { index, body } while a line on the bed screen is being edited
let override = null; // { date: Date, letter } while backfilling; null = use the clock

// ---------- persistence (IndexedDB) ----------
const DB_NAME = 'handoff', STORE = 'session', KEY = 'current';

function idb() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => req.result.createObjectStore(STORE);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function dbOp(mode, fn) {
  try {
    const db = await idb();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE, mode);
      const req = fn(tx.objectStore(STORE));
      tx.oncomplete = () => resolve(req && req.result);
      tx.onerror = () => reject(tx.error);
    });
  } catch (e) {
    console.warn('storage unavailable', e);
    return undefined;
  }
}

const loadSaved = () => dbOp('readonly', (s) => s.get(KEY));
const clearSaved = () => dbOp('readwrite', (s) => s.delete(KEY));

let saveTimer = null;
function save() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    if (!S) return;
    dbOp('readwrite', (s) => s.put({
      name: S.name, bytes: S.bytes, ops: S.ops, drafts: S.drafts, exported: S.exported, savedAt: Date.now(),
    }, KEY));
  }, 250);
}

// ---------- session ----------
async function startSession(name, bytes, ops = [], drafts = {}, exported = true) {
  const { zip, doc } = await openDocx(JSZip, bytes, env);
  const s = { name, bytes, zip, doc, ops: [], undos: [], mine: new Set(), drafts, exported, scan: detectBeds(doc), rev: 0, blob: null };
  if (!s.scan.beds.length) throw new Error('No bed lines (31–72) found in this document.');
  for (const op of ops) {
    // Sessions saved before edits existed stored plain { bed, line } entries.
    const o = op.kind ? op : { kind: 'add', bed: op.bed, line: op.line };
    s.undos.push(applyOp(s, o));
    s.ops.push(o);
  }
  S = s;
  changed();
}

function applyOp(s, op) {
  let rec;
  if (op.kind === 'add') {
    const node = insertEntry(s.doc, s.scan, op.bed, op.line);
    s.mine.add(node);
    rec = { node };
  } else {
    const old = s.scan.paras[op.index];
    if (!old || paraText(old) !== op.prev) throw new Error(`Saved edit to bed ${op.bed} no longer matches the document.`);
    const wasMine = s.mine.delete(old);
    if (op.kind === 'edit') {
      rec = { ...replaceEntry(s.doc, old, op.line), wasMine };
      s.mine.add(rec.node);
    } else {
      rec = { ...deleteEntry(old), wasMine };
    }
  }
  s.scan = detectBeds(s.doc);
  return rec;
}

function revertOp(s, op, rec) {
  if (op.kind === 'add') {
    removeEntry(rec.node);
    s.mine.delete(rec.node);
  } else if (op.kind === 'edit') {
    revertReplace(rec);
    s.mine.delete(rec.node);
    if (rec.wasMine) s.mine.add(rec.old);
  } else {
    restoreEntry(rec);
    if (rec.wasMine) s.mine.add(rec.node);
  }
  s.scan = detectBeds(s.doc);
}

// Export blob is prebuilt after every change so the Export tap can call
// navigator.share immediately (iOS rejects share() after a slow await).
function changed() {
  const s = S, rev = ++s.rev;
  s.blob = null;
  buildDocx(s.zip, s.doc, env, 'blob').then((b) => { if (s.rev === rev) s.blob = b; });
  save();
}

function doOp(op) {
  S.undos.push(applyOp(S, op));
  S.ops.push(op);
  S.exported = false;
  changed();
}

function addEntry(bed, line) {
  doOp({ kind: 'add', bed, line });
  delete S.drafts[bed];
}

function undoLast() {
  const op = S.ops.pop();
  const rec = S.undos.pop();
  if (!op) return;
  revertOp(S, op, rec);
  S.exported = S.ops.length === 0;
  changed();
  const what = { add: 'Removed', edit: 'Reverted edit', delete: 'Restored line' }[op.kind];
  toast(`${what} in bed ${op.bed}: ${op.kind === 'add' ? op.line : op.prev}`);
}

// Lines of this shift: added or edited this session, or starting with this shift's tag
// (the clock's, or the override's while backfilling). Only these can be edited, so a
// reopened export from earlier in the shift is editable and older notes are not.
function shiftTags() {
  const clock = shiftFor(new Date());
  const tags = [formatTag(clock.date, clock.letter)];
  if (override) tags.push(formatTag(override.date, override.letter));
  return tags;
}

function isMine(line, tags = shiftTags()) {
  return S.mine.has(line.para) || tags.some((t) => line.text.startsWith(`${t} `));
}

function ownLines(bed) {
  const tags = shiftTags();
  return blockLines(S.scan, bed).filter((l) => isMine(l, tags));
}

// ---------- tag ----------
function currentShift() {
  return override || shiftFor(new Date());
}

function currentTag() {
  const s = currentShift();
  return formatTag(s.date, s.letter);
}

// ---------- UI: home ----------
function show(screen) {
  $('home').hidden = screen !== 'home';
  $('bed').hidden = screen !== 'bed';
  $('homeBar').hidden = screen !== 'home' || !S;
  window.scrollTo(0, 0);
}

function renderHome() {
  $('start').hidden = !!S;
  $('loaded').hidden = !S;
  $('error').hidden = true;
  if (!S) { show('home'); return; }

  $('filename').textContent = S.name;
  const beds = S.scan.beds.map((b) => b.bed);
  const done = beds.filter((b) => ownLines(b).length).length;
  $('summary').innerHTML = '';
  $('summary').append(
    pill('done', `${done} updated`),
    pill('todo', `${beds.length - done} not updated`),
  );
  if (S.scan.missing.length) $('summary').append(pill('miss', `${S.scan.missing.length} missing`));

  const grid = $('grid');
  grid.innerHTML = '';
  for (const b of beds) {
    const n = ownLines(b).length;
    const btn = document.createElement('button');
    btn.className = 'bed' + (n ? ' done' : '');
    btn.textContent = b;
    btn.dataset.bed = b;
    btn.setAttribute('aria-label', `Bed ${b}, ${n ? `${n} entr${n > 1 ? 'ies' : 'y'}` : 'not updated'}`);
    if (n) {
      const m = document.createElement('span');
      m.className = 'mark';
      m.textContent = n > 1 ? `✓${n}` : '✓';
      btn.append(m);
    }
    btn.onclick = () => openBed(b);
    grid.append(btn);
  }

  $('missing').hidden = !S.scan.missing.length;
  $('missingChips').innerHTML = '';
  for (const m of S.scan.missing) {
    const c = document.createElement('span');
    c.className = 'chip';
    c.textContent = m;
    $('missingChips').append(c);
  }

  const last = S.ops[S.ops.length - 1];
  $('undo').disabled = !last;
  $('undo').textContent = last ? `Undo (bed ${last.bed})` : 'Undo';
  $('export').disabled = !S.ops.length;
  show('home');
}

function pill(cls, text) {
  const s = document.createElement('span');
  s.className = `pill ${cls}`;
  s.textContent = text;
  return s;
}

async function renderStart() {
  const saved = await loadSaved();
  const btn = $('resume');
  btn.hidden = !saved;
  if (saved) {
    const n = (saved.ops || saved.entries).length;
    const when = new Date(saved.savedAt).toLocaleString([], { month: 'numeric', day: 'numeric', hour: 'numeric', minute: '2-digit' });
    btn.textContent = `Resume ${saved.name} (${n} change${n === 1 ? '' : 's'}, ${when})`;
    btn.onclick = () => run(async () => {
      await startSession(saved.name, saved.bytes, saved.ops || saved.entries, saved.drafts || {}, saved.exported);
      renderHome();
    });
  }
}

// ---------- UI: bed ----------
function openBed(bed) {
  currentBed = bed;
  editing = null;
  const b = S.scan.beds.find((x) => x.bed === bed);
  $('bedTitle').textContent = `Bed ${bed}`;
  $('bedLine').textContent = paraText(b.para);
  $('text').value = S.drafts[bed] || '';
  $('overridePanel').hidden = !override;
  renderBed();
  show('bed');
  // Focus inside the tap handler so iOS raises the keyboard, but keep the bed number and
  // patient line in view: iOS otherwise scrolls the page down to the textarea.
  $('text').focus({ preventScroll: true });
  holdTop();
}

// iOS scrolls the focused field into view as the keyboard slides up, after focus() returns.
// Pull the page back to the top for the length of that animation; a touch by the user ends it.
function holdTop(ms = 800) {
  const top = () => window.scrollTo(0, 0);
  const vv = window.visualViewport;
  const stop = () => {
    clearTimeout(timer);
    window.removeEventListener('scroll', top);
    vv?.removeEventListener('resize', top);
    vv?.removeEventListener('scroll', top);
    window.removeEventListener('touchstart', stop);
  };
  window.addEventListener('scroll', top);
  vv?.addEventListener('resize', top);
  vv?.addEventListener('scroll', top);
  window.addEventListener('touchstart', stop, { passive: true });
  const timer = setTimeout(stop, ms);
  top();
}

function renderBed() {
  renderPreview();
  renderBlock();
}

function renderPreview() {
  const tag = currentTag();
  $('tag').textContent = tag;
  $('tag').classList.toggle('override', !!override);
  $('tagEdit').textContent = override ? 'Override on' : 'Change';
  const s = currentShift();
  $('ovDate').value = toISODate(s.date);
  $('ovD').setAttribute('aria-pressed', s.letter === 'D');
  $('ovN').setAttribute('aria-pressed', s.letter === 'N');

  const anchor = anchorFor(S.scan, currentBed);
  $('prevLine').textContent = anchor.text;
  const text = $('text').value.trim();
  $('newLine').textContent = text ? `${tag} ${text}` : `${tag} …`;
  $('insert').disabled = !text;
}

const TAG_RE = /^(\d{1,2}\/\d{1,2}[DN]) ([\s\S]*)$/;

// The whole block. This shift's lines carry an Edit button; one at a time opens inline.
function renderBlock() {
  const list = $('block');
  list.innerHTML = '';
  const lines = blockLines(S.scan, currentBed);
  const tags = shiftTags();
  $('blockEmpty').hidden = lines.length > 0;
  for (const l of lines) {
    const li = document.createElement('li');
    const mine = isMine(l, tags);
    li.className = 'line' + (mine ? ' mine' : '');
    if (editing && editing.index === l.index) {
      li.append(editor(l));
    } else {
      const span = document.createElement('span');
      span.className = 'text';
      span.textContent = l.text;
      li.append(span);
      if (mine) {
        const b = document.createElement('button');
        b.className = 'link edit';
        b.textContent = 'Edit';
        b.setAttribute('aria-label', `Edit: ${l.text}`);
        b.onclick = () => {
          const m = TAG_RE.exec(l.text);
          editing = { index: l.index, body: m ? m[2] : l.text };
          renderBlock();
          const ta = list.querySelector('textarea');
          ta.focus();
          ta.setSelectionRange(ta.value.length, ta.value.length);
        };
        li.append(b);
      }
    }
    list.append(li);
  }
}

function editor(l) {
  const m = TAG_RE.exec(l.text);
  const tag = m ? m[1] : '';
  const box = document.createElement('div');
  box.className = 'editor';
  if (tag) {
    const t = document.createElement('div');
    t.className = 'tag';
    t.textContent = tag;
    box.append(t);
  }
  const ta = document.createElement('textarea');
  ta.className = 'editText';
  ta.value = editing.body;
  ta.setAttribute('autocapitalize', 'sentences');
  const save = button('Save', 'primary');
  const del = button('Delete');
  const cancel = button('Cancel');
  const sync = () => { save.disabled = !ta.value.trim() || ta.value.trim() === (m ? m[2] : l.text).trim(); };
  ta.oninput = () => { editing.body = ta.value; sync(); };
  sync();
  save.onclick = () => {
    const body = ta.value.trim();
    const line = tag ? `${tag} ${body}` : body;
    doOp({ kind: 'edit', bed: currentBed, index: l.index, prev: l.text, line });
    editing = null;
    toast(`Edited bed ${currentBed}`);
    renderBed();
  };
  del.onclick = () => {
    if (!confirm(`Delete this line from bed ${currentBed}?\n\n${l.text}`)) return;
    doOp({ kind: 'delete', bed: currentBed, index: l.index, prev: l.text });
    editing = null;
    toast(`Deleted from bed ${currentBed}`);
    renderBed();
  };
  cancel.onclick = () => { editing = null; renderBlock(); };
  const row = document.createElement('div');
  row.className = 'editRow';
  row.append(save, del, cancel);
  box.append(ta, row);
  return box;
}

function button(text, cls = '') {
  const b = document.createElement('button');
  b.textContent = text;
  if (cls) b.className = cls;
  return b;
}

function setOverride(date, letter) {
  override = { date, letter };
  renderBed();
}

// ---------- export ----------
async function exportDoc() {
  const blob = S.blob || await buildDocx(S.zip, S.doc, env, 'blob');
  // Same name as the file that was opened, so saving it back over the original replaces it.
  const name = S.name;
  const file = new File([blob], name, { type: DOCX_MIME });
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try {
      await navigator.share({ files: [file] });
    } catch (e) {
      if (e.name === 'AbortError') return;
      if (e.name === 'NotAllowedError') { S.blob = blob; toast('Ready. Tap Export again.'); return; }
      throw e;
    }
  } else {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.append(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  }
  S.exported = true;
  save();
  toast(`Exported ${name}. Choose "Save Handoff" in the share sheet to replace the file. Check it before relying on it.`);
}

// ---------- helpers ----------
let toastTimer = null;
function toast(msg) {
  const t = $('toast');
  t.textContent = msg;
  t.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { t.hidden = true; }, 3500);
}

async function run(fn) {
  try {
    await fn();
  } catch (e) {
    console.error(e);
    $('error').textContent = e.message || String(e);
    $('error').hidden = false;
    show('home');
  }
}

function confirmDiscard() {
  return !S || S.exported || confirm('You have entries that have not been exported. Discard them?');
}

// ---------- wiring ----------
$('open').onclick = () => $('file').click();
$('openOther').onclick = () => { if (confirmDiscard()) $('file').click(); };
$('file').onchange = () => run(async () => {
  const f = $('file').files[0];
  $('file').value = '';
  if (!f) return;
  const bytes = await f.arrayBuffer();
  await startSession(f.name, bytes);
  renderHome();
});

// Paste: the "Send to Handoff" Shortcut (shared from Word) leaves the document on the clipboard.
async function pasteDoc() {
  if (!confirmDiscard()) return;
  if (!navigator.clipboard || !navigator.clipboard.readText) throw new Error('This browser cannot read the clipboard. Use Open handoff .docx instead.');
  const { name, bytes } = parseDocxPayload(await navigator.clipboard.readText());
  await startSession(name, bytes);
  renderHome();
  toast(`Opened ${name} from Word.`);
}
$('paste').onclick = () => run(pasteDoc);
$('pasteOther').onclick = () => run(pasteDoc);

$('clearAll').onclick = () => run(async () => {
  if (!confirmDiscard()) return;
  S = null;
  override = null;
  await clearSaved();
  await renderStart();
  renderHome();
  toast('Cleared from this device.');
});

$('undo').onclick = () => { undoLast(); renderHome(); };
$('export').onclick = () => run(exportDoc);

$('back').onclick = () => renderHome();
$('text').oninput = () => {
  const v = $('text').value;
  if (v.trim()) S.drafts[currentBed] = v; else delete S.drafts[currentBed];
  save();
  renderPreview();
};
$('insert').onclick = () => {
  const text = $('text').value.trim();
  if (!text) return;
  addEntry(currentBed, `${currentTag()} ${text}`);
  toast(`Added to bed ${currentBed}`);
  renderHome();
};

$('tagEdit').onclick = () => {
  $('overridePanel').hidden = !$('overridePanel').hidden;
};
$('ovDate').onchange = () => {
  if ($('ovDate').value) setOverride(fromISODate($('ovDate').value), currentShift().letter);
};
$('ovD').onclick = () => setOverride(currentShift().date, 'D');
$('ovN').onclick = () => setOverride(currentShift().date, 'N');
$('ovReset').onclick = () => { override = null; editing = null; $('overridePanel').hidden = true; renderBed(); };

if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
if ('serviceWorker' in navigator && location.protocol === 'https:') {
  navigator.serviceWorker.register('sw.js').catch((e) => console.warn('sw', e));
}

renderHome();
renderStart();
