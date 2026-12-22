import {
  openDocx, buildDocx, detectBeds, anchorFor, insertEntry, removeEntry, paraText, blockLines,
  replaceEntry, revertReplace, deleteEntry, restoreEntry, parseDocxPayload, resolveOp, insertBed, removeBed, dischargeBed, restoreBed, docModified, moveBed, unmoveBed,
  problemLines, problemText, insertProblem, editEntry,
  BED_MIN, BED_MAX, DOCX_MIME,
} from './core.js';
import { shiftFor, formatTag, makeTag, toISODate, fromISODate, prevShift, liveMarkTags, lineTag, recentLines, imagingLines, saveExam } from './tag.js';
import * as OD from './onedrive.js';
import * as SYNC from './sync.js';
/* global qrcode, jsQR */
/* global JSZip */

const env = { DOMParser, XMLSerializer };
const $ = (id) => document.getElementById(id);

// Session: original bytes + the ops replayed onto them, oldest first. An op is
//   { kind: 'add', bed, line, bedLine }               new paragraph at the end of the block
// Changes made in the Problems box also carry `problem: true` (summary edits: `summary: true`).
//   { kind: 'edit', bed, index, prev, line, bedLine } replace paragraph `index` (in scan.paras)
//   { kind: 'delete', bed, index, prev, bedLine }     remove paragraph `index`
// bedLine is the patient's bed line when the change was made, so Refresh from Word never
// puts a change under a different patient (see resolveOp).
//   { kind: 'bed', bed, line }                 admit: a new bed line (line starts with the number)
//   { kind: 'discharge', bed, line, count }    remove the whole block; line = its bed line,
//                                              count = its lines (for the review screen)
//   { kind: 'move', bed, to, prev, line }      move the patient and their lines from bed to
//                                              `to`; prev / line = old / new bed line
// Replay is deterministic, so `index` finds the same paragraph again on resume.
// `undos` parallels `ops`. `mine` holds paragraphs added or edited this session.
let S = null;
let currentBed = null;
let editing = null; // { index, body } while a line on the bed screen is being edited
let override = null; // { date: Date, letter } while backfilling; null = use the clock
let syncSend = null; // sending by QR code: { frames, i, timer, paused }
let syncRecv = null; // receiving: { stream, timer, detector, collector }
let probEdit = null; // { para, body } while a line in the Problems box is being edited
let summaryLine = null; // the bed's summary line ({ index, text }) shown on the bed screen

// Bed numbers outside 31–72 that the user added. Kept on the phone (numbers only, no PHI)
// so the same beds are found again when the document is reopened on a later shift.
const LS_EXTRA = 'handoff.extraBeds';
const extraBeds = () => new Set(readLS(LS_EXTRA, []));
function rememberBed(bed) {
  if (bed >= BED_MIN && bed <= BED_MAX) return;
  const e = extraBeds();
  e.add(bed);
  writeLS(LS_EXTRA, [...e].sort((a, b) => a - b));
}
const scanDoc = (doc) => detectBeds(doc, extraBeds());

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
      tx.onabort = () => reject(tx.error || new Error('transaction aborted'));
    });
  } catch (e) {
    console.warn('storage unavailable', e);
    // A failed save means Resume would bring back an older state (or nothing): say so.
    if (mode === 'readwrite' && !storageWarned) {
      storageWarned = true;
      toast('Could not save the session on this phone. Export soon: if iOS closes the app, unexported changes are lost.');
    }
    return undefined;
  }
}
let storageWarned = false;

const loadSaved = () => dbOp('readonly', (s) => s.get(KEY));
const clearSaved = () => dbOp('readwrite', (s) => s.delete(KEY));

let saveTimer = null;
function save() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(flushSave, 250);
}
function flushSave() {
  clearTimeout(saveTimer);
  saveTimer = null;
  if (!S) return;
  dbOp('readwrite', (s) => s.put({
    name: S.name, bytes: S.bytes, ops: S.ops, drafts: S.drafts, exported: S.exported, notice: S.notice, od: S.od || null, savedAt: Date.now(),
    unsavedSince: S.unsavedSince || null,
  }, KEY));
}
// iOS can close a backgrounded app without warning: write a pending save at once.
const flushIfPending = () => { if (saveTimer) flushSave(); };
document.addEventListener('visibilitychange', () => {
  if (document.hidden) { flushIfPending(); return; }
  // Back from the background, maybe past a shift change: show the right tag and question.
  if (S && !$('home').hidden) renderHome();
  else if (S && !$('bed').hidden && !editing) renderPreview();
});
window.addEventListener('pagehide', flushIfPending);

// ---------- session ----------
async function startSession(name, bytes, ops = [], drafts = {}, exported = true, notice = null) {
  const { zip, doc } = await openDocx(JSZip, bytes, env);
  const s = { name, bytes, zip, doc, ops: [], undos: [], mine: new Set(), drafts, exported, notice, scan: scanDoc(doc), rev: 0, blob: null };
  s.modified = await docModified(zip);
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

// Put this session's changes on top of a newer copy of the document (someone else may have
// edited the shared file since it was opened). Changes the newer copy already has, from an
// earlier export, are skipped; changes that no longer fit are reported, not guessed at.
// Returns false if the user backs out (a different file, or an older copy).
async function rebase(name, bytes) {
  const old = S;
  const { zip, doc } = await openDocx(JSZip, bytes, env);
  const s = { name, bytes, zip, doc, ops: [], undos: [], mine: new Set(), drafts: old.drafts, exported: true, scan: scanDoc(doc), rev: 0, blob: null, od: old.od };
  if (!s.scan.beds.length) throw new Error('No bed lines (31–72) found in this document.');
  s.modified = await docModified(zip);
  // Exporting replaces the file with the name of the copy loaded here, so a different file
  // or an older copy would overwrite the wrong document or someone else's newer changes.
  if (name !== old.name && !confirm(`This copy is "${name}", but you have "${old.name}" open.\n\nPut your changes on "${name}"? Export would then replace "${name}".`)) return false;
  if (old.modified && s.modified && s.modified < old.modified
    && !confirm(`This copy was last saved ${when(s.modified)}, before the one you have open (${when(old.modified)}). Exporting it could overwrite newer changes.\n\nUse this older copy anyway?`)) return false;
  const used = new Set();
  const failed = [];
  const checks = [];
  let present = 0;
  old.ops.forEach((op, i) => {
    const r = resolveOp(s.scan, op, used, old.ops.slice(i + 1));
    if (r.status === 'apply') {
      const rec = applyOp(s, r.op);
      if (r.op.kind === 'add' || r.op.kind === 'bed') used.add(rec.node);
      if (r.op.kind === 'discharge' && r.op.count > (op.count || 0)) {
        const extra = r.op.count - (op.count || 0);
        checks.push(`Discharging bed ${op.bed} also removed ${extra} line${extra === 1 ? '' : 's'} added in the newer copy. Undo if they should stay.`);
      }
      s.undos.push(rec);
      s.ops.push(r.op);
    } else if (r.status === 'present') {
      if (r.para && isNote(op)) s.mine.add(r.para);
      present++;
    } else {
      failed.push(`${r.reason}: ${op.line || op.prev}`);
    }
  });
  // A typed note that was never inserted stays with its patient too.
  s.drafts = { ...old.drafts };
  for (const [bed, text] of Object.entries(old.drafts)) {
    const lineIn = (x) => { const b = x.scan.beds.find((y) => y.bed === Number(bed)); return b ? paraText(b.para) : null; };
    if (!text.trim() || lineIn(s) === lineIn(old)) continue;
    delete s.drafts[bed];
    failed.push(`bed ${bed} has a different patient line in the newer copy, so your typed note was not kept there: ${text.trim()}`);
  }
  s.exported = s.ops.length === 0;
  s.unsavedSince = s.exported ? null : (old.unsavedSince || Date.now());
  S = s;
  editing = null;
  changed();
  const n = s.ops.length;
  const parts = [`Loaded the newest ${name}.`];
  parts.push(n ? `Put back ${n} change${n === 1 ? '' : 's'} of yours.` : 'All your changes are already in it.');
  if (present && n) parts.push(`${present} ${present === 1 ? 'was' : 'were'} already in it.`);
  const items = [...failed, ...checks];
  const text = failed.length ? `${parts.join(' ')} These could not be put back, so redo them by hand:` : `${parts.join(' ')} Check:`;
  S.notice = items.length ? { text, items } : null;
  save();
  toast(parts.join(' '));
  return true;
}

const when = (d) => d.toLocaleString([], { month: 'numeric', day: 'numeric', hour: 'numeric', minute: '2-digit' });

// Changes to the summary or the problem list aren't a note for this shift: they don't mark
// the bed updated.
const isNote = (op) => !op.summary && !op.problem;

function applyOp(s, op) {
  let rec;
  if (op.kind === 'add' || op.kind === 'bed') {
    if (op.kind === 'bed') rememberBed(op.bed);
    const node = (op.kind === 'bed' ? insertBed : op.problem ? insertProblem : insertEntry)(s.doc, s.scan, op.bed, op.line);
    if (isNote(op)) s.mine.add(node);
    rec = { node };
  } else if (op.kind === 'move') {
    rememberBed(op.to);
    const b = s.scan.beds.find((x) => x.bed === op.bed);
    if (!b || paraText(b.para) !== op.prev) throw new Error(`Saved move of bed ${op.bed} no longer matches the document.`);
    rec = moveBed(s.doc, s.scan, op.bed, op.to, op.line);
    // Lines of this session move with the patient (the copies replace them in the document).
    const old = blockLines(s.scan, op.bed).map((l) => l.para);
    const copies = rec.copies.filter((c) => paraText(c).trim());
    rec.mine = [];
    if (copies.length === old.length) {
      old.forEach((p, i) => { if (s.mine.delete(p)) { s.mine.add(copies[i]); rec.mine.push([p, copies[i]]); } });
    }
  } else if (op.kind === 'discharge') {
    const b = s.scan.beds.find((x) => x.bed === op.bed);
    if (!b || paraText(b.para) !== op.line) throw new Error(`Saved discharge of bed ${op.bed} no longer matches the document.`);
    rec = dischargeBed(s.doc, s.scan, op.bed);
  } else {
    const old = s.scan.paras[op.index];
    if (!old || paraText(old) !== op.prev) throw new Error(`Saved edit to bed ${op.bed} no longer matches the document.`);
    const wasMine = s.mine.delete(old);
    if (op.kind === 'edit') {
      rec = { ...(op.problem ? editEntry : replaceEntry)(s.doc, old, op.line), wasMine };
      if (isNote(op) || (op.problem && wasMine)) s.mine.add(rec.node);
    } else {
      rec = { ...deleteEntry(old), wasMine };
    }
  }
  s.scan = scanDoc(s.doc);
  return rec;
}

function revertOp(s, op, rec) {
  if (op.kind === 'add' || op.kind === 'bed') {
    (op.kind === 'bed' ? removeBed : removeEntry)(rec.node);
    s.mine.delete(rec.node);
  } else if (op.kind === 'discharge') {
    restoreBed(rec);
  } else if (op.kind === 'move') {
    unmoveBed(rec);
    for (const [was, now] of rec.mine || []) { s.mine.delete(now); s.mine.add(was); }
  } else if (op.kind === 'edit') {
    revertReplace(rec);
    s.mine.delete(rec.node);
    if (rec.wasMine) s.mine.add(rec.old);
  } else {
    restoreEntry(rec);
    if (rec.wasMine) s.mine.add(rec.node);
  }
  s.scan = scanDoc(s.doc);
}

// Export blob is prebuilt after every change so the Export tap can call
// navigator.share immediately (iOS rejects share() after a slow await).
function changed() {
  const s = S, rev = ++s.rev;
  s.blob = null;
  s.changedAt = new Date();
  buildDocx(s.zip, s.doc, env, 'blob', s.changedAt).then((b) => { if (s.rev === rev) s.blob = b; });
  save();
}

function doOp(op) {
  S.undos.push(applyOp(S, op));
  S.ops.push(op);
  if (S.exported || !S.unsavedSince) S.unsavedSince = Date.now();
  S.exported = false;
  noteActivity();
  changed();
}

// The patient's bed line, recorded with each change to that bed's lines.
const bedLineOf = (bed) => paraText(S.scan.beds.find((b) => b.bed === bed).para);

function addEntry(bed, line) {
  doOp({ kind: 'add', bed, line, bedLine: bedLineOf(bed) });
  delete S.drafts[bed];
}

// The bed's line from the current shift (same tag), if it already has one: new text is added
// to the end of it instead of starting another line. The last one, if there are several.
function shiftLine(bed, tag = currentTag()) {
  return blockLines(S.scan, bed).filter((l) => l.text.startsWith(`${tag} `)).at(-1) || null;
}
const joinEntry = (prev, text) => `${prev.trimEnd()}${/[.!?:;,]$/.test(prev.trimEnd()) ? '' : '.'} ${text}`;

// Adds `text` for the bed: appended to this shift's line, or a new tagged line.
function addText(bed, text) {
  const tag = currentTag();
  const l = shiftLine(bed, tag);
  if (!l) { addEntry(bed, `${tag} ${text}`); return 'added'; }
  doOp({ kind: 'edit', bed, index: l.index, prev: l.text, line: joinEntry(l.text, text), bedLine: bedLineOf(bed) });
  delete S.drafts[bed];
  return 'appended';
}

// Notes typed in a bed's box but never inserted: they are not in the document, so an export
// would leave them out. Oldest bed number first; `inDoc` is false if the bed is gone.
function pendingDrafts() {
  const inDoc = new Set(S.scan.beds.map((b) => b.bed));
  const open = new Set(openBeds());
  return Object.entries(S.drafts).map(([bed, text]) => ({ bed: Number(bed), text: text.trim(), inDoc: inDoc.has(Number(bed)) }))
    .filter((d) => d.text && !open.has(d.bed)).sort((a, b) => a.bed - b.bed);
}
const hasDraft = (bed) => !!(S.drafts[bed] || '').trim();

function undoLast() {
  const op = S.ops.pop();
  const rec = S.undos.pop();
  if (!op) return;
  revertOp(S, op, rec);
  S.exported = S.ops.length === 0;
  if (S.exported) S.unsavedSince = null;
  changed();
  if (op.kind === 'bed') { toast(`Undid admission to bed ${op.bed}`); return; }
  if (op.kind === 'discharge') { toast(`Put back bed ${op.bed}: ${op.line}`); return; }
  if (op.kind === 'move') { movePhoneData(op.to, op.bed); toast(`Moved the patient back to bed ${op.bed}`); return; }
  const what = op.summary ? 'Put back summary' : op.problem ? { add: 'Removed problem', edit: 'Reverted problem', delete: 'Restored problem' }[op.kind] : { add: 'Removed', edit: 'Reverted edit', delete: 'Restored line' }[op.kind];
  toast(`${what} in bed ${op.bed}: ${op.kind === 'add' ? op.line : op.prev}`);
}

// Lines of this shift: added or edited this session, or starting with this shift's tag
// (the clock's, or the override's while backfilling). Only these can be edited, so a
// reopened export from earlier in the shift is editable and older notes are not.
function shiftTags() {
  const clock = shiftFor(new Date()), base = baseShift();
  const tags = [formatTag(clock.date, clock.letter), formatTag(base.date, base.letter)];
  if (override) tags.push(formatTag(override.date, override.letter));
  return [...new Set(tags)];
}

// Shift change. The shift you were working (the one your last change or mark was made in)
// is kept after 18:00/06:00, so a late note for the day still gets the day's tag. The app
// asks once (banner on the home and bed screens); until you answer, it keeps your shift.
// It goes back to the clock MARK_GRACE_HOURS after that shift ends, or when you switch.
const LS_SHIFT = 'handoff.shift', LS_SHIFT_ANSWER = 'handoff.shiftAnswer';
const tagOf = (x) => formatTag(x.date, x.letter);
function endedShift(now = new Date()) {
  const w = readLS(LS_SHIFT, null);
  if (!w || !w.date) return null;
  const ws = { date: fromISODate(w.date), letter: w.letter };
  const t = tagOf(ws);
  if (t !== tagOf(prevShift(shiftFor(now))) || !liveMarkTags(now).includes(t)) return null;
  return ws;
}
function shiftChoice(ws) {
  const a = readLS(LS_SHIFT_ANSWER, null);
  return a && a.tag === tagOf(ws) ? a.choice : null;
}
// The shift for new notes and marks when no override is on.
function baseShift(now = new Date()) {
  const ws = endedShift(now);
  return ws && shiftChoice(ws) !== 'switch' ? ws : shiftFor(now);
}
function noteActivity() {
  if (override) return;
  const b = baseShift();
  writeLS(LS_SHIFT, { date: toISODate(b.date), letter: b.letter });
}
function renderShiftAsk() {
  const ws = endedShift();
  const ask = !!ws && !shiftChoice(ws) && !override;
  for (const id of ['shiftAskHome', 'shiftAskBed']) {
    const el = $(id);
    el.hidden = !ask;
    el.innerHTML = '';
    if (!ask) continue;
    const t = tagOf(ws), now = makeTagNow();
    const p = document.createElement('p');
    p.textContent = `Your ${t} shift ended at ${ws.letter === 'D' ? '18:00' : '06:00'}. New notes are still tagged ${t}.`;
    const keep = button(`Keep ${t}`, 'primary');
    const sw = button(`Switch to ${now}`);
    const answer = (choice) => () => {
      writeLS(LS_SHIFT_ANSWER, { tag: t, choice });
      if (choice === 'switch') noteActivity();
      if (!$('bed').hidden) renderBed(); else renderHome();
    };
    keep.onclick = answer('keep');
    sw.onclick = answer('switch');
    const row = document.createElement('div');
    row.className = 'editRow';
    row.append(keep, sw);
    el.append(p, row);
  }
}
const makeTagNow = () => tagOf(shiftFor(new Date()));

function isMine(line, tags = shiftTags()) {
  return S.mine.has(line.para) || tags.some((t) => line.text.startsWith(`${t} `));
}

function ownLines(bed, tags = shiftTags()) {
  return blockLines(S.scan, bed).filter((l) => isMine(l, tags));
}

// Beds marked empty for a shift: { bed: clock tag when marked }. Only bed numbers, no PHI,
// so localStorage. A mark lapses 6 hours after the end of the shift it was made in.
const LS_EMPTY = 'handoff.empty', LS_PHRASES = 'handoff.phrases';
function readLS(key, fallback) {
  try { return JSON.parse(localStorage.getItem(key)) ?? fallback; } catch { return fallback; }
}
function setLS(key, value) {
  try { localStorage.setItem(key, JSON.stringify(value)); } catch (e) { console.warn('storage', e); }
}
// Phone-only data that Sync sends is stamped per bed (or per reminder) when it changes, so a
// sync keeps whichever device changed it last. Stamps are only times, no patient data.
const LS_STAMPS = 'handoff.syncStamps';
function writeLS(key, value) {
  if (SYNC.SYNC_KEYS[key]) {
    const ch = SYNC.changedEntries(key, readLS(key, null), value);
    if (ch.length) {
      const st = SYNC.pruneStamps(readLS(LS_STAMPS, {}));
      const now = Date.now();
      for (const e of ch) st[SYNC.stampKey(key, e)] = now;
      setLS(LS_STAMPS, st);
    }
  }
  setLS(key, value);
}
// Marks are tagged with your shift (kept past the shift change, see baseShift).
const clockTag = () => tagOf(baseShift());
// Same storage for "seen" (you've seen the patient this shift). Seen is separate from
// updated: it never touches the Word file and doesn't change the amber/green state.
const LS_SEEN = 'handoff.seen';
// A mark stays live until MARK_GRACE_HOURS after the end of the shift it was made in.
const isLive = (tag) => liveMarkTags(new Date()).includes(tag);
const marked = (key, bed) => isLive(readLS(key, {})[bed]);
function setMarked(key, bed, on) {
  const e = Object.fromEntries(Object.entries(readLS(key, {})).filter(([, t]) => isLive(t)));
  if (on) e[bed] = clockTag(); else delete e[bed];
  writeLS(key, e);
  noteActivity();
}
const isEmptyBed = (bed) => marked(LS_EMPTY, bed);
const setEmptyBed = (bed, on) => setMarked(LS_EMPTY, bed, on);
const isSeen = (bed) => marked(LS_SEEN, bed);
const setSeen = (bed, on) => setMarked(LS_SEEN, bed, on);
// Note status for the shift: 'pended', 'signed' or null. Phone only, like seen.
const LS_PENDED = 'handoff.pended', LS_SIGNED = 'handoff.signed';
const noteStatus = (bed) => (marked(LS_SIGNED, bed) ? 'signed' : marked(LS_PENDED, bed) ? 'pended' : null);
function setNote(bed, v) {
  setMarked(LS_PENDED, bed, v === 'pended');
  setMarked(LS_SIGNED, bed, v === 'signed');
}
// Day team only: the night team already wrote this patient's note. A shift mark like the ones
// above, separate from pended / signed. Not offered or shown while your shift is a night.
const LS_NIGHT_NOTE = 'handoff.nightNote';
const onDays = () => baseShift().letter === 'D';
const hasNightNote = (bed) => onDays() && marked(LS_NIGHT_NOTE, bed);
const setNightNote = (bed, on) => setMarked(LS_NIGHT_NOTE, bed, on);

// Daily checklist: the items (editable, like quick phrases) and, per bed, the items ticked
// this shift: { bed: { tag, done: [item] } }. Phone only, never written to the document;
// ticks lapse 6 hours after the shift ends, like Seen.
const LS_CHECKLIST = 'handoff.checklist', LS_CHECKS = 'handoff.checks';
const DEFAULT_CHECKLIST = [
  'SAT / SBT',
  'Sedation, delirium (RASS, CAM-ICU)',
  'Lines, drains, Foley: still needed?',
  'DVT and GI prophylaxis',
  'Glucose and nutrition',
  'Antibiotics: day, de-escalate?',
  'Code status confirmed',
  'Family updated',
];
const checklist = () => readLS(LS_CHECKLIST, DEFAULT_CHECKLIST);
// Whether the checklist is unfolded on the bed screen (one setting for all beds; folded by default).
const LS_CHECK_OPEN = 'handoff.checkOpen';
function ticked(bed) {
  const e = readLS(LS_CHECKS, {})[bed];
  if (!e || !isLive(e.tag)) return [];
  const items = new Set(checklist());
  return e.done.filter((i) => items.has(i));
}
function setTicked(bed, done) {
  const all = Object.fromEntries(Object.entries(readLS(LS_CHECKS, {})).filter(([, v]) => isLive(v.tag)));
  if (done.length) all[bed] = { tag: clockTag(), done }; else delete all[bed];
  writeLS(LS_CHECKS, all);
  noteActivity();
}

// 'done' (has a line from this shift), 'empty' (marked empty) or 'todo'.
function bedStatus(bed, tags = shiftTags()) {
  if (ownLines(bed, tags).length) return 'done';
  return isEmptyBed(bed) ? 'empty' : 'todo';
}

// Which beds the grid shows: one side of the unit, consults (beds outside 31-72), or all (nights).
const LS_VIEW = 'handoff.view';
const VIEWS = {
  side1: { label: 'Side 1', has: (b) => b >= 31 && b <= 52 },
  side2: { label: 'Side 2', has: (b) => b >= 53 && b <= 72 },
  consults: { label: 'Consults', has: (b) => b < BED_MIN || b > BED_MAX },
  nights: { label: 'Nights', has: () => true },
};
const view = () => (VIEWS[readLS(LS_VIEW, 'nights')] ? readLS(LS_VIEW, 'nights') : 'nights');
const inView = (b) => VIEWS[view()].has(b);
const viewBeds = () => orderBeds(S.scan.beds.map((b) => b.bed).filter(inView));
function renderViewSeg() {
  for (const [k, v] of Object.entries(VIEWS)) {
    const btn = $(`view-${k}`);
    btn.textContent = v.label;
    btn.setAttribute('aria-pressed', String(k === view()));
  }
}
for (const k of Object.keys(VIEWS)) {
  $(`view-${k}`).onclick = () => { writeLS(LS_VIEW, k); renderHome(); };
}

// Next bed after `from` (wrapping) that still needs an entry, or null.
function nextTodo(from) {
  const beds = viewBeds();
  const tags = shiftTags();
  const at = beds.indexOf(from);
  for (let k = 1; k < beds.length; k++) {
    const b = beds[(at + k) % beds.length];
    if (bedStatus(b, tags) === 'todo') return b;
  }
  return null;
}

function adjacentBed(from, step) {
  const beds = viewBeds();
  return beds[beds.indexOf(from) + step] ?? null;
}

// ---------- tag ----------
function currentShift() {
  return override || baseShift();
}

function currentTag() {
  const s = currentShift();
  return formatTag(s.date, s.letter);
}

// Beds discharged this session that have no patient now. The grid shows them as open;
// tapping one admits a patient there.
function openBeds() {
  const inDoc = new Set(S.scan.beds.map((b) => b.bed));
  return [...new Set(S.ops.filter((o) => o.kind === 'discharge' || o.kind === 'move').map((o) => o.bed))].filter((b) => !inDoc.has(b));
}

// ---------- UI: home ----------
function show(screen) {
  $('home').hidden = screen !== 'home';
  $('bed').hidden = screen !== 'bed';
  $('review').hidden = screen !== 'review';
  $('odScreen').hidden = screen !== 'od';
  $('syncScreen').hidden = screen !== 'sync';
  if (screen !== 'sync') stopSync();
  $('homeBar').hidden = screen !== 'home' || !S;
  window.scrollTo(0, 0);
}

function renderHome() {
  $('start').hidden = !!S;
  $('loaded').hidden = !S;
  $('error').hidden = true;
  if (!S) { show('home'); return; }

  $('filename').textContent = (S.od ? '☁︎ OneDrive · ' : '') + (S.modified ? `${S.name} · last saved ${when(S.modified)}` : S.name);
  $('odRefresh').hidden = !S.od;
  renderViewSeg();
  renderSortSeg();
  renderShiftAsk();
  renderUnsaved();
  renderDue();
  renderCandy();
  const beds = viewBeds();
  $('viewEmpty').hidden = beds.length + openBeds().filter(inView).length > 0;
  $('viewEmpty').textContent = `No ${VIEWS[view()].label === 'Consults' ? 'consult' : VIEWS[view()].label} beds in this document.`;
  const tags = shiftTags();
  const status = Object.fromEntries(beds.map((b) => [b, bedStatus(b, tags)]));
  const count = (k) => beds.filter((b) => status[b] === k).length;
  $('summary').innerHTML = '';
  $('summary').append(
    pill('done', `${count('done')} updated`),
    pill('todo', `${count('todo')} not updated`),
  );
  if (count('empty')) $('summary').append(pill('empty', `${count('empty')} empty`));
  const seen = beds.filter(isSeen).length;
  if (seen) $('summary').append(pill('seen', `${seen} seen`));
  const notes = beds.map(noteStatus);
  const pended = notes.filter((v) => v === 'pended').length, signed = notes.filter((v) => v === 'signed').length;
  if (pended) $('summary').append(pill('pended', `${pended} note${pended === 1 ? '' : 's'} pended`));
  if (signed) $('summary').append(pill('signed', `${signed} note${signed === 1 ? '' : 's'} signed`));
  const nightNotes = beds.filter(hasNightNote).length;
  if (nightNotes) $('summary').append(pill('night', `🌙 ${nightNotes} night note${nightNotes === 1 ? '' : 's'}`));
  const floor = beds.filter(hasFloor).length;
  if (floor) $('summary').append(pill('floor', `${floor} with floor orders`));
  const typed = pendingDrafts().length;
  if (typed) $('summary').append(pill('todo', `${typed} typed, not inserted`));
  const drains = beds.filter((b) => drainLabel(examFor(b))).length;
  if (drains) $('summary').append(pill('drain', `${drains} with a drain`));
  const tasks = beds.reduce((n, b) => n + openTasks(b).length, 0);
  if (tasks) $('summary').append(pill('task', `${tasks} open task${tasks === 1 ? '' : 's'}`));
  const open = openBeds().filter(inView);
  if (open.length) $('summary').append(pill('open', `${open.length} open`));
  const missing = S.scan.missing.filter((m) => !open.includes(m) && inView(m));
  if (missing.length) $('summary').append(pill('miss', `${missing.length} missing`));

  const grid = $('grid');
  grid.innerHTML = '';
  for (const b of orderBeds([...beds, ...open])) {
    if (open.includes(b)) {
      const btn = document.createElement('button');
      btn.className = 'bed open';
      btn.textContent = b;
      btn.dataset.bed = b;
      btn.setAttribute('aria-label', `Bed ${b}, open (discharged). Tap to admit a patient.`);
      const m = document.createElement('span');
      m.className = 'mark';
      m.textContent = 'open';
      btn.append(m);
      btn.onclick = () => openAddBed(b);
      grid.append(btn);
      continue;
    }
    const n = ownLines(b, tags).length;
    const st = status[b];
    const btn = document.createElement('button');
    btn.className = 'bed' + (st === 'todo' ? '' : ` ${st}`);
    btn.textContent = b;
    btn.dataset.bed = b;
    const seenB = isSeen(b);
    const note = noteStatus(b);
    btn.setAttribute('aria-label', `Bed ${b}, ${n ? `${n} entr${n > 1 ? 'ies' : 'y'}` : st === 'empty' ? 'empty' : 'not updated'}${seenB ? ', seen' : ''}${note ? `, note ${note}` : ''}`);
    if (note) {
      const nm = document.createElement('span');
      nm.className = `notemark ${note}`;
      nm.textContent = note === 'signed' ? 'S' : 'P';
      nm.title = `Note ${note}`;
      btn.append(nm);
    }
    // Floor orders and night team note: a row of tags under the bed number.
    const floorB = hasFloor(b), nightB = hasNightNote(b);
    if (floorB || nightB) {
      const row = document.createElement('span');
      row.className = 'tags';
      for (const [on, cls, text, label] of [[floorB, 'floormark', 'FLOOR', 'floor orders'], [nightB, 'nightmark', '🌙', 'note written by the night team']]) {
        if (!on) continue;
        const t = document.createElement('span');
        t.className = cls;
        t.textContent = text;
        row.append(t);
        btn.setAttribute('aria-label', `${btn.getAttribute('aria-label')}, ${label}`);
      }
      btn.append(row);
      btn.classList.add('tagged');
    }
    const nt = ticked(b).length, nc = checklist().length;
    if (nt) {
      const cm = document.createElement('span');
      cm.className = 'checkmark' + (nt >= nc ? ' all' : '');
      cm.textContent = `${nt}/${nc}`;
      btn.append(cm);
      btn.setAttribute('aria-label', `${btn.getAttribute('aria-label')}, checklist ${nt} of ${nc}`);
    }
    const dr = drainLabel(examFor(b));
    if (dr) {
      const dm = document.createElement('span');
      dm.className = 'drainmark';
      dm.textContent = dr;
      btn.append(dm);
      btn.classList.add('drain');
      btn.setAttribute('aria-label', `${btn.getAttribute('aria-label')}, ${dr === 'LD' ? 'lumbar drain' : dr === 'EVD' ? 'EVD' : 'EVD and lumbar drain'}`);
    }
    const acu = acuityOf(b);
    if (acu) {
      const am = document.createElement('span');
      am.className = `acumark acu${acu}`;
      btn.append(am);
      btn.setAttribute('aria-label', `${btn.getAttribute('aria-label')}, acuity ${ACU[acu].toLowerCase()}`);
    }
    const nTask = openTasks(b).length;
    if (nTask) {
      const tm = document.createElement('span');
      tm.className = 'taskmark';
      tm.textContent = `☐${nTask}`;
      btn.append(tm);
      btn.setAttribute('aria-label', `${btn.getAttribute('aria-label')}, ${nTask} open task${nTask === 1 ? '' : 's'}`);
    }
    const rs = remsFor(b);
    if (rs.length) {
      const due = rs.some(isDue);
      const rm = document.createElement('span');
      rm.className = 'remmark' + (due ? ' due' : '');
      rm.textContent = '⏰';
      btn.append(rm);
      btn.setAttribute('aria-label', `${btn.getAttribute('aria-label')}, ${rs.length} reminder${rs.length === 1 ? '' : 's'}${due ? ', due' : ''}`);
    }
    if (seenB) {
      btn.classList.add('seen');
      const eye = document.createElement('span');
      eye.className = 'seenmark';
      eye.textContent = 'seen';
      btn.append(eye);
    }
    const typedB = hasDraft(b);
    if (typedB) btn.setAttribute('aria-label', `${btn.getAttribute('aria-label')}, note typed but not inserted`);
    if (st !== 'todo' || typedB) {
      const m = document.createElement('span');
      m.className = 'mark';
      m.textContent = `${typedB ? '✎' : ''}${st === 'todo' ? '' : st === 'empty' ? 'empty' : n > 1 ? `✓${n}` : '✓'}`;
      btn.append(m);
    }
    longPress(btn, () => openBedMenu(b));
    btn.onclick = () => { if (!btn.dataset.held) openBed(b); delete btn.dataset.held; };
    grid.append(btn);
  }

  $('missing').hidden = !missing.length;
  $('missingChips').innerHTML = '';
  for (const m of missing) {
    const c = button(String(m), 'chip');
    c.setAttribute('aria-label', `Admit a patient to bed ${m}`);
    c.onclick = () => openAddBed(m);
    $('missingChips').append(c);
  }

  $('notice').hidden = !S.notice;
  if (S.notice) {
    $('noticeText').textContent = S.notice.text;
    $('noticeItems').innerHTML = '';
    for (const t of S.notice.items) {
      const li = document.createElement('li');
      li.textContent = t;
      $('noticeItems').append(li);
    }
  }

  const last = S.ops[S.ops.length - 1];
  $('undo').disabled = !last;
  $('undo').textContent = last ? `Undo (bed ${last.kind === 'move' ? `${last.bed}→${last.to}` : last.bed})` : 'Undo';
  $('export').disabled = !S.ops.length && !typed;
  show('home');
}

// Hold a bed in the grid (or right-click) for its menu. The click that follows a hold is ignored.
function longPress(el, fn, ms = 500) {
  let timer = null;
  const cancel = () => clearTimeout(timer);
  el.addEventListener('touchstart', () => {
    delete el.dataset.held;
    timer = setTimeout(() => { el.dataset.held = '1'; fn(); }, ms);
  }, { passive: true });
  el.addEventListener('touchmove', cancel, { passive: true });
  el.addEventListener('touchend', cancel);
  el.addEventListener('touchcancel', cancel);
  el.addEventListener('contextmenu', (e) => { e.preventDefault(); if (!el.dataset.held) fn(); el.dataset.held = '1'; });
}

let menuBed = null;
function openBedMenu(bed) {
  menuBed = bed;
  $('menuTitle').textContent = `Bed ${bed}`;
  $('menuSeen').textContent = isSeen(bed) ? 'Not seen yet' : 'Seen';
  $('menuEmpty').textContent = isEmptyBed(bed) ? 'Not empty' : 'Empty this shift';
  const note = noteStatus(bed);
  $('menuPended').textContent = note === 'pended' ? '✓ Note pended (tap to clear)' : 'Note pended';
  $('menuSigned').textContent = note === 'signed' ? '✓ Note signed (tap to clear)' : 'Note signed';
  $('menuPended').setAttribute('aria-pressed', note === 'pended');
  $('menuSigned').setAttribute('aria-pressed', note === 'signed');
  $('menuFloor').textContent = hasFloor(bed) ? '✓ Floor orders' : 'Floor orders';
  $('menuFloor').setAttribute('aria-pressed', hasFloor(bed));
  $('menuNight').hidden = !onDays();
  $('menuNight').textContent = hasNightNote(bed) ? '✓ Night team note' : 'Night team note';
  $('menuNight').setAttribute('aria-pressed', hasNightNote(bed));
  $('menuEmpty').hidden = ownLines(bed).length > 0 && !isEmptyBed(bed);
  for (const n of [1, 2, 3]) $(`menuAcu${n}`).setAttribute('aria-pressed', String(acuityOf(bed) === n));
  $('bedMenu').hidden = false;
}
function closeBedMenu() { $('bedMenu').hidden = true; menuBed = null; }

// Discharge: take the patient's whole block (bed line and every line under it) out of the
// document. The bed then shows as open in the grid; tap it to admit the next patient.
// Phone-only marks and the draft are kept, so Undo brings the bed back as it was.
function discharge(bed) {
  const b = S.scan.beds.find((x) => x.bed === bed);
  const line = paraText(b.para);
  const texts = blockLines(S.scan, bed).map((l) => (l.text.length > 90 ? `${l.text.slice(0, 89)}…` : l.text));
  const count = texts.length;
  const lines = count ? `the bed line and the ${count} line${count === 1 ? '' : 's'} under it` : 'the bed line';
  // Show what goes, so a section that isn't part of the patient's block is noticed first.
  const shown = count <= 6 ? texts : [...texts.slice(0, 4), `… ${count - 5} more …`, texts[count - 1]];
  const last = S.scan.beds[S.scan.beds.length - 1].bed === bed
    ? '\n\nThis is the last bed: everything after it, to the end of the document, goes too.' : '';
  const list = count ? `\n\n${shown.map((t) => `• ${t}`).join('\n')}` : '';
  if (!confirm(`Discharge bed ${bed}?\n\n${line}${list}\n\nThis removes ${lines} from the document.${last} Undo puts them back.`)) return;
  doOp({ kind: 'discharge', bed, line, count });
  renderHome();
  toast(`Discharged bed ${bed}. Tap it to admit a new patient.`);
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
    btn.onclick = () => run(async () => { await resumeSaved(saved); renderHome(); });
  }
  renderOdStart();
}

async function resumeSaved(saved) {
  await startSession(saved.name, saved.bytes, saved.ops || saved.entries, saved.drafts || {}, saved.exported, saved.notice || null);
  S.od = saved.od || null;
  S.unsavedSince = S.exported ? null : (saved.unsavedSince || saved.savedAt || Date.now());
}

// ---------- UI: bed ----------
// The summary, problem and line editors on the bed screen aren't kept as drafts. Ask before
// leaving the bed with something typed in one that was never saved. True if it's fine to go.
function okToLeave() {
  const open = [];
  if ($('probText').value.trim()) open.push(['new problem', $('probText').value]);
  if (!$('summaryEditor').hidden && summaryLine && $('summaryInput').value.trim() !== summaryLine.text.trim()) open.push(['summary', $('summaryInput').value]);
  for (const [name, box] of [['problem', 'problems'], ['line', 'block']]) {
    const ta = $(box).querySelector('textarea');
    if (ta && ta.value.trim() !== ta.defaultValue.trim()) open.push([name, ta.value]);
  }
  return !open.length || confirm(`Not saved yet, so not in the document:\n\n${open.map(([n, v]) => `Edited ${n}: ${v.trim()}`.replace('Edited new problem', 'New problem')).join('\n')}\n\nLeave bed ${currentBed} without saving?`);
}

function openBed(bed) {
  currentBed = bed;
  editing = null;
  probEdit = null;
  $('probText').value = '';
  $('probAddRow').hidden = true;
  const b = S.scan.beds.find((x) => x.bed === bed);
  $('bedTitle').textContent = `Bed ${bed}`;
  $('bedLine').textContent = paraText(b.para);
  $('text').value = S.drafts[bed] || '';
  $('overridePanel').hidden = !override;
  $('phraseEditor').hidden = true;
  $('checkEditor').hidden = true;
  $('bedPrev').disabled = adjacentBed(bed, -1) === null;
  $('bedNext').disabled = adjacentBed(bed, 1) === null;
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
  renderSummary();
  renderBlock();
  renderRems();
  renderChecks();
  renderExam();
  renderMeta();
  renderAcuity();
  renderTasks();
  renderEmpty();
  renderPhrases();
}

function renderEmpty() {
  const seen = isSeen(currentBed);
  $('seenToggle').textContent = seen ? '✓ Seen' : 'Mark seen';
  $('seenToggle').setAttribute('aria-pressed', seen);
  const empty = isEmptyBed(currentBed);
  const has = ownLines(currentBed).length > 0;
  $('emptyToggle').hidden = has && !empty;
  $('emptyToggle').textContent = empty ? '✓ Empty (undo)' : 'Empty this shift';
  $('emptyToggle').setAttribute('aria-pressed', empty);
  const floor = hasFloor(currentBed), night = hasNightNote(currentBed);
  $('floorToggle').textContent = floor ? '✓ Floor orders' : 'Floor orders';
  $('floorToggle').setAttribute('aria-pressed', floor);
  $('nightToggle').hidden = !onDays();
  $('nightToggle').textContent = night ? '✓ Night team note' : 'Night team note';
  $('nightToggle').setAttribute('aria-pressed', night);
}

// The first paragraph under the bed line is usually the patient summary: show it at the
// top. Under it, what was written last shift and this shift (overnight events on day
// rounds), oldest first, so the bed screen opens with what changed.
function renderSummary() {
  const lines = blockLines(S.scan, currentBed);
  const first = lines[0];
  const summary = first && !lineTag(first.text) && !first.text.trimStart().startsWith('//') ? first : null;
  $('summaryCard').hidden = !summary;
  $('summaryText').textContent = summary ? summary.text : '';
  $('summaryText').classList.remove('open');
  summaryLine = summary;
  renderProblems();
  // Imaging: every sentence that mentions a CT or MR study, with the shift it was written in.
  const imgs = imagingLines(lines);
  $('imagingCard').hidden = !imgs.length;
  $('imaging').innerHTML = '';
  for (const m of imgs) {
    const li = document.createElement('li');
    if (m.tag) { const t = document.createElement('b'); t.className = 'imgTag'; t.textContent = m.tag; li.append(t, ' '); }
    li.append(m.text);
    $('imaging').append(li);
  }
  $('summaryText').hidden = false;
  $('summaryEdit').hidden = false;
  $('summaryEditor').hidden = true;

  const cur = currentShift();
  const prev = prevShift(cur);
  const tags = [...new Set([formatTag(prev.date, prev.letter), formatTag(cur.date, cur.letter), ...shiftTags()])];
  const recent = recentLines(lines, tags);
  // Lines added this session always count, whatever they start with.
  const shown = lines.filter((l) => recent.includes(l) || (S.mine.has(l.para) && l !== summary));
  const prevTag = formatTag(prev.date, prev.letter);
  $('sinceLabel').textContent = `Since last shift (${prevTag} on)`;
  $('sinceEmpty').hidden = shown.length > 0;
  $('sinceEmpty').textContent = `Nothing written since ${prevTag}.`;
  const list = $('since');
  list.innerHTML = '';
  for (const l of shown) {
    const li = document.createElement('li');
    li.className = 'line' + (isMine(l) ? ' mine' : '');
    const span = document.createElement('span');
    span.className = 'text';
    span.textContent = l.text;
    li.append(span);
    list.append(li);
  }
}

// Problems: every line in the block that starts with "//", without the slashes. Each can be
// edited or deleted, and a new one added; the document keeps them as "//" lines.
function renderProblems() {
  const list = $('problems');
  list.innerHTML = '';
  for (const l of problemLines(S.scan, currentBed)) {
    const li = document.createElement('li');
    if (probEdit && probEdit.para === l.para) {
      li.className = 'open';
      li.append(problemEditor(l));
    } else {
      const span = document.createElement('span');
      span.className = 'text';
      span.textContent = l.body.trim() || '(blank)';
      const b = button('Edit', 'link small');
      b.setAttribute('aria-label', `Edit problem: ${span.textContent}`);
      b.onclick = () => {
        probEdit = { para: l.para, body: l.body.trim() };
        renderProblems();
        const ta = list.querySelector('textarea');
        ta.focus();
        ta.setSelectionRange(ta.value.length, ta.value.length);
      };
      li.append(span, b);
    }
    list.append(li);
  }
}

// What was typed as a problem's text: slashes typed out of habit are dropped, and it stays one
// line unless the document's line already has breaks in it.
function problemBody(text, breaks = false) {
  const t = text.trim().replace(/^\/\/\s*/, '');
  return breaks ? t : t.replace(/\s*\n+\s*/g, ' ');
}

function problemEditor(l) {
  const box = document.createElement('div');
  box.className = 'editor';
  const ta = document.createElement('textarea');
  ta.className = 'editText';
  ta.defaultValue = l.body.trim();
  ta.value = probEdit.body;
  ta.setAttribute('autocapitalize', 'sentences');
  ta.setAttribute('aria-label', 'Problem');
  const save = button('Save', 'primary');
  const del = button('Delete');
  const cancel = button('Cancel');
  const body = () => problemBody(ta.value, l.body.includes('\n'));
  const sync = () => { save.disabled = !body() || body() === l.body.trim(); };
  ta.oninput = () => { probEdit.body = ta.value; sync(); };
  sync();
  const change = (op, msg) => {
    doOp({ ...op, problem: true, bed: currentBed, index: l.index, prev: l.text, bedLine: bedLineOf(currentBed) });
    probEdit = null;
    editing = null; // its line may have moved
    toast(`${msg} for bed ${currentBed}`);
    renderBed();
  };
  save.onclick = () => change({ kind: 'edit', line: `${l.prefix}${l.prefix.endsWith('/') && !l.body ? ' ' : ''}${body()}` }, 'Updated the problem');
  del.onclick = () => {
    if (confirm(`Delete this problem from bed ${currentBed}?\n\n${l.text}`)) change({ kind: 'delete' }, 'Deleted the problem');
  };
  cancel.onclick = () => { probEdit = null; renderProblems(); };
  const row = document.createElement('div');
  row.className = 'editRow';
  row.append(save, del, cancel);
  box.append(ta, row);
  return box;
}

// The add box stays open, so several problems can be typed in a row.
$('probNew').onclick = () => {
  const row = $('probAddRow');
  row.hidden = !row.hidden;
  if (!row.hidden) $('probText').focus();
};
$('probAdd').onclick = () => {
  const body = problemBody($('probText').value);
  if (!body) { $('probText').focus(); return; }
  doOp({ kind: 'add', problem: true, bed: currentBed, line: problemText(S.scan, currentBed, body), bedLine: bedLineOf(currentBed) });
  $('probText').value = '';
  editing = null;
  toast(`Added a problem for bed ${currentBed}`);
  renderBed();
};
$('probText').onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); $('probAdd').click(); } };

function renderChecks() {
  const items = checklist();
  const done = new Set(ticked(currentBed));
  $('checkLabel').textContent = `Daily checklist ${done.size}/${items.length}`;
  const open = !!readLS(LS_CHECK_OPEN, false);
  $('checkLabel').setAttribute('aria-expanded', open);
  $('checkBody').hidden = !open;
  $('checkEdit').hidden = !open;
  const box = $('checks');
  box.innerHTML = '';
  for (const item of items) {
    const b = button(`${done.has(item) ? '☑' : '☐'} ${item}`, 'check');
    b.setAttribute('aria-pressed', done.has(item));
    b.onclick = () => {
      const now = new Set(ticked(currentBed));
      if (now.has(item)) now.delete(item); else now.add(item);
      setTicked(currentBed, items.filter((i) => now.has(i)));
      renderChecks();
    };
    box.append(b);
  }
}

// ---------- quick phrases ----------
const DEFAULT_PHRASES = ['No acute events.', 'Stable, plan unchanged.', 'Pending:'];
const phrases = () => readLS(LS_PHRASES, DEFAULT_PHRASES);

function renderPhrases() {
  const box = $('phrases');
  box.innerHTML = '';
  for (const p of phrases()) {
    const b = button(p, 'phrase');
    // Keep the textarea focused (and the keyboard up) when a chip is tapped.
    b.onpointerdown = (e) => e.preventDefault();
    b.onmousedown = (e) => e.preventDefault();
    b.onclick = () => addPhrase(p);
    box.append(b);
  }
}

function addPhrase(p) {
  const ta = $('text');
  const v = ta.value.replace(/\s+$/, '');
  ta.value = v ? `${v}${/[.!?:;,]$/.test(v) ? '' : '.'} ${p}` : p;
  ta.dispatchEvent(new Event('input'));
  ta.focus({ preventScroll: true });
  ta.setSelectionRange(ta.value.length, ta.value.length);
}

function renderPreview() {
  const tag = currentTag();
  $('tag').textContent = tag;
  $('tag').classList.toggle('override', tag !== makeTagNow());
  renderShiftAsk();
  $('tagEdit').textContent = override ? 'Override on' : 'Change';
  const s = currentShift();
  $('ovDate').value = toISODate(s.date);
  $('ovD').setAttribute('aria-pressed', s.letter === 'D');
  $('ovN').setAttribute('aria-pressed', s.letter === 'N');

  const text = $('text').value.trim();
  const own = shiftLine(currentBed, tag);
  if (own) {
    // Goes onto the end of this shift's line: show that line with the addition.
    $('prevLine').textContent = 'Adds to this shift\'s line:';
    $('newLine').textContent = text ? joinEntry(own.text, text) : `${own.text} …`;
  } else {
    $('prevLine').textContent = anchorFor(S.scan, currentBed).text;
    $('newLine').textContent = text ? `${tag} ${text}` : `${tag} …`;
  }
  $('insert').disabled = !text;
  $('insertNext').disabled = !text;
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
  ta.defaultValue = m ? m[2] : l.text;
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
    doOp({ kind: 'edit', bed: currentBed, index: l.index, prev: l.text, line, bedLine: bedLineOf(currentBed) });
    editing = null;
    toast(`Edited bed ${currentBed}`);
    renderBed();
  };
  del.onclick = () => {
    if (!confirm(`Delete this line from bed ${currentBed}?\n\n${l.text}`)) return;
    doOp({ kind: 'delete', bed: currentBed, index: l.index, prev: l.text, bedLine: bedLineOf(currentBed) });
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

// ---------- new bed ----------
function openAddBed(bed = '') {
  $('addBedNum').value = bed;
  $('addBedText').value = '';
  $('addBedError').hidden = true;
  $('addBed').hidden = false;
  (bed ? $('addBedText') : $('addBedNum')).focus();
}

$('addBedBtn').onclick = () => openAddBed();
$('addBedCancel').onclick = () => { $('addBed').hidden = true; };
$('addBedSave').onclick = () => {
  const bed = Number($('addBedNum').value);
  const text = $('addBedText').value.trim().replace(/\s*\n\s*/g, ' ');
  const err = (m) => { $('addBedError').textContent = m; $('addBedError').hidden = false; };
  if (!Number.isInteger(bed) || bed < 1 || bed > 999) return err('Enter a bed number from 1 to 999.');
  if (S.scan.beds.some((b) => b.bed === bed)) return err(`Bed ${bed} already has a patient. Discharge them first: open the bed, or hold it.`);
  if (!text) return err('Enter the patient line (name and details), as on the other bed lines.');
  doOp({ kind: 'bed', bed, line: `${bed} ${text}` });
  $('addBed').hidden = true;
  if (!S.scan.beds.some((b) => b.bed === bed)) {
    undoLast();
    return err(`Bed ${bed} could not be placed in order. Check the bed numbers in the document.`);
  }
  // A new patient: drop the last patient's draft and seen / note / night note / empty marks for this bed.
  delete S.drafts[bed];
  setSeen(bed, false);
  setNote(bed, null);
  setNightNote(bed, false);
  setEmptyBed(bed, false);
  setTicked(bed, []);
  writeRems(readRems().filter((r) => r.bed !== bed));
  setExam(bed, null);
  setExam(bed, { adm: toISODate(new Date()) });
  openBed(bed);
  toast(`Admitted to bed ${bed}`);
};

// ---------- review ----------
// Every change waiting to be exported, bed by bed, plus the beds still without an entry.
function openReview() {
  const list = $('reviewList');
  list.innerHTML = '';
  const byBed = new Map();
  for (const op of S.ops) {
    const k = op.kind === 'move' ? op.to : op.bed;
    if (!byBed.has(k)) byBed.set(k, []);
    byBed.get(k).push(op);
  }
  const typed = pendingDrafts();
  const canInsert = typed.filter((d) => d.inDoc);
  $('reviewDrafts').hidden = !typed.length;
  $('reviewDraftsText').textContent = 'Typed but not inserted, so not in the document yet:';
  $('reviewDraftList').replaceChildren(...typed.map((d) => {
    const li = document.createElement('li');
    if (d.inDoc) {
      const b = button(`Bed ${d.bed} ›`, 'link');
      b.onclick = () => openBed(d.bed);
      const who = document.createElement('div');
      who.className = 'note';
      who.textContent = bedLineOf(d.bed);
      li.append(b, who);
    } else li.append(`Bed ${d.bed} (not in this document)`);
    const t = document.createElement('div');
    t.className = 'now';
    t.textContent = d.text;
    li.append(t);
    return li;
  }));
  $('reviewInsertAll').hidden = !canInsert.length;
  $('reviewInsertAll').textContent = canInsert.length === 1 ? 'Insert this note' : `Insert these ${canInsert.length} notes`;
  $('reviewEmpty').hidden = byBed.size > 0;
  for (const bed of [...byBed.keys()].sort((a, b) => a - b)) {
    const card = document.createElement('div');
    card.className = 'card review-bed';
    const inDoc = S.scan.beds.some((b) => b.bed === bed);
    const h = button(inDoc ? `Bed ${bed} ›` : `Bed ${bed} (open)`, 'link');
    h.onclick = () => (inDoc ? openBed(bed) : openAddBed(bed));
    card.append(h);
    const ul = document.createElement('ul');
    for (const op of byBed.get(bed)) {
      const li = document.createElement('li');
      li.className = `op ${op.kind}`;
      const label = document.createElement('span');
      label.className = 'kind';
      label.textContent = op.summary ? 'Edited summary' : op.problem ? { add: 'Added problem', edit: 'Edited problem', delete: 'Deleted problem' }[op.kind] : op.kind === 'move' ? `Moved from bed ${op.bed}` : { add: 'Added', edit: 'Edited', delete: 'Deleted', bed: 'Admitted', discharge: 'Discharged' }[op.kind];
      li.append(label);
      if (op.kind === 'edit' || op.kind === 'delete' || op.kind === 'discharge' || op.kind === 'move') {
        const was = document.createElement('div');
        was.className = 'was';
        was.textContent = op.kind === 'discharge'
          ? `${op.line}${op.count ? ` (and ${op.count} line${op.count === 1 ? '' : 's'} under it)` : ''}`
          : op.prev;
        li.append(was);
      }
      if (op.kind !== 'delete' && op.kind !== 'discharge') {
        const now = document.createElement('div');
        now.className = 'now';
        now.textContent = op.line;
        li.append(now);
      }
      ul.append(li);
    }
    card.append(ul);
    list.append(card);
  }
  const tags = shiftTags();
  const todo = viewBeds().filter((b) => bedStatus(b, tags) === 'todo');
  $('reviewTodo').hidden = !todo.length;
  $('reviewTodo').textContent = `Not updated yet${view() === 'nights' ? '' : ` (${VIEWS[view()].label})`}: ${todo.join(', ')}`;
  // Export replaces the whole file: anything saved to it since this copy was loaded is lost.
  const without = typed.length ? ' without them' : '';
  $('reviewSave').hidden = !S.od || !S.ops.length;
  $('reviewSave').className = typed.length ? 'big' : 'big primary';
  $('reviewSave').textContent = `Save to OneDrive${without}`;
  $('reviewExport').hidden = !S.ops.length;
  $('reviewExport').className = S.od || typed.length ? 'big' : 'big primary';
  $('reviewExport').textContent = S.od ? 'Share a copy instead' : `Export${without}`;
  $('reviewWordHint').hidden = !!S.od || !S.ops.length;
  $('reviewWordHint').textContent = savesInPlace()
    ? 'Then choose the handoff file itself and answer Yes to replace it. Close it in Word first, or Windows will not let it be replaced.'
    : 'Then choose Word in the share sheet. In Word tap ⋯ → Save a Copy, pick the handoff\'s OneDrive folder, keep the name and choose Replace.';
  $('reviewDoc').textContent = S.od
    ? `Save replaces ${S.name} in OneDrive. If someone else changed it there since you opened it, Handoff stops and offers to load their version first, so nothing of theirs is lost.`
    : `${S.modified ? `This copy of the handoff was last saved ${when(S.modified)}. ` : ''}`
      + 'Export replaces the file with this copy. If anyone may have edited the handoff since, go back and tap Refresh from Word first, or their changes are lost.';
  show('review');
}

// ---------- export ----------
// Chrome and Edge on a computer can't share a .docx, though canShare says they can (share()
// is refused), and a download never replaces the handoff: it becomes "name (1).docx" in
// Downloads. They can write over a file the user picks, so that comes first. iOS has no picker.
const savesInPlace = () => typeof window.showSaveFilePicker === 'function';

// Marks the session saved, unless something was changed while the save was running.
function markSaved(rev) {
  if (S.rev !== rev) return;
  S.exported = true;
  S.unsavedSince = null;
}

// Returns false if this browser won't save in place, so the caller can download instead.
async function saveInPlace(name, rev) {
  let handle;
  try {
    handle = await window.showSaveFilePicker({ suggestedName: name, types: [{ description: 'Word document', accept: { [DOCX_MIME]: ['.docx'] } }] });
  } catch (e) {
    if (e.name === 'AbortError') return true;
    console.warn('save window', e);
    return false;
  }
  try {
    const blob = S.blob || await buildDocx(S.zip, S.doc, env, 'blob');
    const w = await handle.createWritable();
    await w.write(blob);
    await w.close();
  } catch (e) {
    console.warn('save', e);
    if (e.name === 'NotAllowedError') return false; // blocked by the user or by IT policy
    alert(`${handle.name} was not saved. If it is open in Word, close it there and tap Export again.\n\n${e.message || e}`);
    return true;
  }
  markSaved(rev);
  save();
  renderHome();
  toast(`Saved ${handle.name}. Open it in Word and check it before relying on it.`);
  return true;
}

function downloadDoc(blob, name) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
}

let shareRefused = null; // the `rev` whose share was refused once
async function exportDoc() {
  const rev = S.rev;
  if (savesInPlace() && await saveInPlace(S.name, rev)) return;
  const blob = S.blob || await buildDocx(S.zip, S.doc, env, 'blob');
  // Same name as the file that was opened, so saving it back over the original replaces it.
  const name = S.name;
  const file = new File([blob], name, { type: DOCX_MIME });
  let shared = false;
  // Refused once can mean the tap was too long ago (iOS); refused again means it never will.
  if (!savesInPlace() && shareRefused !== rev && navigator.canShare && navigator.canShare({ files: [file] })) {
    try {
      await navigator.share({ files: [file] });
      shared = true;
    } catch (e) {
      if (e.name === 'AbortError') return;
      if (e.name === 'NotAllowedError') { S.blob = blob; shareRefused = rev; toast('Ready. Tap Export again.'); return; }
      throw e;
    }
  } else downloadDoc(blob, name);
  shareRefused = null;
  markSaved(rev);
  save();
  renderHome();
  toast(shared
    ? `Exported ${name}. In Word: ⋯ → Save a Copy → same folder and name → Replace. Check it before relying on it.`
    : `Downloaded a separate copy of ${name}. The original has not changed: open the newest copy in Downloads and save it over the original.`);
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

// Asks whenever the session has changes: an export only opened the share sheet, so it may
// not have reached the file (wrong target, or the shortcut failed).
function confirmDiscard() {
  if (!S || !S.ops.length) return true;
  return confirm(S.exported
    ? 'Clear this session from the phone? Do it only after checking in Word that the export saved: Resume and Undo go too.'
    : 'You have changes that have not been exported. Discard them?');
}

// A document picked or pasted while a session is open. If it's the same file (a newer copy),
// offer to keep this session's changes on top of it; otherwise start over.
async function loadIncoming(name, bytes) {
  if (S && S.ops.length && name === S.name
    && confirm(`Keep your ${S.ops.length} change${S.ops.length === 1 ? '' : 's'} and put them on this copy of ${name}?`)) {
    const ok = await rebase(name, bytes);
    renderHome();
    return ok ? 'rebased' : false;
  }
  if (!confirmDiscard()) return false;
  await startSession(name, bytes);
  renderHome();
  return 'opened';
}

async function readClipboardDoc() {
  if (!navigator.clipboard || !navigator.clipboard.readText) throw new Error('This browser cannot read the clipboard. Use Open handoff .docx instead.');
  let text;
  try {
    text = await navigator.clipboard.readText();
  } catch (e) {
    if (e.name === 'NotAllowedError') throw new Error('iOS did not allow reading the clipboard. Tap Paste from Word again, then tap Paste in the bubble iOS shows.');
    throw e;
  }
  return parseDocxPayload(text);
}

// ---------- OneDrive ----------
// Runs `fn`; if Microsoft sign-in is needed, saves the session and leaves for the sign-in
// page, which comes back to this app and continues with `action`.
async function withOd(action, fn) {
  if (!OD.clientId()) { openOdSetup(action); return; }
  try {
    await fn();
  } catch (e) {
    if (!OD.isNeedSignIn(e)) throw e;
    flushSave();
    toast('Opening Microsoft sign-in…');
    await OD.signIn(action);
  }
}

function renderOdStart() {
  const f = OD.lastFile();
  $('odOpen').textContent = f ? `Open ${f.name} from OneDrive` : 'Open from OneDrive';
  $('odBrowse').hidden = !f;
}

async function openOdFile(f) {
  $('odStatus').hidden = false;
  $('odStatus').textContent = `Downloading ${f.name}…`;
  const { bytes, info } = await OD.download(f);
  $('odStatus').hidden = true;
  const r = await loadIncoming(info.name, bytes);
  if (!r) { renderHome(); return; }
  S.od = info;
  OD.rememberFile(info);
  save();
  renderHome();
  if (r === 'opened') toast(`Opened ${info.name} from OneDrive.`);
}

async function refreshOd() {
  const { bytes, info } = await OD.download(S.od);
  if (!(await rebase(info.name, bytes))) { toast('Refresh cancelled. Nothing changed.'); renderHome(); return false; }
  S.od = info;
  save();
  renderHome();
  return true;
}

async function saveOd() {
  const rev = S.rev;
  const blob = S.blob || await buildDocx(S.zip, S.doc, env, 'blob');
  const label = $('reviewSave').textContent;
  $('reviewSave').disabled = true;
  $('reviewSave').textContent = 'Saving…';
  let res;
  try {
    res = await OD.replace(S.od, blob);
  } finally {
    $('reviewSave').disabled = false;
    $('reviewSave').textContent = label;
  }
  if (res.conflict) {
    const c = res.conflict;
    const who = c.by ? ` by ${c.by}` : '';
    if (confirm(`${S.name} was changed in OneDrive${who} (${when(new Date(c.modified))}) after you opened it. Saving now would erase those changes.\n\nLoad that version and put your changes back on top? Then check it and tap Save again.`)) {
      await refreshOd();
    } else {
      toast('Not saved.');
    }
    return;
  }
  if (res.locked) {
    // Someone has the original open. Keep the work safe in a copy beside it.
    const s = shiftFor(new Date());
    const copyName = `${S.name.replace(/\.docx$/i, '')} (Handoff ${s.date.getMonth() + 1}-${s.date.getDate()}${s.letter}).docx`;
    const c = await OD.saveCopy(S.od, res.parentId, copyName, blob);
    S.notice = { text: `${S.name} is open somewhere else, so OneDrive would not let it be replaced. Your version is saved beside it as "${c.name}".`, items: [
      'Tap Save to OneDrive again later: once nobody has it open, it replaces the original.',
      `Or open "${c.name}" in Word, Select All and Copy, then open ${S.name} and Paste over everything.`,
    ] };
    save();
    renderHome();
    return;
  }
  S.od = res.info;
  markSaved(rev);
  save();
  renderHome();
  toast(`Saved. ${S.name} in OneDrive now has your changes.`);
}

// Folder browser. `odPath` is the stack of folders opened, [] = top level.
let odPath = [];
async function renderOdBrowser() {
  show('od');
  $('odSetupPanel').hidden = true;
  $('odBrowser').hidden = false;
  $('odTitle').textContent = odPath.length ? odPath[odPath.length - 1].name : 'OneDrive';
  const list = $('odList');
  list.innerHTML = '<li class="note">Loading…</li>';
  const entries = await OD.listFolder(odPath[odPath.length - 1] || null);
  list.innerHTML = '';
  if (!entries.length) list.innerHTML = '<li class="note">No folders or Word documents here.</li>';
  for (const e of entries) {
    const li = document.createElement('li');
    const b = button(`${e.folder ? '📁' : '📄'} ${e.name}${e.shared ? ' (shared)' : ''}`, 'od-item');
    b.onclick = () => run(() => withOd('open', async () => {
      if (e.folder) { odPath.push(e); await renderOdBrowser(); } else await openOdFile(e);
    }));
    li.append(b);
    list.append(li);
  }
}

let odSetupAction = null;
function openOdSetup(action = null) {
  odSetupAction = action;
  show('od');
  $('odBrowser').hidden = true;
  $('odSetupPanel').hidden = false;
  $('odTitle').textContent = 'OneDrive setup';
  $('odClientId').value = OD.customClientId() ? OD.clientId() : '';
  $('odRedirect').textContent = OD.redirectUri();
  $('odSignOut').hidden = !OD.signedIn();
}

async function odOpenAction() {
  const f = OD.lastFile();
  if (f) await openOdFile(f);
  else { odPath = []; await renderOdBrowser(); }
}

$('odOpen').onclick = () => run(() => withOd('open', odOpenAction));
$('odBrowse').onclick = () => run(() => withOd('browse', async () => { odPath = []; await renderOdBrowser(); }));
$('odOpenOther').onclick = () => run(() => withOd('browse', async () => { odPath = []; await renderOdBrowser(); }));
$('odRefresh').onclick = () => run(() => withOd('refresh', refreshOd));
$('reviewSave').onclick = () => run(() => withOd('save', saveOd));
$('odSettings').onclick = () => openOdSetup();
$('odSettings2').onclick = () => openOdSetup();
$('odBack').onclick = () => {
  if (!$('odBrowser').hidden && odPath.length) { odPath.pop(); run(() => withOd('browse', renderOdBrowser)); return; }
  renderHome();
};
$('odSetupSave').onclick = () => run(async () => {
  const id = $('odClientId').value.trim();
  if (id && !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(id)) throw new Error('That is not an app ID. Copy the "Application (client) ID" from the app registration.');
  OD.setClientId(id);
  const action = odSetupAction || 'browse';
  odSetupAction = null;
  if (action === 'save' && S) { openReview(); return; }
  await withOd(action, action === 'open' ? odOpenAction : async () => { odPath = []; await renderOdBrowser(); });
});
$('odSignOut').onclick = () => { OD.signOut(); renderOdStart(); toast('Signed out of Microsoft on this phone.'); renderHome(); };

// Back from Microsoft sign-in: restore the session the redirect left behind, then continue.
async function afterSignIn() {
  let action;
  try {
    action = await OD.completeSignIn();
  } catch (e) {
    const saved = await loadSaved();
    if (saved) await resumeSaved(saved);
    throw e;
  }
  if (!action) return;
  const saved = await loadSaved();
  if (saved && !S) await resumeSaved(saved);
  renderOdStart();
  if (action === 'save' && S && S.od) { openReview(); toast('Signed in. Tap Save to OneDrive again.'); return; }
  if (action === 'refresh' && S && S.od) { await refreshOd(); return; }
  if (action === 'open') { await odOpenAction(); return; }
  odPath = [];
  await renderOdBrowser();
}

// ---------- wiring ----------
$('open').onclick = () => $('file').click();
$('openOther').onclick = () => $('file').click();
$('file').onchange = () => run(async () => {
  const f = $('file').files[0];
  $('file').value = '';
  if (!f) return;
  await loadIncoming(f.name, await f.arrayBuffer());
});

// Paste: the "Send to Handoff" Shortcut (shared from Word) leaves the document on the clipboard.
async function pasteDoc() {
  const { name, bytes } = await readClipboardDoc();
  if (await loadIncoming(name, bytes) === 'opened') toast(`Opened ${name} from Word.`);
}
$('paste').onclick = () => run(pasteDoc);
$('pasteOther').onclick = () => run(pasteDoc);

// Refresh: the newest copy from Word, with this session's changes put back on top.
$('refresh').onclick = () => run(async () => {
  const { name, bytes } = await readClipboardDoc();
  if (!(await rebase(name, bytes))) toast('Refresh cancelled. Nothing changed.');
  renderHome();
});
$('noticeDismiss').onclick = () => { S.notice = null; save(); renderHome(); };

$('clearAll').onclick = () => run(async () => {
  if (!confirmDiscard()) return;
  S = null;
  override = null;
  writeLS(LS_EMPTY, {});
  writeLS(LS_SEEN, {});
  writeLS(LS_PENDED, {});
  writeLS(LS_SIGNED, {});
  writeLS(LS_NIGHT_NOTE, {});
  writeRems([]);
  await clearSaved();
  await renderStart();
  renderHome();
  toast('Cleared from this device.');
});

$('undo').onclick = () => { undoLast(); renderHome(); };
$('export').onclick = () => openReview();
$('reviewExport').onclick = () => run(exportDoc);
$('reviewBack').onclick = () => renderHome();
$('reviewInsertAll').onclick = () => {
  const typed = pendingDrafts().filter((d) => d.inDoc);
  for (const d of typed) addText(d.bed, d.text);
  openReview();
  toast(`Inserted ${typed.length} note${typed.length === 1 ? '' : 's'}. Now save or export.`);
};

$('back').onclick = () => { if (okToLeave()) renderHome(); };
$('text').oninput = () => {
  const v = $('text').value;
  if (v.trim()) S.drafts[currentBed] = v; else delete S.drafts[currentBed];
  save();
  renderPreview();
};
function insertCurrent() {
  const text = $('text').value.trim();
  if (!text) return false;
  return addText(currentBed, text);
}
$('insert').onclick = () => {
  if (!okToLeave() || !insertCurrent()) return;
  toast(`Added to bed ${currentBed}`);
  renderHome();
};
// Insert, then straight on to the next bed that still needs an entry.
$('insertNext').onclick = () => {
  const from = currentBed;
  if (!okToLeave() || !insertCurrent()) return;
  const next = nextTodo(from);
  if (next === null) { renderHome(); toast(`Added to bed ${from}. Every bed is done.`); return; }
  openBed(next);
  toast(`Added to bed ${from}`);
};
$('bedPrev').onclick = () => { const b = adjacentBed(currentBed, -1); if (b !== null && okToLeave()) openBed(b); };
$('bedNext').onclick = () => { const b = adjacentBed(currentBed, 1); if (b !== null && okToLeave()) openBed(b); };

// Swipe left/right on the bed screen for the next/previous bed (not while in a text box).
let swipe = null;
$('bed').addEventListener('touchstart', (e) => {
  const t = e.touches[0];
  swipe = e.touches.length === 1 && !e.target.closest('textarea, input') ? { x: t.clientX, y: t.clientY } : null;
}, { passive: true });
$('bed').addEventListener('touchend', (e) => {
  if (!swipe) return;
  const t = e.changedTouches[0];
  const dx = t.clientX - swipe.x, dy = t.clientY - swipe.y;
  swipe = null;
  if (Math.abs(dx) < 80 || Math.abs(dy) > Math.abs(dx) / 2) return;
  const b = adjacentBed(currentBed, dx < 0 ? 1 : -1);
  if (b !== null && okToLeave()) openBed(b);
});

$('emptyToggle').onclick = () => {
  const on = !isEmptyBed(currentBed);
  setEmptyBed(currentBed, on);
  if (on) {
    const next = nextTodo(currentBed);
    toast(`Bed ${currentBed} marked empty`);
    if (next === null) renderHome(); else openBed(next);
  } else renderEmpty();
};

$('seenToggle').onclick = () => { setSeen(currentBed, !isSeen(currentBed)); renderEmpty(); };
$('floorToggle').onclick = () => { setFloor(currentBed, !hasFloor(currentBed)); renderEmpty(); };
$('nightToggle').onclick = () => { setNightNote(currentBed, !hasNightNote(currentBed)); renderEmpty(); };

$('menuSeen').onclick = () => { setSeen(menuBed, !isSeen(menuBed)); closeBedMenu(); renderHome(); };
$('menuEmpty').onclick = () => { setEmptyBed(menuBed, !isEmptyBed(menuBed)); closeBedMenu(); renderHome(); };
$('menuPended').onclick = () => { setNote(menuBed, noteStatus(menuBed) === 'pended' ? null : 'pended'); closeBedMenu(); renderHome(); };
$('menuSigned').onclick = () => { setNote(menuBed, noteStatus(menuBed) === 'signed' ? null : 'signed'); closeBedMenu(); renderHome(); };
$('menuFloor').onclick = () => { setFloor(menuBed, !hasFloor(menuBed)); closeBedMenu(); renderHome(); };
$('menuNight').onclick = () => { setNightNote(menuBed, !hasNightNote(menuBed)); closeBedMenu(); renderHome(); };
$('menuOpen').onclick = () => { const b = menuBed; closeBedMenu(); openBed(b); };
$('menuDischarge').onclick = () => { const b = menuBed; closeBedMenu(); discharge(b); };
$('discharge').onclick = () => discharge(currentBed);
$('menuCancel').onclick = closeBedMenu;
$('bedMenu').onclick = (e) => { if (e.target === $('bedMenu')) closeBedMenu(); };

$('phraseEdit').onclick = () => {
  $('phraseList').value = phrases().join('\n');
  $('phraseEditor').hidden = false;
  $('phraseList').focus();
};
$('phraseSave').onclick = () => {
  writeLS(LS_PHRASES, $('phraseList').value.split('\n').map((l) => l.trim()).filter(Boolean));
  $('phraseEditor').hidden = true;
  renderPhrases();
};
$('phraseCancel').onclick = () => { $('phraseEditor').hidden = true; };

$('summaryText').onclick = () => $('summaryText').classList.toggle('open');
$('checkLabel').onclick = () => {
  writeLS(LS_CHECK_OPEN, !readLS(LS_CHECK_OPEN, false));
  $('checkEditor').hidden = true;
  renderChecks();
};
$('checkEdit').onclick = () => {
  $('checkList').value = checklist().join('\n');
  $('checkEditor').hidden = false;
  $('checkList').focus();
};
$('checkSave').onclick = () => {
  const items = [...new Set($('checkList').value.split('\n').map((l) => l.trim()).filter(Boolean))];
  writeLS(LS_CHECKLIST, items.length ? items : DEFAULT_CHECKLIST);
  $('checkEditor').hidden = true;
  renderChecks();
};
$('checkCancel').onclick = () => { $('checkEditor').hidden = true; };

$('tagEdit').onclick = () => {
  $('overridePanel').hidden = !$('overridePanel').hidden;
};
$('ovDate').onchange = () => {
  if ($('ovDate').value) setOverride(fromISODate($('ovDate').value), currentShift().letter);
};
$('ovD').onclick = () => setOverride(currentShift().date, 'D');
$('ovN').onclick = () => setOverride(currentShift().date, 'N');
$('ovReset').onclick = () => { override = null; editing = null; $('overridePanel').hidden = true; renderBed(); };

// ---------- candy ----------
// A little reward: one candy for each bed marked seen and one for each note signed (live
// phone marks, all beds), towards a goal of 16 a shift. Counts past 16 keep going.
const CANDY_GOAL = 16;
function renderCandy() {
  const beds = S.scan.beds.map((b) => b.bed);
  const seen = beds.filter(isSeen).length;
  const signed = beds.filter((b) => noteStatus(b) === 'signed').length;
  const n = seen + signed;
  $('candy').classList.toggle('full', n >= CANDY_GOAL);
  $('candy').setAttribute('aria-valuenow', String(Math.min(n, CANDY_GOAL)));
  $('candyFill').style.width = `${Math.min(100, (n / CANDY_GOAL) * 100)}%`;
  $('candyText').textContent = n >= CANDY_GOAL
    ? `🍬 ${n}/${CANDY_GOAL} 🎉 Goal reached (${seen} seen, ${signed} signed)`
    : `🍬 ${n}/${CANDY_GOAL} (${seen} seen, ${signed} signed)`;
}

// ---------- unsaved changes ----------
// The home screen says how long changes have gone unsaved, with Save (OneDrive) or Export
// one tap away. It turns orange after 30 minutes, or in the last 30 minutes of a shift.
const UNSAVED_LATE_MIN = 30;
function nearShiftEnd(now = new Date()) {
  const m = now.getHours() * 60 + now.getMinutes();
  return (m >= 17 * 60 + 30 && m < 18 * 60) || (m >= 5 * 60 + 30 && m < 6 * 60);
}
function ago(ms) {
  const min = Math.floor(ms / 60000);
  if (min < 1) return 'just now';
  if (min < 60) return `${min} min ago`;
  const h = Math.floor(min / 60);
  return `${h} h ${min % 60} min ago`;
}
function renderUnsaved() {
  const show = !!S && !S.exported && S.ops.length > 0;
  $('unsavedBar').hidden = !show;
  if (!show) return;
  const since = S.unsavedSince || Date.now();
  const late = Date.now() - since >= UNSAVED_LATE_MIN * 60000 || nearShiftEnd();
  $('unsavedBar').classList.toggle('late', late);
  $('unsavedText').textContent = `Changes not saved since ${hhmm(since)} (${ago(Date.now() - since)}).${nearShiftEnd() ? ' Shift ends soon.' : ''}`;
  $('unsavedSave').textContent = S.od && !pendingDrafts().length ? 'Save to OneDrive' : S.od ? 'Review & save' : 'Review & export';
}
$('unsavedSave').onclick = () => (S.od && !pendingDrafts().length ? run(() => withOd('save', saveOd)) : openReview());

// ---------- reminders ----------
// Per-patient reminders ("Recheck lactate" at 14:00), kept on the phone. Due ones are listed
// at the top of the home screen and flagged on the grid; while the app is open a toast says
// when one comes due. A web app can't alert while it's closed, so each reminder can also go
// to iOS Reminders through the "Handoff Reminder" shortcut. Admitting a new patient to the
// bed drops that bed's reminders; finished ones are dropped 12 hours after they were due.
const LS_REMS = 'handoff.reminders', LS_REM_IOS = 'handoff.remIos';
const REM_KEEP_MS = 12 * 3600e3;
const readRems = () => readLS(LS_REMS, []).filter((r) => Date.now() - r.at < REM_KEEP_MS);
const writeRems = (rs) => writeLS(LS_REMS, rs);
const remsFor = (bed) => readRems().filter((r) => r.bed === bed).sort((a, b) => a.at - b.at);
const isDue = (r) => r.at <= Date.now();
const hhmm = (ms) => new Date(ms).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', hour12: false });
const dayNote = (ms) => (new Date(ms).toDateString() === new Date().toDateString() ? '' : ' tomorrow');
function remRow(r, withBed) {
  const li = document.createElement('li');
  li.className = isDue(r) ? 'due' : '';
  const w = document.createElement('span');
  w.className = 'when';
  w.textContent = hhmm(r.at) + dayNote(r.at);
  const t = withBed ? button(`Bed ${r.bed}: ${r.text}`, 'link what') : document.createElement('span');
  if (withBed) t.onclick = () => { if (S.scan.beds.some((b) => b.bed === r.bed)) openBed(r.bed); };
  else { t.className = 'what'; t.textContent = r.text; }
  const done = button('Done');
  done.setAttribute('aria-label', `Done: bed ${r.bed} ${r.text}`);
  done.onclick = () => {
    writeRems(readRems().filter((x) => x.id !== r.id));
    if (!$('bed').hidden) renderRems(); else renderHome();
  };
  li.append(w, t, done);
  return li;
}
function renderRems() {
  const list = $('remList');
  list.innerHTML = '';
  for (const r of remsFor(currentBed)) list.append(remRow(r, false));
  if (!$('remTime').value) {
    const d = new Date(Date.now() + 3600e3);
    $('remTime').value = `${String(d.getHours()).padStart(2, '0')}:00`;
  }
  $('remIos').checked = !!readLS(LS_REM_IOS, false);
}
function renderDue() {
  const due = readRems().filter(isDue).sort((a, b) => a.at - b.at);
  const card = $('dueCard');
  card.hidden = !due.length;
  card.innerHTML = '';
  if (!due.length) return;
  const h = document.createElement('h2');
  h.textContent = `Due now (${due.length})`;
  const ul = document.createElement('ul');
  ul.className = 'rems';
  for (const r of due) ul.append(remRow(r, true));
  card.append(h, ul);
}
// Today at hh:mm, or tomorrow if that time has passed.
function remAt(value, now = new Date()) {
  const [h, m] = value.split(':').map(Number);
  const d = new Date(now.getFullYear(), now.getMonth(), now.getDate(), h, m);
  if (d <= now) d.setDate(d.getDate() + 1);
  return d.getTime();
}
$('remIos').onchange = () => writeLS(LS_REM_IOS, $('remIos').checked);
$('remAdd').onclick = () => {
  const text = $('remText').value.trim().replace(/\s*\n\s*/g, ' ');
  if (!text || !$('remTime').value) { toast('Enter what and when.'); return; }
  const at = remAt($('remTime').value);
  const r = { id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`, bed: currentBed, text, at };
  writeRems([...readRems(), r]);
  $('remText').value = '';
  renderRems();
  toast(`Reminder for bed ${currentBed} at ${hhmm(at)}${dayNote(at)}`);
  if ($('remIos').checked) {
    // The shortcut gets two lines: the title, then the date and time for the alert.
    const d = new Date(at);
    const when = `${toISODate(d)} ${hhmm(at)}`;
    location.href = `shortcuts://run-shortcut?name=${encodeURIComponent('Handoff Reminder')}&input=text&text=${encodeURIComponent(`Bed ${currentBed}: ${text}\n${when}`)}`;
  }
};
// While the app is open: say when a reminder comes due, and keep the home screen current.
const announced = new Set(readRems().filter(isDue).map((r) => r.id));
setInterval(() => {
  if (!S || document.hidden) return;
  const fresh = readRems().filter((r) => isDue(r) && !announced.has(r.id));
  for (const r of fresh) announced.add(r.id);
  if (fresh.length) toast(`Due: ${fresh.map((r) => `bed ${r.bed} ${r.text}`).join('; ')}`);
  if (!$('home').hidden) { renderUnsaved(); renderDue(); if (fresh.length) renderHome(); }
  else if (!$('bed').hidden && fresh.length) renderRems();
}, 30000);

// Physical exam and drains (EVD, lumbar drain) for each patient: { bed: { who, exam, examAt,
// examHist: [{ at, exam }], evd, ld, drain } }. examHist holds the earlier exams, newest first,
// one per shift (see saveExam in tag.js). Phone only, never written to the document unless added to a note.
// Unlike the shift marks they stay until a new patient is admitted to the bed. `who` is a
// hash of the first words of the bed line (the name), not the name itself, so if someone
// else puts a different patient in the bed in Word, the old exam isn't shown for them.
const LS_EXAM = 'handoff.exam';
function patientKey(bed) {
  const b = S && S.scan.beds.find((x) => x.bed === bed);
  if (!b) return null;
  const words = paraText(b.para).toLowerCase().replace(/^\D*\d+\s*/, '').match(/[a-z]+/g) || [];
  let h = 5381;
  for (const c of words.slice(0, 2).join(' ')) h = ((h * 33) ^ c.charCodeAt(0)) >>> 0;
  return h.toString(36);
}
function examFor(bed) {
  const e = readLS(LS_EXAM, {})[bed];
  return e && e.who === patientKey(bed) ? e : null;
}
function setExam(bed, patch) {
  const all = readLS(LS_EXAM, {});
  if (!patch) delete all[bed];
  else {
    const e = { ...(examFor(bed) || {}), ...patch, who: patientKey(bed) };
    if (!e.exam && !(e.examHist && e.examHist.length) && !e.evd && !e.ld && !e.drain && !e.adm && !e.team && !e.acu && !e.floor && !(e.tasks && e.tasks.length)) delete all[bed]; else all[bed] = e;
  }
  writeLS(LS_EXAM, all);
  noteActivity();
}
// Floor (transfer) orders are in. Per patient, so it stays from shift to shift until cleared
// or a new patient is admitted.
const hasFloor = (bed) => !!(examFor(bed) || {}).floor;
const setFloor = (bed, on) => setExam(bed, { floor: !!on });
const drainLabel = (e) => (e ? [e.evd && 'EVD', e.ld && 'LD'].filter(Boolean).join('+') : '');
const stamp = (ms) => { const d = new Date(ms); return `${d.getMonth() + 1}/${d.getDate()} ${hhmm(ms)}`; };

function renderExam() {
  const e = examFor(currentBed) || {};
  for (const [id, on] of [['evdToggle', !!e.evd], ['ldToggle', !!e.ld]]) {
    $(id).setAttribute('aria-pressed', on);
    $(id).textContent = `${on ? '✓ ' : ''}${id === 'evdToggle' ? 'EVD' : 'Lumbar drain'}`;
  }
  $('drainNote').hidden = !(e.evd || e.ld || e.drain);
  if (document.activeElement !== $('drainNote')) $('drainNote').value = e.drain || '';
  $('examLabel').textContent = e.examAt ? `Physical exam · ${stamp(e.examAt)}` : 'Physical exam';
  $('examText').textContent = e.exam || 'No exam saved yet.';
  $('examText').classList.toggle('none', !e.exam);
  $('examText').hidden = false;
  $('examEdit').hidden = false;
  $('examEdit').textContent = e.exam ? 'Edit' : 'Add';
  $('examEditor').hidden = true;
  $('examToNote').hidden = !e.exam;
  renderExamHist(e.examHist || []);
}
// Earlier exams, newest first, folded under the current one.
function renderExamHist(hist) {
  const box = $('examHist');
  box.hidden = !hist.length;
  $('examHistCount').textContent = `Earlier exams (${hist.length})`;
  const list = $('examHistList');
  list.replaceChildren();
  for (const h of hist) {
    const li = document.createElement('li');
    const when = document.createElement('div');
    when.className = 'label note';
    when.textContent = `${makeTag(new Date(h.at))} · ${stamp(h.at)}`;
    const p = document.createElement('p');
    p.className = 'examText';
    p.textContent = h.exam;
    li.append(when, p);
    list.append(li);
  }
}
for (const [id, key] of [['evdToggle', 'evd'], ['ldToggle', 'ld']]) {
  $(id).onclick = () => {
    const e = examFor(currentBed) || {};
    setExam(currentBed, { [key]: !e[key] });
    renderExam();
  };
}
$('drainNote').onchange = () => { setExam(currentBed, { drain: $('drainNote').value.trim() }); renderExam(); };
$('examEdit').onclick = () => {
  $('examInput').value = (examFor(currentBed) || {}).exam || '';
  $('examText').hidden = true;
  $('examEdit').hidden = true;
  $('examToNote').hidden = true;
  $('examEditor').hidden = false;
  $('examInput').focus();
};
$('examCancel').onclick = () => renderExam();
$('examSave').onclick = () => {
  const exam = $('examInput').value.trim();
  const was = (examFor(currentBed) || {}).exam || '';
  if (exam !== was) setExam(currentBed, saveExam(examFor(currentBed), exam));
  renderExam();
  if (exam !== was) toast(exam ? `Saved the exam for bed ${currentBed}` : `Cleared the exam for bed ${currentBed}`);
};
// Put the exam into the note box, so it can go into the document with Insert.
$('examToNote').onclick = () => {
  const e = examFor(currentBed);
  if (!e || !e.exam) return;
  const ta = $('text');
  const cur = ta.value.trimEnd();
  ta.value = `${cur}${cur ? ' ' : ''}Exam: ${e.exam.replace(/\s*\n+\s*/g, '; ')}`;
  ta.dispatchEvent(new Event('input'));
  ta.scrollIntoView({ block: 'center' });
};

// Day of admission and primary team on downgrade, at the top right beside the patient line.
// Kept with the exam (phone only, per patient). Hospital day 1 is the day of admission.
function renderMeta() {
  const e = examFor(currentBed) || {};
  if (e.adm) {
    const d = fromISODate(e.adm);
    const today = new Date();
    const hd = Math.round((new Date(today.getFullYear(), today.getMonth(), today.getDate()) - d) / 864e5) + 1;
    $('admText').textContent = `Adm ${d.getMonth() + 1}/${d.getDate()} · HD${hd}`;
  } else $('admText').textContent = 'Admit day';
  $('admDate').value = e.adm || '';
  $('admBtn').classList.toggle('unset', !e.adm);
  $('teamText').textContent = e.team ? `Down: ${e.team}` : 'Downgrade team';
  $('teamBtn').classList.toggle('unset', !e.team);
  const known = ['', 'ISG', 'Trauma', 'None'];
  $('teamSel').value = known.includes(e.team || '') ? (e.team || '') : '__other';
}
$('admDate').onchange = () => { setExam(currentBed, { adm: $('admDate').value || null }); renderMeta(); };
$('teamSel').onchange = () => {
  let team = $('teamSel').value;
  if (team === '__other') {
    const was = (examFor(currentBed) || {}).team;
    team = (prompt('Primary team on downgrade', ['ISG', 'Trauma', 'None'].includes(was) ? '' : was || '') || '').trim();
    if (!team) { renderMeta(); return; }
  }
  setExam(currentBed, { team: team || null });
  renderMeta();
};

// The summary (first paragraph under the bed line) is older text, so it is read-only in the
// block, but it goes stale: Edit replaces it after a confirm showing old and new. Undo and
// Refresh from Word treat it like any edit; it doesn't count as this shift's note.
$('summaryEdit').onclick = () => {
  if (!summaryLine) return;
  $('summaryInput').value = summaryLine.text;
  $('summaryText').hidden = true;
  $('summaryEdit').hidden = true;
  $('summaryEditor').hidden = false;
  $('summaryInput').focus();
};
$('summaryCancel').onclick = () => renderSummary();
$('summarySave').onclick = () => {
  const l = summaryLine;
  const line = $('summaryInput').value.replace(/\s*\n+\s*/g, ' ').trim();
  if (!l || !line || line === l.text) { renderSummary(); return; }
  if (lineTag(line)) { alert('A summary can\'t start with a shift tag. Add notes with the box below instead.'); return; }
  if (!confirm(`Change the summary for bed ${currentBed}?\n\nWas:\n${l.text}\n\nNow:\n${line}`)) return;
  doOp({ kind: 'edit', summary: true, bed: currentBed, index: l.index, prev: l.text, line, bedLine: bedLineOf(currentBed) });
  toast(`Updated the summary for bed ${currentBed}`);
  renderBed();
};

// ---------- acuity, rounding order ----------
// Acuity (1 high, 2 medium, 3 low) is kept with the exam (phone only, per patient). The grid
// can be sorted by bed number, by acuity, or in your own rounding order; Insert & next and
// ‹ › follow the same order. The rounding order is a list of bed numbers on the phone.
const ACU = { 1: 'High', 2: 'Medium', 3: 'Low' };
const acuityOf = (bed) => (examFor(bed) || {}).acu || null;
function setAcuity(bed, acu) { setExam(bed, { acu: acu || null }); }
const LS_SORT = 'handoff.sort', LS_ROUND = 'handoff.round';
const SORTS = { bed: 'Bed #', acuity: 'Acuity', round: 'My order' };
const sortMode = () => (SORTS[readLS(LS_SORT, 'bed')] ? readLS(LS_SORT, 'bed') : 'bed');
function orderBeds(list, mode = sortMode()) {
  const byNum = [...list].sort((a, b) => a - b);
  if (mode === 'acuity') return byNum.sort((a, b) => (acuityOf(a) || 9) - (acuityOf(b) || 9) || a - b);
  if (mode === 'round') {
    const pos = new Map(readLS(LS_ROUND, []).map((b, i) => [b, i]));
    return byNum.sort((a, b) => (pos.has(a) ? pos.get(a) : 1e6 + a) - (pos.has(b) ? pos.get(b) : 1e6 + b));
  }
  return byNum;
}
function renderSortSeg() {
  for (const [k, label] of Object.entries(SORTS)) {
    $(`sort-${k}`).textContent = label;
    $(`sort-${k}`).setAttribute('aria-pressed', String(k === sortMode()));
  }
  $('roundEdit').hidden = sortMode() !== 'round';
}
for (const k of Object.keys(SORTS)) {
  $(`sort-${k}`).onclick = () => {
    writeLS(LS_SORT, k);
    if (k === 'round' && !readLS(LS_ROUND, []).length) { renderHome(); openRoundOrder(); return; }
    renderHome();
  };
}

// The rounding order editor: drag a bed by its handle, or use ↑ ↓.
let roundList = [];
function openRoundOrder() {
  roundList = orderBeds(viewBeds(), 'round');
  renderRoundOrder();
  $('roundSheet').hidden = false;
}
function renderRoundOrder() {
  const ul = $('roundList');
  ul.innerHTML = '';
  roundList.forEach((bed, i) => {
    const li = document.createElement('li');
    li.className = 'roundRow';
    li.dataset.bed = bed;
    const h = document.createElement('span');
    h.className = 'handle';
    h.textContent = '≡';
    h.setAttribute('aria-hidden', 'true');
    const t = document.createElement('span');
    t.className = 'roundName';
    const acu = acuityOf(bed);
    const name = bedLineOf(bed).replace(/^\D*\d+\s*/, '').split(/\s{2,}|,\s*\d/)[0];
    t.textContent = `${bed}  ${name}`;
    if (acu) { const a = document.createElement('span'); a.className = `acuDot acu${acu}`; a.title = `Acuity ${ACU[acu]}`; t.prepend(a); }
    const up = button('↑'), down = button('↓');
    up.setAttribute('aria-label', `Move bed ${bed} up`);
    down.setAttribute('aria-label', `Move bed ${bed} down`);
    up.disabled = i === 0;
    down.disabled = i === roundList.length - 1;
    up.onclick = () => { roundList.splice(i - 1, 0, roundList.splice(i, 1)[0]); renderRoundOrder(); };
    down.onclick = () => { roundList.splice(i + 1, 0, roundList.splice(i, 1)[0]); renderRoundOrder(); };
    li.append(h, t, up, down);
    dragRow(h, li);
    ul.append(li);
  });
}
function dragRow(handle, li) {
  handle.addEventListener('pointerdown', (e) => {
    e.preventDefault();
    handle.setPointerCapture(e.pointerId);
    li.classList.add('dragging');
    const move = (ev) => {
      const rows = [...$('roundList').children];
      const over = rows.find((r) => r !== li && ev.clientY >= r.getBoundingClientRect().top && ev.clientY <= r.getBoundingClientRect().bottom);
      if (!over) return;
      const below = rows.indexOf(over) > rows.indexOf(li);
      over.parentNode.insertBefore(li, below ? over.nextSibling : over);
    };
    const up = () => {
      handle.removeEventListener('pointermove', move);
      handle.removeEventListener('pointerup', up);
      handle.removeEventListener('pointercancel', up);
      roundList = [...$('roundList').children].map((r) => Number(r.dataset.bed));
      renderRoundOrder();
    };
    handle.addEventListener('pointermove', move);
    handle.addEventListener('pointerup', up);
    handle.addEventListener('pointercancel', up);
  });
}
$('roundEdit').onclick = openRoundOrder;
$('roundAcuity').onclick = () => { roundList = orderBeds(roundList, 'acuity'); renderRoundOrder(); };
$('roundReset').onclick = () => { roundList = orderBeds(roundList, 'bed'); renderRoundOrder(); };
$('roundCancel').onclick = () => { $('roundSheet').hidden = true; };
$('roundSave').onclick = () => {
  // Beds outside this view keep their places after the ones edited here.
  const rest = readLS(LS_ROUND, []).filter((b) => !roundList.includes(b));
  writeLS(LS_ROUND, [...roundList, ...rest]);
  writeLS(LS_SORT, 'round');
  $('roundSheet').hidden = true;
  renderHome();
};
function renderAcuity() {
  const acu = acuityOf(currentBed);
  $('acuText').textContent = acu ? `● ${ACU[acu]}` : 'Acuity';
  $('acuSel').setAttribute('aria-label', acu ? `Acuity: ${ACU[acu]}` : 'Acuity');
  $('acuBtn').className = `metaBtn${acu ? ` acuBtn acu${acu}` : ' unset'}`;
  $('acuSel').value = acu ? String(acu) : '';
}
$('acuSel').onchange = () => { setAcuity(currentBed, Number($('acuSel').value) || null); renderAcuity(); };
for (const n of [1, 2, 3]) {
  $(`menuAcu${n}`).onclick = () => { setAcuity(menuBed, acuityOf(menuBed) === n ? null : n); closeBedMenu(); renderHome(); };
}

// ---------- tasks ----------
// A per-patient to-do list that carries over from shift to shift until ticked off. Kept with
// the exam (phone only, per patient, dropped when a new patient is admitted). A ticked task
// stays, struck through, until 6 hours after the end of the shift it was ticked in.
const tasksFor = (bed) => ((examFor(bed) || {}).tasks || []).filter((t) => !t.done || isLive(t.done));
const openTasks = (bed) => tasksFor(bed).filter((t) => !t.done);
function setTasks(bed, tasks) { setExam(bed, { tasks: tasks.filter((t) => !t.done || isLive(t.done)) }); }
function renderTasks() {
  const ts = tasksFor(currentBed);
  const open = ts.filter((t) => !t.done).length;
  $('taskLabel').textContent = open ? `Tasks (${open} open)` : 'Tasks';
  const ul = $('taskList');
  ul.innerHTML = '';
  for (const t of ts) {
    const li = document.createElement('li');
    li.className = 'task' + (t.done ? ' done' : '');
    const lab = document.createElement('label');
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = !!t.done;
    cb.onchange = () => {
      setTasks(currentBed, tasksFor(currentBed).map((x) => (x.id === t.id ? { ...x, done: cb.checked ? clockTag() : null } : x)));
      renderTasks();
    };
    const span = document.createElement('span');
    span.textContent = t.text;
    lab.append(cb, span);
    const del = button('×', 'link small');
    del.setAttribute('aria-label', `Delete task: ${t.text}`);
    del.onclick = () => { setTasks(currentBed, tasksFor(currentBed).filter((x) => x.id !== t.id)); renderTasks(); };
    li.append(lab, del);
    ul.append(li);
  }
}
$('taskAdd').onclick = () => {
  const text = $('taskText').value.trim();
  if (!text) { $('taskText').focus(); return; }
  setTasks(currentBed, [...tasksFor(currentBed), { id: Date.now().toString(36) + Math.random().toString(36).slice(2, 6), text, done: null, at: Date.now() }]);
  $('taskText').value = '';
  renderTasks();
};
$('taskText').onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); $('taskAdd').click(); } };

// ---------- move patient ----------
// Phone-only things for the patient (marks, checklist, exam, drains, acuity, tasks,
// reminders, the unsent draft) follow them from bed `from` to bed `to`; anything left at
// `to` from an earlier patient is dropped.
function movePhoneData(from, to) {
  const mv = (o) => { if (from in o) o[to] = o[from]; else delete o[to]; delete o[from]; return o; };
  for (const k of [LS_SEEN, LS_EMPTY, LS_PENDED, LS_SIGNED, LS_NIGHT_NOTE, LS_CHECKS, LS_EXAM]) writeLS(k, mv(readLS(k, {})));
  writeRems(readRems().filter((r) => r.bed !== to).map((r) => (r.bed === from ? { ...r, bed: to } : r)));
  mv(S.drafts);
  save();
}
function movePatient(from) {
  const b = S.scan.beds.find((x) => x.bed === from);
  if (!b) return;
  const prev = paraText(b.para);
  const ans = prompt(`Move the patient in bed ${from} to which bed?\n\n${prev}`);
  if (ans == null || !ans.trim()) return;
  const to = Number(ans.trim());
  if (!Number.isInteger(to) || to < 1 || to > 999) { alert('Enter a bed number from 1 to 999.'); return; }
  if (to === from) return;
  if (S.scan.beds.some((x) => x.bed === to)) { alert(`Bed ${to} already has a patient. Move or discharge them first.`); return; }
  const line = prev.replace(/\d{1,3}/, String(to));
  const n = blockLines(S.scan, from).length;
  if (!confirm(`Move to bed ${to}?\n\nThe bed line becomes:\n${line}\n\nIt and the ${n} line${n === 1 ? '' : 's'} under it go to bed ${to}'s place in the document, and bed ${from} is left open. Marks, checklist, exam, drains, acuity, tasks and reminders move too. Undo moves the patient back.`)) return;
  doOp({ kind: 'move', bed: from, to, prev, line });
  if (!S.scan.beds.some((x) => x.bed === to)) {
    revertOp(S, S.ops.pop(), S.undos.pop());
    changed();
    alert(`Bed ${to} could not be placed in order. Check the bed numbers in the document.`);
    return;
  }
  movePhoneData(from, to);
  // The rounding order keeps its places by bed; the new bed takes the old one's place if it had none.
  const order = readLS(LS_ROUND, []);
  if (order.includes(from) && !order.includes(to)) writeLS(LS_ROUND, order.map((x) => (x === from ? to : x)));
  if (!$('bed').hidden) openBed(to); else renderHome();
  toast(`Moved bed ${from} to bed ${to}`);
}
$('menuMove').onclick = () => { const b = menuBed; closeBedMenu(); movePatient(b); };
$('moveBed').onclick = () => movePatient(currentBed);

// ---------- sync with another device by QR code ----------
// The sender shows its session (the document changes) and phone-only data as a loop of QR
// codes, encrypted with a code shown on its screen. The receiver reads them with the camera,
// takes the typed code, and merges: document changes go on top of its own (as Refresh from
// Word does), phone-only data is merged per bed with the newer change winning.
const FRAME_MS = 650;

function syncPayload() {
  const ls = {};
  for (const k of Object.keys(SYNC.SYNC_KEYS)) {
    const v = readLS(k, null);
    if (v != null) ls[k] = v;
  }
  return {
    v: 1, at: Date.now(), name: S.name, modified: S.modified ? S.modified.toISOString() : null,
    ops: S.ops, drafts: S.drafts, ls, stamps: SYNC.pruneStamps(readLS(LS_STAMPS, {})),
  };
}

function stopSync() {
  if (syncSend) { clearInterval(syncSend.timer); syncSend = null; }
  if (syncRecv) {
    clearTimeout(syncRecv.timer);
    if (syncRecv.stream) for (const t of syncRecv.stream.getTracks()) t.stop();
    $('syncVideo').srcObject = null;
    syncRecv = null;
  }
}

function openSync() {
  stopSync();
  $('syncChoose').hidden = false;
  $('syncSendPanel').hidden = true;
  $('syncRecvPanel').hidden = true;
  show('sync');
}

function drawQr(text) {
  const qr = qrcode(0, 'M');
  qr.addData(text, 'Alphanumeric');
  qr.make();
  const n = qr.getModuleCount(), quiet = 4, total = n + quiet * 2;
  const c = $('syncQr');
  const cell = Math.max(2, Math.floor(Math.min(920, (c.clientWidth || 460) * (window.devicePixelRatio || 1)) / total));
  c.width = c.height = cell * total;
  const ctx = c.getContext('2d');
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, c.width, c.height);
  ctx.fillStyle = '#000';
  for (let r = 0; r < n; r++) for (let k = 0; k < n; k++) if (qr.isDark(r, k)) ctx.fillRect((k + quiet) * cell, (r + quiet) * cell, cell, cell);
}

function showFrame() {
  const s = syncSend;
  drawQr(s.frames[s.i]);
  $('syncFrameNo').textContent = `QR code ${s.i + 1} of ${s.frames.length}`;
}

async function startSend() {
  stopSync();
  const code = SYNC.randomCode();
  const id = SYNC.randomCode().slice(0, 4);
  const payload = syncPayload();
  const text = await SYNC.seal(payload, code);
  const frames = SYNC.makeFrames(text, id);
  $('syncChoose').hidden = true;
  $('syncSendPanel').hidden = false;
  $('syncCode').textContent = SYNC.showCode(code);
  const n = payload.ops.length;
  $('syncSendNote').textContent = `Sending ${n} document change${n === 1 ? '' : 's'} and this device's marks, checklist, exam, tasks and reminders, as they are now (${hhmm(payload.at)}). Changes made after this need a new send.`;
  syncSend = { frames, i: 0, paused: false, timer: null };
  $('syncPause').textContent = 'Pause';
  $('syncStep').hidden = true;
  showFrame();
  if (frames.length > 1) {
    syncSend.timer = setInterval(() => {
      if (!syncSend || syncSend.paused) return;
      syncSend.i = (syncSend.i + 1) % syncSend.frames.length;
      showFrame();
    }, FRAME_MS);
  } else {
    $('syncPause').hidden = true;
  }
}
$('syncPause').onclick = () => {
  if (!syncSend) return;
  syncSend.paused = !syncSend.paused;
  $('syncPause').textContent = syncSend.paused ? 'Play' : 'Pause';
  $('syncStep').hidden = !syncSend.paused;
};
$('syncStep').onclick = () => {
  if (!syncSend) return;
  syncSend.i = (syncSend.i + 1) % syncSend.frames.length;
  showFrame();
};

function recvStatus() {
  const c = syncRecv && syncRecv.collector;
  let t;
  if (!c || !c.count) t = 'Point the camera at the QR code on the other device.';
  else if (c.done) t = `All ${c.count} QR code${c.count === 1 ? '' : 's'} read.${SYNC.codeOk(SYNC.normalizeCode($('syncCodeIn').value)) ? '' : ' Type the code shown on the other device.'}`;
  else t = `Read ${c.got} of ${c.count} QR codes. Keep the camera on the screen (missing: ${c.missing().join(', ')}).`;
  $('syncStatus').textContent = t;
  $('syncMerge').disabled = !(c && c.done && SYNC.codeOk(SYNC.normalizeCode($('syncCodeIn').value)));
}

// One reading of a QR code (from the camera, or from tests).
function onSyncCode(text) {
  const r = syncRecv;
  if (!r || r.collector.done) return;
  if (!r.collector.add(text)) return;
  if (r.collector.done) {
    clearTimeout(r.timer);
    if (r.stream) for (const t of r.stream.getTracks()) t.stop();
    r.stream = null;
    $('syncVideo').hidden = true;
    if (navigator.vibrate) navigator.vibrate(80);
  }
  recvStatus();
}

const scanCanvas = document.createElement('canvas');
async function scanTick() {
  const r = syncRecv;
  if (!r || !r.stream || r.collector.done) return;
  const v = $('syncVideo');
  try {
    if (v.readyState >= 2 && v.videoWidth) {
      if (r.detector) {
        for (const c of await r.detector.detect(v)) onSyncCode(c.rawValue);
      } else {
        // jsQR can miss a sharp code at one particular size, so alternate between two.
        r.small = !r.small;
        const scale = Math.min(1, (r.small ? 800 : 1000) / Math.max(v.videoWidth, v.videoHeight));
        const w = Math.round(v.videoWidth * scale), h = Math.round(v.videoHeight * scale);
        scanCanvas.width = w; scanCanvas.height = h;
        const ctx = scanCanvas.getContext('2d', { willReadFrequently: true });
        ctx.drawImage(v, 0, 0, w, h);
        const res = jsQR(ctx.getImageData(0, 0, w, h).data, w, h, { inversionAttempts: 'dontInvert' });
        if (res) onSyncCode(res.data);
      }
    }
  } catch (e) { console.warn('scan', e); }
  if (syncRecv === r && r.stream) r.timer = setTimeout(scanTick, 60);
}

async function startRecv() {
  stopSync();
  $('syncChoose').hidden = true;
  $('syncRecvPanel').hidden = false;
  $('syncError').hidden = true;
  $('syncCodeIn').value = '';
  $('syncVideo').hidden = false;
  syncRecv = { stream: null, timer: null, detector: null, collector: new SYNC.FrameCollector() };
  const r = syncRecv;
  recvStatus();
  try {
    if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) throw new Error('no camera');
    const stream = await navigator.mediaDevices.getUserMedia({
      video: { facingMode: { ideal: 'environment' }, width: { ideal: 1280 }, height: { ideal: 720 } }, audio: false,
    });
    if (syncRecv !== r) { for (const t of stream.getTracks()) t.stop(); return; }
    r.stream = stream;
    $('syncVideo').srcObject = stream;
    await $('syncVideo').play().catch(() => {});
    if ('BarcodeDetector' in window) {
      try {
        if ((await window.BarcodeDetector.getSupportedFormats()).includes('qr_code')) r.detector = new window.BarcodeDetector({ formats: ['qr_code'] });
      } catch { r.detector = null; }
    }
    scanTick();
  } catch (e) {
    console.warn('camera', e);
    $('syncVideo').hidden = true;
    $('syncError').textContent = e && e.name === 'NotAllowedError'
      ? 'Handoff is not allowed to use the camera. Allow it in the browser or iOS Settings, then tap Back and Receive again.'
      : 'No camera could be opened on this device. Send from this device instead, and receive on the other one.';
    $('syncError').hidden = false;
  }
}

// Put the other device's changes into this session. Its document changes go on top of
// ours: ones we already have are skipped, ones that no longer fit are listed.
function mergeSync(p) {
  const used = new Set();
  const failed = [];
  let applied = 0, present = 0;
  (p.ops || []).forEach((op, i) => {
    let r;
    try { r = resolveOp(S.scan, op, used, p.ops.slice(i + 1)); } catch (e) { r = { status: 'failed', reason: e.message }; }
    if (r.status === 'apply') {
      try {
        const rec = applyOp(S, r.op);
        if (r.op.kind === 'add' || r.op.kind === 'bed') used.add(rec.node);
        S.undos.push(rec);
        S.ops.push(r.op);
        applied++;
      } catch (e) {
        failed.push(`${e.message}: ${op.line || op.prev}`);
      }
    } else if (r.status === 'present') {
      if (r.para && isNote(op)) S.mine.add(r.para);
      present++;
    } else {
      failed.push(`${r.reason}: ${op.line || op.prev}`);
    }
  });
  for (const [bed, d] of Object.entries(p.drafts || {})) if (d && !S.drafts[bed]) S.drafts[bed] = d;
  const m = SYNC.mergeData(
    Object.fromEntries(Object.keys(SYNC.SYNC_KEYS).map((k) => [k, readLS(k, null)])),
    readLS(LS_STAMPS, {}), p.ls || {}, p.stamps || {},
  );
  for (const [k, v] of Object.entries(m.values)) setLS(k, v);
  setLS(LS_STAMPS, SYNC.pruneStamps(m.stamps));
  if (applied) {
    if (S.exported || !S.unsavedSince) S.unsavedSince = Date.now();
    S.exported = false;
    noteActivity();
    changed();
  } else {
    save();
  }
  const parts = [`Synced from the other device: ${applied} document change${applied === 1 ? '' : 's'} added`];
  if (present) parts.push(`${present} already here`);
  parts.push(`${m.changed} phone-only item${m.changed === 1 ? '' : 's'} updated`);
  const text = `${parts.join(', ')}.`;
  if (failed.length) S.notice = { text: `${text} These could not be put in, so redo them by hand:`, items: failed };
  toast(text);
  return { applied, present, failed, phone: m.changed };
}

$('syncCodeIn').oninput = () => { $('syncError').hidden = true; recvStatus(); };
$('syncCodeIn').onkeydown = (e) => { if (e.key === 'Enter' && !$('syncMerge').disabled) $('syncMerge').click(); };
$('syncMerge').onclick = () => run(async () => {
  const r = syncRecv;
  if (!r || !r.collector.done) return;
  const code = SYNC.normalizeCode($('syncCodeIn').value);
  $('syncMerge').disabled = true;
  $('syncStatus').textContent = 'Unlocking…';
  let p;
  try {
    p = await SYNC.open(r.collector.text(), code);
  } catch (e) {
    $('syncError').textContent = e.message;
    $('syncError').hidden = false;
    recvStatus();
    return;
  }
  const n = (p.ops || []).length;
  const sentAt = hhmm(p.at || Date.now());
  if (p.name && p.name !== S.name
    && !confirm(`The other device has "${p.name}" open, but this one has "${S.name}".\n\nPut its changes into "${S.name}" anyway?`)) { recvStatus(); return; }
  if (!confirm(`Merge from the other device (sent ${sentAt})?\n\nIt has ${n} document change${n === 1 ? '' : 's'} and its marks, checklist, exam, tasks and reminders. Changes already here are skipped. For marks and the rest, whichever device changed a bed last wins. Undo takes back the document changes one by one.`)) { recvStatus(); return; }
  mergeSync(p);
  stopSync();
  show('home');
  renderHome();
});

$('syncOpen').onclick = openSync;
$('syncBack').onclick = () => { show('home'); renderHome(); };
$('syncSend').onclick = () => run(startSend);
$('syncRecv').onclick = () => run(startRecv);
// Tests feed QR readings straight in.
window.__handoffSync = { onSyncCode, frames: () => syncSend && syncSend.frames };

if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
if ('serviceWorker' in navigator && location.protocol === 'https:') {
  navigator.serviceWorker.register('sw.js').catch((e) => console.warn('sw', e));
}

renderHome();
renderStart().then(() => run(afterSignIn));
