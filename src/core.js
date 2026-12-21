// Docx bed detection and append-only insertion. No DOM globals: the caller
// passes { DOMParser, XMLSerializer } so this runs in the browser and in Node tests.

import { lineTag } from './tag.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const DOC_PATH = 'word/document.xml';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

export const BED_MIN = 31;
export const BED_MAX = 72;
// Numbers in the range that are not real beds on the unit, so never reported missing.
export const NO_BED = new Set([32, 33, 35, 49, 51, 55, 65, 67, 69, 71]);
const BED_RE = /^\s*(\d{1,3})\s/;
// A bed line someone has tagged in Word, such as "NEW 45 Smith", "*NEW* 45" or
// "New admit: 45". Up to three short words with no digits before the number, on a
// line styled like the other bed lines.
const PREFIXED_BED_RE = /^\s*((?:[^\d\s]+\s*){1,3}?)(\d{1,3})\s/;

const isW = (n, local) => n.nodeType === 1 && n.namespaceURI === W && n.localName === local;
const isFallback = (n) => n.nodeType === 1 && n.namespaceURI === MC && n.localName === 'Fallback';

function childW(el, local) {
  for (let c = el.firstChild; c; c = c.nextSibling) if (isW(c, local)) return c;
  return null;
}

// Paragraphs in document order, including tables and text boxes. mc:Fallback
// holds a duplicate of each modern text box, so it is skipped.
export function collectParagraphs(doc) {
  const body = doc.getElementsByTagNameNS(W, 'body')[0];
  const out = [];
  (function walk(el) {
    for (let c = el.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1 || isFallback(c)) continue;
      if (isW(c, 'p')) out.push(c);
      walk(c);
    }
  })(body);
  return out;
}

// Visible text of one paragraph, excluding deleted text and nested text boxes.
export function paraText(p) {
  let s = '';
  (function walk(el) {
    for (let c = el.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1 || isFallback(c) || isW(c, 'txbxContent') || isW(c, 'del')) continue;
      if (isW(c, 't')) s += c.textContent;
      else if (isW(c, 'tab')) s += '\t';
      else if (isW(c, 'br')) s += '\n';
      else walk(c);
    }
  })(p);
  return s;
}

// Formatting fingerprint used only to break ties between equally long bed sequences.
function signature(p) {
  const pPr = childW(p, 'pPr');
  const style = pPr && childW(pPr, 'pStyle');
  const r = firstTextRun(p);
  const rPr = r && childW(r, 'rPr');
  const sz = rPr && childW(rPr, 'sz');
  return [
    style ? style.getAttributeNS(W, 'val') : '',
    rPr && childW(rPr, 'b') ? 'b' : '',
    sz ? sz.getAttributeNS(W, 'val') : '',
  ].join('|');
}

function firstTextRun(p) {
  let found = null;
  (function walk(el) {
    for (let c = el.firstChild; c && !found; c = c.nextSibling) {
      if (c.nodeType !== 1 || isFallback(c) || isW(c, 'txbxContent') || isW(c, 'del')) continue;
      if (isW(c, 'r')) {
        const t = childW(c, 't');
        if (t && t.textContent.trim()) found = c;
      } else walk(c);
    }
  })(p);
  return found;
}

// Bed starts are paragraphs beginning with 31-72 (or a number in `extra`, beds the user
// added outside the usual range) + whitespace, strictly ascending. A few words before
// the number ("NEW 45") are allowed when the bed has no plain line.
// Stray matches ("40 mg" inside bed 35) are dropped by keeping the longest
// strictly increasing subsequence; ties prefer the majority bed formatting.
export function detectBeds(doc, extra = new Set()) {
  const paras = collectParagraphs(doc);
  const texts = paras.map(paraText);
  let cands = [];
  const isBed = (n) => (n >= BED_MIN && n <= BED_MAX) || extra.has(n);
  texts.forEach((t, i) => {
    const m = BED_RE.exec(t);
    if (!m) return;
    const bed = Number(m[1]);
    if (isBed(bed)) cands.push({ bed, index: i, sig: signature(paras[i]) });
  });
  // A prefixed line only counts for a bed with no plain line, so "BP 40 ..." in a note
  // cannot take over bed 40, and never for a number that is not a bed on the unit.
  const plain = new Set(cands.map((c) => c.bed));
  texts.forEach((t, i) => {
    if (BED_RE.test(t)) return;
    const m = PREFIXED_BED_RE.exec(t);
    if (!m || m[1].trim().length > 20 || !/[A-Za-z]/.test(m[1])) return;
    const bed = Number(m[2]);
    if (!isBed(bed) || plain.has(bed) || (NO_BED.has(bed) && !extra.has(bed))) return;
    cands.push({ bed, index: i, sig: signature(paras[i]), prefixed: true });
  });

  const counts = {};
  for (const c of cands) if (!c.prefixed) counts[c.sig] = (counts[c.sig] || 0) + 1;
  const major = Object.keys(counts).sort((a, b) => counts[b] - counts[a])[0];
  // A prefixed line must also look like the other bed lines (same style and bold; size
  // varies, e.g. in tables), so "Hgb 44 ..." in a note is not read as a missing bed 44.
  const look = (sig) => sig.split('|').slice(0, 2).join('|');
  cands = cands.filter((c) => !c.prefixed || look(c.sig) === look(major)).sort((a, b) => a.index - b.index);

  // Weighted LIS: length dominates, signature match breaks ties.
  const score = [], prev = [];
  cands.forEach((c, i) => {
    const w = (c.prefixed ? 998 : 1000) + (c.sig === major ? 1 : 0);
    score[i] = w; prev[i] = -1;
    for (let j = 0; j < i; j++) {
      if (cands[j].bed < c.bed && score[j] + w > score[i]) { score[i] = score[j] + w; prev[i] = j; }
    }
  });
  let best = -1;
  score.forEach((s, i) => { if (best < 0 || s > score[best]) best = i; });
  const picked = [];
  for (let i = best; i >= 0; i = prev[i]) picked.unshift(cands[i]);

  const beds = picked.map((c, k) => {
    const end = k + 1 < picked.length ? picked[k + 1].index : paras.length;
    return { bed: c.bed, index: c.index, end, para: paras[c.index] };
  });
  const found = new Set(beds.map((b) => b.bed));
  const missing = [];
  for (let n = BED_MIN; n <= BED_MAX; n++) if (!found.has(n) && !NO_BED.has(n)) missing.push(n);
  return { paras, texts, beds, missing };
}

// Last non-empty paragraph of the block, or the bed paragraph if the block has no body.
export function anchorFor(scan, bed) {
  const b = scan.beds.find((x) => x.bed === bed);
  if (!b) throw new Error(`Bed ${bed} not found`);
  for (let i = b.end - 1; i > b.index; i--) {
    if (scan.texts[i].trim()) return { para: scan.paras[i], text: scan.texts[i], isBedLine: false };
  }
  return { para: b.para, text: scan.texts[b.index], isBedLine: true };
}

const STRIP = ['sectPr', 'pPrChange', 'rPrChange', 'ins', 'del', 'moveFrom', 'moveTo'];

function stripTracked(el) {
  for (const local of STRIP) {
    const found = el.getElementsByTagNameNS(W, local);
    for (let i = found.length - 1; i >= 0; i--) found[i].parentNode.removeChild(found[i]);
  }
  return el;
}

// A paragraph holding `line` with `src`'s paragraph and run formatting.
function buildPara(doc, src, line) {
  const p = doc.createElementNS(W, 'w:p');
  const pPr = childW(src, 'pPr');
  if (pPr) p.appendChild(stripTracked(pPr.cloneNode(true)));

  const r = doc.createElementNS(W, 'w:r');
  const run = firstTextRun(src);
  const rPr = run && childW(run, 'rPr');
  if (rPr) r.appendChild(stripTracked(rPr.cloneNode(true)));
  line.split(/\r?\n/).forEach((part, i) => {
    if (i) r.appendChild(doc.createElementNS(W, 'w:br'));
    const t = doc.createElementNS(W, 'w:t');
    t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    t.appendChild(doc.createTextNode(part));
    r.appendChild(t);
  });
  p.appendChild(r);
  return p;
}

// Append a new paragraph after the block's anchor, copying its paragraph and run formatting.
// Returns the inserted node (for undo).
export function insertEntry(doc, scan, bed, line) {
  const { para: anchor } = anchorFor(scan, bed);
  const p = buildPara(doc, anchor, line);
  anchor.parentNode.insertBefore(p, anchor.nextSibling);
  return p;
}

// A new bed paragraph (`line` starts with the bed number) at its place in ascending order,
// formatted like the neighbouring bed line. Returns the inserted node (for undo).
// The new patient is divided from the one below the same way the document divides the others:
//  - one table row per patient: the new patient gets its own row (a copy of the next
//    patient's row, emptied), so the row border divides them;
//  - otherwise the paragraphs that end the previous patient's block (blank lines, ruled lines)
//    are copied under the new bed line, or, if the document has none, a ruled empty line.
// Extra nodes added for a bed are remembered so undo removes them too (removeBed).
const bedExtras = new WeakMap();

const ancestorW = (n, local) => { for (let a = n.parentNode; a; a = a.parentNode) if (isW(a, local)) return a; return null; };
const firstParaOf = (el) => el.getElementsByTagNameNS(W, 'p')[0];

export function insertBed(doc, scan, bed, line) {
  if (!scan.beds.length) throw new Error('No bed lines to place the new bed next to.');
  if (scan.beds.some((b) => b.bed === bed)) throw new Error(`Bed ${bed} is already in the document.`);
  const next = scan.beds.find((b) => b.bed > bed);
  if (next) {
    const p = buildPara(doc, next.para, line);
    const tc = ancestorW(next.para, 'tc');
    const tr = tc && ancestorW(tc, 'tr');
    if (tr && firstParaOf(tc) === next.para) {
      const row = emptyRowLike(doc, tr, tc, p);
      tr.parentNode.insertBefore(row, tr);
      bedExtras.set(p, [row]);
      return p;
    }
    next.para.parentNode.insertBefore(p, next.para);
    const sep = separatorAbove(scan, next).map((s) => stripTracked(s.cloneNode(true)));
    if (!sep.length) sep.push(ruleLine(doc, next.para));
    for (const s of sep) next.para.parentNode.insertBefore(s, next.para);
    bedExtras.set(p, sep);
    return p;
  }
  const last = scan.beds[scan.beds.length - 1];
  const p = buildPara(doc, last.para, line);
  const after = anchorFor(scan, last.bed).para;
  const sep = separatorAbove(scan, last).map((s) => stripTracked(s.cloneNode(true)));
  if (!sep.length) sep.push(ruleLine(doc, last.para));
  // Divider between the last patient and the new one, then the new bed line.
  let at = after;
  for (const s of [...sep, p]) { at.parentNode.insertBefore(s, at.nextSibling); at = s; }
  bedExtras.set(p, sep);
  return p;
}

// Undo of insertBed: the bed line and whatever was added with it.
export function removeBed(node) {
  const extras = bedExtras.get(node) || [];
  if (node.parentNode) node.parentNode.removeChild(node);
  for (const e of extras) if (e.parentNode) e.parentNode.removeChild(e);
}

// Paragraphs between the end of the text of the block before `b` and b's bed line, when they
// are siblings of it: the blank or ruled lines the document puts between patients.
function separatorAbove(scan, b) {
  const k = scan.beds.indexOf(b);
  if (k <= 0) return [];
  const prev = scan.beds[k - 1];
  const out = [];
  for (let i = b.index - 1; i > prev.index; i--) {
    const para = scan.paras[i];
    if (scan.texts[i].trim() || para.parentNode !== b.para.parentNode) break;
    out.unshift(para);
  }
  return out;
}

// An empty paragraph with a single bottom border, formatted like `src`.
function ruleLine(doc, src) {
  const p = doc.createElementNS(W, 'w:p');
  const old = childW(src, 'pPr');
  const pPr = old ? stripTracked(old.cloneNode(true)) : doc.createElementNS(W, 'w:pPr');
  for (const n of Array.from(pPr.childNodes)) if (isW(n, 'pBdr') || isW(n, 'numPr')) pPr.removeChild(n);
  const bdr = doc.createElementNS(W, 'w:pBdr');
  const bottom = doc.createElementNS(W, 'w:bottom');
  for (const [k, v] of [['val', 'single'], ['sz', '6'], ['space', '1'], ['color', 'auto']]) bottom.setAttributeNS(W, `w:${k}`, v);
  bdr.appendChild(bottom);
  // Word rejects pPr children out of schema order: pBdr goes before the first of these.
  const later = new Set(['shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct',
    'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing',
    'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl',
    'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange']);
  const before = Array.from(pPr.childNodes).find((n) => n.nodeType === 1 && n.namespaceURI === W && later.has(n.localName));
  pPr.insertBefore(bdr, before || null);
  p.appendChild(pPr);
  return p;
}

// A copy of row `tr` with every cell emptied to one blank paragraph (keeping cell and paragraph
// formatting), and `para` in place of the cell that matches `tc`.
function emptyRowLike(doc, tr, tc, para) {
  const row = stripTracked(tr.cloneNode(true));
  const cells = Array.from(tr.childNodes).filter((n) => isW(n, 'tc'));
  const copies = Array.from(row.childNodes).filter((n) => isW(n, 'tc'));
  copies.forEach((cell, i) => {
    const firstP = firstParaOf(cell);
    for (const n of Array.from(cell.childNodes)) if (!isW(n, 'tcPr')) cell.removeChild(n);
    if (cells[i] === tc) { cell.appendChild(para); return; }
    const blank = doc.createElementNS(W, 'w:p');
    const pPr = firstP && childW(firstP, 'pPr');
    if (pPr) blank.appendChild(pPr.cloneNode(true));
    cell.appendChild(blank);
  });
  return row;
}

export function removeEntry(node) {
  if (node.parentNode) node.parentNode.removeChild(node);
}

// Every non-empty body paragraph of a bed's block (the bed line itself excluded), in order.
// `index` is the paragraph's position in scan.paras.
export function blockLines(scan, bed) {
  const b = scan.beds.find((x) => x.bed === bed);
  if (!b) throw new Error(`Bed ${bed} not found`);
  const out = [];
  for (let i = b.index + 1; i < b.end; i++) {
    if (scan.texts[i].trim()) out.push({ index: i, para: scan.paras[i], text: scan.texts[i] });
  }
  return out;
}

// Replace a paragraph's text, keeping its formatting. The old node is kept for undo.
export function replaceEntry(doc, old, line) {
  const node = buildPara(doc, old, line);
  old.parentNode.replaceChild(node, old);
  return { old, node };
}

export function revertReplace({ old, node }) {
  node.parentNode.replaceChild(old, node);
}

// Remove a paragraph, remembering where it was so undo can put it back. An empty paragraph
// is left in its place where Word needs one: at the end of a table cell or text box, or to
// hold a section break.
export function deleteEntry(node) {
  const rec = { node, parent: node.parentNode, next: node.nextSibling, filler: null };
  const { parent } = rec;
  const doc = node.ownerDocument;
  parent.removeChild(node);
  let last = parent.lastChild;
  while (last && last.nodeType !== 1) last = last.previousSibling;
  if (hasSectPr(node)) {
    rec.filler = doc.createElementNS(W, 'w:p');
    rec.filler.appendChild(childW(node, 'pPr').cloneNode(true));
  } else if (parent.namespaceURI === W && NEEDS_P.has(parent.localName) && !(last && isW(last, 'p'))) {
    rec.filler = doc.createElementNS(W, 'w:p');
  }
  if (rec.filler) parent.insertBefore(rec.filler, rec.next);
  return rec;
}

export function restoreEntry({ node, parent, next, filler }) {
  if (filler) parent.removeChild(filler);
  parent.insertBefore(node, next);
}

// ---------- problem list: lines starting with "//" ----------
// A shift tag before the "//" (a problem typed as a note) is allowed. `prefix` is everything
// up to the problem's text, exactly as written, so an edit can keep it.
const PROBLEM_RE = /^(\s*(?:\d{1,2}\/\d{1,2}[DN]\s+)?\/\/\s*)([\s\S]*)$/;
export function parseProblem(text) {
  const m = PROBLEM_RE.exec(text);
  return m ? { prefix: m[1], body: m[2] } : null;
}
export function problemLines(scan, bed) {
  return blockLines(scan, bed).map((l) => ({ ...l, ...parseProblem(l.text) })).filter((l) => l.prefix !== undefined);
}

// The untagged problem line a new one in `bed` should look like: the bed's last one, or else
// the last one of the nearest other bed. Null if the document has none.
function problemModel(scan, bed) {
  const near = scan.beds.map((b) => b.bed).sort((a, b) => Math.abs(a - bed) - Math.abs(b - bed));
  for (const n of near) {
    const l = problemLines(scan, n).filter((x) => !lineTag(x.text.trimStart()) && x.body.trim()).at(-1);
    if (l) return l;
  }
  return null;
}

// The text of a new problem line, written the way the document writes them ("// X" or "//X").
export function problemText(scan, bed, body) {
  const m = problemModel(scan, bed);
  return `${m ? m.prefix : '// '}${body}`;
}

// Put a new problem line under the bed's other problems, formatted like them. Lines under the
// last problem (its plan) stay with it: the new line goes after them, before the next dated
// note. With no problems yet it goes after the summary, before the first dated note.
// Returns the inserted node (undo with removeEntry).
export function insertProblem(doc, scan, bed, line) {
  const lines = blockLines(scan, bed);
  const tagged = (l) => !!lineTag(l.text.trimStart());
  let at = -1;
  lines.forEach((l, i) => { if (!tagged(l) && parseProblem(l.text)) at = i; });
  while (at + 1 < lines.length && !tagged(lines[at + 1])) at++;
  const anchor = at < 0 ? scan.beds.find((b) => b.bed === bed).para : lines[at].para;
  const model = problemModel(scan, bed);
  // Without a problem to copy, look like the bed's text rather than its bold bed line.
  const like = model ? model.para : at < 0 && lines.length ? lines[0].para : anchor;
  const p = buildPara(doc, like, line);
  anchor.parentNode.insertBefore(p, anchor.nextSibling);
  return p;
}

// Replace a paragraph's text touching only the characters that changed, so formatting inside
// the line (a bold problem name, say) stays. Falls back to replaceEntry when the change can't
// be made inside the existing text. Undo with revertReplace.
export function editEntry(doc, old, line) {
  const node = old.cloneNode(true);
  const units = []; // one per character of paraText: { el, at } (at: offset in a w:t, -1 for a tab or break)
  (function walk(el) {
    for (let c = el.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1 || isFallback(c) || isW(c, 'txbxContent') || isW(c, 'del')) continue;
      if (isW(c, 't')) for (let i = 0; i < c.textContent.length; i++) units.push({ el: c, at: i });
      else if (isW(c, 'tab') || isW(c, 'br')) units.push({ el: c, at: -1 });
      else walk(c);
    }
  })(node);
  const was = paraText(old);
  let a = 0, z = 0;
  while (a < was.length && a < line.length && was[a] === line[a]) a++;
  while (z < was.length - a && z < line.length - a && was[was.length - 1 - z] === line[line.length - 1 - z]) z++;
  const mid = line.slice(a, line.length - z);
  // New text takes the formatting of the text it replaces, or of the word it touches.
  const isText = (u) => u && u.at >= 0;
  const after = a < was.length - z || /\s/.test(was[a - 1] || ' ');
  const host = (after ? [units[a], units[a - 1]] : [units[a - 1], units[a]]).find(isText);
  if (units.length === was.length && !/[\n\t]/.test(mid) && (!mid || host)) {
    const texts = new Map();
    units.forEach((u, i) => {
      const gone = i >= a && i < was.length - z;
      if (u.at < 0) { if (gone) u.el.parentNode.removeChild(u.el); return; }
      let s = texts.get(u.el) || '';
      if (u === host && i >= a) s += mid;
      if (!gone) s += was[i];
      if (u === host && i < a) s += mid;
      texts.set(u.el, s);
    });
    for (const [el, s] of texts) {
      while (el.firstChild) el.removeChild(el.firstChild);
      el.appendChild(doc.createTextNode(s));
      el.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    }
    if (paraText(node) === line) {
      old.parentNode.replaceChild(node, old);
      return { old, node };
    }
  }
  return replaceEntry(doc, old, line);
}

// Paragraphs under `el`, skipping mc:Fallback (a duplicate of the text box in mc:Choice).
function descParas(el) {
  const out = [];
  (function walk(e) {
    for (let c = e.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1 || isFallback(c)) continue;
      if (isW(c, 'p')) out.push(c);
      walk(c);
    }
  })(el);
  return out;
}

const LIFT = new Set(['p', 'tr', 'tbl', 'sdt']); // removed whole once all their text goes
const NEEDS_P = new Set(['tc', 'txbxContent', 'sdtContent']); // must keep at least one paragraph
const hasSectPr = (p) => { const pPr = childW(p, 'pPr'); return !!(pPr && childW(pPr, 'sectPr')); };

function docOrder(root) {
  const m = new Map();
  let i = 0;
  (function walk(e) { for (let c = e.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) { m.set(c, i++); walk(c); } })(root);
  return m;
}

// Discharge: remove a bed's whole block (the bed line, its lines and the blank paragraphs
// up to the next bed; for the last bed, up to its last line). A table row, table or the
// paragraph holding a text box is removed whole when all of its text belongs to the block,
// so no empty row or text box is left behind. Nothing outside the block goes: a paragraph
// holding a text box with another bed in it stays. Returns a record for restoreBed (undo).
export function dischargeBed(doc, scan, bed) {
  const b = scan.beds.find((x) => x.bed === bed);
  if (!b) throw new Error(`Bed ${bed} not found`);
  const isLast = b === scan.beds[scan.beds.length - 1];
  const stop = isLast ? scan.paras.indexOf(anchorFor(scan, bed).para) + 1 : b.end;
  const inBlock = new Set(scan.paras.slice(b.index, stop));
  const gone = new Set([...inBlock].filter((p) => descParas(p).every((d) => inBlock.has(d))));
  const body = doc.getElementsByTagNameNS(W, 'body')[0];

  // For each paragraph, the highest row / table / text-box paragraph whose text all goes.
  const tops = new Set();
  for (const p of gone) {
    let top = p;
    for (let a = p.parentNode; a && a !== body; a = a.parentNode) {
      if (a.nodeType !== 1 || a.namespaceURI !== W || !LIFT.has(a.localName)) continue;
      if (!descParas(a).every((d) => gone.has(d)) || (isW(a, 'p') && paraText(a).trim())) break;
      top = a;
    }
    tops.add(top);
  }
  const inside = (outer, n) => { for (let x = n.parentNode; x; x = x.parentNode) if (x === outer) return true; return false; };
  const order = docOrder(body);
  const remove = [...tops].filter((t) => ![...tops].some((o) => o !== t && inside(o, t)))
    .sort((x, y) => order.get(x) - order.get(y));

  const rec = { removed: [], cleared: [], fillers: [] };
  for (const node of remove) {
    if (isW(node, 'p') && hasSectPr(node)) {
      // This paragraph carries a section break: keep it (and the break), empty its text.
      const kids = [];
      for (let c = node.firstChild; c;) {
        const nx = c.nextSibling;
        if (!isW(c, 'pPr')) { kids.push({ node: c, next: nx }); node.removeChild(c); }
        c = nx;
      }
      rec.cleared.push({ p: node, kids });
      continue;
    }
    const parent = node.parentNode;
    rec.removed.push({ node, parent, next: node.nextSibling });
    parent.removeChild(node);
    if (parent.namespaceURI === W && NEEDS_P.has(parent.localName) && !childW(parent, 'p') && !childW(parent, 'tbl')) {
      const f = doc.createElementNS(W, 'w:p');
      parent.appendChild(f);
      rec.fillers.push(f);
    }
  }
  return rec;
}

export function restoreBed(rec) {
  for (const f of rec.fillers) f.parentNode.removeChild(f);
  for (let i = rec.removed.length - 1; i >= 0; i--) {
    const { node, parent, next } = rec.removed[i];
    parent.insertBefore(node, next);
  }
  for (const { p, kids } of rec.cleared) {
    for (let i = kids.length - 1; i >= 0; i--) p.insertBefore(kids[i].node, kids[i].next);
  }
}

// Move a patient to another bed: a new bed line `line` (starting with the new number `to`) at
// its place in order, formatted and divided like an admission (insertBed), with copies of the
// patient's lines under it (formatting kept), then the old block taken out like a discharge.
// Returns a record for unmoveBed (undo).
const UNWRAP = ['ins', 'moveTo'];
const DROP = ['sectPr', 'pPrChange', 'rPrChange', 'del', 'moveFrom'];
function cleanCopy(p) {
  const c = p.cloneNode(true);
  for (const local of DROP) {
    const found = c.getElementsByTagNameNS(W, local);
    for (let i = found.length - 1; i >= 0; i--) found[i].parentNode.removeChild(found[i]);
  }
  for (const local of UNWRAP) {
    const found = c.getElementsByTagNameNS(W, local);
    for (let i = found.length - 1; i >= 0; i--) {
      const el = found[i];
      while (el.firstChild) el.parentNode.insertBefore(el.firstChild, el);
      el.parentNode.removeChild(el);
    }
  }
  return c;
}

export function moveBed(doc, scan, from, to, line) {
  const b = scan.beds.find((x) => x.bed === from);
  if (!b) throw new Error(`Bed ${from} not found`);
  if (scan.beds.some((x) => x.bed === to)) throw new Error(`Bed ${to} already has a patient.`);
  // The block's paragraphs from the line under the bed line to its last non-empty line.
  const stop = scan.paras.indexOf(anchorFor(scan, from).para);
  const src = scan.paras.slice(b.index + 1, stop + 1);
  const inSrc = new Set(src);
  const nested = (p) => { for (let a = p.parentNode; a; a = a.parentNode) if (inSrc.has(a)) return true; return false; };
  const copies = src.filter((p) => !nested(p)).map(cleanCopy);
  const node = insertBed(doc, scan, to, line);
  let at = node;
  for (const c of copies) { at.parentNode.insertBefore(c, at.nextSibling); at = c; }
  const gone = dischargeBed(doc, scan, from);
  return { node, copies, gone };
}

export function unmoveBed(rec) {
  restoreBed(rec.gone);
  for (const c of rec.copies) if (c.parentNode) c.parentNode.removeChild(c);
  removeBed(rec.node);
}

// The line `op` wrote, as later edits in the session (`ahead`) left it, if `free` has it.
// Not claimed here: the last of those edits does that.
function laterText(free, op, ahead) {
  let text = op.line;
  let hit = null;
  for (const o of ahead) {
    if (o.bed !== op.bed) continue;
    if (o.kind === 'move' || o.kind === 'discharge') break;
    if (o.prev !== text) continue;
    if (o.kind === 'delete') break;
    if (o.kind !== 'edit') continue;
    text = o.line;
    hit = free.find((l) => l.text === text) || hit;
  }
  return hit;
}

// Work out how one saved change applies to a different (newer) copy of the document,
// e.g. after a colleague edited the shared file. Paragraph indexes shift between copies,
// so lines are matched by bed and exact text. `used` holds paragraphs that earlier changes
// already account for (the caller adds the lines it inserts), so an added line is only
// counted as present when the newer copy has a copy of it that nothing else claimed.
//   { status: 'apply', op }    apply op (index rewritten for this copy)
//   { status: 'present', para } the newer copy already has this change (an earlier export)
//   { status: 'failed', reason } it can't be applied; tell the user
// `ahead` is the session's ops after this one: a discharge counts as done when the newer
// copy already holds the patient admitted to that bed later in the session.
// It also says when a line was changed again later in the session: a newer copy that already
// has the later text has this change too.
// Line ops (add, edit, delete) carry `bedLine`, the patient's bed line when the change was
// made. If the newer copy has a different bed line there (the patient was discharged and
// someone else admitted, or the line was changed), the op fails instead of landing under
// another patient. Ops saved before bedLine existed are matched by bed number alone.
// An applied discharge gets `count` updated to the lines it now removes.
export function resolveOp(scan, op, used = new Set(), ahead = []) {
  if (op.kind === 'move') {
    // { bed: from, to, prev: old bed line, line: new bed line }
    const src = scan.beds.find((x) => x.bed === op.bed);
    const dst = scan.beds.find((x) => x.bed === op.to);
    if (dst && paraText(dst.para) === op.line && (!src || paraText(src.para) !== op.prev)) return { status: 'present', para: dst.para };
    if (!src || paraText(src.para) !== op.prev) return { status: 'failed', reason: `bed ${op.bed} has a different patient in the newer copy, so the move to bed ${op.to} was not made` };
    if (dst) return { status: 'failed', reason: `bed ${op.to} already has a patient in the newer copy, so ${op.prev} was not moved there` };
    return { status: 'apply', op };
  }
  if (op.kind === 'discharge') {
    const b = scan.beds.find((x) => x.bed === op.bed);
    if (!b) return { status: 'present', para: null };
    const text = paraText(b.para);
    if (text === op.line) return { status: 'apply', op: { ...op, count: blockLines(scan, op.bed).length } };
    if (ahead.some((o) => (o.kind === 'bed' && o.bed === op.bed || o.kind === 'move' && o.to === op.bed) && o.line === text)) return { status: 'present', para: null };
    return { status: 'failed', reason: `bed ${op.bed} has a different patient in the newer copy` };
  }
  if (op.kind === 'bed') {
    const b = scan.beds.find((x) => x.bed === op.bed);
    if (!b) return { status: 'apply', op };
    return paraText(b.para) === op.line ? { status: 'present', para: b.para } : { status: 'failed', reason: `bed ${op.bed} is already in the newer copy with a different patient` };
  }
  const b = scan.beds.find((x) => x.bed === op.bed);
  if (!b) return { status: 'failed', reason: `bed ${op.bed} is not in the newer copy` };
  if (op.bedLine != null && paraText(b.para) !== op.bedLine) {
    return { status: 'failed', reason: `bed ${op.bed} has a different patient line in the newer copy (now "${paraText(b.para)}")` };
  }
  const all = blockLines(scan, op.bed);
  const free = all.filter((l) => !used.has(l.para));
  const claim = (l) => { used.add(l.para); return l; };
  if (op.kind === 'add') {
    const hit = free.find((l) => l.text === op.line);
    if (hit) return { status: 'present', para: claim(hit).para };
    const later = laterText(free, op, ahead);
    return later ? { status: 'present', para: later.para } : { status: 'apply', op };
  }
  const target = all.find((l) => l.index === op.index && l.text === op.prev) || all.find((l) => l.text === op.prev);
  if (target) return { status: 'apply', op: { ...op, index: target.index } };
  if (op.kind === 'delete') return { status: 'present', para: null };
  const done = free.find((l) => l.text === op.line);
  if (done) return { status: 'present', para: claim(done).para };
  const later = laterText(free, op, ahead);
  if (later) return { status: 'present', para: later.para };
  return { status: 'failed', reason: `the line you edited in bed ${op.bed} was changed or removed in the newer copy` };
}

export async function openDocx(JSZip, data, env) {
  const zip = await JSZip.loadAsync(data);
  const file = zip.file(DOC_PATH);
  if (!file) throw new Error('Not a Word document (word/document.xml missing)');
  const xml = await file.async('string');
  const doc = new env.DOMParser().parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('Could not parse document.xml');
  return { zip, doc };
}

const CORE_PATH = 'docProps/core.xml';
const MODIFIED_RE = /(<dcterms:modified\b[^>]*>)([^<]*)(<\/dcterms:modified>)/;

// When the document was last saved (docProps/core.xml), or null if it doesn't say.
export async function docModified(zip) {
  const f = zip.file(CORE_PATH);
  const m = f && MODIFIED_RE.exec(await f.async('string'));
  const d = m && new Date(m[2].trim());
  return d && !Number.isNaN(d.getTime()) ? d : null;
}

// type: 'blob' in the browser, 'nodebuffer' in Node. `modified` (a Date) is written as the
// document's last-saved time, so the next copy opened can be compared with this one.
export async function buildDocx(zip, doc, env, type = 'blob', modified = null) {
  zip.file(DOC_PATH, new env.XMLSerializer().serializeToString(doc));
  const core = modified && zip.file(CORE_PATH);
  if (core) {
    const xml = await core.async('string');
    const iso = modified.toISOString().replace(/\.\d{3}Z$/, 'Z');
    zip.file(CORE_PATH, xml.replace(MODIFIED_RE, (_, open, _old, close) => `${open}${iso}${close}`));
  }
  return zip.generateAsync({ type, mimeType: DOCX_MIME, compression: 'DEFLATE' });
}

// Text from the clipboard, put there by the "Send to Handoff" iOS Shortcut: an optional
// first line with the file name, then the .docx as base64 (any line breaks). A .docx is a
// zip, so its base64 starts with "UEsDB" ("PK\x03\x04"); lines before that are the name.
export function parseDocxPayload(text) {
  const t = String(text || '');
  // The base64 may sit on the same line as the name, or on its own line(s).
  const m = /(^|[^A-Za-z0-9+/])UEsDB/.exec(t);
  if (!m) throw new Error(payloadProblem(t));
  const at = m.index + m[1].length;
  const b64 = t.slice(at).replace(/[^A-Za-z0-9+/=]/g, '');
  let bin;
  try { bin = atob(b64); } catch {
    throw new Error('The document on the clipboard is cut off or damaged. Run Send to Handoff again.');
  }
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  let name = t.slice(0, at).replace(/\s+/g, ' ').replace(/[\\/:*?"<>|]/g, '').trim() || 'Handoff';
  if (!/\.docx$/i.test(name)) name += '.docx';
  return { name, bytes: bytes.buffer };
}

// Says what the clipboard holds instead (without showing it: it may contain PHI), so a
// wrong Send to Handoff shortcut can be fixed.
function payloadProblem(t) {
  const s = t.trim();
  const fix = ' See "Send to Handoff" in the README.';
  if (!s) return 'The clipboard is empty. Run Send to Handoff from Word, then tap Paste within 5 minutes.';
  if (/(^|[^A-Za-z0-9+/])JVBERi/.test(s)) return 'The clipboard has a PDF, not a Word document. In Word use Send a Copy and choose Word Document.';
  if (/^https?:\/\//i.test(s)) return 'The clipboard has a link, not the document. In Word use Send a Copy (not Copy Link), then Send to Handoff.';
  const words = s.split(/\s+/);
  const b64ish = words.filter((w) => w.length >= 40 && /^[A-Za-z0-9+/=]+$/.test(w));
  if (!b64ish.length) {
    return `The clipboard has ordinary text (${s.length} characters), not an encoded document. The shortcut needs Base64 Encode, and its Text must contain Base64 Encoded.` + fix;
  }
  return 'The clipboard has encoded data, but it is not a Word document. Base64 Encode must use the Shortcut Input (the file Word shared).' + fix;
}

export { DOCX_MIME };
